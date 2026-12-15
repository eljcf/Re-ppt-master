import {
  createSlidesApp,
  type HostMutationPort,
  type ScriptMutation,
  type SlidesAppInstance,
} from '@re-ppt-master/script-api';
import {
  createQuickJsSandboxExecutor,
  MAX_SANDBOX_CONSOLE_CHARS,
  WORKSPACE_HEALTH_GUARD_SYMBOL,
} from './quickjs-sandbox.js';
import {
  Workspace,
  type WorkspacePushOptions,
  type WorkspacePushResult,
  type WorkspacePushTarget,
} from './workspace.js';

export interface SandboxExecutionLimits {
  readonly timeoutMs?: number;
  readonly memoryLimitBytes?: number;
  readonly maxStackSizeBytes?: number;
}

/**
 * Synchronous Worker <-> Host asset bridge contract (backed by SharedArrayBuffer + Atomics.wait
 * in Worker deployments) so WASM scripts never receive raw host `fs` or network handles.
 */
export interface ResourceWhitelistBridgePort {
  isAllowedUri(uri: string): boolean;
  readWhitelistedBytesSync(uri: string): Uint8Array;
}

export interface SandboxExecutionReport {
  readonly logs: readonly string[];
  readonly durationMs: number;
}

/**
 * Layer 4 controlled sandbox contract (production implementation backed by QuickJS-ng WASM).
 */
export interface SandboxExecutorPort {
  readonly engineName: 'quickjs-wasm' | 'controlled-vm-stub';
  executeSync(
    scriptCode: string,
    slidesApp: SlidesAppInstance,
    limits?: SandboxExecutionLimits,
  ): SandboxExecutionReport;
}

/**
 * Lightweight zero-dependency synchronous executor skeleton retained strictly for
 * explicit unit-test compatibility. Production `executeSlideScript` defaults to
 * `QuickJsSandboxExecutor` (QuickJS-ng WASM).
 */
export class ControlledStubSandboxExecutor implements SandboxExecutorPort {
  public readonly engineName = 'controlled-vm-stub' as const;

  public executeSync(
    scriptCode: string,
    slidesApp: SlidesAppInstance,
    _limits?: SandboxExecutionLimits,
  ): SandboxExecutionReport {
    const logs: string[] = [];
    let totalChars = 0;
    let truncated = false;
    const appendLog = (...args: unknown[]): void => {
      if (truncated) return;
      const line = args.map(String).join(' ');
      const remaining = MAX_SANDBOX_CONSOLE_CHARS - totalChars;
      if (line.length <= remaining) {
        logs.push(line);
        totalChars += line.length;
      } else {
        logs.push(
          remaining > 0 ? `${line.slice(0, remaining)} ...[truncated]` : '...[truncated]',
        );
        totalChars = MAX_SANDBOX_CONSOLE_CHARS;
        truncated = true;
      }
    };

    const safeConsole = Object.freeze({
      log: (...args: unknown[]) => appendLog(...args),
      warn: (...args: unknown[]) => appendLog(...args),
      error: (...args: unknown[]) => appendLog(...args),
    });

    const start = Date.now();
    const runner = new Function(
      'SlidesApp',
      'DeckBuilder',
      'TemplateRegistry',
      'console',
      'process',
      'require',
      'fetch',
      `"use strict";\n${scriptCode}`,
    ) as (
      app: SlidesAppInstance,
      builder: SlidesAppInstance['DeckBuilder'],
      registry: SlidesAppInstance['TemplateRegistry'],
      con: typeof safeConsole,
      proc: undefined,
      req: undefined,
      ftch: undefined,
    ) => void;

    runner(
      slidesApp,
      slidesApp.DeckBuilder,
      slidesApp.TemplateRegistry,
      safeConsole,
      undefined,
      undefined,
      undefined,
    );

    return {
      logs,
      durationMs: Math.max(0, Date.now() - start),
    };
  }
}

export interface ExecuteSlideScriptParams {
  readonly scriptCode: string;
  readonly replicaPort: HostMutationPort;
  readonly pushTarget: WorkspacePushTarget;
  readonly sandbox?: SandboxExecutorPort;
  readonly resourceBridge?: ResourceWhitelistBridgePort;
  readonly options?: WorkspacePushOptions & {
    readonly limits?: SandboxExecutionLimits;
  };
}

export interface ExecuteSlideScriptResult extends WorkspacePushResult {
  readonly logs: readonly string[];
  readonly durationMs: number;
}

/**
 * Single-loop PTC execution pipeline:
 * 1. Wrap isolated replica in Git-like `Workspace`
 * 2. Default to cached `QuickJsSandboxExecutor` (QuickJS-ng WASM) when `params.sandbox` is omitted
 * 3. Execute synchronous JS Slide Script inside sandbox
 * 4. Lock/abort `Workspace` & rethrow without calling `push()` on any uncaught top-level error
 *    (even if 1+ earlier mutations succeeded), AND reject `push()` if a mid-write `MUTATING` failure
 *    locked the workspace (even when user JS caught and swallowed the error!)
 * 5. Otherwise atomically commit + verify readback in one step (unless `dryRun: true`)
 */
export async function executeSlideScript(
  params: ExecuteSlideScriptParams,
): Promise<ExecuteSlideScriptResult> {
  const workspace = new Workspace(params.replicaPort);
  const preValidate = params.resourceBridge
    ? (mutation: ScriptMutation): void => {
        if (mutation.type === 'insert_image' || mutation.type === 'replace_image') {
          params.resourceBridge!.readWhitelistedBytesSync(mutation.sourceUri);
        }
      }
    : undefined;

  const guardedPort = workspace.createHostPort(preValidate);
  const slidesApp = createSlidesApp(guardedPort);
  Object.defineProperty(slidesApp, WORKSPACE_HEALTH_GUARD_SYMBOL, {
    value: () => workspace.assertNotLocked(),
    enumerable: false,
    configurable: false,
  });

  const sandbox = params.sandbox ?? (await createQuickJsSandboxExecutor());

  let report: SandboxExecutionReport;
  try {
    report = sandbox.executeSync(
      params.scriptCode,
      slidesApp,
      params.options?.limits,
    );
  } catch (err) {
    // ADR-0003 §3.2–§3.3: uncaught top-level sandbox error locks/aborts Workspace so partial mutations never push!
    workspace.lock(err);
    throw err;
  }

  // Even if user script swallowed a mid-write exception with try/catch, push() rejects when locked!
  const pushResult = await workspace.push(params.pushTarget, {
    dryRun: params.options?.dryRun,
    durationMs: report.durationMs,
  });

  return {
    ...pushResult,
    logs: report.logs,
    durationMs: report.durationMs,
  };
}
