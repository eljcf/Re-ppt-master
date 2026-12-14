import {
  createSlidesApp,
  type HostMutationPort,
  type SlidesAppInstance,
} from '@re-ppt-master/script-api';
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
 * Lightweight zero-dependency synchronous executor skeleton for local contract testing
 * before binding the QuickJS-ng WASM binary. Blocks global Node `process`/`require` shadowing.
 */
export class ControlledStubSandboxExecutor implements SandboxExecutorPort {
  public readonly engineName = 'controlled-vm-stub' as const;

  public executeSync(
    scriptCode: string,
    slidesApp: SlidesAppInstance,
    _limits?: SandboxExecutionLimits,
  ): SandboxExecutionReport {
    const logs: string[] = [];
    const safeConsole = Object.freeze({
      log: (...args: unknown[]) => logs.push(args.map(String).join(' ')),
      warn: (...args: unknown[]) => logs.push(args.map(String).join(' ')),
      error: (...args: unknown[]) => logs.push(args.map(String).join(' ')),
    });

    const start = Date.now();
    // Shadow ambient globals inside strict mode wrapper for deterministic contract tests.
    const runner = new Function(
      'SlidesApp',
      'DeckBuilder',
      'console',
      'process',
      'require',
      'fetch',
      `"use strict";\n${scriptCode}`,
    ) as (
      app: SlidesAppInstance,
      builder: SlidesAppInstance['DeckBuilder'],
      con: typeof safeConsole,
      proc: undefined,
      req: undefined,
      ftch: undefined,
    ) => void;

    runner(slidesApp, slidesApp.DeckBuilder, safeConsole, undefined, undefined, undefined);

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
 * 2. Execute synchronous JS Slide Script inside sandbox
 * 3. Reject & discard replica if script threw OR if mid-write failure locked the workspace
 *    (even when user JS caught and swallowed the error!)
 * 4. Otherwise atomically commit + verify readback in one step (unless `dryRun: true`)
 */
export async function executeSlideScript(
  params: ExecuteSlideScriptParams,
): Promise<ExecuteSlideScriptResult> {
  const workspace = new Workspace(params.replicaPort);
  const guardedPort = workspace.createHostPort();
  const slidesApp = createSlidesApp(guardedPort);
  const sandbox = params.sandbox ?? new ControlledStubSandboxExecutor();

  const report = sandbox.executeSync(
    params.scriptCode,
    slidesApp,
    params.options?.limits,
  );

  // Even if user script swallowed a mid-write exception with try/catch, push() rejects when locked!
  const pushResult = await workspace.push(params.pushTarget, {
    dryRun: params.options?.dryRun,
  });

  return {
    ...pushResult,
    logs: report.logs,
    durationMs: report.durationMs,
  };
}
