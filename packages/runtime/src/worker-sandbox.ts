import { fileURLToPath } from 'node:url';
import { MessageChannel, Worker } from 'node:worker_threads';
import {
  DeletedHandleError,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  ScriptValidationError,
  TypeMismatchError,
  UnsupportedScriptMethodError,
} from '@re-ppt-master/script-api';
import {
  DEFAULT_SANDBOX_MEMORY_LIMIT_BYTES,
  DEFAULT_SANDBOX_TIMEOUT_MS,
  desensitizeHostPaths,
  SandboxMemoryLimitError,
  SandboxRuntimeError,
  SandboxTimeoutError,
} from './quickjs-sandbox.js';
import {
  ResourceAccessError,
  type ResourceBroker,
  type ResourceMetadata,
} from './resource-broker.js';
import {
  attachResourceBrokerToSabPort,
  createResourceSharedArrayBuffer,
} from './sab-channel.js';
import type { SandboxExecutionLimits } from './sandbox.js';
import type {
  SerializedWorkerError,
  WorkerCompletionPayload,
  WorkerStartPayload,
} from './worker-entry.js';
import {
  Workspace,
  WorkspaceLockedError,
  type WorkspacePushResult,
  type WorkspacePushTarget,
} from './workspace.js';

export {
  attachResourceBrokerToSabPort,
  createResourceSharedArrayBuffer,
  SharedBufferResourceClient,
} from './sab-channel.js';

export interface IsolatedWorkerExecuteParams {
  readonly scriptCode: string;
  readonly initialState?: PresentationInitState;
  readonly replicaPort?: HostMutationPort;
  readonly pushTarget?: WorkspacePushTarget;
  readonly dryRun?: boolean;
  readonly resourceBroker?: ResourceBroker;
  readonly limits?: SandboxExecutionLimits;
  /** Optional explicit override for main-thread watchdog timeout (defaults to `timeoutMs + 500`). */
  readonly watchdogTimeoutMs?: number;
  /** Optional list of URIs to read synchronously inside the Worker via SAB + `Atomics.wait`. */
  readonly directResourceReads?: readonly string[];
  /** Internal testing hook to simulate a hung Worker thread past watchdog deadline. */
  readonly simulateHangMs?: number;
  /** Internal testing hook to fault-inject a mid-write failure inside Worker replica. */
  readonly failOnMutationNumber?: number;
}

export interface IsolatedWorkerExecuteResult {
  readonly mutations: readonly ScriptMutation[];
  readonly logs: readonly string[];
  readonly durationMs: number;
  readonly workerEnvKeys: readonly string[];
  readonly inspectedResources: Readonly<Record<string, ResourceMetadata>>;
  readonly pushResult?: WorkspacePushResult;
}

const DEFAULT_INITIAL_PRESENTATION: PresentationInitState = {
  id: 'prs_isolated_worker',
  widthPt: 960,
  heightPt: 540,
  slides: [
    {
      id: 'p01',
      backgroundHex: '#FFFFFF',
      elements: [],
    },
  ],
};

function buildTsSourceWorkerEvalScript(tsEntryHref: string): string {
  return `
const { registerHooks } = require('node:module');
const { existsSync } = require('node:fs');
const { fileURLToPath } = require('node:url');
const { parentPort } = require('node:worker_threads');

registerHooks({
  resolve(specifier, context, nextResolve) {
    try {
      return nextResolve(specifier, context);
    } catch (err) {
      if (
        specifier.endsWith('.js') &&
        context.parentURL &&
        context.parentURL.startsWith('file:')
      ) {
        const tsUrl = new URL(specifier.slice(0, -3) + '.ts', context.parentURL);
        if (existsSync(fileURLToPath(tsUrl))) {
          return nextResolve(tsUrl.href, context);
        }
      }
      throw err;
    }
  }
});

import(${JSON.stringify(tsEntryHref)}).catch((err) => {
  if (parentPort) {
    parentPort.postMessage({
      ok: false,
      error: {
        name: err && err.name ? err.name : 'Error',
        message: err && err.message ? err.message : String(err)
      },
      locked: true,
      lockReason: err && err.message ? err.message : String(err),
      logs: [],
      durationMs: 0,
      workerEnvKeys: Object.keys(process.env),
      inspectedResources: {}
    });
  } else {
    throw err;
  }
});
`;
}

function reconstructWorkerError(serialized: SerializedWorkerError, fallbackTimeoutMs: number): Error {
  let err: Error;
  switch (serialized.name) {
    case 'ResourceAccessError':
      err = new ResourceAccessError(
        serialized.resourceCode ?? 'RESOURCE_ACCESS_DENIED',
        serialized.resourceUri ?? '',
        serialized.message,
      );
      break;
    case 'WorkspaceLockedError':
      err = new WorkspaceLockedError(serialized.lockReason ?? serialized.message);
      break;
    case 'SandboxTimeoutError':
      err = new SandboxTimeoutError(
        serialized.timeoutMs ?? fallbackTimeoutMs,
        serialized.message,
      );
      break;
    case 'SandboxMemoryLimitError':
      err = new SandboxMemoryLimitError(
        serialized.memoryLimitBytes ?? DEFAULT_SANDBOX_MEMORY_LIMIT_BYTES,
      );
      break;
    case 'UnsupportedScriptMethodError':
      err = new UnsupportedScriptMethodError(
        serialized.symbol ?? 'Unknown',
        serialized.alternative ?? 'check supported methods via `re-ppt doc`',
      );
      break;
    case 'DeletedHandleError':
      err = new DeletedHandleError(
        serialized.handleKind ?? 'ELEMENT',
        serialized.objectId ?? 'unknown',
      );
      break;
    case 'TypeMismatchError':
      err = new TypeMismatchError(
        serialized.objectId ?? 'unknown',
        serialized.actualKind ?? 'UNKNOWN',
        serialized.targetCast ?? 'asShape',
      );
      break;
    case 'ScriptValidationError':
      err = new ScriptValidationError(serialized.message);
      break;
    default:
      err = new SandboxRuntimeError(serialized.name, serialized.message, serialized.stack);
      break;
  }

  err.stack = serialized.stack
    ? desensitizeHostPaths(serialized.stack)
    : `${err.name}: ${desensitizeHostPaths(err.message)}`;
  return err;
}

/**
 * Executes a Slide Script inside an isolated `node:worker_threads` `Worker` spawned with
 * strictly empty `env: {}` (zero host credential leakage), bridging synchronous resource reads
 * across a `SharedArrayBuffer` + `Atomics.wait` channel backed by main-thread `ResourceBroker`,
 * and guarded by a hard `worker.terminate()` watchdog timer (`timeoutMs + 500`).
 */
export async function executeInIsolatedWorker(
  params: IsolatedWorkerExecuteParams,
): Promise<IsolatedWorkerExecuteResult> {
  const timeoutMs = params.limits?.timeoutMs ?? DEFAULT_SANDBOX_TIMEOUT_MS;
  const hardWatchdogMs = params.watchdogTimeoutMs ?? timeoutMs + 500;

  const mainWorkspace = params.replicaPort ? new Workspace(params.replicaPort) : undefined;
  const initialState = params.replicaPort
    ? params.replicaPort.getInitialState()
    : (params.initialState ?? DEFAULT_INITIAL_PRESENTATION);

  const sab = createResourceSharedArrayBuffer();
  const { port1, port2 } = new MessageChannel();
  const detachBroker = attachResourceBrokerToSabPort(port1, sab, params.resourceBroker);

  const startPayload: WorkerStartPayload = {
    scriptCode: params.scriptCode,
    initialState,
    ...(params.limits !== undefined ? { limits: params.limits } : {}),
    enforceResourceBroker: params.resourceBroker !== undefined,
    resourcePort: port2,
    resourceSab: sab,
    ...(params.directResourceReads !== undefined
      ? { directResourceReads: params.directResourceReads }
      : {}),
    ...(params.simulateHangMs !== undefined ? { simulateHangMs: params.simulateHangMs } : {}),
    ...(params.failOnMutationNumber !== undefined
      ? { failOnMutationNumber: params.failOnMutationNumber }
      : {}),
  };

  const selfFilePath = fileURLToPath(import.meta.url);
  const isTsSource = selfFilePath.endsWith('.ts');

  const worker = isTsSource
    ? new Worker(
        buildTsSourceWorkerEvalScript(new URL('./worker-entry.ts', import.meta.url).href),
        {
          eval: true,
          env: {},
          execArgv: ['--no-warnings', '--conditions=@re-ppt-master/source'],
          workerData: startPayload,
          transferList: [port2],
        },
      )
    : new Worker(new URL('./worker-entry.js', import.meta.url), {
        env: {},
        workerData: startPayload,
        transferList: [port2],
      });

  let completion: WorkerCompletionPayload;
  try {
    completion = await new Promise<WorkerCompletionPayload>((resolvePromise, rejectPromise) => {
      let settled = false;
      const watchdog = setTimeout(() => {
        if (settled) return;
        settled = true;
        void worker.terminate().finally(() => {
          rejectPromise(
            new SandboxTimeoutError(
              timeoutMs,
              `Isolated Worker terminated by hard watchdog after ${hardWatchdogMs}ms.`,
            ),
          );
        });
      }, hardWatchdogMs);

      const finish = (fn: () => void): void => {
        if (settled) return;
        settled = true;
        clearTimeout(watchdog);
        fn();
      };

      worker.once('message', (msg: WorkerCompletionPayload) => {
        finish(() => resolvePromise(msg));
      });

      worker.once('error', (err) => {
        finish(() => rejectPromise(err));
      });

      worker.once('exit', (code) => {
        finish(() => {
          rejectPromise(
            new SandboxRuntimeError(
              'WorkerExitError',
              `Isolated sandbox Worker exited unexpectedly without result (exit code ${code}).`,
            ),
          );
        });
      });
    });
  } catch (err) {
    mainWorkspace?.lock(err);
    throw err;
  } finally {
    detachBroker();
    port1.close();
    await worker.terminate().catch(() => undefined);
  }

  if (!completion.ok) {
    const reconstructed = reconstructWorkerError(completion.error, timeoutMs);
    mainWorkspace?.lock(completion.lockReason ?? reconstructed);
    throw reconstructed;
  }

  let pushResult: WorkspacePushResult | undefined;
  if (mainWorkspace) {
    const guardedPort = mainWorkspace.createHostPort();
    for (const mutation of completion.mutations) {
      guardedPort.commitMutation(mutation);
    }
    if (params.pushTarget) {
      pushResult = await mainWorkspace.push(params.pushTarget, {
        dryRun: params.dryRun,
        durationMs: completion.durationMs,
      });
    }
  }

  return {
    mutations: completion.mutations,
    logs: completion.logs,
    durationMs: completion.durationMs,
    workerEnvKeys: completion.workerEnvKeys,
    inspectedResources: completion.inspectedResources,
    ...(pushResult !== undefined ? { pushResult } : {}),
  };
}
