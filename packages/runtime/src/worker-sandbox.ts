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
  SAB_CTRL_STATE,
  SAB_HEADER_INT32_LENGTH,
  SAB_STATE_IDLE,
} from './sab-channel.js';
import type { SandboxExecutionLimits } from './sandbox.js';
import type {
  SerializedWorkerError,
  WorkerCompletionPayload,
  WorkerPersistentBootData,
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
  /** Reuse a warm idle `env: {}` Worker thread (each script still gets a fresh QuickJSRuntime + Context; default `true`). */
  readonly reuseWorker?: boolean;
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

interface PooledIsolatedWorker {
  readonly worker: Worker;
  readonly sab: SharedArrayBuffer;
  readonly isTsSource: boolean;
  idleExitHandler?: () => void;
}

const MAX_IDLE_WORKERS = 2;
const idleWorkerPool: PooledIsolatedWorker[] = [];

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

function spawnIsolatedWorker(isTsSource: boolean): PooledIsolatedWorker {
  const sab = createResourceSharedArrayBuffer();
  const bootData: WorkerPersistentBootData = {
    persistent: true,
    resourceSab: sab,
  };

  const worker = isTsSource
    ? new Worker(
        buildTsSourceWorkerEvalScript(new URL('./worker-entry.ts', import.meta.url).href),
        {
          eval: true,
          env: {},
          execArgv: ['--no-warnings', '--conditions=@re-ppt-master/source'],
          workerData: bootData,
        },
      )
    : new Worker(new URL('./worker-entry.js', import.meta.url), {
        env: {},
        workerData: bootData,
      });

  return { worker, sab, isTsSource };
}

function acquireIsolatedWorker(isTsSource: boolean, reuseWorker: boolean): PooledIsolatedWorker {
  if (reuseWorker) {
    const idx = idleWorkerPool.findIndex((entry) => entry.isTsSource === isTsSource);
    if (idx >= 0) {
      const [pooled] = idleWorkerPool.splice(idx, 1);
      if (pooled) {
        if (pooled.idleExitHandler) {
          pooled.worker.off('exit', pooled.idleExitHandler);
          pooled.worker.off('error', pooled.idleExitHandler);
          pooled.idleExitHandler = undefined;
        }
        pooled.worker.ref();
        const ctrl = new Int32Array(pooled.sab, 0, SAB_HEADER_INT32_LENGTH);
        Atomics.store(ctrl, SAB_CTRL_STATE, SAB_STATE_IDLE);
        return pooled;
      }
    }
  }
  return spawnIsolatedWorker(isTsSource);
}

function releaseIsolatedWorker(entry: PooledIsolatedWorker): void {
  if (idleWorkerPool.length >= MAX_IDLE_WORKERS) {
    void entry.worker.terminate().catch(() => undefined);
    return;
  }
  const onIdleCrash = (): void => {
    const idx = idleWorkerPool.indexOf(entry);
    if (idx >= 0) {
      idleWorkerPool.splice(idx, 1);
    }
  };
  entry.idleExitHandler = onIdleCrash;
  entry.worker.once('exit', onIdleCrash);
  entry.worker.once('error', onIdleCrash);
  entry.worker.unref();
  idleWorkerPool.push(entry);
}

/**
 * Terminates all idle pooled isolated Worker threads cleanly.
 * Note: idle Workers are automatically `unref()`'d so CLI processes exit immediately without calling this.
 */
export async function disposeIsolatedWorkerPool(): Promise<void> {
  const drained = idleWorkerPool.splice(0, idleWorkerPool.length);
  await Promise.all(
    drained.map((entry) => {
      if (entry.idleExitHandler) {
        entry.worker.off('exit', entry.idleExitHandler);
        entry.worker.off('error', entry.idleExitHandler);
      }
      return entry.worker.terminate().catch(() => undefined);
    }),
  );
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
 * strictly empty `env: {}` (zero host credential leakage), bridging synchronous resource reads,
 * `TemplateRegistry` lookups, and `allocateId` calls across a `SharedArrayBuffer` + `Atomics.wait`
 * channel backed by the main thread, and guarded by a hard `worker.terminate()` watchdog timer.
 */
export async function executeInIsolatedWorker(
  params: IsolatedWorkerExecuteParams,
): Promise<IsolatedWorkerExecuteResult> {
  const timeoutMs = params.limits?.timeoutMs ?? DEFAULT_SANDBOX_TIMEOUT_MS;
  const hardWatchdogMs = params.watchdogTimeoutMs ?? timeoutMs + 500;
  const shouldReuse = params.reuseWorker !== false && params.simulateHangMs === undefined;

  const mainWorkspace = params.replicaPort ? new Workspace(params.replicaPort) : undefined;
  const initialState = params.replicaPort
    ? params.replicaPort.getInitialState()
    : (params.initialState ?? DEFAULT_INITIAL_PRESENTATION);

  const selfFilePath = fileURLToPath(import.meta.url);
  const isTsSource = selfFilePath.endsWith('.ts');
  const pooled = acquireIsolatedWorker(isTsSource, shouldReuse);
  const { worker, sab } = pooled;

  const { port1, port2 } = new MessageChannel();
  const detachBroker = attachResourceBrokerToSabPort(
    port1,
    sab,
    params.resourceBroker,
    params.replicaPort,
  );

  const jobPayload: WorkerStartPayload = {
    scriptCode: params.scriptCode,
    initialState,
    ...(params.limits !== undefined ? { limits: params.limits } : {}),
    enforceResourceBroker: params.resourceBroker !== undefined,
    useHostAllocateId: params.replicaPort !== undefined,
    enableTemplateBridge: Boolean(
      params.replicaPort?.listTemplates || params.replicaPort?.inspectTemplate,
    ),
    resourcePort: port2,
    ...(params.directResourceReads !== undefined
      ? { directResourceReads: params.directResourceReads }
      : {}),
    ...(params.simulateHangMs !== undefined ? { simulateHangMs: params.simulateHangMs } : {}),
    ...(params.failOnMutationNumber !== undefined
      ? { failOnMutationNumber: params.failOnMutationNumber }
      : {}),
  };

  let completion: WorkerCompletionPayload;
  let workerHealthy = false;
  try {
    completion = await new Promise<WorkerCompletionPayload>((resolvePromise, rejectPromise) => {
      let settled = false;

      const onMessage = (msg: WorkerCompletionPayload): void => {
        finish(() => {
          workerHealthy = true;
          resolvePromise(msg);
        });
      };

      const onError = (err: Error): void => {
        finish(() => rejectPromise(err));
      };

      const onExit = (code: number): void => {
        finish(() => {
          rejectPromise(
            new SandboxRuntimeError(
              'WorkerExitError',
              `Isolated sandbox Worker exited unexpectedly without result (exit code ${code}).`,
            ),
          );
        });
      };

      const cleanupListeners = (): void => {
        worker.off('message', onMessage);
        worker.off('error', onError);
        worker.off('exit', onExit);
      };

      const watchdog = setTimeout(() => {
        if (settled) return;
        settled = true;
        cleanupListeners();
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
        cleanupListeners();
        fn();
      };

      worker.on('message', onMessage);
      worker.on('error', onError);
      worker.on('exit', onExit);

      worker.postMessage(jobPayload, [port2]);
    });
  } catch (err) {
    mainWorkspace?.lock(err);
    throw err;
  } finally {
    detachBroker();
    port1.close();
    if (workerHealthy && shouldReuse) {
      releaseIsolatedWorker(pooled);
    } else {
      await worker.terminate().catch(() => undefined);
    }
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
