import { type MessagePort, parentPort, workerData } from 'node:worker_threads';
import {
  createSlidesApp,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
} from '@re-ppt-master/script-api';
import {
  createQuickJsSandboxExecutor,
  DEFAULT_SANDBOX_TIMEOUT_MS,
  desensitizeHostPaths,
  WORKSPACE_HEALTH_GUARD_SYMBOL,
} from './quickjs-sandbox.js';
import type { ResourceErrorCode, ResourceMetadata } from './resource-broker.js';
import { SharedBufferResourceClient } from './sab-channel.js';
import type { SandboxExecutionLimits } from './sandbox.js';
import { Workspace } from './workspace.js';

export interface WorkerPersistentBootData {
  readonly persistent: true;
  readonly resourceSab: SharedArrayBuffer;
}

export interface WorkerStartPayload {
  readonly scriptCode: string;
  readonly initialState: PresentationInitState;
  readonly limits?: SandboxExecutionLimits;
  readonly enforceResourceBroker: boolean;
  readonly useHostAllocateId?: boolean;
  readonly enableTemplateBridge?: boolean;
  readonly resourcePort: MessagePort;
  readonly resourceSab?: SharedArrayBuffer;
  readonly directResourceReads?: readonly string[];
  readonly simulateHangMs?: number;
  readonly failOnMutationNumber?: number;
}

export interface SerializedWorkerError {
  readonly name: string;
  readonly message: string;
  readonly stack?: string;
  readonly code?: string;
  readonly resourceCode?: ResourceErrorCode;
  readonly resourceUri?: string;
  readonly symbol?: string;
  readonly alternative?: string;
  readonly objectId?: string;
  readonly handleKind?: string;
  readonly actualKind?: string;
  readonly targetCast?: string;
  readonly timeoutMs?: number;
  readonly memoryLimitBytes?: number;
  readonly lockReason?: string;
}

export type WorkerCompletionPayload =
  | {
      readonly ok: true;
      readonly mutations: readonly ScriptMutation[];
      readonly logs: readonly string[];
      readonly durationMs: number;
      readonly workerEnvKeys: readonly string[];
      readonly inspectedResources: Readonly<Record<string, ResourceMetadata>>;
    }
  | {
      readonly ok: false;
      readonly error: SerializedWorkerError;
      readonly locked: boolean;
      readonly lockReason: string | null;
      readonly logs: readonly string[];
      readonly durationMs: number;
      readonly workerEnvKeys: readonly string[];
      readonly inspectedResources: Readonly<Record<string, ResourceMetadata>>;
    };

function serializeError(err: unknown): SerializedWorkerError {
  if (!(err instanceof Error)) {
    return {
      name: 'Error',
      message: desensitizeHostPaths(String(err)),
    };
  }
  const extra = err as unknown as Record<string, unknown>;
  return {
    name: err.name,
    message: desensitizeHostPaths(err.message),
    ...(err.stack ? { stack: desensitizeHostPaths(err.stack) } : {}),
    ...(typeof extra['code'] === 'string' ? { code: extra['code'] } : {}),
    ...(typeof extra['uri'] === 'string'
      ? {
          resourceUri: extra['uri'],
          resourceCode: (extra['code'] as ResourceErrorCode | undefined) ?? 'RESOURCE_ACCESS_DENIED',
        }
      : {}),
    ...(typeof extra['symbol'] === 'string' ? { symbol: extra['symbol'] } : {}),
    ...(typeof extra['alternative'] === 'string' ? { alternative: extra['alternative'] } : {}),
    ...(typeof extra['objectId'] === 'string' ? { objectId: extra['objectId'] } : {}),
    ...(typeof extra['handleKind'] === 'string' ? { handleKind: extra['handleKind'] } : {}),
    ...(typeof extra['actualKind'] === 'string' ? { actualKind: extra['actualKind'] } : {}),
    ...(typeof extra['targetCast'] === 'string' ? { targetCast: extra['targetCast'] } : {}),
    ...(typeof extra['timeoutMs'] === 'number' ? { timeoutMs: extra['timeoutMs'] } : {}),
    ...(typeof extra['memoryLimitBytes'] === 'number'
      ? { memoryLimitBytes: extra['memoryLimitBytes'] }
      : {}),
    ...(typeof extra['lockReason'] === 'string' ? { lockReason: extra['lockReason'] } : {}),
  };
}

async function executeWorkerJob(
  payload: WorkerStartPayload,
  defaultSab?: SharedArrayBuffer,
): Promise<WorkerCompletionPayload> {
  const workerEnvKeys = Object.keys(process.env);
  const startMs = Date.now();
  const inspectedResources: Record<string, ResourceMetadata> = {};
  let logs: readonly string[] = [];

  const sab = payload.resourceSab ?? defaultSab;
  if (!sab) {
    throw new Error('Isolated Worker job missing SharedArrayBuffer channel.');
  }

  const timeoutMs = payload.limits?.timeoutMs ?? DEFAULT_SANDBOX_TIMEOUT_MS;
  const sabClient = new SharedBufferResourceClient(payload.resourcePort, sab, timeoutMs);

  let seq = 1;
  let commitAttempts = 0;
  const localApplied: ScriptMutation[] = [];

  const localReplica: HostMutationPort = {
    getInitialState: () => payload.initialState,
    allocateId: (prefix) =>
      payload.useHostAllocateId ? sabClient.allocateIdSync(prefix) : `${prefix}_w_${seq++}`,
    commitMutation: (mutation) => {
      commitAttempts += 1;
      if (
        payload.failOnMutationNumber !== undefined &&
        commitAttempts === payload.failOnMutationNumber
      ) {
        throw new Error('Simulated mid-write failure inside isolated Worker replica');
      }
      localApplied.push(mutation);
    },
    ...(payload.enableTemplateBridge
      ? {
          listTemplates: (kind) => sabClient.listTemplatesSync(kind),
          inspectTemplate: (kind, id) => sabClient.inspectTemplateSync(kind, id),
        }
      : {}),
  };

  const workspace = new Workspace(localReplica);

  try {
    if (payload.simulateHangMs !== undefined && payload.simulateHangMs > 0) {
      const hangSab = new SharedArrayBuffer(4);
      Atomics.wait(new Int32Array(hangSab), 0, 0, payload.simulateHangMs);
    }

    if (payload.directResourceReads) {
      for (const uri of payload.directResourceReads) {
        const { bytes, metadata } = sabClient.readAndInspectSync(uri);
        inspectedResources[uri] = {
          ...metadata,
          byteLength: bytes.byteLength,
        };
      }
    }

    const preValidate = payload.enforceResourceBroker
      ? (mutation: ScriptMutation): void => {
          if (mutation.type === 'insert_image' || mutation.type === 'replace_image') {
            const { bytes, metadata } = sabClient.readAndInspectSync(mutation.sourceUri);
            inspectedResources[mutation.sourceUri] = {
              ...metadata,
              byteLength: bytes.byteLength,
            };
          }
        }
      : undefined;

    const hostPort = workspace.createHostPort(preValidate);
    const slidesApp = createSlidesApp(hostPort);
    Object.defineProperty(slidesApp, WORKSPACE_HEALTH_GUARD_SYMBOL, {
      value: () => workspace.assertNotLocked(),
      enumerable: false,
      configurable: false,
    });

    if (payload.scriptCode.trim().length > 0) {
      const executor = await createQuickJsSandboxExecutor();
      const report = executor.executeSync(payload.scriptCode, slidesApp, payload.limits);
      logs = report.logs;
    }

    // Throws WorkspaceLockedError even if guest JS caught and swallowed a mid-write exception!
    const mutations = workspace.exportMutations();

    return {
      ok: true,
      mutations,
      logs,
      durationMs: Math.max(0, Date.now() - startMs),
      workerEnvKeys,
      inspectedResources,
    };
  } catch (err) {
    workspace.lock(err);
    return {
      ok: false,
      error: serializeError(err),
      locked: workspace.isLocked(),
      lockReason: workspace.getLockReason(),
      logs,
      durationMs: Math.max(0, Date.now() - startMs),
      workerEnvKeys,
      inspectedResources,
    };
  } finally {
    payload.resourcePort.close();
  }
}

function isPersistentBootData(raw: unknown): raw is WorkerPersistentBootData {
  return Boolean(
    raw && typeof raw === 'object' && (raw as { persistent?: unknown }).persistent === true,
  );
}

async function runWorkerMain(): Promise<void> {
  if (isPersistentBootData(workerData)) {
    const sharedSab = workerData.resourceSab;
    // Pre-warm QuickJS-ng WASM singleton once inside this env:{} Worker thread.
    await createQuickJsSandboxExecutor();
    parentPort?.on('message', (job: WorkerStartPayload) => {
      void executeWorkerJob(job, sharedSab)
        .then((response) => {
          parentPort?.postMessage(response);
        })
        .catch((err) => {
          parentPort?.postMessage({
            ok: false,
            error: serializeError(err),
            locked: true,
            lockReason: err instanceof Error ? err.message : String(err),
            logs: [],
            durationMs: 0,
            workerEnvKeys: Object.keys(process.env),
            inspectedResources: {},
          } satisfies WorkerCompletionPayload);
        });
    });
    return;
  }

  const payload = workerData as WorkerStartPayload;
  const response = await executeWorkerJob(payload);
  parentPort?.postMessage(response);
}

void runWorkerMain();
