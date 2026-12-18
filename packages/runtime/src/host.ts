import { dirname, resolve } from 'node:path';
import {
  createBlankPptxBytes,
  OoxmlDocumentAdapter,
  type OoxmlPackageSnapshot,
  OoxmlWorkspaceReplica,
  parsePptxToSnapshot,
} from '@re-ppt-master/adapter-ooxml';
import { FileSystemTemplateCatalog } from '@re-ppt-master/compiler-svg';
import type {
  ScriptMutation,
  TemplateAssetKind,
  TemplateContractDetail,
  TemplateSummary,
} from '@re-ppt-master/script-api';
import type { SlideTreePresentationNode } from '@re-ppt-master/slidetree';
import { ResourceBroker } from './resource-broker.js';
import {
  executeSlideScript,
  type ExecuteSlideScriptResult,
  type SandboxExecutionLimits,
  type SandboxExecutorPort,
} from './sandbox.js';
import {
  hasTrackBMutations,
  materializeTrackBMutationsOnReplica,
} from './track-b-materializer.js';
import { executeInIsolatedWorker } from './worker-sandbox.js';
import type { WorkspacePushTarget } from './workspace.js';

export type DeckSnapshotState = OoxmlPackageSnapshot;

export type SandboxIsolationMode = 'worker' | 'in-process';

export interface DeckTemplateCatalogPort {
  readonly listTemplates?: (kind?: TemplateAssetKind) => TemplateSummary[];
  readonly inspectTemplate?: (kind: TemplateAssetKind, id: string) => TemplateContractDetail;
}

export interface DeckSessionStoragePort extends DeckTemplateCatalogPort {
  readonly loadSnapshot?: (filePath: string) => Promise<DeckSnapshotState>;
  readonly saveSnapshot?: (filePath: string, snapshot: DeckSnapshotState) => Promise<void>;
  /**
   * Optional Layer 3 generation/asset materializer invoked inside the atomic commit transaction
   * before `saveAndVerifyReadback` writes `.tmp` and verifies OPC integrity.
   */
  readonly materializeReplicaBeforeSave?: (
    replica: OoxmlWorkspaceReplica,
    mutations: readonly ScriptMutation[],
    context: {
      readonly targetPath: string;
      readonly outputPath: string;
      readonly mode: 'edit' | 'build';
      readonly allowDirs?: readonly string[];
    },
  ) => Promise<void>;
}

let sharedTemplateCatalog: FileSystemTemplateCatalog | undefined;
function getSharedTemplateCatalog(): FileSystemTemplateCatalog {
  if (!sharedTemplateCatalog) {
    sharedTemplateCatalog = new FileSystemTemplateCatalog();
  }
  return sharedTemplateCatalog;
}

/**
 * Resolves the production sandbox isolation mode for `runDeckScriptSession`.
 * Defaults to strong `worker` isolation (`env: {}` Worker + SAB/Atomics.wait + hard `worker.terminate()`),
 * and can be overridden explicitly via `isolation` param or `REPPT_SANDBOX_ISOLATION=in-process|worker`.
 */
export function resolveSandboxIsolationMode(
  explicitMode?: SandboxIsolationMode,
): SandboxIsolationMode {
  if (explicitMode === 'worker' || explicitMode === 'in-process') {
    return explicitMode;
  }
  const envRaw = process.env.REPPT_SANDBOX_ISOLATION?.trim().toLowerCase();
  if (envRaw === 'in-process' || envRaw === 'main' || envRaw === 'main-thread') {
    return 'in-process';
  }
  return 'worker';
}

export function createEmptyDeckSnapshot(
  id: string,
  options?: { widthPt?: number; heightPt?: number },
): DeckSnapshotState {
  const blankBytes = createBlankPptxBytes({
    widthPt: options?.widthPt ?? 960,
    heightPt: options?.heightPt ?? 540,
  });
  return parsePptxToSnapshot(blankBytes, id);
}

export async function inspectDeckSlideTree(
  filePath: string,
  storage: DeckSessionStoragePort = {},
): Promise<SlideTreePresentationNode> {
  const adapter = new OoxmlDocumentAdapter();
  const snapshot = storage.loadSnapshot
    ? await storage.loadSnapshot(filePath)
    : await adapter.loadSnapshot(filePath);
  const replica = new OoxmlWorkspaceReplica(snapshot);
  return replica.toSlideTree();
}

export async function runDeckScriptSession(params: {
  readonly targetPath: string;
  readonly outputPath?: string;
  readonly scriptCode: string;
  readonly mode: 'edit' | 'build';
  readonly canvasSizePt?: { widthPt: number; heightPt: number };
  readonly dryRun?: boolean;
  readonly allowDirs?: readonly string[];
  readonly limits?: SandboxExecutionLimits;
  /** Sandbox isolation mode (`worker` default: env:{} Worker + SAB + hard terminate; or `in-process`). */
  readonly isolation?: SandboxIsolationMode;
  readonly storage?: DeckSessionStoragePort;
  readonly sandbox?: SandboxExecutorPort;
}): Promise<ExecuteSlideScriptResult & { readonly slideTree: SlideTreePresentationNode }> {
  const storage = params.storage ?? {};
  const adapter = new OoxmlDocumentAdapter();
  const destinationPath = params.outputPath ?? params.targetPath;
  const hasMockStorage = Boolean(storage.loadSnapshot || storage.saveSnapshot);
  const catalog = getSharedTemplateCatalog();

  let baseSnapshot: DeckSnapshotState;
  if (params.mode === 'edit') {
    if (storage.loadSnapshot) {
      baseSnapshot = await storage.loadSnapshot(params.targetPath);
    } else if (storage.saveSnapshot) {
      baseSnapshot = createEmptyDeckSnapshot(params.targetPath, params.canvasSizePt);
    } else {
      baseSnapshot = await adapter.loadSnapshot(params.targetPath);
    }
  } else {
    baseSnapshot = createEmptyDeckSnapshot(destinationPath, params.canvasSizePt);
  }

  const broker = new ResourceBroker({
    targetFilePath: params.targetPath,
    allowDirs: [dirname(resolve(destinationPath)), ...(params.allowDirs ?? [])],
    includeBuiltinTemplates: true,
  });

  const replica = adapter.createReplica(
    baseSnapshot,
    hasMockStorage
      ? undefined
      : {
          resourceResolver: (uri) => broker.readWhitelistedBytesSync(uri),
        },
  );

  const portWithCatalog = {
    getInitialState: () => replica.getInitialState(),
    allocateId: (prefix: 's' | 'e' | 'f') => replica.allocateId(prefix),
    commitMutation: (mutation: ScriptMutation) => replica.commitMutation(mutation),
    listTemplates: storage.listTemplates ?? ((kind) => catalog.listTemplates(kind)),
    inspectTemplate: storage.inspectTemplate ?? ((kind, id) => catalog.inspectTemplate(kind, id)),
  };

  const pushTarget: WorkspacePushTarget = {
    saveAndVerifyReadback: async (mutations) => {
      if (storage.materializeReplicaBeforeSave) {
        await storage.materializeReplicaBeforeSave(replica, mutations, {
          targetPath: params.targetPath,
          outputPath: destinationPath,
          mode: params.mode,
          allowDirs: params.allowDirs,
        });
      } else if (!hasMockStorage && hasTrackBMutations(mutations)) {
        await materializeTrackBMutationsOnReplica(replica, mutations, {
          mode: params.mode,
          catalog,
        });
      }

      if (hasMockStorage) {
        const exported = replica.exportPackageSnapshot();
        if (storage.saveSnapshot) {
          await storage.saveSnapshot(destinationPath, exported);
        }
        const integrity = replica.verifyIntegrity();
        return {
          slideCount: integrity.slideCount,
          integrityValid: integrity.valid,
        };
      }

      const report = await adapter.saveAndVerifyReadback(destinationPath, replica);
      return {
        slideCount: report.slideCount,
        integrityValid: report.valid,
      };
    },
  };

  const useWorkerIsolation =
    params.sandbox === undefined && resolveSandboxIsolationMode(params.isolation) === 'worker';

  if (useWorkerIsolation) {
    const workerRes = await executeInIsolatedWorker({
      scriptCode: params.scriptCode,
      replicaPort: portWithCatalog,
      pushTarget,
      dryRun: params.dryRun === true,
      ...(hasMockStorage ? {} : { resourceBroker: broker }),
      ...(params.limits !== undefined ? { limits: params.limits } : {}),
    });

    if (!workerRes.pushResult) {
      throw new Error('Isolated Worker session completed without Workspace push result.');
    }

    return {
      ...workerRes.pushResult,
      logs: workerRes.logs,
      durationMs: workerRes.durationMs,
      slideTree: replica.toSlideTree(),
    };
  }

  const result = await executeSlideScript({
    scriptCode: params.scriptCode,
    replicaPort: portWithCatalog,
    ...(params.sandbox !== undefined ? { sandbox: params.sandbox } : {}),
    ...(hasMockStorage ? {} : { resourceBridge: broker }),
    options: {
      dryRun: params.dryRun === true,
      ...(params.limits !== undefined ? { limits: params.limits } : {}),
    },
    pushTarget,
  });

  return {
    ...result,
    slideTree: replica.toSlideTree(),
  };
}
