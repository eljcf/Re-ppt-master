import {
  createBlankPptxBytes,
  OoxmlDocumentAdapter,
  type OoxmlPackageSnapshot,
  OoxmlWorkspaceReplica,
  parsePptxToSnapshot,
} from '@re-ppt-master/adapter-ooxml';
import type { ScriptMutation, TemplateAssetKind, TemplateContractDetail, TemplateSummary } from '@re-ppt-master/script-api';
import type { SlideTreePresentationNode } from '@re-ppt-master/slidetree';
import {
  executeSlideScript,
  type ExecuteSlideScriptResult,
  type SandboxExecutionLimits,
  type SandboxExecutorPort,
} from './sandbox.js';

export type DeckSnapshotState = OoxmlPackageSnapshot;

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
  readonly storage?: DeckSessionStoragePort;
  readonly sandbox?: SandboxExecutorPort;
}): Promise<ExecuteSlideScriptResult & { readonly slideTree: SlideTreePresentationNode }> {
  const storage = params.storage ?? {};
  const adapter = new OoxmlDocumentAdapter();
  const destinationPath = params.outputPath ?? params.targetPath;
  const hasMockStorage = Boolean(storage.loadSnapshot || storage.saveSnapshot);

  let baseSnapshot: DeckSnapshotState;
  if (params.mode === 'edit') {
    if (storage.loadSnapshot) {
      baseSnapshot = await storage.loadSnapshot(params.targetPath);
    } else if (storage.saveSnapshot) {
      // Unit test mock mode where only `saveSnapshot` was supplied without a real file on disk
      baseSnapshot = createEmptyDeckSnapshot(params.targetPath, params.canvasSizePt);
    } else {
      baseSnapshot = await adapter.loadSnapshot(params.targetPath);
    }
  } else {
    baseSnapshot = createEmptyDeckSnapshot(destinationPath, params.canvasSizePt);
  }

  const replica = adapter.createReplica(baseSnapshot);
  const portWithCatalog = {
    getInitialState: () => replica.getInitialState(),
    allocateId: (prefix: 's' | 'e' | 'f') => replica.allocateId(prefix),
    commitMutation: (mutation: ScriptMutation) => replica.commitMutation(mutation),
    ...(storage.listTemplates ? { listTemplates: storage.listTemplates } : {}),
    ...(storage.inspectTemplate ? { inspectTemplate: storage.inspectTemplate } : {}),
  };

  const result = await executeSlideScript({
    scriptCode: params.scriptCode,
    replicaPort: portWithCatalog,
    ...(params.sandbox !== undefined ? { sandbox: params.sandbox } : {}),
    options: {
      dryRun: params.dryRun === true,
      ...(params.limits !== undefined ? { limits: params.limits } : {}),
    },
    pushTarget: {
      saveAndVerifyReadback: async (mutations) => {
        if (storage.materializeReplicaBeforeSave) {
          await storage.materializeReplicaBeforeSave(replica, mutations, {
            targetPath: params.targetPath,
            outputPath: destinationPath,
            mode: params.mode,
            allowDirs: params.allowDirs,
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
    },
  });

  return {
    ...result,
    slideTree: replica.toSlideTree(),
  };
}
