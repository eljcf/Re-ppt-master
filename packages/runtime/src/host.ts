import {
  type OoxmlPackageSnapshot,
  OoxmlWorkspaceReplica,
} from '@re-ppt-master/adapter-ooxml';
import type { SlideTreePresentationNode } from '@re-ppt-master/slidetree';
import {
  executeSlideScript,
  type ExecuteSlideScriptResult,
  type SandboxExecutorPort,
} from './sandbox.js';

export type DeckSnapshotState = OoxmlPackageSnapshot;

export interface DeckSessionStoragePort {
  readonly loadSnapshot?: (filePath: string) => Promise<DeckSnapshotState>;
  readonly saveSnapshot?: (filePath: string, snapshot: DeckSnapshotState) => Promise<void>;
}

export function createEmptyDeckSnapshot(id: string): DeckSnapshotState {
  return {
    presentation: {
      id,
      widthPt: 960,
      heightPt: 540,
      slides: [],
    },
    relationshipsByPart: {},
    preservedOpaqueParts: [],
  };
}

export async function inspectDeckSlideTree(
  filePath: string,
  storage: DeckSessionStoragePort = {},
): Promise<SlideTreePresentationNode> {
  const snapshot = storage.loadSnapshot
    ? await storage.loadSnapshot(filePath)
    : createEmptyDeckSnapshot(filePath);
  const replica = new OoxmlWorkspaceReplica(snapshot);
  return replica.toSlideTree();
}

export async function runDeckScriptSession(params: {
  readonly targetPath: string;
  readonly scriptCode: string;
  readonly mode: 'edit' | 'build';
  readonly dryRun?: boolean;
  readonly storage?: DeckSessionStoragePort;
  readonly sandbox?: SandboxExecutorPort;
}): Promise<ExecuteSlideScriptResult> {
  const storage = params.storage ?? {};
  const baseSnapshot =
    params.mode === 'edit' && storage.loadSnapshot
      ? await storage.loadSnapshot(params.targetPath)
      : createEmptyDeckSnapshot(params.targetPath);

  const replica = new OoxmlWorkspaceReplica(baseSnapshot);
  return executeSlideScript({
    scriptCode: params.scriptCode,
    replicaPort: replica,
    ...(params.sandbox !== undefined ? { sandbox: params.sandbox } : {}),
    options: { dryRun: params.dryRun === true },
    pushTarget: {
      saveAndVerifyReadback: async () => {
        const exported = replica.exportPackageSnapshot();
        if (storage.saveSnapshot) {
          await storage.saveSnapshot(params.targetPath, exported);
        }
        const integrity = replica.verifyIntegrity();
        return {
          slideCount: integrity.slideCount,
          integrityValid: integrity.valid,
        };
      },
    },
  });
}
