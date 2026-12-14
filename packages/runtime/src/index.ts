export {
  Workspace,
  WorkspaceLockedError,
  type WorkspacePushOptions,
  type WorkspacePushResult,
  type WorkspacePushTarget,
  type WorkspaceState,
  WorkspaceStateError,
} from './workspace.js';

export {
  ControlledStubSandboxExecutor,
  executeSlideScript,
  type ExecuteSlideScriptParams,
  type ExecuteSlideScriptResult,
  type ResourceWhitelistBridgePort,
  type SandboxExecutionLimits,
  type SandboxExecutionReport,
  type SandboxExecutorPort,
} from './sandbox.js';

export {
  createEmptyDeckSnapshot,
  type DeckSessionStoragePort,
  type DeckSnapshotState,
  inspectDeckSlideTree,
  runDeckScriptSession,
} from './host.js';
