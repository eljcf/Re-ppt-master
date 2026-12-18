export {
  Workspace,
  WorkspaceAbortedError,
  type WorkspaceLifecyclePhase,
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
  createQuickJsSandboxExecutor,
  DEFAULT_SANDBOX_MAX_STACK_SIZE_BYTES,
  DEFAULT_SANDBOX_MEMORY_LIMIT_BYTES,
  DEFAULT_SANDBOX_TIMEOUT_MS,
  desensitizeHostPaths,
  formatGuestOnlyStack,
  getQuickJsModuleSingleton,
  MAX_SANDBOX_CONSOLE_CHARS,
  QuickJsSandboxExecutor,
  SandboxMemoryLimitError,
  SandboxRuntimeError,
  SandboxTimeoutError,
} from './quickjs-sandbox.js';

export {
  DEFAULT_MAX_RESOURCE_BYTES,
  ResourceAccessError,
  ResourceBroker,
  type ResourceBrokerOptions,
  type ResourceErrorCode,
  type ResourceMetadata,
  sniffImageHeader,
} from './resource-broker.js';

export {
  attachResourceBrokerToSabPort,
  createResourceSharedArrayBuffer,
  disposeIsolatedWorkerPool,
  executeInIsolatedWorker,
  type IsolatedWorkerExecuteParams,
  type IsolatedWorkerExecuteResult,
  SharedBufferResourceClient,
} from './worker-sandbox.js';

export {
  createEmptyDeckSnapshot,
  type DeckSessionStoragePort,
  type DeckSnapshotState,
  type DeckTemplateCatalogPort,
  inspectDeckSlideTree,
  resolveSandboxIsolationMode,
  runDeckScriptSession,
  type SandboxIsolationMode,
} from './host.js';

export {
  hasTrackBMutations,
  materializeTrackBMutationsOnReplica,
} from './track-b-materializer.js';

export {
  type FallbackOperationName,
  type FallbackOperationSchema,
  listFallbackOperationSchemas,
  renderSlideTreePageToPngBytes,
  resolveFallbackOperationSchema,
  runFallbackOperation,
  type RunFallbackOperationParams,
  type RunFallbackOperationResult,
} from './fallback.js';
