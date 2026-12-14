export type {
  BrandTemplateMeta,
  DeckTemplateMeta,
  LayoutSlotMeta,
  LayoutTemplateMeta,
  TemplateCategory,
  TemplateMetadata,
  TemplateRegistryPort,
} from './templates.js';

export {
  type CompiledDrawingMlOutput,
  type CompilerBackendKind,
  DEFAULT_PYTHON_BRIDGE_ARGS,
  DEFAULT_PYTHON_BRIDGE_ENV,
  inspectSvgMarkupBaseline,
  NativeTsSvgCompiler,
  PythonBridgeCompiler,
  type PythonBridgeRpcRequest,
  type PythonBridgeRpcResponse,
  type PythonBridgeTransportPort,
  type SvgCompileInput,
  type SvgCompilerPort,
  type SvgQualityDiagnostic,
} from './compiler.js';
