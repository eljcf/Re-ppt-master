export {
  collectCandidateRepoRoots,
  resolvePythonExecutable,
  resolveTemplatesRootDir,
  resolveUpstreamRootDir,
} from './paths.js';

export {
  type BrandTemplateMeta,
  BUILTIN_BRAND_TEMPLATES,
  type DeckTemplateMeta,
  FileSystemTemplateCatalog,
  type FileSystemTemplateCatalogOptions,
  type LayoutSlotMeta,
  type LayoutTemplateMeta,
  type TemplateCatalogPort,
  type TemplateCategory,
  type TemplateMetadata,
  type TemplateRegistryPort,
} from './templates.js';

export {
  type BatchSvgDeckCompileOutput,
  type BatchSvgDeckCompileRequest,
  type BatchSvgSlideCompileOutput,
  type BatchSvgSlideInput,
  compileSlidesToPptx,
  normalizeSlideSvgMarkup,
  resolveCanvasDimensionsPx,
  type SubprocessPythonBridgeOptions,
  SubprocessPythonBridgeTransport,
} from './python-bridge.js';

export {
  boundsPtToSvgPx,
  injectOverlayGroupsIntoSlideSvg,
  ptToSvgPx,
  renderFormulaGroupSvg,
  renderNativeChartGroupSvg,
  renderStructuredSlideSvg,
  type RenderStructuredSlideInput,
  type ResolvedDeckVisualTheme,
  resolveDeckVisualTheme,
  type SvgRectPx,
  wrapTextToLines,
} from './synthesizer.js';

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
