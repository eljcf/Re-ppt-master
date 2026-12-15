export {
  ANGLE_UNITS_PER_DEG,
  type AuxiliaryPackagePart,
  type CompiledNativeObjectResult,
  EMU_PER_SVG_PX,
  escapeXmlAttr,
  escapeXmlText,
  fontPxToHundredthsPt,
  type NativeIdAllocator,
  type NativeObjectCompilerHooks,
  normalizeHex6,
  pxToEmu,
  readCompilerAssetUtf8,
  resolveCompilerAssetPath,
  type SlideRelationshipSpec,
} from './types.js';

export {
  buildPresetGeomXml,
  CONNECTOR_PRESET_SHAPE_NAMES,
  evaluateDrawingMlFormula,
  evaluatePresetGeometry,
  getPresetShapeDefinition,
  isValidPresetShapeName,
  listPresetShapeNames,
  type EvaluatedPresetGeometry,
} from './shapes/preset-shapes.js';

export {
  type AffineMatrix,
  applyMatrix,
  buildRoundRectCustGeomXml,
  decomposeTransformForRect,
  formatXfrmAttributes,
  multiplyMatrix,
  parseSvgPoints,
  parseTransformAttr,
  pathCommandsToCustomGeomXml,
} from './drawingml/svg-path.js';

export {
  computeBaselineTopPx,
  computeRunsBaselineOffsetPx,
  detectTextLang,
  estimateTextWidthPx,
  isCjkChar,
  resolveFontFamilyPair,
} from './drawingml/text-metrics.js';

export {
  collectDefsRegistry,
  type DefsRegistry,
} from './drawingml/styles.js';

export {
  convertSvgDomToDrawingMl,
  createDefaultNativeIdAllocator,
} from './drawingml/elements.js';

export {
  type CompiledSlideResult,
  compileSingleSlideSvg,
  type CompileSingleSlideOptions,
  type PackageCompiledSlidesOptions,
  packageCompiledSlidesToPptx,
  type PackageSlideDescriptor,
  type PackageSlideInput,
  type ThemeColorOverrides,
  type ThemeColorSlotName,
} from './drawingml/slide-compiler.js';

export { compileSemanticTableToDrawingMl } from './tables/semantic-table.js';

export {
  compileFormulaObjectToDrawingMl,
  compileLatexToInlineOmml,
  compileLatexToOmml,
  type FormulaOmmlStyle,
} from './formula/latex-to-omml.js';

export {
  type AnimationCategory,
  type AnimationPresetInfo,
  type AnimationTargetsMap,
  buildSlideTimingXml,
  listAnimationPresets,
  resolveAnimationPreset,
  type ResolvedAnimationPreset,
  type SlideAnimationInput,
} from './motion/animations.js';

export {
  buildSlideTransitionXml,
  listSupportedTransitions,
  resolveTransitionEffect,
  type ResolvedTransitionEffect,
  type SlideTransitionInput,
  type TransitionCategory,
  type TransitionDefinition,
} from './motion/transitions.js';

export {
  compileNativeChartToDrawingMl,
  normalizeNativeChartType,
  SUPPORTED_NATIVE_CHART_TYPES,
} from './charts/chart-compiler.js';

export {
  type BooleanOpKind,
  type BooleanOperandShape,
  createGeometryBooleanEngine,
  createTextOutlineEngine,
  evaluateShapeBooleanOp,
  loadOptionalHarfBuzzWasm,
  loadOptionalPathKitWasm,
  type PathBooleanEnginePort,
  type TextOutlineEnginePort,
} from './boolean-outline/wasm-geometry.js';

export {
  inspectSvgQualityNative,
  measureTextWidthPx,
  type NativeSvgQualityIssue,
  type NativeSvgQualityMetrics,
  type NativeSvgQualityOptions,
  type NativeSvgQualityReport,
  type NativeSvgQualityRuleCode,
} from './quality/svg-quality.js';
