import type { BoundsPt } from '@re-ppt-master/script-api';
import {
  type BatchSvgDeckCompileOutput,
  type BatchSvgDeckCompileRequest,
  type BatchSvgSlideCompileOutput,
  normalizeSlideSvgMarkup,
  resolveCanvasDimensionsPx,
  SubprocessPythonBridgeTransport,
} from './python-bridge.js';
import {
  buildSlideTimingXml,
  buildSlideTransitionXml,
  compileFormulaObjectToDrawingMl,
  compileLatexToInlineOmml,
  compileNativeChartToDrawingMl,
  compileSemanticTableToDrawingMl,
  compileSingleSlideSvg,
  createDefaultNativeIdAllocator,
  inspectSvgQualityNative,
  type NativeIdAllocator,
  type NativeObjectCompilerHooks,
  packageCompiledSlidesToPptx,
  type PackageSlideDescriptor,
  type ThemeColorOverrides,
} from './native/index.js';
import type { BrandTemplateMeta } from './templates.js';

export type CompilerBackendKind = 'python-bridge' | 'native-ts';

export interface SvgQualityDiagnostic {
  readonly severity: 'error' | 'warning';
  readonly code:
    | 'INVALID_SVG_ROOT'
    | 'MISSING_VIEWBOX'
    | 'RASTER_FALLBACK_RISK'
    | 'TEXT_OVERFLOW_RISK'
    | 'BRIDGE_PROTOCOL_ERROR';
  readonly message: string;
}

export interface SvgCompileInput {
  readonly svgMarkup: string;
  readonly targetBoundsPt: BoundsPt;
  readonly brand?: BrandTemplateMeta;
  readonly preserveEditableCharts?: boolean;
  readonly preserveOmmlFormulas?: boolean;
  readonly preserveAnimations?: boolean;
}

export interface CompiledDrawingMlOutput {
  readonly backend: CompilerBackendKind;
  readonly shapeTreeXml: string;
  readonly embeddedMediaUris: readonly string[];
  readonly diagnostics: readonly SvgQualityDiagnostic[];
}

/**
 * Unified Layer 3 SVG -> Native DrawingML compiler contract.
 * Decouples Phase-1/2 `upstream/ppt-master` Python subprocess bridge from Phase-4 pure TS compiler.
 */
export interface SvgCompilerPort {
  readonly backend: CompilerBackendKind;
  inspectQuality(svgMarkup: string): readonly SvgQualityDiagnostic[];
  compile(input: SvgCompileInput): Promise<CompiledDrawingMlOutput>;
  compileSlidesToPptx?(request: BatchSvgDeckCompileRequest): Promise<BatchSvgDeckCompileOutput>;
}

export interface PythonBridgeRpcRequest {
  readonly protocolVersion: '1.0';
  readonly action: 'svg_to_drawingml';
  readonly payload: SvgCompileInput;
}

export interface PythonBridgeRpcResponse {
  readonly ok: boolean;
  readonly shapeTreeXml?: string;
  readonly embeddedMediaUris?: string[];
  readonly diagnostics?: SvgQualityDiagnostic[];
  readonly errorMessage?: string;
}

/**
 * Mandatory flags & env for Phase-1/2 subprocess bridge so read-only `upstream/ppt-master`
 * never writes `__pycache__` (which would trip upstream `attribution_guard.py` exit 78).
 */
export const DEFAULT_PYTHON_BRIDGE_ARGS = Object.freeze(['-B'] as const);
export const DEFAULT_PYTHON_BRIDGE_ENV = Object.freeze({
  PYTHONDONTWRITEBYTECODE: '1',
} as const);

export interface PythonBridgeTransportPort {
  readonly upstreamRootDir: string;
  readonly pythonExecutable?: string;
  /** Must default to `os.tmpdir()` so upstream directory stays 100% read-only. */
  readonly scratchTmpDir?: string;
  readonly timeoutMs?: number;
  invoke(request: PythonBridgeRpcRequest): Promise<PythonBridgeRpcResponse>;
  compileSlidesToPptx?(request: BatchSvgDeckCompileRequest): Promise<BatchSvgDeckCompileOutput>;
}

export function inspectSvgMarkupBaseline(svgMarkup: string): SvgQualityDiagnostic[] {
  const trimmed = svgMarkup.trim();
  if (!trimmed.startsWith('<svg') && !trimmed.startsWith('<g')) {
    return [
      {
        severity: 'error',
        code: 'INVALID_SVG_ROOT',
        message: 'SVG fragment must start with <svg> or <g> root element.',
      },
    ];
  }
  const report = inspectSvgQualityNative(trimmed);
  return [...report.diagnostics];
}

/**
 * Phase-1/2 adapter: delegates SVG/chart/OMML/animation compilation to read-only
 * `upstream/ppt-master` Python `svg_to_pptx` kernel over isolated `os.tmpdir()` subprocess transport.
 * Retained in Phase 4 for side-by-side Differential Gate verification.
 */
export class PythonBridgeCompiler implements SvgCompilerPort {
  public readonly backend: CompilerBackendKind = 'python-bridge';
  private readonly transport: PythonBridgeTransportPort;

  constructor(transport?: PythonBridgeTransportPort) {
    this.transport = transport ?? new SubprocessPythonBridgeTransport();
  }

  public inspectQuality(svgMarkup: string): readonly SvgQualityDiagnostic[] {
    return inspectSvgMarkupBaseline(svgMarkup);
  }

  public async compileSlidesToPptx(
    request: BatchSvgDeckCompileRequest,
  ): Promise<BatchSvgDeckCompileOutput> {
    if (this.transport.compileSlidesToPptx) {
      return this.transport.compileSlidesToPptx(request);
    }
    const fallbackSubprocess = new SubprocessPythonBridgeTransport({
      upstreamRootDir: this.transport.upstreamRootDir,
      pythonExecutable: this.transport.pythonExecutable,
      scratchTmpDir: this.transport.scratchTmpDir,
      timeoutMs: this.transport.timeoutMs,
    });
    return fallbackSubprocess.compileSlidesToPptx(request);
  }

  public async compile(input: SvgCompileInput): Promise<CompiledDrawingMlOutput> {
    const preDiagnostics = inspectSvgMarkupBaseline(input.svgMarkup);
    const hasFatalError = preDiagnostics.some((d) => d.severity === 'error');
    if (hasFatalError) {
      throw new Error(
        `SVG pre-compile quality check failed: ${preDiagnostics.map((d) => d.message).join('; ')}`,
      );
    }

    const response = await this.transport.invoke({
      protocolVersion: '1.0',
      action: 'svg_to_drawingml',
      payload: input,
    });

    if (!response.ok || response.shapeTreeXml === undefined) {
      throw new Error(
        `PythonBridgeCompiler failed: ${response.errorMessage ?? 'missing shapeTreeXml in response'}`,
      );
    }

    return {
      backend: 'python-bridge',
      shapeTreeXml: response.shapeTreeXml,
      embeddedMediaUris: response.embeddedMediaUris ?? [],
      diagnostics: [...preDiagnostics, ...(response.diagnostics ?? [])],
    };
  }
}

function createFullNativeHooks(options?: {
  readonly preserveEditableCharts?: boolean;
  readonly preserveOmmlFormulas?: boolean;
}): NativeObjectCompilerHooks {
  const preserveCharts = options?.preserveEditableCharts !== false;
  const preserveFormulas = options?.preserveOmmlFormulas !== false;

  return {
    compileTable: (payload, boundsPx, allocator) =>
      compileSemanticTableToDrawingMl(payload, boundsPx, allocator),
    ...(preserveCharts
      ? {
          compileChart: (payload, boundsPx, allocator) =>
            compileNativeChartToDrawingMl(payload, boundsPx, allocator),
        }
      : {}),
    ...(preserveFormulas
      ? {
          compileFormula: (payload, boundsPx, fallbackText, allocator) =>
            compileFormulaObjectToDrawingMl(payload, boundsPx, fallbackText, allocator),
          compileInlineFormula: (latex, style) => compileLatexToInlineOmml(latex, style),
        }
      : {}),
  };
}

function mapBrandToThemeOverrides(brand?: BrandTemplateMeta): ThemeColorOverrides | undefined {
  if (!brand) return undefined;
  return {
    dk1: brand.palette.textPrimaryHex,
    lt1: '#FFFFFF',
    dk2: brand.palette.secondaryHex,
    lt2: brand.palette.surfaceHex,
    accent1: brand.palette.primaryHex,
    accent2: brand.palette.accentHex,
    accent3: brand.palette.secondaryHex,
  };
}

/**
 * Phase-4 production compiler: 100% pure TypeScript + optional lazy WASM SVG -> Native DrawingML
 * compiler implementing the exact `SvgCompilerPort` contract with ZERO Python runtime dependency.
 *
 * Integrates:
 * - Slice 4A: 187 OOXML preset shapes + DrawingML paths/gradients/shadows/text-baseline + OPC packager
 * - Slice 4B: Semantic native `<a:tbl>` + LaTeX/mhchem OMML + 203 animation presets + 48 transitions
 * - Slice 4C: 22 Classic & ChartEx native charts + pure TS embedded `.xlsx` workbook writer
 * - Slice 4D: 6-op polygon boolean + optional WASM ports + pure TS `svg_quality` rules
 */
export class NativeTsSvgCompiler implements SvgCompilerPort {
  public readonly backend: CompilerBackendKind = 'native-ts';

  public inspectQuality(svgMarkup: string): readonly SvgQualityDiagnostic[] {
    return inspectSvgMarkupBaseline(svgMarkup);
  }

  public async compile(input: SvgCompileInput): Promise<CompiledDrawingMlOutput> {
    const diagnostics = this.inspectQuality(input.svgMarkup);
    if (diagnostics.some((d) => d.severity === 'error')) {
      throw new Error(
        `NativeTsSvgCompiler quality check failed: ${diagnostics
          .filter((d) => d.severity === 'error')
          .map((d) => d.message)
          .join('; ')}`,
      );
    }

    const normalizedSvg = normalizeSlideSvgMarkup(input.svgMarkup, {
      widthPx: 1280,
      heightPx: 720,
      targetBoundsPt: input.targetBoundsPt,
      defaultFontFamily: input.brand?.typography.bodyFont,
    });

    const compiled = compileSingleSlideSvg(normalizedSvg, {
      hooks: createFullNativeHooks({
        preserveEditableCharts: input.preserveEditableCharts,
        preserveOmmlFormulas: input.preserveOmmlFormulas,
      }),
      extractBackground: false,
      defaultWidthPx: 1280,
      defaultHeightPx: 720,
    });

    return {
      backend: 'native-ts',
      shapeTreeXml: compiled.shapeTreeXml,
      embeddedMediaUris: compiled.packageParts.map((p) => p.partUri),
      diagnostics,
    };
  }

  public async compileSlidesToPptx(
    request: BatchSvgDeckCompileRequest,
  ): Promise<BatchSvgDeckCompileOutput> {
    if (request.slides.length === 0) {
      throw new Error('compileSlidesToPptx requires at least 1 slide.');
    }

    const { widthPx, heightPx } = resolveCanvasDimensionsPx(request.canvas);
    const widthPt = Math.round((widthPx * 3) / 4);
    const heightPt = Math.round((heightPx * 3) / 4);
    const primaryLanguage = request.primaryLanguage ?? 'zh-CN';
    const defaultFont =
      request.brand?.typography.bodyFont ?? 'Arial, Microsoft YaHei, sans-serif';
    const preserveAnimations = request.preserveAnimations !== false;
    const runQuality = request.runQualityCheck !== false;

    const hooks = createFullNativeHooks({
      preserveEditableCharts: request.preserveEditableCharts,
      preserveOmmlFormulas: request.preserveOmmlFormulas,
    });

    // Shared package-wide media/chart/workbook counters so zero URI collisions occur across slides
    let sharedChartIdx = 0;
    let sharedChartExIdx = 0;
    let sharedWorkbookIdx = 0;
    let sharedMediaIdx = 0;

    const allDiagnostics: SvgQualityDiagnostic[] = [];
    const slideOutputs: BatchSvgSlideCompileOutput[] = [];
    const descriptors: PackageSlideDescriptor[] = [];
    const embeddedPartUriSet = new Set<string>();

    for (let i = 0; i < request.slides.length; i += 1) {
      const slideInput = request.slides[i]!;
      const slideNumber = i + 1;
      const slideId = slideInput.slideId ?? `s${slideNumber}`;
      const normalizedSvg = normalizeSlideSvgMarkup(slideInput.svgMarkup, {
        widthPx,
        heightPx,
        defaultFontFamily: defaultFont,
        lang: primaryLanguage,
      });

      const slideDiags: SvgQualityDiagnostic[] = [];
      if (runQuality) {
        const qualityReport = inspectSvgQualityNative(normalizedSvg);
        for (const err of qualityReport.errors) {
          if (err.code === 'MALFORMED_XML' || err.code === 'FORBIDDEN_ELEMENT' || err.code === 'FORBIDDEN_EVENT_HANDLER') {
            throw new Error(`Slide ${slideNumber} failed native SVG quality gate: ${err.message}`);
          }
          slideDiags.push({
            severity: 'warning',
            code: err.diagnosticCode,
            message: `[Slide ${slideNumber}] ${err.message}`,
          });
        }
        for (const warn of qualityReport.warnings) {
          slideDiags.push({
            severity: 'warning',
            code: warn.diagnosticCode,
            message: `[Slide ${slideNumber}] ${warn.message}`,
          });
        }
        allDiagnostics.push(...slideDiags);
      }

      const baseAlloc = createDefaultNativeIdAllocator();
      const allocator: NativeIdAllocator = {
        nextShapeId: () => baseAlloc.nextShapeId(),
        nextRelId: () => baseAlloc.nextRelId(),
        nextChartIndex: () => ++sharedChartIdx,
        nextChartExIndex: () => ++sharedChartExIdx,
        nextWorkbookIndex: () => ++sharedWorkbookIdx,
        nextMediaIndex: () => ++sharedMediaIdx,
      };

      const compiled = compileSingleSlideSvg(normalizedSvg, {
        allocator,
        hooks,
        extractBackground: true,
        defaultWidthPx: widthPx,
        defaultHeightPx: heightPx,
        primaryLanguage,
      });

      for (const part of compiled.packageParts) {
        if (
          part.partUri.startsWith('ppt/charts/') ||
          part.partUri.startsWith('ppt/embeddings/') ||
          part.partUri.startsWith('ppt/media/')
        ) {
          embeddedPartUriSet.add(part.partUri);
        }
      }

      const effectiveTransition = slideInput.transition ?? request.defaultTransition;
      const transitionXml =
        effectiveTransition && preserveAnimations
          ? (buildSlideTransitionXml(effectiveTransition) ?? undefined)
          : undefined;

      const timingXml =
        preserveAnimations && slideInput.animations && slideInput.animations.length > 0
          ? (buildSlideTimingXml(slideInput.animations, compiled.animTargets) ?? undefined)
          : undefined;

      descriptors.push({
        compiled,
        ...(slideInput.notes ? { notes: slideInput.notes } : {}),
        ...(slideInput.skipped ? { hidden: true } : {}),
        ...(transitionXml ? { transitionXml } : {}),
        ...(timingXml ? { timingXml } : {}),
      });

      slideOutputs.push({
        slideNumber,
        slideId,
        slidePartUri: `ppt/slides/slide${slideNumber}.xml`,
        shapeTreeXml: compiled.shapeTreeXml,
        diagnostics: slideDiags,
      });
    }

    const themeColors = mapBrandToThemeOverrides(request.brand);
    const pptxBytes = packageCompiledSlidesToPptx(descriptors, {
      widthPt,
      heightPt,
      primaryLanguage,
      ...(themeColors ? { themeColors } : {}),
    });

    return {
      pptxBytes,
      slides: slideOutputs,
      embeddedPartUris: [...embeddedPartUriSet].sort(),
      diagnostics: allDiagnostics,
    };
  }
}

export interface CompileSlidesDispatchOptions {
  readonly backend?: CompilerBackendKind;
  readonly upstreamRootDir?: string;
  readonly pythonExecutable?: string;
  readonly scratchTmpDir?: string;
  readonly timeoutMs?: number;
  readonly startDir?: string;
}

/**
 * Default Phase 4 deck compilation dispatcher.
 * Defaults to zero-Python `NativeTsSvgCompiler`; set `options.backend = 'python-bridge'` or
 * `REPPT_COMPILER_BACKEND=python-bridge` to run the legacy Python bridge for differential testing.
 */
export async function compileSlidesToPptxDefault(
  request: BatchSvgDeckCompileRequest,
  options?: CompileSlidesDispatchOptions,
): Promise<BatchSvgDeckCompileOutput> {
  const envBackend = process.env.REPPT_COMPILER_BACKEND?.trim().toLowerCase();
  const chosen: CompilerBackendKind =
    options?.backend ??
    (envBackend === 'python-bridge' ? 'python-bridge' : 'native-ts');

  if (chosen === 'python-bridge') {
    const transport = new SubprocessPythonBridgeTransport({
      upstreamRootDir: options?.upstreamRootDir,
      pythonExecutable: options?.pythonExecutable,
      scratchTmpDir: options?.scratchTmpDir,
      timeoutMs: options?.timeoutMs,
      startDir: options?.startDir,
    });
    return transport.compileSlidesToPptx(request);
  }

  const nativeCompiler = new NativeTsSvgCompiler();
  return nativeCompiler.compileSlidesToPptx(request);
}
