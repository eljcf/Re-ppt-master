import type { BoundsPt } from '@re-ppt-master/script-api';
import {
  type BatchSvgDeckCompileOutput,
  type BatchSvgDeckCompileRequest,
  SubprocessPythonBridgeTransport,
} from './python-bridge.js';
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
 * Decouples Phase-1 `upstream/ppt-master` Python subprocess bridge from Phase-2 pure TS compiler.
 */
export interface SvgCompilerPort {
  readonly backend: CompilerBackendKind;
  inspectQuality(svgMarkup: string): readonly SvgQualityDiagnostic[];
  compile(input: SvgCompileInput): Promise<CompiledDrawingMlOutput>;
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
 * Mandatory flags & env for Phase-1 subprocess bridge so read-only `upstream/ppt-master`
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
  const diagnostics: SvgQualityDiagnostic[] = [];
  const trimmed = svgMarkup.trim();
  if (!trimmed.startsWith('<svg') && !trimmed.startsWith('<g')) {
    diagnostics.push({
      severity: 'error',
      code: 'INVALID_SVG_ROOT',
      message: 'SVG fragment must start with <svg> or <g> root element.',
    });
    return diagnostics;
  }
  if (trimmed.startsWith('<svg') && !/\bviewBox\s*=/i.test(trimmed)) {
    diagnostics.push({
      severity: 'warning',
      code: 'MISSING_VIEWBOX',
      message: 'Root <svg> has no explicit viewBox; pt coordinate scaling will use width/height attributes.',
    });
  }
  return diagnostics;
}

/**
 * Phase-1 adapter skeleton: delegates complex SVG/chart/OMML/animation compilation to
 * read-only `upstream/ppt-master` Python `svg_to_pptx` kernel over a structured JSON-stdio transport.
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

/**
 * Phase-2 evolution target: zero-Python pure TypeScript SVG -> DrawingML compiler
 * implementing the exact same `SvgCompilerPort` contract.
 */
export class NativeTsSvgCompiler implements SvgCompilerPort {
  public readonly backend: CompilerBackendKind = 'native-ts';

  public inspectQuality(svgMarkup: string): readonly SvgQualityDiagnostic[] {
    return inspectSvgMarkupBaseline(svgMarkup);
  }

  public async compile(input: SvgCompileInput): Promise<CompiledDrawingMlOutput> {
    const diagnostics = inspectSvgMarkupBaseline(input.svgMarkup);
    if (diagnostics.some((d) => d.severity === 'error')) {
      throw new Error(
        `NativeTsSvgCompiler quality check failed: ${diagnostics.map((d) => d.message).join('; ')}`,
      );
    }

    return {
      backend: 'native-ts',
      shapeTreeXml: '<p:grpSp><!-- Native TS DrawingML skeleton --></p:grpSp>',
      embeddedMediaUris: [],
      diagnostics,
    };
  }
}
