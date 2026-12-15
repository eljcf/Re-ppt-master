import { spawn } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type {
  BoundsPt,
  CanvasPresetName,
  ObjectAnimationSpec,
  SlideTransitionSpec,
} from '@re-ppt-master/script-api';
import {
  DEFAULT_PYTHON_BRIDGE_ARGS,
  DEFAULT_PYTHON_BRIDGE_ENV,
  type PythonBridgeRpcRequest,
  type PythonBridgeRpcResponse,
  type PythonBridgeTransportPort,
  type SvgQualityDiagnostic,
} from './compiler.js';
import { resolvePythonExecutable, resolveUpstreamRootDir } from './paths.js';
import type { BrandTemplateMeta } from './templates.js';

export interface BatchSvgSlideInput {
  readonly slideId?: string;
  readonly svgMarkup: string;
  readonly notes?: string;
  readonly skipped?: boolean;
  readonly transition?: SlideTransitionSpec;
  readonly animations?: readonly ObjectAnimationSpec[];
}

export interface BatchSvgDeckCompileRequest {
  readonly slides: readonly BatchSvgSlideInput[];
  readonly canvas?: CanvasPresetName | { readonly widthPt: number; readonly heightPt: number };
  readonly brand?: BrandTemplateMeta;
  readonly primaryLanguage?: string;
  readonly defaultTransition?: SlideTransitionSpec;
  readonly defaultAnimationMode?: string | null;
  readonly preserveEditableCharts?: boolean;
  readonly preserveOmmlFormulas?: boolean;
  readonly preserveAnimations?: boolean;
  readonly runQualityCheck?: boolean;
}

export interface BatchSvgSlideCompileOutput {
  readonly slideNumber: number;
  readonly slideId: string;
  readonly slidePartUri: string;
  readonly shapeTreeXml: string;
  readonly diagnostics: readonly SvgQualityDiagnostic[];
}

export interface BatchSvgDeckCompileOutput {
  readonly pptxBytes: Uint8Array;
  readonly slides: readonly BatchSvgSlideCompileOutput[];
  readonly embeddedPartUris: readonly string[];
  readonly diagnostics: readonly SvgQualityDiagnostic[];
}

export interface SubprocessPythonBridgeOptions {
  readonly upstreamRootDir?: string;
  readonly pythonExecutable?: string;
  readonly scratchTmpDir?: string;
  readonly timeoutMs?: number;
  readonly startDir?: string;
}

const CANVAS_PRESET_PX: Record<CanvasPresetName, readonly [number, number]> = {
  ppt169: [1280, 720],
  ppt43: [1024, 768],
  a4_landscape: [1123, 794],
  a4_portrait: [794, 1123],
  xiaohongshu: [1080, 1440],
};

export function resolveCanvasDimensionsPx(
  canvas?: CanvasPresetName | { readonly widthPt: number; readonly heightPt: number },
): { readonly widthPx: number; readonly heightPx: number } {
  if (!canvas) {
    return { widthPx: 1280, heightPx: 720 };
  }
  if (typeof canvas === 'string') {
    const dims = CANVAS_PRESET_PX[canvas] ?? CANVAS_PRESET_PX.ppt169;
    return { widthPx: dims[0], heightPx: dims[1] };
  }
  return {
    widthPx: Math.max(128, Math.round((canvas.widthPt * 4) / 3)),
    heightPx: Math.max(128, Math.round((canvas.heightPt * 4) / 3)),
  };
}

function roundCoord(value: number): number {
  return Math.round(value * 100) / 100;
}

const X_COORD_ATTRS = new Set(['x', 'width', 'x1', 'x2', 'cx', 'rx', 'dx']);
const Y_COORD_ATTRS = new Set(['y', 'height', 'y1', 'y2', 'cy', 'ry', 'dy']);
const SCALAR_COORD_ATTRS = new Set(['r', 'font-size', 'stroke-width', 'letter-spacing']);

function scaleSvgPathData(d: string, sx: number, sy: number): string {
  const tokenRe = /([AaCcHhLlMmQqSsTtVvZz])|([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)/g;
  const out: string[] = [];
  let cmd = '';
  let argIdx = 0;
  let m: RegExpExecArray | null;
  while ((m = tokenRe.exec(d)) !== null) {
    if (m[1]) {
      cmd = m[1];
      argIdx = 0;
      out.push(cmd);
      continue;
    }
    const val = Number(m[2]);
    if (!Number.isFinite(val)) {
      out.push(m[2] ?? '0');
      continue;
    }
    const upper = cmd.toUpperCase();
    let scaled = val;
    if (upper === 'H') {
      scaled = val * sx;
    } else if (upper === 'V') {
      scaled = val * sy;
    } else if (upper === 'A') {
      const slot = argIdx % 7;
      if (slot === 0) scaled = val * sx;
      else if (slot === 1) scaled = val * sy;
      else if (slot === 5) scaled = val * sx;
      else if (slot === 6) scaled = val * sy;
    } else {
      scaled = argIdx % 2 === 0 ? val * sx : val * sy;
    }
    argIdx += 1;
    out.push(String(roundCoord(scaled)));
  }
  return out.join(' ');
}

function rescaleSvgAttributesInBody(innerXml: string, sx: number, sy: number): string {
  const sAvg = (sx + sy) / 2;
  // Preserve <metadata>...</metadata> blocks verbatim while scaling SVG element attributes
  const segments = innerXml.split(/(<metadata\b[\s\S]*?<\/metadata>)/gi);
  return segments
    .map((segment) => {
      if (/^<metadata\b/i.test(segment)) {
        return segment;
      }
      return segment.replace(/<([A-Za-z][A-Za-z0-9:_-]*)([^>]*)>/g, (_full, tagName: string, attrs: string) => {
        const scaledAttrs = attrs.replace(
          /\b([A-Za-z_:][A-Za-z0-9_.:-]*)\s*=\s*(["'])([^"']*)\2/g,
          (attrFull, rawName: string, quote: string, rawVal: string) => {
            const name = rawName.toLowerCase();
            if (X_COORD_ATTRS.has(name) || Y_COORD_ATTRS.has(name) || SCALAR_COORD_ATTRS.has(name)) {
              const numMatch = /^\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))(?:px|pt)?\s*$/i.exec(rawVal);
              if (!numMatch?.[1]) {
                return attrFull;
              }
              const factor = X_COORD_ATTRS.has(name) ? sx : Y_COORD_ATTRS.has(name) ? sy : sAvg;
              return `${rawName}=${quote}${roundCoord(Number(numMatch[1]) * factor)}${quote}`;
            }
            if (name === 'data-pptx-bounds') {
              const nums = rawVal
                .trim()
                .split(/[\s,]+/)
                .map((n) => Number(n));
              if (nums.length === 4 && nums.every((n) => Number.isFinite(n))) {
                const scaled = [
                  roundCoord(nums[0]! * sx),
                  roundCoord(nums[1]! * sy),
                  roundCoord(nums[2]! * sx),
                  roundCoord(nums[3]! * sy),
                ];
                return `${rawName}=${quote}${scaled.join(' ')}${quote}`;
              }
              return attrFull;
            }
            if (name === 'points') {
              const nums = rawVal
                .trim()
                .split(/[\s,]+/)
                .filter(Boolean)
                .map((n) => Number(n));
              if (nums.length >= 2 && nums.every((n) => Number.isFinite(n))) {
                const pairs: string[] = [];
                for (let i = 0; i + 1 < nums.length; i += 2) {
                  pairs.push(`${roundCoord(nums[i]! * sx)},${roundCoord(nums[i + 1]! * sy)}`);
                }
                return `${rawName}=${quote}${pairs.join(' ')}${quote}`;
              }
              return attrFull;
            }
            if (name === 'd') {
              return `${rawName}=${quote}${scaleSvgPathData(rawVal, sx, sy)}${quote}`;
            }
            if (name === 'transform') {
              const translated = rawVal.replace(
                /translate\(\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+))(?:[\s,]+([+-]?(?:\d+(?:\.\d*)?|\.\d+)))?\s*\)/gi,
                (_m, tx: string, ty?: string) => {
                  const nTx = roundCoord(Number(tx) * sx);
                  const nTy = ty !== undefined ? roundCoord(Number(ty) * sy) : 0;
                  return `translate(${nTx} ${nTy})`;
                },
              );
              return `${rawName}=${quote}${translated}${quote}`;
            }
            return attrFull;
          },
        );
        return `<${tagName}${scaledAttrs}>`;
      });
    })
    .join('');
}

/**
 * Normalizes a slide or fragment SVG string into a valid root `<svg>` matching
 * the target `svg_px` canvas (`1280x720` default for `960x540pt`, `1pt = 4/3 px`),
 * ensuring `xmlns="http://www.w3.org/2000/svg"`, `lang="zh-CN"`, `viewBox`, and
 * `font-family` default when missing.
 */
export function normalizeSlideSvgMarkup(
  rawMarkup: string,
  options?: {
    readonly widthPx?: number;
    readonly heightPx?: number;
    readonly targetBoundsPt?: BoundsPt;
    readonly defaultFontFamily?: string;
    readonly lang?: string;
  },
): string {
  const widthPx = options?.widthPx ?? 1280;
  const heightPx = options?.heightPx ?? 720;
  const defaultFont = options?.defaultFontFamily ?? 'Arial, Microsoft YaHei, sans-serif';
  const lang = options?.lang ?? 'zh-CN';

  let trimmed = rawMarkup.trim();
  // Strip leading XML declaration if present so root element detection is uniform
  trimmed = trimmed.replace(/^<\?xml\b[^?]*\?>\s*/i, '');

  if (trimmed.startsWith('<g')) {
    const bounds = options?.targetBoundsPt;
    const tx = bounds ? roundCoord((bounds.left * 4) / 3) : 0;
    const ty = bounds ? roundCoord((bounds.top * 4) / 3) : 0;
    const body =
      tx !== 0 || ty !== 0
        ? `<g id="fragment-offset" transform="translate(${tx} ${ty})">${trimmed}</g>`
        : trimmed;
    return (
      `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPx}" height="${heightPx}" ` +
      `viewBox="0 0 ${widthPx} ${heightPx}" lang="${lang}" font-family="${defaultFont}">` +
      `${body}</svg>`
    );
  }

  const openTagMatch = /^<svg\b([^>]*)>([\s\S]*?)<\/svg>\s*$/i.exec(trimmed);
  if (!openTagMatch) {
    // Self-closing `<svg .../>` or non-standard wrapper
    const selfClosingMatch = /^<svg\b([^>]*)\/>\s*$/i.exec(trimmed);
    if (selfClosingMatch) {
      return (
        `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPx}" height="${heightPx}" ` +
        `viewBox="0 0 ${widthPx} ${heightPx}" lang="${lang}" font-family="${defaultFont}"></svg>`
      );
    }
    return trimmed;
  }

  let attrs = openTagMatch[1] ?? '';
  let inner = openTagMatch[2] ?? '';

  // Detect existing viewBox or width/height to rescale 960x540 pt canvases cleanly into 1280x720 px
  const vbMatch = /\bviewBox\s*=\s*["']\s*0\s+0\s+([0-9.]+)\s+([0-9.]+)\s*["']/i.exec(attrs);
  let sourceW: number | undefined;
  let sourceH: number | undefined;
  if (vbMatch?.[1] && vbMatch[2]) {
    sourceW = Number(vbMatch[1]);
    sourceH = Number(vbMatch[2]);
  } else {
    const wMatch = /\bwidth\s*=\s*["']\s*([0-9.]+)(?:pt|px)?\s*["']/i.exec(attrs);
    const hMatch = /\bheight\s*=\s*["']\s*([0-9.]+)(?:pt|px)?\s*["']/i.exec(attrs);
    if (wMatch?.[1] && hMatch?.[1]) {
      sourceW = Number(wMatch[1]);
      sourceH = Number(hMatch[1]);
    }
  }

  if (
    sourceW &&
    sourceH &&
    sourceW > 0 &&
    sourceH > 0 &&
    (Math.abs(sourceW - widthPx) > 0.5 || Math.abs(sourceH - heightPx) > 0.5)
  ) {
    const sx = widthPx / sourceW;
    const sy = heightPx / sourceH;
    inner = rescaleSvgAttributesInBody(inner, sx, sy);
  }

  // Normalize / inject canonical root attributes
  if (!/\bxmlns\s*=/i.test(attrs)) {
    attrs = ` xmlns="http://www.w3.org/2000/svg"${attrs}`;
  }
  if (/\bviewBox\s*=\s*["'][^"']*["']/i.test(attrs)) {
    attrs = attrs.replace(/\bviewBox\s*=\s*["'][^"']*["']/i, `viewBox="0 0 ${widthPx} ${heightPx}"`);
  } else {
    attrs += ` viewBox="0 0 ${widthPx} ${heightPx}"`;
  }
  if (/\bwidth\s*=\s*["'][^"']*["']/i.test(attrs)) {
    attrs = attrs.replace(/\bwidth\s*=\s*["'][^"']*["']/i, `width="${widthPx}"`);
  } else {
    attrs += ` width="${widthPx}"`;
  }
  if (/\bheight\s*=\s*["'][^"']*["']/i.test(attrs)) {
    attrs = attrs.replace(/\bheight\s*=\s*["'][^"']*["']/i, `height="${heightPx}"`);
  } else {
    attrs += ` height="${heightPx}"`;
  }
  if (!/\blang\s*=/i.test(attrs)) {
    attrs += ` lang="${lang}"`;
  }
  if (!/\bfont-family\s*=/i.test(attrs) && /<text\b/i.test(inner)) {
    attrs += ` font-family="${defaultFont}"`;
  }

  return `<svg${attrs}>${inner}</svg>`;
}

/**
 * Single-invocation Python batch driver executed with `-B` and `PYTHONDONTWRITEBYTECODE=1`.
 * Never touches `upstream/ppt-master` on disk; reads and writes exclusively inside `work_dir`
 * under `os.tmpdir()`. Never imports `pdf_to_md.py` or `PyMuPDF`.
 */
const PYTHON_BATCH_DRIVER_CODE = String.raw`
import json
import re
import sys
import traceback
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

def _extract_sp_tree_xml(slide_xml_text: str) -> str:
    match = re.search(r"(<(?:\w+:)?spTree\b[\s\S]*?</(?:\w+:)?spTree>)", slide_xml_text)
    if match:
        return match.group(1)
    return slide_xml_text

def _apply_skipped_slides_in_pptx(pptx_path: Path, skipped_slide_numbers: list[int]) -> None:
    if not skipped_slide_numbers:
        return
    targets = {f"ppt/slides/slide{n}.xml" for n in skipped_slide_numbers}
    tmp_out = pptx_path.with_suffix(".patched.pptx")
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename in targets:
                xml_text = raw.decode("utf-8")
                if 'show="0"' not in xml_text:
                    xml_text = re.sub(r"<(p:sld\b[^>]*?)>", r'<\1 show="0">', xml_text, count=1)
                raw = xml_text.encode("utf-8")
            zout.writestr(item, raw)
    tmp_out.replace(pptx_path)

def main() -> int:
    manifest_path = Path(sys.argv[1])
    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
    response_path = Path(manifest["responsePath"])
    scripts_dir = Path(manifest["scriptsDir"])
    work_dir = Path(manifest["workDir"])
    out_pptx_path = Path(manifest["outPptxPath"])

    sys.path.insert(0, str(scripts_dir))

    try:
        from attribution_guard import require_skill_integrity
        require_skill_integrity()

        from svg_authoring_contract import normalize_compact_authoring_tree
        from svg_quality.checker import SVGQualityChecker
        import stamp_native_fallbacks
        from svg_to_pptx import create_pptx_with_native_svg

        ET.register_namespace("", "http://www.w3.org/2000/svg")
        ET.register_namespace("xlink", "http://www.w3.org/1999/xlink")

        svg_paths: list[Path] = []
        slide_diagnostics: list[list[dict]] = []
        all_diagnostics: list[dict] = []
        skipped_numbers: list[int] = []

        checker = SVGQualityChecker() if manifest.get("runQualityCheck", True) else None

        for idx, slide_entry in enumerate(manifest["slides"], start=1):
            svg_path = Path(slide_entry["svgPath"])
            if slide_entry.get("skipped"):
                skipped_numbers.append(idx)

            # 1. Canonical compact authoring normalization in scratch dir
            raw_svg = svg_path.read_text(encoding="utf-8")
            try:
                root = ET.fromstring(raw_svg)
                normalize_compact_authoring_tree(root)
                normalized_xml = ET.tostring(root, encoding="unicode")
                svg_path.write_text(normalized_xml, encoding="utf-8")
            except Exception:
                root = None

            # 2. Stamp native fallback hashes when non-JSON-authoritative chart/table markers exist
            current_svg = svg_path.read_text(encoding="utf-8")
            if (
                'data-pptx-replace-with="chart"' in current_svg
                or 'data-pptx-replace-with="table"' in current_svg
                or "data-pptx-replace-with='chart'" in current_svg
                or "data-pptx-replace-with='table'" in current_svg
            ) and 'data-pptx-native-authority="json"' not in current_svg:
                try:
                    stamp_native_fallbacks.stamp_file(svg_path, write=True)
                except Exception as stamp_exc:
                    diag = {
                        "severity": "warning",
                        "code": "BRIDGE_PROTOCOL_ERROR",
                        "message": f"Slide {idx} fallback stamp warning: {stamp_exc}",
                    }
                    all_diagnostics.append(diag)

            # 3. Static SVG quality inspection
            per_slide_diags: list[dict] = []
            if checker is not None:
                res = checker.check_file(str(svg_path))
                for err_msg in res.get("errors", []):
                    d = {
                        "severity": "warning",
                        "code": "RASTER_FALLBACK_RISK",
                        "message": f"[Slide {idx}] {err_msg}",
                    }
                    per_slide_diags.append(d)
                    all_diagnostics.append(d)
                for warn_msg in res.get("warnings", []):
                    code = "TEXT_OVERFLOW_RISK" if "overflow" in str(warn_msg).lower() else "RASTER_FALLBACK_RISK"
                    d = {
                        "severity": "warning",
                        "code": code,
                        "message": f"[Slide {idx}] {warn_msg}",
                    }
                    per_slide_diags.append(d)
                    all_diagnostics.append(d)

            svg_paths.append(svg_path)
            slide_diagnostics.append(per_slide_diags)

        # 4. Batch compile 1..N slides in a single O(1) create_pptx_with_native_svg call
        notes_dict = manifest.get("notes") or None
        animation_cfg = manifest.get("animationConfig") or None
        ok = create_pptx_with_native_svg(
            svg_paths,
            out_pptx_path,
            resource_root=work_dir,
            pptx_structure="flat",
            native_objects=bool(manifest.get("nativeObjects", True)),
            use_native_shapes=True,
            verbose=False,
            primary_language=manifest.get("primaryLanguage") or "zh-CN",
            transition=manifest.get("transitionName"),
            transition_duration=float(manifest.get("transitionDuration", 0.5)),
            animation=manifest.get("animationMode"),
            animation_config=animation_cfg,
            notes=notes_dict,
        )

        if not ok or not out_pptx_path.exists():
            response_path.write_text(
                json.dumps({
                    "ok": False,
                    "errorMessage": "create_pptx_with_native_svg returned False or did not emit out.pptx",
                    "diagnostics": all_diagnostics,
                }),
                encoding="utf-8",
            )
            return 1

        if skipped_numbers:
            _apply_skipped_slides_in_pptx(out_pptx_path, skipped_numbers)

        # 5. Extract per-slide <p:spTree> XML and embedded chart/xlsx/media part URIs
        slides_out = []
        embedded_uris = []
        with zipfile.ZipFile(out_pptx_path, "r") as zf:
            names = set(zf.namelist())
            for part_name in sorted(names):
                if (
                    part_name.startswith("ppt/charts/")
                    or part_name.startswith("ppt/embeddings/")
                    or part_name.startswith("ppt/media/")
                ) and "/_rels/" not in part_name:
                    embedded_uris.append(part_name)

            for idx, slide_entry in enumerate(manifest["slides"], start=1):
                part_uri = f"ppt/slides/slide{idx}.xml"
                shape_tree_xml = "<p:spTree/>"
                if part_uri in names:
                    slide_xml = zf.read(part_uri).decode("utf-8")
                    shape_tree_xml = _extract_sp_tree_xml(slide_xml)
                slides_out.append({
                    "slideNumber": idx,
                    "slideId": slide_entry["slideId"],
                    "slidePartUri": part_uri,
                    "shapeTreeXml": shape_tree_xml,
                    "diagnostics": slide_diagnostics[idx - 1],
                })

        response_path.write_text(
            json.dumps({
                "ok": True,
                "slides": slides_out,
                "embeddedPartUris": embedded_uris,
                "diagnostics": all_diagnostics,
            }),
            encoding="utf-8",
        )
        return 0
    except BaseException as exc:
        response_path.write_text(
            json.dumps({
                "ok": False,
                "errorMessage": f"{type(exc).__name__}: {exc}",
                "traceback": traceback.format_exc(),
            }),
            encoding="utf-8",
        )
        return 1

if __name__ == "__main__":
    raise SystemExit(main())
`;

function createSanitizedPythonEnv(): NodeJS.ProcessEnv {
  const safeKeys = ['PATH', 'HOME', 'TMPDIR', 'TEMP', 'TMP', 'LANG', 'LC_ALL', 'SystemRoot'];
  const env: NodeJS.ProcessEnv = {};
  for (const key of safeKeys) {
    const val = process.env[key];
    if (val !== undefined) {
      env[key] = val;
    }
  }
  return {
    ...env,
    ...DEFAULT_PYTHON_BRIDGE_ENV,
    PYTHONUTF8: '1',
    PYTHONIOENCODING: 'utf-8',
  };
}

interface PythonDriverResponsePayload {
  readonly ok: boolean;
  readonly slides?: readonly BatchSvgSlideCompileOutput[];
  readonly embeddedPartUris?: readonly string[];
  readonly diagnostics?: readonly SvgQualityDiagnostic[];
  readonly errorMessage?: string;
}

function buildAnimationConfigPayload(
  slides: readonly {
    readonly stem: string;
    readonly transition?: SlideTransitionSpec;
    readonly animations?: readonly ObjectAnimationSpec[];
  }[],
  preserveAnimations: boolean,
): Record<string, unknown> | undefined {
  if (!preserveAnimations) {
    return undefined;
  }
  const slidesMap: Record<string, Record<string, unknown>> = {};
  let hasAnyOverride = false;

  for (const slide of slides) {
    const slideCfg: Record<string, unknown> = {};
    if (slide.transition) {
      slideCfg.transition = {
        effect: slide.transition.effect.toLowerCase(),
        ...(slide.transition.durationSec !== undefined
          ? { duration: slide.transition.durationSec }
          : {}),
      };
      hasAnyOverride = true;
    }
    if (slide.animations && slide.animations.length > 0) {
      const groups: Record<string, Record<string, unknown>> = {};
      slide.animations.forEach((anim, idx) => {
        groups[anim.elementId] = {
          effect: anim.preset,
          order: idx + 1,
          ...(anim.trigger ? { trigger: anim.trigger } : {}),
          ...(anim.durationSec !== undefined ? { duration: anim.durationSec } : {}),
          ...(anim.delaySec !== undefined ? { delay: anim.delaySec } : {}),
        };
      });
      slideCfg.groups = groups;
      hasAnyOverride = true;
    }
    if (Object.keys(slideCfg).length > 0) {
      slidesMap[slide.stem] = slideCfg;
    }
  }

  if (!hasAnyOverride) {
    return undefined;
  }
  return {
    version: 1,
    slides: slidesMap,
  };
}

/**
 * Real Phase-2 Python subprocess bridge executing `SVGQualityChecker`,
 * `stamp_native_fallbacks`, and `create_pptx_with_native_svg` in a single $O(1)$
 * CPython invocation with strict `-B` + `PYTHONDONTWRITEBYTECODE=1` and `os.tmpdir()` scratch isolation.
 */
export class SubprocessPythonBridgeTransport implements PythonBridgeTransportPort {
  public readonly upstreamRootDir: string;
  public readonly pythonExecutable: string;
  public readonly scratchTmpDir: string;
  public readonly timeoutMs: number;

  constructor(options?: SubprocessPythonBridgeOptions) {
    this.upstreamRootDir = resolveUpstreamRootDir(options?.upstreamRootDir, options?.startDir);
    this.pythonExecutable = resolvePythonExecutable(options?.pythonExecutable, options?.startDir);
    this.scratchTmpDir = options?.scratchTmpDir ?? tmpdir();
    this.timeoutMs = options?.timeoutMs ?? 60_000;
  }

  public async invoke(request: PythonBridgeRpcRequest): Promise<PythonBridgeRpcResponse> {
    if (request.action !== 'svg_to_drawingml') {
      return {
        ok: false,
        errorMessage: `Unsupported PythonBridgeRpcRequest action: ${String(request.action)}`,
      };
    }

    try {
      const normalizedSvg = normalizeSlideSvgMarkup(request.payload.svgMarkup, {
        widthPx: 1280,
        heightPx: 720,
        targetBoundsPt: request.payload.targetBoundsPt,
        defaultFontFamily: request.payload.brand?.typography.bodyFont,
      });

      const batchOut = await this.compileSlidesToPptx({
        slides: [
          {
            slideId: 'fragment_1',
            svgMarkup: normalizedSvg,
          },
        ],
        brand: request.payload.brand,
        preserveEditableCharts: request.payload.preserveEditableCharts ?? true,
        preserveOmmlFormulas: request.payload.preserveOmmlFormulas ?? true,
        preserveAnimations: request.payload.preserveAnimations ?? true,
      });

      const firstSlide = batchOut.slides[0];
      if (!firstSlide) {
        return {
          ok: false,
          errorMessage: 'Python bridge returned zero compiled slides.',
        };
      }

      return {
        ok: true,
        shapeTreeXml: firstSlide.shapeTreeXml,
        embeddedMediaUris: [...batchOut.embeddedPartUris],
        diagnostics: [...batchOut.diagnostics],
      };
    } catch (err) {
      return {
        ok: false,
        errorMessage: err instanceof Error ? err.message : String(err),
      };
    }
  }

  public async compileSlidesToPptx(
    request: BatchSvgDeckCompileRequest,
  ): Promise<BatchSvgDeckCompileOutput> {
    if (request.slides.length === 0) {
      throw new Error('compileSlidesToPptx requires at least 1 slide.');
    }

    const scriptsDir = join(this.upstreamRootDir, 'skills', 'ppt-master', 'scripts');
    if (!existsSync(scriptsDir)) {
      throw new Error(
        `Upstream ppt-master scripts directory not found at "${scriptsDir}".`,
      );
    }

    const { widthPx, heightPx } = resolveCanvasDimensionsPx(request.canvas);
    const primaryLanguage = request.primaryLanguage ?? 'zh-CN';
    const defaultFont =
      request.brand?.typography.bodyFont ?? 'Arial, Microsoft YaHei, sans-serif';
    const preserveAnimations = request.preserveAnimations ?? true;
    const nativeObjects = request.preserveEditableCharts ?? true;

    const workDir = mkdtempSync(join(this.scratchTmpDir, 'reppt-pybridge-'));
    try {
      const svgOutDir = join(workDir, 'svg_output');
      const outPptxPath = join(workDir, 'out.pptx');
      const manifestPath = join(workDir, 'manifest.json');
      const responsePath = join(workDir, 'response.json');

      // Create svg_output subfolder inside isolated tmpdir
      const { mkdirSync } = await import('node:fs');
      mkdirSync(svgOutDir, { recursive: true });

      const manifestSlides: Array<{
        readonly slideId: string;
        readonly stem: string;
        readonly svgPath: string;
        readonly skipped?: boolean;
      }> = [];
      const notesMap: Record<string, string> = {};
      const animEntries: Array<{
        readonly stem: string;
        readonly transition?: SlideTransitionSpec;
        readonly animations?: readonly ObjectAnimationSpec[];
      }> = [];

      request.slides.forEach((slide, index) => {
        const slideNum = String(index + 1).padStart(2, '0');
        const stem = `P${slideNum}`;
        const slideId = slide.slideId ?? `s${index + 1}`;
        const svgPath = join(svgOutDir, `${stem}.svg`);

        const normalizedSvg = normalizeSlideSvgMarkup(slide.svgMarkup, {
          widthPx,
          heightPx,
          defaultFontFamily: defaultFont,
          lang: primaryLanguage,
        });
        writeFileSync(svgPath, normalizedSvg, 'utf8');

        manifestSlides.push({
          slideId,
          stem,
          svgPath,
          ...(slide.skipped ? { skipped: true } : {}),
        });

        if (slide.notes && slide.notes.trim().length > 0) {
          notesMap[stem] = slide.notes;
        }

        animEntries.push({
          stem,
          transition: slide.transition,
          animations: slide.animations,
        });
      });

      const animationConfig = buildAnimationConfigPayload(animEntries, preserveAnimations);
      const transitionName = request.defaultTransition?.effect
        ? request.defaultTransition.effect.toLowerCase()
        : 'fade';
      const transitionDuration = request.defaultTransition?.durationSec ?? 0.5;

      const manifestPayload = {
        scriptsDir,
        workDir,
        outPptxPath,
        responsePath,
        slides: manifestSlides,
        notes: Object.keys(notesMap).length > 0 ? notesMap : null,
        primaryLanguage,
        nativeObjects,
        runQualityCheck: request.runQualityCheck ?? true,
        transitionName,
        transitionDuration,
        animationMode: preserveAnimations ? (request.defaultAnimationMode ?? null) : null,
        animationConfig: animationConfig ?? null,
      };
      writeFileSync(manifestPath, JSON.stringify(manifestPayload), 'utf8');

      await this.runPythonDriver(manifestPath);

      if (!existsSync(responsePath)) {
        throw new Error('Python bridge subprocess exited without writing response.json.');
      }

      const parsed = JSON.parse(
        readFileSync(responsePath, 'utf8'),
      ) as PythonDriverResponsePayload;

      if (!parsed.ok) {
        throw new Error(
          `Python batch deck compilation failed: ${parsed.errorMessage ?? 'unknown error'}`,
        );
      }
      if (!existsSync(outPptxPath)) {
        throw new Error('Python batch deck compilation reported ok=true but out.pptx is missing.');
      }

      const pptxBytes = new Uint8Array(readFileSync(outPptxPath));
      return {
        pptxBytes,
        slides: parsed.slides ?? [],
        embeddedPartUris: parsed.embeddedPartUris ?? [],
        diagnostics: parsed.diagnostics ?? [],
      };
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  }

  private runPythonDriver(manifestPath: string): Promise<void> {
    return new Promise<void>((resolvePromise, rejectPromise) => {
      const args = [...DEFAULT_PYTHON_BRIDGE_ARGS, '-c', PYTHON_BATCH_DRIVER_CODE, manifestPath];
      const child = spawn(this.pythonExecutable, args, {
        shell: false,
        cwd: this.scratchTmpDir,
        env: createSanitizedPythonEnv(),
        stdio: ['ignore', 'pipe', 'pipe'],
      });

      let stdoutChunks = '';
      let stderrChunks = '';

      child.stdout.setEncoding('utf8');
      child.stderr.setEncoding('utf8');
      child.stdout.on('data', (chunk: string) => {
        if (stdoutChunks.length < 32_768) {
          stdoutChunks += chunk;
        }
      });
      child.stderr.on('data', (chunk: string) => {
        if (stderrChunks.length < 32_768) {
          stderrChunks += chunk;
        }
      });

      const timer = setTimeout(() => {
        child.kill('SIGKILL');
        rejectPromise(
          new Error(`SubprocessPythonBridgeTransport timed out after ${this.timeoutMs}ms.`),
        );
      }, this.timeoutMs);

      child.on('error', (err) => {
        clearTimeout(timer);
        rejectPromise(
          new Error(
            `Failed to spawn Python executable "${this.pythonExecutable}": ${err.message}`,
          ),
        );
      });

      child.on('close', (code) => {
        clearTimeout(timer);
        if (code === 0) {
          resolvePromise();
          return;
        }
        // If response.json was written by Python exception handler, let caller read its rich message
        if (existsSync(join(manifestPath, '..', 'response.json'))) {
          resolvePromise();
          return;
        }
        const detail = (stderrChunks || stdoutChunks).trim();
        rejectPromise(
          new Error(
            `Python bridge subprocess exited with code ${String(code)}${detail ? `: ${detail}` : ''}`,
          ),
        );
      });
    });
  }
}

export async function compileSlidesToPptx(
  request: BatchSvgDeckCompileRequest,
  options?: SubprocessPythonBridgeOptions,
): Promise<BatchSvgDeckCompileOutput> {
  const transport = new SubprocessPythonBridgeTransport(options);
  return transport.compileSlidesToPptx(request);
}
