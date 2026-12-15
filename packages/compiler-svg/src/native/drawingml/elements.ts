import { DOMParser, type Element, type Node } from '@xmldom/xmldom';
import { sniffImageDimensions } from '@re-ppt-master/adapter-ooxml';
import {
  type AuxiliaryPackagePart,
  type CompiledNativeObjectResult,
  escapeXmlAttr,
  escapeXmlText,
  fontPxToHundredthsPt,
  type NativeIdAllocator,
  type NativeObjectCompilerHooks,
  pxToEmu,
  type SlideRelationshipSpec,
} from '../types.js';
import {
  buildPresetGeomXml,
  CONNECTOR_PRESET_SHAPE_NAMES,
  getPresetShapeDefinition,
  isValidPresetShapeName,
} from '../shapes/preset-shapes.js';
import {
  type AffineMatrix,
  applyMatrix,
  buildRoundRectCustGeomXml,
  decomposeTransformForRect,
  formatXfrmAttributes,
  IDENTITY_MATRIX,
  matrixLinearScale,
  multiplyMatrix,
  type NormalizedPathCommand,
  parseAndNormalizeSvgPath,
  parseSvgPoints,
  parseTransformAttr,
  pathCommandsToCustomGeomXml,
  rectToPathCommands,
} from './svg-path.js';
import {
  type BaselineRunSpec,
  computeRunsBaselineOffsetPx,
  detectTextLang,
  estimateTextWidthPx,
  type FontFamilyPair,
  isBoldFontWeight,
  isItalicFontStyle,
  resolveFontFamilyPair,
} from './text-metrics.js';
import {
  buildElementEffectXml,
  buildFillXml,
  buildGradientFillXml,
  buildSolidFillXml,
  buildStrokeXml,
  collectDefsRegistry,
  combineOpacities,
  computeEffectiveFillOpacity,
  computeEffectiveStrokeOpacity,
  type DefsRegistry,
  directChildren,
  extendInheritedStyles,
  getEffectiveAttr,
  getHrefAttr,
  type InheritedSvgStyles,
  isElementNode,
  localTagName,
  parseInlineStyle,
  parseOpacityValue,
  parseStrokeDasharray,
  parseSvgColor,
  parseSvgLengthPx,
  resolveUrlRefId,
} from './styles.js';

export const REL_TYPE_IMAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
export const REL_TYPE_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';
export const REL_TYPE_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';

const SLIDE_JUMP_ACTION = 'ppaction://hlinksldjump';
const NON_VISUAL_TAGS = new Set([
  'defs',
  'title',
  'desc',
  'metadata',
  'style',
  'linearGradient',
  'radialGradient',
  'pattern',
  'filter',
  'clipPath',
  'marker',
  'mask',
  'symbol',
]);

const ASPECT_RATIO_ANCHORS: Readonly<Record<string, readonly [number, number]>> = {
  xMinYMin: [0, 0],
  xMidYMin: [0.5, 0],
  xMaxYMin: [1, 0],
  xMinYMid: [0, 0.5],
  xMidYMid: [0.5, 0.5],
  xMaxYMid: [1, 0.5],
  xMinYMax: [0, 1],
  xMidYMax: [0.5, 1],
  xMaxYMax: [1, 1],
};

export interface ConvertSvgDomOptions {
  readonly allocator?: NativeIdAllocator;
  readonly hooks?: NativeObjectCompilerHooks;
  readonly extractBackground?: boolean;
  readonly defaultWidthPx?: number;
  readonly defaultHeightPx?: number;
  readonly primaryLanguage?: string;
}

export interface ConvertSvgDomResult {
  readonly shapeXmlFragments: readonly string[];
  readonly backgroundXml?: string;
  readonly animTargets: Map<string, number[]>;
  readonly slideRels: readonly SlideRelationshipSpec[];
  readonly packageParts: readonly AuxiliaryPackagePart[];
  readonly extraSlideNamespaces: Readonly<Record<string, string>>;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly widthEmu: number;
  readonly heightEmu: number;
}

export function createDefaultNativeIdAllocator(initial?: {
  shapeId?: number;
  relId?: number;
  chartIndex?: number;
  chartExIndex?: number;
  workbookIndex?: number;
  mediaIndex?: number;
}): NativeIdAllocator {
  let shapeId = initial?.shapeId ?? 1;
  let relId = initial?.relId ?? 1; // rId1 reserved for slideLayout1.xml
  let chartIndex = initial?.chartIndex ?? 0;
  let chartExIndex = initial?.chartExIndex ?? 0;
  let workbookIndex = initial?.workbookIndex ?? 0;
  let mediaIndex = initial?.mediaIndex ?? 0;

  return {
    nextShapeId(): number {
      shapeId += 1;
      return shapeId;
    },
    nextRelId(): string {
      relId += 1;
      return `rId${relId}`;
    },
    nextChartIndex(): number {
      chartIndex += 1;
      return chartIndex;
    },
    nextChartExIndex(): number {
      chartExIndex += 1;
      return chartExIndex;
    },
    nextWorkbookIndex(): number {
      workbookIndex += 1;
      return workbookIndex;
    },
    nextMediaIndex(): number {
      mediaIndex += 1;
      return mediaIndex;
    },
  };
}

interface ConversionState {
  readonly defs: DefsRegistry;
  readonly allocator: NativeIdAllocator;
  readonly hooks: NativeObjectCompilerHooks | undefined;
  readonly slideRels: SlideRelationshipSpec[];
  readonly packageParts: AuxiliaryPackagePart[];
  readonly extraSlideNamespaces: Record<string, string>;
  readonly animTargets: Map<string, number[]>;
  readonly canvasWidthPx: number;
  readonly canvasHeightPx: number;
  readonly primaryLanguage: string | undefined;
  readonly activeUseIds: Set<string>;
}

interface TraversalFrame {
  readonly matrix: AffineMatrix;
  readonly inherited: InheritedSvgStyles;
  readonly opacityMultiplier: number;
  readonly activeAnimGroupId?: string;
}

interface EmittedFragment {
  readonly xml: string;
  readonly shapeIds: readonly number[];
}

function extractShapeIdsFromXml(xml: string): number[] {
  const ids: number[] = [];
  const re = /<p:cNvPr\b[^>]*\bid="(\d+)"/g;
  for (const m of xml.matchAll(re)) {
    const id = Number.parseInt(m[1]!, 10);
    if (Number.isFinite(id) && id > 1) {
      ids.push(id);
    }
  }
  return ids;
}

function recordAnimTargetIds(
  state: ConversionState,
  targetId: string | undefined,
  ids: readonly number[],
): void {
  if (!targetId || ids.length === 0) return;
  let list = state.animTargets.get(targetId);
  if (!list) {
    list = [];
    state.animTargets.set(targetId, list);
  }
  for (const id of ids) {
    if (!list.includes(id)) {
      list.push(id);
    }
  }
}

function shapeDisplayName(el: Element, fallback: string): string {
  const id = el.getAttribute('id')?.trim();
  return id && id.length > 0 ? id : fallback;
}

function parseSvgCanvas(
  svgRoot: Element,
  defaultW = 1280,
  defaultH = 720,
): {
  readonly widthPx: number;
  readonly heightPx: number;
  readonly rootMatrix: AffineMatrix;
} {
  const vbRaw = svgRoot.getAttribute('viewBox');
  let vbX = 0;
  let vbY = 0;
  let vbW = 0;
  let vbH = 0;
  let hasVb = false;
  if (vbRaw) {
    const parts = vbRaw
      .trim()
      .split(/[\s,]+/)
      .map((s) => Number.parseFloat(s))
      .filter((n) => Number.isFinite(n));
    if (parts.length === 4 && parts[2]! > 0 && parts[3]! > 0) {
      vbX = parts[0]!;
      vbY = parts[1]!;
      vbW = parts[2]!;
      vbH = parts[3]!;
      hasVb = true;
    }
  }

  const rawW = svgRoot.getAttribute('width');
  const rawH = svgRoot.getAttribute('height');
  const parsedW = rawW && !rawW.includes('%') ? parseSvgLengthPx(rawW, 0) : 0;
  const parsedH = rawH && !rawH.includes('%') ? parseSvgLengthPx(rawH, 0) : 0;

  const widthPx = parsedW > 0 ? parsedW : hasVb ? vbW : defaultW;
  const heightPx = parsedH > 0 ? parsedH : hasVb ? vbH : defaultH;

  let rootMatrix: AffineMatrix = IDENTITY_MATRIX;
  if (hasVb && (Math.abs(vbX) > 1e-6 || Math.abs(vbY) > 1e-6 || Math.abs(vbW - widthPx) > 1e-6 || Math.abs(vbH - heightPx) > 1e-6)) {
    const sx = widthPx / vbW;
    const sy = heightPx / vbH;
    rootMatrix = [sx, 0, 0, sy, -vbX * sx, -vbY * sy];
  }

  return { widthPx, heightPx, rootMatrix };
}

function isHiddenElement(el: Element, inherited: InheritedSvgStyles): boolean {
  const display = (getEffectiveAttr(el, 'display', inherited) ?? '').trim().toLowerCase();
  if (display === 'none') return true;
  const visibility = (getEffectiveAttr(el, 'visibility', inherited) ?? '').trim().toLowerCase();
  if (visibility === 'hidden' || visibility === 'collapse') return true;
  return false;
}

// ---------------------------------------------------------------------------
// Preset Geometry Metadata Helper (`data-pptx-prst` & `data-pptx-av-*`)
// ---------------------------------------------------------------------------

function extractPresetGeomOverride(el: Element): { prst: string; geomXml: string } | null {
  const prst = el.getAttribute('data-pptx-prst')?.trim();
  if (!prst) return null;
  if (!isValidPresetShapeName(prst)) {
    throw new Error(`Invalid data-pptx-prst preset shape name: "${prst}"`);
  }

  const def = getPresetShapeDefinition(prst);
  const allowedGuides = new Set((def?.avLst ?? []).map((g) => g.name));
  const adjustments: Record<string, string> = {};

  if (el.attributes) {
    for (let i = 0; i < el.attributes.length; i += 1) {
      const attr = el.attributes.item(i);
      if (!attr) continue;
      if (attr.name.startsWith('data-pptx-av-')) {
        const guideName = attr.name.slice('data-pptx-av-'.length);
        if (guideName && (allowedGuides.size === 0 || allowedGuides.has(guideName))) {
          const val = attr.value.trim();
          if (val) {
            adjustments[guideName] = val;
          }
        }
      }
    }
  }

  return {
    prst,
    geomXml: buildPresetGeomXml(prst, adjustments),
  };
}

// ---------------------------------------------------------------------------
// Shape / Connector XML Wrappers
// ---------------------------------------------------------------------------

function wrapShapeXml(options: {
  readonly shapeId: number;
  readonly name: string;
  readonly xEmu: number;
  readonly yEmu: number;
  readonly cxEmu: number;
  readonly cyEmu: number;
  readonly geomXml: string;
  readonly fillXml: string;
  readonly strokeXml: string;
  readonly effectXml?: string;
  readonly xfrmAttr?: string;
  readonly txBodyXml?: string;
}): string {
  const safeCx = Math.max(0, Math.round(options.cxEmu));
  const safeCy = Math.max(0, Math.round(options.cyEmu));
  const xfrmAttr = options.xfrmAttr ?? '';
  const effectXml = options.effectXml ?? '';
  const txBodyXml = options.txBodyXml ?? '';
  return (
    '<p:sp>' +
    '<p:nvSpPr>' +
    `<p:cNvPr id="${options.shapeId}" name="${escapeXmlAttr(options.name)}"/>` +
    '<p:cNvSpPr/>' +
    '<p:nvPr/>' +
    '</p:nvSpPr>' +
    '<p:spPr>' +
    `<a:xfrm${xfrmAttr}><a:off x="${Math.round(options.xEmu)}" y="${Math.round(options.yEmu)}"/><a:ext cx="${safeCx}" cy="${safeCy}"/></a:xfrm>` +
    options.geomXml +
    options.fillXml +
    options.strokeXml +
    effectXml +
    '</p:spPr>' +
    txBodyXml +
    '</p:sp>'
  );
}

function wrapConnectorXml(options: {
  readonly shapeId: number;
  readonly name: string;
  readonly xEmu: number;
  readonly yEmu: number;
  readonly cxEmu: number;
  readonly cyEmu: number;
  readonly geomXml: string;
  readonly strokeXml: string;
  readonly effectXml?: string;
  readonly xfrmAttr?: string;
}): string {
  const safeCx = Math.max(0, Math.round(options.cxEmu));
  const safeCy = Math.max(0, Math.round(options.cyEmu));
  const xfrmAttr = options.xfrmAttr ?? '';
  const effectXml = options.effectXml ?? '';
  return (
    '<p:cxnSp>' +
    '<p:nvCxnSpPr>' +
    `<p:cNvPr id="${options.shapeId}" name="${escapeXmlAttr(options.name)}"/>` +
    '<p:cNvCxnSpPr/>' +
    '<p:nvPr/>' +
    '</p:nvCxnSpPr>' +
    '<p:spPr>' +
    `<a:xfrm${xfrmAttr}><a:off x="${Math.round(options.xEmu)}" y="${Math.round(options.yEmu)}"/><a:ext cx="${safeCx}" cy="${safeCy}"/></a:xfrm>` +
    options.geomXml +
    options.strokeXml +
    effectXml +
    '</p:spPr>' +
    '</p:cxnSp>'
  );
}

// ---------------------------------------------------------------------------
// Hyperlinks (`<a href="...">` external URL & `#slide-N`)
// ---------------------------------------------------------------------------

function registerHyperlink(
  state: ConversionState,
  rawHref: string,
): { readonly rId: string; readonly action?: string } | null {
  const trimmed = rawHref.trim();
  if (!trimmed) return null;

  const slideMatch = /^#slide-(\d+)$/i.exec(trimmed);
  let typeUri: string;
  let target: string;
  let targetMode: 'External' | undefined;
  let action: string | undefined;

  if (slideMatch?.[1]) {
    const slideNum = Number.parseInt(slideMatch[1], 10);
    if (!Number.isFinite(slideNum) || slideNum < 1) return null;
    typeUri = REL_TYPE_SLIDE;
    target = `ppt/slides/slide${slideNum}.xml`;
    action = SLIDE_JUMP_ACTION;
  } else {
    typeUri = REL_TYPE_HYPERLINK;
    target = trimmed;
    targetMode = 'External';
  }

  const existing = state.slideRels.find(
    (r) =>
      r.typeUri === typeUri &&
      r.targetPartOrExternalUri === target &&
      r.targetMode === targetMode,
  );
  if (existing) {
    return action ? { rId: existing.rId, action } : { rId: existing.rId };
  }

  const rId = state.allocator.nextRelId();
  state.slideRels.push({
    rId,
    typeUri,
    targetPartOrExternalUri: target,
    ...(targetMode !== undefined ? { targetMode } : {}),
  });
  return action ? { rId, action } : { rId };
}

function buildHlinkClickXml(link: { readonly rId: string; readonly action?: string }): string {
  const actionAttr = link.action ? ` action="${escapeXmlAttr(link.action)}"` : '';
  return `<a:hlinkClick r:id="${escapeXmlAttr(link.rId)}"${actionAttr}/>`;
}

function injectHyperlinkIntoShapesXml(
  xml: string,
  link: { readonly rId: string; readonly action?: string },
): string {
  const hlinkTag = buildHlinkClickXml(link);
  return xml.replace(/<p:cNvPr\b([^>]*?)(\/>|>([\s\S]*?)<\/p:cNvPr>)/g, (full, attrs: string, tail: string, inner?: string) => {
    if (full.includes('<a:hlinkClick')) return full;
    if (tail === '/>') {
      return `<p:cNvPr${attrs}>${hlinkTag}</p:cNvPr>`;
    }
    return `<p:cNvPr${attrs}>${inner ?? ''}${hlinkTag}</p:cNvPr>`;
  });
}

// ---------------------------------------------------------------------------
// Background Candidate Extraction (`<p:bg>`)
// ---------------------------------------------------------------------------

function tryExtractCanvasBackground(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): string | null {
  if (localTagName(el) !== 'rect') return null;
  if (el.getAttribute('transform') || el.getAttribute('filter') || el.getAttribute('data-pptx-prst')) {
    return null;
  }
  const rx = parseSvgLengthPx(el.getAttribute('rx'), 0);
  const ry = parseSvgLengthPx(el.getAttribute('ry'), 0);
  if (rx > 0 || ry > 0) return null;

  const stroke = (getEffectiveAttr(el, 'stroke', frame.inherited) ?? '').trim().toLowerCase();
  if (stroke && stroke !== 'none' && stroke !== 'transparent') {
    return null;
  }

  const rawX = parseSvgLengthPx(el.getAttribute('x'), 0, { referencePx: state.canvasWidthPx });
  const rawY = parseSvgLengthPx(el.getAttribute('y'), 0, { referencePx: state.canvasHeightPx });
  const rawW = parseSvgLengthPx(el.getAttribute('width'), 0, { referencePx: state.canvasWidthPx });
  const rawH = parseSvgLengthPx(el.getAttribute('height'), 0, { referencePx: state.canvasHeightPx });

  const tl = applyMatrix(frame.matrix, rawX, rawY);
  const br = applyMatrix(frame.matrix, rawX + rawW, rawY + rawH);
  const coversCanvas =
    tl.x <= 1 &&
    tl.y <= 1 &&
    br.x >= state.canvasWidthPx - 1 &&
    br.y >= state.canvasHeightPx - 1;
  if (!coversCanvas) return null;

  const fillXml = buildFillXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    gradientSize: { width: state.canvasWidthPx, height: state.canvasHeightPx },
  });
  if (fillXml === '<a:noFill/>') return null;

  return `<p:bg><p:bgPr>${fillXml}<a:effectLst/></p:bgPr></p:bg>`;
}

// ---------------------------------------------------------------------------
// Primitive Shape Converters: rect, circle, ellipse, line, path, polygon, polyline
// ---------------------------------------------------------------------------

function convertRect(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const rawX = parseSvgLengthPx(el.getAttribute('x'), 0, { referencePx: state.canvasWidthPx });
  const rawY = parseSvgLengthPx(el.getAttribute('y'), 0, { referencePx: state.canvasHeightPx });
  const rawW = parseSvgLengthPx(el.getAttribute('width'), 0, { referencePx: state.canvasWidthPx });
  const rawH = parseSvgLengthPx(el.getAttribute('height'), 0, { referencePx: state.canvasHeightPx });
  if (rawW <= 0 || rawH <= 0) return null;

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const decomposed = decomposeTransformForRect(combinedM, rawX, rawY, rawW, rawH);

  // Resolve SVG rx/ry (if one is set and the other omitted, SVG mirrors it)
  const rawRxAttr = el.getAttribute('rx');
  const rawRyAttr = el.getAttribute('ry');
  let rxRaw = rawRxAttr !== null ? parseSvgLengthPx(rawRxAttr, 0, { referencePx: rawW }) : -1;
  let ryRaw = rawRyAttr !== null ? parseSvgLengthPx(rawRyAttr, 0, { referencePx: rawH }) : -1;
  if (rxRaw < 0 && ryRaw < 0) {
    rxRaw = 0;
    ryRaw = 0;
  } else if (rxRaw < 0) {
    rxRaw = ryRaw;
  } else if (ryRaw < 0) {
    ryRaw = rxRaw;
  }
  rxRaw = Math.min(Math.max(rxRaw, 0), rawW / 2);
  ryRaw = Math.min(Math.max(ryRaw, 0), rawH / 2);

  const presetOverride = extractPresetGeomOverride(el);
  const scale = matrixLinearScale(combinedM);
  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    scale,
  );
  const shapeId = state.allocator.nextShapeId();
  const name = shapeDisplayName(el, `Rectangle ${shapeId}`);

  // Skewed rectangle without preset override -> convert directly to custom geometry
  if (!presetOverride && decomposed.hasSkew) {
    const cmds = rectToPathCommands(rawX, rawY, rawW, rawH, rxRaw, ryRaw);
    const cg = pathCommandsToCustomGeomXml(cmds, combinedM);
    const fillXml = buildFillXml(el, frame.inherited, state.defs, {
      opacityMultiplier: frame.opacityMultiplier,
      gradientSize: { width: cg.widthPx, height: cg.heightPx },
    });
    const strokeXml = buildStrokeXml(el, frame.inherited, state.defs, {
      opacityMultiplier: frame.opacityMultiplier,
      geometryScale: scale,
      gradientSize: { width: cg.widthPx, height: cg.heightPx },
    });
    return {
      xml: wrapShapeXml({
        shapeId,
        name,
        xEmu: cg.xEmu,
        yEmu: cg.yEmu,
        cxEmu: cg.cxEmu,
        cyEmu: cg.cyEmu,
        geomXml: cg.custGeomXml,
        fillXml,
        strokeXml,
        effectXml,
      }),
      shapeIds: [shapeId],
    };
  }

  const sx = decomposed.width / rawW;
  const sy = decomposed.height / rawH;
  const rx = rxRaw * sx;
  const ry = ryRaw * sy;

  let geomXml: string;
  if (presetOverride) {
    geomXml = presetOverride.geomXml;
  } else if (rx > 0 && pxToEmu(rx) === pxToEmu(ry)) {
    const shortSide = Math.min(decomposed.width, decomposed.height);
    const radius = Math.min(rx, shortSide / 2);
    const adj = Math.max(0, Math.min(50_000, Math.round((radius / shortSide) * 100_000)));
    geomXml = `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
  } else if (rx > 0 || ry > 0) {
    geomXml = buildRoundRectCustGeomXml(decomposed.width, decomposed.height, rx, ry);
  } else {
    geomXml = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  }

  const fillXml = buildFillXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    gradientSize: { width: decomposed.width, height: decomposed.height },
  });
  const strokeXml = buildStrokeXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    geometryScale: scale,
    gradientSize: { width: decomposed.width, height: decomposed.height },
  });
  const xfrmAttr = formatXfrmAttributes({
    rotationDeg: decomposed.rotationDeg,
    flipH: decomposed.flipH,
    flipV: decomposed.flipV,
  });

  if (presetOverride && CONNECTOR_PRESET_SHAPE_NAMES.has(presetOverride.prst)) {
    return {
      xml: wrapConnectorXml({
        shapeId,
        name,
        xEmu: pxToEmu(decomposed.x),
        yEmu: pxToEmu(decomposed.y),
        cxEmu: Math.max(1, pxToEmu(decomposed.width)),
        cyEmu: Math.max(1, pxToEmu(decomposed.height)),
        geomXml,
        strokeXml,
        effectXml,
        xfrmAttr,
      }),
      shapeIds: [shapeId],
    };
  }

  return {
    xml: wrapShapeXml({
      shapeId,
      name,
      xEmu: pxToEmu(decomposed.x),
      yEmu: pxToEmu(decomposed.y),
      cxEmu: Math.max(1, pxToEmu(decomposed.width)),
      cyEmu: Math.max(1, pxToEmu(decomposed.height)),
      geomXml,
      fillXml,
      strokeXml,
      effectXml,
      xfrmAttr,
    }),
    shapeIds: [shapeId],
  };
}

function buildDonutArcRingGeom(
  cx: number,
  cy: number,
  r: number,
  strokeWidth: number,
  dashLen: number,
  dashOffset: number,
  matrix: AffineMatrix,
): ReturnType<typeof pathCommandsToCustomGeomXml> | null {
  const circumference = 2 * Math.PI * r;
  if (circumference <= 0 || dashLen <= 0) return null;

  const clampedDash = Math.min(dashLen, circumference * 0.9999);
  const startFrac = -dashOffset / circumference;
  const endFrac = startFrac + clampedDash / circumference;
  const startAngle = startFrac * 2 * Math.PI;
  const endAngle = endFrac * 2 * Math.PI;

  const halfSw = strokeWidth / 2;
  const rOuter = r + halfSw;
  const rInner = Math.max(0, r - halfSw);

  const sweepRad = Math.abs(endAngle - startAngle);
  const numSegs = Math.max(16, Math.ceil(sweepRad / (Math.PI / 32)));
  const angles: number[] = [];
  for (let i = 0; i <= numSegs; i += 1) {
    angles.push(startAngle + ((endAngle - startAngle) * i) / numSegs);
  }

  const commands: NormalizedPathCommand[] = [];
  for (let i = 0; i < angles.length; i += 1) {
    const a = angles[i]!;
    const px = cx + rOuter * Math.cos(a);
    const py = cy + rOuter * Math.sin(a);
    commands.push({ cmd: i === 0 ? 'M' : 'L', args: [px, py] });
  }
  for (let i = angles.length - 1; i >= 0; i -= 1) {
    const a = angles[i]!;
    const px = cx + rInner * Math.cos(a);
    const py = cy + rInner * Math.sin(a);
    commands.push({ cmd: 'L', args: [px, py] });
  }
  commands.push({ cmd: 'Z', args: [] });

  return pathCommandsToCustomGeomXml(commands, matrix);
}

function shouldConvertCircleToDonutArc(
  el: Element,
  inherited: InheritedSvgStyles,
  r: number,
): { dashLen: number; dashOffset: number; strokeWidth: number } | null {
  const fillRaw = (getEffectiveAttr(el, 'fill', inherited) ?? '#000000').trim().toLowerCase();
  if (fillRaw !== 'none' && fillRaw !== 'transparent') return null;

  const strokeRaw = (getEffectiveAttr(el, 'stroke', inherited) ?? '').trim().toLowerCase();
  if (!strokeRaw || strokeRaw === 'none' || strokeRaw === 'transparent') return null;

  const dashRaw = getEffectiveAttr(el, 'stroke-dasharray', inherited);
  if (!dashRaw || dashRaw.trim().toLowerCase() === 'none') return null;

  const strokeWidth = parseSvgLengthPx(getEffectiveAttr(el, 'stroke-width', inherited), 1);
  if (strokeWidth <= 0 || r <= 0 || strokeWidth >= 2 * r) return null;

  const parsedDash = parseStrokeDasharray(dashRaw);
  if (parsedDash.values.length === 0) return null;

  const dashLen = parsedDash.values[0]!;
  const gapLen = parsedDash.values[1] ?? dashLen;
  const circumference = 2 * Math.PI * r;

  // Distinguish thin preset dashed circles (e.g. stroke-width="1" dasharray="4 4")
  // from donut/progress ring arcs (thick stroke OR non-preset single-arc dasharray)
  const isThinPresetOutline = parsedDash.preset !== null && strokeWidth / r < 0.15;
  if (isThinPresetOutline) return null;

  if (dashLen <= 0) return null;
  if (dashLen >= circumference && gapLen === 0) return null;

  const dashOffset = parseSvgLengthPx(el.getAttribute('stroke-dashoffset'), 0);
  return { dashLen, dashOffset, strokeWidth };
}

function convertCircle(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const cx = parseSvgLengthPx(el.getAttribute('cx'), 0, { referencePx: state.canvasWidthPx });
  const cy = parseSvgLengthPx(el.getAttribute('cy'), 0, { referencePx: state.canvasHeightPx });
  const r = parseSvgLengthPx(el.getAttribute('r'), 0, { referencePx: Math.min(state.canvasWidthPx, state.canvasHeightPx) });
  if (r <= 0) return null;

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const scale = matrixLinearScale(combinedM);
  const presetOverride = extractPresetGeomOverride(el);

  // Donut-arc shorthand: <circle fill="none" stroke="..." stroke-dasharray="...">
  if (!presetOverride) {
    const donut = shouldConvertCircleToDonutArc(el, frame.inherited, r);
    if (donut) {
      const cg = buildDonutArcRingGeom(
        cx,
        cy,
        r,
        donut.strokeWidth,
        donut.dashLen,
        donut.dashOffset,
        combinedM,
      );
      if (cg && cg.cxEmu > 0 && cg.cyEmu > 0) {
        const strokeRaw = getEffectiveAttr(el, 'stroke', frame.inherited) ?? '#000000';
        const strokeOp = computeEffectiveStrokeOpacity(el, frame.inherited, frame.opacityMultiplier);
        let fillXml: string;
        const gradId = resolveUrlRefId(strokeRaw);
        if (gradId) {
          const server = state.defs.getPaintServer(gradId);
          fillXml = server
            ? buildGradientFillXml(server, state.defs, strokeOp, {
                width: cg.widthPx,
                height: cg.heightPx,
              })
            : '<a:noFill/>';
        } else {
          const parsedColor = parseSvgColor(strokeRaw);
          fillXml = parsedColor.hex
            ? buildSolidFillXml(parsedColor.hex, combineOpacities(strokeOp, parsedColor.alpha))
            : '<a:noFill/>';
        }
        const effectXml = buildElementEffectXml(
          el,
          frame.inherited,
          state.defs,
          frame.opacityMultiplier,
          scale,
        );
        const shapeId = state.allocator.nextShapeId();
        return {
          xml: wrapShapeXml({
            shapeId,
            name: shapeDisplayName(el, `Donut Arc ${shapeId}`),
            xEmu: cg.xEmu,
            yEmu: cg.yEmu,
            cxEmu: cg.cxEmu,
            cyEmu: cg.cyEmu,
            geomXml: cg.custGeomXml,
            fillXml,
            strokeXml: '<a:ln><a:noFill/></a:ln>',
            effectXml,
          }),
          shapeIds: [shapeId],
        };
      }
    }
  }

  return emitEllipseBox(el, cx - r, cy - r, r * 2, r * 2, combinedM, frame, state, presetOverride);
}

function convertEllipse(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const cx = parseSvgLengthPx(el.getAttribute('cx'), 0, { referencePx: state.canvasWidthPx });
  const cy = parseSvgLengthPx(el.getAttribute('cy'), 0, { referencePx: state.canvasHeightPx });
  const rx = parseSvgLengthPx(el.getAttribute('rx'), 0, { referencePx: state.canvasWidthPx });
  const ry = parseSvgLengthPx(el.getAttribute('ry'), 0, { referencePx: state.canvasHeightPx });
  if (rx <= 0 || ry <= 0) return null;

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const presetOverride = extractPresetGeomOverride(el);
  return emitEllipseBox(
    el,
    cx - rx,
    cy - ry,
    rx * 2,
    ry * 2,
    combinedM,
    frame,
    state,
    presetOverride,
  );
}

function emitEllipseBox(
  el: Element,
  rawX: number,
  rawY: number,
  rawW: number,
  rawH: number,
  combinedM: AffineMatrix,
  frame: TraversalFrame,
  state: ConversionState,
  presetOverride: { prst: string; geomXml: string } | null,
): EmittedFragment {
  const decomposed = decomposeTransformForRect(combinedM, rawX, rawY, rawW, rawH);
  const scale = matrixLinearScale(combinedM);
  const shapeId = state.allocator.nextShapeId();
  const geomXml = presetOverride?.geomXml ?? '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
  const fillXml = buildFillXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    gradientSize: { width: decomposed.width, height: decomposed.height },
  });
  const strokeXml = buildStrokeXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    geometryScale: scale,
    gradientSize: { width: decomposed.width, height: decomposed.height },
  });
  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    scale,
  );
  const xfrmAttr = formatXfrmAttributes({
    rotationDeg: decomposed.rotationDeg,
    flipH: decomposed.flipH,
    flipV: decomposed.flipV,
  });

  return {
    xml: wrapShapeXml({
      shapeId,
      name: shapeDisplayName(el, `Ellipse ${shapeId}`),
      xEmu: pxToEmu(decomposed.x),
      yEmu: pxToEmu(decomposed.y),
      cxEmu: Math.max(1, pxToEmu(decomposed.width)),
      cyEmu: Math.max(1, pxToEmu(decomposed.height)),
      geomXml,
      fillXml,
      strokeXml,
      effectXml,
      xfrmAttr,
    }),
    shapeIds: [shapeId],
  };
}

function convertLine(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const rawX1 = parseSvgLengthPx(el.getAttribute('x1'), 0, { referencePx: state.canvasWidthPx });
  const rawY1 = parseSvgLengthPx(el.getAttribute('y1'), 0, { referencePx: state.canvasHeightPx });
  const rawX2 = parseSvgLengthPx(el.getAttribute('x2'), 0, { referencePx: state.canvasWidthPx });
  const rawY2 = parseSvgLengthPx(el.getAttribute('y2'), 0, { referencePx: state.canvasHeightPx });

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const p1 = applyMatrix(combinedM, rawX1, rawY1);
  const p2 = applyMatrix(combinedM, rawX2, rawY2);

  const minX = Math.min(p1.x, p2.x);
  const minY = Math.min(p1.y, p2.y);
  const wPx = Math.abs(p2.x - p1.x);
  const hPx = Math.abs(p2.y - p1.y);
  const scale = matrixLinearScale(combinedM);

  const strokeXml = buildStrokeXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    geometryScale: scale,
    gradientSize: { width: Math.max(wPx, 1), height: Math.max(hPx, 1) },
  });
  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    scale,
  );
  const shapeId = state.allocator.nextShapeId();
  const presetOverride = extractPresetGeomOverride(el);

  const flipAttr = formatXfrmAttributes({
    flipH: p1.x > p2.x,
    flipV: p1.y > p2.y,
  });

  const cxEmu = wPx > 0 ? pxToEmu(wPx) : 1;
  const cyEmu = hPx > 0 ? pxToEmu(hPx) : 1;
  const geomXml = presetOverride?.geomXml ?? '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>';

  return {
    xml: wrapConnectorXml({
      shapeId,
      name: shapeDisplayName(el, `Line ${shapeId}`),
      xEmu: pxToEmu(minX),
      yEmu: pxToEmu(minY),
      cxEmu,
      cyEmu,
      geomXml,
      strokeXml,
      effectXml,
      xfrmAttr: flipAttr,
    }),
    shapeIds: [shapeId],
  };
}

function convertFreeformCommands(
  el: Element,
  commands: readonly NormalizedPathCommand[],
  frame: TraversalFrame,
  state: ConversionState,
  defaultNamePrefix: string,
): EmittedFragment | null {
  if (commands.length === 0) return null;
  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const cg = pathCommandsToCustomGeomXml(commands, combinedM);
  if (cg.cxEmu <= 0 && cg.cyEmu <= 0) return null;

  const scale = matrixLinearScale(combinedM);
  const presetOverride = extractPresetGeomOverride(el);
  const geomXml = presetOverride?.geomXml ?? cg.custGeomXml;
  const fillXml = buildFillXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    gradientSize: { width: cg.widthPx, height: cg.heightPx },
  });
  const strokeXml = buildStrokeXml(el, frame.inherited, state.defs, {
    opacityMultiplier: frame.opacityMultiplier,
    geometryScale: scale,
    gradientSize: { width: cg.widthPx, height: cg.heightPx },
  });
  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    scale,
  );
  const shapeId = state.allocator.nextShapeId();
  return {
    xml: wrapShapeXml({
      shapeId,
      name: shapeDisplayName(el, `${defaultNamePrefix} ${shapeId}`),
      xEmu: cg.xEmu,
      yEmu: cg.yEmu,
      cxEmu: Math.max(1, cg.cxEmu),
      cyEmu: Math.max(1, cg.cyEmu),
      geomXml,
      fillXml,
      strokeXml,
      effectXml,
    }),
    shapeIds: [shapeId],
  };
}

function convertPath(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const d = el.getAttribute('d');
  if (!d || !d.trim()) return null;
  const commands = parseAndNormalizeSvgPath(d);
  return convertFreeformCommands(el, commands, frame, state, 'Path');
}

function convertPoly(
  el: Element,
  closed: boolean,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const pts = parseSvgPoints(el.getAttribute('points') ?? '');
  if (pts.length < 2) return null;
  const cmds: NormalizedPathCommand[] = pts.map((pt, idx) => ({
    cmd: idx === 0 ? 'M' : 'L',
    args: [pt.x, pt.y],
  }));
  if (closed) {
    cmds.push({ cmd: 'Z', args: [] });
  }
  return convertFreeformCommands(el, cmds, frame, state, closed ? 'Polygon' : 'Polyline');
}

// ---------------------------------------------------------------------------
// Text Converter (`<text>` + multi-`<tspan>`, metrics-v1 baseline, inline formulas, links)
// ---------------------------------------------------------------------------

interface TextRunStyleState {
  readonly fontSizePx: number;
  readonly fontFamily: string;
  readonly fontWeight: string;
  readonly fontStyle: string;
  readonly textDecoration: string;
  readonly letterSpacingPx: number;
  readonly baselineShift: number;
  readonly fillRaw: string;
  readonly fillOpacity: number | undefined;
  readonly strokeRaw: string;
  readonly strokeWidthPx: number;
  readonly strokeOpacity: number | undefined;
  readonly hyperlink?: { readonly rId: string; readonly action?: string };
}

interface TextRun {
  readonly text: string;
  readonly style: TextRunStyleState;
  readonly inlineFormulaLatex?: string;
}

interface TextParagraph {
  readonly runs: TextRun[];
  readonly dyPx?: number;
}

function parseLetterSpacingPx(raw: string | undefined, fontSizePx: number): number {
  if (!raw) return 0;
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || trimmed === 'normal') return 0;
  return parseSvgLengthPx(trimmed, 0, { fontSizePx });
}

function parseBaselineShiftOoxml(raw: string | undefined, fontSizePx: number): number {
  if (!raw) return 0;
  const t = raw.trim().toLowerCase();
  if (!t || t === 'baseline' || t === '0') return 0;
  if (t === 'super') return 30_000;
  if (t === 'sub') return -25_000;
  if (t.endsWith('%')) {
    const pct = Number.parseFloat(t.slice(0, -1));
    return Number.isFinite(pct) ? Math.round(pct * 1000) : 0;
  }
  const px = parseSvgLengthPx(t, 0, { fontSizePx });
  return fontSizePx > 0 ? Math.round((px / fontSizePx) * 100_000) : 0;
}

function overlayRunStyle(
  parent: TextRunStyleState,
  el: Element,
  scale: number,
  opacityMultiplier: number,
  hyperlink?: { readonly rId: string; readonly action?: string },
): TextRunStyleState {
  const inline = parseInlineStyle(el.getAttribute('style'));
  const own = (k: string): string | undefined => {
    const v = inline[k] ?? el.getAttribute(k);
    return v !== null && v !== undefined && v !== '' ? v : undefined;
  };

  const fsRaw = own('font-size');
  const fontSizePx =
    fsRaw !== undefined
      ? parseSvgLengthPx(fsRaw, parent.fontSizePx / scale, { fontSizePx: parent.fontSizePx / scale }) *
        scale
      : parent.fontSizePx;

  const lsRaw = own('letter-spacing');
  const letterSpacingPx =
    lsRaw !== undefined ? parseLetterSpacingPx(lsRaw, fontSizePx / scale) * scale : parent.letterSpacingPx;

  const bsRaw = own('baseline-shift');
  const baselineShift =
    bsRaw !== undefined ? parseBaselineShiftOoxml(bsRaw, fontSizePx / scale) : parent.baselineShift;

  const elOp = parseOpacityValue(own('opacity'), 1);
  const fillOpRaw = own('fill-opacity');
  const fillOpacity =
    fillOpRaw !== undefined || elOp < 1
      ? combineOpacities(
          parent.fillOpacity,
          elOp,
          fillOpRaw !== undefined ? parseOpacityValue(fillOpRaw, 1) : 1,
        )
      : parent.fillOpacity;

  const strokeOpRaw = own('stroke-opacity');
  const strokeOpacity =
    strokeOpRaw !== undefined || elOp < 1
      ? combineOpacities(
          parent.strokeOpacity,
          elOp,
          strokeOpRaw !== undefined ? parseOpacityValue(strokeOpRaw, 1) : 1,
        )
      : parent.strokeOpacity;

  const swRaw = own('stroke-width');
  const strokeWidthPx =
    swRaw !== undefined ? parseSvgLengthPx(swRaw, parent.strokeWidthPx / scale) * scale : parent.strokeWidthPx;

  const effLink = hyperlink ?? parent.hyperlink;
  return {
    fontSizePx,
    fontFamily: own('font-family') ?? parent.fontFamily,
    fontWeight: own('font-weight') ?? parent.fontWeight,
    fontStyle: own('font-style') ?? parent.fontStyle,
    textDecoration: own('text-decoration') ?? parent.textDecoration,
    letterSpacingPx,
    baselineShift,
    fillRaw: own('fill') ?? parent.fillRaw,
    fillOpacity: combineOpacities(fillOpacity, opacityMultiplier < 1 ? opacityMultiplier : undefined),
    strokeRaw: own('stroke') ?? parent.strokeRaw,
    strokeWidthPx,
    strokeOpacity,
    ...(effLink !== undefined ? { hyperlink: effLink } : {}),
  };
}

function normalizeWhitespaceText(raw: string, preserve: boolean): string {
  if (preserve) {
    return raw.replace(/[\t\r\n]/g, ' ');
  }
  return raw.replace(/[\t\r\n]+/g, ' ').replace(/ {2,}/g, ' ');
}

function buildTextRunPropertiesXml(
  run: TextRun,
  defaultFonts: FontFamilyPair,
  state: ConversionState,
  effectXml = '',
): string {
  const s = run.style;
  const sz = fontPxToHundredthsPt(s.fontSizePx);
  const bold = isBoldFontWeight(s.fontWeight);
  const italic = isItalicFontStyle(s.fontStyle);
  const dec = s.textDecoration.toLowerCase();
  const underline = dec.includes('underline');
  const strike = dec.includes('line-through');

  const attrs: string[] = [
    `lang="${escapeXmlAttr(detectTextLang(run.text, state.primaryLanguage))}"`,
    `sz="${sz}"`,
  ];
  if (bold) attrs.push('b="1"');
  if (italic) attrs.push('i="1"');
  if (underline) {
    attrs.push('u="sng"');
  } else if (s.hyperlink) {
    attrs.push('u="none"');
  }
  if (strike) attrs.push('strike="sngStrike"');
  if (Math.abs(s.letterSpacingPx) > 1e-4) {
    const spc = Math.max(-400_000, Math.min(400_000, Math.round(s.letterSpacingPx * 75)));
    if (spc !== 0) {
      attrs.push(`spc="${spc}"`);
    }
  }
  if (s.baselineShift !== 0) {
    attrs.push(`baseline="${Math.round(s.baselineShift)}"`);
  }
  attrs.push('dirty="0"');

  // Strict RPR_CHILD_ORDER: ln -> fill -> effectLst -> latin -> ea -> cs -> hlinkClick
  let lnXml = '';
  if (s.strokeRaw && !['none', 'transparent'].includes(s.strokeRaw.trim().toLowerCase()) && s.strokeWidthPx > 0) {
    const parsedStroke = parseSvgColor(s.strokeRaw);
    if (parsedStroke.hex) {
      const wEmu = pxToEmu(s.strokeWidthPx);
      lnXml = `<a:ln w="${wEmu}">${buildSolidFillXml(
        parsedStroke.hex,
        combineOpacities(s.strokeOpacity, parsedStroke.alpha),
      )}</a:ln>`;
    }
  }

  let fillXml: string;
  const gradId = resolveUrlRefId(s.fillRaw);
  if (gradId) {
    const server = state.defs.getPaintServer(gradId);
    fillXml = server ? buildGradientFillXml(server, state.defs, s.fillOpacity) : '<a:noFill/>';
  } else {
    const parsedFill = parseSvgColor(s.fillRaw);
    fillXml = parsedFill.hex
      ? buildSolidFillXml(parsedFill.hex, combineOpacities(s.fillOpacity, parsedFill.alpha))
      : '<a:noFill/>';
  }

  const fonts = s.fontFamily
    ? resolveFontFamilyPair(s.fontFamily, state.primaryLanguage)
    : defaultFonts;

  const hlinkXml = s.hyperlink ? buildHlinkClickXml(s.hyperlink) : '';

  return (
    `<a:rPr ${attrs.join(' ')}>` +
    lnXml +
    fillXml +
    effectXml +
    `<a:latin typeface="${escapeXmlAttr(fonts.latin)}"/>` +
    `<a:ea typeface="${escapeXmlAttr(fonts.ea)}"/>` +
    `<a:cs typeface="${escapeXmlAttr(fonts.cs)}"/>` +
    hlinkXml +
    '</a:rPr>'
  );
}

function registerInlineMathNamespaces(xml: string, state: ConversionState): void {
  if (xml.includes('mc:') || xml.includes('<mc:')) {
    state.extraSlideNamespaces.mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  }
  if (xml.includes('a14:') || xml.includes('<a14:')) {
    state.extraSlideNamespaces.a14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
  }
  if (xml.includes('m:') || xml.includes('<m:')) {
    state.extraSlideNamespaces.m = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
  }
}

function convertText(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const rawX = parseSvgLengthPx(el.getAttribute('x'), 0, { referencePx: state.canvasWidthPx });
  const rawY = parseSvgLengthPx(el.getAttribute('y'), 0, { referencePx: state.canvasHeightPx });

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  const scaleX = Math.hypot(combinedM[0], combinedM[1]) || 1;
  const scaleY = Math.hypot(combinedM[2], combinedM[3]) || 1;
  const textScale = scaleY;

  const fontSizeBase = parseSvgLengthPx(getEffectiveAttr(el, 'font-size', frame.inherited), 16, {
    fontSizePx: 16,
  });
  const fontSizePx = fontSizeBase * textScale;
  const fontFamily = getEffectiveAttr(el, 'font-family', frame.inherited) ?? '';
  const fontWeight = getEffectiveAttr(el, 'font-weight', frame.inherited) ?? '400';
  const fontStyle = getEffectiveAttr(el, 'font-style', frame.inherited) ?? 'normal';
  const textDecoration = getEffectiveAttr(el, 'text-decoration', frame.inherited) ?? 'none';
  const textAnchorRaw = (getEffectiveAttr(el, 'text-anchor', frame.inherited) ?? 'start')
    .trim()
    .toLowerCase();
  const textAnchor: 'start' | 'middle' | 'end' =
    textAnchorRaw === 'middle' ? 'middle' : textAnchorRaw === 'end' ? 'end' : 'start';

  const letterSpacingPx =
    parseLetterSpacingPx(getEffectiveAttr(el, 'letter-spacing', frame.inherited), fontSizeBase) *
    scaleX;
  const fillRaw = getEffectiveAttr(el, 'fill', frame.inherited) ?? '#000000';
  const fillOpacity = computeEffectiveFillOpacity(el, frame.inherited, frame.opacityMultiplier);
  const strokeRaw = getEffectiveAttr(el, 'stroke', frame.inherited) ?? '';
  const strokeWidthPx =
    parseSvgLengthPx(getEffectiveAttr(el, 'stroke-width', frame.inherited), 1) * textScale;
  const strokeOpacity = computeEffectiveStrokeOpacity(el, frame.inherited, frame.opacityMultiplier);

  const baseStyle: TextRunStyleState = {
    fontSizePx,
    fontFamily,
    fontWeight,
    fontStyle,
    textDecoration,
    letterSpacingPx,
    baselineShift: 0,
    fillRaw,
    fillOpacity,
    strokeRaw,
    strokeWidthPx,
    strokeOpacity,
  };

  const defaultFonts = resolveFontFamilyPair(fontFamily, state.primaryLanguage);
  const rootPreserve = el.getAttribute('xml:space') === 'preserve';

  const paragraphs: TextParagraph[] = [{ runs: [] }];
  let currentBaselineRawY = rawY;

  const pushTextRun = (text: string, style: TextRunStyleState, inlineFormulaLatex?: string): void => {
    if (!text && !inlineFormulaLatex) return;
    paragraphs[paragraphs.length - 1]!.runs.push({
      text,
      style,
      ...(inlineFormulaLatex !== undefined ? { inlineFormulaLatex } : {}),
    });
  };

  const walkChildren = (
    parent: Element,
    curStyle: TextRunStyleState,
    preserve: boolean,
  ): void => {
    if (!parent.childNodes) return;
    for (let i = 0; i < parent.childNodes.length; i += 1) {
      const node = parent.childNodes.item(i);
      if (!node) continue;
      if (node.nodeType === 3 || node.nodeType === 4) {
        const rawText = node.nodeValue ?? '';
        const cleaned = normalizeWhitespaceText(rawText, preserve);
        if (cleaned.length > 0) {
          pushTextRun(cleaned, curStyle);
        }
        continue;
      }
      if (!isElementNode(node)) continue;
      const tag = localTagName(node);
      const childPreserve =
        node.getAttribute('xml:space') === 'preserve'
          ? true
          : node.getAttribute('xml:space') === 'default'
            ? false
            : preserve;

      if (tag === 'a') {
        const href = getHrefAttr(node);
        const link = href ? registerHyperlink(state, href) ?? undefined : undefined;
        const linkStyle = overlayRunStyle(curStyle, node, textScale, 1, link);
        walkChildren(node, linkStyle, childPreserve);
        continue;
      }

      if (tag === 'tspan') {
        const dyAttr = node.getAttribute('dy');
        const yAttr = node.getAttribute('y');
        const tspanStyle = overlayRunStyle(curStyle, node, textScale, 1);

        let startsNewLine = false;
        let lineDyPx: number | undefined;
        if (dyAttr !== null && dyAttr.trim() !== '') {
          const dyVal = parseSvgLengthPx(dyAttr, 0, { fontSizePx: tspanStyle.fontSizePx / textScale });
          if (Math.abs(dyVal) > 1e-4 && paragraphs[paragraphs.length - 1]!.runs.length > 0) {
            startsNewLine = true;
            lineDyPx = dyVal * textScale;
            currentBaselineRawY += dyVal;
          }
        } else if (yAttr !== null && yAttr.trim() !== '') {
          const yVal = parseSvgLengthPx(yAttr, currentBaselineRawY, {
            referencePx: state.canvasHeightPx,
          });
          if (
            Math.abs(yVal - currentBaselineRawY) > 1e-4 &&
            paragraphs[paragraphs.length - 1]!.runs.length > 0
          ) {
            startsNewLine = true;
            lineDyPx = (yVal - currentBaselineRawY) * textScale;
            currentBaselineRawY = yVal;
          }
        }

        if (startsNewLine) {
          paragraphs.push({
            runs: [],
            ...(lineDyPx !== undefined ? { dyPx: lineDyPx } : {}),
          });
        }

        const inlineFormula = node.getAttribute('data-pptx-inline-formula')?.trim();
        if (inlineFormula) {
          const preview = (node.textContent ?? '').trim() || inlineFormula;
          pushTextRun(preview, tspanStyle, inlineFormula);
        } else {
          walkChildren(node, tspanStyle, childPreserve);
        }
      }
    }
  };

  walkChildren(el, baseStyle, rootPreserve);

  // Trim leading/trailing whitespace on each paragraph when xml:space != preserve
  const nonEmptyParagraphs: TextParagraph[] = [];
  for (const p of paragraphs) {
    if (!rootPreserve && p.runs.length > 0) {
      const first = p.runs[0]!;
      if (!first.inlineFormulaLatex) {
        const trimmedStart = first.text.replace(/^ +/, '');
        p.runs[0] = { ...first, text: trimmedStart };
      }
      const lastIdx = p.runs.length - 1;
      const last = p.runs[lastIdx]!;
      if (!last.inlineFormulaLatex) {
        const trimmedEnd = last.text.replace(/ +$/, '');
        p.runs[lastIdx] = { ...last, text: trimmedEnd };
      }
    }
    const filtered = p.runs.filter((r) => r.text.length > 0 || r.inlineFormulaLatex);
    if (filtered.length > 0) {
      nonEmptyParagraphs.push({
        runs: filtered,
        ...(p.dyPx !== undefined ? { dyPx: p.dyPx } : {}),
      });
    }
  }

  if (nonEmptyParagraphs.length === 0) {
    return null;
  }

  // Estimate width per paragraph and total height
  let maxLineWidthPx = 0;
  for (const para of nonEmptyParagraphs) {
    let lineW = 0;
    for (const run of para.runs) {
      lineW += estimateTextWidthPx(
        run.text,
        run.style.fontSizePx,
        run.style.fontFamily || fontFamily,
        run.style.letterSpacingPx,
        { fontWeight: run.style.fontWeight, fontStyle: run.style.fontStyle },
      );
    }
    if (lineW > maxLineWidthPx) maxLineWidthPx = lineW;
  }

  // Headroom prevents unexpected PowerPoint font-substitution line wraps
  const headroomPad = Math.max(8, fontSizePx * 0.45);
  const frameWidthPx = Math.max(16, maxLineWidthPx * 1.1 + headroomPad);

  // Compute exact metrics-v1 first-line baseline offset
  const firstParaRuns: BaselineRunSpec[] = nonEmptyParagraphs[0]!.runs.map((r) => ({
    text: r.text,
    fontSizePx: r.style.fontSizePx,
    fontFamily: r.style.fontFamily || fontFamily,
    fontWeight: r.style.fontWeight,
    fontStyle: r.style.fontStyle,
  }));

  const firstBaselineOffsetPx = computeRunsBaselineOffsetPx(firstParaRuns, defaultFonts, {
    defaultSizePx: fontSizePx,
    ...(state.primaryLanguage !== undefined ? { language: state.primaryLanguage } : {}),
  });

  // Compute total height
  let totalHeightPx = fontSizePx * 1.45;
  if (nonEmptyParagraphs.length > 1) {
    let extraH = 0;
    for (let i = 1; i < nonEmptyParagraphs.length; i += 1) {
      extraH += Math.max(fontSizePx * 1.2, Math.abs(nonEmptyParagraphs[i]!.dyPx ?? fontSizePx * 1.35));
    }
    totalHeightPx = extraH + fontSizePx * 1.45;
  }

  // Compute frame anchor in local pre-transform coordinates, then map through affine transform
  const unscaledFrameW = frameWidthPx / scaleX;
  const unscaledFrameH = totalHeightPx / scaleY;
  const unscaledBaselineOffset = firstBaselineOffsetPx / scaleY;

  let localLeft: number;
  let algnAttr: 'l' | 'ctr' | 'r';
  if (textAnchor === 'middle') {
    localLeft = rawX - unscaledFrameW / 2;
    algnAttr = 'ctr';
  } else if (textAnchor === 'end') {
    localLeft = rawX - unscaledFrameW;
    algnAttr = 'r';
  } else {
    localLeft = rawX;
    algnAttr = 'l';
  }
  const localTop = rawY - unscaledBaselineOffset;

  const decomposed = decomposeTransformForRect(
    combinedM,
    localLeft,
    localTop,
    unscaledFrameW,
    unscaledFrameH,
  );

  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    textScale,
  );

  const pXmlParts: string[] = [];
  for (let pIdx = 0; pIdx < nonEmptyParagraphs.length; pIdx += 1) {
    const para = nonEmptyParagraphs[pIdx]!;
    let pPrInner = '';
    if (pIdx > 0 && para.dyPx !== undefined && para.dyPx > 0) {
      const spcPts = fontPxToHundredthsPt(para.dyPx);
      pPrInner = `<a:lnSpc><a:spcPts val="${spcPts}"/></a:lnSpc>`;
    }
    const pPrXml = pPrInner
      ? `<a:pPr algn="${algnAttr}">${pPrInner}</a:pPr>`
      : `<a:pPr algn="${algnAttr}"/>`;

    const runsXml: string[] = [];
    for (const run of para.runs) {
      if (run.inlineFormulaLatex && state.hooks?.compileInlineFormula) {
        const parsedColor = parseSvgColor(run.style.fillRaw);
        const inlineXml = state.hooks.compileInlineFormula(run.inlineFormulaLatex, {
          fontSizeHpt: fontPxToHundredthsPt(run.style.fontSizePx),
          ...(parsedColor.hex ? { colorHex: parsedColor.hex } : {}),
          bold: isBoldFontWeight(run.style.fontWeight),
          italic: isItalicFontStyle(run.style.fontStyle),
        });
        registerInlineMathNamespaces(inlineXml, state);
        runsXml.push(inlineXml);
        continue;
      }

      const rPrXml = buildTextRunPropertiesXml(run, defaultFonts, state, effectXml);
      const needsPreserve =
        run.text !== run.text.trim() || run.text.includes('  ');
      const spaceAttr = needsPreserve ? ' xml:space="preserve"' : '';
      runsXml.push(`<a:r>${rPrXml}<a:t${spaceAttr}>${escapeXmlText(run.text)}</a:t></a:r>`);
    }

    pXmlParts.push(`<a:p>${pPrXml}${runsXml.join('')}</a:p>`);
  }

  const txBodyXml =
    '<p:txBody>' +
    '<a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></a:bodyPr>' +
    '<a:lstStyle/>' +
    pXmlParts.join('') +
    '</p:txBody>';

  const xfrmAttr = formatXfrmAttributes({
    rotationDeg: decomposed.rotationDeg,
    flipH: decomposed.flipH,
    flipV: decomposed.flipV,
  });

  const shapeId = state.allocator.nextShapeId();
  return {
    xml: wrapShapeXml({
      shapeId,
      name: shapeDisplayName(el, `Text ${shapeId}`),
      xEmu: pxToEmu(decomposed.x),
      yEmu: pxToEmu(decomposed.y),
      cxEmu: Math.max(1, pxToEmu(decomposed.width)),
      cyEmu: Math.max(1, pxToEmu(decomposed.height)),
      geomXml: '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
      fillXml: '<a:noFill/>',
      strokeXml: '<a:ln><a:noFill/></a:ln>',
      xfrmAttr,
      txBodyXml,
    }),
    shapeIds: [shapeId],
  };
}

// ---------------------------------------------------------------------------
// Image Converter (`<image>` data URI PNG/JPEG/GIF/SVG, preserveAspectRatio slice/meet, clipPath)
// ---------------------------------------------------------------------------

interface DecodedImagePayload {
  readonly ext: 'png' | 'jpeg' | 'gif' | 'svg';
  readonly contentType: string;
  readonly bytes: Uint8Array;
}

function decodeDataImageUri(href: string): DecodedImagePayload | null {
  const m = /^data:(image\/[a-z0-9.+-]+)(?:;charset=[^;,]+)?(?:;(base64))?,([\s\S]*)$/i.exec(
    href.trim(),
  );
  if (!m) return null;
  const mime = m[1]!.toLowerCase();
  const isBase64 = Boolean(m[2]);
  const payload = m[3] ?? '';

  let ext: DecodedImagePayload['ext'];
  let contentType: string;
  if (mime === 'image/png') {
    ext = 'png';
    contentType = 'image/png';
  } else if (mime === 'image/jpeg' || mime === 'image/jpg') {
    ext = 'jpeg';
    contentType = 'image/jpeg';
  } else if (mime === 'image/gif') {
    ext = 'gif';
    contentType = 'image/gif';
  } else if (mime === 'image/svg+xml') {
    ext = 'svg';
    contentType = 'image/svg+xml';
  } else {
    return null;
  }

  let bytes: Uint8Array;
  if (isBase64) {
    const cleaned = payload.replace(/\s+/g, '');
    bytes = Uint8Array.from(Buffer.from(cleaned, 'base64'));
  } else {
    bytes = Uint8Array.from(Buffer.from(decodeURIComponent(payload), 'utf8'));
  }

  return bytes.length > 0 ? { ext, contentType, bytes } : null;
}

function sniffSvgImageDimensions(bytes: Uint8Array): { width: number; height: number } | null {
  try {
    const text = new TextDecoder('utf-8').decode(bytes);
    const parser = new DOMParser();
    const doc = parser.parseFromString(text, 'image/svg+xml');
    const root = doc.documentElement;
    if (!root) return null;
    const { widthPx, heightPx } = parseSvgCanvas(root, 0, 0);
    return widthPx > 0 && heightPx > 0 ? { width: widthPx, height: heightPx } : null;
  } catch {
    return null;
  }
}

function parsePreserveAspectRatio(
  raw: string | null,
): { readonly align: string; readonly mode: 'meet' | 'slice' } {
  if (!raw || !raw.trim()) {
    return { align: 'xMidYMid', mode: 'meet' };
  }
  const tokens = raw.trim().split(/\s+/);
  const align = tokens[0] ?? 'xMidYMid';
  if (align === 'none') {
    return { align: 'none', mode: 'meet' };
  }
  const mode = tokens[1] === 'slice' ? 'slice' : 'meet';
  return {
    align: ASPECT_RATIO_ANCHORS[align] ? align : 'xMidYMid',
    mode,
  };
}

function computeSliceSrcRect(
  imgW: number,
  imgH: number,
  boxW: number,
  boxH: number,
  align: string,
): { l: number; t: number; r: number; b: number } | null {
  if (imgW <= 0 || imgH <= 0 || boxW <= 0 || boxH <= 0) return null;
  const scale = Math.max(boxW / imgW, boxH / imgH);
  const visibleW = boxW / scale;
  const visibleH = boxH / scale;
  if (Math.abs(visibleW - imgW) < 1e-6 && Math.abs(visibleH - imgH) < 1e-6) {
    return null;
  }

  const [xAnchor, yAnchor] = ASPECT_RATIO_ANCHORS[align] ?? [0.5, 0.5];
  const cropWTotal = Math.max(0, Math.min(99_999, Math.round((1 - visibleW / imgW) * 100_000)));
  const cropHTotal = Math.max(0, Math.min(99_999, Math.round((1 - visibleH / imgH) * 100_000)));
  const l = Math.max(0, Math.min(cropWTotal, Math.round(cropWTotal * xAnchor)));
  const t = Math.max(0, Math.min(cropHTotal, Math.round(cropHTotal * yAnchor)));
  const r = cropWTotal - l;
  const b = cropHTotal - t;
  if (l === 0 && t === 0 && r === 0 && b === 0) return null;
  return { l, t, r, b };
}

function resolveImageClipGeometry(
  el: Element,
  boxW: number,
  boxH: number,
  defs: DefsRegistry,
): string {
  const clipRef = el.getAttribute('clip-path');
  const clipId = resolveUrlRefId(clipRef);
  if (!clipId) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
  const clipEl = defs.getClipPath(clipId);
  if (!clipEl) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

  const shape = directChildren(clipEl).find((c) =>
    ['rect', 'circle', 'ellipse', 'path', 'polygon'].includes(localTagName(c)),
  );
  if (!shape) return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';

  const tag = localTagName(shape);
  if (tag === 'circle' || tag === 'ellipse') {
    return '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>';
  }
  if (tag === 'rect') {
    const rx = parseSvgLengthPx(shape.getAttribute('rx'), 0, { referencePx: boxW });
    const ry = parseSvgLengthPx(shape.getAttribute('ry'), rx, { referencePx: boxH });
    if (rx > 0 && pxToEmu(rx) === pxToEmu(ry)) {
      const shortSide = Math.min(boxW, boxH);
      const adj = Math.max(0, Math.min(50_000, Math.round((Math.min(rx, shortSide / 2) / shortSide) * 100_000)));
      return `<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom>`;
    }
    if (rx > 0 || ry > 0) {
      return buildRoundRectCustGeomXml(boxW, boxH, rx, ry);
    }
  }
  if (tag === 'path') {
    const d = shape.getAttribute('d');
    if (d) {
      const cmds = parseAndNormalizeSvgPath(d);
      if (cmds.length > 0) {
        return pathCommandsToCustomGeomXml(cmds).custGeomXml;
      }
    }
  }
  return '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>';
}

function convertImage(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
): EmittedFragment | null {
  const href = getHrefAttr(el);
  if (!href) return null;

  const decoded = decodeDataImageUri(href);
  if (!decoded) return null;

  const rawX = parseSvgLengthPx(el.getAttribute('x'), 0, { referencePx: state.canvasWidthPx });
  const rawY = parseSvgLengthPx(el.getAttribute('y'), 0, { referencePx: state.canvasHeightPx });
  const rawW = parseSvgLengthPx(el.getAttribute('width'), 0, { referencePx: state.canvasWidthPx });
  const rawH = parseSvgLengthPx(el.getAttribute('height'), 0, { referencePx: state.canvasHeightPx });
  if (rawW <= 0 || rawH <= 0) return null;

  const localM = parseTransformAttr(el.getAttribute('transform'));
  const combinedM = multiplyMatrix(frame.matrix, localM);
  let decomposed = decomposeTransformForRect(combinedM, rawX, rawY, rawW, rawH);

  const dims =
    decoded.ext === 'svg'
      ? sniffSvgImageDimensions(decoded.bytes)
      : sniffImageDimensions(decoded.bytes);

  const { align, mode } = parsePreserveAspectRatio(el.getAttribute('preserveAspectRatio'));
  let srcRectXml = '';
  if (dims && align !== 'none') {
    if (mode === 'slice') {
      const rect = computeSliceSrcRect(
        dims.width,
        dims.height,
        decomposed.width,
        decomposed.height,
        align,
      );
      if (rect) {
        srcRectXml = `<a:srcRect l="${rect.l}" t="${rect.t}" r="${rect.r}" b="${rect.b}"/>`;
      }
    } else if (mode === 'meet' && el.getAttribute('preserveAspectRatio')) {
      const scaleFit = Math.min(decomposed.width / dims.width, decomposed.height / dims.height);
      const fitW = dims.width * scaleFit;
      const fitH = dims.height * scaleFit;
      const [ax, ay] = ASPECT_RATIO_ANCHORS[align] ?? [0.5, 0.5];
      decomposed = {
        ...decomposed,
        x: decomposed.x + (decomposed.width - fitW) * ax,
        y: decomposed.y + (decomposed.height - fitH) * ay,
        width: fitW,
        height: fitH,
      };
    }
  }

  const mediaIndex = state.allocator.nextMediaIndex();
  const partUri = `ppt/media/image${mediaIndex}.${decoded.ext}`;
  const rId = state.allocator.nextRelId();

  state.packageParts.push({
    partUri,
    contentTypeExtDefault: { ext: decoded.ext, contentType: decoded.contentType },
    bytes: decoded.bytes,
  });
  state.slideRels.push({
    rId,
    typeUri: REL_TYPE_IMAGE,
    targetPartOrExternalUri: partUri,
  });

  const elOp = combineOpacities(
    frame.opacityMultiplier,
    parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1),
  );
  const blipInner =
    elOp !== undefined && elOp < 1
      ? `<a:alphaModFix amt="${Math.max(0, Math.min(100_000, Math.round(elOp * 100_000)))}"/>`
      : '';
  const blipXml = blipInner
    ? `<a:blip r:embed="${rId}">${blipInner}</a:blip>`
    : `<a:blip r:embed="${rId}"/>`;

  const geomXml = resolveImageClipGeometry(el, decomposed.width, decomposed.height, state.defs);
  const scale = matrixLinearScale(combinedM);
  const effectXml = buildElementEffectXml(
    el,
    frame.inherited,
    state.defs,
    frame.opacityMultiplier,
    scale,
  );
  const xfrmAttr = formatXfrmAttributes({
    rotationDeg: decomposed.rotationDeg,
    flipH: decomposed.flipH,
    flipV: decomposed.flipV,
  });

  const shapeId = state.allocator.nextShapeId();
  const name = shapeDisplayName(el, `Picture ${shapeId}`);
  const xml =
    '<p:pic>' +
    '<p:nvPicPr>' +
    `<p:cNvPr id="${shapeId}" name="${escapeXmlAttr(name)}"/>` +
    '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>' +
    '<p:nvPr/>' +
    '</p:nvPicPr>' +
    `<p:blipFill>${blipXml}${srcRectXml}<a:stretch><a:fillRect/></a:stretch></p:blipFill>` +
    '<p:spPr>' +
    `<a:xfrm${xfrmAttr}><a:off x="${pxToEmu(decomposed.x)}" y="${pxToEmu(decomposed.y)}"/><a:ext cx="${Math.max(1, pxToEmu(decomposed.width))}" cy="${Math.max(1, pxToEmu(decomposed.height))}"/></a:xfrm>` +
    geomXml +
    effectXml +
    '</p:spPr>' +
    '</p:pic>';

  return { xml, shapeIds: [shapeId] };
}

// ---------------------------------------------------------------------------
// Native Object Replacement Hooks (`<g data-pptx-replace-with="chart|table|formula">`)
// ---------------------------------------------------------------------------

function extractMetadataJson(groupEl: Element): Record<string, unknown> | null {
  for (const ch of directChildren(groupEl)) {
    if (localTagName(ch) !== 'metadata') continue;
    const raw = (ch.textContent ?? '').trim();
    if (!raw) continue;
    try {
      const parsed: unknown = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        return parsed as Record<string, unknown>;
      }
    } catch {
      // Ignore invalid metadata JSON and fall back
    }
  }
  return null;
}

function resolveGroupBoundsPx(
  groupEl: Element,
  payload: Record<string, unknown>,
  matrix: AffineMatrix,
): { x: number; y: number; width: number; height: number } {
  const boundsAttr = groupEl.getAttribute('data-pptx-bounds')?.trim();
  let x = typeof payload.x === 'number' ? payload.x : 0;
  let y = typeof payload.y === 'number' ? payload.y : 0;
  let width = typeof payload.width === 'number' ? payload.width : 400;
  let height = typeof payload.height === 'number' ? payload.height : 240;

  if (boundsAttr) {
    const nums = boundsAttr
      .split(/[\s,]+/)
      .map((s) => Number.parseFloat(s))
      .filter((n) => Number.isFinite(n));
    if (nums.length >= 4) {
      x = nums[0]!;
      y = nums[1]!;
      width = nums[2]!;
      height = nums[3]!;
    }
  }

  const tl = applyMatrix(matrix, x, y);
  const br = applyMatrix(matrix, x + width, y + height);
  return {
    x: Math.min(tl.x, br.x),
    y: Math.min(tl.y, br.y),
    width: Math.max(1, Math.abs(br.x - tl.x)),
    height: Math.max(1, Math.abs(br.y - tl.y)),
  };
}

function collectFallbackTextContent(el: Element): string {
  const parts: string[] = [];
  const walk = (node: Element): void => {
    const tag = localTagName(node);
    if (tag === 'metadata' || tag === 'defs') return;
    if (tag === 'text') {
      const t = (node.textContent ?? '').trim();
      if (t) parts.push(t);
      return;
    }
    for (const ch of directChildren(node)) {
      walk(ch);
    }
  };
  walk(el);
  return parts.join(' ').trim();
}

function applyNativeHookResult(
  hookResult: CompiledNativeObjectResult,
  state: ConversionState,
): EmittedFragment[] {
  for (const rel of hookResult.slideRels) {
    state.slideRels.push(rel);
  }
  for (const part of hookResult.packageParts) {
    state.packageParts.push(part);
  }
  if (hookResult.extraSlideNamespaces) {
    for (const [prefix, uri] of Object.entries(hookResult.extraSlideNamespaces)) {
      state.extraSlideNamespaces[prefix] = uri;
    }
  }
  return hookResult.shapeXmlFragments.map((xml) => ({
    xml,
    shapeIds: extractShapeIdsFromXml(xml),
  }));
}

// ---------------------------------------------------------------------------
// Recursive DOM Dispatcher (`<g>`, `<a>`, `<use>`, and visual elements)
// ---------------------------------------------------------------------------

function convertNode(
  el: Element,
  frame: TraversalFrame,
  state: ConversionState,
  isTopLevel: boolean,
): EmittedFragment[] {
  const tag = localTagName(el);
  if (NON_VISUAL_TAGS.has(tag)) return [];
  if (isHiddenElement(el, frame.inherited)) return [];

  if (tag === 'g') {
    const localM = parseTransformAttr(el.getAttribute('transform'));
    const combinedM = multiplyMatrix(frame.matrix, localM);
    const nextInherited = extendInheritedStyles(frame.inherited, el);
    const elOp = parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1);
    const nextOpacity = frame.opacityMultiplier * elOp;
    const ownId = el.getAttribute('id')?.trim() || undefined;
    const animGroupId = isTopLevel ? ownId : frame.activeAnimGroupId;

    // Check `data-pptx-replace-with="chart|table|formula"` hook delegation
    const replaceKind = el.getAttribute('data-pptx-replace-with')?.trim().toLowerCase();
    if (
      (replaceKind === 'chart' || replaceKind === 'table' || replaceKind === 'formula') &&
      state.hooks
    ) {
      const payload = extractMetadataJson(el) ?? {};
      const boundsPx = resolveGroupBoundsPx(el, payload, combinedM);
      let hookResult: CompiledNativeObjectResult | undefined;
      if (replaceKind === 'chart' && state.hooks.compileChart) {
        hookResult = state.hooks.compileChart(payload, boundsPx, state.allocator);
      } else if (replaceKind === 'table' && state.hooks.compileTable) {
        hookResult = state.hooks.compileTable(payload, boundsPx, state.allocator);
      } else if (replaceKind === 'formula' && state.hooks.compileFormula) {
        const fallbackText =
          collectFallbackTextContent(el) ||
          (typeof payload.latex === 'string' ? payload.latex : '');
        hookResult = state.hooks.compileFormula(payload, boundsPx, fallbackText, state.allocator);
      }
      if (hookResult) {
        const emitted = applyNativeHookResult(hookResult, state);
        const ids = emitted.flatMap((e) => e.shapeIds);
        recordAnimTargetIds(state, ownId, ids);
        if (animGroupId && animGroupId !== ownId) {
          recordAnimTargetIds(state, animGroupId, ids);
        }
        return emitted;
      }
    }

    const childFrame: TraversalFrame = {
      matrix: combinedM,
      inherited: nextInherited,
      opacityMultiplier: nextOpacity,
      ...(animGroupId !== undefined ? { activeAnimGroupId: animGroupId } : {}),
    };

    const collected: EmittedFragment[] = [];
    for (const child of directChildren(el)) {
      collected.push(...convertNode(child, childFrame, state, false));
    }

    const ids = collected.flatMap((c) => c.shapeIds);
    recordAnimTargetIds(state, ownId, ids);
    if (animGroupId && animGroupId !== ownId) {
      recordAnimTargetIds(state, animGroupId, ids);
    }
    return collected;
  }

  if (tag === 'a') {
    const href = getHrefAttr(el);
    const link = href ? registerHyperlink(state, href) : null;
    const localM = parseTransformAttr(el.getAttribute('transform'));
    const nextFrame: TraversalFrame = {
      matrix: multiplyMatrix(frame.matrix, localM),
      inherited: extendInheritedStyles(frame.inherited, el),
      opacityMultiplier:
        frame.opacityMultiplier * parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1),
      ...(frame.activeAnimGroupId !== undefined
        ? { activeAnimGroupId: frame.activeAnimGroupId }
        : {}),
    };
    const collected: EmittedFragment[] = [];
    for (const child of directChildren(el)) {
      collected.push(...convertNode(child, nextFrame, state, false));
    }
    if (!link) return collected;
    return collected.map((frag) => ({
      xml: injectHyperlinkIntoShapesXml(frag.xml, link),
      shapeIds: frag.shapeIds,
    }));
  }

  if (tag === 'use') {
    const href = getHrefAttr(el);
    if (!href || !href.startsWith('#')) return [];
    const targetId = href.slice(1);
    if (state.activeUseIds.has(targetId)) return []; // Prevent infinite recursion
    const target = state.defs.getAnyById(targetId);
    if (!target) return [];

    const ux = parseSvgLengthPx(el.getAttribute('x'), 0, { referencePx: state.canvasWidthPx });
    const uy = parseSvgLengthPx(el.getAttribute('y'), 0, { referencePx: state.canvasHeightPx });
    const localM = parseTransformAttr(el.getAttribute('transform'));
    let combinedM = multiplyMatrix(frame.matrix, localM);
    if (ux !== 0 || uy !== 0) {
      combinedM = multiplyMatrix(combinedM, [1, 0, 0, 1, ux, uy]);
    }

    const useFrame: TraversalFrame = {
      matrix: combinedM,
      inherited: extendInheritedStyles(frame.inherited, el),
      opacityMultiplier:
        frame.opacityMultiplier * parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1),
      ...(frame.activeAnimGroupId !== undefined
        ? { activeAnimGroupId: frame.activeAnimGroupId }
        : {}),
    };

    state.activeUseIds.add(targetId);
    try {
      const emitted = convertNode(target, useFrame, state, false);
      const useId = el.getAttribute('id')?.trim() || undefined;
      const ids = emitted.flatMap((e) => e.shapeIds);
      recordAnimTargetIds(state, useId, ids);
      if (isTopLevel && frame.activeAnimGroupId) {
        recordAnimTargetIds(state, frame.activeAnimGroupId, ids);
      }
      return emitted;
    } finally {
      state.activeUseIds.delete(targetId);
    }
  }

  let single: EmittedFragment | null = null;
  if (tag === 'rect') {
    single = convertRect(el, frame, state);
  } else if (tag === 'circle') {
    single = convertCircle(el, frame, state);
  } else if (tag === 'ellipse') {
    single = convertEllipse(el, frame, state);
  } else if (tag === 'line') {
    single = convertLine(el, frame, state);
  } else if (tag === 'path') {
    single = convertPath(el, frame, state);
  } else if (tag === 'polygon') {
    single = convertPoly(el, true, frame, state);
  } else if (tag === 'polyline') {
    single = convertPoly(el, false, frame, state);
  } else if (tag === 'text') {
    single = convertText(el, frame, state);
  } else if (tag === 'image') {
    single = convertImage(el, frame, state);
  }

  if (!single) return [];
  const ownId = el.getAttribute('id')?.trim() || undefined;
  if (isTopLevel && ownId) {
    recordAnimTargetIds(state, ownId, single.shapeIds);
  }
  return [single];
}

/**
 * Converts a parsed SVG DOM (`<svg>` root element) or SVG markup string into DrawingML
 * `<p:spTree>` shape fragments, optional `<p:bg>` background, animation target map,
 * slide relationships, and auxiliary media/chart/workbook package parts.
 */
export function convertSvgDomToDrawingMl(
  svgRootOrMarkup: Element | string,
  options?: ConvertSvgDomOptions,
): ConvertSvgDomResult {
  let svgRoot: Element;
  if (typeof svgRootOrMarkup === 'string') {
    const parser = new DOMParser();
    const doc = parser.parseFromString(svgRootOrMarkup, 'image/svg+xml');
    if (!doc.documentElement) {
      throw new Error('Failed to parse SVG markup: missing root <svg> element');
    }
    svgRoot = doc.documentElement;
  } else {
    svgRoot = svgRootOrMarkup;
  }

  const { widthPx, heightPx, rootMatrix } = parseSvgCanvas(
    svgRoot,
    options?.defaultWidthPx ?? 1280,
    options?.defaultHeightPx ?? 720,
  );

  const defs = collectDefsRegistry(svgRoot);
  const allocator = options?.allocator ?? createDefaultNativeIdAllocator();
  const primaryLanguage =
    options?.primaryLanguage ?? svgRoot.getAttribute('lang')?.trim() ?? undefined;

  const state: ConversionState = {
    defs,
    allocator,
    hooks: options?.hooks,
    slideRels: [],
    packageParts: [],
    extraSlideNamespaces: {},
    animTargets: new Map<string, number[]>(),
    canvasWidthPx: widthPx,
    canvasHeightPx: heightPx,
    primaryLanguage,
    activeUseIds: new Set<string>(),
  };

  const rootFrame: TraversalFrame = {
    matrix: rootMatrix,
    inherited: extendInheritedStyles({}, svgRoot),
    opacityMultiplier: parseOpacityValue(getEffectiveAttr(svgRoot, 'opacity'), 1),
  };

  const shapeXmlFragments: string[] = [];
  let backgroundXml: string | undefined;
  let checkedFirstVisual = false;
  const extractBg = options?.extractBackground !== false;

  for (const child of directChildren(svgRoot)) {
    const tag = localTagName(child);
    if (NON_VISUAL_TAGS.has(tag) || isHiddenElement(child, rootFrame.inherited)) {
      continue;
    }

    if (!checkedFirstVisual) {
      checkedFirstVisual = true;
      if (extractBg) {
        const bgCandidate = tryExtractCanvasBackground(child, rootFrame, state);
        if (bgCandidate) {
          backgroundXml = bgCandidate;
          continue;
        }
      }
    }

    const fragments = convertNode(child, rootFrame, state, true);
    for (const frag of fragments) {
      shapeXmlFragments.push(frag.xml);
    }
  }

  return {
    shapeXmlFragments,
    ...(backgroundXml !== undefined ? { backgroundXml } : {}),
    animTargets: state.animTargets,
    slideRels: state.slideRels,
    packageParts: state.packageParts,
    extraSlideNamespaces: state.extraSlideNamespaces,
    widthPx,
    heightPx,
    widthEmu: pxToEmu(widthPx),
    heightEmu: pxToEmu(heightPx),
  };
}
