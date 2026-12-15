import { DOMParser, type Element, type Node } from '@xmldom/xmldom';
import type { SvgQualityDiagnostic } from '../../compiler.js';
import { pxToEmu, readCompilerAssetUtf8 } from '../types.js';

export const PPTX_SLIDE_EMU_MIN = 914_400;
export const PPTX_SLIDE_EMU_MAX = 51_206_400;

export type NativeSvgQualityRuleCode =
  | 'MALFORMED_XML'
  | 'INVALID_SVG_ROOT'
  | 'MISSING_VIEWBOX'
  | 'INVALID_VIEWBOX'
  | 'NON_ZERO_VIEWBOX_ORIGIN'
  | 'CANVAS_EMU_OUT_OF_RANGE'
  | 'FORBIDDEN_ELEMENT'
  | 'FORBIDDEN_EVENT_HANDLER'
  | 'INVALID_NATIVE_METADATA'
  | 'TEXT_CANVAS_OVERFLOW'
  | 'TEXT_BOUNDS_OVERFLOW'
  | 'TEXT_COLLISION'
  | 'LOW_CONTRAST';

export interface NativeSvgQualityIssue {
  readonly severity: 'error' | 'warning';
  readonly code: NativeSvgQualityRuleCode;
  readonly diagnosticCode: SvgQualityDiagnostic['code'];
  readonly message: string;
  readonly elementId?: string;
  readonly tagName?: string;
  readonly details?: Readonly<Record<string, unknown>>;
}

export interface NativeSvgQualityMetrics {
  readonly elementCount: number;
  readonly textCount: number;
  readonly nativeObjectCount: number;
  readonly minContrastRatio: number | null;
}

export interface NativeSvgQualityReport {
  readonly valid: boolean;
  readonly errors: readonly NativeSvgQualityIssue[];
  readonly warnings: readonly NativeSvgQualityIssue[];
  readonly diagnostics: readonly SvgQualityDiagnostic[];
  readonly metrics: NativeSvgQualityMetrics;
}

export interface NativeSvgQualityOptions {
  /** Tolerance in SVG px before flagging text overflow against canvas or `data-pptx-bounds` (default 2). */
  readonly overflowTolerancePx?: number;
  /** Default canvas background hex when no enclosing `<rect>` sits behind text (default `#FFFFFF`). */
  readonly defaultBackgroundHex?: string;
  /** Minimum contrast ratio for normal text (WCAG 2.1 AA default 4.5). */
  readonly minNormalTextContrast?: number;
  /** Minimum contrast ratio for large text (WCAG 2.1 AA default 3.0). */
  readonly minLargeTextContrast?: number;
}

// ---------------------------------------------------------------------------
// Font Advance Measurement (assets/font_advances.json + CJK 1.0em)
// ---------------------------------------------------------------------------

interface FontAdvancesTable {
  readonly families: Readonly<
    Record<string, Readonly<Record<string, { readonly advances?: Readonly<Record<string, number>> }>>>
  >;
}

let cachedFontAdvances: FontAdvancesTable | null = null;

function getFontAdvancesTable(): FontAdvancesTable {
  if (cachedFontAdvances) return cachedFontAdvances;
  try {
    const raw = readCompilerAssetUtf8('font_advances.json');
    cachedFontAdvances = JSON.parse(raw) as FontAdvancesTable;
  } catch {
    cachedFontAdvances = { families: {} };
  }
  return cachedFontAdvances;
}

function isCjkOrFullwidthCodePoint(cp: number): boolean {
  return (
    (cp >= 0x3000 && cp <= 0x303f) ||
    (cp >= 0x3040 && cp <= 0x30ff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xff00 && cp <= 0xffef)
  );
}

function isBoldWeight(weight: string | undefined): boolean {
  if (!weight) return false;
  const low = weight.trim().toLowerCase();
  if (low === 'bold' || low === 'bolder') return true;
  const num = Number(low);
  return Number.isFinite(num) && num >= 600;
}

function isItalicStyle(style: string | undefined): boolean {
  if (!style) return false;
  const low = style.trim().toLowerCase();
  return low === 'italic' || low === 'oblique';
}

export function measureTextWidthPx(
  text: string,
  options: {
    readonly fontSizePx: number;
    readonly fontFamily?: string;
    readonly fontWeight?: string;
    readonly fontStyle?: string;
    readonly letterSpacingPx?: number;
  },
): number {
  if (!text) return 0;
  const fontSize = Number.isFinite(options.fontSizePx) && options.fontSizePx > 0 ? options.fontSizePx : 16;
  const bold = isBoldWeight(options.fontWeight);
  const italic = isItalicStyle(options.fontStyle);
  const table = getFontAdvancesTable();

  const candidates = (options.fontFamily ?? 'arial')
    .split(',')
    .map((s) => s.trim().replace(/^["']|["']$/g, '').toLowerCase())
    .filter(Boolean);

  let familyEntry = table.families.arial;
  for (const cand of candidates) {
    if (table.families[cand]) {
      familyEntry = table.families[cand];
      break;
    }
  }
  const styleKey = bold && italic ? 'bold-italic' : bold ? 'bold' : italic ? 'italic' : 'regular';
  const advances = familyEntry?.[styleKey]?.advances ?? familyEntry?.regular?.advances;

  const chars = Array.from(text);
  let totalEm = 0;
  for (const ch of chars) {
    const cp = ch.codePointAt(0) ?? 0;
    if (isCjkOrFullwidthCodePoint(cp)) {
      totalEm += 1.0;
      continue;
    }
    const hit = advances?.[ch];
    if (typeof hit === 'number' && Number.isFinite(hit)) {
      totalEm += hit;
    } else if (ch === ' ') {
      totalEm += 0.28;
    } else if (ch >= 'A' && ch <= 'Z') {
      totalEm += 0.65;
    } else {
      totalEm += 0.55;
    }
  }

  const spacing = (options.letterSpacingPx ?? 0) * Math.max(0, chars.length - 1);
  return totalEm * fontSize + spacing;
}

// ---------------------------------------------------------------------------
// Color Parsing & WCAG 2.1 Contrast Math
// ---------------------------------------------------------------------------

export interface RgbColor {
  readonly r: number;
  readonly g: number;
  readonly b: number;
  readonly a: number;
}

const NAMED_COLORS: Readonly<Record<string, readonly [number, number, number]>> = {
  white: [255, 255, 255],
  black: [0, 0, 0],
  red: [255, 0, 0],
  green: [0, 128, 0],
  blue: [0, 0, 255],
  gray: [128, 128, 128],
  grey: [128, 128, 128],
  silver: [192, 192, 192],
  lightgray: [211, 211, 211],
  lightgrey: [211, 211, 211],
  darkgray: [169, 169, 169],
  darkgrey: [169, 169, 169],
  navy: [0, 0, 128],
  teal: [0, 128, 128],
  orange: [255, 165, 0],
  yellow: [255, 255, 0],
  purple: [128, 0, 128],
  cyan: [0, 255, 255],
  magenta: [255, 0, 255],
};

export function parseSvgColorRgb(raw: string | undefined): RgbColor | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  const low = trimmed.toLowerCase();
  if (low === 'none' || low === 'transparent' || low.startsWith('url(') || low === 'currentcolor') {
    return null;
  }

  const m6 = /^#([0-9a-f]{6})$/i.exec(trimmed);
  if (m6?.[1]) {
    const h = m6[1];
    return {
      r: parseInt(h.slice(0, 2), 16),
      g: parseInt(h.slice(2, 4), 16),
      b: parseInt(h.slice(4, 6), 16),
      a: 1,
    };
  }

  const m8 = /^#([0-9a-f]{8})$/i.exec(trimmed);
  if (m8?.[1]) {
    const h = m8[1];
    return {
      r: parseInt(h.slice(0, 2), 16),
      g: parseInt(h.slice(2, 4), 16),
      b: parseInt(h.slice(4, 6), 16),
      a: parseInt(h.slice(6, 8), 16) / 255,
    };
  }

  const m3 = /^#([0-9a-f]{3})$/i.exec(trimmed);
  if (m3?.[1]) {
    const h = m3[1];
    return {
      r: parseInt(h[0]! + h[0]!, 16),
      g: parseInt(h[1]! + h[1]!, 16),
      b: parseInt(h[2]! + h[2]!, 16),
      a: 1,
    };
  }

  const rgbaMatch =
    /^rgba?\(\s*([0-9.]+)(%?)\s*,\s*([0-9.]+)(%?)\s*,\s*([0-9.]+)(%?)(?:\s*,\s*([0-9.]+))?\s*\)$/i.exec(
      trimmed,
    );
  if (rgbaMatch) {
    const ch = (valStr: string, pct: string): number => {
      const n = Number(valStr);
      const scaled = pct === '%' ? (n / 100) * 255 : n;
      return Math.max(0, Math.min(255, Math.round(scaled)));
    };
    const alpha = rgbaMatch[7] !== undefined ? Math.max(0, Math.min(1, Number(rgbaMatch[7]))) : 1;
    return {
      r: ch(rgbaMatch[1]!, rgbaMatch[2] ?? ''),
      g: ch(rgbaMatch[3]!, rgbaMatch[4] ?? ''),
      b: ch(rgbaMatch[5]!, rgbaMatch[6] ?? ''),
      a: Number.isFinite(alpha) ? alpha : 1,
    };
  }

  const named = NAMED_COLORS[low];
  if (named) {
    return { r: named[0], g: named[1], b: named[2], a: 1 };
  }
  return null;
}

function compositeOver(fg: RgbColor, bg: RgbColor): RgbColor {
  const alpha = Math.max(0, Math.min(1, fg.a));
  if (alpha >= 0.999) {
    return { r: fg.r, g: fg.g, b: fg.b, a: 1 };
  }
  return {
    r: fg.r * alpha + bg.r * (1 - alpha),
    g: fg.g * alpha + bg.g * (1 - alpha),
    b: fg.b * alpha + bg.b * (1 - alpha),
    a: 1,
  };
}

function srgbChannelToLinear(channel255: number): number {
  const s = Math.max(0, Math.min(1, channel255 / 255));
  return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
}

/**
 * Computes WCAG 2.1 relative luminance: `L = 0.2126 R + 0.7152 G + 0.0722 B`.
 */
export function computeRelativeLuminance(color: RgbColor | string): number {
  const rgb = typeof color === 'string' ? parseSvgColorRgb(color) : color;
  if (!rgb) return 0;
  return (
    0.2126 * srgbChannelToLinear(rgb.r) +
    0.7152 * srgbChannelToLinear(rgb.g) +
    0.0722 * srgbChannelToLinear(rgb.b)
  );
}

/**
 * Computes WCAG 2.1 contrast ratio `(L1 + 0.05) / (L2 + 0.05)` in `[1, 21]`.
 */
export function computeWcagContrastRatio(
  foreground: RgbColor | string,
  background: RgbColor | string,
): number {
  const fgRgb = typeof foreground === 'string' ? parseSvgColorRgb(foreground) : foreground;
  const bgRgb = typeof background === 'string' ? parseSvgColorRgb(background) : background;
  if (!fgRgb || !bgRgb) return 21;
  const effFg = compositeOver(fgRgb, bgRgb);
  const lFg = computeRelativeLuminance(effFg);
  const lBg = computeRelativeLuminance(bgRgb);
  const lighter = Math.max(lFg, lBg);
  const darker = Math.min(lFg, lBg);
  return (lighter + 0.05) / (darker + 0.05);
}

function rgbToHexString(c: RgbColor): string {
  const toHex = (n: number): string =>
    Math.max(0, Math.min(255, Math.round(n)))
      .toString(16)
      .padStart(2, '0')
      .toUpperCase();
  return `#${toHex(c.r)}${toHex(c.g)}${toHex(c.b)}`;
}

// ---------------------------------------------------------------------------
// DOM, Style, Transform & Geometry Helpers
// ---------------------------------------------------------------------------

const ELEMENT_NODE = 1;
const TEXT_NODE = 3;
const CDATA_SECTION_NODE = 4;

const FORBIDDEN_ELEMENTS = new Set(['script', 'foreignobject', 'iframe', 'object', 'embed', 'applet']);
const SKIP_VISUAL_CONTAINERS = new Set(['defs', 'clippath', 'mask', 'pattern', 'symbol', 'metadata', 'style', 'title', 'desc']);
const EVENT_HANDLER_ATTR_RE = /^on[a-z]+$/i;

type AffineMatrix2D = readonly [number, number, number, number, number, number];
const IDENTITY_MATRIX: AffineMatrix2D = [1, 0, 0, 1, 0, 0];

function multiplyMatrix(m1: AffineMatrix2D, m2: AffineMatrix2D): AffineMatrix2D {
  const [a1, b1, c1, d1, e1, f1] = m1;
  const [a2, b2, c2, d2, e2, f2] = m2;
  return [
    a1 * a2 + c1 * b2,
    b1 * a2 + d1 * b2,
    a1 * c2 + c1 * d2,
    b1 * c2 + d1 * d2,
    a1 * e2 + c1 * f2 + e1,
    b1 * e2 + d1 * f2 + f1,
  ];
}

function parseTransformAttr(raw: string | null): AffineMatrix2D {
  if (!raw || !raw.trim()) return IDENTITY_MATRIX;
  let cur: AffineMatrix2D = IDENTITY_MATRIX;
  const re = /([a-zA-Z]+)\s*\(([^)]*)\)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(raw)) !== null) {
    const fn = m[1]?.toLowerCase();
    const nums = (m[2] ?? '')
      .trim()
      .split(/[\s,]+/)
      .filter(Boolean)
      .map(Number)
      .filter((n) => Number.isFinite(n));
    let next: AffineMatrix2D = IDENTITY_MATRIX;
    if (fn === 'translate' && nums.length >= 1) {
      next = [1, 0, 0, 1, nums[0]!, nums[1] ?? 0];
    } else if (fn === 'scale' && nums.length >= 1) {
      next = [nums[0]!, 0, 0, nums[1] ?? nums[0]!, 0, 0];
    } else if (fn === 'rotate' && nums.length >= 1) {
      const rad = (nums[0]! * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      if (nums.length >= 3) {
        const cx = nums[1]!;
        const cy = nums[2]!;
        next = multiplyMatrix(
          multiplyMatrix([1, 0, 0, 1, cx, cy], [cos, sin, -sin, cos, 0, 0]),
          [1, 0, 0, 1, -cx, -cy],
        );
      } else {
        next = [cos, sin, -sin, cos, 0, 0];
      }
    } else if (fn === 'matrix' && nums.length >= 6) {
      next = [nums[0]!, nums[1]!, nums[2]!, nums[3]!, nums[4]!, nums[5]!];
    }
    cur = multiplyMatrix(cur, next);
  }
  return cur;
}

interface Box2D {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
  readonly width: number;
  readonly height: number;
}

function makeBox(left: number, top: number, right: number, bottom: number): Box2D {
  const l = Math.min(left, right);
  const r = Math.max(left, right);
  const t = Math.min(top, bottom);
  const b = Math.max(top, bottom);
  return { left: l, top: t, right: r, bottom: b, width: r - l, height: b - t };
}

function transformBox(m: AffineMatrix2D, box: Box2D): Box2D {
  const corners: Array<readonly [number, number]> = [
    [box.left, box.top],
    [box.right, box.top],
    [box.right, box.bottom],
    [box.left, box.bottom],
  ];
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const [x, y] of corners) {
    const tx = m[0] * x + m[2] * y + m[4];
    const ty = m[1] * x + m[3] * y + m[5];
    if (tx < minX) minX = tx;
    if (ty < minY) minY = ty;
    if (tx > maxX) maxX = tx;
    if (ty > maxY) maxY = ty;
  }
  return makeBox(minX, minY, maxX, maxY);
}

function localNameOf(node: Node): string {
  const el = node as Element;
  if (typeof el.localName === 'string' && el.localName.length > 0) {
    return el.localName;
  }
  const tag = String(el.nodeName ?? '');
  const colonIdx = tag.indexOf(':');
  return colonIdx >= 0 ? tag.slice(colonIdx + 1) : tag;
}

function parseInlineStyle(raw: string | null): Record<string, string> {
  const map: Record<string, string> = {};
  if (!raw) return map;
  for (const decl of raw.split(';')) {
    const colon = decl.indexOf(':');
    if (colon <= 0) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    const val = decl.slice(colon + 1).trim();
    if (prop && val) {
      map[prop] = val;
    }
  }
  return map;
}

function parseSvgNumber(raw: string | undefined | null, fallback?: number): number | undefined {
  if (!raw) return fallback;
  const cleaned = raw.trim();
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)(px|pt|em)?$/i.exec(cleaned);
  if (!match?.[1]) return fallback;
  const val = Number(match[1]);
  if (!Number.isFinite(val)) return fallback;
  const unit = (match[2] ?? '').toLowerCase();
  if (unit === 'pt') return (val * 4) / 3;
  return val;
}

function parseLengthRelative(raw: string | undefined | null, fontSizePx: number): number {
  if (!raw) return 0;
  const cleaned = raw.trim();
  const match = /^([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)(px|pt|em)?$/i.exec(cleaned);
  if (!match?.[1]) return 0;
  const val = Number(match[1]);
  if (!Number.isFinite(val)) return 0;
  const unit = (match[2] ?? '').toLowerCase();
  if (unit === 'em') return val * fontSizePx;
  if (unit === 'pt') return (val * 4) / 3;
  return val;
}

function parseFourNumberBox(raw: string | null): Box2D | null {
  if (!raw) return null;
  const nums = raw
    .trim()
    .split(/[\s,]+/)
    .filter(Boolean)
    .map(Number);
  if (nums.length !== 4 || nums.some((n) => !Number.isFinite(n))) {
    return null;
  }
  const [x, y, w, h] = nums as [number, number, number, number];
  if (w <= 0 || h <= 0) return null;
  return makeBox(x, y, x + w, y + h);
}

interface InheritedStyle {
  readonly fontFamily: string;
  readonly fontSizePx: number;
  readonly fontWeight: string;
  readonly fontStyle: string;
  readonly textAnchor: 'start' | 'middle' | 'end';
  readonly fill: string;
  readonly fillOpacity: number;
  readonly opacity: number;
  readonly letterSpacingPx: number;
  readonly hidden: boolean;
}

const DEFAULT_STYLE: InheritedStyle = {
  fontFamily: 'Arial, sans-serif',
  fontSizePx: 16,
  fontWeight: '400',
  fontStyle: 'normal',
  textAnchor: 'start',
  fill: '#000000',
  fillOpacity: 1,
  opacity: 1,
  letterSpacingPx: 0,
  hidden: false,
};

function resolveElementStyle(el: Element, parent: InheritedStyle): InheritedStyle {
  const inline = parseInlineStyle(el.getAttribute('style'));
  const prop = (name: string): string | undefined => inline[name] ?? (el.getAttribute(name) || undefined);

  const fontSizeRaw = prop('font-size');
  const fontSizePx = fontSizeRaw ? (parseSvgNumber(fontSizeRaw, parent.fontSizePx) ?? parent.fontSizePx) : parent.fontSizePx;
  const fontFamily = prop('font-family') ?? parent.fontFamily;
  const fontWeight = prop('font-weight') ?? parent.fontWeight;
  const fontStyle = prop('font-style') ?? parent.fontStyle;

  const anchorRaw = prop('text-anchor')?.toLowerCase();
  const textAnchor: 'start' | 'middle' | 'end' =
    anchorRaw === 'middle' || anchorRaw === 'end' || anchorRaw === 'start'
      ? anchorRaw
      : parent.textAnchor;

  const fill = prop('fill') ?? parent.fill;
  const fillOpacityRaw = prop('fill-opacity');
  const fillOpacity =
    fillOpacityRaw !== undefined
      ? Math.max(0, Math.min(1, parseSvgNumber(fillOpacityRaw, parent.fillOpacity) ?? parent.fillOpacity))
      : parent.fillOpacity;

  const opacityRaw = prop('opacity');
  const localOpacity =
    opacityRaw !== undefined ? Math.max(0, Math.min(1, parseSvgNumber(opacityRaw, 1) ?? 1)) : 1;
  const opacity = parent.opacity * localOpacity;

  const letterSpacingRaw = prop('letter-spacing');
  const letterSpacingPx =
    letterSpacingRaw !== undefined
      ? parseLengthRelative(letterSpacingRaw, fontSizePx)
      : parent.letterSpacingPx;

  const display = prop('display')?.toLowerCase();
  const visibility = prop('visibility')?.toLowerCase();
  const hidden = parent.hidden || display === 'none' || visibility === 'hidden' || visibility === 'collapse';

  return {
    fontFamily,
    fontSizePx,
    fontWeight,
    fontStyle,
    textAnchor,
    fill,
    fillOpacity,
    opacity,
    letterSpacingPx,
    hidden,
  };
}

function getDirectTextContent(node: Node): string {
  let out = '';
  const children = node.childNodes;
  if (!children) return out;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.nodeType === TEXT_NODE || child.nodeType === CDATA_SECTION_NODE) {
      out += child.nodeValue ?? '';
    }
  }
  return out;
}

function getAllTextContent(node: Node): string {
  let out = '';
  const children = node.childNodes;
  if (!children) return out;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.nodeType === TEXT_NODE || child.nodeType === CDATA_SECTION_NODE) {
      out += child.nodeValue ?? '';
    } else if (child.nodeType === ELEMENT_NODE) {
      out += getAllTextContent(child);
    }
  }
  return out;
}

interface PaintedRectRecord {
  readonly paintOrder: number;
  readonly box: Box2D;
  readonly color: RgbColor;
}

interface MeasuredTextRecord {
  readonly paintOrder: number;
  readonly elementId?: string;
  readonly parentNode: Node | null;
  readonly text: string;
  readonly box: Box2D;
  readonly style: InheritedStyle;
  readonly ancestorBounds: Box2D | null;
  readonly ancestorBoundsId?: string;
  readonly insideFormulaMarker: boolean;
}

function measureTextElementBox(
  textEl: Element,
  style: InheritedStyle,
  worldMatrix: AffineMatrix2D,
): { readonly text: string; readonly box: Box2D } | null {
  const baseX = parseSvgNumber(textEl.getAttribute('x'), 0) ?? 0;
  const baseY = parseSvgNumber(textEl.getAttribute('y'), 0) ?? 0;

  // Check if `<text>` contains `<tspan>` children
  const tspans: Element[] = [];
  const children = textEl.childNodes;
  if (children) {
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i]!;
      if (child.nodeType === ELEMENT_NODE && localNameOf(child).toLowerCase() === 'tspan') {
        tspans.push(child as Element);
      }
    }
  }

  const lineBoxes: Box2D[] = [];
  const texts: string[] = [];

  if (tspans.length === 0) {
    const rawText = getAllTextContent(textEl).replace(/\s+/g, ' ').trim();
    if (!rawText) return null;
    texts.push(rawText);
    const width = measureTextWidthPx(rawText, {
      fontSizePx: style.fontSizePx,
      fontFamily: style.fontFamily,
      fontWeight: style.fontWeight,
      fontStyle: style.fontStyle,
      letterSpacingPx: style.letterSpacingPx,
    });
    const xLeft =
      style.textAnchor === 'middle'
        ? baseX - width / 2
        : style.textAnchor === 'end'
          ? baseX - width
          : baseX;
    const ascent = style.fontSizePx * 0.8;
    const descent = style.fontSizePx * 0.2;
    lineBoxes.push(makeBox(xLeft, baseY - ascent, xLeft + width, baseY + descent));
  } else {
    // Also capture any leading direct text before first tspan
    const directLead = getDirectTextContent(textEl).replace(/\s+/g, ' ').trim();
    let curX = baseX;
    let curY = baseY;

    if (directLead) {
      texts.push(directLead);
      const w = measureTextWidthPx(directLead, {
        fontSizePx: style.fontSizePx,
        fontFamily: style.fontFamily,
        fontWeight: style.fontWeight,
        fontStyle: style.fontStyle,
        letterSpacingPx: style.letterSpacingPx,
      });
      const xLeft =
        style.textAnchor === 'middle' ? curX - w / 2 : style.textAnchor === 'end' ? curX - w : curX;
      lineBoxes.push(makeBox(xLeft, curY - style.fontSizePx * 0.8, xLeft + w, curY + style.fontSizePx * 0.2));
      curX += w;
    }

    for (const ts of tspans) {
      const tsStyle = resolveElementStyle(ts, style);
      const xAttr = ts.getAttribute('x');
      const yAttr = ts.getAttribute('y');
      const dxAttr = ts.getAttribute('dx');
      const dyAttr = ts.getAttribute('dy');
      if (xAttr !== null && xAttr.trim() !== '') {
        curX = parseSvgNumber(xAttr, curX) ?? curX;
      }
      if (yAttr !== null && yAttr.trim() !== '') {
        curY = parseSvgNumber(yAttr, curY) ?? curY;
      }
      if (dxAttr) {
        curX += parseLengthRelative(dxAttr, tsStyle.fontSizePx);
      }
      if (dyAttr) {
        curY += parseLengthRelative(dyAttr, tsStyle.fontSizePx);
      }

      const content = getAllTextContent(ts).replace(/\s+/g, ' ').trim();
      if (!content) continue;
      texts.push(content);
      const w = measureTextWidthPx(content, {
        fontSizePx: tsStyle.fontSizePx,
        fontFamily: tsStyle.fontFamily,
        fontWeight: tsStyle.fontWeight,
        fontStyle: tsStyle.fontStyle,
        letterSpacingPx: tsStyle.letterSpacingPx,
      });
      const xLeft =
        tsStyle.textAnchor === 'middle'
          ? curX - w / 2
          : tsStyle.textAnchor === 'end'
            ? curX - w
            : curX;
      lineBoxes.push(
        makeBox(xLeft, curY - tsStyle.fontSizePx * 0.8, xLeft + w, curY + tsStyle.fontSizePx * 0.2),
      );
      if (tsStyle.textAnchor === 'start') {
        curX += w;
      }
    }
  }

  if (lineBoxes.length === 0) return null;
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const b of lineBoxes) {
    if (b.left < minX) minX = b.left;
    if (b.top < minY) minY = b.top;
    if (b.right > maxX) maxX = b.right;
    if (b.bottom > maxY) maxY = b.bottom;
  }

  return {
    text: texts.join(' '),
    box: transformBox(worldMatrix, makeBox(minX, minY, maxX, maxY)),
  };
}

function findMetadataJsonElement(container: Element): Element | null {
  const stack: Element[] = [container];
  let fallbackMetadata: Element | null = null;
  while (stack.length > 0) {
    const cur = stack.pop()!;
    const children = cur.childNodes;
    if (!children) continue;
    for (let i = 0; i < children.length; i += 1) {
      const child = children[i]!;
      if (child.nodeType !== ELEMENT_NODE) continue;
      const el = child as Element;
      const tag = localNameOf(el).toLowerCase();
      if (tag === 'metadata') {
        const typeAttr = (el.getAttribute('type') ?? '').trim().toLowerCase();
        if (typeAttr === 'application/json') {
          return el;
        }
        if (!fallbackMetadata) {
          fallbackMetadata = el;
        }
      } else {
        stack.push(el);
      }
    }
  }
  return fallbackMetadata;
}

// ---------------------------------------------------------------------------
// Main Pure-TS Static SVG Quality Inspector
// ---------------------------------------------------------------------------

/**
 * Pure TypeScript static SVG quality engine replacing Python `svg_quality_checker.py`
 * for zero-Python execution. Validates XML well-formedness, canvas EMU bounds,
 * forbidden/unsafe elements & event handlers, native object JSON metadata contracts,
 * font-metric text overflow & sibling collisions, and WCAG 2.1 text contrast ratios.
 */
export function inspectSvgQualityNative(
  svgMarkup: string,
  options?: NativeSvgQualityOptions,
): NativeSvgQualityReport {
  const errors: NativeSvgQualityIssue[] = [];
  const warnings: NativeSvgQualityIssue[] = [];

  const pushIssue = (issue: NativeSvgQualityIssue): void => {
    if (issue.severity === 'error') {
      errors.push(issue);
    } else {
      warnings.push(issue);
    }
  };

  const buildReport = (metrics: NativeSvgQualityMetrics): NativeSvgQualityReport => {
    const diagnostics: SvgQualityDiagnostic[] = [...errors, ...warnings].map((issue) => ({
      severity: issue.severity,
      code: issue.diagnosticCode,
      message: `[${issue.code}] ${issue.message}`,
    }));
    return {
      valid: errors.length === 0,
      errors,
      warnings,
      diagnostics,
      metrics,
    };
  };

  const trimmed = svgMarkup.trim();
  if (trimmed.length === 0) {
    pushIssue({
      severity: 'error',
      code: 'MALFORMED_XML',
      diagnosticCode: 'INVALID_SVG_ROOT',
      message: 'SVG markup is empty.',
    });
    return buildReport({ elementCount: 0, textCount: 0, nativeObjectCount: 0, minContrastRatio: null });
  }

  // 1. Parse XML via @xmldom/xmldom and catch malformed XML as fatal error
  const parseErrors: string[] = [];
  const parser = new DOMParser({
    onError: (level, msg) => {
      const textMsg = String(msg);
      if (
        level === 'error' ||
        level === 'fatalError' ||
        /unclosed|closing tag|unexpected end|not well-formed|mismatched/i.test(textMsg)
      ) {
        parseErrors.push(`[${level}] ${textMsg}`);
      }
    },
  });

  let root: Element | null = null;
  try {
    const doc = parser.parseFromString(trimmed, 'application/xml');
    root = doc?.documentElement ?? null;
  } catch (err) {
    parseErrors.push(err instanceof Error ? err.message : String(err));
  }

  if (parseErrors.length > 0 || !root || localNameOf(root).toLowerCase() === 'parsererror') {
    pushIssue({
      severity: 'error',
      code: 'MALFORMED_XML',
      diagnosticCode: 'INVALID_SVG_ROOT',
      message: `Malformed SVG/XML markup: ${parseErrors.join('; ') || 'failed to parse document root'}`,
    });
    return buildReport({ elementCount: 0, textCount: 0, nativeObjectCount: 0, minContrastRatio: null });
  }

  // 2. Validate root <svg> / <g> contract & viewBox canvas EMU bounds
  const rootTag = localNameOf(root).toLowerCase();
  if (rootTag !== 'svg' && rootTag !== 'g') {
    pushIssue({
      severity: 'error',
      code: 'INVALID_SVG_ROOT',
      diagnosticCode: 'INVALID_SVG_ROOT',
      tagName: rootTag,
      message: `Root element must be <svg> or <g>, got <${rootTag}>.`,
    });
    return buildReport({ elementCount: 1, textCount: 0, nativeObjectCount: 0, minContrastRatio: null });
  }

  let canvasBox: Box2D = makeBox(0, 0, 1280, 720);

  if (rootTag === 'svg') {
    const viewBoxAttr = root.getAttribute('viewBox');
    if (!viewBoxAttr || !viewBoxAttr.trim()) {
      pushIssue({
        severity: 'warning',
        code: 'MISSING_VIEWBOX',
        diagnosticCode: 'MISSING_VIEWBOX',
        tagName: 'svg',
        message: 'Root <svg> has no explicit viewBox; falling back to width/height attributes.',
      });
      const wAttr = parseSvgNumber(root.getAttribute('width'), 1280) ?? 1280;
      const hAttr = parseSvgNumber(root.getAttribute('height'), 720) ?? 720;
      if (wAttr > 0 && hAttr > 0) {
        canvasBox = makeBox(0, 0, wAttr, hAttr);
      }
    } else {
      const nums = viewBoxAttr
        .trim()
        .split(/[\s,]+/)
        .filter(Boolean)
        .map(Number);
      if (nums.length !== 4 || nums.some((n) => !Number.isFinite(n)) || nums[2]! <= 0 || nums[3]! <= 0) {
        pushIssue({
          severity: 'error',
          code: 'INVALID_VIEWBOX',
          diagnosticCode: 'INVALID_SVG_ROOT',
          tagName: 'svg',
          message: `Invalid root <svg> viewBox="${viewBoxAttr}"; expected "0 0 <width> <height>" with positive dimensions.`,
        });
      } else {
        const [minX, minY, w, h] = nums as [number, number, number, number];
        canvasBox = makeBox(minX, minY, minX + w, minY + h);
        if (Math.abs(minX) > 1e-6 || Math.abs(minY) > 1e-6) {
          pushIssue({
            severity: 'warning',
            code: 'NON_ZERO_VIEWBOX_ORIGIN',
            diagnosticCode: 'MISSING_VIEWBOX',
            tagName: 'svg',
            message: `Root <svg> viewBox origin (${minX}, ${minY}) is non-zero; expected "0 0 ${w} ${h}".`,
          });
        }
        const widthEmu = pxToEmu(w);
        const heightEmu = pxToEmu(h);
        if (
          widthEmu < PPTX_SLIDE_EMU_MIN ||
          widthEmu > PPTX_SLIDE_EMU_MAX ||
          heightEmu < PPTX_SLIDE_EMU_MIN ||
          heightEmu > PPTX_SLIDE_EMU_MAX
        ) {
          pushIssue({
            severity: 'error',
            code: 'CANVAS_EMU_OUT_OF_RANGE',
            diagnosticCode: 'INVALID_SVG_ROOT',
            tagName: 'svg',
            message: `Canvas viewBox (${w}x${h} px => ${widthEmu}x${heightEmu} EMU) is outside OOXML slide bounds [${PPTX_SLIDE_EMU_MIN}..${PPTX_SLIDE_EMU_MAX}] EMU.`,
            details: { widthPx: w, heightPx: h, widthEmu, heightEmu },
          });
        }
      }
    }
  } else {
    const rootBounds = parseFourNumberBox(root.getAttribute('data-pptx-bounds'));
    if (rootBounds) {
      canvasBox = rootBounds;
    }
  }

  // 3. Tree walk: security/contract checks, native object metadata, rects, and text measurement
  let elementCount = 0;
  let textCount = 0;
  let nativeObjectCount = 0;
  let paintOrder = 0;

  const paintedRects: PaintedRectRecord[] = [];
  const measuredTexts: MeasuredTextRecord[] = [];

  const validateNativeObject = (el: Element, replaceKind: string): void => {
    nativeObjectCount += 1;
    const id = el.getAttribute('id') || undefined;
    const kind = replaceKind.trim().toLowerCase();
    if (kind !== 'chart' && kind !== 'table' && kind !== 'formula') {
      return;
    }

    const metaEl = findMetadataJsonElement(el);
    if (!metaEl) {
      pushIssue({
        severity: 'error',
        code: 'INVALID_NATIVE_METADATA',
        diagnosticCode: 'INVALID_SVG_ROOT',
        elementId: id,
        tagName: localNameOf(el),
        message: `Native object marker data-pptx-replace-with="${kind}"${id ? ` (#${id})` : ''} is missing <metadata type="application/json">.`,
      });
      return;
    }

    const typeAttr = (metaEl.getAttribute('type') ?? '').trim().toLowerCase();
    if (typeAttr !== 'application/json') {
      pushIssue({
        severity: 'error',
        code: 'INVALID_NATIVE_METADATA',
        diagnosticCode: 'INVALID_SVG_ROOT',
        elementId: id,
        tagName: 'metadata',
        message: `Native object "${kind}"${id ? ` (#${id})` : ''} <metadata> must declare type="application/json".`,
      });
      return;
    }

    const rawJson = getAllTextContent(metaEl).trim();
    let parsed: unknown;
    try {
      parsed = JSON.parse(rawJson);
    } catch (err) {
      pushIssue({
        severity: 'error',
        code: 'INVALID_NATIVE_METADATA',
        diagnosticCode: 'INVALID_SVG_ROOT',
        elementId: id,
        tagName: 'metadata',
        message: `Native object "${kind}"${id ? ` (#${id})` : ''} has invalid JSON metadata: ${err instanceof Error ? err.message : String(err)}`,
      });
      return;
    }

    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      pushIssue({
        severity: 'error',
        code: 'INVALID_NATIVE_METADATA',
        diagnosticCode: 'INVALID_SVG_ROOT',
        elementId: id,
        tagName: 'metadata',
        message: `Native object "${kind}"${id ? ` (#${id})` : ''} metadata JSON must be an object.`,
      });
      return;
    }

    const payload = parsed as Record<string, unknown>;
    if (kind === 'chart') {
      const hasType = typeof payload.type === 'string' && payload.type.trim().length > 0;
      const hasSeries = Array.isArray(payload.series) && payload.series.length > 0;
      if (!hasType || !hasSeries) {
        pushIssue({
          severity: 'error',
          code: 'INVALID_NATIVE_METADATA',
          diagnosticCode: 'INVALID_SVG_ROOT',
          elementId: id,
          tagName: 'metadata',
          message: `Native chart${id ? ` (#${id})` : ''} metadata requires non-empty "type" and non-empty "series" array.`,
        });
      }
    } else if (kind === 'table') {
      const hasColumns = Array.isArray(payload.columns) && payload.columns.length > 0;
      const hasRows = Array.isArray(payload.rows) && payload.rows.length > 0;
      if (!hasColumns || !hasRows) {
        pushIssue({
          severity: 'error',
          code: 'INVALID_NATIVE_METADATA',
          diagnosticCode: 'INVALID_SVG_ROOT',
          elementId: id,
          tagName: 'metadata',
          message: `Native table${id ? ` (#${id})` : ''} metadata requires non-empty "columns" and "rows" arrays.`,
        });
      }
    } else if (kind === 'formula') {
      const hasLatex = typeof payload.latex === 'string' && payload.latex.trim().length > 0;
      if (!hasLatex) {
        pushIssue({
          severity: 'error',
          code: 'INVALID_NATIVE_METADATA',
          diagnosticCode: 'INVALID_SVG_ROOT',
          elementId: id,
          tagName: 'metadata',
          message: `Native formula${id ? ` (#${id})` : ''} metadata requires non-empty "latex" string.`,
        });
      }
    }
  };

  interface WalkContext {
    readonly style: InheritedStyle;
    readonly matrix: AffineMatrix2D;
    readonly ancestorBounds: Box2D | null;
    readonly ancestorBoundsId?: string;
    readonly inNonVisualDef: boolean;
    readonly insideFormulaMarker: boolean;
  }

  const walk = (el: Element, ctx: WalkContext): void => {
    elementCount += 1;
    const tag = localNameOf(el).toLowerCase();
    const id = el.getAttribute('id') || undefined;

    // Forbidden/unsafe elements
    if (FORBIDDEN_ELEMENTS.has(tag)) {
      pushIssue({
        severity: 'error',
        code: 'FORBIDDEN_ELEMENT',
        diagnosticCode: 'INVALID_SVG_ROOT',
        elementId: id,
        tagName: tag,
        message: `Forbidden/unsafe element <${tag}>${id ? ` (#${id})` : ''} is not permitted in PPTX SVG contract.`,
      });
    }

    // Forbidden event handler attributes & javascript: URLs
    const attrs = el.attributes;
    if (attrs) {
      for (let i = 0; i < attrs.length; i += 1) {
        const attr = attrs[i]!;
        const attrName = String(attr.name ?? '');
        const attrVal = String(attr.value ?? '');
        if (EVENT_HANDLER_ATTR_RE.test(attrName)) {
          pushIssue({
            severity: 'error',
            code: 'FORBIDDEN_EVENT_HANDLER',
            diagnosticCode: 'INVALID_SVG_ROOT',
            elementId: id,
            tagName: tag,
            message: `Forbidden event handler attribute "${attrName}" on <${tag}>${id ? ` (#${id})` : ''}.`,
          });
        } else if (
          (attrName.toLowerCase() === 'href' || attrName.toLowerCase() === 'xlink:href') &&
          /^\s*javascript:/i.test(attrVal)
        ) {
          pushIssue({
            severity: 'error',
            code: 'FORBIDDEN_EVENT_HANDLER',
            diagnosticCode: 'INVALID_SVG_ROOT',
            elementId: id,
            tagName: tag,
            message: `Forbidden javascript: URI in "${attrName}" on <${tag}>${id ? ` (#${id})` : ''}.`,
          });
        }
      }
    }

    // Native object marker validation
    const replaceWith = el.getAttribute('data-pptx-replace-with');
    if (replaceWith && replaceWith.trim().length > 0) {
      validateNativeObject(el, replaceWith);
    }

    const nextStyle = resolveElementStyle(el, ctx.style);
    const localTransform = parseTransformAttr(el.getAttribute('transform'));
    const nextMatrix = multiplyMatrix(ctx.matrix, localTransform);
    const nextInNonVisual = ctx.inNonVisualDef || SKIP_VISUAL_CONTAINERS.has(tag);
    const nextInsideFormula =
      ctx.insideFormulaMarker || (replaceWith?.trim().toLowerCase() === 'formula');

    let nextAncestorBounds = ctx.ancestorBounds;
    let nextAncestorBoundsId = ctx.ancestorBoundsId;
    if (tag === 'g') {
      const groupBounds = parseFourNumberBox(el.getAttribute('data-pptx-bounds'));
      if (groupBounds) {
        nextAncestorBounds = transformBox(nextMatrix, groupBounds);
        nextAncestorBoundsId = id;
      }
    }

    if (!nextInNonVisual && !nextStyle.hidden) {
      if (tag === 'rect') {
        const rx = parseSvgNumber(el.getAttribute('x'), 0) ?? 0;
        const ry = parseSvgNumber(el.getAttribute('y'), 0) ?? 0;
        const rw = parseSvgNumber(el.getAttribute('width'), 0) ?? 0;
        const rh = parseSvgNumber(el.getAttribute('height'), 0) ?? 0;
        const parsedColor = parseSvgColorRgb(nextStyle.fill);
        const effAlpha = (parsedColor?.a ?? 0) * nextStyle.fillOpacity * nextStyle.opacity;
        if (rw > 0 && rh > 0 && parsedColor && effAlpha > 0.01) {
          paintOrder += 1;
          paintedRects.push({
            paintOrder,
            box: transformBox(nextMatrix, makeBox(rx, ry, rx + rw, ry + rh)),
            color: { r: parsedColor.r, g: parsedColor.g, b: parsedColor.b, a: effAlpha },
          });
        }
      } else if (tag === 'text') {
        textCount += 1;
        paintOrder += 1;
        const measured = measureTextElementBox(el, nextStyle, nextMatrix);
        if (measured) {
          measuredTexts.push({
            paintOrder,
            elementId: id,
            parentNode: el.parentNode,
            text: measured.text,
            box: measured.box,
            style: nextStyle,
            ancestorBounds: nextAncestorBounds,
            ancestorBoundsId: nextAncestorBoundsId,
            insideFormulaMarker: nextInsideFormula,
          });
        }
      }
    }

    // Do not recurse into <text> children as separate top-level text elements (handled in measureTextElementBox),
    // but still inspect children for security/forbidden attributes or nested elements.
    const children = el.childNodes;
    if (children) {
      for (let i = 0; i < children.length; i += 1) {
        const child = children[i]!;
        if (child.nodeType === ELEMENT_NODE) {
          walk(child as Element, {
            style: nextStyle,
            matrix: nextMatrix,
            ancestorBounds: nextAncestorBounds,
            ancestorBoundsId: nextAncestorBoundsId,
            inNonVisualDef: nextInNonVisual || tag === 'text',
            insideFormulaMarker: nextInsideFormula,
          });
        }
      }
    }
  };

  walk(root, {
    style: DEFAULT_STYLE,
    matrix: IDENTITY_MATRIX,
    ancestorBounds: null,
    inNonVisualDef: false,
    insideFormulaMarker: false,
  });

  // 4. Text overflow checks (canvas bounds + parent data-pptx-bounds)
  const tolerance = options?.overflowTolerancePx ?? 2;

  for (const item of measuredTexts) {
    if (item.insideFormulaMarker) continue;
    const label = item.elementId ? `#${item.elementId}` : `"${item.text.slice(0, 32)}"`;

    // Canvas edge overflow
    if (
      item.box.right > canvasBox.right + tolerance ||
      item.box.bottom > canvasBox.bottom + tolerance ||
      item.box.left < canvasBox.left - tolerance ||
      item.box.top < canvasBox.top - tolerance
    ) {
      pushIssue({
        severity: 'warning',
        code: 'TEXT_CANVAS_OVERFLOW',
        diagnosticCode: 'TEXT_OVERFLOW_RISK',
        elementId: item.elementId,
        tagName: 'text',
        message: `Text ${label} overflows canvas bounds (${Math.round(item.box.left)}..${Math.round(item.box.right)}, ${Math.round(item.box.top)}..${Math.round(item.box.bottom)}) vs canvas (${canvasBox.left}..${canvasBox.right}, ${canvasBox.top}..${canvasBox.bottom}).`,
        details: { textBox: item.box, canvasBox },
      });
    }

    // Parent <g data-pptx-bounds> overflow
    if (item.ancestorBounds) {
      const gb = item.ancestorBounds;
      if (
        item.box.right > gb.right + tolerance ||
        item.box.bottom > gb.bottom + tolerance ||
        item.box.left < gb.left - tolerance ||
        item.box.top < gb.top - tolerance
      ) {
        pushIssue({
          severity: 'warning',
          code: 'TEXT_BOUNDS_OVERFLOW',
          diagnosticCode: 'TEXT_OVERFLOW_RISK',
          elementId: item.elementId,
          tagName: 'text',
          message: `Text ${label} overflows parent group${item.ancestorBoundsId ? ` (#${item.ancestorBoundsId})` : ''} data-pptx-bounds (${Math.round(item.box.left)}..${Math.round(item.box.right)}, ${Math.round(item.box.top)}..${Math.round(item.box.bottom)}) vs bounds (${Math.round(gb.left)}..${Math.round(gb.right)}, ${Math.round(gb.top)}..${Math.round(gb.bottom)}).`,
          details: { textBox: item.box, groupBounds: gb },
        });
      }
    }
  }

  // 5. Sibling <text> collision detection
  const textsByParent = new Map<Node | null, MeasuredTextRecord[]>();
  for (const item of measuredTexts) {
    if (item.insideFormulaMarker) continue;
    const bucket = textsByParent.get(item.parentNode);
    if (bucket) {
      bucket.push(item);
    } else {
      textsByParent.set(item.parentNode, [item]);
    }
  }

  for (const siblings of textsByParent.values()) {
    for (let i = 0; i < siblings.length; i += 1) {
      const a = siblings[i]!;
      const areaA = Math.max(1, a.box.width * a.box.height);
      for (let j = i + 1; j < siblings.length; j += 1) {
        const b = siblings[j]!;
        const overlapW = Math.min(a.box.right, b.box.right) - Math.max(a.box.left, b.box.left);
        const overlapH = Math.min(a.box.bottom, b.box.bottom) - Math.max(a.box.top, b.box.top);
        if (overlapW <= 2 || overlapH <= 2) continue;

        const areaB = Math.max(1, b.box.width * b.box.height);
        const minArea = Math.min(areaA, areaB);
        const overlapArea = overlapW * overlapH;
        const minHeight = Math.min(a.box.height, b.box.height);

        if (overlapArea / minArea >= 0.12 || (overlapH >= minHeight * 0.25 && overlapW >= 4)) {
          const labelA = a.elementId ? `#${a.elementId}` : `"${a.text.slice(0, 24)}"`;
          const labelB = b.elementId ? `#${b.elementId}` : `"${b.text.slice(0, 24)}"`;
          pushIssue({
            severity: 'warning',
            code: 'TEXT_COLLISION',
            diagnosticCode: 'TEXT_OVERFLOW_RISK',
            elementId: a.elementId ?? b.elementId,
            tagName: 'text',
            message: `Sibling <text> collision between ${labelA} and ${labelB} (overlap ${Math.round(overlapW)}x${Math.round(overlapH)} px).`,
            details: {
              firstText: a.text,
              secondText: b.text,
              overlapWidthPx: overlapW,
              overlapHeightPx: overlapH,
            },
          });
        }
      }
    }
  }

  // 6. WCAG 2.1 contrast check for <text> against enclosing <rect> or slide background <rect>
  const defaultBg = parseSvgColorRgb(options?.defaultBackgroundHex ?? '#FFFFFF') ?? {
    r: 255,
    g: 255,
    b: 255,
    a: 1,
  };
  const minNormal = options?.minNormalTextContrast ?? 4.5;
  const minLarge = options?.minLargeTextContrast ?? 3.0;
  let minContrastRatio: number | null = null;

  for (const item of measuredTexts) {
    const fgRaw = parseSvgColorRgb(item.style.fill);
    if (!fgRaw) continue;
    const fgAlpha = fgRaw.a * item.style.fillOpacity * item.style.opacity;
    if (fgAlpha <= 0.01) continue;
    const fgColor: RgbColor = { r: fgRaw.r, g: fgRaw.g, b: fgRaw.b, a: fgAlpha };

    const cx = (item.box.left + item.box.right) * 0.5;
    const cy = (item.box.top + item.box.bottom) * 0.5;

    // Composite painted <rect> layers beneath this <text> whose bounds contain the text visual center
    let effectiveBg: RgbColor = defaultBg;
    for (const rect of paintedRects) {
      if (rect.paintOrder >= item.paintOrder) break;
      const containsCenter =
        cx >= rect.box.left && cx <= rect.box.right && cy >= rect.box.top && cy <= rect.box.bottom;
      if (containsCenter) {
        effectiveBg = compositeOver(rect.color, effectiveBg);
      }
    }

    const ratio = computeWcagContrastRatio(fgColor, effectiveBg);
    if (minContrastRatio === null || ratio < minContrastRatio) {
      minContrastRatio = ratio;
    }

    const bold = isBoldWeight(item.style.fontWeight);
    const isLargeText = item.style.fontSizePx >= 24 || (item.style.fontSizePx >= 18.66 && bold);
    const threshold = isLargeText ? minLarge : minNormal;

    if (ratio < threshold) {
      const label = item.elementId ? `#${item.elementId}` : `"${item.text.slice(0, 28)}"`;
      pushIssue({
        severity: 'warning',
        code: 'LOW_CONTRAST',
        diagnosticCode: 'TEXT_OVERFLOW_RISK',
        elementId: item.elementId,
        tagName: 'text',
        message: `Low WCAG 2.1 contrast ratio (${ratio.toFixed(2)}:1 < ${threshold.toFixed(1)}:1) for ${isLargeText ? 'large' : 'normal'} text ${label} (${rgbToHexString(fgColor)} on ${rgbToHexString(effectiveBg)}).`,
        details: {
          contrastRatio: Number(ratio.toFixed(3)),
          requiredContrast: threshold,
          isLargeText,
          foregroundHex: rgbToHexString(fgColor),
          backgroundHex: rgbToHexString(effectiveBg),
        },
      });
    }
  }

  return buildReport({
    elementCount,
    textCount,
    nativeObjectCount,
    minContrastRatio: minContrastRatio === null ? null : Number(minContrastRatio.toFixed(3)),
  });
}
