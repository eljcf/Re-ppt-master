import type { Element, Node } from '@xmldom/xmldom';
import { ANGLE_UNITS_PER_DEG, EMU_PER_SVG_PX, escapeXmlAttr, pxToEmu } from '../types.js';
import { OOXML_LINE_WIDTH_MAX } from '../shapes/preset-shapes.js';
import { parseSvgPoints } from './svg-path.js';

export const XLINK_NS = 'http://www.w3.org/1999/xlink';

export const INHERITABLE_SVG_ATTRS = [
  'fill',
  'stroke',
  'stroke-width',
  'stroke-dasharray',
  'stroke-linecap',
  'stroke-linejoin',
  'stroke-miterlimit',
  'fill-opacity',
  'stroke-opacity',
  'font-family',
  'font-size',
  'font-weight',
  'font-style',
  'text-anchor',
  'letter-spacing',
  'text-decoration',
  'marker-start',
  'marker-end',
  'vector-effect',
] as const;

export type InheritedSvgStyles = Readonly<Record<string, string>>;

export function isElementNode(node: Node | null | undefined): node is Element {
  return Boolean(node && node.nodeType === 1);
}

export function localTagName(el: Element): string {
  if (el.localName) return el.localName;
  const raw = el.tagName || el.nodeName || '';
  const idx = raw.indexOf(':');
  return idx >= 0 ? raw.slice(idx + 1) : raw;
}

export function directChildren(parent: Element | null | undefined): Element[] {
  if (!parent || !parent.childNodes) return [];
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const ch = parent.childNodes.item(i);
    if (isElementNode(ch)) {
      out.push(ch);
    }
  }
  return out;
}

export function getHrefAttr(el: Element): string | null {
  const direct = el.getAttribute('href');
  if (direct !== null && direct !== '') return direct;
  const nsHref = el.getAttributeNS(XLINK_NS, 'href');
  if (nsHref !== null && nsHref !== '') return nsHref;
  const prefixed = el.getAttribute('xlink:href');
  return prefixed !== null && prefixed !== '' ? prefixed : null;
}

/**
 * Parses an inline CSS `style="..."` attribute into lowercase property-name -> value pairs.
 */
export function parseInlineStyle(styleAttr: string | null | undefined): Record<string, string> {
  const result: Record<string, string> = {};
  if (!styleAttr) return result;
  for (const decl of styleAttr.split(';')) {
    const colon = decl.indexOf(':');
    if (colon < 0) continue;
    const key = decl.slice(0, colon).trim().toLowerCase();
    const val = decl.slice(colon + 1).trim();
    if (key && val) {
      result[key] = val;
    }
  }
  return result;
}

/**
 * Resolves an SVG presentation attribute checking inline `style` first, then the direct XML
 * attribute, then optional inherited styles from ancestor `<g>` / `<svg>` elements.
 */
export function getEffectiveAttr(
  el: Element,
  name: string,
  inherited?: InheritedSvgStyles,
): string | undefined {
  const inline = parseInlineStyle(el.getAttribute('style'));
  const inlineVal = inline[name.toLowerCase()];
  if (inlineVal !== undefined && inlineVal !== '') {
    return inlineVal;
  }
  const attrVal = el.getAttribute(name);
  if (attrVal !== null && attrVal !== '') {
    return attrVal;
  }
  return inherited?.[name];
}

/**
 * Builds the child inherited style dictionary by overlaying `el`'s inheritable attributes.
 */
export function extendInheritedStyles(
  parent: InheritedSvgStyles,
  el: Element,
): Record<string, string> {
  const next: Record<string, string> = { ...parent };
  const inline = parseInlineStyle(el.getAttribute('style'));
  for (const attr of INHERITABLE_SVG_ATTRS) {
    const val = inline[attr] ?? el.getAttribute(attr);
    if (val !== null && val !== undefined && val !== '') {
      next[attr] = val;
    }
  }
  return next;
}

// ---------------------------------------------------------------------------
// DefsRegistry
// ---------------------------------------------------------------------------

export class DefsRegistry {
  public readonly linearGradients = new Map<string, Element>();
  public readonly radialGradients = new Map<string, Element>();
  public readonly patterns = new Map<string, Element>();
  public readonly filters = new Map<string, Element>();
  public readonly clipPaths = new Map<string, Element>();
  public readonly markers = new Map<string, Element>();
  public readonly allDefs = new Map<string, Element>();
  public readonly allById = new Map<string, Element>();

  public registerElementById(el: Element): void {
    const id = el.getAttribute('id')?.trim();
    if (!id) return;
    if (!this.allById.has(id)) {
      this.allById.set(id, el);
    }
  }

  public registerDef(el: Element): void {
    const id = el.getAttribute('id')?.trim();
    if (!id) return;
    this.allDefs.set(id, el);
    this.allById.set(id, el);
    const tag = localTagName(el);
    if (tag === 'linearGradient') {
      this.linearGradients.set(id, el);
    } else if (tag === 'radialGradient') {
      this.radialGradients.set(id, el);
    } else if (tag === 'pattern') {
      this.patterns.set(id, el);
    } else if (tag === 'filter') {
      this.filters.set(id, el);
    } else if (tag === 'clipPath') {
      this.clipPaths.set(id, el);
    } else if (tag === 'marker') {
      this.markers.set(id, el);
    }
  }

  public getPaintServer(id: string): Element | undefined {
    return (
      this.linearGradients.get(id) ??
      this.radialGradients.get(id) ??
      this.patterns.get(id) ??
      this.allDefs.get(id)
    );
  }

  public getFilter(id: string): Element | undefined {
    return this.filters.get(id);
  }

  public getClipPath(id: string): Element | undefined {
    return this.clipPaths.get(id);
  }

  public getMarker(id: string): Element | undefined {
    return this.markers.get(id);
  }

  public getAnyById(id: string): Element | undefined {
    return this.allById.get(id) ?? this.allDefs.get(id);
  }
}

/**
 * Walks an SVG root element and collects all `<defs>` entries (`linearGradient`,
 * `radialGradient`, `pattern`, `filter`, `clipPath`, `marker`) as well as all elements with `id`.
 */
export function collectDefsRegistry(svgRoot: Element): DefsRegistry {
  const registry = new DefsRegistry();

  const walk = (node: Element, inDefs: boolean): void => {
    const tag = localTagName(node);
    registry.registerElementById(node);
    if (tag === 'defs') {
      for (const child of directChildren(node)) {
        registry.registerDef(child);
        walk(child, true);
      }
      return;
    }
    if (
      inDefs ||
      tag === 'linearGradient' ||
      tag === 'radialGradient' ||
      tag === 'pattern' ||
      tag === 'filter' ||
      tag === 'clipPath' ||
      tag === 'marker'
    ) {
      registry.registerDef(node);
    }
    for (const child of directChildren(node)) {
      walk(child, inDefs);
    }
  };

  walk(svgRoot, false);
  return registry;
}

// ---------------------------------------------------------------------------
// Color, Opacity & Length Parsing
// ---------------------------------------------------------------------------

const NAMED_CSS_COLORS: Readonly<Record<string, string>> = {
  aliceblue: 'F0F8FF',
  antiquewhite: 'FAEBD7',
  aqua: '00FFFF',
  aquamarine: '7FFFD4',
  azure: 'F0FFFF',
  beige: 'F5F5DC',
  bisque: 'FFE4C4',
  black: '000000',
  blanchedalmond: 'FFEBCD',
  blue: '0000FF',
  blueviolet: '8A2BE2',
  brown: 'A52A2A',
  burlywood: 'DEB887',
  cadetblue: '5F9EA0',
  chartreuse: '7FFF00',
  chocolate: 'D2691E',
  coral: 'FF7F50',
  cornflowerblue: '6495ED',
  cornsilk: 'FFF8DC',
  crimson: 'DC143C',
  cyan: '00FFFF',
  darkblue: '00008B',
  darkcyan: '008B8B',
  darkgoldenrod: 'B8860B',
  darkgray: 'A9A9A9',
  darkgreen: '006400',
  darkgrey: 'A9A9A9',
  darkkhaki: 'BDB76B',
  darkmagenta: '8B008B',
  darkolivegreen: '556B2F',
  darkorange: 'FF8C00',
  darkorchid: '9932CC',
  darkred: '8B0000',
  darksalmon: 'E9967A',
  darkseagreen: '8FBC8F',
  darkslateblue: '483D8B',
  darkslategray: '2F4F4F',
  darkslategrey: '2F4F4F',
  darkturquoise: '00CED1',
  darkviolet: '9400D3',
  deeppink: 'FF1493',
  deepskyblue: '00BFFF',
  dimgray: '696969',
  dimgrey: '696969',
  dodgerblue: '1E90FF',
  firebrick: 'B22222',
  floralwhite: 'FFFAF0',
  forestgreen: '228B22',
  fuchsia: 'FF00FF',
  gainsboro: 'DCDCDC',
  ghostwhite: 'F8F8FF',
  gold: 'FFD700',
  goldenrod: 'DAA520',
  gray: '808080',
  green: '008000',
  greenyellow: 'ADFF2F',
  grey: '808080',
  honeydew: 'F0FFF0',
  hotpink: 'FF69B4',
  indianred: 'CD5C5C',
  indigo: '4B0082',
  ivory: 'FFFFF0',
  khaki: 'F0E68C',
  lavender: 'E6E6FA',
  lavenderblush: 'FFF0F5',
  lawngreen: '7CFC00',
  lemonchiffon: 'FFFACD',
  lightblue: 'ADD8E6',
  lightcoral: 'F08080',
  lightcyan: 'E0FFFF',
  lightgoldenrodyellow: 'FAFAD2',
  lightgray: 'D3D3D3',
  lightgreen: '90EE90',
  lightgrey: 'D3D3D3',
  lightpink: 'FFB6C1',
  lightsalmon: 'FFA07A',
  lightseagreen: '20B2AA',
  lightskyblue: '87CEFA',
  lightslategray: '778899',
  lightslategrey: '778899',
  lightsteelblue: 'B0C4DE',
  lightyellow: 'FFFFE0',
  lime: '00FF00',
  limegreen: '32CD32',
  linen: 'FAF0E6',
  magenta: 'FF00FF',
  maroon: '800000',
  mediumaquamarine: '66CDAA',
  mediumblue: '0000CD',
  mediumorchid: 'BA55D3',
  mediumpurple: '9370DB',
  mediumseagreen: '3CB371',
  mediumslateblue: '7B68EE',
  mediumspringgreen: '00FA9A',
  mediumturquoise: '48D1CC',
  mediumvioletred: 'C71585',
  midnightblue: '191970',
  mintcream: 'F5FFFA',
  mistyrose: 'FFE4E1',
  moccasin: 'FFE4B5',
  navajowhite: 'FFDEAD',
  navy: '000080',
  oldlace: 'FDF5E6',
  olive: '808000',
  olivedrab: '6B8E23',
  orange: 'FFA500',
  orangered: 'FF4500',
  orchid: 'DA70D6',
  palegoldenrod: 'EEE8AA',
  palegreen: '98FB98',
  paleturquoise: 'AFEEEE',
  palevioletred: 'DB7093',
  papayawhip: 'FFEFD5',
  peachpuff: 'FFDAB9',
  peru: 'CD853F',
  pink: 'FFC0CB',
  plum: 'DDA0DD',
  powderblue: 'B0E0E6',
  purple: '800080',
  rebeccapurple: '663399',
  red: 'FF0000',
  rosybrown: 'BC8F8F',
  royalblue: '4169E1',
  saddlebrown: '8B4513',
  salmon: 'FA8072',
  sandybrown: 'F4A460',
  seagreen: '2E8B57',
  seashell: 'FFF5EE',
  sienna: 'A0522D',
  silver: 'C0C0C0',
  skyblue: '87CEEB',
  slateblue: '6A5ACD',
  slategray: '708090',
  slategrey: '708090',
  snow: 'FFFAFA',
  springgreen: '00FF7F',
  steelblue: '4682B4',
  tan: 'D2B48C',
  teal: '008080',
  thistle: 'D8BFD8',
  tomato: 'FF6347',
  turquoise: '40E0D0',
  violet: 'EE82EE',
  wheat: 'F5DEB3',
  white: 'FFFFFF',
  whitesmoke: 'F5F5F5',
  yellow: 'FFFF00',
  yellowgreen: '9ACD32',
};

function clampByte(n: number): number {
  return Math.max(0, Math.min(255, Math.round(n)));
}

function rgbToHex6(r: number, g: number, b: number): string {
  return (
    clampByte(r).toString(16).padStart(2, '0') +
    clampByte(g).toString(16).padStart(2, '0') +
    clampByte(b).toString(16).padStart(2, '0')
  ).toUpperCase();
}

function hslToHex6(hDeg: number, sPct: number, lPct: number): string {
  const h = (((hDeg % 360) + 360) % 360) / 360;
  const s = Math.max(0, Math.min(100, sPct)) / 100;
  const l = Math.max(0, Math.min(100, lPct)) / 100;
  if (s === 0) {
    const v = Math.round(l * 255);
    return rgbToHex6(v, v, v);
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const hue2rgb = (tIn: number): number => {
    let t = tIn;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  return rgbToHex6(hue2rgb(h + 1 / 3) * 255, hue2rgb(h) * 255, hue2rgb(h - 1 / 3) * 255);
}

export interface ParsedSvgColor {
  readonly hex: string | null;
  readonly alpha: number;
}

/**
 * Parses an SVG/CSS color into a 6-digit uppercase RGB hex string and alpha in `[0, 1]`.
 */
export function parseSvgColor(raw: string | null | undefined): ParsedSvgColor {
  if (!raw) return { hex: null, alpha: 1 };
  const t = raw.trim();
  const lower = t.toLowerCase();
  if (lower === 'none') return { hex: null, alpha: 1 };
  if (lower === 'transparent') return { hex: null, alpha: 0 };

  const hex6 = /^#([0-9a-f]{6})$/i.exec(t);
  if (hex6?.[1]) return { hex: hex6[1].toUpperCase(), alpha: 1 };

  const hex3 = /^#([0-9a-f]{3})$/i.exec(t);
  if (hex3?.[1]) {
    const c = hex3[1].toUpperCase();
    return { hex: `${c[0]}${c[0]}${c[1]}${c[1]}${c[2]}${c[2]}`, alpha: 1 };
  }

  const hex8 = /^#([0-9a-f]{6})([0-9a-f]{2})$/i.exec(t);
  if (hex8?.[1] && hex8[2]) {
    return {
      hex: hex8[1].toUpperCase(),
      alpha: Number.parseInt(hex8[2], 16) / 255,
    };
  }

  const hex4 = /^#([0-9a-f]{3})([0-9a-f])$/i.exec(t);
  if (hex4?.[1] && hex4[2]) {
    const c = hex4[1].toUpperCase();
    const a = Number.parseInt(hex4[2] + hex4[2], 16) / 255;
    return { hex: `${c[0]}${c[0]}${c[1]}${c[1]}${c[2]}${c[2]}`, alpha: a };
  }

  const rgbMatch =
    /^rgba?\(\s*([0-9.]+%?)\s*[,\s]\s*([0-9.]+%?)\s*[,\s]\s*([0-9.]+%?)(?:\s*[,/]\s*([0-9.]+%?))?\s*\)$/i.exec(
      t,
    );
  if (rgbMatch) {
    const parseChannel = (ch: string): number =>
      ch.endsWith('%') ? (Number.parseFloat(ch) / 100) * 255 : Number.parseFloat(ch);
    const r = parseChannel(rgbMatch[1]!);
    const g = parseChannel(rgbMatch[2]!);
    const b = parseChannel(rgbMatch[3]!);
    const a = rgbMatch[4] !== undefined ? parseOpacityValue(rgbMatch[4]) : 1;
    return { hex: rgbToHex6(r, g, b), alpha: a };
  }

  const hslMatch =
    /^hsla?\(\s*([+-]?[0-9.]+)(?:deg)?\s*[,\s]\s*([0-9.]+)%\s*[,\s]\s*([0-9.]+)%(?:\s*[,/]\s*([0-9.]+%?))?\s*\)$/i.exec(
      t,
    );
  if (hslMatch) {
    const h = Number.parseFloat(hslMatch[1]!);
    const s = Number.parseFloat(hslMatch[2]!);
    const l = Number.parseFloat(hslMatch[3]!);
    const a = hslMatch[4] !== undefined ? parseOpacityValue(hslMatch[4]) : 1;
    return { hex: hslToHex6(h, s, l), alpha: a };
  }

  const named = NAMED_CSS_COLORS[lower];
  if (named) return { hex: named, alpha: 1 };

  return { hex: null, alpha: 1 };
}

export function parseOpacityValue(raw: string | null | undefined, fallback = 1): number {
  if (raw === null || raw === undefined) return fallback;
  const t = raw.trim();
  if (!t) return fallback;
  const val = t.endsWith('%') ? Number.parseFloat(t.slice(0, -1)) / 100 : Number.parseFloat(t);
  if (!Number.isFinite(val)) return fallback;
  return Math.max(0, Math.min(1, val));
}

export function combineOpacities(...values: readonly (number | undefined)[]): number | undefined {
  let acc = 1;
  let anySubOne = false;
  for (const v of values) {
    if (v === undefined) continue;
    const clamped = Math.max(0, Math.min(1, v));
    acc *= clamped;
    if (clamped < 1) anySubOne = true;
  }
  return anySubOne || acc < 1 ? acc : undefined;
}

export function quantizeOoxmlAlpha(opacity: number): number {
  return Math.max(0, Math.min(100_000, Math.round(opacity * 100_000)));
}

export function quantizeOoxmlUnitRatio(ratio: number): number {
  return Math.max(0, Math.min(100_000, Math.round(ratio * 100_000)));
}

/**
 * Extracts the referenced element `id` from `url(#id)`, `url('#id')`, or `url("#id")`.
 */
export function resolveUrlRefId(raw: string | null | undefined): string | null {
  if (!raw) return null;
  const m = /url\(\s*['"]?#([^)'"\s]+)['"]?\s*\)/i.exec(raw.trim());
  return m?.[1] ?? null;
}

/**
 * Parses an SVG length attribute (`px`, `pt`, `em`, `%`, unitless) to SVG px.
 */
export function parseSvgLengthPx(
  raw: string | null | undefined,
  fallback = 0,
  options?: { readonly referencePx?: number; readonly fontSizePx?: number },
): number {
  if (raw === null || raw === undefined) return fallback;
  const m = /^\s*([+-]?(?:\d*\.\d+|\d+\.?)(?:[eE][+-]?\d+)?)\s*([A-Za-z%]*)\s*$/.exec(raw);
  if (!m?.[1]) return fallback;
  const num = Number.parseFloat(m[1]);
  if (!Number.isFinite(num)) return fallback;
  const unit = (m[2] ?? '').toLowerCase();
  if (unit === '' || unit === 'px') return num;
  if (unit === 'pt') return (num * 4) / 3;
  if (unit === 'in') return num * 96;
  if (unit === 'cm') return (num * 96) / 2.54;
  if (unit === 'mm') return (num * 96) / 25.4;
  if (unit === 'em') return num * (options?.fontSizePx ?? 16);
  if (unit === '%') return (num / 100) * (options?.referencePx ?? options?.fontSizePx ?? 100);
  return num;
}

function parseGradientRatio(raw: string | null | undefined, fallback: number): number {
  if (raw === null || raw === undefined) return fallback;
  const t = raw.trim();
  if (!t) return fallback;
  const val = t.endsWith('%') ? Number.parseFloat(t.slice(0, -1)) / 100 : Number.parseFloat(t);
  return Number.isFinite(val) ? val : fallback;
}

// ---------------------------------------------------------------------------
// Fill Builders: solidFill, noFill, gradFill, pattFill
// ---------------------------------------------------------------------------

export function buildSolidFillXml(hex6: string, opacity?: number): string {
  const cleanHex = hex6.replace(/^#/, '').toUpperCase();
  const alphaXml =
    opacity !== undefined && opacity < 1
      ? `<a:alpha val="${quantizeOoxmlAlpha(opacity)}"/>`
      : '';
  return `<a:solidFill><a:srgbClr val="${cleanHex}">${alphaXml}</a:srgbClr></a:solidFill>`;
}

interface GradientStop {
  readonly pos: number;
  readonly hex: string;
  readonly alpha: number;
}

function resolveInheritedGradientStops(gradEl: Element, defs: DefsRegistry): Element[] {
  const visited = new Set<Element>();
  let current: Element | undefined = gradEl;
  while (current && !visited.has(current)) {
    visited.add(current);
    const stops = directChildren(current).filter((ch) => localTagName(ch) === 'stop');
    if (stops.length > 0) {
      return stops;
    }
    const href = getHrefAttr(current);
    if (!href || !href.startsWith('#')) break;
    current = defs.getPaintServer(href.slice(1));
  }
  return [];
}

function interpolateHex(hexA: string, hexB: string, t: number): string {
  const rA = Number.parseInt(hexA.slice(0, 2), 16);
  const gA = Number.parseInt(hexA.slice(2, 4), 16);
  const bA = Number.parseInt(hexA.slice(4, 6), 16);
  const rB = Number.parseInt(hexB.slice(0, 2), 16);
  const gB = Number.parseInt(hexB.slice(2, 4), 16);
  const bB = Number.parseInt(hexB.slice(4, 6), 16);
  return rgbToHex6(rA + t * (rB - rA), gA + t * (gB - gA), bA + t * (bB - bA));
}

function projectLinearStops(
  stops: readonly GradientStop[],
  x1: number,
  y1: number,
  dx: number,
  dy: number,
): GradientStop[] {
  const span = Math.abs(dx) + Math.abs(dy);
  if (span < 1e-9 || stops.length === 0) {
    return [...stops];
  }
  const start = (x1 * dx + y1 * dy - Math.min(dx, 0) - Math.min(dy, 0)) / span;
  const length = (dx * dx + dy * dy) / span;
  const projected: GradientStop[] = stops.map((s) => ({
    pos: start + s.pos * length,
    hex: s.hex,
    alpha: s.alpha,
  }));

  const first = projected[0]!;
  const last = projected[projected.length - 1]!;
  if (last.pos < 0) {
    return [
      { pos: 0, hex: last.hex, alpha: last.alpha },
      { pos: 1, hex: last.hex, alpha: last.alpha },
    ];
  }
  if (first.pos > 1) {
    return [
      { pos: 0, hex: first.hex, alpha: first.alpha },
      { pos: 1, hex: first.hex, alpha: first.alpha },
    ];
  }

  const visible: GradientStop[] = [];
  for (let i = 0; i < projected.length; i += 1) {
    const cur = projected[i]!;
    if (i > 0) {
      const prev = projected[i - 1]!;
      for (const edge of [0, 1]) {
        if (prev.pos < edge && edge < cur.pos) {
          const ratio = (edge - prev.pos) / (cur.pos - prev.pos);
          visible.push({
            pos: edge,
            hex: interpolateHex(prev.hex, cur.hex, ratio),
            alpha: prev.alpha + ratio * (cur.alpha - prev.alpha),
          });
        }
      }
    }
    if (cur.pos >= 0 && cur.pos <= 1) {
      visible.push(cur);
    }
  }

  if (visible.length === 1) {
    const only = visible[0]!;
    return [
      { pos: 0, hex: only.hex, alpha: only.alpha },
      { pos: 1, hex: only.hex, alpha: only.alpha },
    ];
  }
  return visible.length > 0 ? visible : [...stops];
}

/**
 * Compiles an SVG `<linearGradient>` or `<radialGradient>` element into DrawingML `<a:gradFill>`.
 */
export function buildGradientFillXml(
  gradEl: Element,
  defs: DefsRegistry,
  opacity?: number,
  gradientSize?: { readonly width: number; readonly height: number },
): string {
  const tag = localTagName(gradEl);
  const stopEls = resolveInheritedGradientStops(gradEl, defs);
  if (stopEls.length === 0) {
    return '<a:noFill/>';
  }

  let stops: GradientStop[] = stopEls.map((stopEl, idx) => {
    const fallbackOffset = stopEls.length > 1 ? idx / (stopEls.length - 1) : 0;
    const pos = Math.max(0, Math.min(1, parseGradientRatio(stopEl.getAttribute('offset'), fallbackOffset)));
    const inline = parseInlineStyle(stopEl.getAttribute('style'));
    const rawColor = inline['stop-color'] ?? stopEl.getAttribute('stop-color') ?? '#000000';
    const parsedColor = parseSvgColor(rawColor);
    const hex = parsedColor.hex ?? '000000';
    const rawStopOpacity = inline['stop-opacity'] ?? stopEl.getAttribute('stop-opacity');
    const stopAlpha = parsedColor.alpha * parseOpacityValue(rawStopOpacity, 1);
    const combinedAlpha = combineOpacities(stopAlpha, opacity) ?? 1;
    return { pos, hex, alpha: combinedAlpha };
  });

  if (tag === 'linearGradient') {
    const x1 = parseGradientRatio(gradEl.getAttribute('x1'), 0);
    const y1 = parseGradientRatio(gradEl.getAttribute('y1'), 0);
    const x2 = parseGradientRatio(gradEl.getAttribute('x2'), 1);
    const y2 = parseGradientRatio(gradEl.getAttribute('y2'), 0);
    let dx = x2 - x1;
    let dy = y2 - y1;

    if (Math.abs(dx) + Math.abs(dy) > 1e-9) {
      stops = projectLinearStops(stops, x1, y1, dx, dy);
    }

    const gsXml = stops
      .map((s) => {
        const posInt = quantizeOoxmlUnitRatio(s.pos);
        const alphaInt = quantizeOoxmlAlpha(s.alpha);
        const alphaTag = alphaInt < 100_000 ? `<a:alpha val="${alphaInt}"/>` : '';
        return `<a:gs pos="${posInt}"><a:srgbClr val="${s.hex}">${alphaTag}</a:srgbClr></a:gs>`;
      })
      .join('');

    let scaled = 1;
    if (
      Math.abs(dx) > 1e-9 &&
      Math.abs(dy) > 1e-9 &&
      gradientSize &&
      gradientSize.width > 0 &&
      gradientSize.height > 0 &&
      Math.abs(gradientSize.width - gradientSize.height) > 1e-6
    ) {
      dx /= gradientSize.width;
      dy /= gradientSize.height;
      scaled = 0;
    }

    const angleDeg = (Math.atan2(dy, dx) * 180) / Math.PI;
    const fullCircle = 360 * ANGLE_UNITS_PER_DEG;
    const ang = ((Math.round(angleDeg * ANGLE_UNITS_PER_DEG) % fullCircle) + fullCircle) % fullCircle;

    return (
      '<a:gradFill rotWithShape="1">' +
      `<a:gsLst>${gsXml}</a:gsLst>` +
      `<a:lin ang="${ang}" scaled="${scaled}"/>` +
      '</a:gradFill>'
    );
  }

  if (tag === 'radialGradient') {
    const gsXml = stops
      .map((s) => {
        const posInt = quantizeOoxmlUnitRatio(s.pos);
        const alphaInt = quantizeOoxmlAlpha(s.alpha);
        const alphaTag = alphaInt < 100_000 ? `<a:alpha val="${alphaInt}"/>` : '';
        return `<a:gs pos="${posInt}"><a:srgbClr val="${s.hex}">${alphaTag}</a:srgbClr></a:gs>`;
      })
      .join('');

    const fx = Math.max(
      0,
      Math.min(1, parseGradientRatio(gradEl.getAttribute('fx') ?? gradEl.getAttribute('cx'), 0.5)),
    );
    const fy = Math.max(
      0,
      Math.min(1, parseGradientRatio(gradEl.getAttribute('fy') ?? gradEl.getAttribute('cy'), 0.5)),
    );
    const l = quantizeOoxmlUnitRatio(fx);
    const t = quantizeOoxmlUnitRatio(fy);
    const r = 100_000 - l;
    const b = 100_000 - t;

    return (
      '<a:gradFill rotWithShape="1">' +
      `<a:gsLst>${gsXml}</a:gsLst>` +
      `<a:path path="circle"><a:fillToRect l="${l}" t="${t}" r="${r}" b="${b}"/></a:path>` +
      '</a:gradFill>'
    );
  }

  return '<a:noFill/>';
}

/**
 * Compiles an SVG `<pattern data-pptx-pattern="...">` element into DrawingML `<a:pattFill>`.
 */
export function buildPatternFillXml(patternEl: Element, opacity?: number): string {
  const prst = patternEl.getAttribute('data-pptx-pattern')?.trim() || 'ltUpDiag';

  let fgHex: string | null = null;
  let fgAlpha = 1;
  let bgHex: string | null = null;
  let bgAlpha = 1;

  const metaFg = patternEl.getAttribute('data-pptx-fg');
  const metaBg = patternEl.getAttribute('data-pptx-bg');
  if (metaFg) {
    const p = parseSvgColor(metaFg);
    fgHex = p.hex;
    fgAlpha = p.alpha;
  }
  if (metaBg) {
    const p = parseSvgColor(metaBg);
    bgHex = p.hex;
    bgAlpha = p.alpha;
  }

  if (!fgHex || !bgHex) {
    for (const child of directChildren(patternEl)) {
      const tag = localTagName(child);
      const inline = parseInlineStyle(child.getAttribute('style'));
      const childOpacity = parseOpacityValue(inline.opacity ?? child.getAttribute('opacity'), 1);

      if (!bgHex && tag === 'rect') {
        const fillRaw = inline.fill ?? child.getAttribute('fill');
        const parsed = parseSvgColor(fillRaw);
        if (parsed.hex) {
          const fOp = parseOpacityValue(inline['fill-opacity'] ?? child.getAttribute('fill-opacity'), 1);
          bgHex = parsed.hex;
          bgAlpha = parsed.alpha * childOpacity * fOp;
          continue;
        }
      }

      if (!fgHex) {
        const strokeRaw = inline.stroke ?? child.getAttribute('stroke');
        const strokeParsed = parseSvgColor(strokeRaw);
        if (strokeParsed.hex) {
          const sOp = parseOpacityValue(
            inline['stroke-opacity'] ?? child.getAttribute('stroke-opacity'),
            1,
          );
          fgHex = strokeParsed.hex;
          fgAlpha = strokeParsed.alpha * childOpacity * sOp;
          continue;
        }
        const fillRaw = inline.fill ?? child.getAttribute('fill');
        const fillParsed = parseSvgColor(fillRaw);
        if (fillParsed.hex) {
          const fOp = parseOpacityValue(inline['fill-opacity'] ?? child.getAttribute('fill-opacity'), 1);
          fgHex = fillParsed.hex;
          fgAlpha = fillParsed.alpha * childOpacity * fOp;
        }
      }
    }
  }

  if (!fgHex) {
    return '<a:noFill/>';
  }
  const effectiveFgAlpha = combineOpacities(fgAlpha, opacity);
  const effectiveBgAlpha = combineOpacities(bgAlpha, opacity);
  const fgAlphaTag =
    effectiveFgAlpha !== undefined && effectiveFgAlpha < 1
      ? `<a:alpha val="${quantizeOoxmlAlpha(effectiveFgAlpha)}"/>`
      : '';
  const bgAlphaTag =
    effectiveBgAlpha !== undefined && effectiveBgAlpha < 1
      ? `<a:alpha val="${quantizeOoxmlAlpha(effectiveBgAlpha)}"/>`
      : '';

  return (
    `<a:pattFill prst="${escapeXmlAttr(prst)}">` +
    `<a:fgClr><a:srgbClr val="${fgHex}">${fgAlphaTag}</a:srgbClr></a:fgClr>` +
    `<a:bgClr><a:srgbClr val="${bgHex ?? 'FFFFFF'}">${bgAlphaTag}</a:srgbClr></a:bgClr>` +
    '</a:pattFill>'
  );
}

export interface FillBuildOptions {
  readonly opacityMultiplier?: number;
  readonly gradientSize?: { readonly width: number; readonly height: number };
  readonly defaultFill?: string;
}

export function computeEffectiveFillOpacity(
  el: Element,
  inherited?: InheritedSvgStyles,
  opacityMultiplier = 1,
): number | undefined {
  const elOp = parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1);
  const fillOp = parseOpacityValue(getEffectiveAttr(el, 'fill-opacity', inherited), 1);
  return combineOpacities(opacityMultiplier, elOp, fillOp);
}

export function computeEffectiveStrokeOpacity(
  el: Element,
  inherited?: InheritedSvgStyles,
  opacityMultiplier = 1,
): number | undefined {
  const elOp = parseOpacityValue(getEffectiveAttr(el, 'opacity'), 1);
  const strokeOp = parseOpacityValue(getEffectiveAttr(el, 'stroke-opacity', inherited), 1);
  return combineOpacities(opacityMultiplier, elOp, strokeOp);
}

/**
 * Builds `<a:solidFill>`, `<a:noFill/>`, `<a:gradFill>`, or `<a:pattFill>` for an SVG shape.
 */
export function buildFillXml(
  el: Element,
  inherited: InheritedSvgStyles,
  defs: DefsRegistry,
  options?: FillBuildOptions,
): string {
  const fillRaw = getEffectiveAttr(el, 'fill', inherited) ?? options?.defaultFill ?? '#000000';
  const trimmed = fillRaw.trim().toLowerCase();
  if (trimmed === 'none' || trimmed === 'transparent') {
    return '<a:noFill/>';
  }

  const effectiveOpacity = computeEffectiveFillOpacity(
    el,
    inherited,
    options?.opacityMultiplier ?? 1,
  );

  const refId = resolveUrlRefId(fillRaw);
  if (refId) {
    const server = defs.getPaintServer(refId);
    if (!server) return '<a:noFill/>';
    const tag = localTagName(server);
    if (tag === 'pattern') {
      return buildPatternFillXml(server, effectiveOpacity);
    }
    return buildGradientFillXml(server, defs, effectiveOpacity, options?.gradientSize);
  }

  const parsed = parseSvgColor(fillRaw);
  if (!parsed.hex) {
    return '<a:noFill/>';
  }
  return buildSolidFillXml(parsed.hex, combineOpacities(effectiveOpacity, parsed.alpha));
}

// ---------------------------------------------------------------------------
// Stroke Builder (`<a:ln>`, 11 `prstDash` + `custDash`, caps/joins, markers)
// ---------------------------------------------------------------------------

/** All 11 official DrawingML `ST_PresetLineDashVal` presets mapped from SVG dash arrays. */
export const PRST_DASH_PATTERNS: Readonly<Record<string, readonly number[]>> = {
  dot: [1, 3],
  dash: [4, 4],
  lgDash: [8, 4],
  dashDot: [4, 4, 1, 4],
  lgDashDot: [8, 4, 2, 4],
  lgDashDotDot: [8, 4, 2, 4, 2, 4],
  sysDot: [2, 2],
  sysDash: [3, 3],
  sysDashDot: [3, 3, 1, 3],
  sysDashDotDot: [3, 3, 1, 3, 1, 3],
};

function arraysClose(a: readonly number[], b: readonly number[]): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (Math.abs(a[i]! - b[i]!) > 1e-6) return false;
  }
  return true;
}

/**
 * Classifies an SVG `stroke-dasharray` string into one of the 11 DrawingML `prstDash` names
 * (`solid` + 10 dashed presets) or a custom dash/space array.
 */
export function parseStrokeDasharray(
  raw: string,
): { readonly preset: string | null; readonly values: readonly number[] } {
  const trimmed = raw.trim().toLowerCase();
  if (!trimmed || trimmed === 'none') {
    return { preset: 'solid', values: [] };
  }
  // Allow explicit preset names too if authored directly
  if (trimmed === 'solid') {
    return { preset: 'solid', values: [] };
  }
  for (const presetName of Object.keys(PRST_DASH_PATTERNS)) {
    if (presetName.toLowerCase() === trimmed) {
      return { preset: presetName, values: PRST_DASH_PATTERNS[presetName]! };
    }
  }

  const values = trimmed
    .split(/[\s,]+/)
    .map((tok) => parseSvgLengthPx(tok, Number.NaN))
    .filter((n) => Number.isFinite(n) && n >= 0);

  if (values.length === 0) {
    return { preset: 'solid', values: [] };
  }

  const normalized = values.length === 1 ? [values[0]!, values[0]!] : values;

  for (const [presetName, pattern] of Object.entries(PRST_DASH_PATTERNS)) {
    if (arraysClose(normalized, pattern)) {
      return { preset: presetName, values: normalized };
    }
  }
  if (arraysClose(normalized, [6, 3])) {
    return { preset: 'dash', values: normalized };
  }

  return { preset: null, values: normalized };
}

function classifyMarkerType(markerEl: Element): string | null {
  const visualChildren = directChildren(markerEl).filter(
    (ch) => !['title', 'desc', 'metadata', 'defs'].includes(localTagName(ch)),
  );
  if (visualChildren.length === 0) return null;
  const shape = visualChildren[0]!;
  const tag = localTagName(shape).toLowerCase();
  if (tag === 'circle' || tag === 'ellipse') {
    return 'oval';
  }
  if (tag === 'polygon') {
    const pts = parseSvgPoints(shape.getAttribute('points') ?? '');
    if (pts.length === 3) return 'triangle';
    if (pts.length === 4) {
      // Distinguish concave stealth arrow vs convex diamond
      const xs = pts.map((p) => p.x);
      const minX = Math.min(...xs);
      const maxX = Math.max(...xs);
      const midCount = pts.filter((p) => p.x > minX + 1e-3 && p.x < maxX - 1e-3).length;
      return midCount === 1 ? 'stealth' : 'diamond';
    }
    return 'triangle';
  }
  if (tag === 'path') {
    const d = (shape.getAttribute('d') ?? '').trim();
    const isClosed = /[zZ]\s*$/.test(d);
    const fillAttr = (shape.getAttribute('fill') ?? '').trim().toLowerCase();
    if (!isClosed && fillAttr === 'none') {
      return 'arrow';
    }
    const nums = d.match(/[+-]?(?:\d+(?:\.\d+)?|\.\d+)/g) ?? [];
    const pointPairs = Math.floor(nums.length / 2);
    if (isClosed && pointPairs >= 4) {
      // Check for stealth notch (concave 4-point arrowhead) vs diamond
      const pts: Array<{ x: number; y: number }> = [];
      for (let i = 0; i + 1 < nums.length; i += 2) {
        pts.push({ x: Number(nums[i]), y: Number(nums[i + 1]) });
      }
      if (pts.length === 4) {
        // Cross products to test convexity
        let pos = 0;
        let neg = 0;
        for (let i = 0; i < 4; i += 1) {
          const a = pts[i]!;
          const b = pts[(i + 1) % 4]!;
          const c = pts[(i + 2) % 4]!;
          const cross = (b.x - a.x) * (c.y - b.y) - (b.y - a.y) * (c.x - b.x);
          if (cross > 1e-6) pos += 1;
          else if (cross < -1e-6) neg += 1;
        }
        return pos > 0 && neg > 0 ? 'stealth' : 'diamond';
      }
    }
    return isClosed ? 'triangle' : 'arrow';
  }
  return 'triangle';
}

function markerSizeBucket(ratio: number): 'sm' | 'med' | 'lg' {
  if (ratio <= 2.0) return 'sm';
  if (ratio >= 3.5) return 'lg';
  return 'med';
}

function buildLineEndXml(
  el: Element,
  inherited: InheritedSvgStyles,
  defs: DefsRegistry,
  which: 'head' | 'tail',
  widthEmu: number,
  geometryScale: number,
): string {
  const attrName = which === 'head' ? 'marker-start' : 'marker-end';
  const ref = getEffectiveAttr(el, attrName, inherited);
  if (!ref || ref.trim().toLowerCase() === 'none') return '';
  const markerId = resolveUrlRefId(ref);
  if (!markerId) return '';
  const markerEl = defs.getMarker(markerId);
  if (!markerEl) return '';

  const markerType = classifyMarkerType(markerEl);
  if (!markerType) return '';

  let unit = 1;
  if (markerEl.getAttribute('markerUnits') === 'userSpaceOnUse' && widthEmu > 0) {
    unit = (EMU_PER_SVG_PX * geometryScale) / widthEmu;
  }
  const mw = parseSvgLengthPx(markerEl.getAttribute('markerWidth'), 3);
  const mh = parseSvgLengthPx(markerEl.getAttribute('markerHeight'), 3);
  const wBucket = markerSizeBucket(mh * unit);
  const lenBucket = markerSizeBucket(mw * unit);
  const tag = which === 'head' ? 'headEnd' : 'tailEnd';
  return `<a:${tag} type="${markerType}" w="${wBucket}" len="${lenBucket}"/>`;
}

export interface StrokeBuildOptions {
  readonly opacityMultiplier?: number;
  readonly geometryScale?: number;
  readonly gradientSize?: { readonly width: number; readonly height: number };
}

/**
 * Builds a complete ECMA-376 `<a:ln>` element (supporting solid/gradient stroke, width in EMU,
 * 11 `prstDash` styles + `custDash`, `cap`, `join`, and `headEnd`/`tailEnd` markers).
 */
export function buildStrokeXml(
  el: Element,
  inherited: InheritedSvgStyles,
  defs: DefsRegistry,
  options?: StrokeBuildOptions,
): string {
  const strokeRaw = getEffectiveAttr(el, 'stroke', inherited);
  if (!strokeRaw || ['none', 'transparent'].includes(strokeRaw.trim().toLowerCase())) {
    return '<a:ln><a:noFill/></a:ln>';
  }

  const sourceWidth = parseSvgLengthPx(getEffectiveAttr(el, 'stroke-width', inherited), 1);
  if (sourceWidth <= 0) {
    return '<a:ln><a:noFill/></a:ln>';
  }

  const vectorEffect = (getEffectiveAttr(el, 'vector-effect', inherited) ?? '').trim().toLowerCase();
  const geometryScale = options?.geometryScale ?? 1;
  const strokeScale = vectorEffect === 'non-scaling-stroke' ? 1 : geometryScale;
  const widthEmu = Math.max(0, Math.min(OOXML_LINE_WIDTH_MAX, pxToEmu(sourceWidth * strokeScale)));

  const effectiveOpacity = computeEffectiveStrokeOpacity(
    el,
    inherited,
    options?.opacityMultiplier ?? 1,
  );

  // 1. Fill child (solid or gradient)
  let fillXml: string;
  const gradId = resolveUrlRefId(strokeRaw);
  if (gradId) {
    const server = defs.getPaintServer(gradId);
    fillXml = server
      ? buildGradientFillXml(server, defs, effectiveOpacity, options?.gradientSize)
      : '<a:noFill/>';
  } else {
    const parsed = parseSvgColor(strokeRaw);
    if (!parsed.hex) {
      return '<a:ln><a:noFill/></a:ln>';
    }
    fillXml = buildSolidFillXml(parsed.hex, combineOpacities(effectiveOpacity, parsed.alpha));
  }

  // 2. Dash child
  let dashXml = '';
  const dashRaw = getEffectiveAttr(el, 'stroke-dasharray', inherited);
  if (dashRaw) {
    const { preset, values } = parseStrokeDasharray(dashRaw);
    if (preset) {
      dashXml = `<a:prstDash val="${preset}"/>`;
    } else if (values.length >= 2) {
      const sw = Math.max(sourceWidth, 0.001);
      const stops: string[] = [];
      for (let i = 0; i + 1 < values.length; i += 2) {
        const dPct = Math.max(1, Math.round((values[i]! / sw) * 100_000));
        const spPct = Math.max(1, Math.round((values[i + 1]! / sw) * 100_000));
        stops.push(`<a:ds d="${dPct}" sp="${spPct}"/>`);
      }
      dashXml = `<a:custDash>${stops.join('')}</a:custDash>`;
    }
  }

  // 3. Cap attribute
  const capMap: Readonly<Record<string, string>> = {
    round: 'rnd',
    square: 'sq',
    butt: 'flat',
  };
  const linecap = (getEffectiveAttr(el, 'stroke-linecap', inherited) ?? '').trim().toLowerCase();
  const capAttr = capMap[linecap] ? ` cap="${capMap[linecap]}"` : '';

  // 4. Join child
  let joinXml = '';
  const linejoin = (getEffectiveAttr(el, 'stroke-linejoin', inherited) ?? '').trim().toLowerCase();
  const miterRaw = getEffectiveAttr(el, 'stroke-miterlimit', inherited);
  if (linejoin === 'round') {
    joinXml = '<a:round/>';
  } else if (linejoin === 'bevel') {
    joinXml = '<a:bevel/>';
  } else if (linejoin === 'miter' || miterRaw !== undefined) {
    const miterNum = miterRaw ? Number.parseFloat(miterRaw) : 4;
    const lim = Number.isFinite(miterNum) && miterNum > 0 ? Math.round(miterNum * 100_000) : 800_000;
    joinXml = `<a:miter lim="${lim}"/>`;
  }

  // 5. Line ends (headEnd -> tailEnd)
  const headEnd = buildLineEndXml(el, inherited, defs, 'head', widthEmu, geometryScale);
  const tailEnd = buildLineEndXml(el, inherited, defs, 'tail', widthEmu, geometryScale);

  return `<a:ln w="${widthEmu}"${capAttr}>${fillXml}${dashXml}${joinXml}${headEnd}${tailEnd}</a:ln>`;
}

// ---------------------------------------------------------------------------
// Effect Builder (`<a:effectLst>` with `<a:outerShdw>` or `<a:glow>`)
// ---------------------------------------------------------------------------

function inferShadowAlignment(dx: number, dy: number, threshold = 0.5): string {
  if (Math.abs(dx) < threshold) return 'ctr';
  if (Math.abs(dy) < threshold) return dx > 0 ? 'l' : 'r';
  if (dx > 0 && dy > 0) return 'tl';
  if (dx < 0 && dy > 0) return 'tr';
  if (dx > 0 && dy < 0) return 'bl';
  return 'br';
}

function shadowDirAngle(dx: number, dy: number): number {
  if (Math.abs(dx) < 1e-3 && Math.abs(dy) < 1e-3) return 0;
  const fullCircle = 360 * ANGLE_UNITS_PER_DEG;
  const deg = ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360;
  return Math.round(deg * ANGLE_UNITS_PER_DEG) % fullCircle;
}

/**
 * Compiles an SVG `<filter>` (`feDropShadow` or `feGaussianBlur` + optional `feOffset` /
 * `feFlood` / `feFuncA`) into DrawingML `<a:effectLst>` (`<a:outerShdw>` or `<a:glow>`).
 */
export function buildEffectXml(
  filterEl: Element | undefined,
  opacityMultiplier = 1,
  scale = 1,
): string {
  if (!filterEl) return '';

  let stdDev: number | null = null;
  let dx = 0;
  let dy = 0;
  let hasOffset = false;
  let isDropShadow = false;
  let colorHex = '000000';
  let colorAlpha = 1;
  let paintOpacity: number | null = null;
  let transferOpacity: number | null = null;

  const visit = (el: Element): void => {
    const tag = localTagName(el);
    const inline = parseInlineStyle(el.getAttribute('style'));
    const attr = (k: string): string | undefined => {
      const v = inline[k] ?? el.getAttribute(k);
      return v !== null && v !== undefined && v !== '' ? v : undefined;
    };

    if (tag === 'feDropShadow') {
      isDropShadow = true;
      const sdRaw = attr('stdDeviation');
      if (sdRaw !== undefined) {
        const firstSd = Number.parseFloat(sdRaw.trim().split(/[\s,]+/)[0] ?? '');
        if (Number.isFinite(firstSd)) stdDev = firstSd;
      }
      dx = Number.parseFloat(attr('dx') ?? '0') || 0;
      dy = Number.parseFloat(attr('dy') ?? '0') || 0;
      if (Math.abs(dx) > 0.01 || Math.abs(dy) > 0.01) hasOffset = true;
      const fo = attr('flood-opacity');
      if (fo !== undefined) paintOpacity = parseOpacityValue(fo, 0.3);
      const fc = attr('flood-color');
      if (fc !== undefined) {
        const parsed = parseSvgColor(fc);
        if (parsed.hex) {
          colorHex = parsed.hex;
          colorAlpha = parsed.alpha;
        }
      }
    } else if (tag === 'feGaussianBlur') {
      const sdRaw = attr('stdDeviation');
      if (sdRaw !== undefined) {
        const firstSd = Number.parseFloat(sdRaw.trim().split(/[\s,]+/)[0] ?? '');
        if (Number.isFinite(firstSd)) stdDev = firstSd;
      }
    } else if (tag === 'feOffset') {
      dx = Number.parseFloat(attr('dx') ?? '0') || 0;
      dy = Number.parseFloat(attr('dy') ?? '0') || 0;
      if (Math.abs(dx) > 0.01 || Math.abs(dy) > 0.01) hasOffset = true;
    } else if (tag === 'feFlood') {
      const fo = attr('flood-opacity');
      if (fo !== undefined) paintOpacity = parseOpacityValue(fo, 0.3);
      const fc = attr('flood-color');
      if (fc !== undefined) {
        const parsed = parseSvgColor(fc);
        if (parsed.hex) {
          colorHex = parsed.hex;
          colorAlpha = parsed.alpha;
        }
      }
    } else if (tag === 'feFuncA' && (attr('type') ?? '').toLowerCase() === 'linear') {
      const slope = Number.parseFloat(attr('slope') ?? '');
      if (Number.isFinite(slope)) {
        transferOpacity = transferOpacity === null ? slope : transferOpacity * slope;
      }
    }

    for (const child of directChildren(el)) {
      visit(child);
    }
  };

  visit(filterEl);

  if (stdDev === null && !hasOffset && !isDropShadow) {
    return '';
  }

  const sigma = Math.max(0, stdDev ?? 0);
  let baseOpacity: number;
  if (paintOpacity !== null && transferOpacity !== null) {
    baseOpacity = paintOpacity * transferOpacity;
  } else if (paintOpacity !== null) {
    baseOpacity = paintOpacity;
  } else if (transferOpacity !== null) {
    baseOpacity = transferOpacity;
  } else {
    baseOpacity = 0.3;
  }
  const combinedOpacity = Math.max(0, Math.min(1, baseOpacity * colorAlpha * opacityMultiplier));

  if (hasOffset || isDropShadow) {
    const blurRad = Math.max(0, Math.round(sigma * 2 * scale * EMU_PER_SVG_PX));
    const dist = Math.max(0, Math.round(Math.hypot(dx, dy) * scale * EMU_PER_SVG_PX));
    const dir = shadowDirAngle(dx, dy);
    const algn = inferShadowAlignment(dx, dy);
    const alphaVal = quantizeOoxmlAlpha(combinedOpacity * 0.75);
    return (
      '<a:effectLst>' +
      `<a:outerShdw blurRad="${blurRad}" dist="${dist}" dir="${dir}" algn="${algn}" rotWithShape="0">` +
      `<a:srgbClr val="${colorHex}"><a:alpha val="${alphaVal}"/></a:srgbClr>` +
      '</a:outerShdw>' +
      '</a:effectLst>'
    );
  }

  const rad = Math.max(0, Math.round(sigma * scale * EMU_PER_SVG_PX));
  const alphaVal = quantizeOoxmlAlpha(combinedOpacity);
  return (
    '<a:effectLst>' +
    `<a:glow rad="${rad}">` +
    `<a:srgbClr val="${colorHex}"><a:alpha val="${alphaVal}"/></a:srgbClr>` +
    '</a:glow>' +
    '</a:effectLst>'
  );
}

/**
 * Resolves `filter="url(#...)"` on an element and returns `<a:effectLst>...</a:effectLst>` or `""`.
 */
export function buildElementEffectXml(
  el: Element,
  inherited: InheritedSvgStyles,
  defs: DefsRegistry,
  opacityMultiplier = 1,
  scale = 1,
): string {
  const filterRef = getEffectiveAttr(el, 'filter', inherited);
  if (!filterRef || filterRef.trim().toLowerCase() === 'none') return '';
  const filterId = resolveUrlRefId(filterRef);
  if (!filterId) return '';
  return buildEffectXml(defs.getFilter(filterId), opacityMultiplier, scale);
}
