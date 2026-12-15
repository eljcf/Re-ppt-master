import type { Document, Element } from '@xmldom/xmldom';
import type {
  ContentAlignmentName,
  ParagraphAlignmentName,
  PlaceholderRole,
  PresentationThemeMeta,
} from '@re-ppt-master/script-api';
import type { OpcPackage } from './opc-package.js';
import type { OoxmlBoundsEmu } from './units.js';
import {
  algnToParaAlign,
  anchorToContentAlign,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getBoolAttr,
  getIntAttr,
  localNameOf,
  ooxmlPhTypeToRole,
  REL_TYPE_NOTES_SLIDE,
  REL_TYPE_SLIDE_LAYOUT,
  REL_TYPE_SLIDE_MASTER,
  REL_TYPE_THEME,
} from './xml-utils.js';

export type ColorMapRecord = Record<string, string>;

export const DEFAULT_CLR_MAP: Readonly<ColorMapRecord> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
};

const DEFAULT_THEME_COLORS: Readonly<Record<string, string>> = {
  dk1: '#000000',
  lt1: '#FFFFFF',
  dk2: '#1F497D',
  lt2: '#EEECE1',
  accent1: '#4F81BD',
  accent2: '#C0504D',
  accent3: '#9BBB59',
  accent4: '#8064A2',
  accent5: '#4BACC6',
  accent6: '#F79646',
  hlink: '#0000FF',
  folHlink: '#800080',
};

const PRESET_COLORS: Readonly<Record<string, string>> = {
  black: '#000000',
  white: '#FFFFFF',
  red: '#FF0000',
  green: '#008000',
  blue: '#0000FF',
  yellow: '#FFFF00',
  cyan: '#00FFFF',
  magenta: '#FF00FF',
  gray: '#808080',
  grey: '#808080',
  lightGray: '#D3D3D3',
  darkGray: '#A9A9A9',
  navy: '#000080',
  orange: '#FFA500',
  purple: '#800080',
  teal: '#008080',
};

export interface ColorResolutionContext {
  themeColors: Record<string, string>;
  clrMap: ColorMapRecord;
}

export interface ResolvedColorValue {
  hex: string;
  alpha?: number;
}

function clamp01(v: number): number {
  return v < 0 ? 0 : v > 1 ? 1 : v;
}

function clampByte(v: number): number {
  const r = Math.round(v);
  return r < 0 ? 0 : r > 255 ? 255 : r;
}

function hexToRgb(hex: string): [number, number, number] {
  const clean = hex.replace(/^#/, '');
  const n = Number.parseInt(clean, 16);
  return [(n >> 16) & 0xff, (n >> 8) & 0xff, n & 0xff];
}

function rgbToHex(r: number, g: number, b: number): string {
  const to2 = (c: number) => clampByte(c).toString(16).padStart(2, '0').toUpperCase();
  return `#${to2(r)}${to2(g)}${to2(b)}`;
}

function rgbToHsl(r255: number, g255: number, b255: number): [number, number, number] {
  const r = r255 / 255;
  const g = g255 / 255;
  const b = b255 / 255;
  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  const l = (max + min) / 2;
  if (max === min) {
    return [0, 0, l];
  }
  const d = max - min;
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
  let h = 0;
  if (max === r) {
    h = (g - b) / d + (g < b ? 6 : 0);
  } else if (max === g) {
    h = (b - r) / d + 2;
  } else {
    h = (r - g) / d + 4;
  }
  return [h / 6, s, l];
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = clampByte(l * 255);
    return [v, v, v];
  }
  const hue2rgb = (p: number, q: number, tInput: number): number => {
    let t = tInput;
    if (t < 0) t += 1;
    if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  return [
    clampByte(hue2rgb(p, q, h + 1 / 3) * 255),
    clampByte(hue2rgb(p, q, h) * 255),
    clampByte(hue2rgb(p, q, h - 1 / 3) * 255),
  ];
}

function applyColorModifiers(colorNode: Element, baseHex: string): ResolvedColorValue {
  let [r, g, b] = hexToRgb(baseHex);
  let alpha: number | undefined;

  for (const mod of findDirectChildren(colorNode)) {
    const name = localNameOf(mod);
    const valInt = getIntAttr(mod, 'val');
    if (valInt === undefined) continue;
    const factor = valInt / 100_000;

    switch (name) {
      case 'lumMod': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp01(l * factor));
        break;
      }
      case 'lumOff': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, s, clamp01(l + factor));
        break;
      }
      case 'satMod': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, clamp01(s * factor), l);
        break;
      }
      case 'satOff': {
        const [h, s, l] = rgbToHsl(r, g, b);
        [r, g, b] = hslToRgb(h, clamp01(s + factor), l);
        break;
      }
      case 'tint': {
        const t = clamp01(factor);
        r = clampByte(r * t + 255 * (1 - t));
        g = clampByte(g * t + 255 * (1 - t));
        b = clampByte(b * t + 255 * (1 - t));
        break;
      }
      case 'shade': {
        const s = clamp01(factor);
        r = clampByte(r * s);
        g = clampByte(g * s);
        b = clampByte(b * s);
        break;
      }
      case 'alpha': {
        alpha = Math.round(clamp01(factor) * 1000) / 1000;
        break;
      }
    }
  }

  return {
    hex: rgbToHex(r, g, b),
    ...(alpha !== undefined ? { alpha } : {}),
  };
}

export function resolveColorNode(
  colorNode: Element,
  ctx: ColorResolutionContext,
  phClrHex = '#FFFFFF',
): ResolvedColorValue | undefined {
  const kind = localNameOf(colorNode);
  let baseHex: string | undefined;

  if (kind === 'srgbClr') {
    const val = (getAttr(colorNode, 'val') ?? '').trim();
    if (/^[0-9a-fA-F]{6}$/.test(val)) {
      baseHex = `#${val.toUpperCase()}`;
    }
  } else if (kind === 'sysClr') {
    const lastClr = (getAttr(colorNode, 'lastClr') ?? '').trim();
    if (/^[0-9a-fA-F]{6}$/.test(lastClr)) {
      baseHex = `#${lastClr.toUpperCase()}`;
    } else {
      const sysVal = getAttr(colorNode, 'val') ?? '';
      baseHex = sysVal.toLowerCase().includes('windowtext') ? '#000000' : '#FFFFFF';
    }
  } else if (kind === 'schemeClr') {
    const schemeKey = (getAttr(colorNode, 'val') ?? '').trim();
    if (schemeKey === 'phClr') {
      baseHex = phClrHex;
    } else {
      const mapped = ctx.clrMap[schemeKey] ?? schemeKey;
      baseHex =
        ctx.themeColors[mapped] ??
        ctx.themeColors[schemeKey] ??
        DEFAULT_THEME_COLORS[mapped] ??
        DEFAULT_THEME_COLORS[schemeKey];
    }
  } else if (kind === 'prstClr') {
    const val = (getAttr(colorNode, 'val') ?? '').trim();
    baseHex = PRESET_COLORS[val];
  } else if (kind === 'scrgbClr') {
    const rPct = getIntAttr(colorNode, 'r') ?? 0;
    const gPct = getIntAttr(colorNode, 'g') ?? 0;
    const bPct = getIntAttr(colorNode, 'b') ?? 0;
    baseHex = rgbToHex((rPct / 100_000) * 255, (gPct / 100_000) * 255, (bPct / 100_000) * 255);
  }

  if (!baseHex) return undefined;
  return applyColorModifiers(colorNode, baseHex);
}

/**
 * Finds the first DrawingML color child inside `container` (e.g. `<a:solidFill>`, `<a:gs>`, `<p:bgRef>`)
 * and resolves it against theme + clrMap.
 */
export function resolveDrawingMlColor(
  container: Element | null | undefined,
  ctx: ColorResolutionContext,
  phClrHex?: string,
): ResolvedColorValue | undefined {
  if (!container) return undefined;
  for (const child of findDirectChildren(container)) {
    const name = localNameOf(child);
    if (
      name === 'srgbClr' ||
      name === 'sysClr' ||
      name === 'schemeClr' ||
      name === 'prstClr' ||
      name === 'scrgbClr'
    ) {
      return resolveColorNode(child, ctx, phClrHex);
    }
  }
  return undefined;
}

export function resolveThemeFont(
  typeface: string | null | undefined,
  theme: PresentationThemeMeta | undefined,
): string | undefined {
  if (!typeface) return undefined;
  const trimmed = typeface.trim();
  if (!trimmed) return undefined;
  if (trimmed === '+mj-lt' || trimmed === '+mj-cs') {
    return theme?.majorFont;
  }
  if (trimmed === '+mj-ea') {
    return theme?.majorEaFont ?? theme?.majorFont;
  }
  if (trimmed === '+mn-lt' || trimmed === '+mn-cs') {
    return theme?.minorFont;
  }
  if (trimmed === '+mn-ea') {
    return theme?.minorEaFont ?? theme?.minorFont;
  }
  return trimmed;
}

export function parseThemeFromDoc(doc: Document): PresentationThemeMeta {
  const root = doc.documentElement;
  const name = getAttr(root, 'name') ?? 'Office Theme';
  const themeElements = findDirectChild(root, 'themeElements');
  const clrScheme = findDirectChild(themeElements, 'clrScheme');
  const fontScheme = findDirectChild(themeElements, 'fontScheme');

  const colors: Record<string, string> = { ...DEFAULT_THEME_COLORS };
  const bootstrapCtx: ColorResolutionContext = {
    themeColors: colors,
    clrMap: { ...DEFAULT_CLR_MAP },
  };

  if (clrScheme) {
    const keys = [
      'dk1',
      'lt1',
      'dk2',
      'lt2',
      'accent1',
      'accent2',
      'accent3',
      'accent4',
      'accent5',
      'accent6',
      'hlink',
      'folHlink',
    ];
    for (const key of keys) {
      const slot = findDirectChild(clrScheme, key);
      const resolved = resolveDrawingMlColor(slot, bootstrapCtx);
      if (resolved) {
        colors[key] = resolved.hex;
      }
    }
  }

  let majorFont: string | undefined;
  let majorEaFont: string | undefined;
  let minorFont: string | undefined;
  let minorEaFont: string | undefined;

  if (fontScheme) {
    const majorNode = findDirectChild(fontScheme, 'majorFont');
    const minorNode = findDirectChild(fontScheme, 'minorFont');
    const mjLatin = getAttr(findDirectChild(majorNode, 'latin'), 'typeface')?.trim();
    const mjEa = getAttr(findDirectChild(majorNode, 'ea'), 'typeface')?.trim();
    const mnLatin = getAttr(findDirectChild(minorNode, 'latin'), 'typeface')?.trim();
    const mnEa = getAttr(findDirectChild(minorNode, 'ea'), 'typeface')?.trim();
    if (mjLatin) majorFont = mjLatin;
    if (mjEa) majorEaFont = mjEa;
    if (mnLatin) minorFont = mnLatin;
    if (mnEa) minorEaFont = mnEa;
  }

  return {
    name,
    colors,
    ...(majorFont !== undefined ? { majorFont } : {}),
    ...(majorEaFont !== undefined ? { majorEaFont } : {}),
    ...(minorFont !== undefined ? { minorFont } : {}),
    ...(minorEaFont !== undefined ? { minorEaFont } : {}),
  };
}

export interface InheritedTextDefaults {
  fontSizePt?: number;
  fontFamily?: string;
  textColorHex?: string;
  bold?: boolean;
  italic?: boolean;
  align?: ParagraphAlignmentName;
  lineSpacing?: number;
  isList?: boolean;
}

export interface PlaceholderInheritanceEntry {
  role?: PlaceholderRole;
  idx?: string;
  boundsEmu?: OoxmlBoundsEmu;
  fillHex?: string;
  contentAlignment?: ContentAlignmentName;
  textDefaults: InheritedTextDefaults;
}

export interface EffectiveBackground {
  backgroundHex: string;
  backgroundToken: string;
}

export interface SlideInheritanceContext {
  theme: PresentationThemeMeta;
  colorCtx: ColorResolutionContext;
  layoutName?: string;
  layoutPartUri?: string;
  masterPartUri?: string;
  inheritedBackground: EffectiveBackground;
  titleDefaults: InheritedTextDefaults;
  bodyDefaults: InheritedTextDefaults;
  otherDefaults: InheritedTextDefaults;
  placeholdersByIdx: Map<string, PlaceholderInheritanceEntry>;
  placeholdersByRole: Map<PlaceholderRole, PlaceholderInheritanceEntry>;
}

export function extractRPrDefaults(
  rPr: Element | null | undefined,
  colorCtx: ColorResolutionContext,
  theme: PresentationThemeMeta | undefined,
): InheritedTextDefaults {
  if (!rPr) return {};
  const out: InheritedTextDefaults = {};
  const sz = getIntAttr(rPr, 'sz');
  if (sz !== undefined && sz > 0) {
    out.fontSizePt = Math.round((sz / 100) * 100) / 100;
  }
  const b = getBoolAttr(rPr, 'b');
  if (b !== undefined) out.bold = b;
  const i = getBoolAttr(rPr, 'i');
  if (i !== undefined) out.italic = i;

  const solidFill = findDirectChild(rPr, 'solidFill');
  const resolved = resolveDrawingMlColor(solidFill, colorCtx);
  if (resolved) {
    out.textColorHex = resolved.hex;
  }

  const eaTypeface = resolveThemeFont(getAttr(findDirectChild(rPr, 'ea'), 'typeface'), theme);
  const latinTypeface = resolveThemeFont(
    getAttr(findDirectChild(rPr, 'latin'), 'typeface'),
    theme,
  );
  const chosenFont = latinTypeface ?? eaTypeface;
  if (chosenFont) {
    out.fontFamily = chosenFont;
  }

  return out;
}

export function extractPPrDefaults(
  pPr: Element | null | undefined,
  colorCtx: ColorResolutionContext,
  theme: PresentationThemeMeta | undefined,
): InheritedTextDefaults {
  if (!pPr) return {};
  const defRPr = findDirectChild(pPr, 'defRPr');
  const out = extractRPrDefaults(defRPr, colorCtx, theme);
  const algn = algnToParaAlign(getAttr(pPr, 'algn'));
  if (algn) out.align = algn;

  const lnSpc = findDirectChild(pPr, 'lnSpc');
  const spcPct = getIntAttr(findDirectChild(lnSpc, 'spcPct'), 'val');
  if (spcPct !== undefined && spcPct > 0) {
    out.lineSpacing = Math.round((spcPct / 100_000) * 100) / 100;
  }

  if (findDirectChild(pPr, 'buNone')) {
    out.isList = false;
  } else if (findDirectChild(pPr, 'buChar') || findDirectChild(pPr, 'buAutoNum')) {
    out.isList = true;
  }
  return out;
}

export function mergeTextDefaults(
  base: InheritedTextDefaults,
  override: InheritedTextDefaults,
): InheritedTextDefaults {
  return {
    ...base,
    ...(override.fontSizePt !== undefined ? { fontSizePt: override.fontSizePt } : {}),
    ...(override.fontFamily !== undefined ? { fontFamily: override.fontFamily } : {}),
    ...(override.textColorHex !== undefined ? { textColorHex: override.textColorHex } : {}),
    ...(override.bold !== undefined ? { bold: override.bold } : {}),
    ...(override.italic !== undefined ? { italic: override.italic } : {}),
    ...(override.align !== undefined ? { align: override.align } : {}),
    ...(override.lineSpacing !== undefined ? { lineSpacing: override.lineSpacing } : {}),
    ...(override.isList !== undefined ? { isList: override.isList } : {}),
  };
}

export function extractBackgroundFromCSld(
  cSld: Element | null | undefined,
  colorCtx: ColorResolutionContext,
): EffectiveBackground | undefined {
  if (!cSld) return undefined;
  const bg = findDirectChild(cSld, 'bg');
  if (!bg) return undefined;

  const bgPr = findDirectChild(bg, 'bgPr');
  if (bgPr) {
    const solidFill = findDirectChild(bgPr, 'solidFill');
    if (solidFill) {
      const resolved = resolveDrawingMlColor(solidFill, colorCtx);
      if (resolved) {
        return { backgroundHex: resolved.hex, backgroundToken: resolved.hex };
      }
    }
    const gradFill = findDirectChild(bgPr, 'gradFill');
    if (gradFill) {
      const gsLst = findDirectChild(gradFill, 'gsLst');
      const stops = findDirectChildren(gsLst, 'gs')
        .map((gs) => ({
          pos: getIntAttr(gs, 'pos') ?? 0,
          color: resolveDrawingMlColor(gs, colorCtx)?.hex,
        }))
        .filter((s): s is { pos: number; color: string } => Boolean(s.color))
        .sort((a, b) => a.pos - b.pos);
      if (stops.length >= 2) {
        const first = stops[0]!.color;
        const last = stops[stops.length - 1]!.color;
        return {
          backgroundHex: first,
          backgroundToken: `gradient(${first}->${last})`,
        };
      }
      if (stops.length === 1) {
        return { backgroundHex: stops[0]!.color, backgroundToken: stops[0]!.color };
      }
    }
    if (findDirectChild(bgPr, 'blipFill')) {
      return { backgroundHex: '#FFFFFF', backgroundToken: 'image' };
    }
  }

  const bgRef = findDirectChild(bg, 'bgRef');
  if (bgRef) {
    const resolved = resolveDrawingMlColor(bgRef, colorCtx);
    if (resolved) {
      return { backgroundHex: resolved.hex, backgroundToken: resolved.hex };
    }
  }

  return undefined;
}

function parseClrMapAttrs(el: Element | null | undefined, base: ColorMapRecord): ColorMapRecord {
  const map: ColorMapRecord = { ...base };
  if (!el) return map;
  for (const key of Object.keys(DEFAULT_CLR_MAP)) {
    const val = getAttr(el, key);
    if (val) {
      map[key] = val;
    }
  }
  return map;
}

function extractXfrmBoundsEmu(xfrm: Element | null | undefined): OoxmlBoundsEmu | undefined {
  if (!xfrm) return undefined;
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  const x = getIntAttr(off, 'x');
  const y = getIntAttr(off, 'y');
  const cx = getIntAttr(ext, 'cx');
  const cy = getIntAttr(ext, 'cy');
  if (x === undefined || y === undefined || cx === undefined || cy === undefined) {
    return undefined;
  }
  return { x, y, cx, cy };
}

function parsePlaceholdersFromSpTree(
  spTree: Element | null | undefined,
  colorCtx: ColorResolutionContext,
  theme: PresentationThemeMeta,
  parentByIdx?: Map<string, PlaceholderInheritanceEntry>,
  parentByRole?: Map<PlaceholderRole, PlaceholderInheritanceEntry>,
): {
  byIdx: Map<string, PlaceholderInheritanceEntry>;
  byRole: Map<PlaceholderRole, PlaceholderInheritanceEntry>;
} {
  const byIdx = new Map<string, PlaceholderInheritanceEntry>(parentByIdx);
  const byRole = new Map<PlaceholderRole, PlaceholderInheritanceEntry>(parentByRole);
  if (!spTree) return { byIdx, byRole };

  for (const sp of findDirectChildren(spTree, 'sp')) {
    const nvSpPr = findDirectChild(sp, 'nvSpPr');
    const nvPr = findDirectChild(nvSpPr, 'nvPr');
    const ph = findDirectChild(nvPr, 'ph');
    if (!ph) continue;

    const idx = getAttr(ph, 'idx') ?? undefined;
    const explicitRole = ooxmlPhTypeToRole(getAttr(ph, 'type'));
    const inheritedParent =
      (idx !== undefined ? parentByIdx?.get(idx) : undefined) ??
      (explicitRole !== undefined ? parentByRole?.get(explicitRole) : undefined);

    const role = explicitRole ?? inheritedParent?.role ?? (idx !== undefined ? 'BODY' : undefined);
    const spPr = findDirectChild(sp, 'spPr');
    const boundsEmu = extractXfrmBoundsEmu(findDirectChild(spPr, 'xfrm')) ?? inheritedParent?.boundsEmu;
    const fillHex =
      resolveDrawingMlColor(findDirectChild(spPr, 'solidFill'), colorCtx)?.hex ??
      inheritedParent?.fillHex;

    const txBody = findDirectChild(sp, 'txBody');
    const bodyPr = findDirectChild(txBody, 'bodyPr');
    const contentAlignment =
      anchorToContentAlign(getAttr(bodyPr, 'anchor')) ?? inheritedParent?.contentAlignment;

    const lstStyle = findDirectChild(txBody, 'lstStyle');
    const lvl1pPr = findDirectChild(lstStyle, 'lvl1pPr');
    const firstP = findDirectChild(txBody, 'p');
    const firstPPr = findDirectChild(firstP, 'pPr');

    let textDefaults = inheritedParent?.textDefaults ?? {};
    if (lvl1pPr) {
      textDefaults = mergeTextDefaults(textDefaults, extractPPrDefaults(lvl1pPr, colorCtx, theme));
    }
    if (firstPPr) {
      textDefaults = mergeTextDefaults(textDefaults, extractPPrDefaults(firstPPr, colorCtx, theme));
    }

    const entry: PlaceholderInheritanceEntry = {
      ...(role !== undefined ? { role } : {}),
      ...(idx !== undefined ? { idx } : {}),
      ...(boundsEmu !== undefined ? { boundsEmu } : {}),
      ...(fillHex !== undefined ? { fillHex } : {}),
      ...(contentAlignment !== undefined ? { contentAlignment } : {}),
      textDefaults,
    };

    if (idx !== undefined) {
      byIdx.set(idx, entry);
    }
    if (role !== undefined && !byRole.has(role)) {
      byRole.set(role, entry);
    } else if (role !== undefined && explicitRole !== undefined) {
      byRole.set(role, entry);
    }
  }

  return { byIdx, byRole };
}

interface ParsedMasterInfo {
  partUri: string;
  theme: PresentationThemeMeta;
  clrMap: ColorMapRecord;
  background?: EffectiveBackground;
  titleDefaults: InheritedTextDefaults;
  bodyDefaults: InheritedTextDefaults;
  otherDefaults: InheritedTextDefaults;
  placeholdersByIdx: Map<string, PlaceholderInheritanceEntry>;
  placeholdersByRole: Map<PlaceholderRole, PlaceholderInheritanceEntry>;
}

interface ParsedLayoutInfo {
  partUri: string;
  name?: string;
  master?: ParsedMasterInfo;
  clrMap: ColorMapRecord;
  background?: EffectiveBackground;
  placeholdersByIdx: Map<string, PlaceholderInheritanceEntry>;
  placeholdersByRole: Map<PlaceholderRole, PlaceholderInheritanceEntry>;
}

export class DeckInheritanceResolver {
  private readonly pkg: OpcPackage;
  private readonly defaultTheme: PresentationThemeMeta;
  private readonly masterCache = new Map<string, ParsedMasterInfo>();
  private readonly layoutCache = new Map<string, ParsedLayoutInfo>();

  constructor(pkg: OpcPackage) {
    this.pkg = pkg;
    this.defaultTheme = this.loadPrimaryTheme();
  }

  public getPrimaryTheme(): PresentationThemeMeta {
    return this.defaultTheme;
  }

  private loadPrimaryTheme(): PresentationThemeMeta {
    let themeUri: string | undefined;
    if (this.pkg.hasPart('ppt/presentation.xml')) {
      const themeRel = this.pkg.rels.findRelationshipsByType('ppt/presentation.xml', REL_TYPE_THEME)[0];
      if (themeRel && this.pkg.hasPart(themeRel.resolvedTarget)) {
        themeUri = themeRel.resolvedTarget;
      }
    }
    if (!themeUri && this.pkg.hasPart('ppt/theme/theme1.xml')) {
      themeUri = 'ppt/theme/theme1.xml';
    }

    const baseTheme: PresentationThemeMeta = themeUri
      ? parseThemeFromDoc(this.pkg.readXmlDom(themeUri))
      : { name: 'Office Theme', colors: { ...DEFAULT_THEME_COLORS } };

    // Collect available layout names across slideLayouts
    const layoutParts = this.pkg
      .listPartUris()
      .filter((u) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(u))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

    const layoutNames: string[] = [];
    for (const lp of layoutParts) {
      try {
        const doc = this.pkg.readXmlDom(lp);
        const cSld = findDirectChild(doc.documentElement, 'cSld');
        const lName = getAttr(cSld, 'name') ?? getAttr(doc.documentElement, 'type');
        if (lName) layoutNames.push(lName);
      } catch {
        // Ignore malformed layout during summary discovery
      }
    }
    if (layoutNames.length > 0) {
      baseTheme.layouts = layoutNames;
    }

    return baseTheme;
  }

  private parseMaster(masterUri: string): ParsedMasterInfo | undefined {
    const cached = this.masterCache.get(masterUri);
    if (cached) return cached;
    if (!this.pkg.hasPart(masterUri)) return undefined;

    const doc = this.pkg.readXmlDom(masterUri);
    const root = doc.documentElement;

    const themeRel = this.pkg.rels.findRelationshipsByType(masterUri, REL_TYPE_THEME)[0];
    const theme =
      themeRel && this.pkg.hasPart(themeRel.resolvedTarget)
        ? {
            ...parseThemeFromDoc(this.pkg.readXmlDom(themeRel.resolvedTarget)),
            ...(this.defaultTheme.layouts ? { layouts: this.defaultTheme.layouts } : {}),
          }
        : this.defaultTheme;

    const clrMap = parseClrMapAttrs(findDirectChild(root, 'clrMap'), DEFAULT_CLR_MAP);
    const colorCtx: ColorResolutionContext = { themeColors: theme.colors, clrMap };
    const cSld = findDirectChild(root, 'cSld');
    const background = extractBackgroundFromCSld(cSld, colorCtx);

    const txStyles = findDirectChild(root, 'txStyles');
    const defaultColor = resolveDrawingMlColor(
      undefined,
      colorCtx,
    )?.hex ?? theme.colors[clrMap.tx1 ?? 'dk1'] ?? '#000000';

    const baseTitle: InheritedTextDefaults = {
      ...(theme.majorFont ? { fontFamily: theme.majorFont } : {}),
      textColorHex: defaultColor,
    };
    const baseBody: InheritedTextDefaults = {
      ...(theme.minorFont ? { fontFamily: theme.minorFont } : {}),
      textColorHex: defaultColor,
    };

    const titleLvl1 = findDirectChild(findDirectChild(txStyles, 'titleStyle'), 'lvl1pPr');
    const bodyLvl1 = findDirectChild(findDirectChild(txStyles, 'bodyStyle'), 'lvl1pPr');
    const otherLvl1 = findDirectChild(findDirectChild(txStyles, 'otherStyle'), 'lvl1pPr');

    const titleDefaults = mergeTextDefaults(
      baseTitle,
      extractPPrDefaults(titleLvl1, colorCtx, theme),
    );
    const bodyDefaults = mergeTextDefaults(baseBody, extractPPrDefaults(bodyLvl1, colorCtx, theme));
    const otherDefaults = mergeTextDefaults(
      baseBody,
      extractPPrDefaults(otherLvl1, colorCtx, theme),
    );

    const phs = parsePlaceholdersFromSpTree(
      findDirectChild(cSld, 'spTree'),
      colorCtx,
      theme,
    );

    const info: ParsedMasterInfo = {
      partUri: masterUri,
      theme,
      clrMap,
      ...(background !== undefined ? { background } : {}),
      titleDefaults,
      bodyDefaults,
      otherDefaults,
      placeholdersByIdx: phs.byIdx,
      placeholdersByRole: phs.byRole,
    };
    this.masterCache.set(masterUri, info);
    return info;
  }

  private parseLayout(layoutUri: string): ParsedLayoutInfo | undefined {
    const cached = this.layoutCache.get(layoutUri);
    if (cached) return cached;
    if (!this.pkg.hasPart(layoutUri)) return undefined;

    const doc = this.pkg.readXmlDom(layoutUri);
    const root = doc.documentElement;
    const masterRel = this.pkg.rels.findRelationshipsByType(layoutUri, REL_TYPE_SLIDE_MASTER)[0];
    const master = masterRel ? this.parseMaster(masterRel.resolvedTarget) : undefined;
    const theme = master?.theme ?? this.defaultTheme;

    let clrMap = master ? { ...master.clrMap } : { ...DEFAULT_CLR_MAP };
    const clrMapOvr = findDirectChild(root, 'clrMapOvr');
    const overrideMap = findDirectChild(clrMapOvr, 'overrideClrMapping');
    if (overrideMap) {
      clrMap = parseClrMapAttrs(overrideMap, clrMap);
    }

    const colorCtx: ColorResolutionContext = { themeColors: theme.colors, clrMap };
    const cSld = findDirectChild(root, 'cSld');
    const name = getAttr(cSld, 'name') ?? getAttr(root, 'type') ?? undefined;
    const background = extractBackgroundFromCSld(cSld, colorCtx);

    const phs = parsePlaceholdersFromSpTree(
      findDirectChild(cSld, 'spTree'),
      colorCtx,
      theme,
      master?.placeholdersByIdx,
      master?.placeholdersByRole,
    );

    const info: ParsedLayoutInfo = {
      partUri: layoutUri,
      ...(name !== undefined ? { name } : {}),
      ...(master !== undefined ? { master } : {}),
      clrMap,
      ...(background !== undefined ? { background } : {}),
      placeholdersByIdx: phs.byIdx,
      placeholdersByRole: phs.byRole,
    };
    this.layoutCache.set(layoutUri, info);
    return info;
  }

  public resolveForSlide(slidePartUri: string, slideRootEl?: Element): SlideInheritanceContext {
    const layoutRel = this.pkg.rels.findRelationshipsByType(slidePartUri, REL_TYPE_SLIDE_LAYOUT)[0];
    const layout = layoutRel ? this.parseLayout(layoutRel.resolvedTarget) : undefined;
    const master =
      layout?.master ??
      (this.pkg.hasPart('ppt/slideMasters/slideMaster1.xml')
        ? this.parseMaster('ppt/slideMasters/slideMaster1.xml')
        : undefined);

    const theme = master?.theme ?? this.defaultTheme;
    let clrMap = layout ? { ...layout.clrMap } : master ? { ...master.clrMap } : { ...DEFAULT_CLR_MAP };

    if (slideRootEl) {
      const clrMapOvr = findDirectChild(slideRootEl, 'clrMapOvr');
      const overrideMap = findDirectChild(clrMapOvr, 'overrideClrMapping');
      if (overrideMap) {
        clrMap = parseClrMapAttrs(overrideMap, clrMap);
      }
    }

    const colorCtx: ColorResolutionContext = { themeColors: theme.colors, clrMap };
    const defaultBgHex = theme.colors[clrMap.bg1 ?? 'lt1'] ?? '#FFFFFF';
    const inheritedBackground: EffectiveBackground =
      layout?.background ??
      master?.background ?? {
        backgroundHex: defaultBgHex,
        backgroundToken: defaultBgHex,
      };

    const fallbackTextHex = theme.colors[clrMap.tx1 ?? 'dk1'] ?? '#000000';
    return {
      theme,
      colorCtx,
      ...(layout?.name !== undefined ? { layoutName: layout.name } : {}),
      ...(layout?.partUri !== undefined ? { layoutPartUri: layout.partUri } : {}),
      ...(master?.partUri !== undefined ? { masterPartUri: master.partUri } : {}),
      inheritedBackground,
      titleDefaults: master?.titleDefaults ?? {
        ...(theme.majorFont ? { fontFamily: theme.majorFont } : {}),
        textColorHex: fallbackTextHex,
      },
      bodyDefaults: master?.bodyDefaults ?? {
        ...(theme.minorFont ? { fontFamily: theme.minorFont } : {}),
        textColorHex: fallbackTextHex,
      },
      otherDefaults: master?.otherDefaults ?? {
        ...(theme.minorFont ? { fontFamily: theme.minorFont } : {}),
        textColorHex: fallbackTextHex,
      },
      placeholdersByIdx: layout?.placeholdersByIdx ?? master?.placeholdersByIdx ?? new Map(),
      placeholdersByRole: layout?.placeholdersByRole ?? master?.placeholdersByRole ?? new Map(),
    };
  }
}

const EXCLUDED_NOTES_PH_TYPES = new Set(['sldNum', 'hdr', 'ftr', 'dt', 'sldImg']);

export function extractSpeakerNotesForSlide(
  pkg: OpcPackage,
  slidePartUri: string,
): { hasNotes: boolean; notesText?: string } {
  const notesRel = pkg.rels.findRelationshipsByType(slidePartUri, REL_TYPE_NOTES_SLIDE)[0];
  if (!notesRel || !pkg.hasPart(notesRel.resolvedTarget)) {
    return { hasNotes: false };
  }

  const notesDoc = pkg.readXmlDom(notesRel.resolvedTarget);
  const cSld = findDirectChild(notesDoc.documentElement, 'cSld');
  const spTree = findDirectChild(cSld, 'spTree');
  if (!spTree) return { hasNotes: false };

  const shapeTexts: string[] = [];
  for (const sp of findDirectChildren(spTree, 'sp')) {
    const nvSpPr = findDirectChild(sp, 'nvSpPr');
    const nvPr = findDirectChild(nvSpPr, 'nvPr');
    const ph = findDirectChild(nvPr, 'ph');
    const phType = getAttr(ph, 'type');
    if (phType && EXCLUDED_NOTES_PH_TYPES.has(phType)) {
      continue;
    }

    const txBody = findDirectChild(sp, 'txBody');
    if (!txBody) continue;
    const paraStrings: string[] = [];
    for (const p of findDirectChildren(txBody, 'p')) {
      let line = '';
      for (const child of findDirectChildren(p)) {
        const cname = localNameOf(child);
        if (cname === 'r' || cname === 'fld') {
          const t = findDirectChild(child, 't');
          line += t?.textContent ?? '';
        } else if (cname === 'br') {
          line += '\n';
        }
      }
      paraStrings.push(line);
    }
    const joined = paraStrings.join('\n');
    if (joined.trim().length > 0) {
      shapeTexts.push(joined);
    }
  }

  if (shapeTexts.length === 0) {
    return { hasNotes: false };
  }
  return {
    hasNotes: true,
    notesText: shapeTexts.join('\n'),
  };
}
