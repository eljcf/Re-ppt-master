import { fontPxToHundredthsPt, readCompilerAssetUtf8 } from '../types.js';

// ---------------------------------------------------------------------------
// Exact Rational Arithmetic (ports Python's `fractions.Fraction` for metrics-v1)
// ---------------------------------------------------------------------------

interface Rational {
  readonly num: bigint;
  readonly den: bigint;
}

function absBigInt(v: bigint): bigint {
  return v < 0n ? -v : v;
}

function gcdBigInt(a: bigint, b: bigint): bigint {
  let x = absBigInt(a);
  let y = absBigInt(b);
  while (y !== 0n) {
    const t = x % y;
    x = y;
    y = t;
  }
  return x === 0n ? 1n : x;
}

function makeRational(num: bigint, den = 1n): Rational {
  if (den === 0n) {
    throw new RangeError('Rational denominator cannot be zero');
  }
  const sign = den < 0n ? -1n : 1n;
  const n = num * sign;
  const d = absBigInt(den);
  const g = gcdBigInt(n, d);
  return { num: n / g, den: d / g };
}

function rationalFromDecimal(value: number): Rational {
  if (!Number.isFinite(value)) return makeRational(0n, 1n);
  const s = value.toString();
  if (s.includes('e') || s.includes('E')) {
    return makeRational(BigInt(Math.round(value * 1_000_000)), 1_000_000n);
  }
  const dot = s.indexOf('.');
  if (dot < 0) {
    return makeRational(BigInt(s), 1n);
  }
  const decimals = s.length - dot - 1;
  const scale = 10n ** BigInt(decimals);
  const digits = s.slice(0, dot) + s.slice(dot + 1);
  return makeRational(BigInt(digits), scale);
}

function rAdd(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.den + b.num * a.den, a.den * b.den);
}

function rSub(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.den - b.num * a.den, a.den * b.den);
}

function rMul(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.num, a.den * b.den);
}

function rDiv(a: Rational, b: Rational): Rational {
  return makeRational(a.num * b.den, a.den * b.num);
}

function rCmp(a: Rational, b: Rational): number {
  const lhs = a.num * b.den;
  const rhs = b.num * a.den;
  return lhs < rhs ? -1 : lhs > rhs ? 1 : 0;
}

function rMax(a: Rational, b: Rational): Rational {
  return rCmp(a, b) >= 0 ? a : b;
}

/** Floor division matching Python's `//` for arbitrary signed BigInts. */
function floorDivBigInt(num: bigint, den: bigint): bigint {
  const q = num / den;
  const r = num % den;
  if (r !== 0n && (num < 0n) !== (den < 0n)) {
    return q - 1n;
  }
  return q;
}

/** Matches `text_baseline.py` `_whole_points`: half-up rounding in exact rationals. */
function wholePoints(value: Rational): bigint {
  const rounded = rAdd(value, { num: 1n, den: 2n });
  return floorDivBigInt(rounded.num, rounded.den);
}

function rToNumber(r: Rational): number {
  return Number(r.num) / Number(r.den);
}

// ---------------------------------------------------------------------------
// Bundled Metrics & Advances Caches
// ---------------------------------------------------------------------------

interface FontFaceMetricsEntry {
  readonly face: string;
  readonly units_per_em: number;
  readonly hhea: readonly [number, number, number];
  readonly typo: readonly [number, number, number];
  readonly win: readonly [number, number];
  readonly fsSelection: number;
}

interface FontMetricsJson {
  readonly families: Readonly<Record<string, Readonly<Record<string, FontFaceMetricsEntry>>>>;
}

interface FontAdvancesFaceEntry {
  readonly face: string;
  readonly advances: Readonly<Record<string, number>>;
}

interface FontAdvancesJson {
  readonly families: Readonly<Record<string, Readonly<Record<string, FontAdvancesFaceEntry>>>>;
}

let cachedFontMetrics: FontMetricsJson['families'] | null = null;
let cachedFontAdvances: FontAdvancesJson['families'] | null = null;

function getFontMetricsTable(): FontMetricsJson['families'] {
  if (!cachedFontMetrics) {
    const parsed = JSON.parse(readCompilerAssetUtf8('font_metrics.json')) as FontMetricsJson;
    cachedFontMetrics = parsed.families;
  }
  return cachedFontMetrics;
}

function getFontAdvancesTable(): FontAdvancesJson['families'] {
  if (!cachedFontAdvances) {
    const parsed = JSON.parse(readCompilerAssetUtf8('font_advances.json')) as FontAdvancesJson;
    cachedFontAdvances = parsed.families;
  }
  return cachedFontAdvances;
}

// ---------------------------------------------------------------------------
// Font Family Resolution (Latin + East Asian safe mapping)
// ---------------------------------------------------------------------------

const EA_FONTS = new Set([
  'PingFang SC',
  'PingFang TC',
  'PingFang HK',
  'Microsoft YaHei',
  'Microsoft JhengHei',
  'SimSun',
  'SimHei',
  'FangSong',
  'KaiTi',
  'STKaiti',
  'STHeiti',
  'STSong',
  'STFangsong',
  'STXihei',
  'STZhongsong',
  'Hiragino Sans',
  'Hiragino Sans GB',
  'Hiragino Mincho ProN',
  'Hiragino Kaku Gothic ProN',
  'Hiragino Kaku Gothic Pro',
  'Hiragino Mincho Pro',
  'Noto Sans SC',
  'Noto Sans TC',
  'Noto Serif SC',
  'Noto Serif TC',
  'Noto Sans CJK SC',
  'Noto Serif CJK SC',
  'Noto Sans JP',
  'Noto Serif JP',
  'Noto Sans CJK JP',
  'Source Han Sans SC',
  'Source Han Sans CN',
  'Source Han Sans TC',
  'Source Han Sans TW',
  'Source Han Sans HK',
  'Source Han Serif SC',
  'Source Han Serif CN',
  'Source Han Serif TC',
  'Source Han Serif TW',
  'Source Han Serif HK',
  'Source Han Sans JP',
  'Source Han Serif JP',
  'WenQuanYi Micro Hei',
  'WenQuanYi Zen Hei',
  'YouYuan',
  'LiSu',
  'HuaWenKaiTi',
  'Heiti TC',
  'Kaiti TC',
  'Songti SC',
  'Songti TC',
  'DengXian',
  'DengXian Light',
  'DengXian Bold',
  'Microsoft YaHei UI',
  'DFKai-SB',
  'MingLiU',
  'PMingLiU',
  'Microsoft JhengHei UI',
  'Yu Gothic',
  'Yu Gothic UI',
  'Yu Mincho',
  'Meiryo',
  'Meiryo UI',
  'メイリオ',
  'MS Gothic',
  'MS Mincho',
  'MS PGothic',
  'MS PMincho',
  'MS UI Gothic',
  'Malgun Gothic',
  'Gulim',
  'Dotum',
  'Batang',
  'Noto Sans KR',
  'Noto Serif KR',
]);

const SYSTEM_FONTS = new Set(['system-ui', '-apple-system', 'BlinkMacSystemFont']);

const FONT_FALLBACK_WIN: Readonly<Record<string, string>> = {
  '微软雅黑': 'Microsoft YaHei',
  'PingFang SC': 'Microsoft YaHei',
  'PingFang TC': 'Microsoft JhengHei',
  'PingFang HK': 'Microsoft JhengHei',
  'Heiti TC': 'Microsoft JhengHei',
  'Kaiti TC': 'DFKai-SB',
  'Hiragino Sans': 'Microsoft YaHei',
  'Hiragino Sans GB': 'Microsoft YaHei',
  'Hiragino Mincho ProN': 'SimSun',
  'STHeiti': 'SimHei',
  'STSong': 'SimSun',
  'STKaiti': 'KaiTi',
  'STFangsong': 'FangSong',
  'STXihei': 'Microsoft YaHei',
  'STZhongsong': 'SimSun',
  'Songti SC': 'SimSun',
  'Songti TC': 'PMingLiU',
  'Noto Sans SC': 'Microsoft YaHei',
  'Noto Sans CJK SC': 'Microsoft YaHei',
  'Noto Sans TC': 'Microsoft JhengHei',
  'Noto Serif SC': 'SimSun',
  'Noto Serif CJK SC': 'SimSun',
  'Noto Serif TC': 'PMingLiU',
  'メイリオ': 'Meiryo',
  'Source Han Sans SC': 'Microsoft YaHei',
  'Source Han Sans CN': 'Microsoft YaHei',
  'Source Han Sans TC': 'Microsoft JhengHei',
  'Source Han Sans TW': 'Microsoft JhengHei',
  'Source Han Sans HK': 'Microsoft JhengHei',
  'Source Han Serif SC': 'SimSun',
  'Source Han Serif CN': 'SimSun',
  'Source Han Serif TC': 'PMingLiU',
  'Source Han Serif TW': 'PMingLiU',
  'Source Han Serif HK': 'PMingLiU',
  'Source Han Sans JP': 'Noto Sans JP',
  'Source Han Serif JP': 'Noto Serif JP',
  'WenQuanYi Micro Hei': 'Microsoft YaHei',
  'WenQuanYi Zen Hei': 'Microsoft YaHei',
  'SF Pro': 'Segoe UI',
  'SF Pro Display': 'Segoe UI',
  'SF Pro Text': 'Segoe UI',
  'SF Mono': 'Consolas',
  'Menlo': 'Consolas',
  'Monaco': 'Consolas',
  'Helvetica Neue': 'Arial',
  'Helvetica': 'Arial',
  'Roboto': 'Segoe UI',
  'Ubuntu': 'Segoe UI',
  'Liberation Sans': 'Arial',
  'Liberation Serif': 'Times New Roman',
  'Liberation Mono': 'Consolas',
  'DejaVu Sans': 'Segoe UI',
  'DejaVu Serif': 'Times New Roman',
  'DejaVu Sans Mono': 'Consolas',
};

const GENERIC_FONT_MAP: Readonly<Record<string, string>> = {
  monospace: 'Consolas',
  'sans-serif': 'Segoe UI',
  serif: 'Times New Roman',
};

const SERIF_LATIN_FONTS = new Set([
  'Times New Roman',
  'Georgia',
  'Garamond',
  'Palatino',
  'Palatino Linotype',
  'Book Antiqua',
  'Cambria',
  'SimSun',
  'Liberation Serif',
  'DejaVu Serif',
]);

const CANONICAL_FONT_NAMES = new Map<string, string>();
for (const name of [
  ...EA_FONTS,
  ...SYSTEM_FONTS,
  ...Object.keys(FONT_FALLBACK_WIN),
  ...Object.keys(GENERIC_FONT_MAP),
]) {
  CANONICAL_FONT_NAMES.set(name.toLowerCase(), name);
}

export interface FontFamilyPair {
  readonly latin: string;
  readonly ea: string;
  readonly cs: string;
}

function defaultEaFont(language: string | null | undefined, serif: boolean): string {
  const lang = (language ?? '').toLowerCase();
  if (lang.startsWith('ja')) {
    return serif ? 'Yu Mincho' : 'Yu Gothic';
  }
  if (lang.startsWith('ko')) {
    return 'Malgun Gothic';
  }
  if (lang.includes('tw') || lang.includes('hk') || lang.includes('hant')) {
    return serif ? 'PMingLiU' : 'Microsoft JhengHei';
  }
  return serif ? 'SimSun' : 'Microsoft YaHei';
}

/**
 * Resolves a CSS `font-family` stack into safe DrawingML `latin` + `ea` + `cs` typeface names.
 */
export function resolveFontFamilyPair(
  fontFamilyStr: string | null | undefined,
  language?: string | null,
): FontFamilyPair {
  if (!fontFamilyStr || !fontFamilyStr.trim()) {
    const ea = defaultEaFont(language, false);
    return { latin: 'Segoe UI', ea, cs: 'Segoe UI' };
  }

  const rawFonts = fontFamilyStr
    .split(',')
    .map((f) => f.trim().replace(/^['"]|['"]$/g, ''))
    .filter(Boolean);

  let latinFont: string | null = null;
  let eaFont: string | null = null;

  for (const raw of rawFonts) {
    const canonical = CANONICAL_FONT_NAMES.get(raw.toLowerCase()) ?? raw;
    if (SYSTEM_FONTS.has(canonical)) {
      continue;
    }
    const generic = GENERIC_FONT_MAP[canonical];
    if (generic) {
      if (latinFont === null && eaFont === null) {
        latinFont = generic;
      }
      continue;
    }

    const mapped = FONT_FALLBACK_WIN[canonical] ?? canonical;
    if (EA_FONTS.has(canonical) || EA_FONTS.has(mapped)) {
      eaFont = eaFont ?? mapped;
    } else {
      latinFont = latinFont ?? mapped;
    }
  }

  if (!latinFont && eaFont) {
    latinFont = eaFont;
  }
  if (!latinFont) {
    latinFont = 'Segoe UI';
  }
  if (!eaFont) {
    eaFont = defaultEaFont(language, SERIF_LATIN_FONTS.has(latinFont));
  }

  return { latin: latinFont, ea: eaFont, cs: latinFont };
}

/**
 * Normalizes the primary family name (lowercased) for metric table lookups.
 */
export function primaryFontFamilyKey(fontFamily: string | null | undefined): string {
  return (fontFamily ?? '')
    .split(',')[0]!
    .trim()
    .replace(/^['"]|['"]$/g, '')
    .toLowerCase();
}

export function isBoldFontWeight(fontWeight: string | number | null | undefined): boolean {
  if (typeof fontWeight === 'number') {
    return fontWeight >= 600;
  }
  const s = (fontWeight ?? '').trim().toLowerCase();
  if (s === 'bold' || s === 'bolder' || s === 'semibold') return true;
  const n = Number.parseInt(s, 10);
  return Number.isFinite(n) && n >= 600;
}

export function isItalicFontStyle(fontStyle: string | null | undefined): boolean {
  const s = (fontStyle ?? '').trim().toLowerCase();
  return s === 'italic' || s === 'oblique';
}

/**
 * Returns whether a single Unicode character uses East Asian wide-char layout (`1.0em`).
 */
export function isCjkChar(ch: string): boolean {
  const cp = ch.codePointAt(0);
  if (cp === undefined) return false;
  return (
    (cp >= 0x4e00 && cp <= 0x9fff) || // CJK Unified Ideographs
    (cp >= 0x3400 && cp <= 0x4dbf) || // CJK Extension A
    (cp >= 0xf900 && cp <= 0xfaff) || // CJK Compatibility Ideographs
    (cp >= 0x20000 && cp <= 0x2ebef) || // CJK Extensions B-F
    (cp >= 0x3040 && cp <= 0x309f) || // Hiragana
    (cp >= 0x30a0 && cp <= 0x30ff) || // Katakana
    (cp >= 0xac00 && cp <= 0xd7af) || // Hangul Syllables
    (cp >= 0x1100 && cp <= 0x11ff) || // Hangul Jamo
    (cp >= 0x2e80 && cp <= 0x2fff) || // Radicals / Kangxi
    (cp >= 0x3000 && cp <= 0x303f) || // CJK Symbols & Punctuation
    (cp >= 0x3100 && cp <= 0x312f) || // Bopomofo
    (cp >= 0x31a0 && cp <= 0x31ef) || // Bopomofo Ext / CJK Strokes
    (cp >= 0x3200 && cp <= 0x33ff) || // Enclosed CJK / Compatibility
    (cp >= 0xfe30 && cp <= 0xfe6f) || // CJK Compatibility Forms
    (cp >= 0xff00 && cp <= 0xffef) // Halfwidth & Fullwidth Forms
  );
}

/**
 * Infers DrawingML `a:rPr lang` BCP-47 tag from text content and optional slide language.
 */
export function detectTextLang(text: string, primaryLanguage?: string | null): string {
  for (const ch of text) {
    const cp = ch.codePointAt(0) ?? 0;
    if ((cp >= 0x3040 && cp <= 0x30ff)) return 'ja-JP';
    if (cp >= 0xac00 && cp <= 0xd7af) return 'ko-KR';
    if (isCjkChar(ch)) {
      if (primaryLanguage && primaryLanguage.toLowerCase().startsWith('ja')) return 'ja-JP';
      if (primaryLanguage && (primaryLanguage.includes('TW') || primaryLanguage.includes('HK'))) {
        return 'zh-TW';
      }
      return 'zh-CN';
    }
  }
  return primaryLanguage && !primaryLanguage.toLowerCase().startsWith('zh')
    ? primaryLanguage
    : 'en-US';
}

// ---------------------------------------------------------------------------
// Metrics-v1 Baseline-to-Top Alignment (port of `drawingml/text_baseline.py`)
// ---------------------------------------------------------------------------

function lookupAscentRatio(family: string, fontWeight?: string, fontStyle?: string): Rational {
  const faces = getFontMetricsTable()[primaryFontFamilyKey(family)];
  if (!faces) {
    return makeRational(4n, 5n);
  }
  const bold = isBoldFontWeight(fontWeight);
  const italic = isItalicFontStyle(fontStyle);
  const faceStyle = italic ? (bold ? 'bold-italic' : 'italic') : bold ? 'bold' : 'regular';
  const entry =
    faces[faceStyle] ?? (bold ? faces.bold : undefined) ?? faces.regular;
  if (!entry) {
    return makeRational(4n, 5n);
  }
  const useTypo = (entry.fsSelection & 128) !== 0;
  const ascent = useTypo ? entry.typo[0] : entry.win[0];
  const descent = Math.abs(useTypo ? entry.typo[1] : entry.win[1]);
  const total = ascent + descent;
  if (total <= 0) {
    return makeRational(4n, 5n);
  }
  return makeRational(BigInt(ascent), BigInt(total));
}

export interface BaselineRunSpec {
  readonly text: string;
  readonly fontSizePx?: number;
  readonly fontFamily?: string;
  readonly fontWeight?: string;
  readonly fontStyle?: string;
  readonly isLineBreak?: boolean;
}

export interface BaselineOffsetOptions {
  readonly defaultSizePx: number;
  readonly lineSpacingPx?: number;
  readonly lineSpacingRatio?: number;
  readonly language?: string;
}

/**
 * Exact port of upstream `drawingml_text_baseline_offset`: returns the distance (in SVG px)
 * from the top edge of a zero-inset DrawingML text frame to the first line's baseline.
 */
export function computeRunsBaselineOffsetPx(
  runs: readonly BaselineRunSpec[],
  defaultFonts: FontFamilyPair,
  options: BaselineOffsetOptions,
): number {
  let ascent = makeRational(0n, 1n);
  let descent = makeRational(0n, 1n);
  let largestSize = makeRational(0n, 1n);

  for (const run of runs) {
    if (run.isLineBreak) break;
    if (!run.text) continue;
    const hpt = fontPxToHundredthsPt(run.fontSizePx ?? options.defaultSizePx);
    const size = makeRational(BigInt(hpt), 100n);
    const fonts = run.fontFamily
      ? resolveFontFamilyPair(run.fontFamily, options.language)
      : defaultFonts;

    const families = new Set<string>();
    for (const ch of run.text) {
      families.add(isCjkChar(ch) ? fonts.ea : fonts.latin);
    }

    for (const family of families) {
      const ratio = lookupAscentRatio(family, run.fontWeight, run.fontStyle);
      const oneMinusRatio = rSub(makeRational(1n, 1n), ratio);
      ascent = rMax(ascent, rMul(size, ratio));
      descent = rMax(descent, rMul(size, oneMinusRatio));
    }
    largestSize = rMax(largestSize, size);
  }

  if (largestSize.num === 0n) {
    return 0;
  }

  const naturalHeight = rMul(makeRational(6n, 5n), largestSize);
  let baseline = rDiv(rMul(naturalHeight, ascent), rAdd(ascent, descent));

  const lineSpacingRatio = options.lineSpacingRatio ?? 1.0;
  if (options.lineSpacingPx !== undefined || lineSpacingRatio !== 1.0) {
    let spacing = rMul(naturalHeight, rationalFromDecimal(lineSpacingRatio));
    if (options.lineSpacingPx !== undefined) {
      const hptSpacing = BigInt(Math.round(options.lineSpacingPx * 75));
      spacing = makeRational(wholePoints(makeRational(hptSpacing, 100n)), 1n);
    }
    const minBaseline = rMul(makeRational(3n, 4n), spacing);
    if (rCmp(spacing, naturalHeight) <= 0) {
      const candidate = rSub(spacing, rSub(naturalHeight, baseline));
      baseline = rMax(minBaseline, candidate);
    } else {
      baseline = minBaseline;
    }
  }

  const roundedPt = wholePoints(baseline);
  return rToNumber(rMul(makeRational(roundedPt, 1n), makeRational(4n, 3n)));
}

export interface ComputeBaselineTopOptions {
  readonly fontWeight?: string;
  readonly fontStyle?: string;
  readonly text?: string;
  readonly lineSpacingPx?: number;
  readonly lineSpacingRatio?: number;
  readonly language?: string;
}

/**
 * Computes the DrawingML text-frame top Y coordinate (in SVG px) from an SVG text baseline Y
 * using bundled metrics-v1 font metrics.
 */
export function computeBaselineTopPx(
  baselineY: number,
  fontSizePx: number,
  fontFamily?: string,
  options?: ComputeBaselineTopOptions,
): number {
  const fonts = resolveFontFamilyPair(fontFamily, options?.language);
  const sampleText = options?.text && options.text.length > 0 ? options.text : 'Ag';
  const offset = computeRunsBaselineOffsetPx(
    [
      {
        text: sampleText,
        fontSizePx,
        ...(fontFamily !== undefined ? { fontFamily } : {}),
        ...(options?.fontWeight !== undefined ? { fontWeight: options.fontWeight } : {}),
        ...(options?.fontStyle !== undefined ? { fontStyle: options.fontStyle } : {}),
      },
    ],
    fonts,
    {
      defaultSizePx: fontSizePx,
      ...(options?.lineSpacingPx !== undefined ? { lineSpacingPx: options.lineSpacingPx } : {}),
      ...(options?.lineSpacingRatio !== undefined
        ? { lineSpacingRatio: options.lineSpacingRatio }
        : {}),
      ...(options?.language !== undefined ? { language: options.language } : {}),
    },
  );
  return baselineY - offset;
}

// ---------------------------------------------------------------------------
// Text Width Estimation (`font_advances.json` + CJK `1.0em` wide-char model)
// ---------------------------------------------------------------------------

const CJK_CONTEXT_QUOTES = new Set(['\u201c', '\u201d', '\u2018', '\u2019']);

function lookupFontAdvances(
  fontFamily: string | undefined,
  fontWeight?: string,
  fontStyle?: string,
): Readonly<Record<string, number>> | null {
  const pair = resolveFontFamilyPair(fontFamily);
  const familyKey = primaryFontFamilyKey(pair.latin);
  const table = getFontAdvancesTable();
  const faces = table[familyKey] ?? table[primaryFontFamilyKey(fontFamily)];
  if (!faces) return null;

  const bold = isBoldFontWeight(fontWeight);
  const italic = isItalicFontStyle(fontStyle);
  const styleKey = italic ? (bold ? 'bold-italic' : 'italic') : bold ? 'bold' : 'regular';
  const entry = faces[styleKey] ?? (bold ? faces.bold : undefined) ?? faces.regular;
  return entry ? entry.advances : null;
}

function fallbackCharAdvanceEm(ch: string, bold: boolean): number {
  if (ch === ' ' || ch === '\t') return 0.28;
  if (/[ilI1.,;:!|'"`()[\]{}]/.test(ch)) return 0.30;
  if (/[mwMW@%]/.test(ch)) return bold ? 0.90 : 0.84;
  if (/[A-Z]/.test(ch)) return bold ? 0.72 : 0.67;
  if (/[0-9]/.test(ch)) return bold ? 0.58 : 0.56;
  return bold ? 0.58 : 0.55;
}

export interface EstimateTextWidthOptions {
  readonly fontWeight?: string;
  readonly fontStyle?: string;
}

/**
 * Estimates rendered text width in SVG px using `font_advances.json` glyph advances for Latin
 * characters, `1.0em` wide-char advance for CJK ideographs/kana/hangul/fullwidth glyphs, and
 * optional `letterSpacingPx` tracking between characters.
 */
export function estimateTextWidthPx(
  text: string,
  fontSizePx: number,
  fontFamily?: string,
  letterSpacingPx = 0,
  options?: EstimateTextWidthOptions,
): number {
  if (!text || fontSizePx <= 0) return 0;

  const chars = [...text];
  const advances = lookupFontAdvances(fontFamily, options?.fontWeight, options?.fontStyle);
  const bold = isBoldFontWeight(options?.fontWeight);
  const cjkFlags = chars.map((ch) => isCjkChar(ch));

  let totalEm = 0;
  for (let i = 0; i < chars.length; i += 1) {
    const ch = chars[i]!;
    const isCjk = cjkFlags[i]!;
    const prevCjk = i > 0 && cjkFlags[i - 1]!;
    const nextCjk = i + 1 < chars.length && cjkFlags[i + 1]!;

    if (isCjk || (CJK_CONTEXT_QUOTES.has(ch) && (prevCjk || nextCjk))) {
      totalEm += 1.0;
      continue;
    }

    const mapped = advances?.[ch];
    if (mapped !== undefined) {
      totalEm += mapped;
    } else {
      totalEm += fallbackCharAdvanceEm(ch, bold);
    }
  }

  const tracking =
    letterSpacingPx !== 0 && chars.length > 1 ? letterSpacingPx * (chars.length - 1) : 0;
  return Math.max(0, totalEm * fontSizePx + tracking);
}
