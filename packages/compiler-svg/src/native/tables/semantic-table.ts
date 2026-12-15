import {
  escapeXmlAttr,
  escapeXmlText,
  fontPxToHundredthsPt,
  normalizeHex6,
  pxToEmu,
  type CompiledNativeObjectResult,
  type NativeIdAllocator,
} from '../types.js';

const TABLE_GRAPHIC_DATA_URI = 'http://schemas.openxmlformats.org/drawingml/2006/table';
const DEFAULT_TABLE_STYLE_ID = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
const DEFAULT_MARGINS_EMU = {
  left: 91_440,
  right: 91_440,
  top: 45_720,
  bottom: 45_720,
} as const;
const MAX_OOXML_LINE_WIDTH_EMU = 20_116_800;
const TEXT_LINE_HEIGHT_FACTOR = 1.4;

type BorderSide = 'left' | 'right' | 'top' | 'bottom' | 'diagonal_down' | 'diagonal_up';

const BORDER_SIDE_ORDER: readonly BorderSide[] = [
  'left',
  'right',
  'top',
  'bottom',
  'diagonal_down',
  'diagonal_up',
];

const BORDER_SIDE_TAG: Readonly<Record<BorderSide, string>> = {
  left: 'lnL',
  right: 'lnR',
  top: 'lnT',
  bottom: 'lnB',
  diagonal_down: 'lnTlToBr',
  diagonal_up: 'lnBlToTr',
};

interface ResolvedBorderSpec {
  readonly style: 'none' | 'solid' | 'dashed' | 'dotted';
  readonly colorHex?: string;
  readonly widthPx?: number;
}

interface ResolvedRun {
  readonly text: string;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?: boolean;
  readonly strike?: boolean;
  readonly colorHex?: string;
  readonly fontSizeHpt?: number;
  readonly fontFamily?: string;
  readonly lang?: string;
  readonly altLang?: string;
  readonly baseline?: number;
}

interface ResolvedParagraph {
  readonly align?: 'l' | 'ctr' | 'r' | 'just';
  readonly lineSpacingPercent?: number;
  readonly runs: readonly ResolvedRun[];
}

interface MergeRegion {
  readonly row: number;
  readonly col: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}

type CellRecord = Record<string, unknown>;

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

function asFiniteNumber(value: unknown): number | undefined {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return value;
  }
  if (typeof value === 'string' && value.trim() !== '') {
    const parsed = Number(value);
    if (Number.isFinite(parsed)) {
      return parsed;
    }
  }
  return undefined;
}

function asPositiveInt(value: unknown): number | undefined {
  const num = asFiniteNumber(value);
  if (num === undefined) return undefined;
  const rounded = Math.trunc(num);
  return rounded >= 1 && rounded === num ? rounded : undefined;
}

function asOptionalBoolean(value: unknown): boolean | undefined {
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number') return value !== 0;
  if (typeof value === 'string') {
    const low = value.trim().toLowerCase();
    if (low === 'true' || low === '1' || low === 'yes') return true;
    if (low === 'false' || low === '0' || low === 'no') return false;
  }
  return undefined;
}

function normalizeAlign(raw: unknown, fallback: 'l' | 'ctr' | 'r' | 'just'): 'l' | 'ctr' | 'r' | 'just' {
  if (typeof raw !== 'string') return fallback;
  switch (raw.trim().toLowerCase()) {
    case 'l':
    case 'left':
    case 'start':
      return 'l';
    case 'ctr':
    case 'center':
    case 'middle':
      return 'ctr';
    case 'r':
    case 'right':
    case 'end':
      return 'r';
    case 'just':
    case 'justify':
      return 'just';
    default:
      return fallback;
  }
}

function normalizeValign(raw: unknown, fallback: 't' | 'ctr' | 'b' = 'ctr'): 't' | 'ctr' | 'b' {
  if (typeof raw !== 'string') return fallback;
  switch (raw.trim().toLowerCase()) {
    case 't':
    case 'top':
      return 't';
    case 'ctr':
    case 'middle':
    case 'center':
      return 'ctr';
    case 'b':
    case 'bottom':
      return 'b';
    default:
      return fallback;
  }
}

function hasCjkCharacters(text: string): boolean {
  return /[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F]/.test(text);
}

function hasRtlCharacters(text: string): boolean {
  return /[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFC]/.test(text);
}

function resolveLanguage(text: string, explicitLang?: string): string {
  if (explicitLang && explicitLang.trim()) {
    return explicitLang.trim();
  }
  return hasCjkCharacters(text) ? 'zh-CN' : 'en-US';
}

function parseColorOrNone(raw: unknown): string | null | undefined {
  if (raw === undefined) return undefined;
  if (raw === null) return null;
  if (typeof raw !== 'string') return undefined;
  const trimmed = raw.trim();
  if (!trimmed) return undefined;
  const lower = trimmed.toLowerCase();
  if (lower === 'none' || lower === 'transparent') {
    return null;
  }
  return normalizeHex6(trimmed);
}

function clampLineWidthEmu(widthPx: number): number {
  const emu = Math.round(Math.max(0, widthPx) * 9525);
  return Math.min(MAX_OOXML_LINE_WIDTH_EMU, Math.max(1, emu));
}

function distributeWeightedEmu(
  totalEmu: number,
  count: number,
  rawWeights: unknown,
): number[] {
  const safeCount = Math.max(1, count);
  const safeTotal = Math.max(safeCount, Math.round(totalEmu));

  let weights: number[];
  if (Array.isArray(rawWeights) && rawWeights.length === safeCount) {
    const parsed = rawWeights.map((w) => {
      const n = asFiniteNumber(w);
      return n !== undefined && n >= 0 ? n : 0;
    });
    const sum = parsed.reduce((acc, v) => acc + v, 0);
    weights = sum > 0 ? parsed : Array.from({ length: safeCount }, () => 1);
  } else {
    weights = Array.from({ length: safeCount }, () => 1);
  }

  const weightSum = weights.reduce((acc, v) => acc + v, 0);
  const distributable = safeTotal - safeCount;
  const exactExtras = weights.map((w) => (distributable * w) / weightSum);
  const floorExtras = exactExtras.map((v) => Math.floor(v));
  let remainder = distributable - floorExtras.reduce((acc, v) => acc + v, 0);

  const order = exactExtras
    .map((v, idx) => ({ idx, frac: v - floorExtras[idx]! }))
    .sort((a, b) => b.frac - a.frac || a.idx - b.idx);

  for (let i = 0; i < remainder && i < order.length; i += 1) {
    floorExtras[order[i]!.idx]! += 1;
  }

  return floorExtras.map((v) => v + 1);
}

function mergeStyleLayers(...layers: Array<Record<string, unknown> | undefined>): Record<string, unknown> {
  const result: Record<string, unknown> = {};
  for (const layer of layers) {
    if (!layer) continue;
    for (const [k, v] of Object.entries(layer)) {
      if (k === 'padding' && isPlainObject(v) && isPlainObject(result.padding)) {
        result.padding = { ...result.padding, ...v };
      } else {
        result[k] = v;
      }
    }
  }
  return result;
}

function toCellRecord(raw: unknown): CellRecord {
  if (isPlainObject(raw)) {
    return raw;
  }
  if (raw === null || raw === undefined) {
    return { text: '' };
  }
  return { text: String(raw) };
}

function getCellSpans(cell: CellRecord): { rowSpan: number; colSpan: number } {
  const colSpan =
    asPositiveInt(cell.col_span) ??
    asPositiveInt(cell.colSpan) ??
    asPositiveInt(cell.gridSpan) ??
    asPositiveInt(cell.grid_span) ??
    1;
  const rowSpan =
    asPositiveInt(cell.row_span) ??
    asPositiveInt(cell.rowSpan) ??
    1;
  return { rowSpan, colSpan };
}

function isMergePlaceholder(raw: unknown): boolean {
  if (raw === '' || raw === null || raw === undefined) return true;
  if (!isPlainObject(raw)) return false;
  if (raw.merge_continuation === true) return true;
  const text = raw.text;
  const hasText = typeof text === 'string' && text.trim().length > 0;
  const hasRuns = Array.isArray(raw.runs) && raw.runs.length > 0;
  const hasParagraphs = Array.isArray(raw.paragraphs) && raw.paragraphs.length > 0;
  const hasSpan = getCellSpans(raw).colSpan > 1 || getCellSpans(raw).rowSpan > 1;
  return !hasText && !hasRuns && !hasParagraphs && !hasSpan;
}

function expandTableGrid(
  rawRows: readonly (readonly unknown[])[],
  hintedColCount: number | undefined,
): {
  readonly grid: CellRecord[][];
  readonly colCount: number;
  readonly mergeLayout: Map<string, MergeRegion>;
} {
  const rowCount = rawRows.length;
  // Estimate column count across rows (supporting both full-grid and sparse HTML-style rows)
  let colCount = hintedColCount ?? 0;
  for (const rawRow of rawRows) {
    colCount = Math.max(colCount, rawRow.length);
    let effectiveCols = 0;
    for (let i = 0; i < rawRow.length; i += 1) {
      const rec = toCellRecord(rawRow[i]);
      const { colSpan } = getCellSpans(rec);
      effectiveCols += colSpan;
      if (colSpan > 1) {
        // If subsequent slots are empty/continuation placeholders, this row is full-grid
        let skip = 0;
        while (skip < colSpan - 1 && i + 1 + skip < rawRow.length && isMergePlaceholder(rawRow[i + 1 + skip])) {
          skip += 1;
        }
        i += skip;
      }
    }
    colCount = Math.max(colCount, effectiveCols);
  }
  colCount = Math.max(1, colCount);

  const grid: Array<Array<CellRecord | undefined>> = Array.from({ length: rowCount }, () =>
    Array.from({ length: colCount }, () => undefined),
  );
  const mergeLayout = new Map<string, MergeRegion>();
  const keyOf = (r: number, c: number): string => `${r},${c}`;

  for (let r = 0; r < rowCount; r += 1) {
    const rawRow = rawRows[r] ?? [];
    const occupiedFromAbove = new Set<number>();
    for (let c = 0; c < colCount; c += 1) {
      if (mergeLayout.has(keyOf(r, c))) {
        occupiedFromAbove.add(c);
      }
    }

    // Decide whether this row is written in sparse HTML style (covered slots omitted)
    // or full-grid style (one array slot per column, including covered cells).
    const hasExplicitContinuation = rawRow.some(
      (cell) => isPlainObject(cell) && cell.merge_continuation === true,
    );
    const rawSpanSum = rawRow.reduce<number>(
      (acc, cell) => acc + getCellSpans(toCellRecord(cell)).colSpan,
      0,
    );
    const isSparseRow =
      !hasExplicitContinuation &&
      rawRow.length < colCount &&
      occupiedFromAbove.size + rawSpanSum <= colCount &&
      (occupiedFromAbove.size > 0 || rawSpanSum > rawRow.length);

    if (isSparseRow) {
      let colCursor = 0;
      for (const rawCell of rawRow) {
        while (colCursor < colCount && mergeLayout.has(keyOf(r, colCursor))) {
          colCursor += 1;
        }
        if (colCursor >= colCount) break;
        const rec = toCellRecord(rawCell);
        grid[r]![colCursor] = rec;
        const { rowSpan, colSpan } = getCellSpans(rec);
        const clampedRowSpan = Math.min(rowSpan, rowCount - r);
        const clampedColSpan = Math.min(colSpan, colCount - colCursor);
        if (clampedRowSpan > 1 || clampedColSpan > 1) {
          const region: MergeRegion = {
            row: r,
            col: colCursor,
            rowSpan: clampedRowSpan,
            colSpan: clampedColSpan,
          };
          for (let rr = r; rr < r + clampedRowSpan; rr += 1) {
            for (let cc = colCursor; cc < colCursor + clampedColSpan; cc += 1) {
              if (!mergeLayout.has(keyOf(rr, cc))) {
                mergeLayout.set(keyOf(rr, cc), region);
              }
            }
          }
        }
        colCursor += clampedColSpan;
      }
    } else {
      for (let c = 0; c < Math.min(rawRow.length, colCount); c += 1) {
        const rec = toCellRecord(rawRow[c]);
        grid[r]![c] = rec;
        if (mergeLayout.has(keyOf(r, c))) {
          // Covered continuation slot — do not start a conflicting merge here.
          continue;
        }
        const { rowSpan, colSpan } = getCellSpans(rec);
        const clampedRowSpan = Math.min(rowSpan, rowCount - r);
        const clampedColSpan = Math.min(colSpan, colCount - c);
        if (clampedRowSpan > 1 || clampedColSpan > 1) {
          const region: MergeRegion = {
            row: r,
            col: c,
            rowSpan: clampedRowSpan,
            colSpan: clampedColSpan,
          };
          for (let rr = r; rr < r + clampedRowSpan; rr += 1) {
            for (let cc = c; cc < c + clampedColSpan; cc += 1) {
              if (!mergeLayout.has(keyOf(rr, cc))) {
                mergeLayout.set(keyOf(rr, cc), region);
              }
            }
          }
        }
      }
    }
  }

  const normalizedGrid: CellRecord[][] = grid.map((row) =>
    row.map((cell) => cell ?? { text: '' }),
  );
  return { grid: normalizedGrid, colCount, mergeLayout };
}

function buildMergeAttrs(region: MergeRegion | undefined, rowIdx: number, colIdx: number): string {
  if (!region) return '';
  const attrs: string[] = [];
  if (rowIdx === region.row && region.rowSpan > 1) {
    attrs.push(`rowSpan="${region.rowSpan}"`);
  }
  if (colIdx === region.col && region.colSpan > 1) {
    attrs.push(`gridSpan="${region.colSpan}"`);
  }
  if (colIdx > region.col) {
    attrs.push('hMerge="1"');
  }
  if (rowIdx > region.row) {
    attrs.push('vMerge="1"');
  }
  return attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
}

function parseBorderOverride(raw: unknown, fallbackColorHex: string, fallbackWidthPx: number): ResolvedBorderSpec {
  if (raw === null || raw === false) {
    return { style: 'none' };
  }
  if (typeof raw === 'string') {
    const low = raw.trim().toLowerCase();
    if (low === 'none' || low === 'transparent') {
      return { style: 'none' };
    }
    return {
      style: 'solid',
      colorHex: normalizeHex6(raw, fallbackColorHex),
      widthPx: fallbackWidthPx > 0 ? fallbackWidthPx : 1,
    };
  }
  if (isPlainObject(raw)) {
    const rawStyle = typeof raw.style === 'string' ? raw.style.trim().toLowerCase() : 'solid';
    if (rawStyle === 'none' || rawStyle === 'hidden') {
      return { style: 'none' };
    }
    const width = asFiniteNumber(raw.width) ?? (fallbackWidthPx > 0 ? fallbackWidthPx : 1);
    if (width <= 0) {
      return { style: 'none' };
    }
    const colorHex = parseColorOrNone(raw.color) ?? fallbackColorHex;
    const mappedStyle =
      rawStyle === 'dashed' || rawStyle === 'dash'
        ? 'dashed'
        : rawStyle === 'dotted' || rawStyle === 'dot'
          ? 'dotted'
          : 'solid';
    return { style: mappedStyle, colorHex, widthPx: width };
  }
  return { style: 'none' };
}

function buildCellBordersXml(cell: CellRecord, style: Record<string, unknown>): string {
  const defaultBorderColor = parseColorOrNone(cell.border_color ?? style.border_color) ?? 'D9DEE7';
  const rawBorderWidth = cell.border_width ?? style.border_width;
  const hasAnyBorderSetting =
    rawBorderWidth !== undefined ||
    cell.border_color !== undefined ||
    style.border_color !== undefined;
  const defaultBorderWidth =
    rawBorderWidth !== undefined
      ? Math.max(0, asFiniteNumber(rawBorderWidth) ?? 0)
      : hasAnyBorderSetting
        ? 1
        : 0;

  const legacySpec: ResolvedBorderSpec =
    defaultBorderWidth > 0
      ? { style: 'solid', colorHex: defaultBorderColor, widthPx: defaultBorderWidth }
      : { style: 'none' };

  const overrides = isPlainObject(cell.borders) ? cell.borders : {};
  const parts: string[] = [];

  for (const side of BORDER_SIDE_ORDER) {
    const hasOverride = side in overrides;
    if (!hasOverride && (side === 'diagonal_down' || side === 'diagonal_up')) {
      continue;
    }
    const spec = hasOverride
      ? parseBorderOverride(overrides[side], defaultBorderColor, defaultBorderWidth)
      : legacySpec;
    const tag = BORDER_SIDE_TAG[side];
    if (spec.style === 'none' || !spec.widthPx || spec.widthPx <= 0) {
      parts.push(`<a:${tag}><a:noFill/></a:${tag}>`);
      continue;
    }
    const widthEmu = clampLineWidthEmu(spec.widthPx);
    const dashVal = spec.style === 'dashed' ? 'dash' : spec.style === 'dotted' ? 'sysDot' : 'solid';
    parts.push(
      `<a:${tag} w="${widthEmu}">` +
        `<a:solidFill><a:srgbClr val="${spec.colorHex ?? defaultBorderColor}"/></a:solidFill>` +
        `<a:prstDash val="${dashVal}"/>` +
        `</a:${tag}>`,
    );
  }

  return parts.join('');
}

function resolvePaddingSideEmu(
  cell: CellRecord,
  style: Record<string, unknown>,
  side: 'left' | 'right' | 'top' | 'bottom',
): number {
  const directKey = `padding_${side}`;
  const extract = (src: Record<string, unknown>): number | undefined => {
    const direct = asFiniteNumber(src[directKey]);
    if (direct !== undefined) return direct;
    const pad = src.padding;
    if (isPlainObject(pad)) {
      return asFiniteNumber(pad[side]);
    }
    return asFiniteNumber(pad);
  };

  const px = extract(cell) ?? extract(style);
  if (px === undefined) {
    return DEFAULT_MARGINS_EMU[side];
  }
  return Math.max(0, pxToEmu(px));
}

function estimateTextHeightEmu(paragraphsXml: string): number {
  const sizes: number[] = [];
  for (const m of paragraphsXml.matchAll(/ sz="(\d+)"/g)) {
    sizes.push(Number(m[1]));
  }
  if (sizes.length === 0) return 0;
  const maxHpt = Math.max(...sizes);
  const paragraphCount = Math.max(1, (paragraphsXml.match(/<a:p>/g) ?? []).length);
  const linePx = (maxHpt / 100 / 0.75) * TEXT_LINE_HEIGHT_FACTOR;
  return pxToEmu(linePx * paragraphCount);
}

function buildPaddingAttrs(
  cell: CellRecord,
  style: Record<string, unknown>,
  availableHeightEmu: number | undefined,
  paragraphsXml: string | undefined,
): string {
  const marL = resolvePaddingSideEmu(cell, style, 'left');
  const marR = resolvePaddingSideEmu(cell, style, 'right');
  let marT = resolvePaddingSideEmu(cell, style, 'top');
  let marB = resolvePaddingSideEmu(cell, style, 'bottom');

  if (availableHeightEmu !== undefined && paragraphsXml !== undefined) {
    const textHeight = estimateTextHeightEmu(paragraphsXml);
    const room = availableHeightEmu - textHeight;
    if (marT + marB > room) {
      if (room > 0 && marT + marB > 0) {
        const scale = room / (marT + marB);
        marT = Math.floor(marT * scale);
        marB = Math.floor(marB * scale);
      } else {
        marT = 0;
        marB = 0;
      }
    }
  }

  return ` marL="${marL}" marR="${marR}" marT="${marT}" marB="${marB}"`;
}

function buildFontFaceXml(fontFamily: string | undefined): string {
  if (!fontFamily || !fontFamily.trim()) return '';
  const face = escapeXmlAttr(fontFamily.split(',')[0]!.replace(/["']/g, '').trim());
  if (!face) return '';
  return `<a:latin typeface="${face}"/><a:ea typeface="${face}"/><a:cs typeface="${face}"/>`;
}

function renderRunXml(
  run: ResolvedRun,
  fallbackStyle: {
    readonly colorHex: string;
    readonly bold: boolean;
    readonly italic: boolean;
    readonly fontSizeHpt: number;
    readonly fontFamily?: string;
    readonly lang?: string;
  },
): string {
  const colorHex = run.colorHex ?? fallbackStyle.colorHex;
  const bold = run.bold ?? fallbackStyle.bold;
  const italic = run.italic ?? fallbackStyle.italic;
  const fontSizeHpt = run.fontSizeHpt ?? fallbackStyle.fontSizeHpt;
  const fontFamily = run.fontFamily ?? fallbackStyle.fontFamily;
  const lang = resolveLanguage(run.text, run.lang ?? fallbackStyle.lang);

  const attrs: string[] = [`lang="${escapeXmlAttr(lang)}"`, `sz="${fontSizeHpt}"`];
  if (run.altLang) attrs.push(`altLang="${escapeXmlAttr(run.altLang)}"`);
  if (bold) attrs.push('b="1"');
  if (italic) attrs.push('i="1"');
  if (run.underline !== undefined) attrs.push(`u="${run.underline ? 'sng' : 'none'}"`);
  if (run.strike !== undefined) attrs.push(`strike="${run.strike ? 'sngStrike' : 'noStrike'}"`);
  if (run.baseline !== undefined) attrs.push(`baseline="${Math.round(run.baseline * 1000)}"`);

  const fillXml = `<a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill>`;
  const fontXml = buildFontFaceXml(fontFamily);
  const rtlXml = hasRtlCharacters(run.text) ? '<a:rtl val="1"/>' : '';
  const spaceAttr = run.text !== run.text.trim() || run.text.includes('  ') ? ' xml:space="preserve"' : '';

  return (
    `<a:r><a:rPr ${attrs.join(' ')}>${fillXml}${fontXml}${rtlXml}</a:rPr>` +
    `<a:t${spaceAttr}>${escapeXmlText(run.text)}</a:t></a:r>`
  );
}

function parseSingleRun(raw: unknown, runDefaults: Record<string, unknown>): ResolvedRun {
  if (typeof raw === 'string' || typeof raw === 'number') {
    return { text: String(raw) };
  }
  const merged = isPlainObject(raw) ? mergeStyleLayers(runDefaults, raw) : runDefaults;
  const text = merged.text === undefined || merged.text === null ? '' : String(merged.text);
  const fontSizePx = asFiniteNumber(merged.font_size ?? merged.fontSize);
  const color = parseColorOrNone(merged.color);
  return {
    text,
    bold: asOptionalBoolean(merged.bold),
    italic: asOptionalBoolean(merged.italic),
    underline: asOptionalBoolean(merged.underline),
    strike: asOptionalBoolean(merged.strike),
    colorHex: color ?? undefined,
    fontSizeHpt: fontSizePx !== undefined && fontSizePx > 0 ? fontPxToHundredthsPt(fontSizePx) : undefined,
    fontFamily: typeof (merged.font_family ?? merged.fontFamily) === 'string'
      ? String(merged.font_family ?? merged.fontFamily)
      : undefined,
    lang: typeof merged.lang === 'string' ? merged.lang : undefined,
    altLang: typeof merged.alt_lang === 'string' ? merged.alt_lang : undefined,
    baseline: asFiniteNumber(merged.baseline_percent ?? merged.baseline),
  };
}

function extractCellParagraphs(
  cell: CellRecord,
  cellAlign: 'l' | 'ctr' | 'r' | 'just',
  paragraphDefaults: Record<string, unknown>,
  runDefaults: Record<string, unknown>,
): ResolvedParagraph[] {
  if (Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0) {
    return cell.paragraphs.map((rawPara) => {
      if (typeof rawPara === 'string') {
        return { align: cellAlign, runs: [{ text: rawPara }] };
      }
      const pObj = isPlainObject(rawPara) ? mergeStyleLayers(paragraphDefaults, rawPara) : paragraphDefaults;
      const pAlign = normalizeAlign(pObj.align, cellAlign);
      const lineSpacingPercent = asFiniteNumber(pObj.line_spacing_percent ?? pObj.lineSpacingPercent);
      if (Array.isArray(pObj.runs) && pObj.runs.length > 0) {
        return {
          align: pAlign,
          lineSpacingPercent,
          runs: pObj.runs.map((r) => parseSingleRun(r, runDefaults)),
        };
      }
      const text = pObj.text === undefined || pObj.text === null ? '' : String(pObj.text);
      return {
        align: pAlign,
        lineSpacingPercent,
        runs: [{ text }],
      };
    });
  }

  if (Array.isArray(cell.runs) && cell.runs.length > 0) {
    return [
      {
        align: cellAlign,
        runs: cell.runs.map((r) => parseSingleRun(r, runDefaults)),
      },
    ];
  }

  const rawText = cell.text === undefined || cell.text === null ? '' : String(cell.text);
  const lines = rawText.replace(/\r\n/g, '\n').split('\n');
  return lines.map((line) => ({
    align: cellAlign,
    runs: [{ text: line }],
  }));
}

function buildCellFillXml(fillHex: string | null, fillOpacity: number | undefined): string {
  if (fillHex === null) {
    return '<a:noFill/>';
  }
  const alphaXml =
    fillOpacity !== undefined && fillOpacity >= 0 && fillOpacity < 1
      ? `<a:alpha val="${Math.round(fillOpacity * 100_000)}"/>`
      : '';
  return `<a:solidFill><a:srgbClr val="${fillHex}">${alphaXml}</a:srgbClr></a:solidFill>`;
}

/**
 * Compiles a `ppt-master.semantic-table.v2` JSON payload into an ECMA-376 native
 * `<p:graphicFrame><a:tbl>...</a:tbl></p:graphicFrame>` fragment with full support
 * for column/row weights, merged cells (`gridSpan`, `rowSpan`, `hMerge`, `vMerge`),
 * rich text runs, banding, cell padding, alignment, and per-edge borders.
 */
export function compileSemanticTableToDrawingMl(
  payload: Record<string, unknown>,
  boundsPx: { x: number; y: number; width: number; height: number },
  allocator: NativeIdAllocator,
): CompiledNativeObjectResult {
  const style = isPlainObject(payload.style) ? payload.style : {};
  const defaults = isPlainObject(payload.defaults) ? payload.defaults : {};
  const cellDefaults = isPlainObject(defaults.cell) ? defaults.cell : {};
  const paragraphDefaults = isPlainObject(defaults.paragraph) ? defaults.paragraph : {};
  const runDefaults = isPlainObject(defaults.run) ? defaults.run : {};
  const namedCellStyles = isPlainObject(payload.cell_styles) ? payload.cell_styles : {};

  const rawColumns = Array.isArray(payload.columns) ? payload.columns : [];
  const rawBodyRows = Array.isArray(payload.rows) ? payload.rows : [];
  const combinedRawRows: Array<readonly unknown[]> = [];
  if (rawColumns.length > 0) {
    combinedRawRows.push(rawColumns);
  }
  for (const row of rawBodyRows) {
    if (Array.isArray(row)) {
      combinedRawRows.push(row);
    }
  }
  if (combinedRawRows.length === 0) {
    combinedRawRows.push(['']);
  }

  const hintedColCount = Array.isArray(payload.column_widths) && payload.column_widths.length > 0
    ? payload.column_widths.length
    : undefined;
  const { grid, colCount, mergeLayout } = expandTableGrid(combinedRawRows, hintedColCount);

  const explicitHeaderRows = asFiniteNumber(payload.header_rows);
  const headerRows =
    explicitHeaderRows !== undefined
      ? Math.max(0, Math.min(grid.length, Math.trunc(explicitHeaderRows)))
      : rawColumns.length > 0
        ? 1
        : 0;

  const frameX = Number.isFinite(boundsPx.x) ? boundsPx.x : asFiniteNumber(payload.x) ?? 0;
  const frameY = Number.isFinite(boundsPx.y) ? boundsPx.y : asFiniteNumber(payload.y) ?? 0;
  const frameW =
    Number.isFinite(boundsPx.width) && boundsPx.width > 0
      ? boundsPx.width
      : Math.max(1, asFiniteNumber(payload.width) ?? 400);
  const frameH =
    Number.isFinite(boundsPx.height) && boundsPx.height > 0
      ? boundsPx.height
      : Math.max(1, asFiniteNumber(payload.height) ?? 200);

  const offX = pxToEmu(frameX);
  const offY = pxToEmu(frameY);
  const extCx = Math.max(colCount, pxToEmu(frameW));
  const extCy = Math.max(grid.length, pxToEmu(frameH));

  const gridWidthsEmu = distributeWeightedEmu(extCx, colCount, payload.column_widths);
  const rowHeightsEmu = distributeWeightedEmu(extCy, grid.length, payload.row_heights);

  const fontFamily =
    typeof (style.font_family ?? style.fontFamily) === 'string'
      ? String(style.font_family ?? style.fontFamily)
      : 'Arial';
  const bodyFontSizePx = asFiniteNumber(style.font_size ?? style.fontSize) ?? 16;
  const headerFontSizePx =
    asFiniteNumber(style.header_font_size ?? style.headerFontSize) ?? bodyFontSizePx;
  const bodyFontSizeHpt = fontPxToHundredthsPt(bodyFontSizePx);
  const headerFontSizeHpt = fontPxToHundredthsPt(headerFontSizePx);

  const bodyTextHex = parseColorOrNone(style.body_text ?? style.bodyText) ?? '1F2937';
  const headerTextHex = parseColorOrNone(style.header_text ?? style.headerText) ?? bodyTextHex;
  const headerFillHex = parseColorOrNone(style.header_fill ?? style.headerFill) ?? null;
  const bodyFillHex = parseColorOrNone(style.body_fill ?? style.bodyFill) ?? null;
  const bandFillHex = parseColorOrNone(style.band_fill ?? style.bandFill) ?? null;
  const bandRowsEnabled = asOptionalBoolean(style.band_row ?? style.bandRow) ?? true;
  const tableLang = typeof style.lang === 'string' ? style.lang : undefined;

  const gridXml = gridWidthsEmu.map((w) => `<a:gridCol w="${w}"/>`).join('');
  const rowsXml: string[] = [];

  for (let r = 0; r < grid.length; r += 1) {
    const isHeader = r < headerRows;
    const bodyRowIdx = r - headerRows;
    const rowCells = grid[r]!;
    const cellsXml: string[] = [];

    for (let c = 0; c < colCount; c += 1) {
      const rawCell = rowCells[c] ?? { text: '' };
      const namedStyle =
        typeof rawCell.cell_style === 'string' && isPlainObject(namedCellStyles[rawCell.cell_style])
          ? (namedCellStyles[rawCell.cell_style] as Record<string, unknown>)
          : undefined;
      const cell = mergeStyleLayers(cellDefaults, namedStyle, rawCell);

      const region = mergeLayout.get(`${r},${c}`);
      const mergeAttrs = buildMergeAttrs(region, r, c);
      const isCoveredSlave = region !== undefined && (r !== region.row || c !== region.col);

      // Resolve cell fill
      let cellFillHex: string | null;
      if ('fill' in cell) {
        cellFillHex = parseColorOrNone(cell.fill) ?? null;
      } else if (isHeader) {
        cellFillHex = headerFillHex;
      } else if (bandRowsEnabled && bodyRowIdx >= 0 && bodyRowIdx % 2 === 1 && bandFillHex !== null) {
        cellFillHex = bandFillHex;
      } else {
        cellFillHex = bodyFillHex;
      }

      const fillOpacity = asFiniteNumber(cell.fill_opacity ?? cell.fillOpacity);
      const fillXml = buildCellFillXml(cellFillHex, fillOpacity);
      const borderXml = buildCellBordersXml(cell, style);
      const anchor = normalizeValign(cell.valign ?? style.valign, 'ctr');

      const extraTcPrAttrs: string[] = [];
      const anchorCtr = asOptionalBoolean(cell.anchor_center ?? cell.anchorCenter);
      if (anchorCtr !== undefined) {
        extraTcPrAttrs.push(`anchorCtr="${anchorCtr ? '1' : '0'}"`);
      }
      const horzOverflow = cell.horizontal_overflow ?? cell.horizontalOverflow;
      if (horzOverflow === 'clip' || horzOverflow === 'overflow') {
        extraTcPrAttrs.push(`horzOverflow="${horzOverflow}"`);
      }
      const extraAttrsStr = extraTcPrAttrs.length > 0 ? ` ${extraTcPrAttrs.join(' ')}` : '';

      if (isCoveredSlave) {
        const padAttrs = buildPaddingAttrs(cell, style, undefined, undefined);
        cellsXml.push(
          `<a:tc${mergeAttrs}>` +
            `<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>` +
            `<a:tcPr anchor="${anchor}"${padAttrs}${extraAttrsStr}>${borderXml}${fillXml}</a:tcPr>` +
            `</a:tc>`,
        );
        continue;
      }

      const cellAlign = normalizeAlign(cell.align, isHeader ? 'ctr' : 'l');
      const cellColorHex =
        parseColorOrNone(cell.color) ?? (isHeader ? headerTextHex : bodyTextHex);
      const cellBold = asOptionalBoolean(cell.bold) ?? isHeader;
      const cellItalic = asOptionalBoolean(cell.italic) ?? false;
      const explicitCellFontSizePx = asFiniteNumber(cell.font_size ?? cell.fontSize);
      const cellFontSizeHpt =
        explicitCellFontSizePx !== undefined && explicitCellFontSizePx > 0
          ? fontPxToHundredthsPt(explicitCellFontSizePx)
          : isHeader
            ? headerFontSizeHpt
            : bodyFontSizeHpt;
      const cellFontFamily =
        typeof (cell.font_family ?? cell.fontFamily) === 'string'
          ? String(cell.font_family ?? cell.fontFamily)
          : fontFamily;
      const cellLang = typeof cell.lang === 'string' ? cell.lang : tableLang;

      const paragraphs = extractCellParagraphs(cell, cellAlign, paragraphDefaults, runDefaults);
      const paragraphsXml = paragraphs
        .map((para) => {
          const pAlign = para.align ?? cellAlign;
          const plainParaText = para.runs.map((run) => run.text).join('');
          const pPrAttrs: string[] = [];
          if (pAlign !== 'l') {
            pPrAttrs.push(`algn="${pAlign}"`);
          }
          if (hasRtlCharacters(plainParaText)) {
            pPrAttrs.push('rtl="1"');
          }
          const pPrAttrStr = pPrAttrs.length > 0 ? ` ${pPrAttrs.join(' ')}` : '';
          const pPrXml =
            para.lineSpacingPercent !== undefined
              ? `<a:pPr${pPrAttrStr}><a:lnSpc><a:spcPct val="${Math.round(para.lineSpacingPercent * 1000)}"/></a:lnSpc></a:pPr>`
              : `<a:pPr${pPrAttrStr}/>`;
          const runsXml = para.runs
            .map((run) =>
              renderRunXml(run, {
                colorHex: cellColorHex,
                bold: cellBold,
                italic: cellItalic,
                fontSizeHpt: cellFontSizeHpt,
                fontFamily: cellFontFamily,
                lang: cellLang,
              }),
            )
            .join('');
          return `<a:p>${pPrXml}${runsXml}</a:p>`;
        })
        .join('');

      let availableHeightEmu = rowHeightsEmu[r]!;
      if (region && region.rowSpan > 1) {
        availableHeightEmu = 0;
        for (let rr = region.row; rr < region.row + region.rowSpan; rr += 1) {
          availableHeightEmu += rowHeightsEmu[rr] ?? 0;
        }
      }
      const padAttrs = buildPaddingAttrs(cell, style, availableHeightEmu, paragraphsXml);

      cellsXml.push(
        `<a:tc${mergeAttrs}>` +
          `<a:txBody><a:bodyPr/><a:lstStyle/>${paragraphsXml}</a:txBody>` +
          `<a:tcPr anchor="${anchor}"${padAttrs}${extraAttrsStr}>${borderXml}${fillXml}</a:tcPr>` +
          `</a:tc>`,
      );
    }

    rowsXml.push(`<a:tr h="${rowHeightsEmu[r]!}">${cellsXml.join('')}</a:tr>`);
  }

  const shapeId = allocator.nextShapeId();
  const shapeName = escapeXmlAttr(
    typeof payload.name === 'string' && payload.name.trim()
      ? payload.name.trim()
      : `Native Table ${shapeId}`,
  );
  const firstRowAttr = headerRows > 0 ? '1' : '0';
  const bandRowAttr = bandRowsEnabled ? '1' : '0';
  const tableStyleId =
    typeof style.table_style_id === 'string' && style.table_style_id.trim()
      ? style.table_style_id.trim()
      : DEFAULT_TABLE_STYLE_ID;

  const graphicFrameXml =
    `<p:graphicFrame>` +
    `<p:nvGraphicFramePr>` +
    `<p:cNvPr id="${shapeId}" name="${shapeName}"/>` +
    `<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>` +
    `<p:nvPr/>` +
    `</p:nvGraphicFramePr>` +
    `<p:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></p:xfrm>` +
    `<a:graphic>` +
    `<a:graphicData uri="${TABLE_GRAPHIC_DATA_URI}">` +
    `<a:tbl>` +
    `<a:tblPr firstRow="${firstRowAttr}" bandRow="${bandRowAttr}">` +
    `<a:tableStyleId>${escapeXmlText(tableStyleId)}</a:tableStyleId>` +
    `</a:tblPr>` +
    `<a:tblGrid>${gridXml}</a:tblGrid>` +
    `${rowsXml.join('')}` +
    `</a:tbl>` +
    `</a:graphicData>` +
    `</a:graphic>` +
    `</p:graphicFrame>`;

  return {
    shapeXmlFragments: [graphicFrameXml],
    slideRels: [],
    packageParts: [],
  };
}
