import type {
  BoundsPt,
  DeckSessionConfig,
  FormulaStyleOptions,
  NativeChartSpec,
  ParagraphAlignmentName,
  SlideBuildOptions,
  SlotPayload,
} from '@re-ppt-master/script-api';
import { normalizeSlideSvgMarkup, resolveCanvasDimensionsPx } from './python-bridge.js';
import { BUILTIN_BRAND_TEMPLATES, type TemplateCatalogPort } from './templates.js';

export interface SvgRectPx {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

export interface ResolvedDeckVisualTheme {
  readonly brandId: string;
  readonly brandName: string;
  readonly primaryHex: string;
  readonly secondaryHex: string;
  readonly accentHex: string;
  readonly backgroundHex: string;
  readonly surfaceHex: string;
  readonly borderHex: string;
  readonly textPrimaryHex: string;
  readonly textMutedHex: string;
  readonly fontFamily: string;
  readonly chartColors: readonly string[];
  readonly darkField: boolean;
}

export interface RenderStructuredSlideInput {
  readonly pageKey: string;
  readonly slots: Readonly<Record<string, string | SlotPayload>>;
  readonly config?: DeckSessionConfig;
  readonly options?: SlideBuildOptions;
  readonly catalog?: TemplateCatalogPort;
  /** 0-based slide index (`0..totalSlides - 1`) for footer folio numbering. */
  readonly slideIndex?: number;
  readonly totalSlides?: number;
}

export function ptToSvgPx(pt: number): number {
  return Math.round(((pt * 4) / 3) * 100) / 100;
}

export function boundsPtToSvgPx(boundsPt: BoundsPt): SvgRectPx {
  return {
    x: ptToSvgPx(boundsPt.left),
    y: ptToSvgPx(boundsPt.top),
    width: Math.max(1, ptToSvgPx(boundsPt.width)),
    height: Math.max(1, ptToSvgPx(boundsPt.height)),
  };
}

function xmlEscape(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function xmlEscapeTextBody(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function sanitizeSvgId(rawId: string, fallback: string): string {
  const cleaned = rawId.trim().replace(/[^A-Za-z0-9_-]+/g, '_');
  if (!cleaned) {
    return fallback;
  }
  return /^[A-Za-z_]/.test(cleaned) ? cleaned : `el_${cleaned}`;
}

function cleanHexColor(raw: string | undefined, fallback: string): string {
  if (!raw) {
    return fallback;
  }
  const trimmed = raw.trim();
  const m6 = /^#?([0-9A-Fa-f]{6})$/.exec(trimmed);
  if (m6?.[1]) {
    return `#${m6[1].toUpperCase()}`;
  }
  const m3 = /^#?([0-9A-Fa-f]{3})$/.exec(trimmed);
  if (m3?.[1]) {
    return `#${m3[1]
      .toUpperCase()
      .split('')
      .map((c) => c + c)
      .join('')}`;
  }
  return fallback;
}

function sanitizeFontFamilyForXmlAttr(raw: string | undefined): string {
  if (!raw || !raw.trim()) {
    return 'Arial, Microsoft YaHei, sans-serif';
  }
  return raw.replace(/["']/g, '').trim();
}

function isDarkColorHex(hex: string): boolean {
  const clean = cleanHexColor(hex, '#FFFFFF').slice(1);
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return luminance < 0.42;
}

function mixHexColors(hexA: string, hexB: string, weightA: number): string {
  const a = cleanHexColor(hexA, '#000000').slice(1);
  const b = cleanHexColor(hexB, '#FFFFFF').slice(1);
  const w = Math.min(1, Math.max(0, weightA));
  const r = Math.round(parseInt(a.slice(0, 2), 16) * w + parseInt(b.slice(0, 2), 16) * (1 - w));
  const g = Math.round(parseInt(a.slice(2, 4), 16) * w + parseInt(b.slice(2, 4), 16) * (1 - w));
  const bl = Math.round(parseInt(a.slice(4, 6), 16) * w + parseInt(b.slice(4, 6), 16) * (1 - w));
  const toHex = (n: number): string => n.toString(16).padStart(2, '0').toUpperCase();
  return `#${toHex(r)}${toHex(g)}${toHex(bl)}`;
}

function buildChartColorSequence(primaryHex: string, secondaryHex: string, accentHex: string): string[] {
  const candidates = [
    cleanHexColor(primaryHex, '#D97757'),
    cleanHexColor(
      accentHex.toUpperCase() !== primaryHex.toUpperCase() ? accentHex : secondaryHex,
      '#334155',
    ),
    '#2563EB',
    '#0D9488',
    '#D97706',
    '#64748B',
    '#7C3AED',
  ];
  const unique: string[] = [];
  for (const c of candidates) {
    const up = c.toUpperCase();
    if (!unique.includes(up)) {
      unique.push(up);
    }
  }
  return unique;
}

export function resolveDeckVisualTheme(
  config?: DeckSessionConfig,
  catalog?: TemplateCatalogPort,
  backgroundOverrideHex?: string,
): ResolvedDeckVisualTheme {
  let brandId = config?.brand ?? config?.deck ?? 'anthropic';
  let brandName = 'Anthropic / Claude';
  let palette: Record<string, string> | undefined;
  let fontRaw: string | undefined;

  if (catalog && config?.deck) {
    try {
      const deckDetail = catalog.inspectTemplate('deck', config.deck);
      brandId = deckDetail.id;
      brandName = deckDetail.name;
      palette = deckDetail.palette;
      fontRaw = deckDetail.fonts?.heading ?? deckDetail.fonts?.body;
    } catch {
      // Fallback to brand below
    }
  }

  if (!palette && catalog && config?.brand) {
    try {
      const brandDetail = catalog.inspectTemplate('brand', config.brand);
      brandId = brandDetail.id;
      brandName = brandDetail.name;
      palette = brandDetail.palette;
      fontRaw = brandDetail.fonts?.heading ?? brandDetail.fonts?.body;
    } catch {
      // Fallback to builtin brands
    }
  }

  if (!palette) {
    const builtin =
      BUILTIN_BRAND_TEMPLATES.find((b) => b.id.toLowerCase() === brandId.toLowerCase()) ??
      BUILTIN_BRAND_TEMPLATES[0]!;
    brandId = builtin.id;
    brandName = builtin.name;
    palette = {
      primaryHex: builtin.palette.primaryHex,
      secondaryHex: builtin.palette.secondaryHex,
      accentHex: builtin.palette.accentHex,
      backgroundHex: '#FFFFFF',
      surfaceHex: builtin.palette.surfaceHex,
      borderHex: '#E2E8F0',
      textPrimaryHex: builtin.palette.textPrimaryHex,
      textMutedHex: builtin.palette.textMutedHex,
    };
    fontRaw = builtin.typography.headingFont;
  }

  const styleIsDark = config?.style === 'duty-manual';
  const primaryHex = cleanHexColor(palette.primaryHex ?? palette.primary, '#D97757');
  const secondaryHex = cleanHexColor(palette.secondaryHex ?? palette['neutral-dark'], '#191919');
  const accentHex = cleanHexColor(palette.accentHex ?? palette.accent, primaryHex);

  const defaultBg = styleIsDark ? '#0F172A' : cleanHexColor(palette.backgroundHex ?? palette.bg, '#FFFFFF');
  const backgroundHex = backgroundOverrideHex
    ? cleanHexColor(backgroundOverrideHex, defaultBg)
    : defaultBg;
  const darkField = isDarkColorHex(backgroundHex);

  const surfaceHex = darkField
    ? mixHexColors('#FFFFFF', backgroundHex, 0.07)
    : cleanHexColor(palette.surfaceHex ?? palette.surface, '#F8FAFC');
  const borderHex = darkField
    ? mixHexColors('#FFFFFF', backgroundHex, 0.16)
    : cleanHexColor(palette.borderHex ?? palette.border, '#E2E8F0');
  const textPrimaryHex = darkField
    ? '#F8FAFC'
    : cleanHexColor(palette.textPrimaryHex ?? palette['neutral-dark'], '#111827');
  const textMutedHex = darkField
    ? '#94A3B8'
    : cleanHexColor(palette.textMutedHex ?? palette['muted-text'], '#64748B');

  return {
    brandId,
    brandName,
    primaryHex,
    secondaryHex,
    accentHex,
    backgroundHex,
    surfaceHex,
    borderHex,
    textPrimaryHex,
    textMutedHex,
    fontFamily: sanitizeFontFamilyForXmlAttr(fontRaw),
    chartColors: buildChartColorSequence(primaryHex, secondaryHex, accentHex),
    darkField,
  };
}

// --- Typography & Text Wrapping Helpers ---

function estimateCharEm(ch: string): number {
  const code = ch.codePointAt(0) ?? 0;
  if (
    (code >= 0x2e80 && code <= 0x9fff) ||
    (code >= 0xf900 && code <= 0xfaff) ||
    (code >= 0xff01 && code <= 0xff60) ||
    (code >= 0x3000 && code <= 0x303f)
  ) {
    return 1.02;
  }
  if (ch === ' ' || ch === '\t') {
    return 0.28;
  }
  if (/[.,;:!|'"`()[\]{}]/.test(ch)) {
    return 0.32;
  }
  if (/[A-ZMW@#%&]/.test(ch)) {
    return 0.66;
  }
  return 0.54;
}

export function wrapTextToLines(
  text: string,
  maxWidthPx: number,
  fontSizePx: number,
  maxLines = 6,
): string[] {
  const cleaned = text.replace(/\r\n/g, '\n').trim();
  if (!cleaned) {
    return [];
  }
  const maxEm = Math.max(3, maxWidthPx / Math.max(8, fontSizePx));
  const rawParagraphs = cleaned.split('\n');
  const lines: string[] = [];

  for (const para of rawParagraphs) {
    const trimmedPara = para.trim();
    if (!trimmedPara) {
      continue;
    }

    // Tokenize into words (Latin) and individual CJK characters so line breaks stay natural
    const tokens = trimmedPara.match(/[\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60]|[^\s\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60]+|\s+/g) ?? [trimmedPara];

    let current = '';
    let currentEm = 0;

    for (const tok of tokens) {
      if (/^\s+$/.test(tok)) {
        if (current.length > 0 && currentEm + 0.28 <= maxEm) {
          current += ' ';
          currentEm += 0.28;
        }
        continue;
      }

      let tokEm = 0;
      for (const ch of tok) {
        tokEm += estimateCharEm(ch);
      }

      if (current.length > 0 && currentEm + tokEm > maxEm) {
        lines.push(current.trimEnd());
        current = tok;
        currentEm = tokEm;
      } else if (current.length === 0 && tokEm > maxEm) {
        // Long unbroken token
        let chunk = '';
        let chunkEm = 0;
        for (const ch of tok) {
          const chEm = estimateCharEm(ch);
          if (chunk.length > 0 && chunkEm + chEm > maxEm) {
            lines.push(chunk);
            chunk = ch;
            chunkEm = chEm;
          } else {
            chunk += ch;
            chunkEm += chEm;
          }
        }
        current = chunk;
        currentEm = chunkEm;
      } else {
        current += tok;
        currentEm += tokEm;
      }
    }

    if (current.trim().length > 0) {
      lines.push(current.trimEnd());
    }
  }

  if (lines.length <= maxLines) {
    return lines;
  }
  const clamped = lines.slice(0, maxLines);
  const last = clamped[maxLines - 1] ?? '';
  clamped[maxLines - 1] = `${last.replace(/[.,;:，。；：…\s]+$/, '')}…`;
  return clamped;
}

function renderTextBlockSvg(options: {
  readonly x: number;
  readonly yTop: number;
  readonly maxWidthPx: number;
  readonly text: string;
  readonly fontSizePx: number;
  readonly fill: string;
  readonly fontWeight?: '400' | '600' | '700';
  readonly lineHeightRatio?: number;
  readonly maxLines?: number;
  readonly anchor?: 'start' | 'middle' | 'end';
}): { readonly xml: string; readonly heightUsedPx: number } {
  const lines = wrapTextToLines(
    options.text,
    options.maxWidthPx,
    options.fontSizePx,
    options.maxLines ?? 5,
  );
  if (lines.length === 0) {
    return { xml: '', heightUsedPx: 0 };
  }
  const lineStep = Math.round(options.fontSizePx * (options.lineHeightRatio ?? 1.38));
  const firstBaselineY = Math.round(options.yTop + options.fontSizePx * 0.92);
  const weightAttr =
    options.fontWeight && options.fontWeight !== '400'
      ? ` font-weight="${options.fontWeight}"`
      : '';
  const anchorAttr =
    options.anchor && options.anchor !== 'start' ? ` text-anchor="${options.anchor}"` : '';

  const parts = lines.map((line, i) => {
    const y = firstBaselineY + i * lineStep;
    return `<text x="${Math.round(options.x)}" y="${y}" font-size="${Math.round(options.fontSizePx)}"${weightAttr}${anchorAttr} fill="${options.fill}">${xmlEscapeTextBody(line)}</text>`;
  });

  return {
    xml: parts.join(''),
    heightUsedPx: lines.length * lineStep,
  };
}

function renderBulletListSvg(options: {
  readonly x: number;
  readonly yTop: number;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly items: readonly string[];
  readonly fontSizePx: number;
  readonly textFill: string;
  readonly bulletFill: string;
  readonly maxLinesPerItem?: number;
}): string {
  const parts: string[] = [];
  let cursorY = options.yTop;
  const maxY = options.yTop + options.heightPx;
  const textX = options.x + 22;
  const textW = Math.max(80, options.widthPx - 26);

  for (const rawItem of options.items) {
    const clean = rawItem.replace(/^[\s•·\-*]+/, '').trim();
    if (!clean) {
      continue;
    }
    if (cursorY + options.fontSizePx * 1.1 > maxY) {
      break;
    }
    const bulletCy = Math.round(cursorY + options.fontSizePx * 0.58);
    parts.push(
      `<circle cx="${Math.round(options.x + 6)}" cy="${bulletCy}" r="3.5" fill="${options.bulletFill}"/>`,
    );
    const block = renderTextBlockSvg({
      x: textX,
      yTop: cursorY,
      maxWidthPx: textW,
      text: clean,
      fontSizePx: options.fontSizePx,
      fill: options.textFill,
      lineHeightRatio: 1.38,
      maxLines: options.maxLinesPerItem ?? 3,
    });
    parts.push(block.xml);
    cursorY += block.heightUsedPx + Math.round(options.fontSizePx * 0.55);
  }
  return parts.join('');
}

// --- Slot Normalization & Extraction ---

function normalizeSlotKey(key: string): string {
  return key
    .trim()
    .replace(/^\{\{|\}\}$/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '');
}

class NormalizedSlotBag {
  private readonly map = new Map<string, string | SlotPayload>();
  private readonly orderedEntries: Array<{ readonly rawKey: string; readonly value: string | SlotPayload }> = [];

  constructor(slots: Readonly<Record<string, string | SlotPayload>>) {
    for (const [k, v] of Object.entries(slots)) {
      this.map.set(normalizeSlotKey(k), v);
      this.orderedEntries.push({ rawKey: k, value: v });
    }
  }

  public getRaw(...aliases: string[]): string | SlotPayload | undefined {
    for (const alias of aliases) {
      const hit = this.map.get(normalizeSlotKey(alias));
      if (hit !== undefined) {
        return hit;
      }
    }
    return undefined;
  }

  public getText(...aliases: string[]): string | undefined {
    const raw = this.getRaw(...aliases);
    if (raw === undefined) {
      return undefined;
    }
    if (typeof raw === 'string') {
      return raw.trim() || undefined;
    }
    if (raw.text) {
      return raw.text.trim();
    }
    if (raw.value !== undefined && raw.label) {
      return `${raw.label}: ${String(raw.value)}`;
    }
    if (raw.value !== undefined) {
      return String(raw.value);
    }
    if (raw.label) {
      return raw.label;
    }
    if (raw.items && raw.items.length > 0) {
      return raw.items.join('\n');
    }
    return undefined;
  }

  public getItems(...aliases: string[]): string[] {
    const raw = this.getRaw(...aliases);
    if (raw === undefined) {
      return [];
    }
    if (typeof raw === 'string') {
      return raw
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
    }
    if (raw.items && raw.items.length > 0) {
      return raw.items.map((s) => s.trim()).filter(Boolean);
    }
    if (raw.text) {
      return raw.text
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
    }
    return [];
  }

  public getCardSpec(
    fallbackTitle: string,
    ...aliases: string[]
  ): {
    readonly label: string;
    readonly value?: string;
    readonly items: readonly string[];
    readonly subtext?: string;
  } {
    const raw = this.getRaw(...aliases);
    if (raw === undefined) {
      return { label: fallbackTitle, items: [] };
    }
    if (typeof raw === 'string') {
      // Support pipe shorthand: "ARR | $48.2M | +128% YoY" or multi-line "Title\nLine 1\nLine 2"
      if (raw.includes('|') && !raw.includes('\n')) {
        const segs = raw.split('|').map((s) => s.trim());
        if (segs.length >= 3) {
          return { label: segs[0] || fallbackTitle, value: segs[1], subtext: segs.slice(2).join(' · '), items: [] };
        }
        if (segs.length === 2) {
          return { label: segs[0] || fallbackTitle, value: segs[1], items: [] };
        }
      }
      const lines = raw
        .split(/\r?\n/)
        .map((s) => s.trim())
        .filter(Boolean);
      if (lines.length >= 2) {
        return { label: lines[0]!, items: lines.slice(1) };
      }
      return { label: fallbackTitle, items: lines };
    }

    const label = raw.label?.trim() || fallbackTitle;
    const value = raw.value !== undefined ? String(raw.value) : undefined;
    const items =
      raw.items && raw.items.length > 0
        ? raw.items.map((s) => s.trim()).filter(Boolean)
        : raw.text
          ? raw.text
              .split(/\r?\n/)
              .map((s) => s.trim())
              .filter(Boolean)
          : [];
    return {
      label,
      ...(value !== undefined ? { value } : {}),
      items,
      ...(raw.subtext ? { subtext: raw.subtext } : {}),
    };
  }

  public getTableRows(...aliases: string[]): readonly (readonly string[])[] | undefined {
    for (const alias of aliases) {
      const raw = this.getRaw(alias);
      if (raw && typeof raw === 'object' && raw.rows && raw.rows.length > 0) {
        return raw.rows;
      }
    }
    for (const entry of this.orderedEntries) {
      if (typeof entry.value === 'object' && entry.value.rows && entry.value.rows.length > 0) {
        return entry.value.rows;
      }
    }
    return undefined;
  }

  public getAllEntries(): readonly { readonly rawKey: string; readonly value: string | SlotPayload }[] {
    return this.orderedEntries;
  }
}

function renderSlideHeaderAndFooterChrome(options: {
  readonly title: string;
  readonly subtitle?: string;
  readonly kicker?: string;
  readonly source?: string;
  readonly theme: ResolvedDeckVisualTheme;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly slideIndex?: number;
  readonly totalSlides?: number;
}): { readonly headerXml: string; readonly footerXml: string; readonly contentTopPx: number } {
  const { theme, widthPx, heightPx } = options;
  const marginX = 64;
  const usableW = widthPx - marginX * 2;
  const headerParts: string[] = [];

  // Subtle top brand accent bar
  headerParts.push(
    `<rect id="top-accent-bar" x="0" y="0" width="${widthPx}" height="5" fill="${theme.primaryHex}"/>`,
  );

  let yCursor = 36;
  if (options.kicker) {
    headerParts.push(
      `<text x="${marginX}" y="${yCursor + 13}" font-size="13" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(options.kicker.toUpperCase())}</text>`,
    );
    yCursor += 22;
  }

  const titleBlock = renderTextBlockSvg({
    x: marginX,
    yTop: yCursor,
    maxWidthPx: usableW - 80,
    text: options.title,
    fontSizePx: 33,
    fontWeight: '700',
    fill: theme.textPrimaryHex,
    lineHeightRatio: 1.24,
    maxLines: 2,
  });
  headerParts.push(titleBlock.xml);
  yCursor += Math.max(42, titleBlock.heightUsedPx) + 6;

  if (options.subtitle) {
    const subBlock = renderTextBlockSvg({
      x: marginX,
      yTop: yCursor,
      maxWidthPx: usableW - 80,
      text: options.subtitle,
      fontSizePx: 17,
      fill: theme.textMutedHex,
      lineHeightRatio: 1.3,
      maxLines: 1,
    });
    headerParts.push(subBlock.xml);
    yCursor += subBlock.heightUsedPx + 8;
  }

  const dividerY = Math.max(122, yCursor + 6);
  headerParts.push(
    `<line x1="${marginX}" y1="${dividerY}" x2="${widthPx - marginX}" y2="${dividerY}" stroke="${theme.borderHex}" stroke-width="1"/>`,
  );
  headerParts.push(
    `<rect x="${marginX}" y="${dividerY - 1}" width="56" height="3" rx="1.5" fill="${theme.primaryHex}"/>`,
  );

  const headerBoundsH = dividerY + 4;
  const headerXml = `<g id="slide-header" data-pptx-bounds="0 0 ${widthPx} ${headerBoundsH}">${headerParts.join('')}</g>`;

  // Footer
  const footerParts: string[] = [];
  const footerY = heightPx - 28;
  if (options.source) {
    const srcText = options.source.startsWith('Source') || options.source.startsWith('来源')
      ? options.source
      : `Source: ${options.source}`;
    footerParts.push(
      `<text x="${marginX}" y="${footerY}" font-size="12" fill="${theme.textMutedHex}">${xmlEscapeTextBody(srcText)}</text>`,
    );
  }
  if (options.slideIndex !== undefined) {
    const pageNum = Math.max(1, options.slideIndex + 1);
    const folio =
      options.totalSlides && options.totalSlides > 0
        ? `${pageNum} / ${options.totalSlides}`
        : String(pageNum);
    footerParts.push(
      `<text x="${widthPx - marginX}" y="${footerY}" font-size="12" text-anchor="end" fill="${theme.textMutedHex}">${xmlEscapeTextBody(folio)}</text>`,
    );
  }

  const footerXml =
    footerParts.length > 0
      ? `<g id="slide-footer" data-pptx-bounds="${marginX} ${heightPx - 44} ${usableW} 32">${footerParts.join('')}</g>`
      : '';

  return {
    headerXml,
    footerXml,
    contentTopPx: dividerY + 24,
  };
}

function normalizeArchetypeKey(rawPageKey: string): string {
  const stripped = rawPageKey.trim().toLowerCase().replace(/^\d+[-_]/, '').replace(/-/g, '_');
  const aliasMap: Record<string, string> = {
    cover: 'cover',
    title_slide: 'cover',
    hero_full: 'cover',
    section: 'section',
    section_header: 'section',
    section_divider: 'section',
    chapter: 'section',
    chapter_full: 'section',
    two_column: 'two_column',
    two_content: 'two_column',
    editorial_split: 'two_column',
    two_block: 'two_column',
    comparison: 'comparison',
    three_card: 'three_card',
    three_block: 'three_card',
    triptych: 'three_card',
    kpi_dashboard: 'kpi_dashboard',
    kpi_grid: 'kpi_dashboard',
    kpi_row: 'kpi_dashboard',
    timeline: 'timeline',
    process_timeline: 'timeline',
    step_flow: 'timeline',
    agenda: 'timeline',
    toc: 'timeline',
    data_story: 'data_story',
    hero_statement: 'data_story',
    statement: 'data_story',
    chart_insight: 'chart_insight',
    table_summary: 'table_summary',
    summary: 'closing',
    closing: 'closing',
    ending: 'closing',
    closing_full: 'closing',
  };
  return aliasMap[stripped] ?? stripped;
}

function renderSemanticTableCarrierSvg(options: {
  readonly elementId: string;
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly rows: readonly (readonly string[])[];
  readonly theme: ResolvedDeckVisualTheme;
}): string {
  const { x, y, width, height, rows, theme } = options;
  const headerRow = rows[0] ?? ['Column 1', 'Column 2'];
  const bodyRows = rows.slice(1);
  const colCount = Math.max(1, headerRow.length);
  const totalRows = 1 + Math.max(1, bodyRows.length);

  const headerH = Math.min(64, Math.max(44, Math.floor(height / (totalRows + 0.3))));
  const bodyRowH =
    bodyRows.length > 0
      ? Math.max(36, Math.floor((height - headerH) / bodyRows.length))
      : height - headerH;
  const actualHeight = headerH + bodyRowH * Math.max(1, bodyRows.length);
  const colWeights = Array.from({ length: colCount }, (_, idx) => (idx === 0 ? 3 : 2));

  const metadataPayload = {
    schema: 'ppt-master.semantic-table.v2',
    name: options.elementId,
    x,
    y,
    width,
    height: actualHeight,
    strict_grid: true,
    column_widths: colWeights,
    row_heights: [headerH, ...Array.from({ length: Math.max(1, bodyRows.length) }, () => bodyRowH)],
    style: {
      font_family: 'Arial',
      font_size: 16,
      header_font_size: 16,
      header_fill: theme.primaryHex,
      header_text: '#FFFFFF',
      body_fill: theme.darkField ? theme.surfaceHex : '#FFFFFF',
      body_text: theme.textPrimaryHex,
      band_fill: theme.surfaceHex,
      border_color: theme.borderHex,
      border_width: 1,
      padding: { left: 12, right: 12, top: 6, bottom: 6 },
      valign: 'middle',
    },
    columns: headerRow.map((cell, idx) => ({
      text: String(cell),
      bold: true,
      align: idx === 0 ? 'l' : 'r',
    })),
    rows: (bodyRows.length > 0 ? bodyRows : [headerRow.map(() => '—')]).map((r, rIdx) =>
      Array.from({ length: colCount }, (_, cIdx) => ({
        text: String(r[cIdx] ?? ''),
        align: cIdx === 0 ? 'l' : 'r',
        bold: cIdx === 0,
        ...(rIdx % 2 === 1 ? { fill: theme.surfaceHex } : {}),
      })),
    ),
  };

  // Vector fallback preview matching semantic-table coordinates
  const totalWeight = colWeights.reduce((acc, w) => acc + w, 0);
  const colWidthsPx = colWeights.map((w) => Math.round((width * w) / totalWeight));
  const previewParts: string[] = [];
  previewParts.push(
    `<rect x="${x}" y="${y}" width="${width}" height="${actualHeight}" fill="${theme.darkField ? theme.surfaceHex : '#FFFFFF'}" stroke="${theme.borderHex}" stroke-width="1"/>`,
  );
  previewParts.push(
    `<rect x="${x}" y="${y}" width="${width}" height="${headerH}" fill="${theme.primaryHex}"/>`,
  );

  let colX = x;
  headerRow.forEach((cell, cIdx) => {
    const cw = colWidthsPx[cIdx] ?? Math.floor(width / colCount);
    const tx = cIdx === 0 ? colX + 16 : colX + cw - 16;
    const anchor = cIdx === 0 ? '' : ' text-anchor="end"';
    previewParts.push(
      `<text x="${tx}" y="${Math.round(y + headerH * 0.62)}" font-size="16" font-weight="700"${anchor} fill="#FFFFFF">${xmlEscapeTextBody(String(cell))}</text>`,
    );
    colX += cw;
  });

  const effectiveBody = bodyRows.length > 0 ? bodyRows : [headerRow.map(() => '—')];
  effectiveBody.forEach((r, rIdx) => {
    const ry = y + headerH + rIdx * bodyRowH;
    if (rIdx % 2 === 1) {
      previewParts.push(
        `<rect x="${x}" y="${ry}" width="${width}" height="${bodyRowH}" fill="${theme.surfaceHex}"/>`,
      );
    }
    previewParts.push(
      `<line x1="${x}" y1="${ry}" x2="${x + width}" y2="${ry}" stroke="${theme.borderHex}" stroke-width="1"/>`,
    );
    let cx = x;
    for (let cIdx = 0; cIdx < colCount; cIdx += 1) {
      const cw = colWidthsPx[cIdx] ?? Math.floor(width / colCount);
      const tx = cIdx === 0 ? cx + 16 : cx + cw - 16;
      const anchor = cIdx === 0 ? '' : ' text-anchor="end"';
      const weight = cIdx === 0 ? ' font-weight="600"' : '';
      previewParts.push(
        `<text x="${tx}" y="${Math.round(ry + bodyRowH * 0.62)}" font-size="16"${weight}${anchor} fill="${theme.textPrimaryHex}">${xmlEscapeTextBody(String(r[cIdx] ?? ''))}</text>`,
      );
      cx += cw;
    }
  });

  const jsonText = xmlEscapeTextBody(JSON.stringify(metadataPayload));
  return (
    `<g id="${sanitizeSvgId(options.elementId, 'table_1')}" data-pptx-bounds="${x} ${y} ${width} ${actualHeight}" data-pptx-replace-with="table">` +
    `<metadata type="application/json">${jsonText}</metadata>` +
    `${previewParts.join('')}` +
    `</g>`
  );
}

/**
 * Synthesizes a clean, executive-grade `1280x720` (`960x540pt`) slide SVG from
 * structured archetype `pageKey`, `slots`, and brand/style/layout configuration.
 * Compiles 100% into native editable DrawingML shapes, text boxes, and semantic tables.
 */
export function renderStructuredSlideSvg(input: RenderStructuredSlideInput): string {
  const { widthPx, heightPx } = resolveCanvasDimensionsPx(input.config?.canvas);
  const theme = resolveDeckVisualTheme(
    input.config,
    input.catalog,
    input.options?.backgroundHex,
  );
  const bag = new NormalizedSlotBag(input.slots);
  const archetype = normalizeArchetypeKey(input.pageKey);
  const marginX = 64;
  const contentW = widthPx - marginX * 2;
  const groups: string[] = [];

  // Master background rectangle
  groups.push(
    `<rect id="slide-background" x="0" y="0" width="${widthPx}" height="${heightPx}" fill="${theme.backgroundHex}"/>`,
  );

  if (archetype === 'cover') {
    const kicker = bag.getText('kicker', 'eyebrow', 'tag', 'category') ?? theme.brandName;
    const title =
      bag.getText('TITLE', 'PAGE_TITLE', 'title', 'headline') ?? 'Executive Presentation';
    const subtitle = bag.getText('SUBTITLE', 'subtitle', 'description', 'summary');
    const metaRight =
      bag.getText('meta', 'author', 'presenter', 'org', 'organization') ?? '';
    const dateText = bag.getText('date', 'time', 'version') ?? '';

    // Clean architectural left accent spine + subtle right geometric frame
    groups.push(
      `<g id="cover-decor" data-pptx-bounds="0 0 ${widthPx} ${heightPx}">` +
        `<rect x="0" y="0" width="14" height="${heightPx}" fill="${theme.primaryHex}"/>` +
        `<rect x="${widthPx - 360}" y="96" width="296" height="${heightPx - 192}" rx="20" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>` +
        `<rect x="${widthPx - 324}" y="140" width="72" height="6" rx="3" fill="${theme.primaryHex}"/>` +
        `<text x="${widthPx - 324}" y="186" font-size="15" font-weight="700" fill="${theme.textMutedHex}">${xmlEscapeTextBody(theme.brandName.toUpperCase())}</text>` +
        `</g>`,
    );

    const heroParts: string[] = [];
    heroParts.push(
      `<rect x="88" y="156" width="88" height="6" rx="3" fill="${theme.primaryHex}"/>`,
    );
    heroParts.push(
      `<text x="88" y="140" font-size="15" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(kicker.toUpperCase())}</text>`,
    );

    const titleBlock = renderTextBlockSvg({
      x: 88,
      yTop: 192,
      maxWidthPx: widthPx - 490,
      text: title,
      fontSizePx: 48,
      fontWeight: '700',
      fill: theme.textPrimaryHex,
      lineHeightRatio: 1.22,
      maxLines: 3,
    });
    heroParts.push(titleBlock.xml);

    const subTop = 206 + titleBlock.heightUsedPx;
    if (subtitle) {
      const subBlock = renderTextBlockSvg({
        x: 88,
        yTop: subTop,
        maxWidthPx: widthPx - 510,
        text: subtitle,
        fontSizePx: 22,
        fill: theme.textMutedHex,
        lineHeightRatio: 1.4,
        maxLines: 3,
      });
      heroParts.push(subBlock.xml);
    }

    const footerMeta = [metaRight, dateText].filter(Boolean).join('  ·  ');
    if (footerMeta) {
      heroParts.push(
        `<text x="88" y="${heightPx - 76}" font-size="15" fill="${theme.textMutedHex}">${xmlEscapeTextBody(footerMeta)}</text>`,
      );
    }

    groups.push(
      `<g id="cover-hero" data-pptx-bounds="88 116 ${widthPx - 480} ${heightPx - 180}">${heroParts.join('')}</g>`,
    );
  } else if (archetype === 'section') {
    const sectionNum = bag.getText('section_number', 'chapter_no', 'number', 'index') ?? '01';
    const title =
      bag.getText('CHAPTER_TITLE', 'TITLE', 'PAGE_TITLE', 'title') ?? 'Section Overview';
    const desc = bag.getText('CHAPTER_DESC', 'SUBTITLE', 'subtitle', 'description', 'summary');

    const bannerFill = theme.darkField ? theme.surfaceHex : mixHexColors(theme.primaryHex, '#FFFFFF', 0.08);
    groups.push(
      `<g id="section-banner" data-pptx-bounds="64 112 ${contentW} ${heightPx - 224}">` +
        `<rect x="64" y="112" width="${contentW}" height="${heightPx - 224}" rx="20" fill="${bannerFill}" stroke="${theme.borderHex}" stroke-width="1"/>` +
        `<rect x="64" y="112" width="12" height="${heightPx - 224}" rx="6" fill="${theme.primaryHex}"/>` +
        `<text x="120" y="220" font-size="56" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(sectionNum)}</text>` +
        renderTextBlockSvg({
          x: 120,
          yTop: 256,
          maxWidthPx: contentW - 140,
          text: title,
          fontSizePx: 42,
          fontWeight: '700',
          fill: theme.textPrimaryHex,
          maxLines: 2,
        }).xml +
        (desc
          ? renderTextBlockSvg({
              x: 120,
              yTop: 374,
              maxWidthPx: contentW - 160,
              text: desc,
              fontSizePx: 21,
              fill: theme.textMutedHex,
              maxLines: 2,
            }).xml
          : '') +
        `</g>`,
    );
  } else if (archetype === 'kpi_dashboard') {
    const title =
      bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Key Performance Indicators';
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const kpiSpecs = [
      bag.getCardSpec('Metric 1', 'KPI_1', 'kpi_1', 'kpi1', 'metric_1', 'metric1'),
      bag.getCardSpec('Metric 2', 'KPI_2', 'kpi_2', 'kpi2', 'metric_2', 'metric2'),
      bag.getCardSpec('Metric 3', 'KPI_3', 'kpi_3', 'kpi3', 'metric_3', 'metric3'),
      bag.getCardSpec('Metric 4', 'KPI_4', 'kpi_4', 'kpi4', 'metric_4', 'metric4'),
    ];
    const activeKpis = kpiSpecs.filter((k) => k.value !== undefined || k.items.length > 0);
    const cardsToRender = activeKpis.length > 0 ? activeKpis : kpiSpecs.slice(0, 3);
    const gap = 24;
    const count = cardsToRender.length;
    const cardW = Math.floor((contentW - gap * (count - 1)) / count);
    const cardY = chrome.contentTopPx;
    const cardH = 164;

    cardsToRender.forEach((kpi, idx) => {
      const cx = marginX + idx * (cardW + gap);
      const valText = kpi.value ?? kpi.items[0] ?? '—';
      const subText = kpi.subtext ?? (kpi.value !== undefined ? kpi.items[0] : kpi.items[1]);
      const parts: string[] = [];
      parts.push(
        `<rect x="${cx}" y="${cardY}" width="${cardW}" height="${cardH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      parts.push(
        `<rect x="${cx}" y="${cardY}" width="${cardW}" height="5" rx="2.5" fill="${idx === 0 ? theme.primaryHex : theme.chartColors[idx % theme.chartColors.length]}"/>`,
      );
      parts.push(
        `<text x="${cx + 24}" y="${cardY + 40}" font-size="15" font-weight="600" fill="${theme.textMutedHex}">${xmlEscapeTextBody(kpi.label)}</text>`,
      );
      parts.push(
        `<text x="${cx + 24}" y="${cardY + 98}" font-size="40" font-weight="700" fill="${theme.textPrimaryHex}">${xmlEscapeTextBody(valText)}</text>`,
      );
      if (subText) {
        parts.push(
          renderTextBlockSvg({
            x: cx + 24,
            yTop: cardY + 116,
            maxWidthPx: cardW - 48,
            text: subText,
            fontSizePx: 14,
            fontWeight: '600',
            fill: theme.primaryHex,
            maxLines: 1,
          }).xml,
        );
      }
      groups.push(
        `<g id="kpi-card-${idx + 1}" data-pptx-bounds="${cx} ${cardY} ${cardW} ${cardH}">${parts.join('')}</g>`,
      );
    });

    const evidenceItems = bag.getItems(
      'CONTENT_AREA',
      'KEY_MESSAGE',
      'content',
      'body',
      'summary',
      'takeaway',
      'insight',
    );
    const evY = cardY + cardH + 24;
    const evH = heightPx - evY - 56;
    if (evidenceItems.length > 0 && evH >= 96) {
      const evParts: string[] = [];
      evParts.push(
        `<rect x="${marginX}" y="${evY}" width="${contentW}" height="${evH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      evParts.push(
        `<text x="${marginX + 28}" y="${evY + 38}" font-size="16" font-weight="700" fill="${theme.primaryHex}">EXECUTIVE TAKEAWAYS</text>`,
      );
      evParts.push(
        renderBulletListSvg({
          x: marginX + 28,
          yTop: evY + 56,
          widthPx: contentW - 56,
          heightPx: evH - 72,
          items: evidenceItems,
          fontSizePx: 18,
          textFill: theme.textPrimaryHex,
          bulletFill: theme.primaryHex,
          maxLinesPerItem: 2,
        }),
      );
      groups.push(
        `<g id="kpi-evidence-panel" data-pptx-bounds="${marginX} ${evY} ${contentW} ${evH}">${evParts.join('')}</g>`,
      );
    }

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'chart_insight') {
    const title = bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Data & Analytical Insight';
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const panelY = chrome.contentTopPx;
    const panelH = heightPx - panelY - 56;
    const chartPanelW = 744;
    const gap = 28;
    const insightX = marginX + chartPanelW + gap;
    const insightW = contentW - chartPanelW - gap;

    // Left chart frame container (ready for insertNativeChart overlay at left:48..606pt)
    const chartFrameParts: string[] = [];
    chartFrameParts.push(
      `<rect x="${marginX}" y="${panelY}" width="${chartPanelW}" height="${panelH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
    );
    const chartNote = bag.getText('CONTENT_AREA', 'chart_caption', 'caption');
    if (chartNote) {
      chartFrameParts.push(
        renderTextBlockSvg({
          x: marginX + 24,
          yTop: panelY + 18,
          maxWidthPx: chartPanelW - 48,
          text: chartNote,
          fontSizePx: 15,
          fill: theme.textMutedHex,
          maxLines: 2,
        }).xml,
      );
    }
    groups.push(
      `<g id="chart-stage-panel" data-pptx-bounds="${marginX} ${panelY} ${chartPanelW} ${panelH}">${chartFrameParts.join('')}</g>`,
    );

    // Right insight rail
    const insightTitle = bag.getText('insight_title', 'rail_title') ?? 'KEY INSIGHTS';
    const insightItems = bag.getItems(
      'KEY_MESSAGE',
      'key_message',
      'keyMessage',
      'insight',
      'insights',
      'takeaway',
      'bullets',
      'body',
    );
    const railParts: string[] = [];
    railParts.push(
      `<rect x="${insightX}" y="${panelY}" width="${insightW}" height="${panelH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
    );
    railParts.push(
      `<rect x="${insightX}" y="${panelY}" width="${insightW}" height="5" rx="2.5" fill="${theme.primaryHex}"/>`,
    );
    railParts.push(
      `<text x="${insightX + 24}" y="${panelY + 40}" font-size="14" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(insightTitle.toUpperCase())}</text>`,
    );
    if (insightItems.length > 0) {
      railParts.push(
        renderBulletListSvg({
          x: insightX + 24,
          yTop: panelY + 62,
          widthPx: insightW - 48,
          heightPx: panelH - 84,
          items: insightItems,
          fontSizePx: 17,
          textFill: theme.textPrimaryHex,
          bulletFill: theme.primaryHex,
          maxLinesPerItem: 4,
        }),
      );
    }
    groups.push(
      `<g id="chart-insight-rail" data-pptx-bounds="${insightX} ${panelY} ${insightW} ${panelH}">${railParts.join('')}</g>`,
    );

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'table_summary') {
    const title = bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Structured Summary Table';
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const panelY = chrome.contentTopPx;
    const panelH = heightPx - panelY - 56;
    const rows = bag.getTableRows('TABLE', 'table', 'CONTENT_AREA', 'rows', 'data') ?? [
      ['Dimension', 'Baseline', 'Target'],
      ['Latency (P99)', '420 ms', '110 ms'],
      ['Token Cost', '100%', '38%'],
      ['Edit Fidelity', 'Lossy', '100% Native'],
    ];
    const insightItems = bag.getItems('KEY_MESSAGE', 'key_message', 'insight', 'summary', 'takeaway');
    const hasRail = insightItems.length > 0;
    const tableW = hasRail ? 780 : contentW;

    groups.push(
      renderSemanticTableCarrierSvg({
        elementId: 'summary_table',
        x: marginX,
        y: panelY,
        width: tableW,
        height: panelH,
        rows,
        theme,
      }),
    );

    if (hasRail) {
      const railX = marginX + tableW + 28;
      const railW = contentW - tableW - 28;
      const railParts: string[] = [];
      railParts.push(
        `<rect x="${railX}" y="${panelY}" width="${railW}" height="${panelH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      railParts.push(
        `<text x="${railX + 24}" y="${panelY + 38}" font-size="14" font-weight="700" fill="${theme.primaryHex}">SUMMARY</text>`,
      );
      railParts.push(
        renderBulletListSvg({
          x: railX + 24,
          yTop: panelY + 60,
          widthPx: railW - 48,
          heightPx: panelH - 80,
          items: insightItems,
          fontSizePx: 17,
          textFill: theme.textPrimaryHex,
          bulletFill: theme.primaryHex,
          maxLinesPerItem: 4,
        }),
      );
      groups.push(
        `<g id="table-summary-rail" data-pptx-bounds="${railX} ${panelY} ${railW} ${panelH}">${railParts.join('')}</g>`,
      );
    }

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'three_card') {
    const title = bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Three Core Pillars';
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const cards = [
      bag.getCardSpec('01 · Pillar One', 'CARD_1', 'card_1', 'card1', 'col_1', 'pillar_1'),
      bag.getCardSpec('02 · Pillar Two', 'CARD_2', 'card_2', 'card2', 'col_2', 'pillar_2'),
      bag.getCardSpec('03 · Pillar Three', 'CARD_3', 'card_3', 'card3', 'col_3', 'pillar_3'),
    ];
    const gap = 28;
    const cardW = Math.floor((contentW - gap * 2) / 3);
    const cardY = chrome.contentTopPx;
    const cardH = heightPx - cardY - 56;

    cards.forEach((card, idx) => {
      const cx = marginX + idx * (cardW + gap);
      const badgeNum = String(idx + 1).padStart(2, '0');
      const parts: string[] = [];
      parts.push(
        `<rect x="${cx}" y="${cardY}" width="${cardW}" height="${cardH}" rx="16" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      parts.push(
        `<rect x="${cx + 28}" y="${cardY + 28}" width="44" height="32" rx="8" fill="${theme.primaryHex}"/>`,
      );
      parts.push(
        `<text x="${cx + 50}" y="${cardY + 50}" font-size="15" font-weight="700" text-anchor="middle" fill="#FFFFFF">${badgeNum}</text>`,
      );

      const headingBlock = renderTextBlockSvg({
        x: cx + 28,
        yTop: cardY + 76,
        maxWidthPx: cardW - 56,
        text: card.label,
        fontSizePx: 22,
        fontWeight: '700',
        fill: theme.textPrimaryHex,
        maxLines: 2,
      });
      parts.push(headingBlock.xml);

      let bodyTop = cardY + 86 + headingBlock.heightUsedPx;
      if (card.value) {
        parts.push(
          `<text x="${cx + 28}" y="${bodyTop + 30}" font-size="30" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(card.value)}</text>`,
        );
        bodyTop += 46;
      }

      parts.push(
        `<line x1="${cx + 28}" y1="${bodyTop}" x2="${cx + cardW - 28}" y2="${bodyTop}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );

      if (card.items.length > 0) {
        parts.push(
          renderBulletListSvg({
            x: cx + 28,
            yTop: bodyTop + 18,
            widthPx: cardW - 56,
            heightPx: cardY + cardH - bodyTop - 36,
            items: card.items,
            fontSizePx: 17,
            textFill: theme.textPrimaryHex,
            bulletFill: theme.primaryHex,
            maxLinesPerItem: 3,
          }),
        );
      } else if (card.subtext) {
        parts.push(
          renderTextBlockSvg({
            x: cx + 28,
            yTop: bodyTop + 18,
            maxWidthPx: cardW - 56,
            text: card.subtext,
            fontSizePx: 17,
            fill: theme.textMutedHex,
            maxLines: 6,
          }).xml,
        );
      }

      groups.push(
        `<g id="three-card-${idx + 1}" data-pptx-bounds="${cx} ${cardY} ${cardW} ${cardH}">${parts.join('')}</g>`,
      );
    });

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'two_column' || archetype === 'comparison') {
    const title =
      bag.getText('PAGE_TITLE', 'TITLE', 'title') ??
      (archetype === 'comparison' ? 'Side-by-Side Comparison' : 'Two-Column Synthesis');
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const leftCard = bag.getCardSpec(
      bag.getText('LEFT_TITLE', 'left_title', 'leftTitle') ?? 'Option A / Current State',
      'LEFT_CONTENT',
      'left_content',
      'leftContent',
      'left',
      'BODY_TEXT',
    );
    const rightCard = bag.getCardSpec(
      bag.getText('RIGHT_TITLE', 'right_title', 'rightTitle') ?? 'Option B / Target State',
      'RIGHT_CONTENT',
      'right_content',
      'rightContent',
      'right',
    );

    const gap = 32;
    const colW = Math.floor((contentW - gap) / 2);
    const colY = chrome.contentTopPx;
    const colH = heightPx - colY - 56;

    [leftCard, rightCard].forEach((col, idx) => {
      const cx = marginX + idx * (colW + gap);
      const accent =
        archetype === 'comparison' && idx === 0 ? theme.textMutedHex : theme.primaryHex;
      const parts: string[] = [];
      parts.push(
        `<rect x="${cx}" y="${colY}" width="${colW}" height="${colH}" rx="16" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      parts.push(
        `<rect x="${cx}" y="${colY}" width="${colW}" height="6" rx="3" fill="${accent}"/>`,
      );
      const head = renderTextBlockSvg({
        x: cx + 28,
        yTop: colY + 26,
        maxWidthPx: colW - 56,
        text: col.label,
        fontSizePx: 23,
        fontWeight: '700',
        fill: theme.textPrimaryHex,
        maxLines: 2,
      });
      parts.push(head.xml);
      const sepY = colY + 38 + head.heightUsedPx;
      parts.push(
        `<line x1="${cx + 28}" y1="${sepY}" x2="${cx + colW - 28}" y2="${sepY}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      if (col.items.length > 0) {
        parts.push(
          renderBulletListSvg({
            x: cx + 28,
            yTop: sepY + 20,
            widthPx: colW - 56,
            heightPx: colY + colH - sepY - 36,
            items: col.items,
            fontSizePx: 18,
            textFill: theme.textPrimaryHex,
            bulletFill: accent,
            maxLinesPerItem: 3,
          }),
        );
      }
      groups.push(
        `<g id="column-card-${idx + 1}" data-pptx-bounds="${cx} ${colY} ${colW} ${colH}">${parts.join('')}</g>`,
      );
    });

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'timeline') {
    const title = bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Execution Roadmap & Timeline';
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const stepSpecs = [
      bag.getCardSpec('Phase 1', 'STEP_1', 'step_1', 'step1', 'phase_1'),
      bag.getCardSpec('Phase 2', 'STEP_2', 'step_2', 'step2', 'phase_2'),
      bag.getCardSpec('Phase 3', 'STEP_3', 'step_3', 'step3', 'phase_3'),
      bag.getCardSpec('Phase 4', 'STEP_4', 'step_4', 'step4', 'phase_4'),
    ];
    const activeSteps = stepSpecs.filter((s) => s.items.length > 0 || s.value !== undefined);
    const steps = activeSteps.length >= 2 ? activeSteps : stepSpecs;
    const takeaway = bag.getText('KEY_MESSAGE', 'key_message', 'takeaway', 'summary');

    const count = steps.length;
    const gap = 22;
    const stepW = Math.floor((contentW - gap * (count - 1)) / count);
    const axisY = chrome.contentTopPx + 26;
    const cardY = axisY + 34;
    const cardH = heightPx - cardY - (takeaway ? 124 : 56);

    // Connecting horizontal axis line
    groups.push(
      `<g id="timeline-axis" data-pptx-bounds="${marginX} ${axisY - 18} ${contentW} 36">` +
        `<line x1="${marginX + 24}" y1="${axisY}" x2="${widthPx - marginX - 24}" y2="${axisY}" stroke="${theme.borderHex}" stroke-width="3"/>` +
        steps
          .map((_, idx) => {
            const nodeX = Math.round(marginX + idx * (stepW + gap) + 28);
            return (
              `<circle cx="${nodeX}" cy="${axisY}" r="14" fill="${theme.primaryHex}"/>` +
              `<text x="${nodeX}" y="${axisY + 5}" font-size="13" font-weight="700" text-anchor="middle" fill="#FFFFFF">${idx + 1}</text>`
            );
          })
          .join('') +
        `</g>`,
    );

    steps.forEach((step, idx) => {
      const sx = marginX + idx * (stepW + gap);
      const parts: string[] = [];
      parts.push(
        `<rect x="${sx}" y="${cardY}" width="${stepW}" height="${cardH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      const head = renderTextBlockSvg({
        x: sx + 22,
        yTop: cardY + 22,
        maxWidthPx: stepW - 44,
        text: step.label,
        fontSizePx: 20,
        fontWeight: '700',
        fill: theme.textPrimaryHex,
        maxLines: 2,
      });
      parts.push(head.xml);
      if (step.items.length > 0) {
        parts.push(
          renderBulletListSvg({
            x: sx + 22,
            yTop: cardY + 34 + head.heightUsedPx,
            widthPx: stepW - 44,
            heightPx: cardH - head.heightUsedPx - 52,
            items: step.items,
            fontSizePx: 16,
            textFill: theme.textPrimaryHex,
            bulletFill: theme.primaryHex,
            maxLinesPerItem: 3,
          }),
        );
      }
      groups.push(
        `<g id="timeline-step-${idx + 1}" data-pptx-bounds="${sx} ${cardY} ${stepW} ${cardH}">${parts.join('')}</g>`,
      );
    });

    if (takeaway) {
      const barY = cardY + cardH + 16;
      groups.push(
        `<g id="timeline-takeaway" data-pptx-bounds="${marginX} ${barY} ${contentW} 52">` +
          `<rect x="${marginX}" y="${barY}" width="${contentW}" height="52" rx="10" fill="${theme.surfaceHex}" stroke="${theme.primaryHex}" stroke-width="1.5"/>` +
          `<text x="${marginX + 22}" y="${barY + 32}" font-size="16" font-weight="600" fill="${theme.textPrimaryHex}">${xmlEscapeTextBody(takeaway)}</text>` +
          `</g>`,
      );
    }

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'data_story') {
    const title = bag.getText('PAGE_TITLE', 'TITLE', 'title') ?? 'Core Evidence & Narrative';
    const heroMessage =
      bag.getText('KEY_MESSAGE', 'key_message', 'headline', 'statement') ?? title;
    const bodyItems = bag.getItems('CONTENT_AREA', 'SUBTITLE', 'body', 'content', 'evidence');
    const source = bag.getText('SOURCE', 'source', 'footer');
    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const panelY = chrome.contentTopPx;
    const panelH = heightPx - panelY - 56;
    const parts: string[] = [];
    parts.push(
      `<rect x="${marginX}" y="${panelY}" width="${contentW}" height="${panelH}" rx="18" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
    );
    parts.push(
      `<rect x="${marginX + 36}" y="${panelY + 42}" width="6" height="96" rx="3" fill="${theme.primaryHex}"/>`,
    );
    const heroBlock = renderTextBlockSvg({
      x: marginX + 62,
      yTop: panelY + 40,
      maxWidthPx: contentW - 110,
      text: heroMessage,
      fontSizePx: 32,
      fontWeight: '700',
      fill: theme.textPrimaryHex,
      lineHeightRatio: 1.3,
      maxLines: 3,
    });
    parts.push(heroBlock.xml);

    if (bodyItems.length > 0) {
      const listTop = panelY + 64 + Math.max(96, heroBlock.heightUsedPx);
      parts.push(
        renderBulletListSvg({
          x: marginX + 62,
          yTop: listTop,
          widthPx: contentW - 110,
          heightPx: panelY + panelH - listTop - 32,
          items: bodyItems,
          fontSizePx: 19,
          textFill: theme.textMutedHex,
          bulletFill: theme.primaryHex,
          maxLinesPerItem: 2,
        }),
      );
    }

    groups.push(
      `<g id="data-story-body" data-pptx-bounds="${marginX} ${panelY} ${contentW} ${panelH}">${parts.join('')}</g>`,
    );
    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  } else if (archetype === 'closing') {
    const title = bag.getText('TITLE', 'PAGE_TITLE', 'title') ?? 'Thank You & Next Steps';
    const subtitle =
      bag.getText('SUBTITLE', 'KEY_MESSAGE', 'subtitle', 'contact', 'cta') ??
      'Questions & Discussion';
    const items = bag.getItems('CONTENT_AREA', 'next_steps', 'items', 'bullets');

    groups.push(
      `<g id="closing-card" data-pptx-bounds="64 96 ${contentW} ${heightPx - 192}">` +
        `<rect x="64" y="96" width="${contentW}" height="${heightPx - 192}" rx="24" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>` +
        `<rect x="64" y="96" width="${contentW}" height="8" rx="4" fill="${theme.primaryHex}"/>` +
        `<text x="120" y="176" font-size="14" font-weight="700" fill="${theme.primaryHex}">${xmlEscapeTextBody(theme.brandName.toUpperCase())}</text>` +
        renderTextBlockSvg({
          x: 120,
          yTop: 204,
          maxWidthPx: contentW - 160,
          text: title,
          fontSizePx: 46,
          fontWeight: '700',
          fill: theme.textPrimaryHex,
          maxLines: 2,
        }).xml +
        renderTextBlockSvg({
          x: 120,
          yTop: 332,
          maxWidthPx: contentW - 160,
          text: subtitle,
          fontSizePx: 22,
          fill: theme.textMutedHex,
          maxLines: 2,
        }).xml +
        (items.length > 0
          ? renderBulletListSvg({
              x: 120,
              yTop: 410,
              widthPx: contentW - 160,
              heightPx: 170,
              items,
              fontSizePx: 18,
              textFill: theme.textPrimaryHex,
              bulletFill: theme.primaryHex,
              maxLinesPerItem: 2,
            })
          : '') +
        `</g>`,
    );
  } else {
    // Generic fallback structured layout supporting ANY custom `pageKey` & arbitrary slots
    const reservedMetaKeys = new Set([
      'title',
      'pagetitle',
      'subtitle',
      'kicker',
      'eyebrow',
      'source',
      'footer',
    ]);
    const title =
      bag.getText('PAGE_TITLE', 'TITLE', 'title') ??
      input.pageKey.replace(/[_-]+/g, ' ').replace(/\b\w/g, (m) => m.toUpperCase());
    const subtitle = bag.getText('SUBTITLE', 'subtitle');
    const kicker = bag.getText('kicker', 'eyebrow');
    const source = bag.getText('SOURCE', 'source', 'footer');

    const chrome = renderSlideHeaderAndFooterChrome({
      title,
      subtitle,
      kicker,
      source,
      theme,
      widthPx,
      heightPx,
      slideIndex: input.slideIndex,
      totalSlides: input.totalSlides,
    });
    groups.push(chrome.headerXml);

    const remainingEntries = bag
      .getAllEntries()
      .filter((e) => !reservedMetaKeys.has(normalizeSlotKey(e.rawKey)));

    const panelY = chrome.contentTopPx;
    const panelH = heightPx - panelY - 56;

    if (remainingEntries.length > 1 && remainingEntries.length <= 4) {
      const count = remainingEntries.length;
      const gap = 24;
      const cardW = Math.floor((contentW - gap * (count - 1)) / count);
      remainingEntries.forEach((entry, idx) => {
        const cx = marginX + idx * (cardW + gap);
        const card = bag.getCardSpec(
          entry.rawKey.replace(/[_-]+/g, ' '),
          entry.rawKey,
        );
        const parts: string[] = [];
        parts.push(
          `<rect x="${cx}" y="${panelY}" width="${cardW}" height="${panelH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
        );
        parts.push(
          `<rect x="${cx}" y="${panelY}" width="${cardW}" height="5" rx="2.5" fill="${theme.primaryHex}"/>`,
        );
        const head = renderTextBlockSvg({
          x: cx + 24,
          yTop: panelY + 24,
          maxWidthPx: cardW - 48,
          text: card.label,
          fontSizePx: 20,
          fontWeight: '700',
          fill: theme.textPrimaryHex,
          maxLines: 2,
        });
        parts.push(head.xml);
        if (card.items.length > 0) {
          parts.push(
            renderBulletListSvg({
              x: cx + 24,
              yTop: panelY + 38 + head.heightUsedPx,
              widthPx: cardW - 48,
              heightPx: panelH - head.heightUsedPx - 58,
              items: card.items,
              fontSizePx: 17,
              textFill: theme.textPrimaryHex,
              bulletFill: theme.primaryHex,
            }),
          );
        }
        groups.push(
          `<g id="content-card-${idx + 1}" data-pptx-bounds="${cx} ${panelY} ${cardW} ${panelH}">${parts.join('')}</g>`,
        );
      });
    } else {
      const items =
        remainingEntries.length === 1
          ? bag.getItems(remainingEntries[0]!.rawKey)
          : bag.getItems('CONTENT_AREA', 'BODY_TEXT', 'body', 'content', 'bullets');
      const parts: string[] = [];
      parts.push(
        `<rect x="${marginX}" y="${panelY}" width="${contentW}" height="${panelH}" rx="14" fill="${theme.surfaceHex}" stroke="${theme.borderHex}" stroke-width="1"/>`,
      );
      if (items.length > 0) {
        parts.push(
          renderBulletListSvg({
            x: marginX + 32,
            yTop: panelY + 32,
            widthPx: contentW - 64,
            heightPx: panelH - 64,
            items,
            fontSizePx: 20,
            textFill: theme.textPrimaryHex,
            bulletFill: theme.primaryHex,
            maxLinesPerItem: 3,
          }),
        );
      }
      groups.push(
        `<g id="content-main-panel" data-pptx-bounds="${marginX} ${panelY} ${contentW} ${panelH}">${parts.join('')}</g>`,
      );
    }

    if (chrome.footerXml) {
      groups.push(chrome.footerXml);
    }
  }

  return (
    `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPx}" height="${heightPx}" ` +
    `viewBox="0 0 ${widthPx} ${heightPx}" lang="zh-CN" font-family="${theme.fontFamily}">` +
    `${groups.join('')}</svg>`
  );
}

// --- Native Editable Chart & OMML Formula SVG Group Synthesizers ---

interface UpstreamChartTypeMapping {
  readonly type: string;
  readonly grouping?: 'clustered' | 'stacked';
  readonly lineStyle?: 'line' | 'lineMarker';
  readonly kind: 'category' | 'pie' | 'xy' | 'chartex';
  readonly supportsDataLabels: boolean;
}

const CHART_TYPE_MAP: Record<NativeChartSpec['chartType'], UpstreamChartTypeMapping> = {
  COLUMN_CLUSTERED: { type: 'column', grouping: 'clustered', kind: 'category', supportsDataLabels: true },
  COLUMN_STACKED: { type: 'column', grouping: 'stacked', kind: 'category', supportsDataLabels: true },
  BAR_CLUSTERED: { type: 'bar', grouping: 'clustered', kind: 'category', supportsDataLabels: true },
  BAR_STACKED: { type: 'bar', grouping: 'stacked', kind: 'category', supportsDataLabels: true },
  LINE: { type: 'line', lineStyle: 'line', kind: 'category', supportsDataLabels: true },
  LINE_MARKERS: { type: 'line', lineStyle: 'lineMarker', kind: 'category', supportsDataLabels: true },
  AREA: { type: 'area', kind: 'category', supportsDataLabels: true },
  PIE: { type: 'pie', kind: 'pie', supportsDataLabels: false },
  DOUGHNUT: { type: 'doughnut', kind: 'pie', supportsDataLabels: false },
  SCATTER: { type: 'scatter', kind: 'xy', supportsDataLabels: false },
  RADAR: { type: 'radar', kind: 'category', supportsDataLabels: false },
  WATERFALL: { type: 'waterfall', kind: 'chartex', supportsDataLabels: false },
  FUNNEL: { type: 'funnel', kind: 'chartex', supportsDataLabels: false },
  TREEMAP: { type: 'treemap', kind: 'chartex', supportsDataLabels: false },
};

function resolveChartSeriesColors(
  spec: NativeChartSpec,
  brandPalette?: readonly string[] | Record<string, string>,
): string[] {
  let fallbackColors = ['#D97757', '#334155', '#2563EB', '#0D9488', '#D97706', '#64748B'];
  if (Array.isArray(brandPalette) && brandPalette.length > 0) {
    fallbackColors = brandPalette.map((c) => cleanHexColor(c, '#2563EB'));
  } else if (brandPalette && typeof brandPalette === 'object' && !Array.isArray(brandPalette)) {
    const p = brandPalette as Record<string, string>;
    fallbackColors = buildChartColorSequence(
      p.primaryHex ?? p.primary ?? '#D97757',
      p.secondaryHex ?? p['neutral-dark'] ?? '#334155',
      p.accentHex ?? p.accent ?? '#2563EB',
    );
  }

  return spec.series.map((s, idx) =>
    cleanHexColor(s.colorHex, fallbackColors[idx % fallbackColors.length] ?? '#2563EB'),
  );
}

/**
 * Renders a JSON-authoritative native editable PowerPoint chart SVG `<g>` marker
 * (`data-pptx-replace-with="chart" data-pptx-native-authority="json"`), converting
 * `boundsPt` (`960x540pt`) to `1280x720` `svg_px` (`svg_px = pt * 4 / 3`).
 *
 * When compiled via `create_pptx_with_native_svg(..., native_objects=True)`, upstream
 * generates real `<c:chartSpace>` / `<cx:chartSpace>` XML plus embedded `.xlsx` workbook!
 */
export function renderNativeChartGroupSvg(
  elementId: string,
  spec: NativeChartSpec,
  boundsPt: BoundsPt,
  brandPalette?: readonly string[] | Record<string, string>,
): string {
  const safeId = sanitizeSvgId(elementId, 'chart_1');
  const rect = boundsPtToSvgPx(boundsPt);
  const mapping = CHART_TYPE_MAP[spec.chartType];
  const seriesColors = resolveChartSeriesColors(spec, brandPalette);
  const categories = spec.categories.length > 0 ? [...spec.categories] : ['Category 1'];

  const payload: Record<string, unknown> = {
    name: safeId,
    x: rect.x,
    y: rect.y,
    width: rect.width,
    height: rect.height,
    type: mapping.type,
    ...(spec.title ? { title: spec.title } : {}),
    ...(spec.showLegend !== undefined ? { show_legend: spec.showLegend } : {}),
    style: {
      colors: seriesColors.length > 0 ? seriesColors : ['#D97757'],
      font_family: 'Arial',
    },
  };

  if (mapping.grouping) {
    payload.grouping = mapping.grouping;
  }
  if (mapping.lineStyle) {
    payload.line_style = mapping.lineStyle;
  }
  if (spec.showDataLabels && mapping.supportsDataLabels) {
    payload.data_labels = true;
  }

  if (mapping.kind === 'xy') {
    const parsedNumericX = categories.map((c) => Number(c));
    const allNumericCategories =
      parsedNumericX.length > 0 && parsedNumericX.every((n) => Number.isFinite(n));
    payload.series = spec.series.map((s, sIdx) => {
      const yVals = s.values.length > 0 ? [...s.values] : [0];
      const xVals = yVals.map((_, i) =>
        allNumericCategories && parsedNumericX[i] !== undefined ? parsedNumericX[i]! : i + 1,
      );
      return {
        name: s.name || `Series ${sIdx + 1}`,
        x: xVals,
        y: yVals,
      };
    });
  } else if (mapping.kind === 'pie' || mapping.kind === 'chartex') {
    const first = spec.series[0] ?? { name: 'Series 1', values: categories.map(() => 1) };
    const normalizedValues = categories.map((_, i) => first.values[i] ?? 0);
    payload.categories = categories;
    payload.series = [
      {
        name: first.name || 'Series 1',
        values: normalizedValues,
      },
    ];
  } else {
    payload.categories = categories;
    payload.series = spec.series.map((s, sIdx) => ({
      name: s.name || `Series ${sIdx + 1}`,
      values: categories.map((_, i) => s.values[i] ?? 0),
    }));
  }

  const jsonEscaped = xmlEscapeTextBody(JSON.stringify(payload));
  return (
    `<g id="${safeId}" data-pptx-bounds="${rect.x} ${rect.y} ${rect.width} ${rect.height}" ` +
    `data-pptx-replace-with="chart" data-pptx-native-authority="json">` +
    `<metadata type="application/json">${jsonEscaped}</metadata>` +
    `<rect x="${rect.x}" y="${rect.y}" width="${rect.width}" height="${rect.height}" rx="8" fill="#FFFFFF"/>` +
    `</g>`
  );
}

function mapFormulaAlignment(
  align?: ParagraphAlignmentName,
): { readonly jsonAlign: 'left' | 'center' | 'right'; readonly svgAnchor: 'start' | 'middle' | 'end' } {
  if (align === 'LEFT' || align === 'START') {
    return { jsonAlign: 'left', svgAnchor: 'start' };
  }
  if (align === 'RIGHT' || align === 'END') {
    return { jsonAlign: 'right', svgAnchor: 'end' };
  }
  return { jsonAlign: 'center', svgAnchor: 'middle' };
}

/**
 * Renders a native Office Math (`<m:oMathPara>`) formula SVG `<g>` marker
 * (`data-pptx-replace-with="formula"`), converting `boundsPt` and `fontSizePt`
 * (`pt * 4 / 3`) to `1280x720` `svg_px`.
 */
export function renderFormulaGroupSvg(
  elementId: string,
  latex: string,
  boundsPt: BoundsPt,
  style?: FormulaStyleOptions,
): string {
  const safeId = sanitizeSvgId(elementId, 'formula_1');
  const rect = boundsPtToSvgPx(boundsPt);
  const fontSizePt = style?.fontSizePt ?? 20;
  const fontSizePx = Math.min(400, Math.max(8, ptToSvgPx(fontSizePt)));
  const colorHex = cleanHexColor(style?.colorHex, '#0F172A');
  const { jsonAlign, svgAnchor } = mapFormulaAlignment(style?.align);

  const textX =
    jsonAlign === 'left'
      ? Math.round(rect.x + 8)
      : jsonAlign === 'right'
        ? Math.round(rect.x + rect.width - 8)
        : Math.round(rect.x + rect.width / 2);
  const textY = Math.round(rect.y + rect.height / 2 + fontSizePx * 0.34);

  const payload = {
    name: safeId,
    latex: latex.trim(),
    x: rect.x,
    y: rect.y,
    width: rect.width,
    height: rect.height,
    font_size: fontSizePx,
    color: colorHex,
    align: jsonAlign,
  };

  const jsonEscaped = xmlEscapeTextBody(JSON.stringify(payload));
  return (
    `<g id="${safeId}" data-pptx-bounds="${rect.x} ${rect.y} ${rect.width} ${rect.height}" ` +
    `data-pptx-replace-with="formula">` +
    `<metadata type="application/json">${jsonEscaped}</metadata>` +
    `<text x="${textX}" y="${textY}" font-size="${Math.round(fontSizePx)}" fill="${colorHex}" ` +
    `text-anchor="${svgAnchor}">${xmlEscape(latex.trim())}</text>` +
    `</g>`
  );
}

/**
 * Embeds one or more native overlay `<g>` markers (from `renderNativeChartGroupSvg`
 * or `renderFormulaGroupSvg`) into a slide's SVG prior to $O(1)$ batch compilation.
 * Automatically normalizes `960x540` `pt` slide SVGs to `1280x720` `svg_px` first so
 * overlay `svg_px` coordinates align 1:1.
 */
export function injectOverlayGroupsIntoSlideSvg(
  baseSvg: string,
  overlayGroupsSvg: readonly string[],
): string {
  if (overlayGroupsSvg.length === 0) {
    return baseSvg;
  }
  const normalizedBase = normalizeSlideSvgMarkup(baseSvg);
  const closeIdx = normalizedBase.lastIndexOf('</svg>');
  if (closeIdx < 0) {
    return `${normalizedBase}${overlayGroupsSvg.join('')}`;
  }
  return (
    normalizedBase.slice(0, closeIdx) +
    overlayGroupsSvg.join('') +
    normalizedBase.slice(closeIdx)
  );
}
