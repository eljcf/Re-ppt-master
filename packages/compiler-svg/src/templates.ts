import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { basename, join } from 'node:path';
import type {
  BoundsPt,
  TemplateAssetKind,
  TemplateContractDetail,
  TemplatePagePrototype,
  TemplateSlotContract,
  TemplateSummary,
} from '@re-ppt-master/script-api';
import { resolveTemplatesRootDir } from './paths.js';

export type TemplateCategory = 'brand' | 'layout' | 'deck';

export interface BrandTemplateMeta {
  readonly category: 'brand';
  readonly id: string;
  readonly name: string;
  readonly palette: {
    readonly primaryHex: string;
    readonly secondaryHex: string;
    readonly accentHex: string;
    readonly surfaceHex: string;
    readonly textPrimaryHex: string;
    readonly textMutedHex: string;
  };
  readonly typography: {
    readonly headingFont: string;
    readonly bodyFont: string;
    readonly monoFont?: string;
  };
}

export interface LayoutSlotMeta {
  readonly key: string;
  readonly role: 'title' | 'subtitle' | 'body' | 'metric' | 'chart' | 'media' | 'table';
  readonly boundsPt: BoundsPt;
  readonly required?: boolean;
}

export interface LayoutTemplateMeta {
  readonly category: 'layout';
  readonly id: string;
  readonly name: string;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly slots: readonly LayoutSlotMeta[];
}

export interface DeckTemplateMeta {
  readonly category: 'deck';
  readonly id: string;
  readonly name: string;
  readonly defaultBrandId: string;
  readonly recommendedLayouts: readonly string[];
  readonly tags: readonly string[];
}

export type TemplateMetadata = BrandTemplateMeta | LayoutTemplateMeta | DeckTemplateMeta;

export interface TemplateRegistryPort {
  list(category?: TemplateCategory): readonly TemplateMetadata[];
  getBrand(id: string): BrandTemplateMeta | undefined;
  getLayout(id: string): LayoutTemplateMeta | undefined;
  getDeck(id: string): DeckTemplateMeta | undefined;
}

export interface TemplateCatalogPort extends TemplateRegistryPort {
  readonly templatesRootDir: string;
  listTemplates(kind?: TemplateAssetKind): TemplateSummary[];
  inspectTemplate(kind: TemplateAssetKind, id: string): TemplateContractDetail;
}

export const BUILTIN_BRAND_TEMPLATES: readonly BrandTemplateMeta[] = Object.freeze([
  {
    category: 'brand',
    id: 'anthropic',
    name: 'Anthropic / Claude',
    palette: {
      primaryHex: '#D97757',
      secondaryHex: '#191919',
      accentHex: '#D97757',
      surfaceHex: '#F8FAFC',
      textPrimaryHex: '#191919',
      textMutedHex: '#64748B',
    },
    typography: {
      headingFont: 'Arial, Microsoft YaHei, sans-serif',
      bodyFont: 'Arial, Microsoft YaHei, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'mckinsey',
    name: 'McKinsey',
    palette: {
      primaryHex: '#051C2C',
      secondaryHex: '#2251FF',
      accentHex: '#00A9F4',
      surfaceHex: '#F5F7FA',
      textPrimaryHex: '#051C2C',
      textMutedHex: '#5C6B77',
    },
    typography: {
      headingFont: 'Georgia, Microsoft YaHei, serif',
      bodyFont: 'Arial, Microsoft YaHei, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'tencent',
    name: 'Tencent',
    palette: {
      primaryHex: '#3458B0',
      secondaryHex: '#0F172A',
      accentHex: '#0052D9',
      surfaceHex: '#F6F8FC',
      textPrimaryHex: '#0F172A',
      textMutedHex: '#64748B',
    },
    typography: {
      headingFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      bodyFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'google',
    name: 'Google',
    palette: {
      primaryHex: '#4285F4',
      secondaryHex: '#34A853',
      accentHex: '#EA4335',
      surfaceHex: '#F8F9FA',
      textPrimaryHex: '#202124',
      textMutedHex: '#5F6368',
    },
    typography: {
      headingFont: 'Arial, Microsoft YaHei, sans-serif',
      bodyFont: 'Arial, Microsoft YaHei, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'nvidia',
    name: 'NVIDIA',
    palette: {
      primaryHex: '#76B900',
      secondaryHex: '#1A1A1A',
      accentHex: '#76B900',
      surfaceHex: '#F4F6F1',
      textPrimaryHex: '#1A1A1A',
      textMutedHex: '#5A5F55',
    },
    typography: {
      headingFont: 'Arial, Microsoft YaHei, sans-serif',
      bodyFont: 'Arial, Microsoft YaHei, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'alibaba',
    name: 'Alibaba',
    palette: {
      primaryHex: '#FF6A00',
      secondaryHex: '#111827',
      accentHex: '#FF6A00',
      surfaceHex: '#F8FAFC',
      textPrimaryHex: '#111827',
      textMutedHex: '#64748B',
    },
    typography: {
      headingFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      bodyFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
  {
    category: 'brand',
    id: 'huawei',
    name: 'Huawei',
    palette: {
      primaryHex: '#CF0A2C',
      secondaryHex: '#1A1A1A',
      accentHex: '#CF0A2C',
      surfaceHex: '#F7F7F8',
      textPrimaryHex: '#1A1A1A',
      textMutedHex: '#666666',
    },
    typography: {
      headingFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      bodyFont: 'PingFang SC, Microsoft YaHei, Arial, sans-serif',
      monoFont: 'Menlo, Consolas, monospace',
    },
  },
]);

export interface FileSystemTemplateCatalogOptions {
  readonly templatesRootDir?: string;
  readonly startDir?: string;
}

interface RawBrandIndexEntry {
  readonly summary?: string;
  readonly primary_color?: string;
}

interface RawLayoutIndexEntry {
  readonly summary?: string;
  readonly canvas_format?: string;
  readonly page_count?: number;
  readonly page_types?: readonly string[];
}

interface RawDeckIndexEntry {
  readonly summary?: string;
  readonly canvas_format?: string;
  readonly page_count?: number;
  readonly primary_color?: string;
}

interface RawStyleIndexEntry {
  readonly summary?: string;
  readonly keywords?: readonly string[];
}

interface RawChartOrTableIndexFile {
  readonly meta?: Record<string, unknown>;
  readonly aliases?: Record<string, string>;
  readonly charts?: Record<string, { readonly summary?: string }>;
  readonly tables?: Record<string, { readonly summary?: string }>;
}

const ICON_LIBRARY_DESCRIPTIONS: Record<
  string,
  { readonly name: string; readonly summary: string; readonly viewBoxPx: [number, number] }
> = {
  'chunk-filled': {
    name: 'Chunk Filled',
    summary: 'Heavy solid 16px vector silhouettes for high-contrast badges and KPI markers.',
    viewBoxPx: [16, 16],
  },
  'tabler-filled': {
    name: 'Tabler Filled',
    summary: 'Medium rounded solid 24px bezier icons for UI and slide card headers.',
    viewBoxPx: [24, 24],
  },
  'tabler-outline': {
    name: 'Tabler Outline',
    summary: 'Clean 24px stroke line art (stroke-width 2) ideal for modern executive decks.',
    viewBoxPx: [24, 24],
  },
  'phosphor-duotone': {
    name: 'Phosphor Duotone',
    summary: 'Layered 256px duotone icons with 20% accent backplates.',
    viewBoxPx: [256, 256],
  },
  'simple-icons': {
    name: 'Simple Icons',
    summary: 'Single-color vector brand and technology logos.',
    viewBoxPx: [24, 24],
  },
};

const ALL_TEMPLATE_KINDS: readonly TemplateAssetKind[] = [
  'brand',
  'layout',
  'deck',
  'style',
  'chart',
  'table',
  'icon',
];

function svgPxToPt(px: number): number {
  return Math.round(px * 0.75 * 100) / 100;
}

function humanizeId(id: string): string {
  if (/[\u4e00-\u9fff]/.test(id)) {
    return id;
  }
  const specialNames: Record<string, string> = {
    aws: 'AWS',
    bcg: 'BCG',
    ibm: 'IBM',
    jpmorgan: 'JPMorgan Chase',
    mckinsey: 'McKinsey',
    nvidia: 'NVIDIA',
    pwc: 'PwC',
    mbb: 'MBB',
  };
  return id
    .split(/[-_]+/)
    .filter(Boolean)
    .map((token) => {
      const lower = token.toLowerCase();
      if (specialNames[lower]) {
        return specialNames[lower];
      }
      return token.charAt(0).toUpperCase() + token.slice(1);
    })
    .join(' ');
}

function readJsonSafe<T>(filePath: string): T | undefined {
  if (!existsSync(filePath)) {
    return undefined;
  }
  try {
    return JSON.parse(readFileSync(filePath, 'utf8')) as T;
  } catch {
    return undefined;
  }
}

function extractFrontmatterAndBody(markdown: string): {
  readonly frontmatter: string;
  readonly body: string;
} {
  const normalized = markdown.replace(/\r\n/g, '\n');
  if (!normalized.startsWith('---\n')) {
    return { frontmatter: '', body: normalized };
  }
  const endIdx = normalized.indexOf('\n---\n', 4);
  if (endIdx < 0) {
    return { frontmatter: '', body: normalized };
  }
  return {
    frontmatter: normalized.slice(4, endIdx),
    body: normalized.slice(endIdx + 5),
  };
}

function parseSimpleFrontmatterScalars(frontmatter: string): Record<string, string> {
  const result: Record<string, string> = {};
  for (const rawLine of frontmatter.split('\n')) {
    const match = /^([A-Za-z0-9_-]+):\s*(.+)$/.exec(rawLine);
    if (!match?.[1] || !match[2]) {
      continue;
    }
    const rawVal = match[2].trim();
    if (rawVal.startsWith('[') || rawVal.startsWith('{')) {
      result[match[1]] = rawVal;
      continue;
    }
    result[match[1]] = rawVal.replace(/^["']|["']$/g, '');
  }
  return result;
}

function parseInlineListToken(raw: string | undefined): string[] {
  if (!raw) {
    return [];
  }
  const trimmed = raw.trim();
  if (!trimmed.startsWith('[') || !trimmed.endsWith(']')) {
    return [];
  }
  return trimmed
    .slice(1, -1)
    .split(',')
    .map((item) => item.trim().replace(/^["']|["']$/g, ''))
    .filter(Boolean);
}

function stripQuotesAndBackticks(raw: string): string {
  return raw
    .trim()
    .replace(/^`+|`+$/g, '')
    .replace(/^["']|["']$/g, '')
    .replace(/"/g, '')
    .trim();
}

function parseMarkdownTableRows(markdownBody: string, sectionPattern: RegExp): string[][] {
  const lines = markdownBody.split('\n');
  let inSection = false;
  const rows: string[][] = [];
  for (const line of lines) {
    const trimmed = line.trim();
    if (/^##+\s+/.test(trimmed)) {
      if (inSection) {
        break;
      }
      if (sectionPattern.test(trimmed)) {
        inSection = true;
      }
      continue;
    }
    if (!inSection || !trimmed.startsWith('|') || !trimmed.endsWith('|')) {
      continue;
    }
    const cells = trimmed
      .slice(1, -1)
      .split('|')
      .map((c) => c.trim());
    if (cells.every((c) => /^[-:\s]+$/.test(c))) {
      continue;
    }
    rows.push(cells);
  }
  return rows;
}

function extractHexFromText(raw: string): string | undefined {
  const match = /#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})\b/.exec(raw);
  if (!match?.[1]) {
    return undefined;
  }
  const hex = match[1].toUpperCase();
  if (hex.length === 3) {
    return `#${hex
      .split('')
      .map((c) => c + c)
      .join('')}`;
  }
  return `#${hex}`;
}

function normalizePaletteFromRoles(
  rawRoles: Record<string, string>,
  fallbackPrimary = '#2563EB',
): Record<string, string> {
  const lowerMap = new Map<string, string>();
  for (const [k, v] of Object.entries(rawRoles)) {
    lowerMap.set(k.toLowerCase(), v);
  }

  const pick = (...candidates: string[]): string | undefined => {
    for (const key of candidates) {
      const exact = lowerMap.get(key.toLowerCase());
      if (exact) {
        return exact;
      }
    }
    for (const candidate of candidates) {
      for (const [k, v] of lowerMap.entries()) {
        if (k.includes(candidate.toLowerCase())) {
          return v;
        }
      }
    }
    return undefined;
  };

  const primaryHex = pick('primary', 'brand', 'red', 'blue', 'green', 'orange') ?? fallbackPrimary;
  const textPrimaryHex =
    pick('neutral-dark', 'text-primary', 'dark', 'graphite', 'ink', 'charcoal', 'black') ??
    '#111827';
  const secondaryHex =
    pick('secondary', 'accent', 'navy', 'neutral-dark', 'silver') ?? textPrimaryHex;
  const accentHex = pick('accent', 'electric', 'highlight', 'secondary') ?? primaryHex;
  const backgroundHex = pick('bg', 'background', 'white', 'canvas') ?? '#FFFFFF';
  const surfaceHex = pick('surface', 'panel', 'card', 'subtle') ?? '#F8FAFC';
  const borderHex = pick('border', 'divider', 'rule', 'line', 'silver') ?? '#E2E8F0';
  const textMutedHex =
    pick('muted-text', 'muted', 'secondary-text', 'caption', 'slate', 'gray') ?? '#64748B';

  return {
    ...rawRoles,
    primaryHex,
    secondaryHex,
    accentHex,
    backgroundHex,
    surfaceHex,
    borderHex,
    textPrimaryHex,
    textMutedHex,
  };
}

function parseDesignSpecColorsAndFonts(
  designSpecPath: string,
  fallbackPrimaryHex?: string,
): {
  readonly displayName?: string;
  readonly frontmatter: Record<string, string>;
  readonly palette: Record<string, string>;
  readonly fonts: { heading?: string; body?: string; mono?: string };
} {
  if (!existsSync(designSpecPath)) {
    return {
      frontmatter: {},
      palette: normalizePaletteFromRoles({}, fallbackPrimaryHex),
      fonts: {
        heading: 'Arial, Microsoft YaHei, sans-serif',
        body: 'Arial, Microsoft YaHei, sans-serif',
      },
    };
  }

  const content = readFileSync(designSpecPath, 'utf8');
  const { frontmatter: rawFm, body } = extractFrontmatterAndBody(content);
  const frontmatter = parseSimpleFrontmatterScalars(rawFm);

  let displayName: string | undefined;
  const overviewRows = parseMarkdownTableRows(body, /Overview/i);
  for (const row of overviewRows.slice(1)) {
    if (row[0] && /Brand Name/i.test(row[0]) && row[1]) {
      displayName = stripQuotesAndBackticks(row[1]);
      break;
    }
  }
  if (!displayName) {
    const h1Match = /^#\s+(.+)$/m.exec(body);
    if (h1Match?.[1]) {
      displayName = h1Match[1]
        .replace(/\s*[—-]\s*Design Specification.*$/i, '')
        .replace(/\s+Brand(?:\s+Family)?\s+Specification.*$/i, '')
        .trim();
    }
  }

  const rawColors: Record<string, string> = {};
  if (frontmatter.primary_color) {
    const fmHex = extractHexFromText(frontmatter.primary_color);
    if (fmHex) {
      rawColors.primary = fmHex;
    }
  }
  const colorRows = parseMarkdownTableRows(body, /Color\s+Scheme/i);
  for (const row of colorRows.slice(1)) {
    const role = row[0] ? stripQuotesAndBackticks(row[0]) : '';
    const hex = row
      .slice(1)
      .map((cell) => extractHexFromText(cell))
      .find((val): val is string => val !== undefined);
    if (role && hex) {
      rawColors[role] = hex;
    }
  }

  const typoRows = parseMarkdownTableRows(body, /Typography/i);
  let headingFont: string | undefined;
  let bodyFont: string | undefined;
  let monoFont: string | undefined;
  for (const row of typoRows.slice(1)) {
    const role = (row[0] ?? '').toLowerCase();
    const family = row[1] ? stripQuotesAndBackticks(row[1]) : '';
    if (!family) {
      continue;
    }
    if (!headingFont && (role.includes('title') || role.includes('heading'))) {
      headingFont = family;
    }
    if (!bodyFont && (role.includes('body') || role.includes('title'))) {
      bodyFont = family;
    }
    if (!monoFont && (role.includes('mono') || role.includes('code'))) {
      monoFont = family;
    }
  }

  const resolvedHeading = headingFont ?? bodyFont ?? 'Arial, Microsoft YaHei, sans-serif';
  const resolvedBody = bodyFont ?? resolvedHeading;

  return {
    displayName,
    frontmatter,
    palette: normalizePaletteFromRoles(rawColors, fallbackPrimaryHex ?? rawColors.primary),
    fonts: {
      heading: resolvedHeading,
      body: resolvedBody,
      ...(monoFont ? { mono: monoFont } : {}),
    },
  };
}

interface ParsedSvgPrototype {
  readonly fileStem: string;
  readonly pageKey: string;
  readonly title: string;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly slots: readonly TemplateSlotContract[];
  readonly layoutSlots: readonly LayoutSlotMeta[];
}

function mapPlaceholderToLayoutRole(
  placeholder: string,
): 'title' | 'subtitle' | 'body' | 'metric' | 'chart' | 'media' | 'table' {
  const lower = placeholder.toLowerCase();
  if (lower.includes('title')) {
    return 'title';
  }
  if (lower.includes('subtitle')) {
    return 'subtitle';
  }
  if (lower.includes('chart')) {
    return 'chart';
  }
  if (lower.includes('table')) {
    return 'table';
  }
  if (lower.includes('picture') || lower.includes('image') || lower.includes('media')) {
    return 'media';
  }
  if (lower.includes('kpi') || lower.includes('metric')) {
    return 'metric';
  }
  return 'body';
}

function parseSvgViewBoxPt(svgContent: string): { widthPt: number; heightPt: number } {
  const rootMatch = /<svg\b[^>]*>/i.exec(svgContent);
  const rootTag = rootMatch?.[0] ?? '';
  const vbMatch = /\bviewBox\s*=\s*["']\s*0\s+0\s+([0-9.]+)\s+([0-9.]+)\s*["']/i.exec(rootTag);
  if (vbMatch?.[1] && vbMatch[2]) {
    return {
      widthPt: svgPxToPt(Number(vbMatch[1])),
      heightPt: svgPxToPt(Number(vbMatch[2])),
    };
  }
  return { widthPt: 960, heightPt: 540 };
}

function parseSvgPrototypeFile(svgFilePath: string): ParsedSvgPrototype {
  const svgContent = readFileSync(svgFilePath, 'utf8');
  const fileStem = basename(svgFilePath, '.svg');
  const defaultKey = fileStem.replace(/^\d+_/, '');

  const rootMatch = /<svg\b[^>]*>/i.exec(svgContent);
  const rootTag = rootMatch?.[0] ?? '';
  const layoutAttr = /\bdata-pptx-layout\s*=\s*["']([^"']+)["']/i.exec(rootTag)?.[1];
  const layoutNameAttr = /\bdata-pptx-layout-name\s*=\s*["']([^"']+)["']/i.exec(rootTag)?.[1];
  const { widthPt, heightPt } = parseSvgViewBoxPt(svgContent);

  const pageKey = layoutAttr?.trim() || defaultKey;
  const title = layoutNameAttr?.trim() || humanizeId(pageKey);

  const slots: TemplateSlotContract[] = [];
  const layoutSlots: LayoutSlotMeta[] = [];
  const seenKeys = new Set<string>();

  // Match <g ... data-pptx-placeholder="..." ...> opening tags and nearby {{TOKEN}}
  const groupTagRegex = /<g\b([^>]*\bdata-pptx-placeholder\s*=\s*["'][^"']+["'][^>]*)>([\s\S]*?)<\/g>/gi;
  let match: RegExpExecArray | null;
  while ((match = groupTagRegex.exec(svgContent)) !== null) {
    const attrs = match[1] ?? '';
    const inner = match[2] ?? '';
    const role =
      /\bdata-pptx-placeholder\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1]?.trim() ?? 'object';
    const idAttr = /\bid\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1]?.trim();
    const boundsRaw = /\bdata-pptx-bounds\s*=\s*["']([^"']+)["']/i.exec(attrs)?.[1]?.trim();
    const tokenMatch = /\{\{([A-Za-z0-9_]+)\}\}/.exec(inner);

    const key =
      tokenMatch?.[1] ??
      idAttr?.replace(/-slot$/, '').replace(/-/g, '_') ??
      `${role}_${slots.length + 1}`;

    if (seenKeys.has(key)) {
      continue;
    }
    seenKeys.add(key);

    let boundsPt: BoundsPt = { left: 48, top: 48, width: 864, height: 444 };
    if (boundsRaw) {
      const nums = boundsRaw
        .split(/[\s,]+/)
        .map((n) => Number(n))
        .filter((n) => Number.isFinite(n));
      if (nums.length === 4) {
        boundsPt = {
          left: svgPxToPt(nums[0]!),
          top: svgPxToPt(nums[1]!),
          width: svgPxToPt(nums[2]!),
          height: svgPxToPt(nums[3]!),
        };
      }
    }

    const required = role === 'title';
    slots.push({
      key,
      role,
      required,
      description: `${role} slot (${boundsPt.left},${boundsPt.top} ${boundsPt.width}x${boundsPt.height}pt)`,
    });
    layoutSlots.push({
      key,
      role: mapPlaceholderToLayoutRole(role),
      boundsPt,
      required,
    });
  }

  return {
    fileStem,
    pageKey,
    title,
    widthPt,
    heightPt,
    slots,
    layoutSlots,
  };
}

/**
 * Offline filesystem-backed catalog scanning `templatesRootDir` (preferring
 * `<repoRoot>/skills/re-ppt-master/templates` when populated, falling back seamlessly
 * to `upstream/ppt-master/skills/ppt-master/templates`).
 *
 * Caches all index listings and parsed `TemplateContractDetail` payloads in memory.
 */
export class FileSystemTemplateCatalog implements TemplateCatalogPort {
  public readonly templatesRootDir: string;

  private summariesByKindCache: Map<TemplateAssetKind, TemplateSummary[]> | undefined;
  private readonly detailCache = new Map<string, TemplateContractDetail>();
  private readonly brandMetaCache = new Map<string, BrandTemplateMeta>();
  private readonly layoutMetaCache = new Map<string, LayoutTemplateMeta>();
  private readonly deckMetaCache = new Map<string, DeckTemplateMeta>();

  private brandsIndexCache: Record<string, RawBrandIndexEntry> | undefined;
  private layoutsIndexCache: Record<string, RawLayoutIndexEntry> | undefined;
  private decksIndexCache: Record<string, RawDeckIndexEntry> | undefined;
  private stylesIndexCache: Record<string, RawStyleIndexEntry> | undefined;
  private chartsIndexCache: RawChartOrTableIndexFile | undefined;
  private tablesIndexCache: RawChartOrTableIndexFile | undefined;

  constructor(options?: FileSystemTemplateCatalogOptions) {
    this.templatesRootDir = resolveTemplatesRootDir(options?.templatesRootDir, options?.startDir);
  }

  private getBrandsIndex(): Record<string, RawBrandIndexEntry> {
    if (!this.brandsIndexCache) {
      this.brandsIndexCache =
        readJsonSafe<Record<string, RawBrandIndexEntry>>(
          join(this.templatesRootDir, 'brands', 'brands_index.json'),
        ) ?? {};
    }
    return this.brandsIndexCache;
  }

  private getLayoutsIndex(): Record<string, RawLayoutIndexEntry> {
    if (!this.layoutsIndexCache) {
      this.layoutsIndexCache =
        readJsonSafe<Record<string, RawLayoutIndexEntry>>(
          join(this.templatesRootDir, 'layouts', 'layouts_index.json'),
        ) ?? {};
    }
    return this.layoutsIndexCache;
  }

  private getDecksIndex(): Record<string, RawDeckIndexEntry> {
    if (!this.decksIndexCache) {
      this.decksIndexCache =
        readJsonSafe<Record<string, RawDeckIndexEntry>>(
          join(this.templatesRootDir, 'decks', 'decks_index.json'),
        ) ?? {};
    }
    return this.decksIndexCache;
  }

  private getStylesIndex(): Record<string, RawStyleIndexEntry> {
    if (!this.stylesIndexCache) {
      this.stylesIndexCache =
        readJsonSafe<Record<string, RawStyleIndexEntry>>(
          join(this.templatesRootDir, 'styles', 'styles_index.json'),
        ) ?? {};
    }
    return this.stylesIndexCache;
  }

  private getChartsIndex(): RawChartOrTableIndexFile {
    if (!this.chartsIndexCache) {
      this.chartsIndexCache =
        readJsonSafe<RawChartOrTableIndexFile>(
          join(this.templatesRootDir, 'charts', 'charts_index.json'),
        ) ?? {};
    }
    return this.chartsIndexCache;
  }

  private getTablesIndex(): RawChartOrTableIndexFile {
    if (!this.tablesIndexCache) {
      this.tablesIndexCache =
        readJsonSafe<RawChartOrTableIndexFile>(
          join(this.templatesRootDir, 'tables', 'tables_index.json'),
        ) ?? {};
    }
    return this.tablesIndexCache;
  }

  private ensureSummariesLoaded(): Map<TemplateAssetKind, TemplateSummary[]> {
    if (this.summariesByKindCache) {
      return this.summariesByKindCache;
    }

    const map = new Map<TemplateAssetKind, TemplateSummary[]>();

    // 1. Brands (21)
    const brandsIndex = this.getBrandsIndex();
    const brandSummaries: TemplateSummary[] = Object.entries(brandsIndex).map(([id, entry]) => ({
      kind: 'brand',
      id,
      name: humanizeId(id),
      ...(entry.summary ? { summary: entry.summary } : {}),
      ...(entry.primary_color ? { tags: [entry.primary_color] } : {}),
    }));
    if (brandSummaries.length === 0) {
      for (const b of BUILTIN_BRAND_TEMPLATES) {
        brandSummaries.push({
          kind: 'brand',
          id: b.id,
          name: b.name,
          tags: [b.palette.primaryHex],
        });
      }
    }
    map.set('brand', brandSummaries);

    // 2. Layouts (7)
    const layoutsIndex = this.getLayoutsIndex();
    const layoutSummaries: TemplateSummary[] = Object.entries(layoutsIndex).map(([id, entry]) => ({
      kind: 'layout',
      id,
      name: humanizeId(id),
      ...(entry.summary ? { summary: entry.summary } : {}),
      tags: [
        ...(entry.canvas_format ? [entry.canvas_format] : []),
        ...(entry.page_types ?? []).slice(0, 6),
      ],
    }));
    map.set('layout', layoutSummaries);

    // 3. Decks (2)
    const decksIndex = this.getDecksIndex();
    const deckSummaries: TemplateSummary[] = Object.entries(decksIndex).map(([id, entry]) => ({
      kind: 'deck',
      id,
      name: humanizeId(id),
      ...(entry.summary ? { summary: entry.summary } : {}),
      tags: [
        ...(entry.canvas_format ? [entry.canvas_format] : []),
        ...(entry.primary_color ? [entry.primary_color] : []),
      ],
    }));
    map.set('deck', deckSummaries);

    // 4. Styles (14)
    const stylesIndex = this.getStylesIndex();
    const styleSummaries: TemplateSummary[] = Object.entries(stylesIndex).map(([id, entry]) => ({
      kind: 'style',
      id,
      name: humanizeId(id),
      ...(entry.summary ? { summary: entry.summary } : {}),
      ...(entry.keywords ? { tags: [...entry.keywords] } : {}),
    }));
    map.set('style', styleSummaries);

    // 5. Charts (33)
    const chartsFile = this.getChartsIndex();
    const chartSummaries: TemplateSummary[] = Object.entries(chartsFile.charts ?? {}).map(
      ([id, entry]) => ({
        kind: 'chart',
        id,
        name: humanizeId(id),
        ...(entry.summary ? { summary: entry.summary } : {}),
      }),
    );
    map.set('chart', chartSummaries);

    // 6. Tables (6)
    const tablesFile = this.getTablesIndex();
    const tableSummaries: TemplateSummary[] = Object.entries(tablesFile.tables ?? {}).map(
      ([id, entry]) => ({
        kind: 'table',
        id,
        name: humanizeId(id),
        ...(entry.summary ? { summary: entry.summary } : {}),
      }),
    );
    map.set('table', tableSummaries);

    // 7. Icons (5 bundled SVG icon packs)
    const iconsDir = join(this.templatesRootDir, 'icons');
    const iconSummaries: TemplateSummary[] = [];
    if (existsSync(iconsDir)) {
      const entries = readdirSync(iconsDir).sort();
      for (const entryName of entries) {
        const fullPath = join(iconsDir, entryName);
        try {
          if (!statSync(fullPath).isDirectory()) {
            continue;
          }
        } catch {
          continue;
        }
        const meta = ICON_LIBRARY_DESCRIPTIONS[entryName];
        iconSummaries.push({
          kind: 'icon',
          id: entryName,
          name: meta?.name ?? humanizeId(entryName),
          summary: meta?.summary ?? `Bundled SVG icon pack (${entryName})`,
          tags: [`${entryName}/`],
        });
      }
    }
    map.set('icon', iconSummaries);

    this.summariesByKindCache = map;
    return map;
  }

  public listTemplates(kind?: TemplateAssetKind): TemplateSummary[] {
    const byKind = this.ensureSummariesLoaded();
    if (kind !== undefined) {
      return [...(byKind.get(kind) ?? [])];
    }
    const all: TemplateSummary[] = [];
    for (const k of ALL_TEMPLATE_KINDS) {
      all.push(...(byKind.get(k) ?? []));
    }
    return all;
  }

  public inspectTemplate(kind: TemplateAssetKind, id: string): TemplateContractDetail {
    const cacheKey = `${kind}:${id}`;
    const cached = this.detailCache.get(cacheKey);
    if (cached) {
      return cached;
    }

    let detail: TemplateContractDetail;
    switch (kind) {
      case 'brand':
        detail = this.inspectBrandDetail(id);
        break;
      case 'layout':
        detail = this.inspectLayoutDetail(id);
        break;
      case 'deck':
        detail = this.inspectDeckDetail(id);
        break;
      case 'style':
        detail = this.inspectStyleDetail(id);
        break;
      case 'chart':
        detail = this.inspectChartOrTableDetail('chart', id);
        break;
      case 'table':
        detail = this.inspectChartOrTableDetail('table', id);
        break;
      case 'icon':
        detail = this.inspectIconDetail(id);
        break;
      default: {
        const exhaustive: never = kind;
        throw new Error(`Unsupported template kind: ${String(exhaustive)}`);
      }
    }

    this.detailCache.set(cacheKey, detail);
    return detail;
  }

  private resolveKeyCaseInsensitive<T>(
    dict: Record<string, T>,
    requestedId: string,
  ): { canonicalId: string; entry: T } | undefined {
    if (Object.hasOwn(dict, requestedId)) {
      return { canonicalId: requestedId, entry: dict[requestedId]! };
    }
    const lower = requestedId.toLowerCase();
    for (const [k, v] of Object.entries(dict)) {
      if (k.toLowerCase() === lower) {
        return { canonicalId: k, entry: v };
      }
    }
    return undefined;
  }

  private inspectBrandDetail(id: string): TemplateContractDetail {
    const brandsIndex = this.getBrandsIndex();
    const resolved = this.resolveKeyCaseInsensitive(brandsIndex, id);
    if (!resolved) {
      const builtin = BUILTIN_BRAND_TEMPLATES.find(
        (b) => b.id.toLowerCase() === id.toLowerCase(),
      );
      if (builtin) {
        return {
          kind: 'brand',
          id: builtin.id,
          name: builtin.name,
          canvas: { widthPt: 960, heightPt: 540 },
          palette: {
            primary: builtin.palette.primaryHex,
            ...builtin.palette,
          },
          fonts: {
            heading: builtin.typography.headingFont,
            body: builtin.typography.bodyFont,
            ...(builtin.typography.monoFont ? { mono: builtin.typography.monoFont } : {}),
          },
        };
      }
      throw new Error(`Unknown brand template "${id}".`);
    }

    const { canonicalId, entry } = resolved;
    const specPath = join(this.templatesRootDir, 'brands', canonicalId, 'templates', 'design_spec.md');
    const parsed = parseDesignSpecColorsAndFonts(specPath, entry.primary_color);

    return {
      kind: 'brand',
      id: canonicalId,
      name: parsed.displayName ?? humanizeId(canonicalId),
      canvas: { widthPt: 960, heightPt: 540 },
      palette: parsed.palette,
      fonts: parsed.fonts,
      metadata: {
        ...(entry.summary ? { summary: entry.summary } : {}),
        ...(entry.primary_color ? { primaryColor: entry.primary_color } : {}),
      },
    };
  }

  private inspectLayoutDetail(id: string): TemplateContractDetail {
    const layoutsIndex = this.getLayoutsIndex();
    const resolved = this.resolveKeyCaseInsensitive(layoutsIndex, id);
    if (!resolved) {
      throw new Error(`Unknown layout template "${id}".`);
    }

    const { canonicalId, entry } = resolved;
    const templatesDir = join(this.templatesRootDir, 'layouts', canonicalId, 'templates');
    const specPath = join(templatesDir, 'design_spec.md');
    const parsedSpec = parseDesignSpecColorsAndFonts(specPath);

    let widthPt = 960;
    let heightPt = 540;
    if (parsedSpec.frontmatter.canvas_width && parsedSpec.frontmatter.canvas_height) {
      const wPx = Number(parsedSpec.frontmatter.canvas_width);
      const hPx = Number(parsedSpec.frontmatter.canvas_height);
      if (Number.isFinite(wPx) && Number.isFinite(hPx) && wPx > 0 && hPx > 0) {
        widthPt = svgPxToPt(wPx);
        heightPt = svgPxToPt(hPx);
      }
    }

    const pages: TemplatePagePrototype[] = [];
    const aggregatedSlots: LayoutSlotMeta[] = [];

    if (existsSync(templatesDir)) {
      const svgFiles = readdirSync(templatesDir)
        .filter((f) => f.endsWith('.svg'))
        .sort();
      for (const fileName of svgFiles) {
        const proto = parseSvgPrototypeFile(join(templatesDir, fileName));
        pages.push({
          pageKey: proto.pageKey,
          title: proto.title,
          slots: proto.slots,
        });
        if (aggregatedSlots.length === 0 && proto.layoutSlots.length > 0) {
          aggregatedSlots.push(...proto.layoutSlots);
        }
      }
    }

    const layoutMeta: LayoutTemplateMeta = {
      category: 'layout',
      id: canonicalId,
      name: parsedSpec.displayName ?? humanizeId(canonicalId),
      widthPt,
      heightPt,
      slots: aggregatedSlots,
    };
    this.layoutMetaCache.set(canonicalId, layoutMeta);

    return {
      kind: 'layout',
      id: canonicalId,
      name: layoutMeta.name,
      canvas: { widthPt, heightPt },
      pages,
      metadata: {
        ...(entry.summary ? { summary: entry.summary } : {}),
        ...(entry.canvas_format ? { canvasFormat: entry.canvas_format } : {}),
        pageCount: pages.length || entry.page_count || 0,
        pageTypes: entry.page_types ?? pages.map((p) => p.pageKey),
        keywords: parseInlineListToken(parsedSpec.frontmatter.keywords),
      },
    };
  }

  private inspectDeckDetail(id: string): TemplateContractDetail {
    const decksIndex = this.getDecksIndex();
    const resolved = this.resolveKeyCaseInsensitive(decksIndex, id);
    if (!resolved) {
      throw new Error(`Unknown deck template "${id}".`);
    }

    const { canonicalId, entry } = resolved;
    const templatesDir = join(this.templatesRootDir, 'decks', canonicalId, 'templates');
    const specPath = join(templatesDir, 'design_spec.md');
    const parsedSpec = parseDesignSpecColorsAndFonts(specPath, entry.primary_color);

    let widthPt = 960;
    let heightPt = 540;
    if (parsedSpec.frontmatter.canvas_width && parsedSpec.frontmatter.canvas_height) {
      const wPx = Number(parsedSpec.frontmatter.canvas_width);
      const hPx = Number(parsedSpec.frontmatter.canvas_height);
      if (Number.isFinite(wPx) && Number.isFinite(hPx) && wPx > 0 && hPx > 0) {
        widthPt = svgPxToPt(wPx);
        heightPt = svgPxToPt(hPx);
      }
    }

    const pages: TemplatePagePrototype[] = [];
    if (existsSync(templatesDir)) {
      const svgFiles = readdirSync(templatesDir)
        .filter((f) => f.endsWith('.svg'))
        .sort();
      for (const fileName of svgFiles) {
        const proto = parseSvgPrototypeFile(join(templatesDir, fileName));
        pages.push({
          pageKey: proto.pageKey,
          title: proto.title,
          slots: proto.slots,
        });
      }
    }

    return {
      kind: 'deck',
      id: canonicalId,
      name: parsedSpec.displayName ?? humanizeId(canonicalId),
      canvas: { widthPt, heightPt },
      palette: parsedSpec.palette,
      fonts: parsedSpec.fonts,
      pages,
      metadata: {
        ...(entry.summary ? { summary: entry.summary } : {}),
        ...(entry.canvas_format ? { canvasFormat: entry.canvas_format } : {}),
        ...(entry.primary_color ? { primaryColor: entry.primary_color } : {}),
        pageCount: pages.length || entry.page_count || 0,
        keywords: parseInlineListToken(parsedSpec.frontmatter.keywords),
      },
    };
  }

  private inspectStyleDetail(id: string): TemplateContractDetail {
    const stylesIndex = this.getStylesIndex();
    const resolved = this.resolveKeyCaseInsensitive(stylesIndex, id);
    if (!resolved) {
      throw new Error(`Unknown style template "${id}".`);
    }

    const { canonicalId, entry } = resolved;
    const specPath = join(
      this.templatesRootDir,
      'styles',
      canonicalId,
      'templates',
      'design_spec.md',
    );
    const parsedSpec = parseDesignSpecColorsAndFonts(specPath);

    return {
      kind: 'style',
      id: canonicalId,
      name: parsedSpec.displayName ?? humanizeId(canonicalId),
      canvas: { widthPt: 960, heightPt: 540 },
      fonts: parsedSpec.fonts,
      metadata: {
        ...(entry.summary ? { summary: entry.summary } : {}),
        keywords: entry.keywords ?? parseInlineListToken(parsedSpec.frontmatter.keywords),
      },
    };
  }

  private inspectChartOrTableDetail(
    kind: 'chart' | 'table',
    id: string,
  ): TemplateContractDetail {
    const indexFile = kind === 'chart' ? this.getChartsIndex() : this.getTablesIndex();
    const entries = (kind === 'chart' ? indexFile.charts : indexFile.tables) ?? {};
    const aliases = indexFile.aliases ?? {};

    const aliasTarget = aliases[id] ?? aliases[id.toLowerCase()];
    const lookupId = aliasTarget ?? id;
    const resolved = this.resolveKeyCaseInsensitive(entries, lookupId);
    if (!resolved) {
      throw new Error(`Unknown ${kind} template "${id}".`);
    }

    const { canonicalId, entry } = resolved;
    const folder = kind === 'chart' ? 'charts' : 'tables';
    const svgPath = join(this.templatesRootDir, folder, `${canonicalId}.svg`);
    let canvas = { widthPt: 960, heightPt: 540 };
    let hasNativeMetadata = false;
    if (existsSync(svgPath)) {
      const svgContent = readFileSync(svgPath, 'utf8');
      canvas = parseSvgViewBoxPt(svgContent);
      hasNativeMetadata = /data-pptx-replace-with\s*=\s*["'](?:chart|table)["']/i.test(
        svgContent,
      );
    }

    return {
      kind,
      id: canonicalId,
      name: humanizeId(canonicalId),
      canvas,
      pages: [
        {
          pageKey: canonicalId,
          title: humanizeId(canonicalId),
          slots: [
            {
              key: 'TITLE',
              role: 'title',
              required: false,
              description: `${humanizeId(canonicalId)} heading`,
            },
            {
              key: canonicalId.toUpperCase(),
              role: kind,
              required: true,
              description: `Primary ${kind} visualization data carrier`,
            },
          ],
        },
      ],
      metadata: {
        ...(entry.summary ? { summary: entry.summary } : {}),
        ...(aliasTarget ? { resolvedFromAlias: id } : {}),
        nativeReplaceable: hasNativeMetadata,
      },
    };
  }

  private inspectIconDetail(id: string): TemplateContractDetail {
    const iconsDir = join(this.templatesRootDir, 'icons');
    const iconsIndex = readJsonSafe<{
      readonly collections?: Record<
        string,
        {
          readonly style?: string;
          readonly viewBox?: string;
          readonly license?: string;
          readonly upstream_count?: number;
          readonly bundled_count?: number;
          readonly bundled_icons?: readonly string[];
        }
      >;
    }>(join(iconsDir, 'icons_index.json'));

    if (id.includes('/')) {
      const [packId, iconNameRaw] = id.split('/', 2);
      const iconName = (iconNameRaw ?? '').replace(/\.svg$/i, '');
      const iconPath = join(iconsDir, packId ?? '', `${iconName}.svg`);
      if (!packId || !iconName || !existsSync(iconPath)) {
        throw new Error(`Unknown icon "${id}".`);
      }
      const packMeta = ICON_LIBRARY_DESCRIPTIONS[packId];
      const svgContent = readFileSync(iconPath, 'utf8');
      const canvas = parseSvgViewBoxPt(svgContent);
      return {
        kind: 'icon',
        id: `${packId}/${iconName}`,
        name: `${packMeta?.name ?? humanizeId(packId)} / ${iconName}`,
        canvas,
        metadata: {
          library: packId,
          iconName,
          usageAttr: `data-icon="${packId}/${iconName}"`,
        },
      };
    }

    const packDir = join(iconsDir, id);
    if (!existsSync(packDir) || !statSync(packDir).isDirectory()) {
      throw new Error(`Unknown icon library "${id}".`);
    }
    const svgFiles = readdirSync(packDir)
      .filter((f) => f.endsWith('.svg'))
      .sort();
    const packMeta = ICON_LIBRARY_DESCRIPTIONS[id];
    const indexCollection = iconsIndex?.collections?.[id];
    const [vw, vh] = packMeta?.viewBoxPx ?? [24, 24];

    return {
      kind: 'icon',
      id,
      name: packMeta?.name ?? humanizeId(id),
      canvas: { widthPt: svgPxToPt(vw), heightPt: svgPxToPt(vh) },
      metadata: {
        ...(packMeta?.summary ? { summary: packMeta.summary } : {}),
        ...(indexCollection?.style ? { style: indexCollection.style } : {}),
        ...(indexCollection?.license ? { license: indexCollection.license } : {}),
        ...(indexCollection?.upstream_count !== undefined
          ? { upstreamCount: indexCollection.upstream_count }
          : {}),
        iconCount: svgFiles.length,
        prefix: `${id}/`,
        sampleIcons: svgFiles.slice(0, 12).map((f) => `${id}/${basename(f, '.svg')}`),
      },
    };
  }

  // --- TemplateRegistryPort implementation ---

  public getBrand(id: string): BrandTemplateMeta | undefined {
    const cached = this.brandMetaCache.get(id);
    if (cached) {
      return cached;
    }
    try {
      const detail = this.inspectTemplate('brand', id);
      const p = detail.palette ?? {};
      const meta: BrandTemplateMeta = {
        category: 'brand',
        id: detail.id,
        name: detail.name,
        palette: {
          primaryHex: p.primaryHex ?? p.primary ?? '#D97757',
          secondaryHex: p.secondaryHex ?? p['neutral-dark'] ?? '#191919',
          accentHex: p.accentHex ?? p.accent ?? p.primaryHex ?? '#D97757',
          surfaceHex: p.surfaceHex ?? p.surface ?? '#F8FAFC',
          textPrimaryHex: p.textPrimaryHex ?? p['neutral-dark'] ?? '#111827',
          textMutedHex: p.textMutedHex ?? p['muted-text'] ?? '#64748B',
        },
        typography: {
          headingFont: detail.fonts?.heading ?? 'Arial, Microsoft YaHei, sans-serif',
          bodyFont: detail.fonts?.body ?? 'Arial, Microsoft YaHei, sans-serif',
          ...(detail.fonts?.mono ? { monoFont: detail.fonts.mono } : {}),
        },
      };
      this.brandMetaCache.set(id, meta);
      this.brandMetaCache.set(detail.id, meta);
      return meta;
    } catch {
      return undefined;
    }
  }

  public getLayout(id: string): LayoutTemplateMeta | undefined {
    const cached = this.layoutMetaCache.get(id);
    if (cached) {
      return cached;
    }
    try {
      const detail = this.inspectTemplate('layout', id);
      const existing = this.layoutMetaCache.get(detail.id);
      if (existing) {
        return existing;
      }
      const fallback: LayoutTemplateMeta = {
        category: 'layout',
        id: detail.id,
        name: detail.name,
        widthPt: detail.canvas?.widthPt ?? 960,
        heightPt: detail.canvas?.heightPt ?? 540,
        slots: [],
      };
      this.layoutMetaCache.set(detail.id, fallback);
      return fallback;
    } catch {
      return undefined;
    }
  }

  public getDeck(id: string): DeckTemplateMeta | undefined {
    const cached = this.deckMetaCache.get(id);
    if (cached) {
      return cached;
    }
    try {
      const detail = this.inspectTemplate('deck', id);
      const keywords = Array.isArray(detail.metadata?.keywords)
        ? (detail.metadata.keywords as string[])
        : [];
      const meta: DeckTemplateMeta = {
        category: 'deck',
        id: detail.id,
        name: detail.name,
        defaultBrandId: detail.id,
        recommendedLayouts: (detail.pages ?? []).map((p) => p.pageKey),
        tags: keywords,
      };
      this.deckMetaCache.set(id, meta);
      this.deckMetaCache.set(detail.id, meta);
      return meta;
    } catch {
      return undefined;
    }
  }

  public list(category?: TemplateCategory): readonly TemplateMetadata[] {
    const categories: readonly TemplateCategory[] = category
      ? [category]
      : ['brand', 'layout', 'deck'];
    const result: TemplateMetadata[] = [];
    for (const cat of categories) {
      const summaries = this.listTemplates(cat);
      for (const s of summaries) {
        if (cat === 'brand') {
          const b = this.getBrand(s.id);
          if (b) {
            result.push(b);
          }
        } else if (cat === 'layout') {
          const l = this.getLayout(s.id);
          if (l) {
            result.push(l);
          }
        } else if (cat === 'deck') {
          const d = this.getDeck(s.id);
          if (d) {
            result.push(d);
          }
        }
      }
    }
    return result;
  }
}
