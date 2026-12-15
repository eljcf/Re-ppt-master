import { existsSync, readFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const EMU_PER_SVG_PX = 9525;
export const ANGLE_UNITS_PER_DEG = 60_000;

/**
 * Resolves `packages/compiler-svg/assets/<fileName>` regardless of running from `src/` or `dist/`.
 */
export function resolveCompilerAssetPath(fileName: string): string {
  const here = dirname(fileURLToPath(import.meta.url));
  const candidates = [
    resolve(here, '../../assets', fileName),
    resolve(here, '../../../assets', fileName),
    join(process.cwd(), 'packages/compiler-svg/assets', fileName),
  ];
  for (const c of candidates) {
    if (existsSync(c)) {
      return c;
    }
  }
  throw new Error(`Compiler static asset "${fileName}" not found. Checked: ${candidates.join(', ')}`);
}

export function readCompilerAssetUtf8(fileName: string): string {
  return readFileSync(resolveCompilerAssetPath(fileName), 'utf8');
}

export function pxToEmu(px: number): number {
  return Math.round(px * EMU_PER_SVG_PX);
}

/**
 * Matches upstream `svg_to_pptx/drawingml/utils.py` `font_px_to_hpt`:
 * 1 svg_px = 0.75 pt = 75 hundredths of a point, rounded to nearest 0.1 pt (10 hpt).
 */
export function fontPxToHundredthsPt(px: number): number {
  const safe = Number.isFinite(px) && px > 0 ? px : 16;
  return Math.max(100, Math.round((safe * 75) / 10) * 10);
}

export function escapeXmlText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

export function normalizeHex6(raw: string | undefined, fallback = '000000'): string {
  if (!raw) return fallback;
  const t = raw.trim();
  const m6 = /^#?([0-9A-Fa-f]{6})$/.exec(t);
  if (m6?.[1]) return m6[1].toUpperCase();
  const m3 = /^#?([0-9A-Fa-f]{3})$/.exec(t);
  if (m3?.[1]) {
    return m3[1]
      .toUpperCase()
      .split('')
      .map((c) => c + c)
      .join('');
  }
  const rgbMatch = /^rgba?\(\s*([0-9.]+)\s*,\s*([0-9.]+)\s*,\s*([0-9.]+)/i.exec(t);
  if (rgbMatch) {
    const hex = [rgbMatch[1]!, rgbMatch[2]!, rgbMatch[3]!]
      .map((v) => Math.max(0, Math.min(255, Math.round(Number(v)))).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
    return hex;
  }
  const named: Record<string, string> = {
    white: 'FFFFFF',
    black: '000000',
    red: 'FF0000',
    green: '008000',
    blue: '0000FF',
    gray: '808080',
    grey: '808080',
    silver: 'C0C0C0',
    navy: '000080',
    teal: '008080',
    orange: 'FFA500',
    yellow: 'FFFF00',
    purple: '800080',
    cyan: '00FFFF',
    transparent: fallback,
  };
  return named[t.toLowerCase()] ?? fallback;
}

export interface AuxiliaryPackagePart {
  /** OPC part URI, e.g. `ppt/charts/chart1.xml`, `ppt/embeddings/workbook1.xlsx`, `ppt/media/image1.png`. */
  readonly partUri: string;
  readonly contentType?: string;
  readonly contentTypeExtDefault?: { readonly ext: string; readonly contentType: string };
  readonly bytes: Uint8Array;
  /** Optional relationships outgoing from `partUri` itself (e.g. chart1.xml -> workbook1.xlsx). */
  readonly rels?: readonly {
    readonly rId: string;
    readonly typeUri: string;
    readonly target: string;
    readonly targetMode?: 'External';
  }[];
}

export interface SlideRelationshipSpec {
  readonly rId: string;
  readonly typeUri: string;
  readonly targetPartOrExternalUri: string;
  readonly targetMode?: 'External';
}

export interface CompiledNativeObjectResult {
  /** One or more XML fragments appended into `<p:spTree>` (`<p:graphicFrame>`, `<mc:AlternateContent>`, `<p:sp>`, etc.). */
  readonly shapeXmlFragments: readonly string[];
  /** New relationships required on the owning `slideN.xml.rels`. */
  readonly slideRels: readonly SlideRelationshipSpec[];
  /** Additional package parts (chart XML, style/color XML, embedded `.xlsx`, media binaries). */
  readonly packageParts: readonly AuxiliaryPackagePart[];
  /** Optional extra XML namespaces needed on `<p:sld>` (prefix -> uri). */
  readonly extraSlideNamespaces?: Readonly<Record<string, string>>;
}

export interface NativeIdAllocator {
  nextShapeId(): number;
  nextRelId(): string;
  nextChartIndex(): number;
  nextChartExIndex(): number;
  nextWorkbookIndex(): number;
  nextMediaIndex(): number;
}

export interface NativeObjectCompilerHooks {
  readonly compileTable?: (
    payload: Record<string, unknown>,
    boundsPx: { x: number; y: number; width: number; height: number },
    allocator: NativeIdAllocator,
  ) => CompiledNativeObjectResult;
  readonly compileChart?: (
    payload: Record<string, unknown>,
    boundsPx: { x: number; y: number; width: number; height: number },
    allocator: NativeIdAllocator,
  ) => CompiledNativeObjectResult;
  readonly compileFormula?: (
    payload: Record<string, unknown>,
    boundsPx: { x: number; y: number; width: number; height: number },
    fallbackSvgText: string,
    allocator: NativeIdAllocator,
  ) => CompiledNativeObjectResult;
  readonly compileInlineFormula?: (
    latex: string,
    style: { fontSizeHpt?: number; colorHex?: string; bold?: boolean; italic?: boolean },
  ) => string;
}
