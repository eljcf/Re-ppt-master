import { spawnSync } from 'node:child_process';
import { existsSync, mkdirSync, readdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { randomBytes } from 'node:crypto';
import { basename, dirname, join, resolve } from 'node:path';
import { deflateSync } from 'node:zlib';
import {
  applySlideTransitionsToPackage,
  extractMediaFromPackage,
  OpcPackage,
  parsePptxToSnapshot,
  projectToSlideTree,
  type SlideTransitionFallbackParams,
  type UpdateChartDataFallbackParams,
  updateNativeChartDataInPackage,
  type UpdateSmartArtTextFallbackParams,
  updateSmartArtTextInPackage,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import type { SlideTreeElementNode, SlideTreePageNode } from '@re-ppt-master/slidetree';

export type FallbackOperationName =
  | 'list_ops'
  | 'get_schema'
  | 'update_slide_transition'
  | 'update_chart_data'
  | 'update_smartart_text'
  | 'extract_media'
  | 'export_slide_previews';

export interface FallbackOperationSchema {
  readonly operation: FallbackOperationName;
  readonly aliases: readonly string[];
  readonly description: string;
  readonly requiresFile: boolean;
  readonly mutatesFile: boolean;
  readonly paramsSchema: Record<string, unknown>;
  readonly cliExample: string;
}

export interface RunFallbackOperationParams {
  readonly operation: string;
  readonly filePath?: string;
  readonly outputPath?: string;
  readonly params?: Record<string, unknown>;
  readonly showSchema?: boolean;
}

export interface RunFallbackOperationResult {
  readonly ok: boolean;
  readonly operation: string;
  readonly summary: string;
  readonly data: Record<string, unknown>;
}

const FALLBACK_SCHEMAS: readonly FallbackOperationSchema[] = [
  {
    operation: 'list_ops',
    aliases: ['list'],
    description: 'List all registered fallback_op escape-hatch operations and their aliases.',
    requiresFile: false,
    mutatesFile: false,
    paramsSchema: { type: 'object', properties: {} },
    cliExample: 're-ppt fallback list_ops',
  },
  {
    operation: 'get_schema',
    aliases: ['schema'],
    description: 'Return the structured JSON parameter schema and CLI example for a fallback operation.',
    requiresFile: false,
    mutatesFile: false,
    paramsSchema: {
      type: 'object',
      properties: { targetOperation: { type: 'string' } },
      required: ['targetOperation'],
    },
    cliExample: 're-ppt fallback update_slide_transition --schema',
  },
  {
    operation: 'update_slide_transition',
    aliases: ['update_page_transition'],
    description:
      'Losslessly apply or remove native slide transitions (including Office 365 morph) on selected pages with atomic OPC readback verification.',
    requiresFile: true,
    mutatesFile: true,
    paramsSchema: {
      type: 'object',
      properties: {
        pages: { type: 'array', items: { type: 'number' }, description: '0-based slide indices; omit for all slides' },
        effect: { type: 'string', description: 'morph | fade | push | wipe | split | cut | cover | uncover | zoom | dissolve | none' },
        durationSec: { type: 'number', description: 'Transition duration in seconds (default 0.75 for morph, 0.5 otherwise)' },
        direction: { type: 'string', description: 'Optional direction: l | r | u | d | lu | ru | ld | rd' },
        advanceOnClick: { type: 'boolean', description: 'Default true' },
        advanceAfterSec: { type: 'number', description: 'Optional auto-advance delay in seconds' },
        morphOption: { type: 'string', enum: ['byObject', 'byWord', 'byChar'] },
      },
      required: ['effect'],
    },
    cliExample:
      're-ppt fallback update_slide_transition --file deck.pptx --params \'{"pages":[0,1],"effect":"morph","durationSec":0.8}\'',
  },
  {
    operation: 'update_chart_data',
    aliases: ['update_native_chart_data'],
    description:
      'Hot-update UNSUPPORTED(CHART) native chart XML caches and synchronized embedded Excel .xlsx workbook data while preserving chart styles and untouched slides.',
    requiresFile: true,
    mutatesFile: true,
    paramsSchema: {
      type: 'object',
      properties: {
        slideIndex: { type: 'number', description: 'Optional 0-based slide index (auto-located if omitted)' },
        chartId: { type: 'string', description: 'Optional SlideTree ID (e.g. p256_s4), shape name, or chart part name' },
        title: { type: 'string', description: 'Optional replacement chart title' },
        categories: { type: 'array', items: { type: 'string' }, description: 'Updated category labels' },
        series: {
          type: 'array',
          items: {
            type: 'object',
            properties: {
              name: { type: 'string' },
              values: { type: 'array', items: { type: 'number' } },
              xValues: { type: 'array', items: { type: 'number' } },
            },
            required: ['values'],
          },
        },
      },
      required: ['series'],
    },
    cliExample:
      're-ppt fallback update_chart_data --file deck.pptx --params \'{"slideIndex":3,"categories":["Q1","Q2","Q3","Q4"],"series":[{"name":"PTC","values":[140,210,280,360]}]}\'',
  },
  {
    operation: 'update_smartart_text',
    aliases: ['edit_smartart_text'],
    description:
      'Losslessly update node text inside native SmartArt diagrams (ppt/diagrams/data*.xml & drawing*.xml) without breaking SmartArt editability.',
    requiresFile: true,
    mutatesFile: true,
    paramsSchema: {
      type: 'object',
      properties: {
        slideIndex: { type: 'number', description: 'Optional 0-based slide index' },
        replacements: { type: 'object', additionalProperties: { type: 'string' } },
        nodeTexts: { type: 'array', items: { type: 'string' } },
      },
    },
    cliExample:
      're-ppt fallback update_smartart_text --file deck.pptx --params \'{"replacements":{"2025":"2026"}}\'',
  },
  {
    operation: 'extract_media',
    aliases: ['export_media', 'dump_media'],
    description: 'Losslessly extract embedded media assets (ppt/media/*) and report dimensions & MIME metadata.',
    requiresFile: true,
    mutatesFile: false,
    paramsSchema: {
      type: 'object',
      properties: {
        outputDir: { type: 'string', description: 'Optional directory to write extracted media files' },
      },
    },
    cliExample:
      're-ppt fallback extract_media --file deck.pptx --params \'{"outputDir":"./extracted_media"}\'',
  },
  {
    operation: 'export_slide_previews',
    aliases: ['render_slide_previews', 'export_pdf_png'],
    description:
      'Export slide preview images (PNG/SVG) or PDF using LibreOffice Headless when installed, or built-in deterministic vector/raster preview fallback.',
    requiresFile: true,
    mutatesFile: false,
    paramsSchema: {
      type: 'object',
      properties: {
        outputDir: { type: 'string', description: 'Directory where previews are written (defaults to <deckDir>/<deckStem>_previews)' },
        format: { type: 'string', enum: ['png', 'svg', 'pdf'], default: 'png' },
        pages: { type: 'array', items: { type: 'number' }, description: 'Optional 0-based slide indices' },
        widthPx: { type: 'number', default: 960 },
        renderer: { type: 'string', enum: ['auto', 'libreoffice', 'builtin'], default: 'auto' },
      },
    },
    cliExample:
      're-ppt fallback export_slide_previews --file deck.pptx --params \'{"outputDir":"./previews","format":"png"}\'',
  },
];

const SCHEMA_BY_NAME = new Map<string, FallbackOperationSchema>();
for (const s of FALLBACK_SCHEMAS) {
  SCHEMA_BY_NAME.set(s.operation, s);
  for (const alias of s.aliases) {
    SCHEMA_BY_NAME.set(alias, s);
  }
}

export function listFallbackOperationSchemas(): readonly FallbackOperationSchema[] {
  return FALLBACK_SCHEMAS;
}

export function resolveFallbackOperationSchema(name: string): FallbackOperationSchema | undefined {
  return SCHEMA_BY_NAME.get(name.trim().toLowerCase());
}

function savePackageAtomicallyWithReadback(
  pkg: OpcPackage,
  targetPath: string,
): { slideCount: number; valid: boolean } {
  const bytes = pkg.toPptxBytes();
  const absOut = resolve(targetPath);
  const outDir = dirname(absOut);
  mkdirSync(outDir, { recursive: true });

  const nonce = randomBytes(4).toString('hex');
  const tmpPath = join(outDir, `.${basename(absOut)}.tmp.${process.pid}-${nonce}.pptx`);
  writeFileSync(tmpPath, bytes);
  try {
    const readbackBytes = new Uint8Array(readFileSync(tmpPath));
    const report = verifyPptxBytesIntegrity(readbackBytes);
    if (!report.valid) {
      const reasons = [
        report.malformedXmlParts.length > 0 ? `malformedXml=[${report.malformedXmlParts.join(',')}]` : '',
        report.missingContentTypeParts.length > 0 ? `missingCT=[${report.missingContentTypeParts.join(',')}]` : '',
        report.danglingRelationshipIds.length > 0 ? `danglingRels=[${report.danglingRelationshipIds.join(',')}]` : '',
        report.duplicateShapeIds.length > 0 ? `dupIds=[${report.duplicateShapeIds.join(',')}]` : '',
      ].filter(Boolean);
      throw new Error(`Atomic readback verification failed after fallback_op: ${reasons.join('; ')}`);
    }
    renameSync(tmpPath, absOut);
    return { slideCount: report.slideCount, valid: true };
  } catch (err) {
    rmSync(tmpPath, { force: true });
    throw err;
  }
}

function detectLibreOfficeBinary(): string | null {
  const candidates = [
    process.env.REPPT_SOFFICE_BIN,
    'soffice',
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/usr/bin/soffice',
    '/usr/local/bin/soffice',
  ].filter((c): c is string => Boolean(c && c.trim().length > 0));

  for (const bin of candidates) {
    if (bin.includes('/') && !existsSync(bin)) continue;
    const probe = spawnSync(bin, ['--version'], { encoding: 'utf8', timeout: 3000 });
    if (probe.status === 0) {
      return bin;
    }
  }
  return null;
}

function xmlEsc(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function parseHexToRgb(hex: string | undefined, fallback: [number, number, number]): [number, number, number] {
  if (!hex) return fallback;
  const clean = hex.trim().replace(/^#/, '');
  if (/^[0-9A-Fa-f]{6}$/.test(clean)) {
    return [
      Number.parseInt(clean.slice(0, 2), 16),
      Number.parseInt(clean.slice(2, 4), 16),
      Number.parseInt(clean.slice(4, 6), 16),
    ];
  }
  if (/^[0-9A-Fa-f]{3}$/.test(clean)) {
    return [
      Number.parseInt(clean[0]! + clean[0]!, 16),
      Number.parseInt(clean[1]! + clean[1]!, 16),
      Number.parseInt(clean[2]! + clean[2]!, 16),
    ];
  }
  return fallback;
}

function crc32Bytes(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i]!;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function encodeRgbBufferToPng(width: number, height: number, rgbPixels: Uint8Array): Uint8Array {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const makeChunk = (type: string, data: Buffer): Buffer => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32Bytes(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  };

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 2; // RGB

  const rowStride = 1 + width * 3;
  const raw = Buffer.alloc(rowStride * height);
  for (let y = 0; y < height; y += 1) {
    const rowOff = y * rowStride;
    raw[rowOff] = 0;
    const srcOff = y * width * 3;
    raw.set(rgbPixels.subarray(srcOff, srcOff + width * 3), rowOff + 1);
  }
  const idat = deflateSync(raw, { level: 6 });
  return new Uint8Array(
    Buffer.concat([
      sig,
      makeChunk('IHDR', ihdr),
      makeChunk('IDAT', idat),
      makeChunk('IEND', Buffer.alloc(0)),
    ]),
  );
}

function flattenElements(elements: readonly SlideTreeElementNode[]): SlideTreeElementNode[] {
  const flat: SlideTreeElementNode[] = [];
  for (const el of elements) {
    if (el.kind === 'GROUP') {
      flat.push(...flattenElements(el.children));
    } else {
      flat.push(el);
    }
  }
  return flat;
}

function renderSlideTreePageToSvg(page: SlideTreePageNode, widthPt: number, heightPt: number): string {
  const bg = page.backgroundHex && page.backgroundHex.startsWith('#') ? page.backgroundHex : '#FFFFFF';
  const parts: string[] = [
    `<rect x="0" y="0" width="${widthPt}" height="${heightPt}" fill="${xmlEsc(bg)}"/>`,
  ];
  for (const el of flattenElements(page.elements)) {
    const { x, y, w, h } = el.bounds;
    if (el.kind === 'SHAPE') {
      const fill = el.fillHex ?? el.style?.fillHex ?? 'none';
      const stroke = el.style?.strokeHex ?? 'none';
      const sw = el.style?.strokeWeightPt ?? 1;
      const rx = el.geometryType === 'ROUND_RECTANGLE' ? Math.min(12, Math.min(w, h) * 0.12) : 0;
      if (el.geometryType === 'ELLIPSE') {
        parts.push(
          `<ellipse cx="${x + w / 2}" cy="${y + h / 2}" rx="${w / 2}" ry="${h / 2}" fill="${xmlEsc(fill)}" stroke="${xmlEsc(stroke)}" stroke-width="${sw}"/>`,
        );
      } else {
        parts.push(
          `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${rx}" fill="${xmlEsc(fill)}" stroke="${xmlEsc(stroke)}" stroke-width="${sw}"/>`,
        );
      }
      if (el.text) {
        const fs = el.fontSizePt ?? el.style?.fontSizePt ?? 14;
        const color = el.style?.colorHex ?? '#111827';
        const lines = el.text.split('\n').slice(0, 6);
        lines.forEach((ln, li) => {
          const ty = y + Math.min(h - 4, fs * 1.15 * (li + 1) + 4);
          parts.push(
            `<text x="${x + 6}" y="${ty}" font-size="${fs}" fill="${xmlEsc(color)}" font-family="Arial, sans-serif">${xmlEsc(ln)}</text>`,
          );
        });
      }
    } else if (el.kind === 'LINE') {
      const stroke = el.strokeHex ?? '#334155';
      const sw = el.weightPt ?? 1.5;
      parts.push(
        `<line x1="${x}" y1="${y}" x2="${x + w}" y2="${y + h}" stroke="${xmlEsc(stroke)}" stroke-width="${sw}"/>`,
      );
    } else if (el.kind === 'IMAGE') {
      parts.push(
        `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#E2E8F0" stroke="#94A3B8" stroke-width="1"/>`,
      );
    } else if (el.kind === 'TABLE') {
      parts.push(
        `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="#FFFFFF" stroke="#CBD5E1" stroke-width="1"/>`,
      );
      const rowH = h / Math.max(1, el.rows);
      const colW = w / Math.max(1, el.columns);
      for (let r = 1; r < el.rows; r += 1) {
        parts.push(
          `<line x1="${x}" y1="${y + r * rowH}" x2="${x + w}" y2="${y + r * rowH}" stroke="#CBD5E1" stroke-width="0.75"/>`,
        );
      }
      for (let c = 1; c < el.columns; c += 1) {
        parts.push(
          `<line x1="${x + c * colW}" y1="${y}" x2="${x + c * colW}" y2="${y + h}" stroke="#CBD5E1" stroke-width="0.75"/>`,
        );
      }
    } else if (el.kind === 'UNSUPPORTED') {
      parts.push(
        `<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="6" fill="#F1F5F9" stroke="#64748B" stroke-dasharray="4 2" stroke-width="1"/>`,
      );
      parts.push(
        `<text x="${x + w / 2}" y="${y + h / 2}" text-anchor="middle" font-size="14" fill="#334155">${xmlEsc(el.nativeType)}</text>`,
      );
    }
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${widthPt}" height="${heightPt}" viewBox="0 0 ${widthPt} ${heightPt}">${parts.join('')}</svg>`;
}

/**
 * Deterministic software rasterizer rendering a SlideTree page to an RGB PNG preview buffer.
 * Used as zero-dependency preview & structural SSIM raster fallback when headless LibreOffice is absent.
 */
export function renderSlideTreePageToPngBytes(
  page: SlideTreePageNode,
  deckWidthPt: number,
  deckHeightPt: number,
  widthPx = 640,
): Uint8Array {
  const heightPx = Math.max(16, Math.round((widthPx * deckHeightPt) / Math.max(1, deckWidthPt)));
  const pixels = new Uint8Array(widthPx * heightPx * 3);
  const bgRgb = parseHexToRgb(page.backgroundHex, [255, 255, 255]);

  for (let i = 0; i < widthPx * heightPx; i += 1) {
    pixels[i * 3] = bgRgb[0];
    pixels[i * 3 + 1] = bgRgb[1];
    pixels[i * 3 + 2] = bgRgb[2];
  }

  const sx = widthPx / Math.max(1, deckWidthPt);
  const sy = heightPx / Math.max(1, deckHeightPt);

  const fillRect = (
    x0: number,
    y0: number,
    x1: number,
    y1: number,
    rgb: [number, number, number],
  ): void => {
    const cx0 = Math.max(0, Math.min(widthPx, Math.round(x0)));
    const cy0 = Math.max(0, Math.min(heightPx, Math.round(y0)));
    const cx1 = Math.max(0, Math.min(widthPx, Math.round(x1)));
    const cy1 = Math.max(0, Math.min(heightPx, Math.round(y1)));
    for (let y = cy0; y < cy1; y += 1) {
      for (let x = cx0; x < cx1; x += 1) {
        const off = (y * widthPx + x) * 3;
        pixels[off] = rgb[0];
        pixels[off + 1] = rgb[1];
        pixels[off + 2] = rgb[2];
      }
    }
  };

  const strokeRect = (
    x0: number,
    y0: number,
    x1: number,
    y1: number,
    rgb: [number, number, number],
    thickness = 1,
  ): void => {
    fillRect(x0, y0, x1, y0 + thickness, rgb);
    fillRect(x0, y1 - thickness, x1, y1, rgb);
    fillRect(x0, y0, x0 + thickness, y1, rgb);
    fillRect(x1 - thickness, y0, x1, y1, rgb);
  };

  for (const el of flattenElements(page.elements)) {
    const px0 = el.bounds.x * sx;
    const py0 = el.bounds.y * sy;
    const px1 = (el.bounds.x + el.bounds.w) * sx;
    const py1 = (el.bounds.y + el.bounds.h) * sy;

    if (el.kind === 'SHAPE') {
      const fillHex = el.fillHex ?? el.style?.fillHex;
      if (fillHex && fillHex.startsWith('#')) {
        fillRect(px0, py0, px1, py1, parseHexToRgb(fillHex, [240, 240, 240]));
      }
      if (el.style?.strokeHex && el.style.strokeHex.startsWith('#')) {
        strokeRect(
          px0,
          py0,
          px1,
          py1,
          parseHexToRgb(el.style.strokeHex, [100, 116, 139]),
          Math.max(1, Math.round((el.style.strokeWeightPt ?? 1) * sx)),
        );
      }
      if (el.text && el.text.trim().length > 0) {
        const txtRgb = parseHexToRgb(el.style?.colorHex, [30, 41, 59]);
        const fontPx = Math.max(4, Math.round((el.fontSizePt ?? el.style?.fontSizePt ?? 14) * sy));
        const lines = el.text.split('\n').slice(0, 6);
        lines.forEach((line, li) => {
          const barW = Math.min(Math.max(4, px1 - px0 - 6), Math.max(8, line.length * fontPx * 0.48));
          const ly = py0 + 4 + li * (fontPx * 1.25);
          if (ly + fontPx * 0.6 <= py1) {
            fillRect(px0 + 4, ly, px0 + 4 + barW, ly + Math.max(2, fontPx * 0.55), txtRgb);
          }
        });
      }
    } else if (el.kind === 'LINE') {
      const rgb = parseHexToRgb(el.strokeHex, [71, 85, 105]);
      const thick = Math.max(1, Math.round((el.weightPt ?? 1.5) * sx));
      fillRect(px0, py0, Math.max(px0 + thick, px1), Math.max(py0 + thick, py1), rgb);
    } else if (el.kind === 'TABLE') {
      fillRect(px0, py0, px1, py1, [255, 255, 255]);
      const rowH = (py1 - py0) / Math.max(1, el.rows);
      fillRect(px0, py0, px1, py0 + rowH, [30, 41, 59]);
      strokeRect(px0, py0, px1, py1, [148, 163, 184], 1);
    } else if (el.kind === 'IMAGE') {
      fillRect(px0, py0, px1, py1, [203, 213, 225]);
      strokeRect(px0, py0, px1, py1, [100, 116, 139], 1);
    } else if (el.kind === 'UNSUPPORTED') {
      fillRect(px0, py0, px1, py1, [241, 245, 249]);
      strokeRect(px0, py0, px1, py1, [59, 130, 246], 2);
    }
  }

  return encodeRgbBufferToPng(widthPx, heightPx, pixels);
}

/**
 * Unified Layer 4 executor for CLI `re-ppt fallback` and MCP `fallback_op`.
 * All mutating operations run against an isolated `OpcPackage` clone and commit via
 * temporary-file OPC readback verification + atomic `fs.renameSync`.
 */
export async function runFallbackOperation(
  req: RunFallbackOperationParams,
): Promise<RunFallbackOperationResult> {
  const rawOp = (req.operation ?? '').trim();
  const opLower = rawOp.toLowerCase();

  if (opLower === 'list_ops' || opLower === 'list') {
    const ops = FALLBACK_SCHEMAS.map((s) => ({
      operation: s.operation,
      aliases: s.aliases,
      mutatesFile: s.mutatesFile,
      description: s.description,
    }));
    const lines = ops.map(
      (o) =>
        `${o.operation}${o.aliases.length ? ` (${o.aliases.join(', ')})` : ''} — ${o.description}`,
    );
    return {
      ok: true,
      operation: 'list_ops',
      summary: lines.join('\n'),
      data: { operations: ops },
    };
  }

  if (req.showSchema || opLower === 'get_schema' || opLower === 'schema') {
    const targetName =
      req.showSchema && opLower !== 'get_schema' && opLower !== 'schema'
        ? opLower
        : String(
            req.params?.['targetOperation'] ??
              req.params?.['operation'] ??
              req.params?.['op'] ??
              '',
          );
    const schema = resolveFallbackOperationSchema(targetName);
    if (!schema) {
      throw new Error(
        `Unknown fallback operation "${targetName}". Available: ${FALLBACK_SCHEMAS.map((s) => s.operation).join(', ')}`,
      );
    }
    return {
      ok: true,
      operation: 'get_schema',
      summary: `${schema.operation}: ${schema.description}\nexample: ${schema.cliExample}\nschema: ${JSON.stringify(schema.paramsSchema)}`,
      data: { schema },
    };
  }

  const resolvedSchema = resolveFallbackOperationSchema(opLower);
  if (!resolvedSchema) {
    throw new Error(
      `Unknown fallback operation "${rawOp}". Run fallback \`list_ops\` to inspect supported operations.`,
    );
  }

  if (resolvedSchema.requiresFile && !req.filePath) {
    throw new Error(`fallback_op "${resolvedSchema.operation}" requires \`file_path\` / \`--file\`.`);
  }

  const filePath = resolve(req.filePath!);
  if (!existsSync(filePath)) {
    throw new Error(`Target PPTX file not found: "${filePath}".`);
  }
  const rawBytes = new Uint8Array(readFileSync(filePath));
  const pkg = OpcPackage.fromPptxBytes(rawBytes);
  const destinationPath = req.outputPath ? resolve(req.outputPath) : filePath;
  const params = req.params ?? {};

  switch (resolvedSchema.operation) {
    case 'update_slide_transition': {
      const res = applySlideTransitionsToPackage(pkg, params as unknown as SlideTransitionFallbackParams);
      const saved = savePackageAtomicallyWithReadback(pkg, destinationPath);
      return {
        ok: true,
        operation: 'update_slide_transition',
        summary: `OK [FALLBACK+VERIFIED] op=update_slide_transition file=${destinationPath} effect=${res.effect} durationMs=${res.durationMs} touched=[${res.touchedSlideIndices.map((i) => `Page ${i}`).join(', ')}] slides=${saved.slideCount} readback=OK`,
        data: { ...res, outputPath: destinationPath, slideCount: saved.slideCount },
      };
    }

    case 'update_chart_data': {
      const res = updateNativeChartDataInPackage(pkg, params as unknown as UpdateChartDataFallbackParams);
      const saved = savePackageAtomicallyWithReadback(pkg, destinationPath);
      return {
        ok: true,
        operation: 'update_chart_data',
        summary: `OK [FALLBACK+VERIFIED] op=update_chart_data file=${destinationPath} slide=${res.slideIndex} chart=${res.chartPartUri} workbook=${res.workbookPartUri ?? 'none'} series=${res.updatedSeriesCount} categories=${res.categoryCount} readback=OK`,
        data: { ...res, outputPath: destinationPath, slideCount: saved.slideCount },
      };
    }

    case 'update_smartart_text': {
      const res = updateSmartArtTextInPackage(pkg, params as unknown as UpdateSmartArtTextFallbackParams);
      const saved = savePackageAtomicallyWithReadback(pkg, destinationPath);
      return {
        ok: true,
        operation: 'update_smartart_text',
        summary: `OK [FALLBACK+VERIFIED] op=update_smartart_text file=${destinationPath} nodesUpdated=${res.nodesUpdated} dataParts=${res.updatedDiagramParts.length} drawingParts=${res.updatedDrawingParts.length} readback=OK`,
        data: { ...res, outputPath: destinationPath, slideCount: saved.slideCount },
      };
    }

    case 'extract_media': {
      const assets = extractMediaFromPackage(pkg);
      const outDirParam = typeof params['outputDir'] === 'string' ? params['outputDir'] : undefined;
      const writtenFiles: string[] = [];
      if (outDirParam && assets.length > 0) {
        const absDir = resolve(outDirParam);
        mkdirSync(absDir, { recursive: true });
        for (const asset of assets) {
          const target = join(absDir, asset.fileName);
          writeFileSync(target, asset.bytes);
          writtenFiles.push(target);
        }
      }
      const manifest = assets.map((a) => ({
        partUri: a.partUri,
        fileName: a.fileName,
        mimeType: a.mimeType,
        byteLength: a.byteLength,
        ...(a.widthPx !== undefined ? { widthPx: a.widthPx, heightPx: a.heightPx } : {}),
      }));
      return {
        ok: true,
        operation: 'extract_media',
        summary: `OK [FALLBACK] op=extract_media file=${filePath} count=${assets.length}${writtenFiles.length > 0 ? ` writtenTo=${resolve(outDirParam!)}` : ''}`,
        data: { assets: manifest, writtenFiles },
      };
    }

    case 'export_slide_previews': {
      const format = String(params['format'] ?? 'png').toLowerCase() as 'png' | 'svg' | 'pdf';
      const widthPx =
        typeof params['widthPx'] === 'number' && params['widthPx'] >= 160
          ? Math.round(params['widthPx'])
          : 960;
      const requestedRenderer = String(params['renderer'] ?? 'auto').toLowerCase();
      const outDir = resolve(
        typeof params['outputDir'] === 'string' && params['outputDir'].trim().length > 0
          ? params['outputDir']
          : join(dirname(filePath), `${basename(filePath, '.pptx')}_previews`),
      );
      mkdirSync(outDir, { recursive: true });

      const sofficeBin = requestedRenderer !== 'builtin' ? detectLibreOfficeBinary() : null;
      if (sofficeBin && (format === 'pdf' || format === 'png')) {
        const pdfRes = spawnSync(
          sofficeBin,
          ['--headless', '--convert-to', 'pdf', '--outdir', outDir, filePath],
          { encoding: 'utf8', timeout: 60_000 },
        );
        if (pdfRes.status === 0) {
          const pdfFile = join(outDir, `${basename(filePath, '.pptx')}.pdf`);
          if (format === 'pdf' && existsSync(pdfFile)) {
            return {
              ok: true,
              operation: 'export_slide_previews',
              summary: `OK [FALLBACK] op=export_slide_previews renderer=libreoffice format=pdf files=1 dir=${outDir}`,
              data: { renderer: 'libreoffice', format: 'pdf', files: [pdfFile] },
            };
          }
          if (format === 'png' && existsSync(pdfFile)) {
            const pdftoppm = spawnSync('pdftoppm', ['-png', '-r', '150', pdfFile, join(outDir, 'slide')], {
              encoding: 'utf8',
              timeout: 60_000,
            });
            if (pdftoppm.status === 0) {
              const pngs = readdirSync(outDir)
                .filter((f) => f.endsWith('.png'))
                .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
                .map((f) => join(outDir, f));
              if (pngs.length > 0) {
                return {
                  ok: true,
                  operation: 'export_slide_previews',
                  summary: `OK [FALLBACK] op=export_slide_previews renderer=libreoffice+pdftoppm format=png files=${pngs.length} dir=${outDir}`,
                  data: { renderer: 'libreoffice+pdftoppm', format: 'png', files: pngs },
                };
              }
            }
          }
        }
      }

      if (format === 'pdf') {
        throw new Error(
          'PDF export requires LibreOffice (`soffice`), which was not found on PATH. Use format="png" or format="svg" for zero-dependency builtin previews.',
        );
      }

      const snap = parsePptxToSnapshot(rawBytes, filePath);
      const tree = projectToSlideTree(snap.presentation);
      const wantedPages = Array.isArray(params['pages'])
        ? new Set((params['pages'] as unknown[]).map(Number))
        : null;
      const files: string[] = [];

      for (const page of tree.pages) {
        if (wantedPages && !wantedPages.has(page.pageIndex)) continue;
        const stem = `slide_${String(page.pageIndex + 1).padStart(2, '0')}`;
        if (format === 'svg') {
          const outPath = join(outDir, `${stem}.svg`);
          writeFileSync(outPath, renderSlideTreePageToSvg(page, tree.widthPt, tree.heightPt), 'utf8');
          files.push(outPath);
        } else {
          const outPath = join(outDir, `${stem}.png`);
          writeFileSync(
            outPath,
            renderSlideTreePageToPngBytes(page, tree.widthPt, tree.heightPt, widthPx),
          );
          files.push(outPath);
        }
      }

      return {
        ok: true,
        operation: 'export_slide_previews',
        summary: `OK [FALLBACK] op=export_slide_previews renderer=builtin format=${format} files=${files.length} dir=${outDir}`,
        data: { renderer: 'builtin', format, files, slideCount: tree.slideCount },
      };
    }

    default:
      throw new Error(`Unhandled fallback operation "${resolvedSchema.operation}".`);
  }
}
