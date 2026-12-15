import { unzipSync, zipSync } from 'fflate';
import {
  decodeUtf8,
  encodeUtf8,
  escapeXmlAttr,
  escapeXmlText,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  NS_CT,
  NS_PKG_REL,
  NS_R,
  parseXmlDom,
  XML_DECLARATION,
} from './xml-utils.js';

export type WorksheetCellValue = string | number | boolean | null | undefined;

export interface ChartWorksheetSeriesData {
  readonly name: string;
  readonly values: readonly number[];
  readonly xValues?: readonly number[];
  readonly sizes?: readonly number[];
}

export interface ChartWorksheetInput {
  readonly sheetName?: string;
  readonly categories?: readonly string[];
  readonly series: readonly ChartWorksheetSeriesData[];
  /** When true, writes paired X / Y (and optional Size) columns per series for scatter/bubble charts. */
  readonly xyMode?: boolean;
}

const NS_SPREADSHEET = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_OFFICE_DOC =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
const REL_WORKSHEET =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet';
const REL_STYLES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';

/**
 * Converts a 0-based column index into an Excel column reference (`0 -> "A"`, `25 -> "Z"`, `26 -> "AA"`).
 */
export function columnIndexToExcelLetter(colIndex: number): string {
  let n = colIndex;
  let letters = '';
  while (n >= 0) {
    letters = String.fromCharCode((n % 26) + 65) + letters;
    n = Math.floor(n / 26) - 1;
  }
  return letters;
}

/**
 * Builds a single-sheet ECMA-376 `.xlsx` SpreadsheetML ZIP archive using pure TypeScript (`fflate`).
 * Uses `t="inlineStr"` for text cells so PowerPoint and Excel open & edit embedded chart workbooks
 * with zero `sharedStrings.xml` index drift and zero Python/XlsxWriter dependencies.
 */
export function buildWorksheetXlsxBytes(
  rows: readonly (readonly WorksheetCellValue[])[],
  sheetName = 'Sheet1',
): Uint8Array {
  const safeSheetName = sheetName.replace(/[\\/?*[\]:]/g, '_').slice(0, 31) || 'Sheet1';
  const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 1);
  const maxRows = Math.max(1, rows.length);
  const dimRef = `A1:${columnIndexToExcelLetter(Math.max(0, maxCols - 1))}${maxRows}`;

  const rowXmlParts: string[] = [];
  for (let rIdx = 0; rIdx < rows.length; rIdx += 1) {
    const row = rows[rIdx] ?? [];
    const rowNum = rIdx + 1;
    const cellXmlParts: string[] = [];
    for (let cIdx = 0; cIdx < row.length; cIdx += 1) {
      const val = row[cIdx];
      if (val === null || val === undefined) {
        continue;
      }
      const ref = `${columnIndexToExcelLetter(cIdx)}${rowNum}`;
      if (typeof val === 'number' && Number.isFinite(val)) {
        cellXmlParts.push(`<c r="${ref}"><v>${val}</v></c>`);
      } else if (typeof val === 'boolean') {
        cellXmlParts.push(`<c r="${ref}" t="b"><v>${val ? 1 : 0}</v></c>`);
      } else {
        const text = String(val);
        const preserveSpace = /^\s|\s$/.test(text) ? ' xml:space="preserve"' : '';
        cellXmlParts.push(
          `<c r="${ref}" t="inlineStr"><is><t${preserveSpace}>${escapeXmlText(text)}</t></is></c>`,
        );
      }
    }
    rowXmlParts.push(`<row r="${rowNum}">${cellXmlParts.join('')}</row>`);
  }

  const sheetXml = [
    XML_DECLARATION,
    `<worksheet xmlns="${NS_SPREADSHEET}" xmlns:r="${NS_R}">`,
    `  <dimension ref="${dimRef}"/>`,
    '  <sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>',
    '  <sheetFormatPr defaultRowHeight="15"/>',
    `  <sheetData>${rowXmlParts.join('')}</sheetData>`,
    '</worksheet>',
  ].join('\n');

  const workbookXml = [
    XML_DECLARATION,
    `<workbook xmlns="${NS_SPREADSHEET}" xmlns:r="${NS_R}">`,
    '  <sheets>',
    `    <sheet name="${escapeXmlAttr(safeSheetName)}" sheetId="1" r:id="rId1"/>`,
    '  </sheets>',
    '</workbook>',
  ].join('\n');

  const workbookRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_WORKSHEET}" Target="worksheets/sheet1.xml"/>`,
    `  <Relationship Id="rId2" Type="${REL_STYLES}" Target="styles.xml"/>`,
    '</Relationships>',
  ].join('\n');

  const stylesXml = [
    XML_DECLARATION,
    `<styleSheet xmlns="${NS_SPREADSHEET}">`,
    '  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>',
    '  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>',
    '  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>',
    '  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
    '  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
    '  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
    '</styleSheet>',
  ].join('\n');

  const contentTypesXml = [
    XML_DECLARATION,
    `<Types xmlns="${NS_CT}">`,
    '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '  <Default Extension="xml" ContentType="application/xml"/>',
    '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>',
    '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    '</Types>',
  ].join('\n');

  const rootRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_OFFICE_DOC}" Target="xl/workbook.xml"/>`,
    '</Relationships>',
  ].join('\n');

  return zipSync(
    {
      '[Content_Types].xml': encodeUtf8(contentTypesXml),
      '_rels/.rels': encodeUtf8(rootRelsXml),
      'xl/workbook.xml': encodeUtf8(workbookXml),
      'xl/_rels/workbook.xml.rels': encodeUtf8(workbookRelsXml),
      'xl/styles.xml': encodeUtf8(stylesXml),
      'xl/worksheets/sheet1.xml': encodeUtf8(sheetXml),
    },
    { level: 6 },
  );
}

/**
 * Builds an embedded chart `.xlsx` workbook matching standard PowerPoint chart data grid layout.
 */
export function buildChartWorkbookXlsxBytes(input: ChartWorksheetInput): Uint8Array {
  const sheetName = input.sheetName ?? 'Sheet1';
  const rows: WorksheetCellValue[][] = [];

  if (input.xyMode) {
    const header: WorksheetCellValue[] = [];
    const maxPoints = input.series.reduce(
      (max, s) => Math.max(max, s.values.length, s.xValues?.length ?? 0),
      0,
    );
    const hasBubble = input.series.some((s) => s.sizes && s.sizes.length > 0);

    for (const s of input.series) {
      header.push(`${s.name} X`);
      header.push(s.name);
      if (hasBubble) {
        header.push(`${s.name} Size`);
      }
    }
    rows.push(header);

    for (let i = 0; i < maxPoints; i += 1) {
      const row: WorksheetCellValue[] = [];
      for (const s of input.series) {
        row.push(s.xValues?.[i] ?? i + 1);
        row.push(s.values[i] ?? 0);
        if (hasBubble) {
          row.push(s.sizes?.[i] ?? 10);
        }
      }
      rows.push(row);
    }
  } else {
    const categories = input.categories ?? [];
    const maxPoints = Math.max(
      categories.length,
      input.series.reduce((m, s) => Math.max(m, s.values.length), 0),
    );
    rows.push(['Category', ...input.series.map((s) => s.name)]);
    for (let i = 0; i < maxPoints; i += 1) {
      const cat = categories[i] ?? `Item ${i + 1}`;
      rows.push([cat, ...input.series.map((s) => s.values[i] ?? 0)]);
    }
  }

  return buildWorksheetXlsxBytes(rows, sheetName);
}

/**
 * Reads cell rows back from a `.xlsx` archive (supporting `inlineStr`, `sharedStrings.xml`,
 * numeric `<v>`, and boolean cells) for verification and differential testing.
 */
export function readWorksheetFromXlsxBytes(xlsxBytes: Uint8Array): (string | number)[][] {
  const unzipped = unzipSync(xlsxBytes);
  const sharedStrings: string[] = [];
  const sstRaw = unzipped['xl/sharedStrings.xml'];
  if (sstRaw) {
    const sstDoc = parseXmlDom(decodeUtf8(sstRaw), 'xl/sharedStrings.xml');
    for (const si of findDescendants(sstDoc.documentElement, 'si')) {
      const texts = findDescendants(si, 't').map((t) => t.textContent ?? '');
      sharedStrings.push(texts.join(''));
    }
  }

  const sheetRaw =
    unzipped['xl/worksheets/sheet1.xml'] ??
    Object.entries(unzipped).find(([k]) => /^xl\/worksheets\/sheet\d+\.xml$/i.test(k))?.[1];
  if (!sheetRaw) {
    return [];
  }

  const sheetDoc = parseXmlDom(decodeUtf8(sheetRaw), 'xl/worksheets/sheet1.xml');
  const sheetData = findDirectChild(sheetDoc.documentElement, 'sheetData');
  const out: (string | number)[][] = [];

  for (const rowEl of findDirectChildren(sheetData, 'row')) {
    const rowValues: (string | number)[] = [];
    for (const cellEl of findDirectChildren(rowEl, 'c')) {
      const ref = getAttr(cellEl, 'r') ?? '';
      const colMatch = /^([A-Z]+)/i.exec(ref);
      let colIdx = rowValues.length;
      if (colMatch?.[1]) {
        colIdx = 0;
        for (const ch of colMatch[1].toUpperCase()) {
          colIdx = colIdx * 26 + (ch.charCodeAt(0) - 64);
        }
        colIdx -= 1;
      }
      while (rowValues.length < colIdx) {
        rowValues.push('');
      }

      const cellType = getAttr(cellEl, 't');
      if (cellType === 'inlineStr') {
        const isEl = findDirectChild(cellEl, 'is');
        const txt = findDescendants(isEl, 't')
          .map((t) => t.textContent ?? '')
          .join('');
        rowValues[colIdx] = txt;
      } else if (cellType === 's') {
        const vText = findDirectChild(cellEl, 'v')?.textContent ?? '0';
        const idx = Number.parseInt(vText, 10);
        rowValues[colIdx] = sharedStrings[idx] ?? '';
      } else if (cellType === 'str') {
        rowValues[colIdx] = findDirectChild(cellEl, 'v')?.textContent ?? '';
      } else {
        const vText = findDirectChild(cellEl, 'v')?.textContent ?? '';
        const num = Number(vText);
        rowValues[colIdx] = vText !== '' && Number.isFinite(num) ? num : vText;
      }
    }
    out.push(rowValues);
  }

  return out;
}
