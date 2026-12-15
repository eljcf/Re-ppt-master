import type {
  FormatSlideTreeOptions,
  PageElementNodeJson,
  SlideNodeJson,
  SlideTreeBoundsPt,
  SlideTreeComputedStyle,
  SlideTreeConnectorBinding,
  SlideTreeElementNode,
  SlideTreeFieldName,
  SlideTreeJson,
  SlideTreePageNode,
  SlideTreePresentationNode,
  SlideTreeRunStyleSummary,
  SlideTreeTableCellSnapshot,
  SlideTreeTableNode,
  SlideTreeThemeSnapshot,
} from './types.js';

const BOX_DRAWING_CHAR_RE = /[\u2500-\u257F]/u;
const STRIP_CONTROL_CHARS_RE = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g;

const DEFAULT_SHAPE_TEXT_MAX_CODE_POINTS = 80;
const DEFAULT_ALT_MAX_CODE_POINTS = 60;
const DEFAULT_TABLE_PREVIEW_MAX_CODE_POINTS = 60;
const MAX_PAGE_RANGE_SPAN = 100_000;

const OMITTED_DEFAULT_GEOMETRIES = new Set(['RECTANGLE', 'TEXT_BOX', 'TEXTBOX', 'RECT']);

const CANONICAL_THEME_COLOR_KEYS = [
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
] as const;

export function hasBoxDrawingCharacters(text: string): boolean {
  return BOX_DRAWING_CHAR_RE.test(text);
}

/**
 * Formats a pt coordinate/dimension/angle as integer when exact, or up to 2 decimal places
 * with trailing zeros stripped (e.g. 960.00 -> "960", 180.50 -> "180.5", -0 -> "0").
 */
export function formatPt(value: number): string {
  const rounded = Math.round(value * 100) / 100;
  if (Object.is(rounded, -0) || rounded === 0) {
    return '0';
  }
  if (Number.isInteger(rounded)) {
    return String(rounded);
  }
  return rounded.toFixed(2).replace(/\.?0+$/, '');
}

export function formatBoundsPt(b: SlideTreeBoundsPt): string {
  return `(${formatPt(b.x)},${formatPt(b.y)} ${formatPt(b.w)}x${formatPt(b.h)})`;
}

function normalizeInlineRawText(raw: string): string {
  return raw
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(STRIP_CONTROL_CHARS_RE, '');
}

export function escapeInlineText(raw: string): string {
  return normalizeInlineRawText(raw)
    .replace(/\\/g, '\\\\')
    .replace(/"/g, '\\"')
    .replace(/\n/g, '\\n');
}

function truncateUnicodeCodePoints(normalizedText: string, maxCodePoints: number): string {
  const codePoints = Array.from(normalizedText);
  if (codePoints.length <= maxCodePoints) {
    return normalizedText;
  }
  return `${codePoints.slice(0, maxCodePoints).join('')}...`;
}

function formatRotationToken(rotationDeg: number | undefined): string | null {
  if (rotationDeg === undefined) {
    return null;
  }
  const formatted = formatPt(rotationDeg);
  return formatted === '0' ? null : `rot=${formatted}`;
}

function formatLayoutToken(layoutName: string): string {
  const trimmed = layoutName.trim();
  if (/[\s"]/u.test(trimmed)) {
    return `"${escapeInlineText(trimmed)}"`;
  }
  return trimmed;
}

function formatConnectorEndpoint(elementId: string | undefined, site: number | undefined): string {
  if (!elementId || elementId.trim().length === 0) {
    return '?';
  }
  return site !== undefined ? `${elementId}#${site}` : elementId;
}

function formatConnectorToken(connector: SlideTreeConnectorBinding | undefined): string | null {
  if (!connector) {
    return null;
  }
  const src = formatConnectorEndpoint(connector.fromElementId, connector.fromSite);
  const dst = formatConnectorEndpoint(connector.toElementId, connector.toSite);
  if (src === '?' && dst === '?') {
    return null;
  }
  return `connector ${src}->${dst}`;
}

function cellHasMergeTopology(cell: SlideTreeTableCellSnapshot): boolean {
  return (
    (cell.rowSpan !== undefined && cell.rowSpan > 1) ||
    (cell.colSpan !== undefined && cell.colSpan > 1) ||
    cell.mergedInto !== undefined
  );
}

function hasTableMergedCells(table: SlideTreeTableNode): boolean {
  return Boolean(table.hasMergedCells || table.cells?.some(cellHasMergeTopology));
}

function pageHasNotes(page: SlideTreePageNode): boolean {
  return Boolean(page.hasNotes || (page.notesText !== undefined && page.notesText.trim().length > 0));
}

/**
 * Parses a 0-based page range specification string such as `"0,2,4-6"` into a
 * deduplicated, ascending list of page indices (`[0, 2, 4, 5, 6]`).
 * Throws `RangeError` on empty input, negative indices, reversed ranges, or malformed tokens.
 */
export function parsePageRangeSpec(spec: string): number[] {
  const trimmed = spec.trim();
  if (trimmed.length === 0) {
    throw new RangeError('Invalid page range specification: value cannot be empty.');
  }

  const indices = new Set<number>();
  const rawTokens = trimmed.split(',');

  for (const rawToken of rawTokens) {
    const token = rawToken.trim();
    if (token.length === 0) {
      throw new RangeError(`Malformed empty token in page range specification "${spec}".`);
    }

    if (/^\d+$/.test(token)) {
      const index = Number(token);
      if (!Number.isSafeInteger(index) || index < 0) {
        throw new RangeError(`Invalid page index "${token}" in "${spec}".`);
      }
      indices.add(index);
      continue;
    }

    const rangeMatch = /^(\d+)\s*-\s*(\d+)$/.exec(token);
    if (rangeMatch) {
      const start = Number(rangeMatch[1]);
      const end = Number(rangeMatch[2]);
      if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end)) {
        throw new RangeError(`Invalid page interval "${token}" in "${spec}".`);
      }
      if (start > end) {
        throw new RangeError(
          `Invalid descending page interval "${token}" in "${spec}": start (${start}) > end (${end}).`,
        );
      }
      if (end - start > MAX_PAGE_RANGE_SPAN) {
        throw new RangeError(`Page interval "${token}" exceeds maximum span (${MAX_PAGE_RANGE_SPAN}).`);
      }
      for (let i = start; i <= end; i += 1) {
        indices.add(i);
      }
      continue;
    }

    throw new RangeError(`Malformed page range token "${token}" in "${spec}".`);
  }

  return [...indices].sort((a, b) => a - b);
}

function resolveSelectedPages(
  pages: SlideTreePageNode[],
  options: FormatSlideTreeOptions,
): SlideTreePageNode[] {
  const specIndices =
    options.pagesSpec !== undefined ? parsePageRangeSpec(options.pagesSpec) : undefined;
  const explicitIndices =
    options.pageIndices && options.pageIndices.length > 0 ? options.pageIndices : undefined;

  if (!specIndices && !explicitIndices) {
    return pages;
  }

  let allowed: Set<number>;
  if (specIndices && explicitIndices) {
    const explicitSet = new Set(explicitIndices);
    allowed = new Set(specIndices.filter((idx) => explicitSet.has(idx)));
  } else if (specIndices) {
    allowed = new Set(specIndices);
  } else {
    allowed = new Set(explicitIndices);
  }

  return pages.filter((p) => allowed.has(p.pageIndex));
}

/**
 * Resolves matched elements for `--elements` filtering:
 * - If an element ID matches a `GROUP`, includes that `GROUP` and its entire subtree intact.
 * - If an element ID matches a nested descendant inside an unmatched `GROUP`, surfaces that
 *   matched descendant cleanly without duplicating nodes.
 */
function collectMatchedElementsForTree(
  elements: readonly SlideTreeElementNode[],
  idFilter: ReadonlySet<string>,
): SlideTreeElementNode[] {
  const matched: SlideTreeElementNode[] = [];
  for (const el of elements) {
    if (idFilter.has(el.id)) {
      matched.push(el);
    } else if (el.kind === 'GROUP') {
      matched.push(...collectMatchedElementsForTree(el.children, idFilter));
    }
  }
  return matched;
}

function flattenElements(elements: readonly SlideTreeElementNode[]): SlideTreeElementNode[] {
  const result: SlideTreeElementNode[] = [];
  for (const el of elements) {
    result.push(el);
    if (el.kind === 'GROUP') {
      result.push(...flattenElements(el.children));
    }
  }
  return result;
}

function formatElementFullLine(el: SlideTreeElementNode, depth: number): string[] {
  const indent = '  '.repeat(depth);
  const bounds = formatBoundsPt(el.bounds);

  switch (el.kind) {
    case 'SHAPE': {
      const parts: string[] = [`${indent}SHAPE [${el.id}]`];
      if (el.role) {
        parts.push(el.role);
      }
      if (el.geometryType) {
        const normalizedGeom = el.geometryType.trim().toUpperCase();
        if (normalizedGeom.length > 0 && !OMITTED_DEFAULT_GEOMETRIES.has(normalizedGeom)) {
          parts.push(normalizedGeom);
        }
      }
      parts.push(bounds);
      const rot = formatRotationToken(el.rotationDeg);
      if (rot) {
        parts.push(rot);
      }
      if (el.isList) {
        parts.push('[list]');
      }
      if (el.hasLink) {
        parts.push('[link]');
      }
      if (el.hasFormula) {
        parts.push('[formula]');
      }
      if (el.text !== undefined) {
        const normalizedText = normalizeInlineRawText(el.text);
        if (normalizedText.trim().length > 0) {
          const summary = truncateUnicodeCodePoints(normalizedText, DEFAULT_SHAPE_TEXT_MAX_CODE_POINTS);
          parts.push(`"${escapeInlineText(summary)}"`);
        }
      }
      return [parts.join(' ')];
    }

    case 'IMAGE': {
      const parts: string[] = [`${indent}IMAGE [${el.id}]`, bounds];
      const rot = formatRotationToken(el.rotationDeg);
      if (rot) {
        parts.push(rot);
      }
      if (el.isCropped) {
        parts.push('[crop]');
      }
      if (el.hasLink) {
        parts.push('[link]');
      }
      if (el.alt !== undefined) {
        const normalizedAlt = normalizeInlineRawText(el.alt);
        if (normalizedAlt.trim().length > 0) {
          const summary = truncateUnicodeCodePoints(normalizedAlt, DEFAULT_ALT_MAX_CODE_POINTS);
          parts.push(`alt="${escapeInlineText(summary)}"`);
        }
      }
      return [parts.join(' ')];
    }

    case 'LINE': {
      const parts: string[] = [`${indent}LINE [${el.id}]`, el.category];
      const connectorToken = formatConnectorToken(el.connector);
      if (connectorToken) {
        parts.push(connectorToken);
      }
      parts.push(bounds);
      const rot = formatRotationToken(el.rotationDeg);
      if (rot) {
        parts.push(rot);
      }
      if (el.arrow) {
        parts.push(`arrow=${el.arrow}`);
      }
      return [parts.join(' ')];
    }

    case 'TABLE': {
      const parts: string[] = [
        `${indent}TABLE [${el.id}]`,
        `${el.rows}x${el.columns}`,
        bounds,
      ];
      const rot = formatRotationToken(el.rotationDeg);
      if (rot) {
        parts.push(rot);
      }
      if (hasTableMergedCells(el)) {
        parts.push('[merged]');
      }
      if (el.textSummary !== undefined) {
        const normalizedSummary = normalizeInlineRawText(el.textSummary);
        if (normalizedSummary.trim().length > 0) {
          const summary = truncateUnicodeCodePoints(
            normalizedSummary,
            DEFAULT_TABLE_PREVIEW_MAX_CODE_POINTS,
          );
          parts.push(`"${escapeInlineText(summary)}"`);
        }
      }
      return [parts.join(' ')];
    }

    case 'GROUP': {
      const lines: string[] = [`${indent}GROUP [${el.id}] ${bounds} (${el.children.length})`];
      for (const child of el.children) {
        lines.push(...formatElementFullLine(child, depth + 1));
      }
      return lines;
    }

    case 'UNSUPPORTED': {
      const normalizedType = el.nativeType.trim().toUpperCase() || 'UNKNOWN';
      const parts: string[] = [`${indent}UNSUPPORTED(${normalizedType}) [${el.id}]`, bounds];
      if (el.title !== undefined) {
        const normalizedTitle = normalizeInlineRawText(el.title);
        if (normalizedTitle.trim().length > 0) {
          parts.push(`title="${escapeInlineText(normalizedTitle)}"`);
        }
      }
      return [parts.join(' ')];
    }
  }
}

function groupTableCellsByRow(
  cells: readonly SlideTreeTableCellSnapshot[],
): SlideTreeTableCellSnapshot[][] {
  const byRow = new Map<number, SlideTreeTableCellSnapshot[]>();
  for (const cell of cells) {
    const existing = byRow.get(cell.r);
    if (existing) {
      existing.push(cell);
    } else {
      byRow.set(cell.r, [cell]);
    }
  }
  const sortedRowIndices = [...byRow.keys()].sort((a, b) => a - b);
  return sortedRowIndices.map((r) => {
    const rowCells = byRow.get(r) ?? [];
    return [...rowCells].sort((a, b) => a.c - b.c);
  });
}

function reconstructTableMatrixText(table: SlideTreeTableNode): string | null {
  if (table.fullTextMatrix !== undefined) {
    const normalized = normalizeInlineRawText(table.fullTextMatrix);
    if (normalized.trim().length > 0) {
      return normalized;
    }
  }

  if (table.cells && table.cells.length > 0) {
    const rows = groupTableCellsByRow(table.cells);
    const rowStrings = rows.map((rowCells) =>
      rowCells
        .filter((cell) => cell.mergedInto === undefined)
        .map((cell) => normalizeInlineRawText(cell.text).replace(/\n/g, ' '))
        .join('|'),
    );
    const joined = rowStrings.join('\n');
    if (joined.trim().replace(/[|\n]/g, '').length > 0) {
      return joined;
    }
  }

  if (table.textSummary !== undefined) {
    const normalized = normalizeInlineRawText(table.textSummary);
    if (normalized.trim().length > 0) {
      return normalized;
    }
  }

  return null;
}

function formatRunSummaryToken(runs: readonly SlideTreeRunStyleSummary[]): string | null {
  if (runs.length === 0) {
    return null;
  }
  const entries: string[] = [];
  for (const run of runs) {
    const attrs: string[] = [];
    if (run.fontFamily) {
      attrs.push(`font="${escapeInlineText(run.fontFamily)}"`);
    }
    if (run.fontSizePt !== undefined) {
      attrs.push(`size=${formatPt(run.fontSizePt)}`);
    }
    if (run.bold) {
      attrs.push('bold');
    }
    if (run.italic) {
      attrs.push('italic');
    }
    if (run.colorHex) {
      attrs.push(run.colorHex);
    }
    if (attrs.length > 0) {
      entries.push(`${run.start}..${run.end}:${attrs.join(',')}`);
    }
  }
  return entries.length > 0 ? `runs=[${entries.join('; ')}]` : null;
}

function extractStyleFieldToken(el: SlideTreeElementNode): string | null {
  const parts: string[] = [];

  const computedStyle: Partial<SlideTreeComputedStyle> | undefined =
    el.kind === 'SHAPE' || el.kind === 'IMAGE' ? el.style : undefined;

  const fillHex = computedStyle?.fillHex ?? (el.kind === 'SHAPE' ? el.fillHex : undefined);
  if (fillHex && fillHex.trim().length > 0) {
    parts.push(`fill=${fillHex.trim()}`);
  }

  const strokeHex =
    computedStyle?.strokeHex ?? (el.kind === 'LINE' ? el.strokeHex : undefined);
  const strokeWeightPt =
    computedStyle?.strokeWeightPt ?? (el.kind === 'LINE' ? el.weightPt : undefined);
  if (strokeHex && strokeHex.trim().length > 0) {
    if (strokeWeightPt !== undefined) {
      parts.push(`stroke=${strokeHex.trim()}/${formatPt(strokeWeightPt)}`);
    } else {
      parts.push(`stroke=${strokeHex.trim()}`);
    }
  }

  if (computedStyle?.fontFamily && computedStyle.fontFamily.trim().length > 0) {
    parts.push(`font="${escapeInlineText(computedStyle.fontFamily.trim())}"`);
  }

  const fontSizePt =
    computedStyle?.fontSizePt ?? (el.kind === 'SHAPE' ? el.fontSizePt : undefined);
  if (fontSizePt !== undefined) {
    parts.push(`size=${formatPt(fontSizePt)}`);
  }

  if (computedStyle?.lineSpacing !== undefined) {
    parts.push(`lineSpacing=${formatPt(computedStyle.lineSpacing)}`);
  }

  if (computedStyle?.bold) {
    parts.push('bold');
  }

  if (computedStyle?.italic) {
    parts.push('italic');
  }

  if (computedStyle?.colorHex && computedStyle.colorHex.trim().length > 0) {
    parts.push(`color=${computedStyle.colorHex.trim()}`);
  }

  if (computedStyle?.align) {
    parts.push(`align=${computedStyle.align}`);
  }

  if (computedStyle?.valign) {
    parts.push(`valign=${computedStyle.valign}`);
  }

  if (el.kind === 'SHAPE' && el.isList) {
    parts.push('[list]');
  }

  if (el.kind === 'IMAGE' && el.isCropped) {
    parts.push('[crop]');
  }

  if (computedStyle?.runs && computedStyle.runs.length > 0) {
    const runsToken = formatRunSummaryToken(computedStyle.runs);
    if (runsToken) {
      parts.push(runsToken);
    }
  }

  return parts.length > 0 ? parts.join(' ') : null;
}

function extractGeoFieldToken(el: SlideTreeElementNode): string {
  const bounds = formatBoundsPt(el.bounds);
  const rotationDeg = 'rotationDeg' in el ? el.rotationDeg : undefined;
  const rot = formatRotationToken(rotationDeg);
  return rot ? `${bounds} ${rot}` : bounds;
}

function extractInlineFieldToken(
  el: SlideTreeElementNode,
  field: SlideTreeFieldName,
): string | null {
  switch (field) {
    case 'type':
      return el.kind === 'UNSUPPORTED'
        ? `UNSUPPORTED(${el.nativeType.trim().toUpperCase() || 'UNKNOWN'})`
        : el.kind;

    case 'geo':
    case 'bounds':
      return extractGeoFieldToken(el);

    case 'text': {
      if (el.kind === 'SHAPE' && el.text !== undefined) {
        const normalized = normalizeInlineRawText(el.text);
        return normalized.trim().length > 0 ? `"${escapeInlineText(normalized)}"` : null;
      }
      if (el.kind === 'TABLE') {
        const matrixText = reconstructTableMatrixText(el);
        return matrixText !== null ? `"${escapeInlineText(matrixText)}"` : null;
      }
      return null;
    }

    case 'style':
      return extractStyleFieldToken(el);

    case 'role':
      return el.kind === 'SHAPE' && el.role ? el.role : null;

    case 'fill': {
      const fill = el.kind === 'SHAPE' ? (el.style?.fillHex ?? el.fillHex) : undefined;
      return fill ? `fill=${fill}` : null;
    }

    case 'fontSize': {
      const size = el.kind === 'SHAPE' ? (el.style?.fontSizePt ?? el.fontSizePt) : undefined;
      return size !== undefined ? `size=${formatPt(size)}pt` : null;
    }

    case 'alt': {
      if (el.kind === 'IMAGE' && el.alt !== undefined) {
        const normalized = normalizeInlineRawText(el.alt);
        return normalized.trim().length > 0 ? `alt="${escapeInlineText(normalized)}"` : null;
      }
      return null;
    }

    case 'table':
    case 'notes':
    case 'theme':
      return null;
  }
}

function formatTableCellToken(cell: SlideTreeTableCellSnapshot): string {
  if (cell.mergedInto !== undefined) {
    return `[${cell.r},${cell.c}] ->[${cell.mergedInto[0]},${cell.mergedInto[1]}]`;
  }
  const parts: string[] = [`[${cell.r},${cell.c}]`];
  const rowSpan = cell.rowSpan ?? 1;
  const colSpan = cell.colSpan ?? 1;
  if (rowSpan > 1 || colSpan > 1) {
    parts.push(`span=${rowSpan}x${colSpan}`);
  }
  if (cell.fillHex && cell.fillHex.trim().length > 0 && cell.fillHex !== 'none') {
    parts.push(`fill=${cell.fillHex.trim()}`);
  }
  if (cell.colorHex && cell.colorHex.trim().length > 0) {
    parts.push(`color=${cell.colorHex.trim()}`);
  }
  if (cell.bold) {
    parts.push('bold');
  }
  parts.push(`"${escapeInlineText(cell.text)}"`);
  return parts.join(' ');
}

function formatTableTopologyLines(table: SlideTreeTableNode): string[] {
  const headerParts: string[] = [
    `  ${table.id} TABLE ${table.rows}x${table.columns}`,
    formatBoundsPt(table.bounds),
  ];
  const rot = formatRotationToken(table.rotationDeg);
  if (rot) {
    headerParts.push(rot);
  }
  if (table.colWidthsPt && table.colWidthsPt.length > 0) {
    headerParts.push(`cols=[${table.colWidthsPt.map(formatPt).join(',')}]`);
  }
  if (table.rowHeightsPt && table.rowHeightsPt.length > 0) {
    headerParts.push(`rows=[${table.rowHeightsPt.map(formatPt).join(',')}]`);
  }

  const lines: string[] = [headerParts.join(' ')];

  if (table.cells && table.cells.length > 0) {
    const groupedRows = groupTableCellsByRow(table.cells);
    for (const rowCells of groupedRows) {
      const rowHasMerge = rowCells.some(cellHasMergeTopology);
      if (rowHasMerge) {
        for (const cell of rowCells) {
          lines.push(`    ${formatTableCellToken(cell)}`);
        }
      } else {
        lines.push(`    ${rowCells.map(formatTableCellToken).join(' | ')}`);
      }
    }
  } else if (table.fullTextMatrix !== undefined && table.fullTextMatrix.trim().length > 0) {
    const rawRows = normalizeInlineRawText(table.fullTextMatrix).split('\n');
    rawRows.forEach((rawRow, r) => {
      const cols = rawRow.split('|');
      const rowLine = cols.map((colText, c) => `[${r},${c}] "${escapeInlineText(colText)}"`).join(' | ');
      lines.push(`    ${rowLine}`);
    });
  } else if (table.textSummary !== undefined && table.textSummary.trim().length > 0) {
    lines.push(`    "${escapeInlineText(table.textSummary)}"`);
  }

  return lines;
}

function formatThemeBlock(theme: SlideTreeThemeSnapshot): string[] {
  const lines: string[] = [`Theme "${escapeInlineText(theme.name)}"`];

  const colorKeys = Object.keys(theme.colors);
  if (colorKeys.length > 0) {
    const orderedKeys: string[] = [];
    const seen = new Set<string>();
    for (const key of CANONICAL_THEME_COLOR_KEYS) {
      if (Object.prototype.hasOwnProperty.call(theme.colors, key)) {
        orderedKeys.push(key);
        seen.add(key);
      }
    }
    for (const key of colorKeys) {
      if (!seen.has(key)) {
        orderedKeys.push(key);
      }
    }
    const colorTokens = orderedKeys
      .map((k) => {
        const val = theme.colors[k];
        return val !== undefined ? `${k}=${val}` : null;
      })
      .filter((token): token is string => token !== null);
    if (colorTokens.length > 0) {
      lines.push(`  colors ${colorTokens.join(' ')}`);
    }
  }

  const fontTokens: string[] = [];
  if (theme.majorFont) {
    fontTokens.push(`major="${escapeInlineText(theme.majorFont)}"`);
  }
  if (theme.majorEaFont) {
    fontTokens.push(
      theme.majorFont
        ? `(ea="${escapeInlineText(theme.majorEaFont)}")`
        : `majorEa="${escapeInlineText(theme.majorEaFont)}"`,
    );
  }
  if (theme.minorFont) {
    fontTokens.push(`minor="${escapeInlineText(theme.minorFont)}"`);
  }
  if (theme.minorEaFont) {
    fontTokens.push(
      theme.minorFont
        ? `(ea="${escapeInlineText(theme.minorEaFont)}")`
        : `minorEa="${escapeInlineText(theme.minorEaFont)}"`,
    );
  }
  if (fontTokens.length > 0) {
    lines.push(`  fonts ${fontTokens.join(' ')}`);
  }

  if (theme.layouts && theme.layouts.length > 0) {
    const quotedLayouts = theme.layouts.map((l) => `"${escapeInlineText(l)}"`).join(', ');
    lines.push(`  layouts [${quotedLayouts}]`);
  }

  return lines;
}

function deduplicateFields(fields: readonly SlideTreeFieldName[]): SlideTreeFieldName[] {
  const result: SlideTreeFieldName[] = [];
  const seen = new Set<SlideTreeFieldName>();
  let hasGeoAlias = false;

  for (const f of fields) {
    if (f === 'geo' || f === 'bounds') {
      if (hasGeoAlias) {
        continue;
      }
      hasGeoAlias = true;
    }
    if (!seen.has(f)) {
      seen.add(f);
      result.push(f);
    }
  }
  return result;
}

function formatFieldsCompactLines(
  presentation: SlideTreePresentationNode,
  pages: SlideTreePageNode[],
  rawFields: SlideTreeFieldName[],
  idFilter: ReadonlySet<string> | null,
): string {
  const fields = deduplicateFields(rawFields);
  const lines: string[] = [];

  if (fields.includes('theme') && presentation.theme) {
    lines.push(...formatThemeBlock(presentation.theme));
  }

  const pageFields = fields.filter((f) => f !== 'theme');
  if (pageFields.length === 0) {
    return lines.join('\n');
  }

  const hasNotesField = pageFields.includes('notes');
  const hasTableField = pageFields.includes('table');
  const hasStyleField = pageFields.includes('style');
  const hasExplicitRoleField = pageFields.includes('role');
  const inlineFields = pageFields.filter((f) => f !== 'notes' && f !== 'table');
  const onlyTypeInline = inlineFields.length === 1 && inlineFields[0] === 'type';

  for (const page of pages) {
    const pageBodyLines: string[] = [];
    const hasNotes = pageHasNotes(page);

    if (hasNotesField && hasNotes && !idFilter) {
      pageBodyLines.push(`  "${escapeInlineText(page.notesText ?? '')}"`);
    }

    if (hasTableField || inlineFields.length > 0) {
      const targetElements = idFilter
        ? flattenElements(collectMatchedElementsForTree(page.elements, idFilter))
        : flattenElements(page.elements);

      for (const el of targetElements) {
        if (hasTableField && el.kind === 'TABLE') {
          pageBodyLines.push(...formatTableTopologyLines(el));
          continue;
        }

        if (inlineFields.length === 0) {
          continue;
        }

        const tokens: string[] = [];
        let matchedRequestedValue = false;

        for (const f of inlineFields) {
          if (f === 'type') {
            continue;
          }
          const token = extractInlineFieldToken(el, f);
          if (token !== null) {
            tokens.push(token);
            matchedRequestedValue = true;
          }
        }

        if (!matchedRequestedValue && !onlyTypeInline) {
          continue;
        }

        let kindTag =
          el.kind === 'UNSUPPORTED'
            ? `UNSUPPORTED(${el.nativeType.trim().toUpperCase() || 'UNKNOWN'})`
            : el.kind;

        if (hasStyleField && !hasExplicitRoleField && el.kind === 'SHAPE' && el.role) {
          kindTag = `SHAPE ${el.role}`;
        }

        const suffix = tokens.length > 0 ? ` ${tokens.join(' ')}` : '';
        pageBodyLines.push(`  ${el.id} ${kindTag}${suffix}`);
      }
    }

    if (pageBodyLines.length > 0) {
      const pageHeaderParts: string[] = [`Page ${page.pageIndex} [${page.id}]`];
      if (hasStyleField && page.backgroundHex) {
        pageHeaderParts.push(`bg=${page.backgroundHex}`);
      }
      if (hasNotesField && hasNotes) {
        pageHeaderParts.push('[notes]');
      }
      lines.push(pageHeaderParts.join(' '));
      lines.push(...pageBodyLines);
    }
  }

  return lines.join('\n');
}

function toPageElementNodeJson(el: SlideTreeElementNode): PageElementNodeJson {
  const boxPt = { x: el.bounds.x, y: el.bounds.y, w: el.bounds.w, h: el.bounds.h };

  switch (el.kind) {
    case 'SHAPE': {
      const flags: NonNullable<PageElementNodeJson['flags']> = [];
      if (el.isList) flags.push('list');
      if (el.hasLink) flags.push('link');
      if (el.hasFormula) flags.push('formula');

      const styleObj: Record<string, unknown> = {
        ...(el.fillHex !== undefined ? { fillHex: el.fillHex } : {}),
        ...(el.fontSizePt !== undefined ? { fontSizePt: el.fontSizePt } : {}),
        ...(el.style ?? {}),
      };

      return {
        id: el.id,
        kind: 'SHAPE',
        ...(el.role !== undefined ? { placeholderRole: el.role } : {}),
        ...(el.geometryType !== undefined ? { geometryType: el.geometryType } : {}),
        boxPt,
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(flags.length > 0 ? { flags } : {}),
        ...(el.text !== undefined ? { text: el.text } : {}),
        ...(Object.keys(styleObj).length > 0 ? { style: styleObj } : {}),
      };
    }

    case 'IMAGE': {
      const flags: NonNullable<PageElementNodeJson['flags']> = [];
      if (el.isCropped) flags.push('crop');
      if (el.hasLink) flags.push('link');

      return {
        id: el.id,
        kind: 'IMAGE',
        boxPt,
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(flags.length > 0 ? { flags } : {}),
        ...(el.alt !== undefined ? { alt: el.alt } : {}),
        ...(el.style !== undefined ? { style: { ...el.style } } : {}),
      };
    }

    case 'LINE': {
      const styleObj: Record<string, unknown> = {
        ...(el.strokeHex !== undefined ? { strokeHex: el.strokeHex } : {}),
        ...(el.weightPt !== undefined ? { strokeWeightPt: el.weightPt } : {}),
      };

      return {
        id: el.id,
        kind: 'LINE',
        boxPt,
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        connector: {
          category: el.category,
          ...(el.connector?.fromElementId
            ? {
                start: {
                  elementId: el.connector.fromElementId,
                  siteIndex: el.connector.fromSite ?? 0,
                },
              }
            : {}),
          ...(el.connector?.toElementId
            ? {
                end: {
                  elementId: el.connector.toElementId,
                  siteIndex: el.connector.toSite ?? 0,
                },
              }
            : {}),
          ...(el.arrow ? { arrow: el.arrow } : {}),
        },
        ...(Object.keys(styleObj).length > 0 ? { style: styleObj } : {}),
      };
    }

    case 'TABLE': {
      const merged = hasTableMergedCells(el);
      const textVal = el.fullTextMatrix ?? el.textSummary;

      return {
        id: el.id,
        kind: 'TABLE',
        boxPt,
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(merged ? { flags: ['merged'] } : {}),
        ...(textVal !== undefined ? { text: textVal } : {}),
        tableMeta: {
          rows: el.rows,
          cols: el.columns,
          merged,
          ...(el.colWidthsPt ? { colWidthsPt: el.colWidthsPt } : {}),
          ...(el.rowHeightsPt ? { rowHeightsPt: el.rowHeightsPt } : {}),
          ...(el.cells
            ? {
                cells: el.cells.map((c) => ({
                  r: c.r,
                  c: c.c,
                  rowSpan: c.rowSpan ?? 1,
                  colSpan: c.colSpan ?? 1,
                  ...(c.mergedInto ? { mergedInto: c.mergedInto } : {}),
                  text: c.text,
                })),
              }
            : {}),
        },
      };
    }

    case 'GROUP':
      return {
        id: el.id,
        kind: 'GROUP',
        boxPt,
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        children: el.children.map(toPageElementNodeJson),
      };

    case 'UNSUPPORTED':
      return {
        id: el.id,
        kind: 'UNSUPPORTED',
        unsupportedType: el.nativeType.trim().toUpperCase() || 'UNKNOWN',
        boxPt,
        ...(el.title !== undefined ? { title: el.title } : {}),
      };
  }
}

function toSlideNodeJson(page: SlideTreePageNode): SlideNodeJson {
  return {
    index: page.pageIndex,
    id: page.id,
    ...(page.layoutName !== undefined ? { layoutName: page.layoutName } : {}),
    background: page.backgroundHex ?? '#FFFFFF',
    hidden: Boolean(page.isHidden),
    hasNotes: pageHasNotes(page),
    ...(page.notesText !== undefined ? { notesText: page.notesText } : {}),
    elements: page.elements.map(toPageElementNodeJson),
  };
}

function serializeSlideTreeJson(
  presentation: SlideTreePresentationNode,
  selectedPages: SlideTreePageNode[],
  idFilter: ReadonlySet<string> | null,
): string {
  const filteredPages: SlideTreePageNode[] = idFilter
    ? selectedPages
        .map((page) => ({
          ...page,
          elements: collectMatchedElementsForTree(page.elements, idFilter),
        }))
        .filter((page) => page.elements.length > 0)
    : selectedPages;

  const payload: SlideTreeJson = {
    version: '1.0',
    presentation: {
      slideCount: presentation.slideCount,
      widthPt: presentation.widthPt,
      heightPt: presentation.heightPt,
      ...(presentation.theme?.name ? { themeName: presentation.theme.name } : {}),
      ...(presentation.theme?.colors && Object.keys(presentation.theme.colors).length > 0
        ? { themeColors: presentation.theme.colors }
        : {}),
    },
    slides: filteredPages.map(toSlideNodeJson),
    slideCount: presentation.slideCount,
    widthPt: presentation.widthPt,
    heightPt: presentation.heightPt,
    pages: filteredPages,
  };

  return JSON.stringify(payload);
}

/**
 * Serializes a presentation snapshot into Agent-optimized SlideTree v1.0 compact plain text.
 * - Strict 2-space ASCII indentation and LF `\n` (zero box-drawing characters).
 * - Strips redundant decimal places on global pt coordinates.
 * - Defaults `--fields` to compact line-text; emits JSON only when `options.json === true`.
 */
export function formatSlideTree(
  presentation: SlideTreePresentationNode,
  options: FormatSlideTreeOptions = {},
): string {
  const selectedPages = resolveSelectedPages(presentation.pages, options);
  const idFilter =
    options.elementIds && options.elementIds.length > 0 ? new Set(options.elementIds) : null;

  if (options.json === true) {
    return serializeSlideTreeJson(presentation, selectedPages, idFilter);
  }

  if (options.fields && options.fields.length > 0) {
    return formatFieldsCompactLines(presentation, selectedPages, options.fields, idFilter);
  }

  const themeAttr =
    presentation.theme?.name && presentation.theme.name.trim().length > 0
      ? `, theme="${escapeInlineText(presentation.theme.name.trim())}"`
      : '';

  const lines: string[] = [
    `Presentation (slideCount=${presentation.slideCount}, size=${formatPt(presentation.widthPt)}x${formatPt(presentation.heightPt)}pt${themeAttr})`,
  ];

  for (const page of selectedPages) {
    const visibleElements = idFilter
      ? collectMatchedElementsForTree(page.elements, idFilter)
      : page.elements;

    if (idFilter && visibleElements.length === 0) {
      continue;
    }

    const headerParts: string[] = [`  Page ${page.pageIndex} [${page.id}]`];
    if (page.layoutName && page.layoutName.trim().length > 0) {
      headerParts.push(`layout=${formatLayoutToken(page.layoutName)}`);
    }
    if (page.backgroundHex && page.backgroundHex.trim().length > 0) {
      headerParts.push(`bg=${page.backgroundHex.trim()}`);
    }
    headerParts.push(`(${visibleElements.length})`);
    if (pageHasNotes(page)) {
      headerParts.push('[notes]');
    }
    if (page.isHidden) {
      headerParts.push('[hidden]');
    }
    lines.push(headerParts.join(' '));

    for (const el of visibleElements) {
      lines.push(...formatElementFullLine(el, 2));
    }
  }

  return lines.join('\n');
}
