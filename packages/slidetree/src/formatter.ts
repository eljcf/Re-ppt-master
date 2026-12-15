import type {
  FormatSlideTreeOptions,
  SlideTreeBoundsPt,
  SlideTreeElementNode,
  SlideTreeFieldName,
  SlideTreePageNode,
  SlideTreePresentationNode,
} from './types.js';

const BOX_DRAWING_CHAR_RE = /[\u2500-\u257F]/u;

export function hasBoxDrawingCharacters(text: string): boolean {
  return BOX_DRAWING_CHAR_RE.test(text);
}

/**
 * Formats a pt coordinate/dimension as integer when exact, or up to 2 decimal places
 * with trailing zeros stripped (e.g. 960.00 -> "960", 152.50 -> "152.5", -0 -> "0").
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

export function escapeInlineText(raw: string): string {
  return raw
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\\/g, '\\\\')
    .replace(/"/g, '\\"')
    .replace(/\n/g, '\\n');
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
      parts.push(bounds);
      if (el.isList) {
        parts.push('[list]');
      }
      if (el.hasLink) {
        parts.push('[link]');
      }
      if (el.text !== undefined && el.text.length > 0) {
        parts.push(`"${escapeInlineText(el.text)}"`);
      }
      return [parts.join(' ')];
    }
    case 'IMAGE': {
      const parts: string[] = [`${indent}IMAGE [${el.id}]`, bounds];
      if (el.hasLink) {
        parts.push('[link]');
      }
      if (el.alt !== undefined && el.alt.length > 0) {
        parts.push(`alt="${escapeInlineText(el.alt)}"`);
      }
      return [parts.join(' ')];
    }
    case 'LINE': {
      const parts: string[] = [`${indent}LINE [${el.id}]`, el.category];
      if (el.connector) {
        const c = el.connector;
        parts.push(`connector ${c.fromElementId}#${c.fromSite}->${c.toElementId}#${c.toSite}`);
      }
      parts.push(bounds);
      return [parts.join(' ')];
    }
    case 'TABLE': {
      const parts: string[] = [
        `${indent}TABLE [${el.id}]`,
        `${el.rows}x${el.columns}`,
        bounds,
      ];
      if (el.hasMergedCells) {
        parts.push('[merged]');
      }
      if (el.textSummary !== undefined && el.textSummary.length > 0) {
        parts.push(`"${escapeInlineText(el.textSummary)}"`);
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
      return [`${indent}UNSUPPORTED(${normalizedType}) [${el.id}] ${bounds}`];
    }
  }
}

function flattenElements(elements: SlideTreeElementNode[]): SlideTreeElementNode[] {
  const result: SlideTreeElementNode[] = [];
  for (const el of elements) {
    result.push(el);
    if (el.kind === 'GROUP') {
      result.push(...flattenElements(el.children));
    }
  }
  return result;
}

function extractFieldToken(el: SlideTreeElementNode, field: SlideTreeFieldName): string | null {
  switch (field) {
    case 'type':
      return el.kind === 'UNSUPPORTED' ? `UNSUPPORTED(${el.nativeType.toUpperCase()})` : el.kind;
    case 'bounds':
      return formatBoundsPt(el.bounds);
    case 'text':
      if (el.kind === 'SHAPE' && el.text !== undefined && el.text.length > 0) {
        return `"${escapeInlineText(el.text)}"`;
      }
      if (el.kind === 'TABLE' && el.textSummary !== undefined && el.textSummary.length > 0) {
        return `"${escapeInlineText(el.textSummary)}"`;
      }
      return null;
    case 'role':
      return el.kind === 'SHAPE' && el.role ? el.role : null;
    case 'fill':
      return el.kind === 'SHAPE' && el.fillHex ? `fill=${el.fillHex}` : null;
    case 'fontSize':
      return el.kind === 'SHAPE' && el.fontSizePt !== undefined
        ? `size=${formatPt(el.fontSizePt)}pt`
        : null;
    case 'alt':
      return el.kind === 'IMAGE' && el.alt ? `alt="${escapeInlineText(el.alt)}"` : null;
    default:
      return null;
  }
}

function filterPages(
  pages: SlideTreePageNode[],
  pageIndices?: number[],
): SlideTreePageNode[] {
  if (!pageIndices || pageIndices.length === 0) {
    return pages;
  }
  const allowed = new Set(pageIndices);
  return pages.filter((p) => allowed.has(p.pageIndex));
}

function formatFieldsCompactLines(
  pages: SlideTreePageNode[],
  fields: SlideTreeFieldName[],
  elementIds?: string[],
): string {
  const idFilter = elementIds && elementIds.length > 0 ? new Set(elementIds) : null;
  const lines: string[] = [];

  for (const page of pages) {
    const pageLines: string[] = [];
    for (const el of flattenElements(page.elements)) {
      if (idFilter && !idFilter.has(el.id)) {
        continue;
      }
      const tokens: string[] = [];
      let matchedRequestedValue = false;
      for (const f of fields) {
        if (f === 'type') continue;
        const token = extractFieldToken(el, f);
        if (token !== null) {
          tokens.push(token);
          matchedRequestedValue = true;
        }
      }
      if (!matchedRequestedValue && !(fields.length === 1 && fields[0] === 'type')) {
        continue;
      }
      const kindTag =
        el.kind === 'UNSUPPORTED' ? `UNSUPPORTED(${el.nativeType.toUpperCase()})` : el.kind;
      const suffix = tokens.length > 0 ? ` ${tokens.join(' ')}` : '';
      pageLines.push(`  ${el.id} ${kindTag}${suffix}`);
    }
    if (pageLines.length > 0) {
      lines.push(`Page ${page.pageIndex} [${page.id}]`);
      lines.push(...pageLines);
    }
  }

  return lines.join('\n');
}

/**
 * Serializes a presentation snapshot into Agent-optimized SlideTree compact plain text.
 * - Uses strict 2-space indentation and ASCII markers (zero box-drawing characters).
 * - Strips redundant decimal places on global pt coordinates.
 * - Defaults `--fields` to compact line-text; emits JSON only when `options.json === true`.
 */
export function formatSlideTree(
  presentation: SlideTreePresentationNode,
  options: FormatSlideTreeOptions = {},
): string {
  const selectedPages = filterPages(presentation.pages, options.pageIndices);

  if (options.json === true) {
    return JSON.stringify({
      slideCount: presentation.slideCount,
      widthPt: presentation.widthPt,
      heightPt: presentation.heightPt,
      pages: selectedPages,
    });
  }

  if (options.fields && options.fields.length > 0) {
    return formatFieldsCompactLines(selectedPages, options.fields, options.elementIds);
  }

  const idFilter =
    options.elementIds && options.elementIds.length > 0 ? new Set(options.elementIds) : null;

  const lines: string[] = [
    `Presentation (slideCount=${presentation.slideCount}, size=${formatPt(presentation.widthPt)}x${formatPt(presentation.heightPt)}pt)`,
  ];

  for (const page of selectedPages) {
    const visibleElements = idFilter
      ? page.elements.filter((el) => idFilter.has(el.id))
      : page.elements;
    const headerParts: string[] = [`  Page ${page.pageIndex} [${page.id}]`];
    if (page.backgroundHex) {
      headerParts.push(`bg=${page.backgroundHex}`);
    }
    headerParts.push(`(${visibleElements.length})`);
    if (page.hasNotes) {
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
