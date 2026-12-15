export type McpMetaToolName =
  | 'inspect_deck'
  | 'execute_script'
  | 'search_api'
  | 'build_deck'
  | 'fallback_op';

export interface JsonSchemaProperty {
  readonly type: 'string' | 'number' | 'boolean' | 'array' | 'object';
  readonly description: string;
  readonly items?: { readonly type: 'string' | 'number' };
  readonly enum?: readonly string[];
  readonly default?: unknown;
}

export interface McpToolDefinition {
  readonly name: McpMetaToolName;
  readonly description: string;
  readonly inputSchema: {
    readonly type: 'object';
    readonly properties: Readonly<Record<string, JsonSchemaProperty>>;
    readonly required: readonly string[];
  };
}

export const MAX_ALLOWED_MCP_META_TOOLS = 5 as const;

/**
 * Code Mode MCP Meta-Tools (strictly 5 tools — atomic tool proliferation is forbidden).
 * Schema fields match `docs/specs/slide-script-and-mcp-spec.md` §3.3 while handlers remain
 * backward-compatible with camelCase aliases (`filePath`, `outPath`, `dryRun`, `query`, `batch`).
 */
const RAW_META_TOOLS: readonly McpToolDefinition[] = [
  {
    name: 'inspect_deck',
    description:
      'Read compact 2-space SlideTree snapshot (or compact --fields slice) of a .pptx deck in a single call with global pt coordinates.',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Target .pptx file path' },
        pages: {
          type: 'string',
          description: 'Optional 0-based page range spec (e.g. "0,2-4")',
        },
        element_ids: {
          type: 'array',
          items: { type: 'string' },
          description: 'Optional element IDs to drill into',
        },
        fields: {
          type: 'array',
          items: { type: 'string' },
          description: 'Optional compact field slice (e.g. ["text", "style", "geo", "table", "notes", "theme"])',
        },
        format: {
          type: 'string',
          enum: ['text', 'json'],
          description: 'Output format (defaults to compact "text"; use "json" only for machine parsing)',
          default: 'text',
        },
      },
      required: ['file_path'],
    },
  },
  {
    name: 'execute_script',
    description:
      'Execute synchronous GAS-style Slide Script (SlidesApp + DeckBuilder, pt units) inside an isolated QuickJS-ng WASM sandbox + Workspace; commits atomically and verifies readback by default.',
    inputSchema: {
      type: 'object',
      properties: {
        file_path: { type: 'string', description: 'Target .pptx file path' },
        script: {
          type: 'string',
          description: 'Inline synchronous JavaScript using SlidesApp.getActivePresentation()',
        },
        output_path: {
          type: 'string',
          description: 'Optional output .pptx path (defaults to atomic in-place overwrite of file_path)',
        },
        dry_run: {
          type: 'boolean',
          description: 'Optional preview flag; defaults to false (direct atomic save + readback verify)',
          default: false,
        },
        return_touched_tree: {
          type: 'boolean',
          description: 'Return updated compact SlideTree overview after commit (default true)',
          default: true,
        },
        allow_dirs: {
          type: 'array',
          items: { type: 'string' },
          description: 'Additional whitelisted local directories readable via ResourceBroker for image insertion/replacement',
        },
      },
      required: ['file_path', 'script'],
    },
  },
  {
    name: 'search_api',
    description:
      'Offline code-synced Slide Script API lookup, GAS misguess auto-correction (e.g. Shape.setText -> getText().setText()), and fallback routing.',
    inputSchema: {
      type: 'object',
      properties: {
        queries: {
          type: 'array',
          items: { type: 'string' },
          description: 'Batch of 1..10 symbols or natural-language queries resolved offline in <5ms',
        },
        query: {
          type: 'string',
          description: 'Optional single symbol or natural-language query shorthand',
        },
        limit: { type: 'number', description: 'Max hits per query (default: 2)', default: 2 },
      },
      required: [],
    },
  },
  {
    name: 'build_deck',
    description:
      'Generate a high-aesthetic native .pptx deck from scratch in one batch call using brand/layout/deck/style templates and native DrawingML compilation.',
    inputSchema: {
      type: 'object',
      properties: {
        output_path: { type: 'string', description: 'Output .pptx file path' },
        script: {
          type: 'string',
          description: 'Batch generation JS script invoking DeckBuilder / SlidesApp',
        },
        canvas: {
          type: 'string',
          description: 'Canvas preset: ppt169 (default) | ppt43 | a4_landscape | a4_portrait | xiaohongshu',
          default: 'ppt169',
        },
        brand: { type: 'string', description: 'Optional brand template ID (e.g. anthropic, mckinsey, tencent)' },
        style: { type: 'string', description: 'Optional visual style ID (e.g. mbb-consulting, product-launch)' },
        layout: { type: 'string', description: 'Optional layout pack ID (e.g. presentation_core, report_core)' },
        deck: { type: 'string', description: 'Optional full deck template ID (e.g. 中国电信, 中汽研)' },
        dry_run: { type: 'boolean', description: 'Preview without writing output file (default false)', default: false },
        allow_dirs: {
          type: 'array',
          items: { type: 'string' },
          description: 'Optional whitelisted local image directories',
        },
        return_touched_tree: {
          type: 'boolean',
          description: 'Return compact SlideTree overview of generated deck (default true)',
          default: true,
        },
      },
      required: ['output_path', 'script'],
    },
  },
  {
    name: 'fallback_op',
    description:
      'Dedicated escape hatch for long-tail native OOXML capabilities marked UNSUPPORTED(TYPE) in SlideTree (transitions incl. morph, native chart data + xlsx hot-update, SmartArt text, media extraction, slide previews).',
    inputSchema: {
      type: 'object',
      properties: {
        operation: {
          type: 'string',
          enum: [
            'list_ops',
            'get_schema',
            'update_slide_transition',
            'update_page_transition',
            'update_chart_data',
            'update_smartart_text',
            'export_slide_previews',
            'extract_media',
          ],
          description: 'Fallback operation identifier',
        },
        file_path: { type: 'string', description: 'Target .pptx file path' },
        output_path: { type: 'string', description: 'Optional output .pptx file path for mutating operations' },
        params: { type: 'object', description: 'Operation-specific parameters (call get_schema to inspect)' },
      },
      required: ['operation'],
    },
  },
];

export const MCP_META_TOOLS: readonly McpToolDefinition[] = Object.freeze(RAW_META_TOOLS);
