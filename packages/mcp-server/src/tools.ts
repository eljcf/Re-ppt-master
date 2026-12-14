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
 */
const RAW_META_TOOLS: readonly McpToolDefinition[] = [
  {
    name: 'inspect_deck',
    description:
      'Read compact 2-space SlideTree snapshot (or compact --fields slice) of a .pptx deck in a single call with global pt coordinates.',
    inputSchema: {
      type: 'object',
      properties: {
        filePath: { type: 'string', description: 'Target .pptx file path' },
        pageIndices: {
          type: 'array',
          items: { type: 'number' },
          description: 'Optional 0-based page indices filter',
        },
        fields: {
          type: 'array',
          items: { type: 'string' },
          description: 'Optional compact field slice (e.g. ["text", "bounds"])',
        },
      },
      required: ['filePath'],
    },
  },
  {
    name: 'execute_script',
    description:
      'Execute synchronous GAS-style Slide Script (SlidesApp, pt units) inside an isolated QuickJS-ng WASM sandbox + Workspace; commits atomically and verifies readback by default.',
    inputSchema: {
      type: 'object',
      properties: {
        filePath: { type: 'string', description: 'Target .pptx file path' },
        script: {
          type: 'string',
          description: 'Inline synchronous JavaScript using SlidesApp.getActivePresentation()',
        },
        dryRun: {
          type: 'boolean',
          description: 'Optional preview flag; defaults to false (direct atomic save + readback verify)',
          default: false,
        },
      },
      required: ['filePath', 'script'],
    },
  },
  {
    name: 'search_api',
    description:
      'Offline code-synced Slide Script API lookup, GAS misguess auto-correction (e.g. Shape.setText -> getText().setText()), and fallback routing.',
    inputSchema: {
      type: 'object',
      properties: {
        query: { type: 'string', description: 'Single symbol or natural language intent' },
        batch: {
          type: 'array',
          items: { type: 'string' },
          description: 'Optional batch of queries to resolve in a single turn',
        },
        limit: { type: 'number', description: 'Max hits per query (default: 3)', default: 3 },
      },
      required: [],
    },
  },
  {
    name: 'build_deck',
    description:
      'Generate a high-aesthetic native .pptx deck from scratch in one batch call using brand/layout/deck templates and SVG-to-DrawingML compilation.',
    inputSchema: {
      type: 'object',
      properties: {
        outPath: { type: 'string', description: 'Output .pptx file path' },
        script: {
          type: 'string',
          description: 'Batch generation JS script invoking SlidesApp.DeckBuilder or Slide.insertSvgFragment()',
        },
        brandId: { type: 'string', description: 'Optional brand template ID' },
        deckTemplateId: { type: 'string', description: 'Optional deck template ID' },
      },
      required: ['outPath', 'script'],
    },
  },
  {
    name: 'fallback_op',
    description:
      'Dedicated escape hatch for long-tail native OOXML capabilities marked UNSUPPORTED(TYPE) in SlideTree (e.g. chart workbook series, SmartArt text, slide transitions).',
    inputSchema: {
      type: 'object',
      properties: {
        operation: { type: 'string', description: 'Fallback operation identifier' },
        filePath: { type: 'string', description: 'Target .pptx file path' },
        params: { type: 'object', description: 'Operation-specific parameters' },
      },
      required: ['operation'],
    },
  },
];

export const MCP_META_TOOLS: readonly McpToolDefinition[] = Object.freeze(RAW_META_TOOLS);
