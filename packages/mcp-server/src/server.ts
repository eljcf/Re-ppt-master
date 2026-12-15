import {
  formatDocSearchResults,
  OfflineDocIndex,
} from '@re-ppt-master/doc-index';
import {
  type DeckSessionStoragePort,
  inspectDeckSlideTree,
  runDeckScriptSession,
} from '@re-ppt-master/runtime';
import {
  formatSlideTree,
  parsePageRangeSpec,
  type SlideTreeFieldName,
} from '@re-ppt-master/slidetree';
import { MCP_META_TOOLS, type McpToolDefinition } from './tools.js';

export type McpServerDependencies = DeckSessionStoragePort;

export interface JsonRpcRequest {
  readonly jsonrpc: '2.0';
  readonly id?: string | number | null;
  readonly method: string;
  readonly params?: Record<string, unknown>;
}

export interface JsonRpcResponse {
  readonly jsonrpc: '2.0';
  readonly id: string | number | null;
  readonly result?: unknown;
  readonly error?: {
    readonly code: number;
    readonly message: string;
  };
}

export class RePptMcpServer {
  private readonly deps: McpServerDependencies;
  private readonly docIndex = new OfflineDocIndex();

  constructor(deps: McpServerDependencies = {}) {
    this.deps = deps;
  }

  public listTools(): readonly McpToolDefinition[] {
    return MCP_META_TOOLS;
  }

  public async callTool(
    name: string,
    args: Record<string, unknown> = {},
  ): Promise<{ content: Array<{ type: 'text'; text: string }>; isError?: boolean }> {
    try {
      switch (name) {
        case 'inspect_deck': {
          const filePath = String(args['file_path'] ?? args['filePath'] ?? '');
          if (!filePath) {
            throw new Error('inspect_deck requires file_path (or filePath)');
          }
          const tree = await inspectDeckSlideTree(filePath, this.deps);
          let pageIndices = Array.isArray(args['pageIndices'])
            ? (args['pageIndices'] as number[])
            : undefined;
          if (!pageIndices && typeof args['pages'] === 'string' && args['pages'].trim().length > 0) {
            pageIndices = parsePageRangeSpec(args['pages']);
          }
          const elementIds = Array.isArray(args['element_ids'])
            ? (args['element_ids'] as string[])
            : Array.isArray(args['elementIds'])
              ? (args['elementIds'] as string[])
              : undefined;
          const fields = Array.isArray(args['fields'])
            ? (args['fields'] as SlideTreeFieldName[])
            : undefined;
          const jsonMode = args['format'] === 'json' || args['json'] === true;
          const text = formatSlideTree(tree, {
            pageIndices,
            elementIds,
            fields,
            json: jsonMode,
          });
          return { content: [{ type: 'text', text }] };
        }

        case 'execute_script':
        case 'build_deck': {
          const targetPath =
            name === 'execute_script'
              ? String(args['file_path'] ?? args['filePath'] ?? '')
              : String(args['output_path'] ?? args['outPath'] ?? '');
          const outputPath =
            name === 'execute_script'
              ? String(args['output_path'] ?? args['outPath'] ?? targetPath)
              : targetPath;
          const script = String(args['script'] ?? '');
          const dryRun = Boolean(args['dry_run'] ?? args['dryRun'] ?? false);
          const allowDirs = Array.isArray(args['allow_dirs'])
            ? (args['allow_dirs'] as string[])
            : undefined;

          if (!targetPath || !script) {
            throw new Error(`${name} requires target path and script`);
          }

          const result = await runDeckScriptSession({
            targetPath,
            outputPath,
            scriptCode: script,
            mode: name === 'execute_script' ? 'edit' : 'build',
            dryRun,
            allowDirs,
            storage: this.deps,
          });

          const returnTree = args['return_touched_tree'] !== false;
          const treeOverview = returnTree ? `\n${formatSlideTree(result.slideTree)}` : '';
          const logText = result.logs.length > 0 ? `\nlogs:\n${result.logs.join('\n')}` : '';
          return {
            content: [{ type: 'text', text: `${result.summary}${logText}${treeOverview}` }],
          };
        }

        case 'search_api': {
          const limit = typeof args['limit'] === 'number' ? args['limit'] : 3;
          const batch = Array.isArray(args['queries'])
            ? (args['queries'] as string[])
            : Array.isArray(args['batch'])
              ? (args['batch'] as string[])
              : undefined;
          if (batch && batch.length > 0) {
            const grouped = this.docIndex.searchBatch(batch, { limit });
            const text = Object.entries(grouped)
              .map(([q, hits]) => `## ${q}\n${formatDocSearchResults(hits)}`)
              .join('\n\n');
            return { content: [{ type: 'text', text }] };
          }
          const query = String(args['query'] ?? '');
          if (!query) {
            throw new Error('search_api requires `queries`, `query`, or `batch`');
          }
          const hits = this.docIndex.search(query, { limit });
          return { content: [{ type: 'text', text: formatDocSearchResults(hits) }] };
        }

        case 'fallback_op': {
          const operation = String(args['operation'] ?? '');
          if (!operation) {
            throw new Error('fallback_op requires `operation`');
          }
          return {
            content: [
              {
                type: 'text',
                text: `[fallback_op:${operation}] accepted for ${String(args['file_path'] ?? args['filePath'] ?? '<unspecified>')}`,
              },
            ],
          };
        }

        default:
          return {
            isError: true,
            content: [{ type: 'text', text: `Unknown MCP meta-tool: ${name}` }],
          };
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: 'text', text: msg }],
      };
    }
  }

  public async handleJsonRpc(req: JsonRpcRequest): Promise<JsonRpcResponse | null> {
    if (req.id === undefined) {
      return null;
    }

    if (req.method === 'initialize') {
      return {
        jsonrpc: '2.0',
        id: req.id,
        result: {
          protocolVersion: '2024-11-05',
          capabilities: { tools: {} },
          serverInfo: { name: 're-ppt-master', version: '0.1.0' },
        },
      };
    }

    if (req.method === 'tools/list') {
      return {
        jsonrpc: '2.0',
        id: req.id,
        result: { tools: this.listTools() },
      };
    }

    if (req.method === 'tools/call') {
      const toolName = String(req.params?.['name'] ?? '');
      const toolArgs = (req.params?.['arguments'] as Record<string, unknown> | undefined) ?? {};
      const callResult = await this.callTool(toolName, toolArgs);
      return {
        jsonrpc: '2.0',
        id: req.id,
        result: callResult,
      };
    }

    return {
      jsonrpc: '2.0',
      id: req.id,
      error: { code: -32601, message: `Method not found: ${req.method}` },
    };
  }
}
