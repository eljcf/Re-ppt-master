import { describe, expect, it } from 'vitest';
import { formatDocSearchResults, OfflineDocIndex } from '@re-ppt-master/doc-index';
import {
  MAX_ALLOWED_MCP_META_TOOLS,
  MCP_META_TOOLS,
  RePptMcpServer,
} from '@re-ppt-master/mcp-server';

describe('Layer 1 @re-ppt-master/mcp-server and @re-ppt-master/doc-index contracts', () => {
  it('exposes strictly <= 5 Code Mode meta-tools in @re-ppt-master/mcp-server', async () => {
    expect(MCP_META_TOOLS.length).toBeGreaterThanOrEqual(3);
    expect(MCP_META_TOOLS.length).toBeLessThanOrEqual(MAX_ALLOWED_MCP_META_TOOLS);
    expect(MCP_META_TOOLS.map((t) => t.name)).toEqual([
      'inspect_deck',
      'execute_script',
      'search_api',
      'build_deck',
      'fallback_op',
    ]);

    const server = new RePptMcpServer();
    const listRpc = await server.handleJsonRpc({
      jsonrpc: '2.0',
      id: 1,
      method: 'tools/list',
    });
    const tools = (listRpc?.result as { tools: unknown[] }).tools;
    expect(tools).toHaveLength(5);

    const searchRpc = await server.handleJsonRpc({
      jsonrpc: '2.0',
      id: 2,
      method: 'tools/call',
      params: {
        name: 'search_api',
        arguments: { query: 'Shape.setText' },
      },
    });
    const contentText = (
      searchRpc?.result as { content: Array<{ text: string }> }
    ).content[0]?.text;
    expect(contentText).toContain('Unsupported: Shape.setText');
    expect(contentText).toContain('getText().setText()');
  });

  it('resolves GAS misguesses, Chinese intent queries, and fallback tool routes offline', () => {
    const doc = new OfflineDocIndex();

    const misguess = formatDocSearchResults(doc.search('Shape.setText', { limit: 1 }));
    expect(misguess).toBe('Unsupported: Shape.setText\nFix: call getText().setText() instead');

    const nlApi = formatDocSearchResults(doc.search('设置文本框垂直居中', { limit: 1 }));
    expect(nlApi).toContain('Shape.setContentAlignment');

    const fallback = formatDocSearchResults(
      doc.search('设置幻灯片页面转场平滑切换', { limit: 1 }),
    );
    expect(fallback).toContain('[fallback_op] update_page_transition');
  });
});
