export type SupportedAgentHost =
  | 'claude-code'
  | 'codex'
  | 'cursor'
  | 'antigravity'
  | 'windsurf';

export interface AgentMcpConfigSnippet {
  readonly agent: SupportedAgentHost;
  readonly configFilePath: string;
  readonly format: 'json' | 'toml';
  readonly content: string;
}

export interface AgentConfigOptions {
  /** Command used to launch the stdio MCP server (defaults to `"node"`). */
  readonly command?: string;
  /** Arguments passed to `command` (defaults to `["/ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs", "mcp"]`). */
  readonly args?: readonly string[];
  /** Server registration name (defaults to `"re-ppt-master"`). */
  readonly serverName?: string;
}

/**
 * Generates zero-npm MCP server configuration snippets for the five major Coding Agents:
 * Claude Code, OpenAI Codex CLI, Cursor, Google Antigravity, and Windsurf.
 */
export function generateAgentMcpConfig(
  agent: SupportedAgentHost,
  options?: AgentConfigOptions,
): AgentMcpConfigSnippet {
  const serverName = options?.serverName ?? 're-ppt-master';
  const command = options?.command ?? 'node';
  const args = options?.args
    ? [...options.args]
    : ['/ABSOLUTE/PATH/TO/re-ppt-master/scripts/bootstrap-run.mjs', 'mcp'];

  if (agent === 'codex') {
    const argsToml = args.map((a) => JSON.stringify(a)).join(', ');
    return {
      agent,
      configFilePath: '~/.codex/config.toml',
      format: 'toml',
      content: [
        `[mcp_servers.${JSON.stringify(serverName)}]`,
        `command = ${JSON.stringify(command)}`,
        `args = [${argsToml}]`,
        '',
      ].join('\n'),
    };
  }

  const configPathByAgent: Record<Exclude<SupportedAgentHost, 'codex'>, string> = {
    'claude-code': '.mcp.json',
    cursor: '.cursor/mcp.json',
    antigravity: '~/.gemini/antigravity/mcp_config.json',
    windsurf: '~/.codeium/windsurf/mcp_config.json',
  };

  const jsonObj = {
    mcpServers: {
      [serverName]: {
        command,
        args,
      },
    },
  };

  return {
    agent,
    configFilePath: configPathByAgent[agent],
    format: 'json',
    content: `${JSON.stringify(jsonObj, null, 2)}\n`,
  };
}

export const ALL_SUPPORTED_AGENT_HOSTS: readonly SupportedAgentHost[] = Object.freeze([
  'claude-code',
  'codex',
  'cursor',
  'antigravity',
  'windsurf',
]);
