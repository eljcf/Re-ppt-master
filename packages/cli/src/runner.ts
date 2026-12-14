import { readFile } from 'node:fs/promises';
import {
  formatDocSearchResults,
  OfflineDocIndex,
} from '@re-ppt-master/doc-index';
import {
  type DeckSessionStoragePort,
  inspectDeckSlideTree,
  runDeckScriptSession,
} from '@re-ppt-master/runtime';
import { formatSlideTree } from '@re-ppt-master/slidetree';
import { parseCliArgs, type ScriptInputSource } from './parser.js';

export interface CliHostEnvironment extends DeckSessionStoragePort {
  readonly stdinText?: string;
  readonly readScriptFile?: (path: string) => Promise<string>;
}

export interface CliRunResult {
  readonly exitCode: number;
  readonly stdout: string;
  readonly stderr: string;
}

const HELP_TEXT = `re-ppt — PTC + Slide Script PPTX Engine
Usage:
  re-ppt inspect <deck.pptx> [--pages 0,1] [--fields text,bounds] [--json]
  re-ppt exec (- | -e "<js>" | <script.js>) --file <deck.pptx> [--dry-run] [--json]
  re-ppt doc <query> [--batch <q1> <q2>...] [--limit 3] [--json]
  re-ppt build (- | -e "<js>") --out <out.pptx> [--brand <id>] [--deck <id>] [--json]
  re-ppt fallback <operation> [--file <deck.pptx>] [--params '<json>'] [--schema]`;

async function resolveScriptSource(
  source: ScriptInputSource,
  env: CliHostEnvironment,
): Promise<string> {
  if (source.mode === 'inline') {
    return source.code;
  }
  if (source.mode === 'stdin') {
    if (env.stdinText === undefined || env.stdinText.trim().length === 0) {
      throw new Error('Expected Slide Script on stdin (`-`), but stdin was empty.');
    }
    return env.stdinText;
  }
  const reader = env.readScriptFile ?? ((p: string) => readFile(p, 'utf8'));
  return reader(source.scriptPath);
}

export async function runCli(
  argv: readonly string[],
  env: CliHostEnvironment = {},
): Promise<CliRunResult> {
  try {
    const parsed = parseCliArgs(argv);

    if (parsed.command === 'help') {
      return { exitCode: 0, stdout: HELP_TEXT, stderr: '' };
    }

    if (parsed.command === 'doc') {
      const index = new OfflineDocIndex();
      if (parsed.queries.length === 1) {
        const hits = index.search(parsed.queries[0]!, { limit: parsed.limit });
        return {
          exitCode: 0,
          stdout: formatDocSearchResults(hits, { json: parsed.json }),
          stderr: '',
        };
      }
      const batch = index.searchBatch(parsed.queries, { limit: parsed.limit });
      if (parsed.json) {
        return { exitCode: 0, stdout: JSON.stringify(batch), stderr: '' };
      }
      const blocks = Object.entries(batch).map(
        ([q, items]) => `## ${q}\n${formatDocSearchResults(items)}`,
      );
      return { exitCode: 0, stdout: blocks.join('\n\n'), stderr: '' };
    }

    if (parsed.command === 'inspect') {
      const tree = await inspectDeckSlideTree(parsed.filePath, env);
      const output = formatSlideTree(tree, {
        pageIndices: parsed.pageIndices,
        fields: parsed.fields,
        json: parsed.json,
      });
      return { exitCode: 0, stdout: output, stderr: '' };
    }

    if (parsed.command === 'exec' || parsed.command === 'build') {
      const targetPath = parsed.command === 'exec' ? parsed.filePath : parsed.outPath;
      const dryRun = parsed.command === 'exec' ? parsed.dryRun : false;
      const scriptCode = await resolveScriptSource(parsed.source, env);
      const execResult = await runDeckScriptSession({
        targetPath,
        scriptCode,
        mode: parsed.command === 'exec' ? 'edit' : 'build',
        dryRun,
        storage: env,
      });

      const stdout = parsed.json ? JSON.stringify(execResult) : execResult.summary;
      return { exitCode: 0, stdout, stderr: '' };
    }

    if (parsed.command === 'fallback') {
      if (parsed.showSchema) {
        const schemaMsg = `Fallback schema for ${parsed.operation}: accepts --file <deck.pptx> --params '<json>'`;
        return {
          exitCode: 0,
          stdout: parsed.json
            ? JSON.stringify({ operation: parsed.operation, schema: schemaMsg })
            : schemaMsg,
          stderr: '',
        };
      }
      const msg = `[fallback:${parsed.operation}] queued on ${parsed.filePath ?? '<unspecified>'}`;
      return {
        exitCode: 0,
        stdout: parsed.json ? JSON.stringify({ ok: true, message: msg }) : msg,
        stderr: '',
      };
    }

    return { exitCode: 1, stdout: '', stderr: 'Unhandled CLI command.' };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { exitCode: 1, stdout: '', stderr: message };
  }
}
