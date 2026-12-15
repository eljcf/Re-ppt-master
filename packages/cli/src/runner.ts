import { readFile } from 'node:fs/promises';
import type { DeckSessionStoragePort } from '@re-ppt-master/runtime';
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

const VERSION_TEXT = 're-ppt 0.1.0';

const HELP_TEXT = `re-ppt — PTC + Slide Script PPTX Engine
Usage:
  re-ppt inspect <deck.pptx> [--pages 0,2-4] [--elements id1,id2] [--fields text,style,geo,table,notes,theme] [--json]
  re-ppt exec (- | -e "<js>" | <script.js>) --file <deck.pptx> [--out <out.pptx>] [--allow-dir <dir>] [--dry-run] [--json]
  re-ppt doc <query> [--batch <q1> <q2>...] [--limit 3] [--json]
  re-ppt build (- | -e "<js>") --out <out.pptx> [--canvas ppt169] [--brand <id>] [--style <id>] [--layout <id>] [--deck <id>] [--json]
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

function injectBuildDefaultsPrefix(parsed: Extract<ReturnType<typeof parseCliArgs>, { command: 'build' }>): string {
  const cfgEntries: string[] = [];
  if (parsed.canvas) cfgEntries.push(`canvas: ${JSON.stringify(parsed.canvas)}`);
  if (parsed.brandId) cfgEntries.push(`brand: ${JSON.stringify(parsed.brandId)}`);
  if (parsed.styleId) cfgEntries.push(`style: ${JSON.stringify(parsed.styleId)}`);
  if (parsed.layoutId) cfgEntries.push(`layout: ${JSON.stringify(parsed.layoutId)}`);
  if (parsed.deckId) cfgEntries.push(`deck: ${JSON.stringify(parsed.deckId)}`);
  if (cfgEntries.length === 0) return '';
  return `DeckBuilder.fromActive({ ${cfgEntries.join(', ')} });\n`;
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

    if (parsed.command === 'version') {
      return { exitCode: 0, stdout: VERSION_TEXT, stderr: '' };
    }

    if (parsed.command === 'doc') {
      const { formatDocSearchResults, OfflineDocIndex } = await import('@re-ppt-master/doc-index');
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
      const { inspectDeckSlideTree } = await import('@re-ppt-master/runtime');
      const tree = await inspectDeckSlideTree(parsed.filePath, env);
      const output = formatSlideTree(tree, {
        pageIndices: parsed.pageIndices,
        elementIds: parsed.elementIds,
        fields: parsed.fields,
        json: parsed.json,
      });
      return { exitCode: 0, stdout: output, stderr: '' };
    }

    if (parsed.command === 'exec' || parsed.command === 'build') {
      const { runDeckScriptSession } = await import('@re-ppt-master/runtime');
      const targetPath = parsed.command === 'exec' ? parsed.filePath : parsed.outPath;
      const outputPath =
        parsed.command === 'exec' ? (parsed.outPath ?? parsed.filePath) : parsed.outPath;
      const dryRun = parsed.command === 'exec' ? parsed.dryRun : false;
      const rawScript = await resolveScriptSource(parsed.source, env);
      const scriptCode =
        parsed.command === 'build'
          ? `${injectBuildDefaultsPrefix(parsed)}${rawScript}`
          : rawScript;

      const execResult = await runDeckScriptSession({
        targetPath,
        outputPath,
        scriptCode,
        mode: parsed.command === 'exec' ? 'edit' : 'build',
        dryRun,
        allowDirs: parsed.allowDirs,
        storage: env,
      });

      const logBlock =
        !parsed.json && execResult.logs.length > 0
          ? `\n${execResult.logs.join('\n')}`
          : '';
      const stdout = parsed.json
        ? JSON.stringify(execResult)
        : `${execResult.summary}${logBlock}`;
      return { exitCode: 0, stdout, stderr: '' };
    }

    if (parsed.command === 'fallback') {
      const { runFallbackOperation } = await import('@re-ppt-master/runtime');
      let parsedParams: Record<string, unknown> | undefined;
      if (parsed.paramsJson) {
        try {
          const decoded: unknown = JSON.parse(parsed.paramsJson);
          if (!decoded || typeof decoded !== 'object' || Array.isArray(decoded)) {
            throw new Error('`--params` must be a JSON object.');
          }
          parsedParams = decoded as Record<string, unknown>;
        } catch (parseErr) {
          throw new Error(
            `Invalid JSON for --params: ${parseErr instanceof Error ? parseErr.message : String(parseErr)}`,
          );
        }
      }

      const fallbackRes = await runFallbackOperation({
        operation: parsed.operation,
        ...(parsed.filePath !== undefined ? { filePath: parsed.filePath } : {}),
        ...(parsed.outPath !== undefined ? { outputPath: parsed.outPath } : {}),
        ...(parsedParams !== undefined ? { params: parsedParams } : {}),
        showSchema: parsed.showSchema,
      });

      return {
        exitCode: 0,
        stdout: parsed.json ? JSON.stringify(fallbackRes) : fallbackRes.summary,
        stderr: '',
      };
    }

    return { exitCode: 1, stdout: '', stderr: 'Unhandled CLI command.' };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    return { exitCode: 1, stdout: '', stderr: message };
  }
}
