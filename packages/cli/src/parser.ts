import type { SlideTreeFieldName } from '@re-ppt-master/slidetree';

export type ScriptInputSource =
  | { readonly mode: 'inline'; readonly code: string }
  | { readonly mode: 'stdin' }
  | { readonly mode: 'file'; readonly scriptPath: string };

export type ParsedCliCommand =
  | {
      readonly command: 'inspect';
      readonly filePath: string;
      readonly pageIndices?: number[];
      readonly fields?: SlideTreeFieldName[];
      readonly json: boolean;
    }
  | {
      readonly command: 'exec';
      readonly filePath: string;
      readonly source: ScriptInputSource;
      /** Defaults to `false` (commits + auto readback verification in one step). */
      readonly dryRun: boolean;
      readonly json: boolean;
    }
  | {
      readonly command: 'doc';
      readonly queries: string[];
      readonly limit: number;
      readonly json: boolean;
    }
  | {
      readonly command: 'build';
      readonly outPath: string;
      readonly brandId?: string;
      readonly layoutId?: string;
      readonly deckId?: string;
      readonly source: ScriptInputSource;
      readonly json: boolean;
    }
  | {
      readonly command: 'fallback';
      readonly operation: string;
      readonly filePath?: string;
      readonly paramsJson?: string;
      readonly showSchema: boolean;
      readonly json: boolean;
    }
  | {
      readonly command: 'help';
    };

const VALID_FIELDS = new Set<SlideTreeFieldName>([
  'text',
  'bounds',
  'type',
  'role',
  'fill',
  'fontSize',
  'alt',
]);

export class CliParseError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'CliParseError';
  }
}

export function parseCliArgs(argv: readonly string[]): ParsedCliCommand {
  const sub = argv[0];
  if (!sub || sub === '--help' || sub === '-h' || sub === 'help') {
    return { command: 'help' };
  }

  if (sub === 'diff') {
    throw new CliParseError(
      'Standalone `diff` command is intentionally removed: `exec` commits and verifies readback in a single step (pass `--dry-run` only for high-risk previews).',
    );
  }

  const rest = argv.slice(1);
  let json = false;

  if (sub === 'inspect') {
    let filePath: string | undefined;
    let pageIndices: number[] | undefined;
    let fields: SlideTreeFieldName[] | undefined;

    for (let i = 0; i < rest.length; i += 1) {
      const arg = rest[i]!;
      if (arg === '--json') {
        json = true;
      } else if (arg === '--file' || arg === '--file-path') {
        filePath = rest[++i];
      } else if (arg === '--pages') {
        const raw = rest[++i] ?? '';
        pageIndices = raw
          .split(',')
          .map((s) => Number.parseInt(s.trim(), 10))
          .filter((n) => !Number.isNaN(n));
      } else if (arg === '--fields') {
        const raw = rest[++i] ?? '';
        fields = raw
          .split(',')
          .map((s) => s.trim() as SlideTreeFieldName)
          .filter((f) => VALID_FIELDS.has(f));
      } else if (!arg.startsWith('-') && !filePath) {
        filePath = arg;
      }
    }

    if (!filePath) {
      throw new CliParseError('`inspect` requires a target `.pptx` file path.');
    }

    return {
      command: 'inspect',
      filePath,
      ...(pageIndices && pageIndices.length > 0 ? { pageIndices } : {}),
      ...(fields && fields.length > 0 ? { fields } : {}),
      json,
    };
  }

  if (sub === 'exec') {
    let filePath: string | undefined;
    let dryRun = false;
    let source: ScriptInputSource | undefined;

    for (let i = 0; i < rest.length; i += 1) {
      const arg = rest[i]!;
      if (arg === '--json') {
        json = true;
      } else if (arg === '--dry-run') {
        dryRun = true;
      } else if (arg === '--file' || arg === '--file-path') {
        filePath = rest[++i];
      } else if (arg === '-e' || arg === '--eval') {
        const code = rest[++i];
        if (!code) {
          throw new CliParseError('`exec -e` requires a non-empty inline JS expression.');
        }
        source = { mode: 'inline', code };
      } else if (arg === '-') {
        source = { mode: 'stdin' };
      } else if (!arg.startsWith('-') && !source) {
        source = { mode: 'file', scriptPath: arg };
      }
    }

    if (!filePath) {
      throw new CliParseError('`exec` requires `--file <deck.pptx>`.');
    }
    if (!source) {
      throw new CliParseError('`exec` requires `-e "<js>"`, `-` (stdin), or `<script.js>`.');
    }

    return {
      command: 'exec',
      filePath,
      source,
      dryRun,
      json,
    };
  }

  if (sub === 'doc') {
    const queries: string[] = [];
    let limit = 3;
    let batchMode = false;

    for (let i = 0; i < rest.length; i += 1) {
      const arg = rest[i]!;
      if (arg === '--json') {
        json = true;
      } else if (arg === '--limit') {
        const parsed = Number.parseInt(rest[++i] ?? '3', 10);
        if (!Number.isNaN(parsed) && parsed >= 1) {
          limit = parsed;
        }
      } else if (arg === '--batch') {
        batchMode = true;
      } else if (!arg.startsWith('-')) {
        queries.push(arg);
      }
    }

    const normalizedQueries =
      batchMode || queries.length <= 1 ? queries : [queries.join(' ')];

    if (normalizedQueries.length === 0) {
      throw new CliParseError('`doc` requires at least one symbol or search query.');
    }

    return {
      command: 'doc',
      queries: normalizedQueries,
      limit,
      json,
    };
  }

  if (sub === 'build') {
    let outPath: string | undefined;
    let brandId: string | undefined;
    let layoutId: string | undefined;
    let deckId: string | undefined;
    let source: ScriptInputSource | undefined;

    for (let i = 0; i < rest.length; i += 1) {
      const arg = rest[i]!;
      if (arg === '--json') {
        json = true;
      } else if (arg === '--out' || arg === '-o') {
        outPath = rest[++i];
      } else if (arg === '--brand') {
        brandId = rest[++i];
      } else if (arg === '--layout') {
        layoutId = rest[++i];
      } else if (arg === '--deck') {
        deckId = rest[++i];
      } else if (arg === '-e' || arg === '--eval') {
        const code = rest[++i];
        if (!code) {
          throw new CliParseError('`build -e` requires a non-empty inline JS plan script.');
        }
        source = { mode: 'inline', code };
      } else if (arg === '-') {
        source = { mode: 'stdin' };
      } else if (!arg.startsWith('-') && !source) {
        source = { mode: 'file', scriptPath: arg };
      }
    }

    if (!outPath) {
      throw new CliParseError('`build` requires `--out <output.pptx>`.');
    }
    if (!source) {
      throw new CliParseError('`build` requires `-e "<js>"`, `-` (stdin), or `<plan.js>`.');
    }

    return {
      command: 'build',
      outPath,
      ...(brandId !== undefined ? { brandId } : {}),
      ...(layoutId !== undefined ? { layoutId } : {}),
      ...(deckId !== undefined ? { deckId } : {}),
      source,
      json,
    };
  }

  if (sub === 'fallback') {
    let operation: string | undefined;
    let filePath: string | undefined;
    let paramsJson: string | undefined;
    let showSchema = false;

    for (let i = 0; i < rest.length; i += 1) {
      const arg = rest[i]!;
      if (arg === '--json') {
        json = true;
      } else if (arg === '--schema') {
        showSchema = true;
      } else if (arg === '--file' || arg === '--file-path') {
        filePath = rest[++i];
      } else if (arg === '--params') {
        paramsJson = rest[++i];
      } else if (!arg.startsWith('-') && !operation) {
        operation = arg;
      }
    }

    if (!operation) {
      throw new CliParseError('`fallback` requires an `<operation>` name.');
    }

    return {
      command: 'fallback',
      operation,
      ...(filePath !== undefined ? { filePath } : {}),
      ...(paramsJson !== undefined ? { paramsJson } : {}),
      showSchema,
      json,
    };
  }

  throw new CliParseError(`Unknown command "${sub}". Run \`re-ppt --help\` for usage.`);
}
