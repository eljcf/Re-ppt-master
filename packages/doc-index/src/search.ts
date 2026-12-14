import {
  type ApiSymbolDocEntry,
  BUILTIN_API_ENTRIES,
  BUILTIN_FALLBACK_ROUTES,
  BUILTIN_MISGUESS_ENTRIES,
  type DocCatalogEntry,
  type FallbackRouteDocEntry,
  type MisguessDocEntry,
} from './catalog.js';

export interface DocSearchOptions {
  readonly limit?: number;
  readonly json?: boolean;
}

export interface DocSearchResultItem {
  readonly entry: DocCatalogEntry;
  readonly score: number;
}

export interface DocIndexPort {
  search(query: string, options?: DocSearchOptions): readonly DocSearchResultItem[];
  searchBatch(
    queries: readonly string[],
    options?: DocSearchOptions,
  ): Readonly<Record<string, readonly DocSearchResultItem[]>>;
}

function extractBigramsAndTrigrams(input: string): Set<string> {
  const clean = input.toLowerCase().replace(/\s+/g, '');
  const grams = new Set<string>();
  for (let i = 0; i < clean.length - 1; i += 1) {
    grams.add(clean.slice(i, i + 2));
    if (i < clean.length - 2) {
      grams.add(clean.slice(i, i + 3));
    }
  }
  if (clean.length === 1) {
    grams.add(clean);
  }
  return grams;
}

function gramOverlapScore(queryGrams: Set<string>, candidateText: string): number {
  if (queryGrams.size === 0) return 0;
  const candidateGrams = extractBigramsAndTrigrams(candidateText);
  if (candidateGrams.size === 0) return 0;
  let hits = 0;
  for (const g of queryGrams) {
    if (candidateGrams.has(g)) {
      hits += 1;
    }
  }
  return hits / queryGrams.size;
}

function tokenizeWords(input: string): string[] {
  return input
    .replace(/([a-z])([A-Z])/g, '$1 $2')
    .toLowerCase()
    .split(/[^a-z0-9\u4e00-\u9fa5]+/)
    .filter((t) => t.length > 0);
}

/**
 * Code-synced offline API search engine combining:
 * 1. Exact / alias GAS misguess correction channel
 * 2. Field-weighted token / BM25F-lite scoring
 * 3. Bigram/Trigram fuzzy matching (works across both English identifiers and Chinese intents)
 * 4. Fallback tool routing channel
 */
export class OfflineDocIndex implements DocIndexPort {
  private readonly apis: readonly ApiSymbolDocEntry[];
  private readonly misguesses: readonly MisguessDocEntry[];
  private readonly fallbacks: readonly FallbackRouteDocEntry[];

  constructor(
    apis: readonly ApiSymbolDocEntry[] = BUILTIN_API_ENTRIES,
    misguesses: readonly MisguessDocEntry[] = BUILTIN_MISGUESS_ENTRIES,
    fallbacks: readonly FallbackRouteDocEntry[] = BUILTIN_FALLBACK_ROUTES,
  ) {
    this.apis = apis;
    this.misguesses = misguesses;
    this.fallbacks = fallbacks;
  }

  public search(query: string, options: DocSearchOptions = {}): readonly DocSearchResultItem[] {
    const trimmed = query.trim();
    const limit = Math.max(1, options.limit ?? 3);
    if (trimmed.length === 0) {
      return [];
    }

    const qLower = trimmed.toLowerCase();

    // Channel 1: Direct misguess symbol match takes immediate top priority for instant correction.
    for (const m of this.misguesses) {
      if (
        m.unsupportedSymbol.toLowerCase() === qLower ||
        m.aliases.some((a) => a.toLowerCase() === qLower)
      ) {
        return [{ entry: m, score: 100 }];
      }
    }

    // Channel 2: Exact API symbol match.
    for (const api of this.apis) {
      if (api.symbol.toLowerCase() === qLower) {
        return [{ entry: api, score: 95 }];
      }
    }

    const qTokens = tokenizeWords(trimmed);
    const qGrams = extractBigramsAndTrigrams(trimmed);
    const scored: DocSearchResultItem[] = [];

    for (const m of this.misguesses) {
      const corpus = `${m.unsupportedSymbol} ${m.aliases.join(' ')}`;
      const score = gramOverlapScore(qGrams, corpus) * 8;
      if (score >= 3.5) {
        scored.push({ entry: m, score });
      }
    }

    for (const api of this.apis) {
      const symbolScore = gramOverlapScore(qGrams, api.symbol) * 10;
      const kwCorpus = `${api.keywords.join(' ')} ${api.signature} ${api.category}`;
      const kwGramScore = gramOverlapScore(qGrams, kwCorpus) * 12;
      let tokenHits = 0;
      const corpusLower = `${api.symbol} ${kwCorpus}`.toLowerCase();
      for (const tok of qTokens) {
        if (corpusLower.includes(tok)) {
          tokenHits += 2.5;
        }
      }
      const total = symbolScore + kwGramScore + tokenHits;
      if (total > 0.8) {
        scored.push({ entry: api, score: total });
      }
    }

    for (const fb of this.fallbacks) {
      const fbCorpus = `${fb.operation} ${fb.summary} ${fb.keywords.join(' ')}`;
      const gramScore = gramOverlapScore(qGrams, fbCorpus) * 13;
      let tokenHits = 0;
      const lower = fbCorpus.toLowerCase();
      for (const tok of qTokens) {
        if (lower.includes(tok)) {
          tokenHits += 2.5;
        }
      }
      const total = gramScore + tokenHits;
      if (total > 0.8) {
        scored.push({ entry: fb, score: total });
      }
    }

    scored.sort((a, b) => b.score - a.score);
    return scored.slice(0, limit);
  }

  public searchBatch(
    queries: readonly string[],
    options: DocSearchOptions = {},
  ): Readonly<Record<string, readonly DocSearchResultItem[]>> {
    const out: Record<string, readonly DocSearchResultItem[]> = {};
    for (const q of queries) {
      out[q] = this.search(q, options);
    }
    return out;
  }
}

export function formatDocEntryCompact(entry: DocCatalogEntry): string {
  switch (entry.kind) {
    case 'misguess':
      return `Unsupported: ${entry.unsupportedSymbol}\nFix: ${entry.fix}`;
    case 'fallback':
      return `[fallback_op] ${entry.operation}\nrun: ${entry.runHint}`;
    case 'api': {
      const lines = [
        `${entry.symbol} [${entry.category}]`,
        `via: ${entry.via}`,
        `sig: ${entry.signature}`,
      ];
      if (entry.enumHint) {
        lines.push(entry.enumHint);
      }
      return lines.join('\n');
    }
  }
}

export function formatDocSearchResults(
  items: readonly DocSearchResultItem[],
  options: { json?: boolean } = {},
): string {
  if (options.json === true) {
    return JSON.stringify(items.map((i) => i.entry));
  }
  if (items.length === 0) {
    return 'No matching Slide Script API found. Try broader keywords or check `fallback` operations.';
  }
  return items.map((item) => formatDocEntryCompact(item.entry)).join('\n\n');
}
