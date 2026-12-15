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

export type DocSearchHit = DocSearchResultItem;

export interface DocIndexPort {
  search(query: string, options?: DocSearchOptions): readonly DocSearchResultItem[];
  searchBatch(
    queries: readonly string[],
    options?: DocSearchOptions,
  ): Readonly<Record<string, readonly DocSearchResultItem[]>>;
}

const BM25_K1 = 1.2;
const BM25_B = 0.75;
const RRF_K = 60;

const FIELD_WEIGHTS = {
  symbol: 4.0,
  keywords: 3.0,
  signature: 2.0,
  summary: 1.8,
  pitfall: 1.2,
} as const;

type FieldName = keyof typeof FIELD_WEIGHTS;
const FIELD_NAMES: readonly FieldName[] = [
  'symbol',
  'keywords',
  'signature',
  'summary',
  'pitfall',
];

const RRF_CHANNEL_WEIGHTS = {
  symbol: 2.4,
  bm25f: 1.6,
  trigram: 1.2,
  fallback: 1.6,
} as const;

const ENGLISH_STEM_OVERRIDES: Readonly<Record<string, string>> = {
  alignment: 'align',
  alignments: 'align',
  aligned: 'align',
  aligning: 'align',
  aligns: 'align',
  replacement: 'replace',
  replacements: 'replace',
  replaced: 'replace',
  replacing: 'replace',
  replaces: 'replace',
  images: 'image',
  imaging: 'image',
  cropped: 'crop',
  cropping: 'crop',
  crops: 'crop',
  merged: 'merge',
  merging: 'merge',
  merges: 'merge',
  connection: 'connect',
  connections: 'connect',
  connector: 'connect',
  connectors: 'connect',
  connected: 'connect',
  connecting: 'connect',
  connects: 'connect',
  animation: 'animate',
  animations: 'animate',
  animated: 'animate',
  animating: 'animate',
  animates: 'animate',
  transitions: 'transition',
  transitioned: 'transition',
  centered: 'center',
  centering: 'center',
  centers: 'center',
  centre: 'center',
  centred: 'center',
  bullets: 'bullet',
  bulleted: 'bullet',
  numbered: 'number',
  numbering: 'number',
  styling: 'style',
  styled: 'style',
  styles: 'style',
  inserted: 'insert',
  inserting: 'insert',
  insertion: 'insert',
  inserts: 'insert',
  removed: 'remove',
  removing: 'remove',
  removal: 'remove',
  removes: 'remove',
  deleted: 'delete',
  deleting: 'delete',
  deletion: 'delete',
  deletes: 'delete',
  duplicated: 'duplicate',
  duplicating: 'duplicate',
  duplication: 'duplicate',
  duplicates: 'duplicate',
  rotated: 'rotate',
  rotating: 'rotate',
  rotation: 'rotate',
  rotates: 'rotate',
  colour: 'color',
  colours: 'color',
  colored: 'color',
  colors: 'color',
};

const ENGLISH_STOP_WORDS = new Set<string>([
  'the',
  'and',
  'for',
  'with',
  'into',
  'from',
  'this',
  'that',
  'are',
  'not',
]);

/**
 * Sorted longest-first so greedy scanning captures multi-character domain concepts accurately.
 */
const CHINESE_DOMAIN_VOCAB: readonly string[] = [
  '更新存量图表数据',
  '导出图片预览',
  '合并单元格',
  '演讲者备注',
  '垂直居中',
  '水平居中',
  '居中对齐',
  '项目符号',
  '编号列表',
  '原生图表',
  '数学公式',
  '平滑切换',
  '页面转场',
  '转场动画',
  '图表数据',
  '提取媒体',
  '圆角矩形',
  '预览图',
  '富文本',
  '连接线',
  '连接点',
  '柱状图',
  '折线图',
  '散点图',
  '瀑布图',
  '漏斗图',
  '文本框',
  '占位符',
  '背景色',
  '下划线',
  '可编辑',
  '单元格',
  '幻灯片',
  '饼图',
  '换图',
  '裁剪',
  '加粗',
  '斜体',
  '字号',
  '字体',
  '行距',
  '段落',
  '对齐',
  '垂直',
  '居中',
  '边框',
  '虚线',
  '箭头',
  '置顶',
  '置底',
  '透明',
  '隐藏',
  '备注',
  '复制',
  '删除',
  '移除',
  '插入',
  '新建',
  '替换',
  '修改',
  '更新',
  '局部',
  '原地',
  '合并',
  '表格',
  '图片',
  '形状',
  '线条',
  '图表',
  '公式',
  '动画',
  '转场',
  '切换',
  '导出',
  '提取',
  '媒体',
  '模板',
  '品牌',
  '版式',
];

const CHINESE_CONCEPT_BRIDGES: Readonly<Record<string, readonly string[]>> = {
  垂直居中: ['垂直', '居中', 'content', 'align', 'middle'],
  换图: ['替换', '图片', 'replace', 'image'],
  合并单元格: ['合并', '单元格', 'merge', 'cell'],
  合并: ['merge'],
  单元格: ['cell'],
  表格: ['table'],
  替换: ['replace'],
  图片: ['image'],
  裁剪: ['crop'],
  插入: ['insert'],
  删除: ['remove'],
  移除: ['remove'],
  复制: ['duplicate'],
  隐藏: ['skip', 'hidden'],
  项目符号: ['bullet', 'list'],
  富文本: ['range', 'style'],
  连接线: ['line', 'connect'],
  原生图表: ['native', 'chart'],
  柱状图: ['图表', 'chart', 'column'],
  折线图: ['图表', 'chart', 'line'],
  饼图: ['图表', 'chart', 'pie'],
  数学公式: ['公式', 'formula', 'latex'],
  公式: ['formula', 'latex'],
  字号: ['fontsize', 'font', 'size'],
  加粗: ['bold'],
  斜体: ['italic'],
  下划线: ['underline'],
  行距: ['spacing'],
  边框: ['border'],
  透明: ['transparent'],
  置顶: ['front'],
  置底: ['back'],
  备注: ['note', 'speaker'],
};

const CHINESE_VOCAB_BY_FIRST_CHAR: ReadonlyMap<string, readonly string[]> = (() => {
  const map = new Map<string, string[]>();
  for (const term of CHINESE_DOMAIN_VOCAB) {
    const first = term[0]!;
    const bucket = map.get(first);
    if (bucket) {
      bucket.push(term);
    } else {
      map.set(first, [term]);
    }
  }
  return map;
})();

const CHINESE_FILLER_BIGRAMS = new Set<string>([
  '怎么',
  '如何',
  '帮我',
  '一下',
  '请问',
  '可以',
]);

/**
 * Light English stemmer normalizing morphological variants (`alignment` <-> `align`,
 * `replaced` <-> `replace`, `images` <-> `image`).
 */
export function stemEnglishToken(rawWord: string): string {
  const word = rawWord.toLowerCase();
  if (word.length <= 2) {
    return word;
  }
  const override = ENGLISH_STEM_OVERRIDES[word];
  if (override) {
    return override;
  }
  if (word.length >= 5 && word.endsWith('ies') && word !== 'series') {
    return `${word.slice(0, -3)}y`;
  }
  if (word.length >= 6 && word.endsWith('ing')) {
    const base = word.slice(0, -3);
    if (base.length >= 3 && base[base.length - 1] === base[base.length - 2]) {
      return base.slice(0, -1);
    }
    return base;
  }
  if (word.length >= 5 && word.endsWith('ed') && !word.endsWith('eed')) {
    const base = word.slice(0, -2);
    if (base.length >= 3 && base[base.length - 1] === base[base.length - 2]) {
      return base.slice(0, -1);
    }
    return base;
  }
  if (
    word.length >= 4 &&
    word.endsWith('s') &&
    !word.endsWith('ss') &&
    !word.endsWith('us') &&
    !word.endsWith('is')
  ) {
    if (
      word.length >= 5 &&
      (word.endsWith('ches') ||
        word.endsWith('shes') ||
        word.endsWith('xes') ||
        word.endsWith('zes'))
    ) {
      return word.slice(0, -2);
    }
    return word.slice(0, -1);
  }
  return word;
}

/**
 * Bilingual tokenizer for BM25F:
 * - Splits English `camelCase` / `PascalCase` / `snake_case` / punctuation and applies light stemming.
 * - Matches Chinese domain vocabulary phrases, emits bilingual concept bridges, and extracts Chinese character 2-grams.
 */
export function tokenizeBilingual(input: string): string[] {
  if (!input) {
    return [];
  }
  const tokens: string[] = [];

  // 1. Extract English / ASCII identifier tokens.
  const camelExpanded = input
    .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
    .replace(/([A-Z]+)([A-Z][a-z])/g, '$1 $2')
    .toLowerCase();

  const asciiMatches = camelExpanded.match(/[a-z0-9]+/g);
  if (asciiMatches) {
    for (let i = 0; i < asciiMatches.length; i += 1) {
      const raw = asciiMatches[i]!;
      if (!ENGLISH_STOP_WORDS.has(raw)) {
        tokens.push(stemEnglishToken(raw));
      }
    }
  }

  // 2. Fast-skip CJK scanning when string is pure ASCII.
  if (!/[\u4e00-\u9fff]/.test(input)) {
    return tokens;
  }

  // Extract Chinese domain vocabulary + concept bridges + character 2-grams.
  const cjkSpans = input.match(/[\u4e00-\u9fff]+/g);
  if (cjkSpans) {
    for (const span of cjkSpans) {
      const matchedVocab = new Set<string>();
      for (let i = 0; i < span.length; i += 1) {
        const candidates = CHINESE_VOCAB_BY_FIRST_CHAR.get(span[i]!);
        if (candidates) {
          for (const term of candidates) {
            if (!matchedVocab.has(term) && span.startsWith(term, i)) {
              matchedVocab.add(term);
              tokens.push(term);
              const bridges = CHINESE_CONCEPT_BRIDGES[term];
              if (bridges) {
                for (const b of bridges) {
                  tokens.push(b);
                }
              }
            }
          }
        }
      }
      if (span.length === 1) {
        tokens.push(span);
      } else {
        for (let i = 0; i < span.length - 1; i += 1) {
          const bigram = span.slice(i, i + 2);
          if (!CHINESE_FILLER_BIGRAMS.has(bigram)) {
            tokens.push(bigram);
          }
        }
      }
    }
  }

  return tokens;
}

interface TrigramVector {
  readonly counts: ReadonlyMap<string, number>;
  readonly norm: number;
  readonly cleanText: string;
}

/**
 * Extracts boundary-padded (`^...$`) character 3-gram frequency map for identifier similarity.
 */
export function extractCharTrigrams(input: string): Map<string, number> {
  const clean = input.toLowerCase().replace(/[^a-z0-9._]+/g, '');
  const counts = new Map<string, number>();
  if (clean.length === 0) {
    return counts;
  }
  const padded = `^${clean}$`;
  if (padded.length < 3) {
    counts.set(padded, 1);
    return counts;
  }
  for (let i = 0; i <= padded.length - 3; i += 1) {
    const gram = padded.slice(i, i + 3);
    counts.set(gram, (counts.get(gram) ?? 0) + 1);
  }
  return counts;
}

function buildTrigramVector(input: string): TrigramVector {
  const cleanText = input.toLowerCase().replace(/[^a-z0-9._]+/g, '');
  const counts = extractCharTrigrams(cleanText);
  let sumSq = 0;
  for (const c of counts.values()) {
    sumSq += c * c;
  }
  return {
    counts,
    norm: sumSq > 0 ? Math.sqrt(sumSq) : 0,
    cleanText,
  };
}

function cosineBetweenVectors(a: TrigramVector, b: TrigramVector): number {
  if (a.norm === 0 || b.norm === 0) {
    return 0;
  }
  const [smaller, larger] = a.counts.size <= b.counts.size ? [a, b] : [b, a];
  let dot = 0;
  for (const [gram, countA] of smaller.counts.entries()) {
    const countB = larger.counts.get(gram);
    if (countB !== undefined) {
      dot += countA * countB;
    }
  }
  return dot / (a.norm * b.norm);
}

/**
 * Computes character 3-gram cosine similarity in `[0, 1]` between two identifier strings.
 */
export function trigramCosineSimilarity(a: string, b: string): number {
  return cosineBetweenVectors(buildTrigramVector(a), buildTrigramVector(b));
}

/**
 * Computes ordered subsequence match ratio for vowel-dropped abbreviations (e.g. `insrtTbl` -> `insertTable`).
 */
function orderedSubsequenceScore(queryClean: string, targetClean: string): number {
  if (queryClean.length < 4 || targetClean.length === 0 || queryClean.length > targetClean.length) {
    return 0;
  }
  let qi = 0;
  for (let ti = 0; ti < targetClean.length && qi < queryClean.length; ti += 1) {
    if (queryClean[qi] === targetClean[ti]) {
      qi += 1;
    }
  }
  const coverage = qi / queryClean.length;
  if (coverage < 0.85) {
    return 0;
  }
  const density = queryClean.length / targetClean.length;
  return coverage * (0.45 + 0.55 * density);
}

interface IndexedDocument {
  readonly docId: number;
  readonly entry: DocCatalogEntry;
  readonly primarySymbolLower: string;
  readonly classLower?: string;
  readonly methodLower?: string;
  readonly enumNamesLower: readonly string[];
  readonly exactAliasesLower: readonly string[];
  readonly trigramTargetStrings: readonly string[];
  trigramTargets?: readonly TrigramVector[];
}

interface Bm25Posting {
  readonly docId: number;
  readonly weight: number;
}

interface CompiledCorpusIndex {
  readonly docs: readonly IndexedDocument[];
  readonly fallbackDocs: readonly IndexedDocument[];
  readonly exactMisguessByAlias: ReadonlyMap<string, MisguessDocEntry>;
  readonly exactFallbackByAlias: ReadonlyMap<string, FallbackRouteDocEntry>;
  readonly exactApiBySymbol: ReadonlyMap<string, ApiSymbolDocEntry>;
  readonly exactApisByBareMethod: ReadonlyMap<string, readonly ApiSymbolDocEntry[]>;
  readonly bm25PostingsByTerm: ReadonlyMap<string, readonly Bm25Posting[]>;
}

function buildFieldTf(tokens: readonly string[]): {
  readonly tf: Map<string, number>;
  readonly length: number;
} {
  const tf = new Map<string, number>();
  for (const tok of tokens) {
    tf.set(tok, (tf.get(tok) ?? 0) + 1);
  }
  return { tf, length: tokens.length };
}

function extractEnumNamesFromHint(enumHint?: string): string[] {
  if (!enumHint) {
    return [];
  }
  const names: string[] = [];
  const match = /^([A-Za-z0-9_]+)\s*\((SlidesApp\.([A-Za-z0-9_]+))\)/.exec(enumHint);
  if (match?.[1]) names.push(match[1].toLowerCase());
  if (match?.[2]) names.push(match[2].toLowerCase());
  if (match?.[3]) names.push(match[3].toLowerCase());
  return names;
}

function getDocTrigramTargets(doc: IndexedDocument): readonly TrigramVector[] {
  if (!doc.trigramTargets) {
    doc.trigramTargets = doc.trigramTargetStrings.map((s) => buildTrigramVector(s));
  }
  return doc.trigramTargets;
}

function compileCorpusIndex(
  apis: readonly ApiSymbolDocEntry[],
  misguesses: readonly MisguessDocEntry[],
  fallbacks: readonly FallbackRouteDocEntry[],
): CompiledCorpusIndex {
  const docs: IndexedDocument[] = [];
  const tempFieldTfs: Array<Record<FieldName, ReadonlyMap<string, number>>> = [];
  const tempFieldLengths: Array<Record<FieldName, number>> = [];
  const fieldLengthSums: Record<FieldName, number> = {
    symbol: 0,
    keywords: 0,
    signature: 0,
    summary: 0,
    pitfall: 0,
  };
  const docFreq = new Map<string, number>();

  const registerDoc = (
    entry: DocCatalogEntry,
    primarySymbolLower: string,
    exactAliasesLower: readonly string[],
    trigramTargetStrings: readonly string[],
    rawFields: Record<FieldName, string>,
    classLower?: string,
    methodLower?: string,
    enumNamesLower: readonly string[] = [],
  ): void => {
    const docId = docs.length;
    const seenTermsInDoc = new Set<string>();

    const fieldTf = {} as Record<FieldName, ReadonlyMap<string, number>>;
    const fieldLengths = {} as Record<FieldName, number>;

    for (const f of FIELD_NAMES) {
      const rawText = rawFields[f];
      if (!rawText) {
        fieldTf[f] = new Map();
        fieldLengths[f] = 0;
        continue;
      }
      const tokens = tokenizeBilingual(rawText);
      const { tf, length } = buildFieldTf(tokens);
      fieldTf[f] = tf;
      fieldLengths[f] = length;
      fieldLengthSums[f] += length;
      for (const term of tf.keys()) {
        seenTermsInDoc.add(term);
      }
    }

    for (const term of seenTermsInDoc) {
      docFreq.set(term, (docFreq.get(term) ?? 0) + 1);
    }

    tempFieldTfs.push(fieldTf);
    tempFieldLengths.push(fieldLengths);

    docs.push({
      docId,
      entry,
      primarySymbolLower,
      ...(classLower !== undefined ? { classLower } : {}),
      ...(methodLower !== undefined ? { methodLower } : {}),
      enumNamesLower,
      exactAliasesLower,
      trigramTargetStrings: trigramTargetStrings.filter((s) => s.length > 0),
    });
  };

  for (const m of misguesses) {
    const dotIdx = m.unsupportedSymbol.lastIndexOf('.');
    const bareMethod = dotIdx >= 0 ? m.unsupportedSymbol.slice(dotIdx + 1) : m.unsupportedSymbol;
    registerDoc(
      m,
      m.unsupportedSymbol.toLowerCase(),
      m.aliases.map((a) => a.toLowerCase()),
      [m.unsupportedSymbol, bareMethod, ...m.aliases],
      {
        symbol: m.unsupportedSymbol,
        keywords: m.aliases.join(' '),
        signature: m.fix,
        summary: '',
        pitfall: '',
      },
    );
  }

  for (const api of apis) {
    const [cls, method] = api.symbol.split('.');
    const classLower = cls?.toLowerCase();
    const methodLower = method?.toLowerCase();
    const enumNamesLower = extractEnumNamesFromHint(api.enumHint);
    registerDoc(
      api,
      api.symbol.toLowerCase(),
      [`slidesapp.${api.symbol.toLowerCase()}`],
      method ? [api.symbol, method] : [api.symbol],
      {
        symbol: `${api.symbol} ${method ?? ''}`,
        keywords: api.keywords.join(' '),
        signature: `${api.signature} ${api.enumHint ?? ''}`,
        summary: `${api.summary ?? ''} ${api.category}`,
        pitfall: api.pitfall ?? '',
      },
      classLower,
      methodLower,
      enumNamesLower,
    );
  }

  for (const fb of fallbacks) {
    const aliases = fb.aliases ?? [];
    registerDoc(
      fb,
      fb.operation.toLowerCase(),
      aliases.map((a) => a.toLowerCase()),
      [fb.operation, ...aliases],
      {
        symbol: `${fb.operation} ${aliases.join(' ')}`,
        keywords: fb.keywords.join(' '),
        signature: fb.runHint,
        summary: fb.summary,
        pitfall: '',
      },
    );
  }

  const totalDocs = Math.max(1, docs.length);
  const avgFieldLengths = {} as Record<FieldName, number>;
  for (const f of FIELD_NAMES) {
    avgFieldLengths[f] = Math.max(1, fieldLengthSums[f] / totalDocs);
  }

  const idfByTerm = new Map<string, number>();
  for (const [term, df] of docFreq.entries()) {
    const idf = Math.log(1 + (totalDocs - df + 0.5) / (df + 0.5));
    idfByTerm.set(term, idf);
  }

  // Precompute inverted BM25F postings list so query-time scoring is O(postings)
  const bm25PostingsByTerm = new Map<string, Bm25Posting[]>();
  const exactMisguessByAlias = new Map<string, MisguessDocEntry>();
  const exactFallbackByAlias = new Map<string, FallbackRouteDocEntry>();
  const exactApiBySymbol = new Map<string, ApiSymbolDocEntry>();
  const exactApisByBareMethod = new Map<string, ApiSymbolDocEntry[]>();
  const fallbackDocs: IndexedDocument[] = [];

  for (const doc of docs) {
    if (doc.entry.kind === 'misguess') {
      if (!exactMisguessByAlias.has(doc.primarySymbolLower)) {
        exactMisguessByAlias.set(doc.primarySymbolLower, doc.entry);
      }
      for (const alias of doc.exactAliasesLower) {
        if (!exactMisguessByAlias.has(alias)) {
          exactMisguessByAlias.set(alias, doc.entry);
        }
      }
    } else if (doc.entry.kind === 'fallback') {
      fallbackDocs.push(doc);
      if (!exactFallbackByAlias.has(doc.primarySymbolLower)) {
        exactFallbackByAlias.set(doc.primarySymbolLower, doc.entry);
      }
      for (const alias of doc.exactAliasesLower) {
        if (!exactFallbackByAlias.has(alias)) {
          exactFallbackByAlias.set(alias, doc.entry);
        }
      }
    } else {
      if (!exactApiBySymbol.has(doc.primarySymbolLower)) {
        exactApiBySymbol.set(doc.primarySymbolLower, doc.entry);
      }
      for (const alias of doc.exactAliasesLower) {
        if (!exactApiBySymbol.has(alias)) {
          exactApiBySymbol.set(alias, doc.entry);
        }
      }
      if (doc.methodLower) {
        const list = exactApisByBareMethod.get(doc.methodLower);
        if (list) {
          list.push(doc.entry);
        } else {
          exactApisByBareMethod.set(doc.methodLower, [doc.entry]);
        }
      }
    }

    const docFieldTf = tempFieldTfs[doc.docId]!;
    const docFieldLen = tempFieldLengths[doc.docId]!;
    const docTerms = new Set<string>();
    for (const f of FIELD_NAMES) {
      for (const term of docFieldTf[f].keys()) {
        docTerms.add(term);
      }
    }

    for (const term of docTerms) {
      const idf = idfByTerm.get(term);
      if (idf === undefined || idf <= 0) continue;
      let weightedPseudoTf = 0;
      for (const f of FIELD_NAMES) {
        const tf = docFieldTf[f].get(term) ?? 0;
        if (tf === 0) continue;
        const dl = docFieldLen[f];
        const avgdl = avgFieldLengths[f];
        const normFactor = 1 - BM25_B + BM25_B * (dl / avgdl);
        weightedPseudoTf += FIELD_WEIGHTS[f] * (tf / normFactor);
      }
      if (weightedPseudoTf > 0) {
        const weight =
          idf * ((weightedPseudoTf * (BM25_K1 + 1)) / (weightedPseudoTf + BM25_K1));
        const list = bm25PostingsByTerm.get(term);
        if (list) {
          list.push({ docId: doc.docId, weight });
        } else {
          bm25PostingsByTerm.set(term, [{ docId: doc.docId, weight }]);
        }
      }
    }
  }

  return {
    docs,
    fallbackDocs,
    exactMisguessByAlias,
    exactFallbackByAlias,
    exactApiBySymbol,
    exactApisByBareMethod,
    bm25PostingsByTerm,
  };
}

let cachedDefaultCorpus: CompiledCorpusIndex | undefined;

function getDefaultCorpusIndex(): CompiledCorpusIndex {
  if (!cachedDefaultCorpus) {
    cachedDefaultCorpus = compileCorpusIndex(
      BUILTIN_API_ENTRIES,
      BUILTIN_MISGUESS_ENTRIES,
      BUILTIN_FALLBACK_ROUTES,
    );
  }
  return cachedDefaultCorpus;
}

function scoreFallbackRouter(queryLower: string, entry: FallbackRouteDocEntry): number {
  const op = entry.operation;
  let score = 0;

  if (queryLower.includes(op.toLowerCase())) {
    score += 20;
  }
  if (entry.aliases?.some((a) => queryLower.includes(a.toLowerCase()))) {
    score += 18;
  }

  if (op === 'update_page_transition') {
    if (queryLower.includes('morph')) score += 10;
    if (queryLower.includes('平滑切换')) score += 12;
    if (queryLower.includes('转场')) score += 10;
    if (queryLower.includes('页面切换') || queryLower.includes('幻灯片切换')) score += 8;
    if (queryLower.includes('slide transition') || queryLower.includes('page transition')) {
      score += 10;
    }
  } else if (op === 'update_chart_data') {
    const isCreationIntent =
      (queryLower.includes('插入') ||
        queryLower.includes('新建') ||
        queryLower.includes('创建') ||
        /\b(insert|add|create)\b/.test(queryLower)) &&
      !queryLower.includes('存量') &&
      !queryLower.includes('unsupported');

    if (!isCreationIntent) {
      if (queryLower.includes('unsupported(chart)')) score += 18;
      if (queryLower.includes('存量图表') || queryLower.includes('图表数据')) score += 12;
      const hasChartNoun =
        queryLower.includes('图表') ||
        queryLower.includes('chart') ||
        queryLower.includes('workbook') ||
        queryLower.includes('series');
      const hasUpdateVerb =
        queryLower.includes('更新') ||
        queryLower.includes('修改') ||
        queryLower.includes('热更新') ||
        /\b(update|edit|modify)\b/.test(queryLower);
      if (hasChartNoun && hasUpdateVerb) {
        score += 14;
      }
    }
  } else if (op === 'export_slide_previews') {
    if (queryLower.includes('导出图片预览') || queryLower.includes('预览图')) score += 14;
    if (
      (queryLower.includes('导出') ||
        queryLower.includes('渲染') ||
        /\b(export|render)\b/.test(queryLower)) &&
      (queryLower.includes('预览') ||
        queryLower.includes('图片') ||
        queryLower.includes('截图') ||
        /\b(png|pdf|preview|previews|thumbnail)\b/.test(queryLower))
    ) {
      score += 12;
    }
  } else if (op === 'extract_media') {
    if (queryLower.includes('提取媒体') || queryLower.includes('ppt/media')) score += 14;
    if (
      (queryLower.includes('提取') ||
        queryLower.includes('解包') ||
        queryLower.includes('内嵌') ||
        /\b(extract|dump)\b/.test(queryLower)) &&
      (queryLower.includes('媒体') ||
        queryLower.includes('图片') ||
        queryLower.includes('音视频') ||
        /\b(media|images|audio|video)\b/.test(queryLower))
    ) {
      score += 12;
    }
  } else if (op === 'update_smartart_text') {
    if (queryLower.includes('smartart') || queryLower.includes('unsupported(smartart)')) {
      score += 16;
    }
  }

  return score;
}

/**
 * Code-synced offline API search engine combining 4 recall channels + RRF fusion:
 * 1. Channel 1 · Exact Symbol & Misguess Short-Circuit (`Class.method`, `method`, misguess aliases)
 * 2. Channel 2 · Field-Weighted BM25F (`k1=1.2, b=0.75`, bilingual stemmer + Chinese domain vocab & 2-grams)
 * 3. Channel 3 · Character 3-gram Cosine Similarity (catches typos & prefix/consonant abbreviations)
 * 4. Channel 4 · Fallback Op Router (routes long-tail non-script operations to `fallback_op`)
 */
export class OfflineDocIndex implements DocIndexPort {
  private readonly apis: readonly ApiSymbolDocEntry[];
  private readonly misguesses: readonly MisguessDocEntry[];
  private readonly fallbacks: readonly FallbackRouteDocEntry[];
  private readonly useDefaultCorpus: boolean;
  private compiledCorpus: CompiledCorpusIndex | undefined;

  constructor(
    apis: readonly ApiSymbolDocEntry[] = BUILTIN_API_ENTRIES,
    misguesses: readonly MisguessDocEntry[] = BUILTIN_MISGUESS_ENTRIES,
    fallbacks: readonly FallbackRouteDocEntry[] = BUILTIN_FALLBACK_ROUTES,
  ) {
    this.apis = apis;
    this.misguesses = misguesses;
    this.fallbacks = fallbacks;
    this.useDefaultCorpus =
      apis === BUILTIN_API_ENTRIES &&
      misguesses === BUILTIN_MISGUESS_ENTRIES &&
      fallbacks === BUILTIN_FALLBACK_ROUTES;
  }

  private getCorpus(): CompiledCorpusIndex {
    if (!this.compiledCorpus) {
      this.compiledCorpus = this.useDefaultCorpus
        ? getDefaultCorpusIndex()
        : compileCorpusIndex(this.apis, this.misguesses, this.fallbacks);
    }
    return this.compiledCorpus;
  }

  public search(query: string, options: DocSearchOptions = {}): readonly DocSearchResultItem[] {
    const trimmed = query.trim();
    const limit = Math.max(1, options.limit ?? 3);
    if (trimmed.length === 0) {
      return [];
    }

    const qRawLower = trimmed.toLowerCase();
    const qNormLower = qRawLower.replace(/\([^)]*\)$/, '').trim();
    const corpus = this.getCorpus();
    const { docs, fallbackDocs, bm25PostingsByTerm } = corpus;

    // =========================================================================
    // Channel 1 Short-Circuits (O(1) Hash Lookups: Misguess -> Fallback -> Class.method -> bare method)
    // =========================================================================
    const misguessHit =
      corpus.exactMisguessByAlias.get(qRawLower) ??
      corpus.exactMisguessByAlias.get(qNormLower);
    if (misguessHit) {
      return [{ entry: misguessHit, score: 100 }];
    }

    const fallbackExactHit =
      corpus.exactFallbackByAlias.get(qRawLower) ??
      corpus.exactFallbackByAlias.get(qNormLower);
    if (fallbackExactHit) {
      return [{ entry: fallbackExactHit, score: 98 }];
    }

    const apiExactHit =
      corpus.exactApiBySymbol.get(qRawLower) ??
      corpus.exactApiBySymbol.get(qNormLower);
    if (apiExactHit) {
      return [{ entry: apiExactHit, score: 95 }];
    }

    if (/^[a-z][a-z0-9_]*$/i.test(qNormLower)) {
      const bareApis = corpus.exactApisByBareMethod.get(qNormLower);
      if (bareApis && bareApis.length > 0) {
        return bareApis.slice(0, limit).map((entry, idx) => ({
          entry,
          score: 92 - idx * 0.5,
        }));
      }
    }

    // =========================================================================
    // Multi-Channel Recall + Reciprocal Rank Fusion (RRF)
    // =========================================================================
    const symbolChannel: Array<{ docId: number; score: number }> = [];
    const bm25Channel: Array<{ docId: number; score: number }> = [];
    const trigramChannel: Array<{ docId: number; score: number }> = [];
    const fallbackChannel: Array<{ docId: number; score: number }> = [];

    // Channel 1 (non-short-circuit partial symbol / class / enum / fuzzy identifier recall)
    const qTokensRaw = qNormLower.split(/[^a-z0-9._]+/).filter((t) => t.length > 0);
    const isBareIdentifierQuery = /^[a-z][a-z0-9_]{2,}$/i.test(qNormLower);
    const bareQueryVec = isBareIdentifierQuery ? buildTrigramVector(qNormLower) : undefined;
    for (const doc of docs) {
      let symScore = 0;
      if (doc.enumNamesLower.includes(qNormLower)) {
        symScore = Math.max(symScore, 14);
      }
      if (doc.classLower && qTokensRaw.includes(doc.classLower)) {
        symScore = Math.max(symScore, doc.classLower === qNormLower ? 10 : 6);
      }
      if (qNormLower.length >= 3 && !/\s/.test(qNormLower)) {
        if (doc.primarySymbolLower.startsWith(qNormLower)) {
          symScore = Math.max(
            symScore,
            9 * (qNormLower.length / Math.max(1, doc.primarySymbolLower.length)),
          );
        } else if (doc.methodLower && doc.methodLower.startsWith(qNormLower)) {
          symScore = Math.max(
            symScore,
            9 * (qNormLower.length / Math.max(1, doc.methodLower.length)),
          );
        }
      }
      if (bareQueryVec && doc.methodLower) {
        const targets = getDocTrigramTargets(doc);
        if (targets[1]) {
          const methodVec = targets[1];
          const methodCos = cosineBetweenVectors(bareQueryVec, methodVec);
          const subseq = orderedSubsequenceScore(qNormLower, methodVec.cleanText);
          const fuzzyMethodSim = subseq > 0 ? 0.75 * methodCos + 0.25 * subseq : methodCos;
          if (fuzzyMethodSim >= 0.55) {
            const hierarchyBias = 1 - 0.0005 * doc.docId;
            symScore = Math.max(symScore, 8 * fuzzyMethodSim * hierarchyBias);
          }
        }
      }
      if (symScore > 0) {
        symbolChannel.push({ docId: doc.docId, score: symScore });
      }
    }

    // Channel 2 · Field-Weighted BM25F (k1 = 1.2, b = 0.75) via precomputed inverted postings
    const queryTerms = tokenizeBilingual(trimmed);
    if (queryTerms.length > 0) {
      const uniqueQueryTerms = new Map<string, number>();
      for (const t of queryTerms) {
        uniqueQueryTerms.set(t, (uniqueQueryTerms.get(t) ?? 0) + 1);
      }
      const bm25Accum = new Float64Array(docs.length);
      const touchedDocs: number[] = [];
      for (const [term, qFreq] of uniqueQueryTerms.entries()) {
        const postings = bm25PostingsByTerm.get(term);
        if (!postings) continue;
        const qMult = 1 + 0.1 * Math.min(3, qFreq - 1);
        for (let i = 0; i < postings.length; i += 1) {
          const p = postings[i]!;
          if (bm25Accum[p.docId] === 0) {
            touchedDocs.push(p.docId);
          }
          bm25Accum[p.docId]! += p.weight * qMult;
        }
      }
      for (let i = 0; i < touchedDocs.length; i += 1) {
        const docId = touchedDocs[i]!;
        const score = bm25Accum[docId]!;
        if (score > 0) {
          bm25Channel.push({ docId, score });
        }
      }
    }

    // Channel 3 · Character 3-gram Cosine Similarity (+ subsequence abbreviation tolerance)
    const asciiOnlyQuery = qNormLower.replace(/[^a-z0-9._]+/g, '');
    const isSingleAsciiIdentifier = /^[a-z0-9._]{3,}$/i.test(qNormLower);
    if (asciiOnlyQuery.length >= 3) {
      const queryVec = buildTrigramVector(asciiOnlyQuery);
      const queryMethodPart = asciiOnlyQuery.includes('.')
        ? asciiOnlyQuery.slice(asciiOnlyQuery.lastIndexOf('.') + 1)
        : asciiOnlyQuery;

      for (const doc of docs) {
        let bestSim = 0;
        const targets = getDocTrigramTargets(doc);
        for (const targetVec of targets) {
          const cos = cosineBetweenVectors(queryVec, targetVec);
          let combined = cos;
          if (isSingleAsciiIdentifier) {
            const subseq = Math.max(
              orderedSubsequenceScore(asciiOnlyQuery, targetVec.cleanText),
              orderedSubsequenceScore(queryMethodPart, targetVec.cleanText),
            );
            if (subseq > 0) {
              combined = 0.75 * cos + 0.25 * subseq;
            }
          }
          if (combined > bestSim) {
            bestSim = combined;
          }
        }
        if (bestSim >= 0.22) {
          trigramChannel.push({ docId: doc.docId, score: bestSim });
        }
      }
    }

    // Channel 4 · Fallback Op Router
    for (const doc of fallbackDocs) {
      const fbScore = scoreFallbackRouter(qRawLower, doc.entry as FallbackRouteDocEntry);
      if (fbScore > 0) {
        fallbackChannel.push({ docId: doc.docId, score: fbScore });
      }
    }

    // Sort each channel descending by its native score and fuse via RRF
    const rrfScores = new Map<number, number>();
    const rawBm25ByDoc = new Map<number, number>();
    const rawTrigramByDoc = new Map<number, number>();
    const rawFallbackByDoc = new Map<number, number>();

    const applyChannelRrf = (
      channelHits: Array<{ docId: number; score: number }>,
      alpha: number,
      rawStore?: Map<number, number>,
    ): void => {
      if (channelHits.length === 0) return;
      channelHits.sort((a, b) => b.score - a.score || a.docId - b.docId);
      for (let idx = 0; idx < channelHits.length; idx += 1) {
        const hit = channelHits[idx]!;
        const rank = idx + 1;
        rrfScores.set(
          hit.docId,
          (rrfScores.get(hit.docId) ?? 0) + alpha / (RRF_K + rank),
        );
        if (rawStore) {
          rawStore.set(hit.docId, hit.score);
        }
      }
    };

    applyChannelRrf(symbolChannel, RRF_CHANNEL_WEIGHTS.symbol);
    applyChannelRrf(bm25Channel, RRF_CHANNEL_WEIGHTS.bm25f, rawBm25ByDoc);
    applyChannelRrf(trigramChannel, RRF_CHANNEL_WEIGHTS.trigram, rawTrigramByDoc);
    applyChannelRrf(fallbackChannel, RRF_CHANNEL_WEIGHTS.fallback, rawFallbackByDoc);

    const fusedIds = Array.from(rrfScores.keys());
    fusedIds.sort((idA, idB) => {
      const rrfDiff = (rrfScores.get(idB) ?? 0) - (rrfScores.get(idA) ?? 0);
      if (Math.abs(rrfDiff) > 1e-9) return rrfDiff;

      const fbDiff = (rawFallbackByDoc.get(idB) ?? 0) - (rawFallbackByDoc.get(idA) ?? 0);
      if (Math.abs(fbDiff) > 1e-9) return fbDiff;

      const bm25Diff = (rawBm25ByDoc.get(idB) ?? 0) - (rawBm25ByDoc.get(idA) ?? 0);
      if (Math.abs(bm25Diff) > 1e-9) return bm25Diff;

      const triDiff = (rawTrigramByDoc.get(idB) ?? 0) - (rawTrigramByDoc.get(idA) ?? 0);
      if (Math.abs(triDiff) > 1e-9) return triDiff;

      return idA - idB;
    });

    return fusedIds.slice(0, limit).map((docId) => ({
      entry: docs[docId]!.entry,
      score: Number((rrfScores.get(docId) ?? 0).toFixed(6)),
    }));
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

/**
 * Formats a single catalog hit in strictly 2–5 lines of compact plain text (no box-drawing chars).
 */
export function formatDocEntryCompact(entry: DocCatalogEntry): string {
  switch (entry.kind) {
    case 'misguess':
      return `Unsupported: ${entry.unsupportedSymbol}\nFix: ${entry.fix}`;
    case 'fallback':
      return `[fallback_op] ${entry.operation}\ndesc: ${entry.summary}\nrun: ${entry.runHint}`;
    case 'api': {
      const lines = [
        `${entry.symbol} [${entry.category}]`,
        `via: ${entry.via}`,
        `sig: ${entry.signature}`,
      ];
      if (entry.enumHint) {
        lines.push(entry.enumHint);
      } else if (entry.summary) {
        lines.push(`desc: ${entry.summary}`);
      }
      if (entry.pitfall && lines.length < 5) {
        lines.push(`note: ${entry.pitfall}`);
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
