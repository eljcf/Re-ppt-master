import {
  escapeXmlAttr,
  escapeXmlText,
  fontPxToHundredthsPt,
  normalizeHex6,
  pxToEmu,
  type CompiledNativeObjectResult,
  type NativeIdAllocator,
} from '../types.js';

export const MATH_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const DML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';
export const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export interface FormulaOmmlStyle {
  readonly fontSizeHpt?: number;
  readonly fontSizePx?: number;
  readonly fontSizePt?: number;
  readonly colorHex?: string;
  readonly color?: string;
  readonly align?: 'left' | 'center' | 'right' | 'l' | 'ctr' | 'r';
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly language?: string;
  readonly typeface?: string;
}

interface MathRunStyle {
  readonly normal?: boolean;
  readonly script?: 'double-struck' | 'fraktur' | 'monospace' | 'roman' | 'sans-serif' | 'script';
  readonly mathStyle?: 'p' | 'b' | 'i' | 'bi';
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly colorHex?: string;
  readonly literal?: boolean;
}

type MathNode =
  | { readonly kind: 'seq'; readonly items: readonly MathNode[] }
  | { readonly kind: 'text'; readonly value: string; readonly style?: MathRunStyle }
  | { readonly kind: 'styled'; readonly style: MathRunStyle; readonly body: SequenceNode }
  | { readonly kind: 'frac'; readonly num: SequenceNode; readonly den: SequenceNode; readonly fracType: 'bar' | 'noBar' | 'skw' | 'lin' }
  | { readonly kind: 'rad'; readonly body: SequenceNode; readonly deg?: SequenceNode }
  | { readonly kind: 'script'; readonly base: MathNode; readonly sub?: SequenceNode; readonly sup?: SequenceNode }
  | { readonly kind: 'prescript'; readonly base: MathNode; readonly sub?: SequenceNode; readonly sup?: SequenceNode }
  | {
      readonly kind: 'nary';
      readonly symbol: string;
      readonly isIntegral: boolean;
      readonly limitMod?: 'limits' | 'nolimits';
      readonly sub?: SequenceNode;
      readonly sup?: SequenceNode;
      readonly body: SequenceNode;
    }
  | { readonly kind: 'limit'; readonly base: MathNode; readonly lower?: SequenceNode; readonly upper?: SequenceNode }
  | {
      readonly kind: 'delim';
      readonly begChr: string;
      readonly endChr: string;
      readonly sepChr?: string;
      readonly segments: readonly SequenceNode[];
    }
  | { readonly kind: 'matrix'; readonly rows: readonly (readonly SequenceNode[])[] }
  | { readonly kind: 'eqArr'; readonly rows: readonly SequenceNode[] }
  | { readonly kind: 'acc'; readonly chr: string; readonly body: SequenceNode }
  | { readonly kind: 'bar'; readonly pos: 'top' | 'bot'; readonly body: SequenceNode }
  | {
      readonly kind: 'groupChr';
      readonly chr: string;
      readonly pos: 'top' | 'bot';
      readonly vertJc: 'top' | 'bot';
      readonly body: SequenceNode;
    }
  | { readonly kind: 'borderBox'; readonly boxKind: 'boxed' | 'cancel' | 'bcancel' | 'xcancel'; readonly body: SequenceNode }
  | { readonly kind: 'phantom'; readonly phantomKind: 'phantom' | 'hphantom' | 'vphantom'; readonly body: SequenceNode };

type SequenceNode = Extract<MathNode, { readonly kind: 'seq' }>;

// ============================================================================
// Symbol, Greek, Operator, Accent & Function Tables
// ============================================================================

const GREEK_LETTERS: Readonly<Record<string, string>> = {
  // Lowercase
  alpha: '\u03B1',
  beta: '\u03B2',
  gamma: '\u03B3',
  delta: '\u03B4',
  epsilon: '\u03F5',
  varepsilon: '\u03B5',
  zeta: '\u03B6',
  eta: '\u03B7',
  theta: '\u03B8',
  vartheta: '\u03D1',
  iota: '\u03B9',
  kappa: '\u03BA',
  varkappa: '\u03F0',
  lambda: '\u03BB',
  mu: '\u03BC',
  nu: '\u03BD',
  xi: '\u03BE',
  omicron: '\u03BF',
  pi: '\u03C0',
  varpi: '\u03D6',
  rho: '\u03C1',
  varrho: '\u03F1',
  sigma: '\u03C3',
  varsigma: '\u03C2',
  tau: '\u03C4',
  upsilon: '\u03C5',
  phi: '\u03D5',
  varphi: '\u03C6',
  chi: '\u03C7',
  psi: '\u03C8',
  omega: '\u03C9',
  // Uppercase
  Alpha: '\u0391',
  Beta: '\u0392',
  Gamma: '\u0393',
  Delta: '\u0394',
  Epsilon: '\u0395',
  Zeta: '\u0396',
  Eta: '\u0397',
  Theta: '\u0398',
  Iota: '\u0399',
  Kappa: '\u039A',
  Lambda: '\u039B',
  Mu: '\u039C',
  Nu: '\u039D',
  Xi: '\u039E',
  Omicron: '\u039F',
  Pi: '\u03A0',
  Rho: '\u03A1',
  Sigma: '\u03A3',
  Tau: '\u03A4',
  Upsilon: '\u03A5',
  Phi: '\u03A6',
  Chi: '\u03A7',
  Psi: '\u03A8',
  Omega: '\u03A9',
  varGamma: '\u0393',
  varDelta: '\u0394',
  varTheta: '\u0398',
  varLambda: '\u039B',
  varXi: '\u039E',
  varPi: '\u03A0',
  varSigma: '\u03A3',
  varUpsilon: '\u03A5',
  varPhi: '\u03A6',
  varPsi: '\u03A8',
  varOmega: '\u03A9',
};

const MATH_SYMBOLS: Readonly<Record<string, string>> = {
  // Binary operators
  times: '\u00D7',
  cdot: '\u22C5',
  cdotp: '\u00B7',
  pm: '\u00B1',
  mp: '\u2213',
  div: '\u00F7',
  ast: '\u2217',
  star: '\u22C6',
  circ: '\u2218',
  bullet: '\u2022',
  oplus: '\u2295',
  ominus: '\u2296',
  otimes: '\u2297',
  oslash: '\u2298',
  odot: '\u2299',
  dagger: '\u2020',
  ddagger: '\u2021',
  cap: '\u2229',
  cup: '\u222A',
  sqcap: '\u2293',
  sqcup: '\u2294',
  vee: '\u2228',
  lor: '\u2228',
  wedge: '\u2227',
  land: '\u2227',
  setminus: '\u2216',
  wr: '\u2240',
  diamond: '\u22C4',
  triangle: '\u25B3',
  triangleleft: '\u25C3',
  triangleright: '\u25B9',
  amalg: '\u2A3F',
  uplus: '\u228E',
  // Relations
  le: '\u2264',
  leq: '\u2264',
  leqslant: '\u2A7D',
  ge: '\u2265',
  geq: '\u2265',
  geqslant: '\u2A7E',
  ne: '\u2260',
  neq: '\u2260',
  approx: '\u2248',
  equiv: '\u2261',
  sim: '\u223C',
  simeq: '\u2243',
  cong: '\u2245',
  propto: '\u221D',
  ll: '\u226A',
  gg: '\u226B',
  prec: '\u227A',
  succ: '\u227B',
  preceq: '\u2AAF',
  succeq: '\u2AB0',
  in: '\u2208',
  notin: '\u2209',
  ni: '\u220B',
  subset: '\u2282',
  supset: '\u2283',
  subseteq: '\u2286',
  supseteq: '\u2287',
  subsetneq: '\u228A',
  supsetneq: '\u228B',
  sqsubset: '\u228F',
  sqsupset: '\u2290',
  sqsubseteq: '\u2291',
  sqsupseteq: '\u2292',
  perp: '\u22A5',
  bot: '\u22A5',
  top: '\u22A4',
  parallel: '\u2225',
  mid: '\u2223',
  nmid: '\u2224',
  models: '\u22A8',
  vdash: '\u22A2',
  dashv: '\u22A3',
  asymp: '\u224D',
  doteq: '\u2250',
  triangleq: '\u225C',
  bowtie: '\u22C8',
  // Logic, sets & miscellaneous
  infty: '\u221E',
  partial: '\u2202',
  nabla: '\u2207',
  forall: '\u2200',
  exists: '\u2203',
  nexists: '\u2204',
  neg: '\u00AC',
  lnot: '\u00AC',
  emptyset: '\u2205',
  varnothing: '\u2205',
  aleph: '\u2135',
  hbar: '\u210F',
  ell: '\u2113',
  wp: '\u2118',
  Re: '\u211C',
  Im: '\u2111',
  angle: '\u2220',
  measuredangle: '\u2221',
  degree: '\u00B0',
  prime: '\u2032',
  surd: '\u221A',
  flat: '\u266D',
  natural: '\u266E',
  sharp: '\u266F',
  checkmark: '\u2713',
  therefore: '\u2234',
  because: '\u2235',
  // Arrows
  to: '\u2192',
  rightarrow: '\u2192',
  leftarrow: '\u2190',
  gets: '\u2190',
  leftrightarrow: '\u2194',
  Rightarrow: '\u21D2',
  Leftarrow: '\u21D0',
  Leftrightarrow: '\u21D4',
  iff: '\u21D4',
  implies: '\u27F9',
  impliedby: '\u27F8',
  longrightarrow: '\u27F6',
  longleftarrow: '\u27F5',
  longleftrightarrow: '\u27F7',
  Longrightarrow: '\u27F9',
  Longleftarrow: '\u27F8',
  Longleftrightarrow: '\u27FA',
  mapsto: '\u21A6',
  longmapsto: '\u27FC',
  uparrow: '\u2191',
  downarrow: '\u2193',
  updownarrow: '\u2195',
  Uparrow: '\u21D1',
  Downarrow: '\u21D3',
  Updownarrow: '\u21D5',
  nearrow: '\u2197',
  searrow: '\u2198',
  swarrow: '\u2199',
  nwarrow: '\u2196',
  hookrightarrow: '\u21AA',
  hookleftarrow: '\u21A9',
  rightleftharpoons: '\u21CC',
  leftharpoons: '\u21CB',
  rightharpoonup: '\u21C0',
  rightharpoondown: '\u21C1',
  // Dots
  ldots: '\u2026',
  dots: '\u2026',
  dotsc: '\u2026',
  dotsb: '\u22EF',
  cdots: '\u22EF',
  vdots: '\u22EE',
  ddots: '\u22F1',
  // Delimiters as standalone symbols
  langle: '\u27E8',
  rangle: '\u27E9',
  lfloor: '\u230A',
  rfloor: '\u230B',
  lceil: '\u2308',
  rceil: '\u2309',
  lbrace: '{',
  rbrace: '}',
  lbrack: '[',
  rbrack: ']',
  vert: '|',
  Vert: '\u2016',
  backslash: '\\',
  // Spacing
  quad: '\u2001',
  qquad: '\u2001\u2001',
  enspace: '\u2002',
  thinspace: '\u2009',
  medspace: '\u205F',
  thickspace: '\u2005',
  negthinspace: '',
  // Escaped punctuation
  '{': '{',
  '}': '}',
  '%': '%',
  $: '$',
  '&': '&',
  '#': '#',
  _: '_',
  '|': '\u2016',
  ',': '\u2009',
  ':': '\u205F',
  '>': '\u205F',
  ';': '\u2005',
  '!': '',
  ' ': ' ',
};

const NARY_OPERATORS: Readonly<Record<string, { readonly symbol: string; readonly isIntegral: boolean }>> = {
  sum: { symbol: '\u2211', isIntegral: false },
  prod: { symbol: '\u220F', isIntegral: false },
  coprod: { symbol: '\u2210', isIntegral: false },
  int: { symbol: '\u222B', isIntegral: true },
  iint: { symbol: '\u222C', isIntegral: true },
  iiint: { symbol: '\u222D', isIntegral: true },
  oint: { symbol: '\u222E', isIntegral: true },
  oiint: { symbol: '\u222F', isIntegral: true },
  bigcup: { symbol: '\u22C3', isIntegral: false },
  bigcap: { symbol: '\u22C2', isIntegral: false },
  bigoplus: { symbol: '\u2A01', isIntegral: false },
  bigotimes: { symbol: '\u2A02', isIntegral: false },
  bigvee: { symbol: '\u22C1', isIntegral: false },
  bigwedge: { symbol: '\u22C0', isIntegral: false },
  bigsqcup: { symbol: '\u2A06', isIntegral: false },
  biguplus: { symbol: '\u2A04', isIntegral: false },
};

const LIMIT_OPERATORS: Readonly<Record<string, string>> = {
  lim: 'lim',
  limsup: 'lim sup',
  liminf: 'lim inf',
  max: 'max',
  min: 'min',
  sup: 'sup',
  inf: 'inf',
  argmax: 'arg max',
  argmin: 'arg min',
  Pr: 'Pr',
  det: 'det',
  gcd: 'gcd',
};

const UPRIGHT_FUNCTIONS: Readonly<Record<string, string>> = {
  ...LIMIT_OPERATORS,
  sin: 'sin',
  cos: 'cos',
  tan: 'tan',
  cot: 'cot',
  sec: 'sec',
  csc: 'csc',
  arcsin: 'arcsin',
  arccos: 'arccos',
  arctan: 'arctan',
  sinh: 'sinh',
  cosh: 'cosh',
  tanh: 'tanh',
  coth: 'coth',
  log: 'log',
  ln: 'ln',
  lg: 'lg',
  exp: 'exp',
  arg: 'arg',
  dim: 'dim',
  ker: 'ker',
  hom: 'hom',
  deg: 'deg',
  softmax: 'softmax',
  sigmoid: 'sigmoid',
  relu: 'ReLU',
  ReLU: 'ReLU',
  GELU: 'GELU',
  LayerNorm: 'LayerNorm',
  Attention: 'Attention',
  mod: 'mod',
  bmod: 'mod',
  pmod: 'mod',
  sgn: 'sgn',
  tr: 'tr',
  rank: 'rank',
  diag: 'diag',
  Var: 'Var',
  Cov: 'Cov',
};

const ACCENT_CHARS: Readonly<Record<string, string>> = {
  hat: '\u0302',
  widehat: '\u0302',
  bar: '\u0304',
  vec: '\u20D7',
  tilde: '\u0303',
  widetilde: '\u0303',
  dot: '\u0307',
  ddot: '\u0308',
  dddot: '\u20DB',
  acute: '\u0301',
  grave: '\u0300',
  breve: '\u0306',
  check: '\u030C',
  mathring: '\u030A',
  overrightarrow: '\u20D7',
  overleftarrow: '\u20D6',
};

const MATRIX_DELIMITERS: Readonly<Record<string, { readonly beg: string; readonly end: string } | null>> = {
  matrix: null,
  smallmatrix: null,
  array: null,
  pmatrix: { beg: '(', end: ')' },
  bmatrix: { beg: '[', end: ']' },
  Bmatrix: { beg: '{', end: '}' },
  vmatrix: { beg: '|', end: '|' },
  Vmatrix: { beg: '\u2016', end: '\u2016' },
};

const EQ_ARRAY_ENVS = new Set([
  'align',
  'align*',
  'aligned',
  'gather',
  'gather*',
  'gathered',
  'split',
  'eqnarray',
  'eqnarray*',
  'multline',
  'multline*',
]);

const IGNORED_NOOP_COMMANDS = new Set([
  'displaystyle',
  'textstyle',
  'scriptstyle',
  'scriptscriptstyle',
  'allowbreak',
  'nonumber',
  'notag',
  'big',
  'Big',
  'bigg',
  'Bigg',
  'bigl',
  'bigr',
  'Bigl',
  'Bigr',
  'biggl',
  'biggr',
  'Biggl',
  'Biggr',
  'bigm',
  'Bigm',
  'biggm',
  'Biggm',
  'mathopen',
  'mathclose',
  'mathrel',
  'mathbin',
  'mathord',
  'mathop',
  'mathpunct',
]);

const NARY_STOP_COMMANDS = new Set([
  'le',
  'leq',
  'leqslant',
  'ge',
  'geq',
  'geqslant',
  'ne',
  'neq',
  'approx',
  'equiv',
  'sim',
  'simeq',
  'cong',
  'propto',
  'to',
  'rightarrow',
  'leftarrow',
  'Rightarrow',
  'Leftarrow',
  'Leftrightarrow',
  'iff',
  'implies',
  'right',
  'end',
  'middle',
  'over',
  'choose',
]);

// ============================================================================
// Preprocessor & Recursive-Descent LaTeX Parser
// ============================================================================

function stripOuterMathDelimiters(raw: string): string {
  let s = raw.trim();
  if (s.startsWith('$$') && s.endsWith('$$') && s.length >= 4) {
    s = s.slice(2, -2).trim();
  } else if (s.startsWith('\\[') && s.endsWith('\\]') && s.length >= 4) {
    s = s.slice(2, -2).trim();
  } else if (s.startsWith('\\(') && s.endsWith('\\)') && s.length >= 4) {
    s = s.slice(2, -2).trim();
  } else if (s.startsWith('$') && s.endsWith('$') && s.length >= 2 && !s.slice(1, -1).includes('$')) {
    s = s.slice(1, -1).trim();
  }
  // Strip unescaped % line comments
  s = s.replace(/(^|[^\\])%[^\n]*/g, '$1');
  return s;
}

function makeSeq(items: MathNode[]): SequenceNode {
  const flat: MathNode[] = [];
  for (const item of items) {
    if (item.kind === 'seq') {
      flat.push(...item.items);
    } else {
      flat.push(item);
    }
  }
  return { kind: 'seq', items: flat };
}

function asSequence(node: MathNode): SequenceNode {
  return node.kind === 'seq' ? node : { kind: 'seq', items: [node] };
}

class LatexParser {
  private readonly src: string;
  private readonly len: number;
  private pos = 0;
  private readonly display: boolean;

  constructor(source: string, display: boolean) {
    this.src = source;
    this.len = source.length;
    this.display = display;
  }

  public parse(): SequenceNode {
    const seq = this.parseSequence({});
    return seq;
  }

  private peek(): string {
    return this.pos < this.len ? this.src[this.pos]! : '';
  }

  private skipWhitespace(): void {
    while (this.pos < this.len && /\s/.test(this.src[this.pos]!)) {
      this.pos += 1;
    }
  }

  private peekCommandName(): string | null {
    if (this.pos >= this.len || this.src[this.pos] !== '\\') return null;
    if (this.pos + 1 >= this.len) return null;
    const next = this.src[this.pos + 1]!;
    if (/[A-Za-z]/.test(next)) {
      let end = this.pos + 2;
      while (end < this.len && /[A-Za-z]/.test(this.src[end]!)) {
        end += 1;
      }
      return this.src.slice(this.pos + 1, end);
    }
    return next;
  }

  private readCommandName(): string {
    // Assumes this.src[this.pos] === '\\'
    this.pos += 1;
    if (this.pos >= this.len) return '';
    const ch = this.src[this.pos]!;
    if (/[A-Za-z]/.test(ch)) {
      const start = this.pos;
      while (this.pos < this.len && /[A-Za-z]/.test(this.src[this.pos]!)) {
        this.pos += 1;
      }
      return this.src.slice(start, this.pos);
    }
    this.pos += 1;
    return ch;
  }

  private readRawBraceGroup(): string {
    this.skipWhitespace();
    if (this.peek() !== '{') {
      if (this.pos >= this.len) return '';
      if (this.peek() === '\\') {
        const start = this.pos;
        this.readCommandName();
        return this.src.slice(start, this.pos);
      }
      const ch = this.src[this.pos]!;
      this.pos += 1;
      return ch;
    }
    this.pos += 1; // skip '{'
    const start = this.pos;
    let depth = 1;
    while (this.pos < this.len && depth > 0) {
      const ch = this.src[this.pos]!;
      if (ch === '\\' && this.pos + 1 < this.len) {
        this.pos += 2;
        continue;
      }
      if (ch === '{') {
        depth += 1;
      } else if (ch === '}') {
        depth -= 1;
        if (depth === 0) {
          const content = this.src.slice(start, this.pos);
          this.pos += 1;
          return content;
        }
      }
      this.pos += 1;
    }
    return this.src.slice(start, this.pos);
  }

  private readRawBracketGroup(): string | null {
    this.skipWhitespace();
    if (this.peek() !== '[') return null;
    this.pos += 1;
    const start = this.pos;
    let depth = 1;
    let braceDepth = 0;
    while (this.pos < this.len && depth > 0) {
      const ch = this.src[this.pos]!;
      if (ch === '\\' && this.pos + 1 < this.len) {
        this.pos += 2;
        continue;
      }
      if (ch === '{') braceDepth += 1;
      else if (ch === '}' && braceDepth > 0) braceDepth -= 1;
      else if (ch === '[' && braceDepth === 0) depth += 1;
      else if (ch === ']' && braceDepth === 0) {
        depth -= 1;
        if (depth === 0) {
          const content = this.src.slice(start, this.pos);
          this.pos += 1;
          return content;
        }
      }
      this.pos += 1;
    }
    return this.src.slice(start, this.pos);
  }

  private readDelimiterToken(): string {
    this.skipWhitespace();
    if (this.pos >= this.len) return '';
    const ch = this.src[this.pos]!;
    if (ch === '.') {
      this.pos += 1;
      return '';
    }
    if (ch === '\\') {
      const cmd = this.readCommandName();
      if (cmd === '{' || cmd === 'lbrace') return '{';
      if (cmd === '}' || cmd === 'rbrace') return '}';
      if (cmd === '|' || cmd === 'Vert') return '\u2016';
      if (cmd === 'vert') return '|';
      if (cmd === 'langle') return '\u27E8';
      if (cmd === 'rangle') return '\u27E9';
      if (cmd === 'lfloor') return '\u230A';
      if (cmd === 'rfloor') return '\u230B';
      if (cmd === 'lceil') return '\u2308';
      if (cmd === 'rceil') return '\u2309';
      if (cmd === 'backslash') return '\\';
      return MATH_SYMBOLS[cmd] ?? cmd;
    }
    this.pos += 1;
    return ch;
  }

  private parseRequiredArg(): SequenceNode {
    this.skipWhitespace();
    if (this.pos >= this.len) return makeSeq([]);
    if (this.peek() === '{') {
      this.pos += 1;
      const inner = this.parseSequence({ stopAtBrace: true });
      if (this.peek() === '}') {
        this.pos += 1;
      }
      return inner;
    }
    const atom = this.parseAtom();
    return atom ? asSequence(atom) : makeSeq([]);
  }

  private parseOptionalBracketArg(): SequenceNode | null {
    const raw = this.readRawBracketGroup();
    if (raw === null) return null;
    return new LatexParser(raw, this.display).parse();
  }

  private parseSequence(opts: {
    readonly stopAtBrace?: boolean;
    readonly stopAtRight?: boolean;
    readonly stopAtMiddle?: boolean;
    readonly stopAtRowSep?: boolean;
    readonly stopAtAmpersand?: boolean;
    readonly stopAtEnvEnd?: string;
    readonly stopForNaryBody?: boolean;
  }): SequenceNode {
    const items: MathNode[] = [];
    let infixOp: 'over' | 'choose' | null = null;
    let infixLeft: MathNode[] | null = null;

    while (this.pos < this.len) {
      this.skipWhitespace();
      if (this.pos >= this.len) break;

      const ch = this.peek();

      if (ch === '}') {
        if (opts.stopAtBrace) break;
        // Stray closing brace — consume and ignore to prevent infinite loops
        this.pos += 1;
        continue;
      }

      if (opts.stopAtAmpersand && ch === '&') {
        break;
      }

      if (opts.stopForNaryBody) {
        if (
          ch === '=' ||
          ch === '<' ||
          ch === '>' ||
          ch === ',' ||
          ch === ';' ||
          ch === ')' ||
          ch === ']' ||
          ch === '&' ||
          (items.length > 0 && (ch === '+' || ch === '-'))
        ) {
          break;
        }
      }

      if (ch === '\\') {
        const peekCmd = this.peekCommandName();
        if (peekCmd === 'right' && opts.stopAtRight) break;
        if (peekCmd === 'middle' && opts.stopAtMiddle) break;
        if (peekCmd === '\\' && opts.stopAtRowSep) break;
        if (peekCmd === 'cr' && opts.stopAtRowSep) break;
        if (peekCmd === 'end' && opts.stopAtEnvEnd !== undefined) break;
        if (opts.stopForNaryBody && peekCmd !== null) {
          if (NARY_STOP_COMMANDS.has(peekCmd) || (items.length > 0 && peekCmd in NARY_OPERATORS)) {
            break;
          }
        }
        if ((peekCmd === 'over' || peekCmd === 'choose') && infixOp === null) {
          this.readCommandName();
          infixOp = peekCmd;
          infixLeft = [...items];
          items.length = 0;
          continue;
        }
        // Group-scoped color declaration: {\color{#hex} ...}
        if (peekCmd === 'color') {
          this.readCommandName();
          const rawColor = this.readRawBraceGroup();
          const colorHex = normalizeHex6(rawColor, '000000');
          this.skipWhitespace();
          if (this.peek() === '{') {
            const body = this.parseRequiredArg();
            items.push({ kind: 'styled', style: { colorHex }, body });
          } else {
            const rest = this.parseSequence(opts);
            items.push({ kind: 'styled', style: { colorHex }, body: rest });
            break;
          }
          continue;
        }
      }

      const node = this.parseTerm(opts);
      if (node !== null) {
        items.push(node);
      }
    }

    if (infixOp !== null && infixLeft !== null) {
      const frac: MathNode = {
        kind: 'frac',
        num: makeSeq(infixLeft),
        den: makeSeq(items),
        fracType: infixOp === 'choose' ? 'noBar' : 'bar',
      };
      if (infixOp === 'choose') {
        return makeSeq([{ kind: 'delim', begChr: '(', endChr: ')', segments: [asSequence(frac)] }]);
      }
      return makeSeq([frac]);
    }

    return makeSeq(items);
  }

  private parseTerm(opts: {
    readonly stopAtBrace?: boolean;
    readonly stopAtRight?: boolean;
    readonly stopAtMiddle?: boolean;
    readonly stopAtRowSep?: boolean;
    readonly stopAtAmpersand?: boolean;
    readonly stopAtEnvEnd?: string;
    readonly stopForNaryBody?: boolean;
  }): MathNode | null {
    this.skipWhitespace();
    if (this.pos >= this.len) return null;

    // Leading script without explicit base: e.g. `_{a}^{b}` or `^2`
    const ch = this.peek();
    if (ch === '_' || ch === '^') {
      const { sub, sup } = this.parseScripts();
      return { kind: 'script', base: makeSeq([]), sub, sup };
    }

    const base = this.parseAtom();
    if (base === null) return null;

    // Attach optional trailing primes, subscripts, and superscripts
    const { sub, sup, limitMod } = this.parseScriptsAndLimits();
    if (sub === undefined && sup === undefined) {
      return base;
    }

    // If base is a limit-style upright operator (`\lim`, `\max`, etc.)
    if (
      base.kind === 'text' &&
      base.style?.normal === true &&
      Object.values(LIMIT_OPERATORS).includes(base.value)
    ) {
      const useLimits =
        limitMod === 'limits' || (limitMod !== 'nolimits' && this.display);
      if (useLimits) {
        return { kind: 'limit', base, lower: sub, upper: sup };
      }
    }

    // If base is an overbrace/underbrace groupChr, put sub/sup under/over
    if (base.kind === 'groupChr') {
      return { kind: 'limit', base, lower: sub, upper: sup };
    }

    // Suppress unused opts warning while keeping signature uniform
    void opts;
    return { kind: 'script', base, sub, sup };
  }

  private parseScriptsAndLimits(): {
    sub?: SequenceNode;
    sup?: SequenceNode;
    limitMod?: 'limits' | 'nolimits';
  } {
    let sub: SequenceNode | undefined;
    let sup: SequenceNode | undefined;
    let limitMod: 'limits' | 'nolimits' | undefined;
    let primeCount = 0;

    while (this.pos < this.len) {
      this.skipWhitespace();
      const ch = this.peek();
      if (ch === '\'') {
        this.pos += 1;
        primeCount += 1;
        continue;
      }
      if (ch === '\\') {
        const peekCmd = this.peekCommandName();
        if (peekCmd === 'limits') {
          this.readCommandName();
          limitMod = 'limits';
          continue;
        }
        if (peekCmd === 'nolimits') {
          this.readCommandName();
          limitMod = 'nolimits';
          continue;
        }
        break;
      }
      if (ch === '_') {
        this.pos += 1;
        const parsedSub = this.parseRequiredArg();
        sub = sub ? makeSeq([sub, parsedSub]) : parsedSub;
        continue;
      }
      if (ch === '^') {
        this.pos += 1;
        const parsedSup = this.parseRequiredArg();
        sup = sup ? makeSeq([sup, parsedSup]) : parsedSup;
        continue;
      }
      break;
    }

    if (primeCount > 0) {
      const primeGlyph =
        primeCount === 1
          ? '\u2032'
          : primeCount === 2
            ? '\u2033'
            : primeCount === 3
              ? '\u2034'
              : '\u2032'.repeat(primeCount);
      const primeNode: MathNode = { kind: 'text', value: primeGlyph };
      sup = sup ? makeSeq([primeNode, sup]) : makeSeq([primeNode]);
    }

    return { sub, sup, limitMod };
  }

  private parseScripts(): { sub?: SequenceNode; sup?: SequenceNode } {
    const { sub, sup } = this.parseScriptsAndLimits();
    return { sub, sup };
  }

  private parseAtom(): MathNode | null {
    this.skipWhitespace();
    if (this.pos >= this.len) return null;

    const ch = this.peek();

    if (ch === '{') {
      this.pos += 1;
      const inner = this.parseSequence({ stopAtBrace: true });
      if (this.peek() === '}') {
        this.pos += 1;
      }
      return inner;
    }

    if (ch === '~') {
      this.pos += 1;
      return { kind: 'text', value: '\u00A0' };
    }

    if (ch === '&') {
      this.pos += 1;
      return { kind: 'text', value: '&' };
    }

    if (ch === '\\') {
      return this.parseCommand();
    }

    // Group contiguous digits (including decimal point) into a single upright number run
    if (/[0-9]/.test(ch)) {
      const start = this.pos;
      while (this.pos < this.len && /[0-9]/.test(this.src[this.pos]!)) {
        this.pos += 1;
      }
      if (
        this.pos + 1 < this.len &&
        this.src[this.pos] === '.' &&
        /[0-9]/.test(this.src[this.pos + 1]!)
      ) {
        this.pos += 1;
        while (this.pos < this.len && /[0-9]/.test(this.src[this.pos]!)) {
          this.pos += 1;
        }
      }
      return { kind: 'text', value: this.src.slice(start, this.pos) };
    }

    // Single character (variable letter, operator, punctuation)
    this.pos += 1;
    const mapped = ch === '-' ? '\u2212' : ch;
    return { kind: 'text', value: mapped };
  }

  private parseCommand(): MathNode | null {
    const cmd = this.readCommandName();
    if (!cmd) return null;

    if (IGNORED_NOOP_COMMANDS.has(cmd)) {
      return null;
    }

    // Fractions
    if (cmd === 'frac' || cmd === 'dfrac' || cmd === 'tfrac' || cmd === 'cfrac') {
      const num = this.parseRequiredArg();
      const den = this.parseRequiredArg();
      return { kind: 'frac', num, den, fracType: 'bar' };
    }
    if (cmd === 'binom' || cmd === 'dbinom' || cmd === 'tbinom') {
      const num = this.parseRequiredArg();
      const den = this.parseRequiredArg();
      const frac: MathNode = { kind: 'frac', num, den, fracType: 'noBar' };
      return { kind: 'delim', begChr: '(', endChr: ')', segments: [asSequence(frac)] };
    }

    // Radicals
    if (cmd === 'sqrt') {
      const deg = this.parseOptionalBracketArg() ?? undefined;
      const body = this.parseRequiredArg();
      return { kind: 'rad', body, deg };
    }

    // Prescripts: \prescript{sup}{sub}{base}
    if (cmd === 'prescript') {
      const sup = this.parseRequiredArg();
      const sub = this.parseRequiredArg();
      const base = this.parseRequiredArg();
      return { kind: 'prescript', base, sub, sup };
    }

    // N-ary operators (\sum, \prod, \int, etc.)
    if (cmd in NARY_OPERATORS) {
      const info = NARY_OPERATORS[cmd]!;
      const { sub, sup, limitMod } = this.parseScriptsAndLimits();
      const body = this.parseSequence({
        stopAtBrace: true,
        stopAtRight: true,
        stopAtMiddle: true,
        stopAtRowSep: true,
        stopAtAmpersand: true,
        stopAtEnvEnd: '',
        stopForNaryBody: true,
      });
      return {
        kind: 'nary',
        symbol: info.symbol,
        isIntegral: info.isIntegral,
        limitMod,
        sub,
        sup,
        body,
      };
    }

    // Delimiters: \left ... \right
    if (cmd === 'left') {
      const begChr = this.readDelimiterToken();
      const segments: SequenceNode[] = [];
      let sepChr: string | undefined;
      while (this.pos < this.len) {
        const seg = this.parseSequence({ stopAtRight: true, stopAtMiddle: true });
        segments.push(seg);
        this.skipWhitespace();
        const nextCmd = this.peekCommandName();
        if (nextCmd === 'middle') {
          this.readCommandName();
          sepChr = this.readDelimiterToken();
          continue;
        }
        if (nextCmd === 'right') {
          this.readCommandName();
          const endChr = this.readDelimiterToken();
          return { kind: 'delim', begChr, endChr, sepChr, segments };
        }
        break;
      }
      return { kind: 'delim', begChr, endChr: '', sepChr, segments };
    }

    // Environments: \begin{...} ... \end{...}
    if (cmd === 'begin') {
      const envName = this.readRawBraceGroup().trim();
      return this.parseEnvironment(envName);
    }

    // Accents
    if (cmd in ACCENT_CHARS) {
      const body = this.parseRequiredArg();
      return { kind: 'acc', chr: ACCENT_CHARS[cmd]!, body };
    }

    // Bars
    if (cmd === 'overline') {
      return { kind: 'bar', pos: 'top', body: this.parseRequiredArg() };
    }
    if (cmd === 'underline') {
      return { kind: 'bar', pos: 'bot', body: this.parseRequiredArg() };
    }

    // Overbrace / Underbrace
    if (cmd === 'overbrace') {
      return {
        kind: 'groupChr',
        chr: '\u23DE',
        pos: 'top',
        vertJc: 'bot',
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'underbrace') {
      return {
        kind: 'groupChr',
        chr: '\u23DF',
        pos: 'bot',
        vertJc: 'top',
        body: this.parseRequiredArg(),
      };
    }

    // Overset / Underset / Stackrel
    if (cmd === 'overset' || cmd === 'stackrel') {
      const upper = this.parseRequiredArg();
      const base = this.parseRequiredArg();
      return { kind: 'limit', base, upper };
    }
    if (cmd === 'underset') {
      const lower = this.parseRequiredArg();
      const base = this.parseRequiredArg();
      return { kind: 'limit', base, lower };
    }

    // Border boxes & cancellations
    if (cmd === 'boxed' || cmd === 'fbox' || cmd === 'framebox') {
      return { kind: 'borderBox', boxKind: 'boxed', body: this.parseRequiredArg() };
    }
    if (cmd === 'cancel' || cmd === 'bcancel' || cmd === 'xcancel') {
      return { kind: 'borderBox', boxKind: cmd, body: this.parseRequiredArg() };
    }

    // Phantoms
    if (cmd === 'phantom' || cmd === 'hphantom' || cmd === 'vphantom') {
      return { kind: 'phantom', phantomKind: cmd, body: this.parseRequiredArg() };
    }

    // mhchem chemistry: \ce{...}
    if (cmd === 'ce') {
      const rawChem = this.readRawBraceGroup();
      return parseMhchem(rawChem, this.display);
    }

    // Text & operatorname commands
    if (cmd === 'text' || cmd === 'textrm' || cmd === 'mbox' || cmd === 'textnormal') {
      const rawText = this.readRawBraceGroup();
      return { kind: 'text', value: unescapeLatexText(rawText), style: { normal: true } };
    }
    if (cmd === 'textbf') {
      const rawText = this.readRawBraceGroup();
      return {
        kind: 'text',
        value: unescapeLatexText(rawText),
        style: { normal: true, mathStyle: 'b', bold: true },
      };
    }
    if (cmd === 'textit') {
      const rawText = this.readRawBraceGroup();
      return {
        kind: 'text',
        value: unescapeLatexText(rawText),
        style: { mathStyle: 'i', italic: true },
      };
    }
    if (cmd === 'operatorname') {
      let isLimitStyle = false;
      if (this.peek() === '*') {
        this.pos += 1;
        isLimitStyle = true;
      }
      const rawOp = unescapeLatexText(this.readRawBraceGroup()).trim();
      const baseNode: MathNode = { kind: 'text', value: rawOp, style: { normal: true } };
      if (isLimitStyle) {
        const { sub, sup, limitMod } = this.parseScriptsAndLimits();
        if (sub || sup) {
          const useLimits = limitMod === 'limits' || (limitMod !== 'nolimits' && this.display);
          return useLimits
            ? { kind: 'limit', base: baseNode, lower: sub, upper: sup }
            : { kind: 'script', base: baseNode, sub, sup };
        }
      }
      return baseNode;
    }

    // Font & color commands
    if (cmd === 'mathrm') {
      return { kind: 'styled', style: { normal: true, mathStyle: 'p' }, body: this.parseRequiredArg() };
    }
    if (cmd === 'mathbf' || cmd === 'boldsymbol' || cmd === 'bm') {
      const isBoldItalic = cmd === 'boldsymbol' || cmd === 'bm';
      return {
        kind: 'styled',
        style: {
          mathStyle: isBoldItalic ? 'bi' : 'b',
          bold: true,
          ...(isBoldItalic ? { italic: true } : { italic: false }),
        },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathit') {
      return {
        kind: 'styled',
        style: { mathStyle: 'i', italic: true },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathbb') {
      return {
        kind: 'styled',
        style: { script: 'double-struck', mathStyle: 'p' },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathcal' || cmd === 'mathscr') {
      return {
        kind: 'styled',
        style: { script: 'script', mathStyle: 'p' },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathfrak') {
      return {
        kind: 'styled',
        style: { script: 'fraktur', mathStyle: 'p' },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathsf') {
      return {
        kind: 'styled',
        style: { script: 'sans-serif', mathStyle: 'p' },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'mathtt') {
      return {
        kind: 'styled',
        style: { script: 'monospace', mathStyle: 'p' },
        body: this.parseRequiredArg(),
      };
    }
    if (cmd === 'textcolor' || cmd === 'color') {
      const rawColor = this.readRawBraceGroup();
      const colorHex = normalizeHex6(rawColor, '000000');
      const body = this.parseRequiredArg();
      return { kind: 'styled', style: { colorHex }, body };
    }

    // Standard upright functions (\sin, \cos, \lim, \softmax, etc.)
    if (cmd in UPRIGHT_FUNCTIONS) {
      return { kind: 'text', value: UPRIGHT_FUNCTIONS[cmd]!, style: { normal: true } };
    }

    // Greek letters
    if (cmd in GREEK_LETTERS) {
      return { kind: 'text', value: GREEK_LETTERS[cmd]! };
    }

    // Math symbols & operators
    if (cmd in MATH_SYMBOLS) {
      const val = MATH_SYMBOLS[cmd]!;
      return val ? { kind: 'text', value: val } : null;
    }

    // Line break inside math (when outside matrix/eqArr)
    if (cmd === '\\' || cmd === 'cr') {
      this.readRawBracketGroup(); // consume optional \\[4pt]
      return null;
    }

    // Unknown command fallback: render command name upright so nothing silently disappears
    return { kind: 'text', value: cmd, style: { normal: true } };
  }

  private parseEnvironment(envName: string): MathNode {
    if (envName === 'array') {
      // Consume column specification e.g. {ccc}
      this.skipWhitespace();
      if (this.peek() === '{') {
        this.readRawBraceGroup();
      }
    }

    if (envName in MATRIX_DELIMITERS) {
      const rows = this.parseGridRows(envName);
      const maxCols = Math.max(1, ...rows.map((r) => r.length));
      const normalizedRows = rows.map((row) => {
        const padded = [...row];
        while (padded.length < maxCols) {
          padded.push(makeSeq([]));
        }
        return padded;
      });
      const matrixNode: MathNode = { kind: 'matrix', rows: normalizedRows };
      const delim = MATRIX_DELIMITERS[envName];
      if (delim) {
        return {
          kind: 'delim',
          begChr: delim.beg,
          endChr: delim.end,
          segments: [asSequence(matrixNode)],
        };
      }
      return matrixNode;
    }

    if (envName === 'cases' || envName === 'dcases' || envName === 'rcases') {
      const gridRows = this.parseGridRows(envName);
      const eqRows = gridRows.map((cells) => {
        const merged: MathNode[] = [];
        cells.forEach((cell, idx) => {
          if (idx > 0) {
            merged.push({ kind: 'text', value: '\u2001' });
          }
          merged.push(cell);
        });
        return makeSeq(merged);
      });
      const eqArr: MathNode = { kind: 'eqArr', rows: eqRows };
      return {
        kind: 'delim',
        begChr: envName === 'rcases' ? '' : '{',
        endChr: envName === 'rcases' ? '}' : '',
        segments: [asSequence(eqArr)],
      };
    }

    if (EQ_ARRAY_ENVS.has(envName)) {
      const gridRows = this.parseGridRows(envName);
      const eqRows = gridRows.map((cells) => {
        const merged: MathNode[] = [];
        cells.forEach((cell, idx) => {
          if (idx > 0) {
            merged.push({ kind: 'text', value: '&' });
          }
          merged.push(cell);
        });
        return makeSeq(merged);
      });
      return { kind: 'eqArr', rows: eqRows };
    }

    // Generic fallback environment: parse inner body until \end{envName}
    const body = this.parseSequence({ stopAtEnvEnd: envName });
    this.consumeEndEnv();
    return body;
  }

  private parseGridRows(envName: string): SequenceNode[][] {
    const rows: SequenceNode[][] = [];
    let currentRow: SequenceNode[] = [];

    while (this.pos < this.len) {
      const cell = this.parseSequence({
        stopAtAmpersand: true,
        stopAtRowSep: true,
        stopAtEnvEnd: envName,
      });
      currentRow.push(cell);
      this.skipWhitespace();

      if (this.peek() === '&') {
        this.pos += 1;
        continue;
      }

      if (this.peek() === '\\') {
        const nextCmd = this.peekCommandName();
        if (nextCmd === '\\' || nextCmd === 'cr') {
          this.readCommandName();
          this.readRawBracketGroup(); // optional spacing e.g. \\[6pt]
          rows.push(currentRow);
          currentRow = [];
          continue;
        }
        if (nextCmd === 'end') {
          this.consumeEndEnv();
          break;
        }
      }
      break;
    }

    const hasContent = currentRow.some((cell) => cell.items.length > 0);
    if (hasContent || rows.length === 0) {
      rows.push(currentRow);
    }
    return rows;
  }

  private consumeEndEnv(): void {
    this.skipWhitespace();
    if (this.peekCommandName() === 'end') {
      this.readCommandName();
      this.readRawBraceGroup();
    }
  }
}

function unescapeLatexText(raw: string): string {
  return raw
    .replace(/\\([%$&#_{}])/g, '$1')
    .replace(/\\,/g, '\u2009')
    .replace(/\\;/g, '\u2005')
    .replace(/\\quad\b/g, '\u2001')
    .replace(/~/g, '\u00A0');
}

// ============================================================================
// mhchem (\ce{...}) Parser
// ============================================================================

function parseMhchem(raw: string, display: boolean): SequenceNode {
  const s = raw.trim();
  const len = s.length;
  let pos = 0;
  const items: MathNode[] = [];
  let atTermStart = true;

  const upright = (value: string): MathNode => ({
    kind: 'text',
    value,
    style: { normal: true },
  });

  const attachScriptToLast = (sub?: SequenceNode, sup?: SequenceNode): void => {
    const prev = items.pop();
    if (!prev) {
      items.push({ kind: 'script', base: makeSeq([]), sub, sup });
      return;
    }
    if (prev.kind === 'script') {
      items.push({
        kind: 'script',
        base: prev.base,
        sub: sub ?? prev.sub,
        sup: sup ?? prev.sup,
      });
      return;
    }
    items.push({ kind: 'script', base: prev, sub, sup });
  };

  const readBraced = (): string => {
    pos += 1; // skip '{'
    const start = pos;
    let depth = 1;
    while (pos < len && depth > 0) {
      if (s[pos] === '\\' && pos + 1 < len) {
        pos += 2;
        continue;
      }
      if (s[pos] === '{') depth += 1;
      else if (s[pos] === '}') {
        depth -= 1;
        if (depth === 0) {
          const out = s.slice(start, pos);
          pos += 1;
          return out;
        }
      }
      pos += 1;
    }
    return s.slice(start, pos);
  };

  const readBracketed = (): string | null => {
    if (pos >= len || s[pos] !== '[') return null;
    pos += 1;
    const start = pos;
    let depth = 1;
    while (pos < len && depth > 0) {
      if (s[pos] === '[') depth += 1;
      else if (s[pos] === ']') {
        depth -= 1;
        if (depth === 0) {
          const out = s.slice(start, pos);
          pos += 1;
          return out;
        }
      }
      pos += 1;
    }
    return s.slice(start, pos);
  };

  while (pos < len) {
    const ch = s[pos]!;

    // Whitespace
    if (/\s/.test(ch)) {
      while (pos < len && /\s/.test(s[pos]!)) pos += 1;
      if (pos < len) {
        // Standalone precipitate/gas markers ` v` / ` ^`
        if ((s[pos] === 'v' || s[pos] === '^') && (pos + 1 >= len || /\s/.test(s[pos + 1]!))) {
          items.push(upright(s[pos] === 'v' ? ' \u2193' : ' \u2191'));
          pos += 1;
          atTermStart = true;
          continue;
        }
      }
      items.push(upright(' '));
      atTermStart = true;
      continue;
    }

    // Reaction arrows: <=>, <==>, <->, ->, <-, =>
    const arrowMatch = /^(<==>|<=>>|<<=>|<=>|<->|->|<-|=>)/.exec(s.slice(pos));
    if (arrowMatch) {
      const tok = arrowMatch[1]!;
      pos += tok.length;
      const arrowChar =
        tok === '<=>' || tok === '<==>' || tok === '<=>>' || tok === '<<=>'
          ? '\u21CC'
          : tok === '<->'
            ? '\u2194'
            : tok === '<-'
              ? '\u2190'
              : tok === '=>'
                ? '\u21D2'
                : '\u2192';
      let arrowNode: MathNode = upright(arrowChar);
      const aboveRaw = readBracketed();
      const belowRaw = aboveRaw !== null ? readBracketed() : null;
      if (aboveRaw !== null || belowRaw !== null) {
        arrowNode = {
          kind: 'limit',
          base: arrowNode,
          upper: aboveRaw ? new LatexParser(aboveRaw, display).parse() : undefined,
          lower: belowRaw ? new LatexParser(belowRaw, display).parse() : undefined,
        };
      }
      items.push(arrowNode);
      atTermStart = true;
      continue;
    }

    // Explicit superscript / charge: ^2+, ^-, ^{2-}, ^{235}
    if (ch === '^') {
      pos += 1;
      let supText = '';
      if (pos < len && s[pos] === '{') {
        supText = readBraced();
      } else {
        const start = pos;
        while (pos < len && /[0-9A-Za-z+\-.]/.test(s[pos]!)) {
          pos += 1;
        }
        supText = s.slice(start, pos);
      }
      const normalizedSup = supText.replace(/-/g, '\u2212');
      const supNode = makeSeq([upright(normalizedSup)]);
      if (atTermStart && items.length === 0) {
        items.push({ kind: 'script', base: makeSeq([]), sup: supNode });
      } else {
        attachScriptToLast(undefined, supNode);
      }
      atTermStart = false;
      continue;
    }

    // Explicit subscript: _2, _{92}
    if (ch === '_') {
      pos += 1;
      let subText = '';
      if (pos < len && s[pos] === '{') {
        subText = readBraced();
      } else if (pos < len) {
        const start = pos;
        while (pos < len && /[0-9A-Za-z]/.test(s[pos]!)) {
          pos += 1;
        }
        subText = s.slice(start, pos);
      }
      attachScriptToLast(makeSeq([upright(subText)]), undefined);
      atTermStart = false;
      continue;
    }

    // Embedded inline math $...$
    if (ch === '$') {
      pos += 1;
      const start = pos;
      while (pos < len && s[pos] !== '$') pos += 1;
      const inner = s.slice(start, pos);
      if (pos < len && s[pos] === '$') pos += 1;
      items.push(new LatexParser(inner, display).parse());
      atTermStart = false;
      continue;
    }

    // Plus / minus sign
    if (ch === '+' || ch === '-') {
      const prevWasSpace = pos === 0 || /\s/.test(s[pos - 1]!);
      const nextIsSpaceOrEnd = pos + 1 >= len || /\s/.test(s[pos + 1]!);
      pos += 1;
      if (!prevWasSpace && !atTermStart && nextIsSpaceOrEnd) {
        // Attached ionic charge shorthand, e.g. H+ or Cl-
        attachScriptToLast(undefined, makeSeq([upright(ch === '-' ? '\u2212' : '+')]));
        atTermStart = false;
      } else {
        items.push(upright(ch === '-' ? '\u2212' : '+'));
        atTermStart = true;
      }
      continue;
    }

    // Digits: leading stoichiometric coefficient vs element subscript
    if (/[0-9]/.test(ch)) {
      const start = pos;
      while (pos < len && /[0-9.]/.test(s[pos]!)) pos += 1;
      const numStr = s.slice(start, pos);
      if (atTermStart) {
        items.push(upright(numStr));
        // Still allow following element immediately after coefficient (e.g. `2H2O`)
        atTermStart = false;
      } else {
        attachScriptToLast(makeSeq([upright(numStr)]), undefined);
        atTermStart = false;
      }
      continue;
    }

    // Element symbol (Uppercase + optional lowercase letters, e.g. Fe, Na, H, O, Cl)
    if (/[A-Z]/.test(ch)) {
      const start = pos;
      pos += 1;
      while (pos < len && /[a-z]/.test(s[pos]!)) pos += 1;
      items.push(upright(s.slice(start, pos)));
      atTermStart = false;
      continue;
    }

    // Lowercase word (e.g. aq, s, g, l)
    if (/[a-z]/.test(ch)) {
      const start = pos;
      while (pos < len && /[a-z]/.test(s[pos]!)) pos += 1;
      items.push(upright(s.slice(start, pos)));
      atTermStart = false;
      continue;
    }

    // Parentheses / brackets in chemical formulas e.g. Fe(OH)2, [Fe(CN)6]^4-
    if (ch === '(' || ch === '[') {
      const closeCh = ch === '(' ? ')' : ']';
      pos += 1;
      const start = pos;
      let depth = 1;
      while (pos < len && depth > 0) {
        if (s[pos] === ch) depth += 1;
        else if (s[pos] === closeCh) {
          depth -= 1;
          if (depth === 0) break;
        }
        pos += 1;
      }
      const inner = s.slice(start, pos);
      if (pos < len && s[pos] === closeCh) pos += 1;
      const innerSeq = parseMhchem(inner, display);
      items.push(makeSeq([upright(ch), innerSeq, upright(closeCh)]));
      atTermStart = false;
      continue;
    }

    // Brace group
    if (ch === '{') {
      const inner = readBraced();
      items.push(parseMhchem(inner, display));
      atTermStart = false;
      continue;
    }

    // LaTeX command inside \ce
    if (ch === '\\') {
      const subParser = new LatexParser(s.slice(pos), display);
      // Extract single command
      let end = pos + 1;
      if (end < len && /[A-Za-z]/.test(s[end]!)) {
        while (end < len && /[A-Za-z]/.test(s[end]!)) end += 1;
      } else if (end < len) {
        end += 1;
      }
      const cmdRaw = s.slice(pos, end);
      pos = end;
      void subParser;
      items.push(new LatexParser(cmdRaw, display).parse());
      atTermStart = false;
      continue;
    }

    // Any other punctuation (e.g. `*` dot for hydrates, `,`, `:`)
    pos += 1;
    items.push(upright(ch === '*' ? '\u00B7' : ch));
    atTermStart = ch === ',' || ch === ';';
  }

  return makeSeq(items);
}

// ============================================================================
// OMML Serializer
// ============================================================================

interface ResolvedOmmlRenderContext {
  readonly fontSizeHpt: number;
  readonly colorHex: string;
  readonly language: string;
  readonly typeface: string;
  readonly defaultBold?: boolean;
  readonly defaultItalic?: boolean;
  readonly mathAlign: 'left' | 'center' | 'right';
  readonly paragraphAlign: 'l' | 'ctr' | 'r';
  readonly display: boolean;
}

function resolveOmmlContext(style: FormulaOmmlStyle | undefined, display: boolean): ResolvedOmmlRenderContext {
  let fontSizeHpt = 2100; // 21pt (28px default)
  if (style?.fontSizeHpt !== undefined && Number.isFinite(style.fontSizeHpt) && style.fontSizeHpt > 0) {
    fontSizeHpt = Math.max(100, Math.round(style.fontSizeHpt));
  } else if (style?.fontSizePt !== undefined && Number.isFinite(style.fontSizePt) && style.fontSizePt > 0) {
    fontSizeHpt = Math.max(100, Math.round(style.fontSizePt * 100));
  } else if (style?.fontSizePx !== undefined && Number.isFinite(style.fontSizePx) && style.fontSizePx > 0) {
    fontSizeHpt = fontPxToHundredthsPt(style.fontSizePx);
  }

  const colorHex = normalizeHex6(style?.colorHex ?? style?.color, '000000');
  const language = style?.language?.trim() || 'en-US';
  const typeface = style?.typeface?.trim() || 'Cambria Math';

  let mathAlign: 'left' | 'center' | 'right' = 'center';
  let paragraphAlign: 'l' | 'ctr' | 'r' = 'ctr';
  const rawAlign = style?.align?.trim().toLowerCase();
  if (rawAlign === 'left' || rawAlign === 'l') {
    mathAlign = 'left';
    paragraphAlign = 'l';
  } else if (rawAlign === 'right' || rawAlign === 'r') {
    mathAlign = 'right';
    paragraphAlign = 'r';
  }

  return {
    fontSizeHpt,
    colorHex,
    language,
    typeface,
    defaultBold: style?.bold,
    defaultItalic: style?.italic,
    mathAlign,
    paragraphAlign,
    display,
  };
}

function mergeRunStyle(
  inherited: MathRunStyle | undefined,
  local: MathRunStyle | undefined,
): MathRunStyle | undefined {
  if (!inherited) return local;
  if (!local) return inherited;
  return {
    normal: local.normal ?? inherited.normal,
    script: local.script ?? inherited.script,
    mathStyle: local.mathStyle ?? inherited.mathStyle,
    bold: local.bold ?? inherited.bold,
    italic: local.italic ?? inherited.italic,
    colorHex: local.colorHex ?? inherited.colorHex,
    literal: local.literal ?? inherited.literal,
  };
}

function serializeDmlRunPr(ctx: ResolvedOmmlRenderContext, style?: MathRunStyle): string {
  const attrs: string[] = [
    `lang="${escapeXmlAttr(ctx.language)}"`,
    `sz="${ctx.fontSizeHpt}"`,
  ];
  const bold = style?.bold ?? ctx.defaultBold;
  const italic = style?.italic ?? ctx.defaultItalic;
  if (bold !== undefined) attrs.push(`b="${bold ? '1' : '0'}"`);
  if (italic !== undefined) attrs.push(`i="${italic ? '1' : '0'}"`);
  attrs.push('dirty="0"');

  const colorHex = style?.colorHex ?? ctx.colorHex;
  const face = escapeXmlAttr(ctx.typeface);
  return (
    `<a:rPr ${attrs.join(' ')}>` +
    `<a:solidFill><a:srgbClr val="${colorHex}"/></a:solidFill>` +
    `<a:latin typeface="${face}"/><a:ea typeface="${face}"/><a:cs typeface="${face}"/>` +
    `</a:rPr>`
  );
}

function serializeCtrlPr(ctx: ResolvedOmmlRenderContext, style?: MathRunStyle): string {
  return `<m:ctrlPr>${serializeDmlRunPr(ctx, style)}</m:ctrlPr>`;
}

function serializeRun(
  value: string,
  ctx: ResolvedOmmlRenderContext,
  style?: MathRunStyle,
): string {
  if (!value) return '';

  const mRPrChildren: string[] = [];
  if (style?.literal) {
    mRPrChildren.push('<m:lit m:val="on"/>');
  }
  if (style?.normal) {
    mRPrChildren.push('<m:nor m:val="on"/>');
  } else {
    if (style?.script) {
      mRPrChildren.push(`<m:scr m:val="${style.script}"/>`);
    }
    if (style?.mathStyle) {
      mRPrChildren.push(`<m:sty m:val="${style.mathStyle}"/>`);
    }
  }
  const mRPrXml = mRPrChildren.length > 0 ? `<m:rPr>${mRPrChildren.join('')}</m:rPr>` : '';
  const aRPrXml = serializeDmlRunPr(ctx, style);
  const needsPreserve = value !== value.trim() || value.includes('  ');
  const spaceAttr = needsPreserve ? ' xml:space="preserve"' : '';
  return `<m:r>${mRPrXml}${aRPrXml}<m:t${spaceAttr}>${escapeXmlText(value)}</m:t></m:r>`;
}

function serializeSeq(
  seq: SequenceNode,
  ctx: ResolvedOmmlRenderContext,
  inherited?: MathRunStyle,
): string {
  return seq.items.map((node) => serializeNode(node, ctx, inherited)).join('');
}

function serializeNode(
  node: MathNode,
  ctx: ResolvedOmmlRenderContext,
  inherited?: MathRunStyle,
): string {
  switch (node.kind) {
    case 'seq':
      return serializeSeq(node, ctx, inherited);

    case 'text':
      return serializeRun(node.value, ctx, mergeRunStyle(inherited, node.style));

    case 'styled':
      return serializeSeq(node.body, ctx, mergeRunStyle(inherited, node.style));

    case 'frac':
      return (
        `<m:f>` +
        `<m:fPr><m:type m:val="${node.fracType}"/>${serializeCtrlPr(ctx, inherited)}</m:fPr>` +
        `<m:num>${serializeSeq(node.num, ctx, inherited)}</m:num>` +
        `<m:den>${serializeSeq(node.den, ctx, inherited)}</m:den>` +
        `</m:f>`
      );

    case 'rad': {
      const degHide = node.deg && node.deg.items.length > 0 ? 'off' : 'on';
      const degXml =
        node.deg && node.deg.items.length > 0
          ? `<m:deg>${serializeSeq(node.deg, ctx, inherited)}</m:deg>`
          : '<m:deg/>';
      return (
        `<m:rad>` +
        `<m:radPr><m:degHide m:val="${degHide}"/>${serializeCtrlPr(ctx, inherited)}</m:radPr>` +
        `${degXml}` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:rad>`
      );
    }

    case 'script': {
      const baseXml = `<m:e>${serializeNode(node.base, ctx, inherited)}</m:e>`;
      if (node.sub && node.sup) {
        return (
          `<m:sSubSup>` +
          `${baseXml}` +
          `<m:sub>${serializeSeq(node.sub, ctx, inherited)}</m:sub>` +
          `<m:sup>${serializeSeq(node.sup, ctx, inherited)}</m:sup>` +
          `</m:sSubSup>`
        );
      }
      if (node.sub) {
        return (
          `<m:sSub>` +
          `${baseXml}` +
          `<m:sub>${serializeSeq(node.sub, ctx, inherited)}</m:sub>` +
          `</m:sSub>`
        );
      }
      return (
        `<m:sSup>` +
        `${baseXml}` +
        `<m:sup>${serializeSeq(node.sup ?? makeSeq([]), ctx, inherited)}</m:sup>` +
        `</m:sSup>`
      );
    }

    case 'prescript':
      return (
        `<m:sPre>` +
        `<m:sPrePr/>` +
        `<m:sub>${node.sub ? serializeSeq(node.sub, ctx, inherited) : ''}</m:sub>` +
        `<m:sup>${node.sup ? serializeSeq(node.sup, ctx, inherited) : ''}</m:sup>` +
        `<m:e>${serializeNode(node.base, ctx, inherited)}</m:e>` +
        `</m:sPre>`
      );

    case 'nary': {
      const limLoc =
        node.limitMod === 'limits'
          ? 'undOvr'
          : node.limitMod === 'nolimits'
            ? 'subSup'
            : node.isIntegral
              ? 'subSup'
              : ctx.display
                ? 'undOvr'
                : 'subSup';
      const hasSub = node.sub !== undefined && node.sub.items.length > 0;
      const hasSup = node.sup !== undefined && node.sup.items.length > 0;
      return (
        `<m:nary>` +
        `<m:naryPr>` +
        `<m:chr m:val="${escapeXmlAttr(node.symbol)}"/>` +
        `<m:limLoc m:val="${limLoc}"/>` +
        `<m:grow m:val="off"/>` +
        `<m:subHide m:val="${hasSub ? 'off' : 'on'}"/>` +
        `<m:supHide m:val="${hasSup ? 'off' : 'on'}"/>` +
        `${serializeCtrlPr(ctx, inherited)}` +
        `</m:naryPr>` +
        `<m:sub>${hasSub ? serializeSeq(node.sub!, ctx, inherited) : ''}</m:sub>` +
        `<m:sup>${hasSup ? serializeSeq(node.sup!, ctx, inherited) : ''}</m:sup>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:nary>`
      );
    }

    case 'limit': {
      let currentXml = serializeNode(node.base, ctx, inherited);
      if (node.lower) {
        currentXml =
          `<m:limLow>` +
          `<m:limLowPr/>` +
          `<m:e>${currentXml}</m:e>` +
          `<m:lim>${serializeSeq(node.lower, ctx, inherited)}</m:lim>` +
          `</m:limLow>`;
      }
      if (node.upper) {
        currentXml =
          `<m:limUpp>` +
          `<m:limUppPr/>` +
          `<m:e>${currentXml}</m:e>` +
          `<m:lim>${serializeSeq(node.upper, ctx, inherited)}</m:lim>` +
          `</m:limUpp>`;
      }
      return currentXml;
    }

    case 'delim': {
      const sepXml =
        node.sepChr !== undefined ? `<m:sepChr m:val="${escapeXmlAttr(node.sepChr)}"/>` : '';
      const segsXml = node.segments
        .map((seg) => `<m:e>${serializeSeq(seg, ctx, inherited)}</m:e>`)
        .join('');
      return (
        `<m:d>` +
        `<m:dPr>` +
        `<m:begChr m:val="${escapeXmlAttr(node.begChr)}"/>` +
        `${sepXml}` +
        `<m:endChr m:val="${escapeXmlAttr(node.endChr)}"/>` +
        `<m:grow m:val="on"/>` +
        `${serializeCtrlPr(ctx, inherited)}` +
        `</m:dPr>` +
        `${segsXml}` +
        `</m:d>`
      );
    }

    case 'matrix': {
      const colCount = Math.max(1, node.rows[0]?.length ?? 1);
      const mcsXml = Array.from(
        { length: colCount },
        () => '<m:mc><m:mcPr><m:count m:val="1"/></m:mcPr></m:mc>',
      ).join('');
      const rowsXml = node.rows
        .map(
          (row) =>
            `<m:mr>${row.map((cell) => `<m:e>${serializeSeq(cell, ctx, inherited)}</m:e>`).join('')}</m:mr>`,
        )
        .join('');
      return (
        `<m:m>` +
        `<m:mPr><m:baseJc m:val="center"/><m:plcHide m:val="on"/><m:mcs>${mcsXml}</m:mcs></m:mPr>` +
        `${rowsXml}` +
        `</m:m>`
      );
    }

    case 'eqArr': {
      const rowsXml = node.rows
        .map((row) => `<m:e>${serializeSeq(row, ctx, inherited)}</m:e>`)
        .join('');
      return (
        `<m:eqArr>` +
        `<m:eqArrPr><m:baseJc m:val="center"/></m:eqArrPr>` +
        `${rowsXml}` +
        `</m:eqArr>`
      );
    }

    case 'acc':
      return (
        `<m:acc>` +
        `<m:accPr><m:chr m:val="${escapeXmlAttr(node.chr)}"/>${serializeCtrlPr(ctx, inherited)}</m:accPr>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:acc>`
      );

    case 'bar':
      return (
        `<m:bar>` +
        `<m:barPr><m:pos m:val="${node.pos}"/>${serializeCtrlPr(ctx, inherited)}</m:barPr>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:bar>`
      );

    case 'groupChr':
      return (
        `<m:groupChr>` +
        `<m:groupChrPr>` +
        `<m:chr m:val="${escapeXmlAttr(node.chr)}"/>` +
        `<m:pos m:val="${node.pos}"/>` +
        `<m:vertJc m:val="${node.vertJc}"/>` +
        `${serializeCtrlPr(ctx, inherited)}` +
        `</m:groupChrPr>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:groupChr>`
      );

    case 'borderBox': {
      const hideSides =
        node.boxKind !== 'boxed'
          ? '<m:hideTop m:val="on"/><m:hideBot m:val="on"/><m:hideLeft m:val="on"/><m:hideRight m:val="on"/>'
          : '';
      const strikeBltr =
        node.boxKind === 'cancel' || node.boxKind === 'xcancel' ? '<m:strikeBLTR m:val="on"/>' : '';
      const strikeTlbr =
        node.boxKind === 'bcancel' || node.boxKind === 'xcancel' ? '<m:strikeTLBR m:val="on"/>' : '';
      return (
        `<m:borderBox>` +
        `<m:borderBoxPr>${hideSides}${strikeBltr}${strikeTlbr}${serializeCtrlPr(ctx, inherited)}</m:borderBoxPr>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:borderBox>`
      );
    }

    case 'phantom': {
      const extra =
        node.phantomKind === 'hphantom'
          ? '<m:zeroAsc m:val="on"/><m:zeroDesc m:val="on"/>'
          : node.phantomKind === 'vphantom'
            ? '<m:zeroWid m:val="on"/>'
            : '';
      return (
        `<m:phant>` +
        `<m:phantPr><m:show m:val="off"/>${extra}</m:phantPr>` +
        `<m:e>${serializeSeq(node.body, ctx, inherited)}</m:e>` +
        `</m:phant>`
      );
    }
  }
}

// ============================================================================
// Public API
// ============================================================================

/**
 * Compiles a LaTeX (and `mhchem` `\ce{...}`) mathematical expression into a
 * block Office Math XML `<m:oMathPara>` element with full DrawingML run & control styling.
 */
export function compileLatexToOmml(latex: string, style?: FormulaOmmlStyle): string {
  const cleaned = stripOuterMathDelimiters(latex);
  if (!cleaned) {
    throw new Error('LaTeX formula source must be non-empty');
  }
  const ctx = resolveOmmlContext(style, true);
  const ast = new LatexParser(cleaned, true).parse();
  const bodyXml = serializeSeq(ast, ctx);
  return (
    `<m:oMathPara xmlns:m="${MATH_NS}" xmlns:a="${DML_NS}">` +
    `<m:oMathParaPr><m:jc m:val="${ctx.mathAlign}"/></m:oMathParaPr>` +
    `<m:oMath>${bodyXml}</m:oMath>` +
    `</m:oMathPara>`
  );
}

/**
 * Compiles a LaTeX (and `mhchem` `\ce{...}`) expression into an inline `<m:oMath>` element.
 */
export function compileLatexToInlineOmml(latex: string, style?: FormulaOmmlStyle): string {
  const cleaned = stripOuterMathDelimiters(latex);
  if (!cleaned) {
    throw new Error('LaTeX formula source must be non-empty');
  }
  const ctx = resolveOmmlContext(style, false);
  const ast = new LatexParser(cleaned, false).parse();
  const bodyXml = serializeSeq(ast, ctx);
  return `<m:oMath xmlns:m="${MATH_NS}" xmlns:a="${DML_NS}">${bodyXml}</m:oMath>`;
}

/**
 * Compiles a `data-pptx-replace-with="formula"` JSON metadata payload into a complete
 * ECMA-376/MCE `<mc:AlternateContent>` block formula shape with native `<a14:m><m:oMathPara>`
 * primary content and plain-text `<mc:Fallback><p:sp>` compatibility fallback.
 */
export function compileFormulaObjectToDrawingMl(
  payload: Record<string, unknown>,
  boundsPx: { x: number; y: number; width: number; height: number },
  fallbackText: string,
  allocator: NativeIdAllocator,
): CompiledNativeObjectResult {
  const rawLatex = typeof payload.latex === 'string' ? payload.latex.trim() : '';
  if (!rawLatex) {
    throw new Error('Native formula payload requires non-empty "latex" string');
  }

  const fontSizePx =
    typeof payload.font_size === 'number' && Number.isFinite(payload.font_size) && payload.font_size > 0
      ? payload.font_size
      : 28;
  const colorRaw = typeof payload.color === 'string' ? payload.color : '#000000';
  const alignRaw = typeof payload.align === 'string' ? payload.align : 'center';
  const languageRaw = typeof payload.language === 'string' ? payload.language : 'en-US';

  const style: FormulaOmmlStyle = {
    fontSizePx,
    colorHex: normalizeHex6(colorRaw, '000000'),
    align:
      alignRaw === 'left' || alignRaw === 'l'
        ? 'left'
        : alignRaw === 'right' || alignRaw === 'r'
          ? 'right'
          : 'center',
    language: languageRaw,
  };
  const ctx = resolveOmmlContext(style, true);
  const ommlXml = compileLatexToOmml(rawLatex, style);

  const frameX =
    Number.isFinite(boundsPx.x)
      ? boundsPx.x
      : typeof payload.x === 'number' && Number.isFinite(payload.x)
        ? payload.x
        : 0;
  const frameY =
    Number.isFinite(boundsPx.y)
      ? boundsPx.y
      : typeof payload.y === 'number' && Number.isFinite(payload.y)
        ? payload.y
        : 0;
  const frameW =
    Number.isFinite(boundsPx.width) && boundsPx.width > 0
      ? boundsPx.width
      : typeof payload.width === 'number' && Number.isFinite(payload.width) && payload.width > 0
        ? payload.width
        : 400;
  const frameH =
    Number.isFinite(boundsPx.height) && boundsPx.height > 0
      ? boundsPx.height
      : typeof payload.height === 'number' && Number.isFinite(payload.height) && payload.height > 0
        ? payload.height
        : 80;

  const offX = pxToEmu(frameX);
  const offY = pxToEmu(frameY);
  const extCx = Math.max(1, pxToEmu(frameW));
  const extCy = Math.max(1, pxToEmu(frameH));

  const choiceShapeId = allocator.nextShapeId();
  const fallbackShapeId = allocator.nextShapeId();
  const name = escapeXmlAttr(
    typeof payload.name === 'string' && payload.name.trim()
      ? payload.name.trim()
      : `Formula ${choiceShapeId}`,
  );
  const safeFallbackText = fallbackText.trim() || rawLatex;

  const alternateContentXml =
    `<mc:AlternateContent xmlns:mc="${MC_NS}">` +
    `<mc:Choice xmlns:a14="${A14_NS}" Requires="a14">` +
    `<p:sp>` +
    `<p:nvSpPr>` +
    `<p:cNvPr id="${choiceShapeId}" name="${name}"/>` +
    `<p:cNvSpPr txBox="1"><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr/>` +
    `</p:nvSpPr>` +
    `<p:spPr>` +
    `<a:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:noFill/><a:ln><a:noFill/></a:ln>` +
    `</p:spPr>` +
    `<p:txBody>` +
    `<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="none" anchor="ctr"><a:normAutofit/></a:bodyPr>` +
    `<a:lstStyle/>` +
    `<a:p><a:pPr algn="${ctx.paragraphAlign}"/><a14:m>${ommlXml}</a14:m></a:p>` +
    `</p:txBody>` +
    `</p:sp>` +
    `</mc:Choice>` +
    `<mc:Fallback>` +
    `<p:sp>` +
    `<p:nvSpPr>` +
    `<p:cNvPr id="${fallbackShapeId}" name="${name}"/>` +
    `<p:cNvSpPr txBox="1"><a:spLocks noGrp="1"/></p:cNvSpPr>` +
    `<p:nvPr/>` +
    `</p:nvSpPr>` +
    `<p:spPr>` +
    `<a:xfrm><a:off x="${offX}" y="${offY}"/><a:ext cx="${extCx}" cy="${extCy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` +
    `<a:noFill/><a:ln><a:noFill/></a:ln>` +
    `</p:spPr>` +
    `<p:txBody>` +
    `<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" wrap="square" anchor="ctr"/>` +
    `<a:lstStyle/>` +
    `<a:p><a:pPr algn="${ctx.paragraphAlign}"/>` +
    `<a:r>${serializeDmlRunPr(ctx)}<a:t>${escapeXmlText(safeFallbackText)}</a:t></a:r>` +
    `</a:p>` +
    `</p:txBody>` +
    `</p:sp>` +
    `</mc:Fallback>` +
    `</mc:AlternateContent>`;

  return {
    shapeXmlFragments: [alternateContentXml],
    slideRels: [],
    packageParts: [],
    extraSlideNamespaces: {
      mc: MC_NS,
      a14: A14_NS,
      m: MATH_NS,
    },
  };
}
