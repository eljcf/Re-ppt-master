import type { SlideTransitionSpec } from '@re-ppt-master/script-api';
import { escapeXmlAttr } from '../types.js';

export const PML_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const P14_NS = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
export const P15_NS = 'http://schemas.microsoft.com/office/powerpoint/2012/main';
export const P159_NS = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main';
export const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

const MAX_OOXML_MS = 4_294_967_295;
const DEFAULT_TRANSITION_DURATION_SEC = 0.5;

export type TransitionCategory = 'subtle' | 'exciting' | 'dynamic_content';
export type TransitionPrefix = 'p' | 'p14' | 'p15' | 'p159';

export interface SlideTransitionInput extends SlideTransitionSpec {
  readonly advanceOnClick?: boolean;
  readonly effectOptions?: Readonly<Record<string, string | boolean>>;
}

interface TransitionOptionOverride {
  readonly prefix?: TransitionPrefix;
  readonly element?: string;
  readonly attrs?: Readonly<Record<string, string>>;
  readonly removeAttrs?: readonly string[];
  readonly fallback?: string;
}

interface TransitionOptionSpec {
  readonly type: 'enum' | 'boolean';
  readonly defaultValue: string | boolean;
  readonly values: Readonly<Record<string, TransitionOptionOverride>>;
}

export interface TransitionDefinition {
  readonly key: string;
  readonly name: string;
  readonly category: TransitionCategory;
  readonly prefix: TransitionPrefix;
  readonly element: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly fallback?: string;
  readonly aliases: readonly string[];
  readonly optionKeys: readonly string[];
}

interface InternalTransitionSpec {
  readonly key: string;
  readonly name: string;
  readonly category: TransitionCategory;
  readonly prefix: TransitionPrefix;
  readonly element: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly fallback?: string;
  readonly options?: Readonly<Record<string, TransitionOptionSpec>>;
}

export interface ResolvedTransitionEffect {
  readonly definition: TransitionDefinition;
  readonly defaultOptions: Readonly<Record<string, string | boolean>>;
}

const TRANSITION_NS_BY_PREFIX: Readonly<Record<TransitionPrefix, string>> = {
  p: PML_NS,
  p14: P14_NS,
  p15: P15_NS,
  p159: P159_NS,
};

function attrEnumOption(
  defaultValue: string,
  attrName: string,
  mapping: Readonly<Record<string, string | null>>,
): TransitionOptionSpec {
  const values: Record<string, TransitionOptionOverride> = {};
  for (const [k, v] of Object.entries(mapping)) {
    values[k] = v === null ? { removeAttrs: [attrName] } : { attrs: { [attrName]: v } };
  }
  return { type: 'enum', defaultValue, values };
}

function boolAttrOption(defaultValue: boolean, attrName: string): TransitionOptionSpec {
  return {
    type: 'boolean',
    defaultValue,
    values: {
      false: { removeAttrs: [attrName] },
      true: { attrs: { [attrName]: '1' } },
    },
  };
}

const CARDINAL_DIRS: Readonly<Record<string, string | null>> = {
  left: null,
  right: 'r',
  up: 'u',
  down: 'd',
};

const CORNER_DIRS: Readonly<Record<string, string | null>> = {
  ...CARDINAL_DIRS,
  up_left: 'lu',
  up_right: 'ru',
  down_left: 'ld',
  down_right: 'rd',
};

/**
 * All 48 PowerPoint-native slide transitions organized by gallery category:
 * 12 subtle + 29 exciting + 7 dynamic_content = 48.
 */
const NATIVE_TRANSITION_SPECS: readonly InternalTransitionSpec[] = [
  // --- Subtle (12) ---
  {
    key: 'morph',
    name: 'Morph',
    category: 'subtle',
    prefix: 'p159',
    element: 'morph',
    attrs: { option: 'byObject' },
    fallback: 'fade',
    options: {
      morph_by: attrEnumOption('object', 'option', {
        object: 'byObject',
        word: 'byWord',
        character: 'byChar',
      }),
    },
  },
  {
    key: 'fade',
    name: 'Fade',
    category: 'subtle',
    prefix: 'p',
    element: 'fade',
    attrs: {},
    options: {
      style: attrEnumOption('smoothly', 'thruBlk', {
        smoothly: null,
        through_black: '1',
      }),
    },
  },
  {
    key: 'push',
    name: 'Push',
    category: 'subtle',
    prefix: 'p',
    element: 'push',
    attrs: { dir: 'r' },
    options: {
      direction: attrEnumOption('right', 'dir', { ...CARDINAL_DIRS, left: 'l' }),
    },
  },
  {
    key: 'wipe',
    name: 'Wipe',
    category: 'subtle',
    prefix: 'p',
    element: 'wipe',
    attrs: { dir: 'r' },
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'split',
    name: 'Split',
    category: 'subtle',
    prefix: 'p',
    element: 'split',
    attrs: { orient: 'horz', dir: 'out' },
    options: {
      orientation: attrEnumOption('horizontal', 'orient', { horizontal: null, vertical: 'vert' }),
      direction: attrEnumOption('out', 'dir', { in: 'in', out: null }),
    },
  },
  {
    key: 'reveal',
    name: 'Reveal',
    category: 'subtle',
    prefix: 'p14',
    element: 'reveal',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: null, right: 'r' }),
      through_black: boolAttrOption(false, 'thruBlk'),
    },
  },
  {
    key: 'cut',
    name: 'Cut',
    category: 'subtle',
    prefix: 'p',
    element: 'cut',
    attrs: { thruBlk: '0' },
    options: {
      through_black: boolAttrOption(false, 'thruBlk'),
    },
  },
  {
    key: 'random_bars',
    name: 'Random Bars',
    category: 'subtle',
    prefix: 'p',
    element: 'randomBar',
    attrs: { dir: 'vert' },
    options: {
      orientation: attrEnumOption('vertical', 'dir', { horizontal: null, vertical: 'vert' }),
    },
  },
  {
    key: 'shape',
    name: 'Shape',
    category: 'subtle',
    prefix: 'p',
    element: 'circle',
    attrs: {},
    options: {
      shape: {
        type: 'enum',
        defaultValue: 'circle',
        values: {
          circle: { element: 'circle' },
          diamond: { element: 'diamond' },
          plus: { element: 'plus' },
        },
      },
    },
  },
  {
    key: 'uncover',
    name: 'Uncover',
    category: 'subtle',
    prefix: 'p',
    element: 'pull',
    attrs: { dir: 'r' },
    options: {
      direction: attrEnumOption('right', 'dir', CORNER_DIRS),
    },
  },
  {
    key: 'cover',
    name: 'Cover',
    category: 'subtle',
    prefix: 'p',
    element: 'cover',
    attrs: { dir: 'r' },
    options: {
      direction: attrEnumOption('right', 'dir', CORNER_DIRS),
    },
  },
  {
    key: 'flash',
    name: 'Flash',
    category: 'subtle',
    prefix: 'p14',
    element: 'flash',
    attrs: {},
    fallback: 'fade',
  },

  // --- Exciting (29) ---
  {
    key: 'fall_over',
    name: 'Fall Over',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'fallOver', invX: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: null, right: '1' }),
    },
  },
  {
    key: 'drape',
    name: 'Drape',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'drape', invX: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: null, right: '1' }),
    },
  },
  {
    key: 'curtains',
    name: 'Curtains',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'curtains' },
    fallback: 'fade',
  },
  {
    key: 'wind',
    name: 'Wind',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'wind' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: '1', right: null }),
    },
  },
  {
    key: 'prestige',
    name: 'Prestige',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'prestige' },
    fallback: 'fade',
  },
  {
    key: 'fracture',
    name: 'Fracture',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'fracture' },
    fallback: 'fade',
  },
  {
    key: 'crush',
    name: 'Crush',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'crush' },
    fallback: 'fade',
  },
  {
    key: 'peel_off',
    name: 'Peel Off',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'peelOff', invX: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: null, right: '1' }),
    },
  },
  {
    key: 'page_curl',
    name: 'Page Curl',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'pageCurlSingle', invX: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: null, right: '1' }),
      pages: attrEnumOption('single', 'prst', {
        single: 'pageCurlSingle',
        double: 'pageCurlDouble',
      }),
    },
  },
  {
    key: 'airplane',
    name: 'Airplane',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'airplane' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: '1', right: null }),
    },
  },
  {
    key: 'origami',
    name: 'Origami',
    category: 'exciting',
    prefix: 'p15',
    element: 'prstTrans',
    attrs: { prst: 'origami' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'invX', { left: '1', right: null }),
    },
  },
  {
    key: 'dissolve',
    name: 'Dissolve',
    category: 'exciting',
    prefix: 'p',
    element: 'dissolve',
    attrs: {},
  },
  {
    key: 'checkerboard',
    name: 'Checkerboard',
    category: 'exciting',
    prefix: 'p',
    element: 'checker',
    attrs: { dir: 'horz' },
    options: {
      direction: attrEnumOption('across', 'dir', { across: null, down: 'vert' }),
    },
  },
  {
    key: 'blinds',
    name: 'Blinds',
    category: 'exciting',
    prefix: 'p',
    element: 'blinds',
    attrs: { dir: 'vert' },
    options: {
      orientation: attrEnumOption('vertical', 'dir', { horizontal: null, vertical: 'vert' }),
    },
  },
  {
    key: 'clock',
    name: 'Clock',
    category: 'exciting',
    prefix: 'p',
    element: 'wheel',
    attrs: { spokes: '1' },
    options: {
      style: {
        type: 'enum',
        defaultValue: 'clockwise',
        values: {
          clockwise: { element: 'wheel', attrs: { spokes: '1' } },
          counterclockwise: {
            prefix: 'p14',
            element: 'wheelReverse',
            attrs: { spokes: '1' },
            fallback: 'fade',
          },
          wedge: { element: 'wedge', removeAttrs: ['spokes'] },
        },
      },
    },
  },
  {
    key: 'ripple',
    name: 'Ripple',
    category: 'exciting',
    prefix: 'p14',
    element: 'ripple',
    attrs: {},
    fallback: 'fade',
    options: {
      origin: attrEnumOption('center', 'dir', {
        center: null,
        up_left: 'lu',
        up_right: 'ru',
        down_left: 'ld',
        down_right: 'rd',
      }),
    },
  },
  {
    key: 'honeycomb',
    name: 'Honeycomb',
    category: 'exciting',
    prefix: 'p14',
    element: 'honeycomb',
    attrs: {},
    fallback: 'fade',
  },
  {
    key: 'glitter',
    name: 'Glitter',
    category: 'exciting',
    prefix: 'p14',
    element: 'glitter',
    attrs: {},
    fallback: 'fade',
    options: {
      shape: attrEnumOption('diamond', 'pattern', { diamond: null, hexagon: 'hexagon' }),
      direction: attrEnumOption('right', 'dir', { left: 'r', right: null, up: 'd', down: 'u' }),
    },
  },
  {
    key: 'vortex',
    name: 'Vortex',
    category: 'exciting',
    prefix: 'p14',
    element: 'vortex',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'shred',
    name: 'Shred',
    category: 'exciting',
    prefix: 'p14',
    element: 'shred',
    attrs: { dir: 'out' },
    fallback: 'fade',
    options: {
      pattern: attrEnumOption('strips', 'pattern', { strips: null, rectangle: 'rectangle' }),
      direction: attrEnumOption('out', 'dir', { in: null, out: 'out' }),
    },
  },
  {
    key: 'switch',
    name: 'Switch',
    category: 'exciting',
    prefix: 'p14',
    element: 'switch',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: 'l', right: 'r' }),
    },
  },
  {
    key: 'flip',
    name: 'Flip',
    category: 'exciting',
    prefix: 'p14',
    element: 'flip',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: 'l', right: 'r' }),
    },
  },
  {
    key: 'gallery',
    name: 'Gallery',
    category: 'exciting',
    prefix: 'p14',
    element: 'gallery',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: 'l', right: 'r' }),
    },
  },
  {
    key: 'cube',
    name: 'Cube',
    category: 'exciting',
    prefix: 'p14',
    element: 'prism',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'doors',
    name: 'Doors',
    category: 'exciting',
    prefix: 'p14',
    element: 'doors',
    attrs: { dir: 'vert' },
    fallback: 'fade',
    options: {
      orientation: attrEnumOption('vertical', 'dir', { horizontal: null, vertical: 'vert' }),
    },
  },
  {
    key: 'box',
    name: 'Box',
    category: 'exciting',
    prefix: 'p',
    element: 'zoom',
    attrs: {},
    options: {
      direction: attrEnumOption('out', 'dir', { in: 'in', out: null }),
    },
  },
  {
    key: 'comb',
    name: 'Comb',
    category: 'exciting',
    prefix: 'p',
    element: 'comb',
    attrs: { dir: 'horz' },
    options: {
      orientation: attrEnumOption('horizontal', 'dir', { horizontal: null, vertical: 'vert' }),
    },
  },
  {
    key: 'zoom',
    name: 'Zoom',
    category: 'exciting',
    prefix: 'p14',
    element: 'warp',
    attrs: { dir: 'in' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('in', 'dir', { in: 'in', out: null }),
    },
  },
  {
    key: 'random',
    name: 'Random',
    category: 'exciting',
    prefix: 'p',
    element: 'random',
    attrs: {},
  },

  // --- Dynamic Content (7) ---
  {
    key: 'pan',
    name: 'Pan',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'pan',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'ferris_wheel',
    name: 'Ferris Wheel',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'ferris',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: 'l', right: 'r' }),
    },
  },
  {
    key: 'conveyor',
    name: 'Conveyor',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'conveyor',
    attrs: { dir: 'r' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', { left: 'l', right: 'r' }),
    },
  },
  {
    key: 'rotate',
    name: 'Rotate',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'prism',
    attrs: { dir: 'r', isContent: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'window',
    name: 'Window',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'window',
    attrs: {},
    fallback: 'fade',
    options: {
      orientation: attrEnumOption('horizontal', 'dir', { horizontal: null, vertical: 'vert' }),
    },
  },
  {
    key: 'orbit',
    name: 'Orbit',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'prism',
    attrs: { dir: 'r', isContent: '1', isInverted: '1' },
    fallback: 'fade',
    options: {
      direction: attrEnumOption('right', 'dir', CARDINAL_DIRS),
    },
  },
  {
    key: 'fly_through',
    name: 'Fly Through',
    category: 'dynamic_content',
    prefix: 'p14',
    element: 'flythrough',
    attrs: {},
    fallback: 'fade',
    options: {
      direction: attrEnumOption('in', 'dir', { in: null, out: 'out' }),
      bounce: boolAttrOption(false, 'hasBounce'),
    },
  },
];

interface AliasTarget {
  readonly canonicalKey: string;
  readonly defaultOptions?: Readonly<Record<string, string | boolean>>;
}

const TRANSITION_ALIASES: Readonly<Record<string, AliasTarget>> = {
  // Legacy PowerPoint aliases
  strips: { canonicalKey: 'wipe', defaultOptions: { direction: 'right' } },
  circle: { canonicalKey: 'shape', defaultOptions: { shape: 'circle' } },
  diamond: { canonicalKey: 'shape', defaultOptions: { shape: 'diamond' } },
  plus: { canonicalKey: 'shape', defaultOptions: { shape: 'plus' } },
  newsflash: { canonicalKey: 'flash' },
  pull: { canonicalKey: 'uncover' },
  wedge: { canonicalKey: 'clock', defaultOptions: { style: 'wedge' } },
  wheel: { canonicalKey: 'clock', defaultOptions: { style: 'clockwise' } },
  // OOXML element / preset camelCase aliases
  random_bar: { canonicalKey: 'random_bars' },
  randombar: { canonicalKey: 'random_bars' },
  checker: { canonicalKey: 'checkerboard' },
  ferris: { canonicalKey: 'ferris_wheel' },
  flythrough: { canonicalKey: 'fly_through' },
  peeloff: { canonicalKey: 'peel_off' },
  fallover: { canonicalKey: 'fall_over' },
  page_curl_single: { canonicalKey: 'page_curl', defaultOptions: { pages: 'single' } },
  pagecurlsingle: { canonicalKey: 'page_curl', defaultOptions: { pages: 'single' } },
  page_curl_double: { canonicalKey: 'page_curl', defaultOptions: { pages: 'double' } },
  pagecurldouble: { canonicalKey: 'page_curl', defaultOptions: { pages: 'double' } },
  prism: { canonicalKey: 'cube' },
  warp: { canonicalKey: 'zoom' },
};

const SPEC_BY_KEY = new Map<string, InternalTransitionSpec>();
const ALIASES_BY_KEY = new Map<string, string[]>();

for (const spec of NATIVE_TRANSITION_SPECS) {
  SPEC_BY_KEY.set(spec.key, spec);
  ALIASES_BY_KEY.set(spec.key, []);
}
for (const [alias, target] of Object.entries(TRANSITION_ALIASES)) {
  ALIASES_BY_KEY.get(target.canonicalKey)?.push(alias);
}

const PUBLIC_TRANSITION_LIST: readonly TransitionDefinition[] = NATIVE_TRANSITION_SPECS.map((spec) => ({
  key: spec.key,
  name: spec.name,
  category: spec.category,
  prefix: spec.prefix,
  element: spec.element,
  attrs: spec.attrs,
  ...(spec.fallback ? { fallback: spec.fallback } : {}),
  aliases: ALIASES_BY_KEY.get(spec.key) ?? [],
  optionKeys: Object.keys(spec.options ?? {}),
}));

const DEFINITION_BY_KEY = new Map<string, TransitionDefinition>(
  PUBLIC_TRANSITION_LIST.map((def) => [def.key, def]),
);

function normalizeTransitionToken(raw: string): string {
  return raw
    .trim()
    .replace(/([a-z0-9])([A-Z])/g, '$1_$2')
    .toLowerCase()
    .replace(/[\s-]+/g, '_')
    .replace(/[^a-z0-9_]/g, '');
}

/**
 * Lists all 48 PowerPoint-native slide transitions (12 subtle, 29 exciting,
 * 7 dynamic_content), optionally filtered by gallery category.
 */
export function listSupportedTransitions(
  category?: TransitionCategory,
): readonly TransitionDefinition[] {
  if (!category) {
    return PUBLIC_TRANSITION_LIST;
  }
  return PUBLIC_TRANSITION_LIST.filter((t) => t.category === category);
}

/**
 * Resolves a canonical transition key, display name, camelCase/kebab-case identifier,
 * OOXML tag name, or legacy alias into its canonical `TransitionDefinition` and default options.
 */
export function resolveTransitionEffect(nameOrAlias: string): ResolvedTransitionEffect | null {
  if (!nameOrAlias || !nameOrAlias.trim()) {
    return null;
  }
  const token = normalizeTransitionToken(nameOrAlias);
  if (DEFINITION_BY_KEY.has(token)) {
    return {
      definition: DEFINITION_BY_KEY.get(token)!,
      defaultOptions: {},
    };
  }
  const aliasHit = TRANSITION_ALIASES[token];
  if (aliasHit) {
    const def = DEFINITION_BY_KEY.get(aliasHit.canonicalKey);
    if (def) {
      return {
        definition: def,
        defaultOptions: aliasHit.defaultOptions ?? {},
      };
    }
  }
  return null;
}

function secondsToMs(sec: number, label: string, allowZero: boolean): number {
  if (!Number.isFinite(sec) || sec < 0 || (!allowZero && sec <= 0)) {
    throw new Error(`Invalid ${label}: ${sec}`);
  }
  const ms = Math.round(sec * 1000);
  if (ms > MAX_OOXML_MS) {
    throw new Error(`${label} exceeds OOXML millisecond range: ${ms}`);
  }
  return allowZero ? ms : Math.max(1, ms);
}

function formatTransitionAttrs(opts: {
  readonly durationMs?: number;
  readonly declareP14: boolean;
  readonly advanceOnClick?: boolean;
  readonly advanceAfterMs?: number;
}): string {
  const attrs: string[] = [];
  if (opts.durationMs !== undefined) {
    attrs.push(`p14:dur="${opts.durationMs}"`);
  }
  if (opts.declareP14) {
    attrs.push(`xmlns:p14="${P14_NS}"`);
  }
  if (opts.advanceOnClick !== undefined) {
    attrs.push(`advClick="${opts.advanceOnClick ? '1' : '0'}"`);
  }
  if (opts.advanceAfterMs !== undefined) {
    attrs.push(`advTm="${opts.advanceAfterMs}"`);
  }
  return attrs.length > 0 ? ` ${attrs.join(' ')}` : '';
}

function formatElementAttrs(attrs: Readonly<Record<string, string>>): string {
  const entries = Object.entries(attrs);
  if (entries.length === 0) return '';
  return ' ' + entries.map(([k, v]) => `${k}="${escapeXmlAttr(v)}"`).join(' ');
}

function applyTransitionOptions(
  spec: InternalTransitionSpec,
  options: Readonly<Record<string, string | boolean>>,
): {
  readonly prefix: TransitionPrefix;
  readonly element: string;
  readonly attrs: Record<string, string>;
  readonly fallback: string;
} {
  let prefix: TransitionPrefix = spec.prefix;
  let element = spec.element;
  const attrs: Record<string, string> = { ...spec.attrs };
  let fallback = spec.fallback ?? 'fade';

  if (spec.options) {
    const effectiveOptions: Record<string, string | boolean> = {};
    for (const [optName, optSpec] of Object.entries(spec.options)) {
      effectiveOptions[optName] = optSpec.defaultValue;
    }
    for (const [optName, optVal] of Object.entries(options)) {
      effectiveOptions[optName] = optVal;
    }
    for (const [optName, optVal] of Object.entries(effectiveOptions)) {
      const optSpec = spec.options[optName];
      if (!optSpec) continue;
      const key = typeof optVal === 'boolean' ? String(optVal) : normalizeTransitionToken(String(optVal));
      const override = optSpec.values[key];
      if (!override) continue;
      if (override.prefix) prefix = override.prefix;
      if (override.element) element = override.element;
      if (override.removeAttrs) {
        for (const attr of override.removeAttrs) {
          delete attrs[attr];
        }
      }
      if (override.attrs) {
        Object.assign(attrs, override.attrs);
      }
      if (override.fallback) {
        fallback = override.fallback;
      }
    }
  }

  return { prefix, element, attrs, fallback };
}

/**
 * Generates an ECMA-376 `<p:transition>` or `<mc:AlternateContent>` (`p14:` / `p15:` / `p159:morph`)
 * XML fragment for a slide transition specification. Returns `null` when no visual transition or
 * slide-advance timing is configured.
 */
export function buildSlideTransitionXml(
  transitionSpec: SlideTransitionInput | null | undefined,
): string | null {
  if (!transitionSpec) {
    return null;
  }

  const rawEffect = (transitionSpec.effect ?? '').trim();
  const isNone = !rawEffect || rawEffect.toLowerCase() === 'none';

  const advanceAfterMs =
    transitionSpec.advanceAfterSec !== undefined
      ? secondsToMs(transitionSpec.advanceAfterSec, 'transition advanceAfterSec', true)
      : undefined;
  const advanceOnClick = transitionSpec.advanceOnClick;

  if (isNone) {
    if (advanceAfterMs === undefined && advanceOnClick === undefined) {
      return null;
    }
    const attrs = formatTransitionAttrs({
      declareP14: false,
      advanceOnClick,
      advanceAfterMs,
    });
    return `<p:transition${attrs}/>`;
  }

  const resolved = resolveTransitionEffect(rawEffect);
  if (!resolved) {
    throw new Error(`Unsupported PowerPoint slide transition effect: "${rawEffect}"`);
  }

  const spec = SPEC_BY_KEY.get(resolved.definition.key)!;
  const mergedOptions: Record<string, string | boolean> = {
    ...resolved.defaultOptions,
    ...(transitionSpec.effectOptions ?? {}),
  };
  const applied = applyTransitionOptions(spec, mergedOptions);
  const durationSec = transitionSpec.durationSec ?? DEFAULT_TRANSITION_DURATION_SEC;
  const durationMs = secondsToMs(durationSec, 'transition durationSec', false);

  const effectAttrsStr = formatElementAttrs(applied.attrs);

  if (applied.prefix === 'p') {
    const transAttrs = formatTransitionAttrs({
      durationMs,
      declareP14: true,
      advanceOnClick,
      advanceAfterMs,
    });
    return (
      `<p:transition${transAttrs}>` +
      `<p:${applied.element}${effectAttrsStr}/>` +
      `</p:transition>`
    );
  }

  // Modern p14 / p15 / p159 transition wrapped in MCE AlternateContent with OOXML 2006 fallback
  const choiceNs = TRANSITION_NS_BY_PREFIX[applied.prefix];
  const choiceTransAttrs = formatTransitionAttrs({
    durationMs,
    declareP14: applied.prefix !== 'p14',
    advanceOnClick,
    advanceAfterMs,
  });

  const fallbackSpec = SPEC_BY_KEY.get(applied.fallback) ?? SPEC_BY_KEY.get('fade')!;
  const fallbackTransAttrs = formatTransitionAttrs({
    declareP14: false,
    advanceOnClick,
    advanceAfterMs,
  });
  const fallbackEffectAttrs = formatElementAttrs(fallbackSpec.attrs);

  return (
    `<mc:AlternateContent xmlns:mc="${MC_NS}">` +
    `<mc:Choice xmlns:${applied.prefix}="${choiceNs}" Requires="${applied.prefix}">` +
    `<p:transition${choiceTransAttrs}>` +
    `<${applied.prefix}:${applied.element}${effectAttrsStr}/>` +
    `</p:transition>` +
    `</mc:Choice>` +
    `<mc:Fallback>` +
    `<p:transition${fallbackTransAttrs}>` +
    `<p:${fallbackSpec.element}${fallbackEffectAttrs}/>` +
    `</p:transition>` +
    `</mc:Fallback>` +
    `</mc:AlternateContent>`
  );
}
