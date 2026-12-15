import { DOMParser, XMLSerializer, type Document, type Element, type Node } from '@xmldom/xmldom';
import type { ObjectAnimationSpec } from '@re-ppt-master/script-api';
import { normalizeHex6, readCompilerAssetUtf8 } from '../types.js';

const PML_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const DML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const MAX_OOXML_MS = 4_294_967_295;

export type AnimationCategory = 'entrance' | 'emphasis' | 'path' | 'exit';
export type AnimationTrigger = 'on-click' | 'with-previous' | 'after-previous';
export type AnimationPresetClass = 'entr' | 'emph' | 'path' | 'exit';

export interface SlideAnimationInput extends ObjectAnimationSpec {
  readonly effectOptions?: Readonly<Record<string, string | number | boolean>>;
}

export type AnimationTargetsMap =
  | ReadonlyMap<string, number | readonly number[]>
  | Readonly<Record<string, number | readonly number[]>>;

interface RawEffectOptionSpec {
  readonly type: 'enum' | 'number' | 'string' | 'boolean' | 'color';
  readonly default?: string | number | boolean;
  readonly required?: boolean;
  readonly values?: Readonly<Record<string, string>>;
}

interface RawAnimationPresetEntry {
  readonly key: string;
  readonly name: string;
  readonly category: AnimationCategory;
  readonly mso_effect_id: number;
  readonly preset_id: number;
  readonly preset_subtype: number;
  readonly filter: string | null;
  readonly default_duration_ms: number | null;
  readonly duration_scalable: boolean;
  readonly row_xml: string;
  readonly effect_options?: Readonly<Record<string, RawEffectOptionSpec>>;
}

interface RawAnimationManifest {
  readonly version: number;
  readonly effects: readonly RawAnimationPresetEntry[];
}

export interface AnimationPresetInfo {
  readonly key: string;
  readonly name: string;
  readonly category: AnimationCategory;
  readonly msoEffectId: number;
  readonly presetId: number;
  readonly presetSubtype: number;
  readonly presetClass: AnimationPresetClass;
  readonly filter: string | null;
  readonly defaultDurationMs: number;
  readonly durationScalable: boolean;
  readonly effectOptionKeys: readonly string[];
}

export interface ResolvedAnimationPreset {
  readonly key: string;
  readonly name: string;
  readonly category: AnimationCategory;
  readonly msoEffectId: number;
  readonly presetId: number;
  readonly presetSubtype: number;
  readonly presetClass: AnimationPresetClass;
  readonly filter: string | null;
  readonly defaultDurationMs: number;
  readonly durationScalable: boolean;
  readonly defaultOptions: Readonly<Record<string, string | number | boolean>>;
  readonly rowXml: string;
  readonly effectOptions: Readonly<Record<string, RawEffectOptionSpec>>;
}

const PRESET_CLASS_BY_CATEGORY: Readonly<Record<AnimationCategory, AnimationPresetClass>> = {
  entrance: 'entr',
  emphasis: 'emph',
  path: 'path',
  exit: 'exit',
};

const TRIGGER_NODE_TYPES: Readonly<Record<AnimationTrigger, string>> = {
  'on-click': 'clickEffect',
  'with-previous': 'withEffect',
  'after-previous': 'afterEffect',
};

const ANIMATION_ALIASES: Readonly<Record<string, string>> = {
  appear: 'entrance_appear',
  fade: 'entrance_fade',
  fade_in: 'entrance_fade',
  fade_out: 'exit_fade',
  fly: 'entrance_fly',
  fly_in: 'entrance_fly',
  fly_out: 'exit_fly',
  fly_left: 'entrance_fly',
  fly_right: 'entrance_fly',
  fly_top: 'entrance_fly',
  fly_bottom: 'entrance_fly',
  cut: 'entrance_appear',
  zoom: 'entrance_zoom',
  zoom_in: 'entrance_zoom',
  zoom_out: 'exit_zoom',
  wipe: 'entrance_wipe',
  wipe_left: 'entrance_wipe',
  wipe_right: 'entrance_wipe',
  wipe_up: 'entrance_wipe',
  wipe_down: 'entrance_wipe',
  split: 'entrance_split',
  blinds: 'entrance_blinds',
  checkerboard: 'entrance_checkerboard',
  dissolve: 'entrance_dissolve',
  random_bars: 'entrance_random_bars',
  peek: 'entrance_peek',
  wheel: 'entrance_wheel',
  box: 'entrance_box',
  circle: 'entrance_circle',
  diamond: 'entrance_diamond',
  plus: 'entrance_plus',
  strips: 'entrance_strips',
  wedge: 'entrance_wedge',
  stretch: 'entrance_stretch',
  expand: 'entrance_expand',
  swivel: 'entrance_swivel',
  bounce: 'entrance_bounce',
  float_in: 'entrance_ascend',
  rise_up: 'entrance_rise_up',
  pulse: 'emphasis_flash_bulb',
  shimmer: 'emphasis_shimmer',
  spin: 'emphasis_spin',
  grow_shrink: 'emphasis_grow_shrink',
  teeter: 'emphasis_teeter',
};

const ANIMATION_ALIAS_OPTIONS: Readonly<
  Record<string, Readonly<Record<string, string | number | boolean>>>
> = {
  fly_left: { direction: 'left' },
  fly_right: { direction: 'right' },
  fly_top: { direction: 'up' },
  fly_bottom: { direction: 'down' },
  wipe_left: { direction: 'left' },
  wipe_right: { direction: 'right' },
  wipe_up: { direction: 'up' },
  wipe_down: { direction: 'down' },
  wheel: { amount: 4 },
};

interface CachedPresetRegistry {
  readonly list: readonly AnimationPresetInfo[];
  readonly byKey: ReadonlyMap<string, RawAnimationPresetEntry>;
  readonly byDisplayName: ReadonlyMap<string, string>;
}

let cachedRegistry: CachedPresetRegistry | null = null;

function loadPresetRegistry(): CachedPresetRegistry {
  if (cachedRegistry !== null) {
    return cachedRegistry;
  }
  const rawJson = readCompilerAssetUtf8('pptx_animation_presets.json');
  const manifest = JSON.parse(rawJson) as RawAnimationManifest;
  if (manifest.version !== 2 || !Array.isArray(manifest.effects)) {
    throw new Error('Invalid pptx_animation_presets.json manifest format');
  }

  const list: AnimationPresetInfo[] = [];
  const byKey = new Map<string, RawAnimationPresetEntry>();
  const byDisplayName = new Map<string, string>();

  const rawEffects = manifest.effects as readonly RawAnimationPresetEntry[];
  for (const entry of rawEffects) {
    byKey.set(entry.key, entry);
    const normalizedName = normalizeLookupToken(entry.name);
    if (!byDisplayName.has(normalizedName)) {
      byDisplayName.set(normalizedName, entry.key);
    }
    const catPrefixedName = normalizeLookupToken(`${entry.category}_${entry.name}`);
    if (!byDisplayName.has(catPrefixedName)) {
      byDisplayName.set(catPrefixedName, entry.key);
    }

    list.push({
      key: entry.key,
      name: entry.name,
      category: entry.category,
      msoEffectId: entry.mso_effect_id,
      presetId: entry.preset_id,
      presetSubtype: entry.preset_subtype,
      presetClass: PRESET_CLASS_BY_CATEGORY[entry.category],
      filter: entry.filter,
      defaultDurationMs: entry.default_duration_ms ?? 500,
      durationScalable: entry.duration_scalable,
      effectOptionKeys: Object.keys(entry.effect_options ?? {}),
    });
  }

  cachedRegistry = { list, byKey, byDisplayName };
  return cachedRegistry;
}

function normalizeLookupToken(raw: string): string {
  return raw
    .trim()
    .replace(/([a-z0-9])([A-Z])/g, '$1_$2')
    .toLowerCase()
    .replace(/[\s-]+/g, '_')
    .replace(/[^a-z0-9_]/g, '');
}

/**
 * Lists all 203 PowerPoint-native animation presets (53 entrance, 33 emphasis,
 * 64 motion paths, 53 exit), optionally filtered by category.
 */
export function listAnimationPresets(category?: AnimationCategory): readonly AnimationPresetInfo[] {
  const { list } = loadPresetRegistry();
  if (!category) {
    return list;
  }
  return list.filter((p) => p.category === category);
}

/**
 * Resolves a canonical preset key (e.g. `entrance_fade`, `emphasis_pulse`, `path_circle`,
 * `exit_fly`), legacy alias (`fade`, `fly_left`, `wipe_up`), kebab-case name, or display name
 * into its full preset record and default alias options. Returns `null` when unknown.
 */
export function resolveAnimationPreset(nameOrAlias: string): ResolvedAnimationPreset | null {
  if (!nameOrAlias || !nameOrAlias.trim()) {
    return null;
  }
  const registry = loadPresetRegistry();
  const token = normalizeLookupToken(nameOrAlias);

  let canonicalKey: string | undefined;
  let defaultOptions: Readonly<Record<string, string | number | boolean>> = {};

  if (registry.byKey.has(token)) {
    canonicalKey = token;
  } else if (token in ANIMATION_ALIASES) {
    canonicalKey = ANIMATION_ALIASES[token]!;
    defaultOptions = ANIMATION_ALIAS_OPTIONS[token] ?? {};
  } else if (registry.byDisplayName.has(token)) {
    canonicalKey = registry.byDisplayName.get(token);
  }

  if (!canonicalKey) {
    return null;
  }
  const entry = registry.byKey.get(canonicalKey);
  if (!entry) {
    return null;
  }

  return {
    key: entry.key,
    name: entry.name,
    category: entry.category,
    msoEffectId: entry.mso_effect_id,
    presetId: entry.preset_id,
    presetSubtype: entry.preset_subtype,
    presetClass: PRESET_CLASS_BY_CATEGORY[entry.category],
    filter: entry.filter,
    defaultDurationMs: entry.default_duration_ms ?? 500,
    durationScalable: entry.duration_scalable,
    defaultOptions,
    rowXml: entry.row_xml,
    effectOptions: entry.effect_options ?? {},
  };
}

// ============================================================================
// XML Row Instantiation & Timing Sequence Builder
// ============================================================================

const xmlParser = new DOMParser();
const xmlSerializer = new XMLSerializer();

function normalizeRowXmlPrefixes(rawXml: string): string {
  return rawXml
    .replace(/xmlns:ns0=/g, 'xmlns:p=')
    .replace(/<(\/?)ns0:/g, '<$1p:');
}

function getElementsByLocalName(root: Element, localName: string): Element[] {
  const result: Element[] = [];
  const walk = (node: Node): void => {
    if (node.nodeType === 1) {
      const el = node as Element;
      const elLocal = el.localName ?? el.nodeName.split(':').pop();
      if (elLocal === localName) {
        result.push(el);
      }
    }
    const children = node.childNodes;
    if (children) {
      for (let i = 0; i < children.length; i += 1) {
        walk(children[i]!);
      }
    }
  };
  walk(root);
  return result;
}

function findDirectChildByLocalName(parent: Element, localName: string): Element | null {
  const children = parent.childNodes;
  if (!children) return null;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.nodeType === 1) {
      const el = child as Element;
      const elLocal = el.localName ?? el.nodeName.split(':').pop();
      if (elLocal === localName) {
        return el;
      }
    }
  }
  return null;
}

function getDirectChildrenByLocalName(parent: Element, localName: string): Element[] {
  const result: Element[] = [];
  const children = parent.childNodes;
  if (!children) return result;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.nodeType === 1) {
      const el = child as Element;
      const elLocal = el.localName ?? el.nodeName.split(':').pop();
      if (elLocal === localName) {
        result.push(el);
      }
    }
  }
  return result;
}

function getCtnNumericDelay(ctn: Element): number {
  const stCondLst = findDirectChildByLocalName(ctn, 'stCondLst');
  if (!stCondLst) return 0;
  let maxDelay = 0;
  for (const cond of getDirectChildrenByLocalName(stCondLst, 'cond')) {
    const raw = cond.getAttribute('delay');
    if (raw && /^\d+$/.test(raw)) {
      maxDelay = Math.max(maxDelay, Number(raw));
    }
  }
  return maxDelay;
}

function getRowEffectiveDurationMs(row: Element): number | null {
  let maxEnd: number | null = null;
  for (const ctn of getElementsByLocalName(row, 'cTn')) {
    if (ctn === row) continue;
    const rawDur = ctn.getAttribute('dur');
    if (!rawDur || !/^\d+$/.test(rawDur)) continue;
    const end = getCtnNumericDelay(ctn) + Number(rawDur);
    maxEnd = maxEnd === null ? end : Math.max(maxEnd, end);
  }
  return maxEnd;
}

function scaleRowDuration(
  row: Element,
  baseDurationMs: number,
  requestedDurationMs: number,
): void {
  if (baseDurationMs <= 0 || requestedDurationMs <= 0 || baseDurationMs === requestedDurationMs) {
    return;
  }
  const ratio = requestedDurationMs / baseDurationMs;
  const allCtns = getElementsByLocalName(row, 'cTn');

  for (const ctn of allCtns) {
    if (ctn === row) continue;
    const rawDur = ctn.getAttribute('dur');
    if (rawDur && /^\d+$/.test(rawDur)) {
      const numericDur = Number(rawDur);
      ctn.setAttribute(
        'dur',
        numericDur === 1 ? '1' : String(Math.max(1, Math.round(numericDur * ratio))),
      );
    }
    const stCondLst = findDirectChildByLocalName(ctn, 'stCondLst');
    if (stCondLst) {
      for (const cond of getDirectChildrenByLocalName(stCondLst, 'cond')) {
        const rawDelay = cond.getAttribute('delay');
        if (rawDelay && /^\d+$/.test(rawDelay)) {
          cond.setAttribute('delay', String(Math.round(Number(rawDelay) * ratio)));
        }
      }
    }
  }

  const actualDuration = getRowEffectiveDurationMs(row);
  if (actualDuration === null || actualDuration === requestedDurationMs) {
    return;
  }

  for (const ctn of allCtns) {
    if (ctn === row) continue;
    const rawDur = ctn.getAttribute('dur');
    if (!rawDur || !/^\d+$/.test(rawDur)) continue;
    let delay = getCtnNumericDelay(ctn);
    if (delay + Number(rawDur) !== actualDuration) continue;
    if (delay >= requestedDurationMs) {
      const stCondLst = findDirectChildByLocalName(ctn, 'stCondLst');
      if (stCondLst) {
        const numericConds = getDirectChildrenByLocalName(stCondLst, 'cond').filter((c) => {
          const d = c.getAttribute('delay');
          return d !== null && /^\d+$/.test(d);
        });
        const lastCond = numericConds[numericConds.length - 1];
        if (lastCond) {
          lastCond.setAttribute('delay', String(Math.max(0, requestedDurationMs - 1)));
          delay = getCtnNumericDelay(ctn);
        }
      }
    }
    ctn.setAttribute('dur', String(Math.max(1, requestedDurationMs - delay)));
  }
}

function applyContinuousOption(
  doc: Document,
  row: Element,
  presetKey: string,
  name: string,
  value: string | number | boolean,
): void {
  if (name === 'amount' && presetKey === 'emphasis_spin') {
    const rots = getElementsByLocalName(row, 'animRot');
    if (rots[0]) {
      rots[0].setAttribute('by', String(Math.round(Number(value) * 60_000)));
    }
    return;
  }
  if (name === 'amount' && presetKey === 'emphasis_transparency') {
    for (const setEl of getElementsByLocalName(row, 'set')) {
      const attrs = getElementsByLocalName(setEl, 'attrName').map((a) => (a.textContent ?? '').trim());
      if (!attrs.includes('style.opacity')) continue;
      const strVal = getElementsByLocalName(setEl, 'strVal')[0];
      if (strVal) {
        const opacity = Math.max(0, Math.min(1, 1 - Number(value)));
        strVal.setAttribute('val', String(Number(opacity.toFixed(6))));
      }
    }
    return;
  }
  if (name === 'color') {
    const hex = normalizeHex6(String(value));
    const colorTags = new Set(['srgbClr', 'schemeClr', 'hslClr', 'scrgbClr', 'sysClr', 'prstClr']);
    const walkReplace = (parent: Element): void => {
      const children = parent.childNodes;
      if (!children) return;
      for (let i = 0; i < children.length; i += 1) {
        const child = children[i]!;
        if (child.nodeType !== 1) continue;
        const el = child as Element;
        const local = el.localName ?? el.nodeName.split(':').pop() ?? '';
        if (colorTags.has(local)) {
          const replacement = doc.createElementNS(DML_NS, 'a:srgbClr');
          replacement.setAttribute('val', hex);
          parent.replaceChild(replacement, el);
        } else {
          walkReplace(el);
        }
      }
    };
    walkReplace(row);
    return;
  }
  if (name === 'font_name') {
    for (const setEl of getElementsByLocalName(row, 'set')) {
      const attrs = getElementsByLocalName(setEl, 'attrName').map((a) => (a.textContent ?? '').trim());
      if (!attrs.includes('style.fontFamily')) continue;
      const strVal = getElementsByLocalName(setEl, 'strVal')[0];
      if (strVal) {
        strVal.setAttribute('val', String(value));
      }
    }
    return;
  }
  if (name === 'relative') {
    const motion = getElementsByLocalName(row, 'animMotion')[0];
    if (motion) {
      motion.setAttribute('pathEditMode', value ? 'relative' : 'fixed');
    }
    return;
  }
  if (name === 'size') {
    const scale = getElementsByLocalName(row, 'animScale')[0];
    if (scale) {
      const amount = String(Math.round(Number(value) * 1000));
      let toEl = findDirectChildByLocalName(scale, 'to');
      if (!toEl) {
        toEl = doc.createElementNS(PML_NS, 'p:to');
        scale.appendChild(toEl);
      }
      toEl.setAttribute('x', amount);
      toEl.setAttribute('y', amount);
    }
  }
}

interface NormalizedAnimTarget {
  readonly spid: number;
  readonly resolved: ResolvedAnimationPreset;
  readonly trigger: AnimationTrigger;
  readonly durationMs: number;
  readonly delayMs: number;
  readonly effectOptions: Readonly<Record<string, string | number | boolean>>;
}

function instantiatePresetRowXml(
  target: NormalizedAnimTarget,
  rowId: number,
  firstBehaviorId: number,
): { readonly rowXml: string; readonly nextId: number } {
  const { resolved, effectOptions } = target;
  let selectedRowXml = resolved.rowXml;

  // Apply enum option XML variant first
  for (const [optName, optVal] of Object.entries(effectOptions)) {
    const optSpec = resolved.effectOptions[optName];
    if (optSpec && optSpec.type === 'enum' && optSpec.values) {
      const variant = optSpec.values[String(optVal)];
      if (variant) {
        selectedRowXml = variant;
      }
    }
  }

  const normalizedSource = normalizeRowXmlPrefixes(selectedRowXml);
  const doc = xmlParser.parseFromString(normalizedSource, 'application/xml');
  const row = doc.documentElement;
  if (!row) {
    throw new Error(`Failed to parse row_xml for animation preset "${resolved.key}"`);
  }

  // Apply continuous options
  for (const [optName, optVal] of Object.entries(effectOptions)) {
    const optSpec = resolved.effectOptions[optName];
    if (optSpec && optSpec.type !== 'enum') {
      applyContinuousOption(doc, row, resolved.key, optName, optVal);
    }
  }

  // Update root cTn id, nodeType, and start delay
  row.setAttribute('id', String(rowId));
  row.setAttribute('nodeType', TRIGGER_NODE_TYPES[target.trigger]);

  let stCondLst = findDirectChildByLocalName(row, 'stCondLst');
  if (!stCondLst) {
    stCondLst = doc.createElementNS(PML_NS, 'p:stCondLst');
    row.insertBefore(stCondLst, row.firstChild);
  }
  const directConds = getDirectChildrenByLocalName(stCondLst, 'cond');
  if (directConds[0]) {
    // Clear existing attributes and set numeric delay
    while (directConds[0].attributes.length > 0) {
      directConds[0].removeAttribute(directConds[0].attributes[0]!.name);
    }
    directConds[0].setAttribute('delay', String(target.delayMs));
  } else {
    const cond = doc.createElementNS(PML_NS, 'p:cond');
    cond.setAttribute('delay', String(target.delayMs));
    stCondLst.appendChild(cond);
  }

  // Scale duration if preset supports duration scaling
  if (resolved.durationScalable) {
    scaleRowDuration(row, resolved.defaultDurationMs, target.durationMs);
  }

  // Renumber all descendant cTn ids sequentially
  let nextId = firstBehaviorId;
  for (const ctn of getElementsByLocalName(row, 'cTn')) {
    if (ctn === row) continue;
    ctn.setAttribute('id', String(nextId));
    nextId += 1;
  }

  // Rebind every spTgt spid to the target shape's actual spid
  for (const spTgt of getElementsByLocalName(row, 'spTgt')) {
    spTgt.setAttribute('spid', String(target.spid));
  }

  let serialized = xmlSerializer.serializeToString(row);
  // Strip redundant xmlns:p / xmlns:a declared at root of row_xml since <p:sld> owns them
  serialized = serialized
    .replace(/\s+xmlns:p="http:\/\/schemas\.openxmlformats\.org\/presentationml\/2006\/main"/g, '')
    .replace(/\s+xmlns:a="http:\/\/schemas\.openxmlformats\.org\/drawingml\/2006\/main"/g, '');

  return { rowXml: serialized, nextId };
}

function lookupTargetSpids(
  animTargetsMap: AnimationTargetsMap,
  elementId: string,
): number[] {
  const raw =
    animTargetsMap instanceof Map
      ? animTargetsMap.get(elementId)
      : (animTargetsMap as Readonly<Record<string, number | readonly number[]>>)[elementId];
  if (raw === undefined) {
    return [];
  }
  const arr = Array.isArray(raw) ? raw : [raw];
  return arr.filter((id): id is number => Number.isInteger(id) && id > 0);
}

function secondsToMs(sec: number | undefined, fallbackMs: number, allowZero: boolean): number {
  if (sec === undefined || !Number.isFinite(sec)) {
    return fallbackMs;
  }
  if (sec < 0 || (!allowZero && sec <= 0)) {
    throw new Error(`Invalid animation timing value: ${sec}`);
  }
  const ms = Math.round(sec * 1000);
  if (ms > MAX_OOXML_MS) {
    throw new Error(`Animation timing exceeds OOXML millisecond ceiling: ${ms}`);
  }
  return allowZero ? ms : Math.max(1, ms);
}

/**
 * Generates an ECMA-376 `<p:timing>` XML fragment for a slide from a list of
 * `ObjectAnimationSpec` entries and a map of `elementId -> spid` (or `spid[]`).
 * Returns `null` when no animations match any target shape ID.
 */
export function buildSlideTimingXml(
  animations: readonly SlideAnimationInput[],
  animTargetsMap: AnimationTargetsMap,
): string | null {
  if (!animations || animations.length === 0) {
    return null;
  }

  const normalizedTargets: NormalizedAnimTarget[] = [];

  for (const spec of animations) {
    const spids = lookupTargetSpids(animTargetsMap, spec.elementId);
    if (spids.length === 0) {
      continue;
    }
    const resolved = resolveAnimationPreset(spec.preset);
    if (!resolved) {
      throw new Error(`Unknown PowerPoint animation preset: "${spec.preset}"`);
    }
    const trigger: AnimationTrigger = spec.trigger ?? 'after-previous';
    const durationMs = secondsToMs(spec.durationSec, resolved.defaultDurationMs, false);
    const delayMs = secondsToMs(spec.delaySec, 0, true);
    const mergedOptions: Record<string, string | number | boolean> = {
      ...resolved.defaultOptions,
      ...(spec.effectOptions ?? {}),
    };

    spids.forEach((spid, idx) => {
      normalizedTargets.push({
        spid,
        resolved,
        trigger: idx === 0 ? trigger : 'with-previous',
        durationMs,
        delayMs: idx === 0 ? delayMs : 0,
        effectOptions: mergedOptions,
      });
    });
  }

  if (normalizedTargets.length === 0) {
    return null;
  }

  // Compute start offsets inside each click group
  const offsets: number[] = [];
  let beatStartMs = 0;
  let timelineEndMs = 0;
  for (const target of normalizedTargets) {
    if (target.trigger === 'on-click') {
      beatStartMs = 0;
      timelineEndMs = 0;
    } else if (target.trigger === 'after-previous') {
      beatStartMs = timelineEndMs;
    }
    const startMs = beatStartMs + target.delayMs;
    offsets.push(startMs);
    const playbackMs = target.resolved.durationScalable
      ? target.durationMs
      : target.resolved.defaultDurationMs;
    timelineEndMs = Math.max(timelineEndMs, startMs + playbackMs);
  }

  // Partition into click groups
  type EntryWithOffset = { readonly target: NormalizedAnimTarget; readonly offsetMs: number };
  const groups: EntryWithOffset[][] = [];
  for (let i = 0; i < normalizedTargets.length; i += 1) {
    const entry: EntryWithOffset = { target: normalizedTargets[i]!, offsetMs: offsets[i]! };
    if (groups.length === 0 || entry.target.trigger === 'on-click') {
      groups.push([]);
    }
    groups[groups.length - 1]!.push(entry);
  }

  let nextId = 3;
  const renderedGroups: string[] = [];

  for (const group of groups) {
    const groupId = nextId;
    nextId += 1;
    const first = group[0]!.target;
    const groupConditions =
      first.trigger === 'on-click'
        ? '<p:cond delay="indefinite"/>'
        : '<p:cond delay="indefinite"/><p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>';

    const beats: EntryWithOffset[][] = [];
    for (const entry of group) {
      if (beats.length === 0 || entry.target.trigger !== 'with-previous') {
        beats.push([]);
      }
      beats[beats.length - 1]!.push(entry);
    }

    const renderedBeats: string[] = [];
    for (const beat of beats) {
      const wrapperId = nextId;
      nextId += 1;
      const leader = beat[0]!;
      const wrapperOffsetMs = Math.max(0, leader.offsetMs - leader.target.delayMs);
      const renderedRows: string[] = [];

      for (const entry of beat) {
        const rowId = nextId;
        const result = instantiatePresetRowXml(entry.target, rowId, rowId + 1);
        nextId = result.nextId;
        renderedRows.push(`<p:par>${result.rowXml}</p:par>`);
      }

      renderedBeats.push(
        `<p:par>` +
          `<p:cTn id="${wrapperId}" fill="hold">` +
          `<p:stCondLst><p:cond delay="${wrapperOffsetMs}"/></p:stCondLst>` +
          `<p:childTnLst>${renderedRows.join('')}</p:childTnLst>` +
          `</p:cTn>` +
          `</p:par>`,
      );
    }

    renderedGroups.push(
      `<p:par>` +
        `<p:cTn id="${groupId}" fill="hold">` +
        `<p:stCondLst>${groupConditions}</p:stCondLst>` +
        `<p:childTnLst>${renderedBeats.join('')}</p:childTnLst>` +
        `</p:cTn>` +
        `</p:par>`,
    );
  }

  return (
    `<p:timing>` +
    `<p:tnLst>` +
    `<p:par>` +
    `<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">` +
    `<p:childTnLst>` +
    `<p:seq concurrent="1" nextAc="seek">` +
    `<p:cTn id="2" dur="indefinite" nodeType="mainSeq">` +
    `<p:childTnLst>${renderedGroups.join('')}</p:childTnLst>` +
    `</p:cTn>` +
    `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>` +
    `<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>` +
    `</p:seq>` +
    `</p:childTnLst>` +
    `</p:cTn>` +
    `</p:par>` +
    `</p:tnLst>` +
    `</p:timing>`
  );
}
