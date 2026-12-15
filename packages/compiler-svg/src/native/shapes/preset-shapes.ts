import { DOMParser, type Element, type Node } from '@xmldom/xmldom';
import { ANGLE_UNITS_PER_DEG, escapeXmlAttr, readCompilerAssetUtf8 } from '../types.js';

export const EXPECTED_PRESET_SHAPE_COUNT = 187;
export const OOXML_COORDINATE_MIN = -27_273_042_329_600;
export const OOXML_COORDINATE_MAX = 27_273_042_316_900;
export const OOXML_LINE_WIDTH_MAX = 20_116_800;

const FULL_CIRCLE = 360 * ANGLE_UNITS_PER_DEG;

export const CONNECTOR_PRESET_SHAPE_NAMES: ReadonlySet<string> = new Set([
  'line',
  'lineInv',
  'straightConnector1',
  'bentConnector2',
  'bentConnector3',
  'bentConnector4',
  'bentConnector5',
  'curvedConnector2',
  'curvedConnector3',
  'curvedConnector4',
  'curvedConnector5',
]);

export interface PresetGuideDefinition {
  readonly name: string;
  readonly formula: string;
}

export interface PresetTextRectExpression {
  readonly l: string;
  readonly t: string;
  readonly r: string;
  readonly b: string;
}

export interface PresetShapeDefinition {
  readonly name: string;
  readonly avLst: readonly PresetGuideDefinition[];
  readonly gdLst: readonly PresetGuideDefinition[];
  readonly textRect: PresetTextRectExpression | null;
  readonly pathCount: number;
}

export interface EvaluatedTextRect {
  readonly l: number;
  readonly t: number;
  readonly r: number;
  readonly b: number;
}

export interface EvaluatedPresetGeometry {
  readonly name: string;
  readonly widthEmu: number;
  readonly heightEmu: number;
  readonly avLst: Readonly<Record<string, number>>;
  readonly gdLst: Readonly<Record<string, number>>;
  readonly textRect: EvaluatedTextRect | null;
  readonly pathCount: number;
}

const OPERATOR_ARITY: Readonly<Record<string, number>> = {
  val: 1,
  '*/': 3,
  '+-': 3,
  '+/': 3,
  '?:': 3,
  abs: 1,
  at2: 2,
  cat2: 3,
  cos: 2,
  max: 2,
  min: 2,
  mod: 3,
  pin: 3,
  sat2: 3,
  sin: 2,
  sqrt: 1,
  tan: 2,
};

const DIMENSION_GUIDE_RE = /^(wd|hd|ssd)([1-9][0-9]*)$/;
const ANGLE_GUIDE_RE = /^(?:(\d+))?cd([1-9][0-9]*)$/;
const NUMERIC_LITERAL_RE = /^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$/;

interface PresetCatalogCache {
  readonly names: readonly string[];
  readonly nameSet: ReadonlySet<string>;
  readonly definitions: ReadonlyMap<string, PresetShapeDefinition>;
}

let cachedCatalog: PresetCatalogCache | null = null;

function isElement(node: Node | null | undefined): node is Element {
  return Boolean(node && node.nodeType === 1);
}

function localNameOf(el: Element): string {
  const local = el.localName;
  if (local) return local;
  const tag = el.tagName || el.nodeName || '';
  const idx = tag.indexOf(':');
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

function directChildElements(parent: Element | null | undefined): Element[] {
  if (!parent || !parent.childNodes) return [];
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (isElement(child)) {
      out.push(child);
    }
  }
  return out;
}

function findDirectChildByLocalName(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (isElement(child) && localNameOf(child) === localName) {
      return child;
    }
  }
  return null;
}

function parseGuideList(container: Element | null): PresetGuideDefinition[] {
  if (!container) return [];
  const guides: PresetGuideDefinition[] = [];
  for (const child of directChildElements(container)) {
    if (localNameOf(child) !== 'gd') continue;
    const name = child.getAttribute('name')?.trim();
    const formula = child.getAttribute('fmla')?.trim();
    if (name && formula) {
      guides.push({ name, formula });
    }
  }
  return guides;
}

function parsePresetCatalog(): PresetCatalogCache {
  if (cachedCatalog) {
    return cachedCatalog;
  }

  const rawNames = readCompilerAssetUtf8('shape_type_values.txt');
  const names = rawNames
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0 && !line.startsWith('#'));

  if (names.length !== EXPECTED_PRESET_SHAPE_COUNT) {
    throw new Error(
      `Expected ${EXPECTED_PRESET_SHAPE_COUNT} ST_ShapeType preset names, found ${names.length}`,
    );
  }
  const nameSet = new Set(names);
  if (nameSet.size !== names.length) {
    throw new Error('Duplicate preset shape names in shape_type_values.txt');
  }

  const rawXml = readCompilerAssetUtf8('presetShapeDefinitions.xml');
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawXml, 'application/xml');
  const root = doc.documentElement;
  if (!root) {
    throw new Error('Failed to parse presetShapeDefinitions.xml: missing root element');
  }

  const definitions = new Map<string, PresetShapeDefinition>();
  for (const shapeEl of directChildElements(root)) {
    const shapeName = localNameOf(shapeEl);
    if (!shapeName) continue;

    const avLst = parseGuideList(findDirectChildByLocalName(shapeEl, 'avLst'));
    const gdLst = parseGuideList(findDirectChildByLocalName(shapeEl, 'gdLst'));
    const rectEl = findDirectChildByLocalName(shapeEl, 'rect');
    let textRect: PresetTextRectExpression | null = null;
    if (rectEl) {
      const l = rectEl.getAttribute('l')?.trim() ?? 'l';
      const t = rectEl.getAttribute('t')?.trim() ?? 't';
      const r = rectEl.getAttribute('r')?.trim() ?? 'r';
      const b = rectEl.getAttribute('b')?.trim() ?? 'b';
      textRect = { l, t, r, b };
    }
    const pathLstEl = findDirectChildByLocalName(shapeEl, 'pathLst');
    const pathCount = pathLstEl
      ? directChildElements(pathLstEl).filter((el) => localNameOf(el) === 'path').length
      : 0;

    definitions.set(shapeName, {
      name: shapeName,
      avLst,
      gdLst,
      textRect,
      pathCount,
    });
  }

  for (const expectedName of names) {
    if (!definitions.has(expectedName)) {
      throw new Error(
        `Preset shape "${expectedName}" listed in shape_type_values.txt is missing from presetShapeDefinitions.xml`,
      );
    }
  }

  cachedCatalog = { names, nameSet, definitions };
  return cachedCatalog;
}

/**
 * Returns all 187 official ECMA-376 `ST_ShapeType` preset geometry names.
 */
export function listPresetShapeNames(): readonly string[] {
  return parsePresetCatalog().names;
}

/**
 * Checks whether `name` is one of the 187 official OOXML DrawingML `ST_ShapeType` names.
 */
export function isValidPresetShapeName(name: string): boolean {
  return parsePresetCatalog().nameSet.has(name);
}

/**
 * Returns the parsed preset geometry definition for `name`, or `undefined` if unknown.
 */
export function getPresetShapeDefinition(name: string): PresetShapeDefinition | undefined {
  return parsePresetCatalog().definitions.get(name);
}

/**
 * Builds the standard DrawingML built-in guide map for a shape frame in EMU.
 */
export function buildBuiltinGuides(
  widthEmu: number,
  heightEmu: number,
  leftEmu = 0,
  topEmu = 0,
): Record<string, number> {
  if (!Number.isFinite(widthEmu) || !Number.isFinite(heightEmu) || widthEmu < 0 || heightEmu < 0) {
    throw new RangeError(
      `Preset shape widthEmu/heightEmu must be finite and >= 0, got (${widthEmu}, ${heightEmu})`,
    );
  }
  const shortSide = Math.min(widthEmu, heightEmu);
  const longSide = Math.max(widthEmu, heightEmu);
  const guides: Record<string, number> = {
    l: leftEmu,
    t: topEmu,
    r: leftEmu + widthEmu,
    b: topEmu + heightEmu,
    w: widthEmu,
    h: heightEmu,
    hc: leftEmu + widthEmu / 2,
    vc: topEmu + heightEmu / 2,
    ss: shortSide,
    ls: longSide,
    cd2: FULL_CIRCLE / 2,
    cd3: FULL_CIRCLE / 3,
    cd4: FULL_CIRCLE / 4,
    cd8: FULL_CIRCLE / 8,
    '3cd4': (FULL_CIRCLE * 3) / 4,
    '3cd8': (FULL_CIRCLE * 3) / 8,
    '5cd8': (FULL_CIRCLE * 5) / 8,
    '7cd8': (FULL_CIRCLE * 7) / 8,
  };
  for (const divisor of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) {
    guides[`wd${divisor}`] = widthEmu / divisor;
    guides[`hd${divisor}`] = heightEmu / divisor;
    guides[`ssd${divisor}`] = shortSide / divisor;
  }
  return guides;
}

function resolveGuideToken(token: string, guides: Readonly<Record<string, number>>): number {
  const trimmed = token.trim();
  if (!trimmed) {
    throw new Error('DrawingML guide token must not be empty');
  }
  if (NUMERIC_LITERAL_RE.test(trimmed)) {
    const num = Number(trimmed);
    if (!Number.isFinite(num)) {
      throw new Error(`DrawingML literal "${trimmed}" is not finite`);
    }
    return num;
  }
  const direct = guides[trimmed];
  if (direct !== undefined) {
    if (!Number.isFinite(direct)) {
      throw new Error(`DrawingML guide "${trimmed}" has non-finite value`);
    }
    return direct;
  }

  const dimMatch = DIMENSION_GUIDE_RE.exec(trimmed);
  if (dimMatch) {
    const family = dimMatch[1]!;
    const divisor = Number.parseInt(dimMatch[2]!, 10);
    const baseKey = family === 'wd' ? 'w' : family === 'hd' ? 'h' : 'ss';
    let baseVal = guides[baseKey];
    if (baseVal === undefined && baseKey === 'ss' && guides.w !== undefined && guides.h !== undefined) {
      baseVal = Math.min(guides.w, guides.h);
    }
    if (baseVal !== undefined) {
      return baseVal / divisor;
    }
  }

  const angMatch = ANGLE_GUIDE_RE.exec(trimmed);
  if (angMatch) {
    const numerator = Number.parseInt(angMatch[1] ?? '1', 10);
    const divisor = Number.parseInt(angMatch[2]!, 10);
    return (FULL_CIRCLE * numerator) / divisor;
  }

  throw new Error(`Unknown DrawingML guide token: "${trimmed}"`);
}

function applyDrawingMlOperator(operator: string, operands: readonly number[]): number {
  const x = operands[0]!;
  const y = operands[1] ?? 0;
  const z = operands[2] ?? 0;
  switch (operator) {
    case 'val':
      return x;
    case '*/':
      return z === 0 ? 0 : (x * y) / z;
    case '+-':
      return x + y - z;
    case '+/':
      return z === 0 ? 0 : (x + y) / z;
    case '?:':
      return x > 0 ? y : z;
    case 'abs':
      return Math.abs(x);
    case 'at2':
      return ((Math.atan2(y, x) * 180) / Math.PI) * ANGLE_UNITS_PER_DEG;
    case 'cat2':
      return x * Math.cos(Math.atan2(z, y));
    case 'cos':
      return x * Math.cos(((y / ANGLE_UNITS_PER_DEG) * Math.PI) / 180);
    case 'max':
      return Math.max(x, y);
    case 'min':
      return Math.min(x, y);
    case 'mod':
      return Math.sqrt(x * x + y * y + z * z);
    case 'pin':
      return Math.max(x, Math.min(y, z));
    case 'sat2':
      return x * Math.sin(Math.atan2(z, y));
    case 'sin':
      return x * Math.sin(((y / ANGLE_UNITS_PER_DEG) * Math.PI) / 180);
    case 'sqrt': {
      if (x < 0) {
        if (x > -1e-6) return 0;
        throw new Error(`DrawingML sqrt operand must be non-negative, got ${x}`);
      }
      return Math.sqrt(x);
    }
    case 'tan':
      return x * Math.tan(((y / ANGLE_UNITS_PER_DEG) * Math.PI) / 180);
    default:
      throw new Error(`Unsupported DrawingML formula operator: "${operator}"`);
  }
}

/**
 * Evaluates a single OOXML DrawingML geometry guide formula (supporting all 17 operators:
 * `val`, `*\/`, `+-`, `+\/`, `?:`, `abs`, `at2`, `cat2`, `cos`, `max`, `min`, `mod`,
 * `pin`, `sat2`, `sin`, `sqrt`, `tan`).
 */
export function evaluateDrawingMlFormula(
  fmla: string,
  guides: Readonly<Record<string, number>>,
): number {
  const parts = fmla.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) {
    throw new Error('DrawingML formula must not be empty');
  }
  const operator = parts[0]!;
  const arity = OPERATOR_ARITY[operator];
  if (arity === undefined) {
    throw new Error(`Unsupported DrawingML formula operator: "${operator}"`);
  }
  if (parts.length < arity + 1) {
    throw new Error(
      `Operator "${operator}" expects ${arity} operand(s), received ${parts.length - 1}: "${fmla}"`,
    );
  }
  const trailing = parts.slice(arity + 1);
  if (trailing.length > 0 && !(operator === '+-' && trailing.every((tok) => tok === '0'))) {
    throw new Error(
      `Operator "${operator}" expects ${arity} operand(s), received ${parts.length - 1}: "${fmla}"`,
    );
  }
  const operands = parts.slice(1, arity + 1).map((tok) => resolveGuideToken(tok, guides));
  const result = applyDrawingMlOperator(operator, operands);
  if (!Number.isFinite(result)) {
    throw new Error(`DrawingML formula "${fmla}" evaluated to non-finite value`);
  }
  return result;
}

/**
 * Evaluates all adjustment values (`avLst`), geometry guides (`gdLst`), and the text rectangle
 * (`textRect`) for any of the 187 official OOXML preset geometries.
 */
export function evaluatePresetGeometry(
  name: string,
  widthEmu: number,
  heightEmu: number,
  adjustments?: Readonly<Record<string, number | string>>,
): EvaluatedPresetGeometry {
  const def = getPresetShapeDefinition(name);
  if (!def) {
    throw new Error(`Unknown OOXML preset shape geometry: "${name}"`);
  }

  const env: Record<string, number> = buildBuiltinGuides(widthEmu, heightEmu);
  const avLst: Record<string, number> = {};

  for (const av of def.avLst) {
    const val = evaluateDrawingMlFormula(av.formula, env);
    avLst[av.name] = val;
    env[av.name] = val;
  }

  if (adjustments) {
    for (const [adjName, rawOverride] of Object.entries(adjustments)) {
      let evaluated: number;
      if (typeof rawOverride === 'number') {
        if (!Number.isFinite(rawOverride)) {
          throw new Error(`Adjustment "${adjName}" must be finite`);
        }
        evaluated = rawOverride;
      } else {
        const trimmed = rawOverride.trim();
        const firstToken = trimmed.split(/\s+/)[0] ?? '';
        evaluated =
          OPERATOR_ARITY[firstToken] !== undefined
            ? evaluateDrawingMlFormula(trimmed, env)
            : resolveGuideToken(trimmed, env);
      }
      avLst[adjName] = evaluated;
      env[adjName] = evaluated;
    }
  }

  const gdLst: Record<string, number> = {};
  for (const gd of def.gdLst) {
    const val = evaluateDrawingMlFormula(gd.formula, env);
    gdLst[gd.name] = val;
    env[gd.name] = val;
  }

  let textRect: EvaluatedTextRect | null = null;
  if (def.textRect) {
    textRect = {
      l: resolveGuideToken(def.textRect.l, env),
      t: resolveGuideToken(def.textRect.t, env),
      r: resolveGuideToken(def.textRect.r, env),
      b: resolveGuideToken(def.textRect.b, env),
    };
  }

  return {
    name: def.name,
    widthEmu,
    heightEmu,
    avLst,
    gdLst,
    textRect,
    pathCount: def.pathCount,
  };
}

/**
 * Serializes a DrawingML `<a:prstGeom>` element with validated preset name and optional adjustment guides.
 */
export function buildPresetGeomXml(
  prst: string,
  adjustments?: Readonly<Record<string, number | string>>,
): string {
  if (!isValidPresetShapeName(prst)) {
    throw new Error(`Invalid OOXML preset geometry name: "${prst}"`);
  }
  const entries = adjustments ? Object.entries(adjustments) : [];
  if (entries.length === 0) {
    return `<a:prstGeom prst="${escapeXmlAttr(prst)}"><a:avLst/></a:prstGeom>`;
  }
  const gds = entries.map(([name, raw]) => {
    const fmla =
      typeof raw === 'number'
        ? `val ${Math.round(raw)}`
        : /^\s*val\s+/i.test(raw)
          ? raw.trim()
          : `val ${raw.trim()}`;
    return `<a:gd name="${escapeXmlAttr(name)}" fmla="${escapeXmlAttr(fmla)}"/>`;
  });
  return `<a:prstGeom prst="${escapeXmlAttr(prst)}"><a:avLst>${gds.join('')}</a:avLst></a:prstGeom>`;
}
