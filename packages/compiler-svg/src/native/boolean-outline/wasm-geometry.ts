import { readCompilerAssetUtf8 } from '../types.js';

/**
 * PowerPoint / `ppt-master` shape boolean operation kinds.
 */
export type BooleanOpKind =
  | 'union'
  | 'combine'
  | 'fragment'
  | 'intersect'
  | 'subtract'
  | 'partition';

export interface Point2D {
  readonly x: number;
  readonly y: number;
}

export interface BoundingBox2D {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly minX: number;
  readonly minY: number;
  readonly maxX: number;
  readonly maxY: number;
}

/** A closed 2D polygon contour ring (implicitly closed from last vertex back to first). */
export type PolygonRing = readonly Point2D[];

/** A multi-contour 2D shape (CCW outer contours with positive signed area, CW hole contours with negative signed area). */
export type MultiPolygon2D = readonly PolygonRing[];

export interface RectOperandShape {
  readonly type: 'rect';
  readonly x?: number;
  readonly y?: number;
  readonly width?: number;
  readonly height?: number;
  /** Optional `[x, y, width, height]` frame tuple matching upstream `shape_boolean_svg.py`. */
  readonly frame?: readonly [number, number, number, number];
  readonly rx?: number;
  readonly ry?: number;
  readonly segmentsPerCorner?: number;
  readonly transform?: string;
}

export interface CircleOperandShape {
  readonly type: 'circle';
  readonly cx: number;
  readonly cy: number;
  readonly r: number;
  readonly segments?: number;
  readonly transform?: string;
}

export interface EllipseOperandShape {
  readonly type: 'ellipse';
  readonly cx: number;
  readonly cy: number;
  readonly rx: number;
  readonly ry: number;
  readonly segments?: number;
  readonly transform?: string;
}

export interface PolygonOperandShape {
  readonly type: 'polygon';
  readonly points: readonly Point2D[] | string;
  readonly transform?: string;
}

export interface PathOperandShape {
  readonly type: 'path';
  readonly d: string;
  readonly curveSegments?: number;
  readonly fillRule?: 'nonzero' | 'evenodd';
  readonly transform?: string;
}

export type BooleanOperandShape =
  | RectOperandShape
  | CircleOperandShape
  | EllipseOperandShape
  | PolygonOperandShape
  | PathOperandShape;

export interface BooleanEvaluateOptions {
  /** For `partition`: subtract cutters from subject and split disconnected pieces instead of keeping cutter intersections. */
  readonly excludeCutters?: boolean;
  /** Decimal precision for serialized SVG `d` coordinates (default 4). */
  readonly precision?: number;
}

export interface BooleanFragmentResult {
  readonly pathD: string;
  readonly contours: MultiPolygon2D;
  readonly bounds: BoundingBox2D;
  readonly area: number;
}

export interface BooleanOpResult {
  readonly op: BooleanOpKind;
  readonly backend: 'pathkit-wasm' | 'pure-ts';
  readonly pathD: string;
  readonly fragments: readonly BooleanFragmentResult[];
  readonly contours: MultiPolygon2D;
  readonly bounds: BoundingBox2D;
  readonly area: number;
  readonly isEmpty: boolean;
}

export interface PathBooleanEnginePort {
  readonly backend: 'pathkit-wasm' | 'pure-ts';
  evaluate(
    op: BooleanOpKind,
    shapes: readonly BooleanOperandShape[],
    options?: BooleanEvaluateOptions,
  ): BooleanOpResult;
}

export interface TextOutlineGlyphDescriptor {
  readonly char: string;
  readonly codePoint: number;
  readonly xAdvance: number;
  readonly xOffset: number;
  readonly yOffset: number;
  readonly bounds: BoundingBox2D;
  readonly pathD: string;
}

export interface TextOutlineRequest {
  readonly text: string;
  readonly fontSizePx: number;
  readonly fontFamily?: string;
  readonly fontWeight?: string | number;
  readonly italic?: boolean;
  readonly x?: number;
  readonly y?: number;
  /** Optional raw TrueType/OpenType font bytes for `harfbuzzjs` shaping when available. */
  readonly fontBytes?: Uint8Array;
}

export interface TextOutlineResult {
  readonly backend: 'harfbuzzjs-wasm' | 'pure-ts-metrics';
  readonly text: string;
  readonly totalAdvancePx: number;
  readonly bounds: BoundingBox2D;
  readonly glyphs: readonly TextOutlineGlyphDescriptor[];
  readonly combinedPathD: string;
}

export interface TextOutlineEnginePort {
  readonly backend: 'harfbuzzjs-wasm' | 'pure-ts-metrics';
  outlineText(request: TextOutlineRequest): TextOutlineResult;
}

export interface OptionalWasmLoadResult<TModule = unknown> {
  readonly available: boolean;
  readonly packageName: 'pathkit-wasm' | 'harfbuzzjs';
  readonly module: TModule | null;
  readonly reason?: string;
}

/** Minimal structural typing for optional `pathkit-wasm` module when installed. */
export interface PathKitWasmLike {
  FromSVGString(svgPathD: string): PathKitPathLike;
  MakeFromOp?(first: PathKitPathLike, second: PathKitPathLike, op: unknown): PathKitPathLike | null;
  PathOp: {
    UNION: unknown;
    INTERSECT: unknown;
    DIFFERENCE: unknown;
    XOR: unknown;
  };
}

export interface PathKitPathLike {
  op?(other: PathKitPathLike, op: unknown): boolean;
  simplify?(): boolean;
  toSVGString(): string;
  delete(): void;
}

/** Minimal structural typing for optional `harfbuzzjs` module when installed. */
export interface HarfBuzzWasmLike {
  createBlob(bytes: Uint8Array): { destroy(): void };
  createFace(blob: unknown, index: number): { destroy(): void; upem?: number };
  createFont(face: unknown): {
    destroy(): void;
    glyphToPath?(glyphId: number): string;
    setScale?(xScale: number, yScale: number): void;
  };
  createBuffer(): {
    addText(text: string): void;
    guessSegmentProperties(): void;
    json(): Array<{ g: number; cl: number; ax: number; ay: number; dx: number; dy: number }>;
    destroy(): void;
  };
  shape(font: unknown, buffer: unknown): void;
}

// ---------------------------------------------------------------------------
// Constants & Numerical Tolerances
// ---------------------------------------------------------------------------

const SNAP_EPS = 1e-5;
const SPLIT_T_EPS = 1e-7;
const AREA_EPS = 1e-4;
const COLINEAR_EPS = 1e-5;
const DEFAULT_CIRCLE_SEGMENTS = 72;
const DEFAULT_CORNER_SEGMENTS = 8;
const DEFAULT_CURVE_SEGMENTS = 16;

const EMPTY_BOUNDS: BoundingBox2D = Object.freeze({
  x: 0,
  y: 0,
  width: 0,
  height: 0,
  minX: 0,
  minY: 0,
  maxX: 0,
  maxY: 0,
});

// ---------------------------------------------------------------------------
// Lazy Optional WASM Loaders (Zero C/Python Dependency)
// ---------------------------------------------------------------------------

let cachedPathKitLoad: Promise<OptionalWasmLoadResult<PathKitWasmLike>> | null = null;
let cachedHarfBuzzLoad: Promise<OptionalWasmLoadResult<HarfBuzzWasmLike>> | null = null;

async function dynamicOptionalImport(packageName: string): Promise<unknown> {
  // Using a runtime variable prevents TypeScript from requiring the optional package at compile time.
  const specifier: string = packageName;
  return import(/* @vite-ignore */ specifier);
}

/**
 * Lazily attempts to load optional `pathkit-wasm` without throwing if absent.
 */
export async function loadOptionalPathKitWasm(options?: {
  readonly forceReload?: boolean;
}): Promise<OptionalWasmLoadResult<PathKitWasmLike>> {
  if (!options?.forceReload && cachedPathKitLoad) {
    return cachedPathKitLoad;
  }

  const loader = (async (): Promise<OptionalWasmLoadResult<PathKitWasmLike>> => {
    try {
      const rawMod = (await dynamicOptionalImport('pathkit-wasm')) as Record<string, unknown>;
      const initCandidate = rawMod.default ?? rawMod.PathKitInit ?? rawMod;
      const initialized =
        typeof initCandidate === 'function' ? await (initCandidate as () => Promise<unknown>)() : initCandidate;
      if (
        initialized &&
        typeof initialized === 'object' &&
        typeof (initialized as PathKitWasmLike).FromSVGString === 'function' &&
        (initialized as PathKitWasmLike).PathOp
      ) {
        return {
          available: true,
          packageName: 'pathkit-wasm',
          module: initialized as PathKitWasmLike,
        };
      }
      return {
        available: false,
        packageName: 'pathkit-wasm',
        module: null,
        reason: 'Loaded pathkit-wasm module does not expose expected FromSVGString/PathOp API.',
      };
    } catch (err) {
      return {
        available: false,
        packageName: 'pathkit-wasm',
        module: null,
        reason: err instanceof Error ? err.message : String(err),
      };
    }
  })();

  cachedPathKitLoad = loader;
  return loader;
}

/**
 * Lazily attempts to load optional `harfbuzzjs` without throwing if absent.
 */
export async function loadOptionalHarfBuzzWasm(options?: {
  readonly forceReload?: boolean;
}): Promise<OptionalWasmLoadResult<HarfBuzzWasmLike>> {
  if (!options?.forceReload && cachedHarfBuzzLoad) {
    return cachedHarfBuzzLoad;
  }

  const loader = (async (): Promise<OptionalWasmLoadResult<HarfBuzzWasmLike>> => {
    try {
      const rawMod = (await dynamicOptionalImport('harfbuzzjs')) as Record<string, unknown>;
      const candidate = rawMod.default ?? rawMod;
      const initialized =
        typeof candidate === 'function' ? await (candidate as () => Promise<unknown>)() : candidate;
      if (
        initialized &&
        typeof initialized === 'object' &&
        typeof (initialized as HarfBuzzWasmLike).createBlob === 'function' &&
        typeof (initialized as HarfBuzzWasmLike).shape === 'function'
      ) {
        return {
          available: true,
          packageName: 'harfbuzzjs',
          module: initialized as HarfBuzzWasmLike,
        };
      }
      return {
        available: false,
        packageName: 'harfbuzzjs',
        module: null,
        reason: 'Loaded harfbuzzjs module does not expose expected createBlob/shape API.',
      };
    } catch (err) {
      return {
        available: false,
        packageName: 'harfbuzzjs',
        module: null,
        reason: err instanceof Error ? err.message : String(err),
      };
    }
  })();

  cachedHarfBuzzLoad = loader;
  return loader;
}

// ---------------------------------------------------------------------------
// Geometry Helpers: Transforms, Primitives, Path Flattening, Serialization
// ---------------------------------------------------------------------------

type AffineMatrix2D = readonly [number, number, number, number, number, number];
const IDENTITY_MATRIX: AffineMatrix2D = [1, 0, 0, 1, 0, 0];

function multiplyMatrix(m1: AffineMatrix2D, m2: AffineMatrix2D): AffineMatrix2D {
  const [a1, b1, c1, d1, e1, f1] = m1;
  const [a2, b2, c2, d2, e2, f2] = m2;
  return [
    a1 * a2 + c1 * b2,
    b1 * a2 + d1 * b2,
    a1 * c2 + c1 * d2,
    b1 * c2 + d1 * d2,
    a1 * e2 + c1 * f2 + e1,
    b1 * e2 + d1 * f2 + f1,
  ];
}

function applyMatrix(m: AffineMatrix2D, p: Point2D): Point2D {
  return {
    x: m[0] * p.x + m[2] * p.y + m[4],
    y: m[1] * p.x + m[3] * p.y + m[5],
  };
}

function parseSvgTransform(raw: string | undefined): AffineMatrix2D {
  if (!raw || !raw.trim()) return IDENTITY_MATRIX;
  let current: AffineMatrix2D = IDENTITY_MATRIX;
  const fnRe = /([a-zA-Z]+)\s*\(([^)]*)\)/g;
  let match: RegExpExecArray | null;
  while ((match = fnRe.exec(raw)) !== null) {
    const fn = match[1]?.toLowerCase();
    const nums = (match[2] ?? '')
      .trim()
      .split(/[\s,]+/)
      .filter(Boolean)
      .map(Number)
      .filter((n) => Number.isFinite(n));
    let next: AffineMatrix2D = IDENTITY_MATRIX;
    if (fn === 'translate' && nums.length >= 1) {
      next = [1, 0, 0, 1, nums[0]!, nums[1] ?? 0];
    } else if (fn === 'scale' && nums.length >= 1) {
      const sx = nums[0]!;
      const sy = nums[1] ?? sx;
      next = [sx, 0, 0, sy, 0, 0];
    } else if (fn === 'rotate' && nums.length >= 1) {
      const rad = (nums[0]! * Math.PI) / 180;
      const cos = Math.cos(rad);
      const sin = Math.sin(rad);
      if (nums.length >= 3) {
        const cx = nums[1]!;
        const cy = nums[2]!;
        const t1: AffineMatrix2D = [1, 0, 0, 1, cx, cy];
        const r: AffineMatrix2D = [cos, sin, -sin, cos, 0, 0];
        const t2: AffineMatrix2D = [1, 0, 0, 1, -cx, -cy];
        next = multiplyMatrix(multiplyMatrix(t1, r), t2);
      } else {
        next = [cos, sin, -sin, cos, 0, 0];
      }
    } else if (fn === 'skewx' && nums.length >= 1) {
      next = [1, 0, Math.tan((nums[0]! * Math.PI) / 180), 1, 0, 0];
    } else if (fn === 'skewy' && nums.length >= 1) {
      next = [1, Math.tan((nums[0]! * Math.PI) / 180), 0, 1, 0, 0];
    } else if (fn === 'matrix' && nums.length >= 6) {
      next = [nums[0]!, nums[1]!, nums[2]!, nums[3]!, nums[4]!, nums[5]!];
    }
    current = multiplyMatrix(current, next);
  }
  return current;
}

function formatNum(value: number, precision = 4): string {
  const fixed = Number(value.toFixed(precision));
  const clean = Object.is(fixed, -0) || Math.abs(fixed) < 1e-9 ? 0 : fixed;
  return String(clean);
}

/**
 * Signed area of a closed polygon ring via the shoelace formula.
 * Positive for CCW in standard `(x, y)` coordinates, negative for CW.
 */
export function computePolygonSignedArea(ring: PolygonRing): number {
  const n = ring.length;
  if (n < 3) return 0;
  let sum = 0;
  for (let i = 0; i < n; i += 1) {
    const a = ring[i]!;
    const b = ring[(i + 1) % n]!;
    sum += a.x * b.y - b.x * a.y;
  }
  return sum * 0.5;
}

/**
 * Total positive filled area of a multi-contour shape (outer rings positive, hole rings negative).
 */
export function computeContoursArea(contours: MultiPolygon2D): number {
  if (contours.length === 0) return 0;
  let total = 0;
  for (const ring of contours) {
    total += computePolygonSignedArea(ring);
  }
  return Math.abs(total);
}

export function computeContoursBounds(contours: MultiPolygon2D): BoundingBox2D {
  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  let found = false;

  for (const ring of contours) {
    for (const pt of ring) {
      found = true;
      if (pt.x < minX) minX = pt.x;
      if (pt.y < minY) minY = pt.y;
      if (pt.x > maxX) maxX = pt.x;
      if (pt.y > maxY) maxY = pt.y;
    }
  }
  if (!found) return EMPTY_BOUNDS;
  return {
    x: minX,
    y: minY,
    width: Math.max(0, maxX - minX),
    height: Math.max(0, maxY - minY),
    minX,
    minY,
    maxX,
    maxY,
  };
}

export function contoursToSvgPathD(contours: MultiPolygon2D, precision = 4): string {
  const parts: string[] = [];
  for (const ring of contours) {
    if (ring.length < 3) continue;
    const first = ring[0]!;
    const cmds = [`M ${formatNum(first.x, precision)} ${formatNum(first.y, precision)}`];
    for (let i = 1; i < ring.length; i += 1) {
      const p = ring[i]!;
      cmds.push(`L ${formatNum(p.x, precision)} ${formatNum(p.y, precision)}`);
    }
    cmds.push('Z');
    parts.push(cmds.join(' '));
  }
  return parts.join(' ');
}

function cleanRingPoints(raw: readonly Point2D[]): Point2D[] {
  const deduped: Point2D[] = [];
  for (const pt of raw) {
    if (!Number.isFinite(pt.x) || !Number.isFinite(pt.y)) continue;
    const prev = deduped[deduped.length - 1];
    if (!prev || Math.hypot(pt.x - prev.x, pt.y - prev.y) > 1e-8) {
      deduped.push({ x: pt.x, y: pt.y });
    }
  }
  while (
    deduped.length >= 2 &&
    Math.hypot(
      deduped[0]!.x - deduped[deduped.length - 1]!.x,
      deduped[0]!.y - deduped[deduped.length - 1]!.y,
    ) <= 1e-8
  ) {
    deduped.pop();
  }
  return deduped;
}

function simplifyColinearRing(ring: readonly Point2D[], eps = COLINEAR_EPS): Point2D[] {
  let pts = cleanRingPoints(ring);
  if (pts.length < 3) return [];

  let changed = true;
  while (changed && pts.length >= 3) {
    changed = false;
    const next: Point2D[] = [];
    const n = pts.length;
    for (let i = 0; i < n; i += 1) {
      const prev = pts[(i - 1 + n) % n]!;
      const curr = pts[i]!;
      const nxt = pts[(i + 1) % n]!;
      const dx1 = curr.x - prev.x;
      const dy1 = curr.y - prev.y;
      const dx2 = nxt.x - curr.x;
      const dy2 = nxt.y - curr.y;
      const segLen = Math.hypot(nxt.x - prev.x, nxt.y - prev.y);
      const cross = Math.abs(dx1 * dy2 - dy1 * dx2);
      const dot = dx1 * dx2 + dy1 * dy2;
      if (segLen > 1e-9 && cross / segLen <= eps && dot > 0) {
        changed = true;
        continue;
      }
      next.push(curr);
    }
    pts = next;
  }
  return pts.length >= 3 ? pts : [];
}

function sampleCubicBezier(
  p0: Point2D,
  p1: Point2D,
  p2: Point2D,
  p3: Point2D,
  segments: number,
): Point2D[] {
  const out: Point2D[] = [];
  const count = Math.max(2, segments);
  for (let i = 1; i <= count; i += 1) {
    const t = i / count;
    const mt = 1 - t;
    const mt2 = mt * mt;
    const t2 = t * t;
    out.push({
      x: mt2 * mt * p0.x + 3 * mt2 * t * p1.x + 3 * mt * t2 * p2.x + t2 * t * p3.x,
      y: mt2 * mt * p0.y + 3 * mt2 * t * p1.y + 3 * mt * t2 * p2.y + t2 * t * p3.y,
    });
  }
  return out;
}

function sampleQuadBezier(p0: Point2D, p1: Point2D, p2: Point2D, segments: number): Point2D[] {
  const out: Point2D[] = [];
  const count = Math.max(2, segments);
  for (let i = 1; i <= count; i += 1) {
    const t = i / count;
    const mt = 1 - t;
    out.push({
      x: mt * mt * p0.x + 2 * mt * t * p1.x + t * t * p2.x,
      y: mt * mt * p0.y + 2 * mt * t * p1.y + t * t * p2.y,
    });
  }
  return out;
}

function sampleEllipticalArc(
  start: Point2D,
  rxIn: number,
  ryIn: number,
  xAxisRotDeg: number,
  largeArcFlag: number,
  sweepFlag: number,
  end: Point2D,
  segments: number,
): Point2D[] {
  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  if (rx < 1e-9 || ry < 1e-9 || Math.hypot(end.x - start.x, end.y - start.y) < 1e-9) {
    return [end];
  }
  const phi = (xAxisRotDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phi);
  const sinPhi = Math.sin(phi);
  const dx2 = (start.x - end.x) / 2;
  const dy2 = (start.y - end.y) / 2;
  const x1p = cosPhi * dx2 + sinPhi * dy2;
  const y1p = -sinPhi * dx2 + cosPhi * dy2;

  const lambda = (x1p * x1p) / (rx * rx) + (y1p * y1p) / (ry * ry);
  if (lambda > 1) {
    const scale = Math.sqrt(lambda);
    rx *= scale;
    ry *= scale;
  }

  const rx2 = rx * rx;
  const ry2 = ry * ry;
  const x1p2 = x1p * x1p;
  const y1p2 = y1p * y1p;
  const num = Math.max(0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2);
  const den = rx2 * y1p2 + ry2 * x1p2;
  const factor = (largeArcFlag === sweepFlag ? -1 : 1) * Math.sqrt(den > 1e-12 ? num / den : 0);
  const cxp = (factor * rx * y1p) / ry;
  const cyp = (-factor * ry * x1p) / rx;

  const cx = cosPhi * cxp - sinPhi * cyp + (start.x + end.x) / 2;
  const cy = sinPhi * cxp + cosPhi * cyp + (start.y + end.y) / 2;

  const angleBetween = (ux: number, uy: number, vx: number, vy: number): number => {
    const dot = ux * vx + uy * vy;
    const len = Math.hypot(ux, uy) * Math.hypot(vx, vy);
    const ratio = len > 1e-12 ? Math.max(-1, Math.min(1, dot / len)) : 1;
    const sign = ux * vy - uy * vx < 0 ? -1 : 1;
    return sign * Math.acos(ratio);
  };

  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;
  const theta1 = angleBetween(1, 0, ux, uy);
  let dTheta = angleBetween(ux, uy, vx, vy);
  if (!sweepFlag && dTheta > 0) dTheta -= 2 * Math.PI;
  if (sweepFlag && dTheta < 0) dTheta += 2 * Math.PI;

  const steps = Math.max(2, Math.ceil((Math.abs(dTheta) / (Math.PI / 2)) * Math.max(4, segments / 4)));
  const out: Point2D[] = [];
  for (let i = 1; i <= steps; i += 1) {
    const angle = theta1 + (dTheta * i) / steps;
    const cosA = Math.cos(angle);
    const sinA = Math.sin(angle);
    out.push({
      x: cx + cosPhi * rx * cosA - sinPhi * ry * sinA,
      y: cy + sinPhi * rx * cosA + cosPhi * ry * sinA,
    });
  }
  return out;
}

/**
 * Parses an SVG `path` `d` string (M/L/H/V/C/S/Q/T/A/Z, absolute & relative) into closed polygon rings.
 */
export function parseSvgPathToContours(d: string, curveSegments = DEFAULT_CURVE_SEGMENTS): Point2D[][] {
  const tokenRe = /([a-zA-Z])|([+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)/g;
  const tokens: Array<{ readonly type: 'cmd'; readonly cmd: string } | { readonly type: 'num'; readonly value: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(d)) !== null) {
    if (match[1]) {
      tokens.push({ type: 'cmd', cmd: match[1] });
    } else if (match[2]) {
      tokens.push({ type: 'num', value: Number(match[2]) });
    }
  }

  const rings: Point2D[][] = [];
  let currentRing: Point2D[] = [];
  let cur: Point2D = { x: 0, y: 0 };
  let start: Point2D = { x: 0, y: 0 };
  let lastCubicCtrl: Point2D | null = null;
  let lastQuadCtrl: Point2D | null = null;
  let lastCmd = '';
  let idx = 0;

  const flushRing = (): void => {
    const cleaned = cleanRingPoints(currentRing);
    if (cleaned.length >= 3) {
      rings.push(cleaned);
    }
    currentRing = [];
  };

  const hasNum = (): boolean => idx < tokens.length && tokens[idx]!.type === 'num';
  const nextNum = (): number => {
    const tok = tokens[idx];
    if (!tok || tok.type !== 'num') {
      throw new Error(`Expected numeric argument in SVG path data near token ${idx}`);
    }
    idx += 1;
    return tok.value;
  };

  while (idx < tokens.length) {
    const tok = tokens[idx]!;
    let cmd: string;
    if (tok.type === 'cmd') {
      cmd = tok.cmd;
      idx += 1;
    } else {
      // Implicit repeated command
      cmd = lastCmd === 'M' ? 'L' : lastCmd === 'm' ? 'l' : lastCmd;
      if (!cmd) break;
    }

    const isRel = cmd === cmd.toLowerCase();
    const upper = cmd.toUpperCase();

    if (upper === 'Z') {
      flushRing();
      cur = { ...start };
      lastCubicCtrl = null;
      lastQuadCtrl = null;
      lastCmd = cmd;
      continue;
    }

    if (upper === 'M') {
      flushRing();
      const x = nextNum() + (isRel ? cur.x : 0);
      const y = nextNum() + (isRel ? cur.y : 0);
      cur = { x, y };
      start = { x, y };
      currentRing.push(cur);
      lastCubicCtrl = null;
      lastQuadCtrl = null;
      lastCmd = cmd;
      while (hasNum()) {
        const lx = nextNum() + (isRel ? cur.x : 0);
        const ly = nextNum() + (isRel ? cur.y : 0);
        cur = { x: lx, y: ly };
        currentRing.push(cur);
      }
      continue;
    }

    if (upper === 'L') {
      while (hasNum()) {
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        cur = { x, y };
        currentRing.push(cur);
      }
      lastCubicCtrl = null;
      lastQuadCtrl = null;
      lastCmd = cmd;
      continue;
    }

    if (upper === 'H') {
      while (hasNum()) {
        const x = nextNum() + (isRel ? cur.x : 0);
        cur = { x, y: cur.y };
        currentRing.push(cur);
      }
      lastCubicCtrl = null;
      lastQuadCtrl = null;
      lastCmd = cmd;
      continue;
    }

    if (upper === 'V') {
      while (hasNum()) {
        const y = nextNum() + (isRel ? cur.y : 0);
        cur = { x: cur.x, y };
        currentRing.push(cur);
      }
      lastCubicCtrl = null;
      lastQuadCtrl = null;
      lastCmd = cmd;
      continue;
    }

    if (upper === 'C') {
      while (hasNum()) {
        const x1 = nextNum() + (isRel ? cur.x : 0);
        const y1 = nextNum() + (isRel ? cur.y : 0);
        const x2 = nextNum() + (isRel ? cur.x : 0);
        const y2 = nextNum() + (isRel ? cur.y : 0);
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        const end = { x, y };
        currentRing.push(...sampleCubicBezier(cur, { x: x1, y: y1 }, { x: x2, y: y2 }, end, curveSegments));
        lastCubicCtrl = { x: x2, y: y2 };
        lastQuadCtrl = null;
        cur = end;
      }
      lastCmd = cmd;
      continue;
    }

    if (upper === 'S') {
      while (hasNum()) {
        const c1: Point2D =
          lastCubicCtrl && (lastCmd.toUpperCase() === 'C' || lastCmd.toUpperCase() === 'S')
            ? { x: 2 * cur.x - lastCubicCtrl.x, y: 2 * cur.y - lastCubicCtrl.y }
            : { ...cur };
        const x2 = nextNum() + (isRel ? cur.x : 0);
        const y2 = nextNum() + (isRel ? cur.y : 0);
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        const end = { x, y };
        currentRing.push(...sampleCubicBezier(cur, c1, { x: x2, y: y2 }, end, curveSegments));
        lastCubicCtrl = { x: x2, y: y2 };
        lastQuadCtrl = null;
        cur = end;
        lastCmd = cmd;
      }
      continue;
    }

    if (upper === 'Q') {
      while (hasNum()) {
        const x1 = nextNum() + (isRel ? cur.x : 0);
        const y1 = nextNum() + (isRel ? cur.y : 0);
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        const end = { x, y };
        currentRing.push(...sampleQuadBezier(cur, { x: x1, y: y1 }, end, curveSegments));
        lastQuadCtrl = { x: x1, y: y1 };
        lastCubicCtrl = null;
        cur = end;
      }
      lastCmd = cmd;
      continue;
    }

    if (upper === 'T') {
      while (hasNum()) {
        const c1: Point2D =
          lastQuadCtrl && (lastCmd.toUpperCase() === 'Q' || lastCmd.toUpperCase() === 'T')
            ? { x: 2 * cur.x - lastQuadCtrl.x, y: 2 * cur.y - lastQuadCtrl.y }
            : { ...cur };
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        const end = { x, y };
        currentRing.push(...sampleQuadBezier(cur, c1, end, curveSegments));
        lastQuadCtrl = c1;
        lastCubicCtrl = null;
        cur = end;
        lastCmd = cmd;
      }
      continue;
    }

    if (upper === 'A') {
      while (hasNum()) {
        const rx = nextNum();
        const ry = nextNum();
        const rot = nextNum();
        const largeArc = nextNum();
        const sweep = nextNum();
        const x = nextNum() + (isRel ? cur.x : 0);
        const y = nextNum() + (isRel ? cur.y : 0);
        const end = { x, y };
        currentRing.push(...sampleEllipticalArc(cur, rx, ry, rot, largeArc, sweep, end, curveSegments));
        lastCubicCtrl = null;
        lastQuadCtrl = null;
        cur = end;
      }
      lastCmd = cmd;
      continue;
    }

    lastCmd = cmd;
  }

  flushRing();
  return rings;
}

/**
 * Converts a supported SVG primitive operand (`rect`, `circle`, `ellipse`, `polygon`, `path`)
 * into closed 2D polygon contours (`Point2D[][]`).
 */
export function operandToContours(shape: BooleanOperandShape): Point2D[][] {
  let rings: Point2D[][] = [];

  if (shape.type === 'rect') {
    const x = shape.frame ? shape.frame[0] : (shape.x ?? 0);
    const y = shape.frame ? shape.frame[1] : (shape.y ?? 0);
    const w = shape.frame ? shape.frame[2] : (shape.width ?? 0);
    const h = shape.frame ? shape.frame[3] : (shape.height ?? 0);
    if (w <= 0 || h <= 0) return [];

    let rx = shape.rx ?? shape.ry ?? 0;
    let ry = shape.ry ?? shape.rx ?? 0;
    rx = Math.max(0, Math.min(rx, w / 2));
    ry = Math.max(0, Math.min(ry, h / 2));

    if (rx <= 1e-6 || ry <= 1e-6) {
      rings = [
        [
          { x, y },
          { x: x + w, y },
          { x: x + w, y: y + h },
          { x, y: y + h },
        ],
      ];
    } else {
      const segs = Math.max(2, shape.segmentsPerCorner ?? DEFAULT_CORNER_SEGMENTS);
      const pts: Point2D[] = [];
      const addCorner = (cx: number, cy: number, startRad: number, endRad: number): void => {
        for (let i = 0; i <= segs; i += 1) {
          const a = startRad + ((endRad - startRad) * i) / segs;
          pts.push({ x: cx + rx * Math.cos(a), y: cy + ry * Math.sin(a) });
        }
      };
      // Top-right, bottom-right, bottom-left, top-left (CCW in standard (x,y) coords)
      addCorner(x + w - rx, y + ry, -Math.PI / 2, 0);
      addCorner(x + w - rx, y + h - ry, 0, Math.PI / 2);
      addCorner(x + rx, y + h - ry, Math.PI / 2, Math.PI);
      addCorner(x + rx, y + ry, Math.PI, 1.5 * Math.PI);
      rings = [cleanRingPoints(pts)];
    }
  } else if (shape.type === 'circle') {
    if (shape.r <= 0) return [];
    const segs = Math.max(12, shape.segments ?? DEFAULT_CIRCLE_SEGMENTS);
    const pts: Point2D[] = [];
    for (let i = 0; i < segs; i += 1) {
      const a = (2 * Math.PI * i) / segs;
      pts.push({ x: shape.cx + shape.r * Math.cos(a), y: shape.cy + shape.r * Math.sin(a) });
    }
    rings = [pts];
  } else if (shape.type === 'ellipse') {
    if (shape.rx <= 0 || shape.ry <= 0) return [];
    const segs = Math.max(12, shape.segments ?? DEFAULT_CIRCLE_SEGMENTS);
    const pts: Point2D[] = [];
    for (let i = 0; i < segs; i += 1) {
      const a = (2 * Math.PI * i) / segs;
      pts.push({ x: shape.cx + shape.rx * Math.cos(a), y: shape.cy + shape.ry * Math.sin(a) });
    }
    rings = [pts];
  } else if (shape.type === 'polygon') {
    let rawPts: Point2D[];
    if (typeof shape.points === 'string') {
      const nums = shape.points
        .trim()
        .split(/[\s,]+/)
        .filter(Boolean)
        .map(Number)
        .filter((n) => Number.isFinite(n));
      rawPts = [];
      for (let i = 0; i + 1 < nums.length; i += 2) {
        rawPts.push({ x: nums[i]!, y: nums[i + 1]! });
      }
    } else {
      rawPts = shape.points.map((p) => ({ x: p.x, y: p.y }));
    }
    const cleaned = cleanRingPoints(rawPts);
    rings = cleaned.length >= 3 ? [cleaned] : [];
  } else if (shape.type === 'path') {
    rings = parseSvgPathToContours(shape.d, shape.curveSegments ?? DEFAULT_CURVE_SEGMENTS);
  }

  if (shape.transform) {
    const m = parseSvgTransform(shape.transform);
    rings = rings.map((r) => cleanRingPoints(r.map((p) => applyMatrix(m, p))));
  }

  return rings.filter((r) => r.length >= 3 && Math.abs(computePolygonSignedArea(r)) > AREA_EPS);
}

// ---------------------------------------------------------------------------
// Exact Pure-TS 2D Planar Arrangement + Half-Edge Boolean Engine
// ---------------------------------------------------------------------------

function cross2(a: Point2D, b: Point2D, p: Point2D): number {
  return (b.x - a.x) * (p.y - a.y) - (p.x - a.x) * (b.y - a.y);
}

function windingNumberRing(p: Point2D, ring: PolygonRing): number {
  let wn = 0;
  const n = ring.length;
  for (let i = 0; i < n; i += 1) {
    const a = ring[i]!;
    const b = ring[(i + 1) % n]!;
    if (a.y <= p.y) {
      if (b.y > p.y && cross2(a, b, p) > 0) {
        wn += 1;
      }
    } else if (b.y <= p.y && cross2(a, b, p) < 0) {
      wn -= 1;
    }
  }
  return wn;
}

function pointInRing(p: Point2D, ring: PolygonRing): boolean {
  return windingNumberRing(p, ring) !== 0;
}

function pointInMultiPolygon(
  p: Point2D,
  contours: MultiPolygon2D,
  fillRule: 'nonzero' | 'evenodd' = 'nonzero',
): boolean {
  if (contours.length === 0) return false;
  if (fillRule === 'evenodd') {
    let parity = 0;
    for (const ring of contours) {
      if (windingNumberRing(p, ring) !== 0) {
        parity ^= 1;
      }
    }
    return parity === 1;
  }
  let wn = 0;
  for (const ring of contours) {
    wn += windingNumberRing(p, ring);
  }
  return wn !== 0;
}

interface RawSegment {
  readonly a: Point2D;
  readonly b: Point2D;
  readonly minX: number;
  readonly minY: number;
  readonly maxX: number;
  readonly maxY: number;
}

function collectRawSegments(contoursList: readonly MultiPolygon2D[]): RawSegment[] {
  const segs: RawSegment[] = [];
  for (const contours of contoursList) {
    for (const ring of contours) {
      const n = ring.length;
      if (n < 3) continue;
      for (let i = 0; i < n; i += 1) {
        const a = ring[i]!;
        const b = ring[(i + 1) % n]!;
        if (Math.hypot(b.x - a.x, b.y - a.y) <= SNAP_EPS) continue;
        segs.push({
          a,
          b,
          minX: Math.min(a.x, b.x),
          minY: Math.min(a.y, b.y),
          maxX: Math.max(a.x, b.x),
          maxY: Math.max(a.y, b.y),
        });
      }
    }
  }
  return segs;
}

function computeSegmentSplits(segments: readonly RawSegment[]): number[][] {
  const n = segments.length;
  const splits: number[][] = Array.from({ length: n }, () => [0, 1]);

  for (let i = 0; i < n; i += 1) {
    const s1 = segments[i]!;
    const dx1 = s1.b.x - s1.a.x;
    const dy1 = s1.b.y - s1.a.y;
    const len1Sq = dx1 * dx1 + dy1 * dy1;
    const len1 = Math.sqrt(len1Sq);

    for (let j = i + 1; j < n; j += 1) {
      const s2 = segments[j]!;
      if (
        s1.maxX + SNAP_EPS < s2.minX ||
        s2.maxX + SNAP_EPS < s1.minX ||
        s1.maxY + SNAP_EPS < s2.minY ||
        s2.maxY + SNAP_EPS < s1.minY
      ) {
        continue;
      }

      const dx2 = s2.b.x - s2.a.x;
      const dy2 = s2.b.y - s2.a.y;
      const len2Sq = dx2 * dx2 + dy2 * dy2;
      const len2 = Math.sqrt(len2Sq);
      const denom = dx1 * dy2 - dy1 * dx2;
      const rpx = s2.a.x - s1.a.x;
      const rpy = s2.a.y - s1.a.y;

      if (Math.abs(denom) <= 1e-9 * len1 * len2) {
        // Parallel / possibly colinear
        const perpDist = Math.abs(rpx * dy1 - rpy * dx1) / (len1 > 1e-12 ? len1 : 1);
        if (perpDist <= SNAP_EPS) {
          const tA = ((s2.a.x - s1.a.x) * dx1 + (s2.a.y - s1.a.y) * dy1) / len1Sq;
          const tB = ((s2.b.x - s1.a.x) * dx1 + (s2.b.y - s1.a.y) * dy1) / len1Sq;
          if (tA >= -SPLIT_T_EPS && tA <= 1 + SPLIT_T_EPS) {
            splits[i]!.push(Math.max(0, Math.min(1, tA)));
          }
          if (tB >= -SPLIT_T_EPS && tB <= 1 + SPLIT_T_EPS) {
            splits[i]!.push(Math.max(0, Math.min(1, tB)));
          }
          const uA = ((s1.a.x - s2.a.x) * dx2 + (s1.a.y - s2.a.y) * dy2) / len2Sq;
          const uB = ((s1.b.x - s2.a.x) * dx2 + (s1.b.y - s2.a.y) * dy2) / len2Sq;
          if (uA >= -SPLIT_T_EPS && uA <= 1 + SPLIT_T_EPS) {
            splits[j]!.push(Math.max(0, Math.min(1, uA)));
          }
          if (uB >= -SPLIT_T_EPS && uB <= 1 + SPLIT_T_EPS) {
            splits[j]!.push(Math.max(0, Math.min(1, uB)));
          }
        }
        continue;
      }

      const t = (rpx * dy2 - rpy * dx2) / denom;
      const u = (rpx * dy1 - rpy * dx1) / denom;
      const epsT = SNAP_EPS / Math.max(len1, 1);
      const epsU = SNAP_EPS / Math.max(len2, 1);
      if (t >= -epsT && t <= 1 + epsT && u >= -epsU && u <= 1 + epsU) {
        splits[i]!.push(Math.max(0, Math.min(1, t)));
        splits[j]!.push(Math.max(0, Math.min(1, u)));
      }
    }
  }

  return splits;
}

interface PlanarCycle {
  readonly vertexIds: readonly number[];
  readonly points: readonly Point2D[];
  readonly signedArea: number;
  readonly componentId: number;
}

interface ElementaryFace {
  readonly outer: PlanarCycle;
  readonly holes: PlanarCycle[];
  readonly halfEdges: Array<readonly [number, number]>;
}

/**
 * Finds a guaranteed strictly-interior point inside a planar face `(outer, holes)`
 * via exact horizontal scanline midpoint selection between distinct vertex Y coordinates.
 */
function findInteriorPointOfFace(face: ElementaryFace): Point2D | null {
  const rings: Array<readonly Point2D[]> = [face.outer.points, ...face.holes.map((h) => h.points)];
  const ys: number[] = [];
  for (const ring of rings) {
    for (const pt of ring) {
      ys.push(pt.y);
    }
  }
  ys.sort((a, b) => a - b);

  const uniqueY: number[] = [];
  for (const y of ys) {
    if (uniqueY.length === 0 || y - uniqueY[uniqueY.length - 1]! > 1e-6) {
      uniqueY.push(y);
    }
  }
  if (uniqueY.length < 2) return null;

  // Order slabs by height descending so the widest vertical slab is tried first.
  const slabs: Array<{ readonly yMid: number; readonly h: number }> = [];
  for (let i = 0; i + 1 < uniqueY.length; i += 1) {
    const h = uniqueY[i + 1]! - uniqueY[i]!;
    if (h > 1e-6) {
      slabs.push({ yMid: (uniqueY[i]! + uniqueY[i + 1]!) * 0.5, h });
    }
  }
  slabs.sort((a, b) => b.h - a.h);

  for (const slab of slabs) {
    const yMid = slab.yMid;
    const xs: number[] = [];
    for (const ring of rings) {
      const m = ring.length;
      for (let i = 0; i < m; i += 1) {
        const a = ring[i]!;
        const b = ring[(i + 1) % m]!;
        if ((a.y < yMid && b.y > yMid) || (b.y < yMid && a.y > yMid)) {
          const t = (yMid - a.y) / (b.y - a.y);
          xs.push(a.x + t * (b.x - a.x));
        }
      }
    }
    xs.sort((a, b) => a - b);
    let bestWidth = 0;
    let bestX = 0;
    for (let i = 0; i + 1 < xs.length; i += 2) {
      const w = xs[i + 1]! - xs[i]!;
      if (w > bestWidth) {
        bestWidth = w;
        bestX = (xs[i]! + xs[i + 1]!) * 0.5;
      }
    }
    if (bestWidth > 1e-6) {
      return { x: bestX, y: yMid };
    }
  }
  return null;
}

function buildElementaryFaces(contoursList: readonly MultiPolygon2D[]): {
  readonly vertices: readonly Point2D[];
  readonly faces: readonly ElementaryFace[];
} {
  const rawSegments = collectRawSegments(contoursList);
  if (rawSegments.length === 0) {
    return { vertices: [], faces: [] };
  }

  const splits = computeSegmentSplits(rawSegments);

  // Snap vertices within SNAP_EPS using spatial grid hashing
  const vertices: Point2D[] = [];
  const cellSize = SNAP_EPS * 10;
  const grid = new Map<string, number[]>();

  const internVertex = (p: Point2D): number => {
    const gx = Math.floor(p.x / cellSize);
    const gy = Math.floor(p.y / cellSize);
    for (let ox = -1; ox <= 1; ox += 1) {
      for (let oy = -1; oy <= 1; oy += 1) {
        const bucket = grid.get(`${gx + ox},${gy + oy}`);
        if (!bucket) continue;
        for (const vid of bucket) {
          const existing = vertices[vid]!;
          if (Math.hypot(existing.x - p.x, existing.y - p.y) <= SNAP_EPS) {
            return vid;
          }
        }
      }
    }
    const vid = vertices.length;
    vertices.push({ x: p.x, y: p.y });
    const key = `${gx},${gy}`;
    const bucket = grid.get(key);
    if (bucket) {
      bucket.push(vid);
    } else {
      grid.set(key, [vid]);
    }
    return vid;
  };

  // Emit atomic undirected edges
  let edgeMap = new Map<string, readonly [number, number]>();
  const addUndirectedEdge = (map: Map<string, readonly [number, number]>, u: number, v: number): void => {
    if (u === v) return;
    const a = u < v ? u : v;
    const b = u < v ? v : u;
    map.set(`${a}:${b}`, [a, b]);
  };

  for (let i = 0; i < rawSegments.length; i += 1) {
    const seg = rawSegments[i]!;
    const ts = splits[i]!.slice().sort((a, b) => a - b);
    const uniqT: number[] = [];
    for (const t of ts) {
      if (uniqT.length === 0 || t - uniqT[uniqT.length - 1]! > SPLIT_T_EPS) {
        uniqT.push(t);
      }
    }
    const dx = seg.b.x - seg.a.x;
    const dy = seg.b.y - seg.a.y;
    for (let k = 0; k + 1 < uniqT.length; k += 1) {
      const t0 = uniqT[k]!;
      const t1 = uniqT[k + 1]!;
      const u = internVertex({ x: seg.a.x + t0 * dx, y: seg.a.y + t0 * dy });
      const v = internVertex({ x: seg.a.x + t1 * dx, y: seg.a.y + t1 * dy });
      addUndirectedEdge(edgeMap, u, v);
    }
  }

  // Ensure no snapped vertex lies strictly inside any atomic edge
  for (let pass = 0; pass < 4; pass += 1) {
    let splitOccurred = false;
    const nextMap = new Map<string, readonly [number, number]>();
    for (const [u, v] of edgeMap.values()) {
      const pa = vertices[u]!;
      const pb = vertices[v]!;
      const minX = Math.min(pa.x, pb.x) - SNAP_EPS;
      const maxX = Math.max(pa.x, pb.x) + SNAP_EPS;
      const minY = Math.min(pa.y, pb.y) - SNAP_EPS;
      const maxY = Math.max(pa.y, pb.y) + SNAP_EPS;
      const dx = pb.x - pa.x;
      const dy = pb.y - pa.y;
      const lenSq = dx * dx + dy * dy;
      const len = Math.sqrt(lenSq);
      if (len <= SNAP_EPS) continue;

      const innerSplits: Array<{ readonly vid: number; readonly t: number }> = [];
      for (let w = 0; w < vertices.length; w += 1) {
        if (w === u || w === v) continue;
        const pw = vertices[w]!;
        if (pw.x < minX || pw.x > maxX || pw.y < minY || pw.y > maxY) continue;
        const t = ((pw.x - pa.x) * dx + (pw.y - pa.y) * dy) / lenSq;
        if (t <= 1e-6 || t >= 1 - 1e-6) continue;
        const projX = pa.x + t * dx;
        const projY = pa.y + t * dy;
        if (Math.hypot(pw.x - projX, pw.y - projY) <= SNAP_EPS) {
          innerSplits.push({ vid: w, t });
        }
      }

      if (innerSplits.length === 0) {
        addUndirectedEdge(nextMap, u, v);
      } else {
        splitOccurred = true;
        innerSplits.sort((a, b) => a.t - b.t);
        let prev = u;
        for (const sp of innerSplits) {
          addUndirectedEdge(nextMap, prev, sp.vid);
          prev = sp.vid;
        }
        addUndirectedEdge(nextMap, prev, v);
      }
    }
    edgeMap = nextMap;
    if (!splitOccurred) break;
  }

  // Prune degree <= 1 dangling spurs iteratively
  const adj = new Map<number, Set<number>>();
  const ensureAdj = (v: number): Set<number> => {
    let s = adj.get(v);
    if (!s) {
      s = new Set<number>();
      adj.set(v, s);
    }
    return s;
  };
  for (const [u, v] of edgeMap.values()) {
    ensureAdj(u).add(v);
    ensureAdj(v).add(u);
  }

  const pruneQueue: number[] = [];
  for (const [v, nbrs] of adj.entries()) {
    if (nbrs.size <= 1) pruneQueue.push(v);
  }
  while (pruneQueue.length > 0) {
    const v = pruneQueue.pop()!;
    const nbrs = adj.get(v);
    if (!nbrs || nbrs.size > 1) continue;
    for (const u of nbrs) {
      const uNbrs = adj.get(u);
      if (uNbrs) {
        uNbrs.delete(v);
        if (uNbrs.size <= 1) pruneQueue.push(u);
      }
    }
    adj.delete(v);
  }

  // Compute connected components on surviving graph
  const componentOfVertex = new Map<number, number>();
  let nextCompId = 0;
  for (const v of adj.keys()) {
    if (componentOfVertex.has(v)) continue;
    const compId = nextCompId;
    nextCompId += 1;
    const stack = [v];
    componentOfVertex.set(v, compId);
    while (stack.length > 0) {
      const cur = stack.pop()!;
      for (const nxt of adj.get(cur) ?? []) {
        if (!componentOfVertex.has(nxt)) {
          componentOfVertex.set(nxt, compId);
          stack.push(nxt);
        }
      }
    }
  }

  // Build angle-sorted outgoing half-edges at every vertex
  const outgoingSorted = new Map<number, number[]>();
  for (const [v, nbrs] of adj.entries()) {
    if (nbrs.size < 2) continue;
    const pv = vertices[v]!;
    const list = Array.from(nbrs);
    list.sort((a, b) => {
      const pa = vertices[a]!;
      const pb = vertices[b]!;
      return Math.atan2(pa.y - pv.y, pa.x - pv.x) - Math.atan2(pb.y - pv.y, pb.x - pv.x);
    });
    outgoingSorted.set(v, list);
  }

  // Extract all minimal cycles using the (k - 1) left-face turn rule
  const visitedHalfEdges = new Set<string>();
  const positiveCycles: PlanarCycle[] = [];
  const negativeCycles: PlanarCycle[] = [];

  for (const [u, nbrs] of outgoingSorted.entries()) {
    for (const v of nbrs) {
      const startKey = `${u}->${v}`;
      if (visitedHalfEdges.has(startKey)) continue;

      const cycleVerts: number[] = [];
      let curU = u;
      let curV = v;
      let guard = 0;
      const maxSteps = edgeMap.size * 2 + 4;

      while (guard < maxSteps) {
        guard += 1;
        const key = `${curU}->${curV}`;
        if (visitedHalfEdges.has(key)) break;
        visitedHalfEdges.add(key);
        cycleVerts.push(curU);

        const outAtV = outgoingSorted.get(curV);
        if (!outAtV || outAtV.length === 0) break;
        const twinIdx = outAtV.indexOf(curU);
        if (twinIdx < 0) break;
        const nextV = outAtV[(twinIdx - 1 + outAtV.length) % outAtV.length]!;
        curU = curV;
        curV = nextV;
        if (curU === u && curV === v) break;
      }

      if (cycleVerts.length < 3) continue;
      const pts = cycleVerts.map((vid) => vertices[vid]!);
      const area = computePolygonSignedArea(pts);
      const compId = componentOfVertex.get(cycleVerts[0]!) ?? -1;
      if (area > AREA_EPS) {
        positiveCycles.push({ vertexIds: cycleVerts, points: pts, signedArea: area, componentId: compId });
      } else if (area < -AREA_EPS) {
        negativeCycles.push({ vertexIds: cycleVerts, points: pts, signedArea: area, componentId: compId });
      }
    }
  }

  // Construct elementary faces and attach nested negative outer cycles as holes
  const faces: ElementaryFace[] = positiveCycles.map((outer) => {
    const halfEdges: Array<readonly [number, number]> = [];
    const m = outer.vertexIds.length;
    for (let i = 0; i < m; i += 1) {
      halfEdges.push([outer.vertexIds[i]!, outer.vertexIds[(i + 1) % m]!]);
    }
    return { outer, holes: [], halfEdges };
  });

  for (const neg of negativeCycles) {
    const samplePt = neg.points[0]!;
    const negAbsArea = Math.abs(neg.signedArea);
    let bestParent: ElementaryFace | null = null;
    let bestArea = Number.POSITIVE_INFINITY;

    for (const face of faces) {
      if (face.outer.componentId === neg.componentId) continue;
      if (face.outer.signedArea <= negAbsArea + AREA_EPS) continue;
      if (face.outer.signedArea >= bestArea) continue;
      if (pointInRing(samplePt, face.outer.points)) {
        bestArea = face.outer.signedArea;
        bestParent = face;
      }
    }

    if (bestParent) {
      bestParent.holes.push(neg);
      const m = neg.vertexIds.length;
      for (let i = 0; i < m; i += 1) {
        bestParent.halfEdges.push([neg.vertexIds[i]!, neg.vertexIds[(i + 1) % m]!]);
      }
    }
  }

  return { vertices, faces };
}

/**
 * Merges a selected subset of elementary faces by cancelling opposite twin half-edges
 * and tracing the surviving boundary half-edges into clean simplified closed rings.
 */
function mergeSelectedFacesToContours(
  vertices: readonly Point2D[],
  selectedFaces: readonly ElementaryFace[],
): Point2D[][] {
  if (selectedFaces.length === 0) return [];

  // Count directed half-edges and cancel opposite pairs (u->v cancels v->u)
  const edgeCounts = new Map<string, number>();
  const addEdge = (u: number, v: number): void => {
    const revKey = `${v}->${u}`;
    const revCount = edgeCounts.get(revKey) ?? 0;
    if (revCount > 0) {
      if (revCount === 1) {
        edgeCounts.delete(revKey);
      } else {
        edgeCounts.set(revKey, revCount - 1);
      }
      return;
    }
    const key = `${u}->${v}`;
    edgeCounts.set(key, (edgeCounts.get(key) ?? 0) + 1);
  };

  for (const face of selectedFaces) {
    for (const [u, v] of face.halfEdges) {
      addEdge(u, v);
    }
  }

  // Build adjacency of surviving directed half-edges
  const outgoing = new Map<number, number[]>();
  const edgeList: Array<readonly [number, number]> = [];
  for (const [key, count] of edgeCounts.entries()) {
    const parts = key.split('->');
    const u = Number(parts[0]);
    const v = Number(parts[1]);
    for (let c = 0; c < count; c += 1) {
      edgeList.push([u, v]);
      const arr = outgoing.get(u);
      if (arr) {
        arr.push(v);
      } else {
        outgoing.set(u, [v]);
      }
    }
  }

  // Trace closed boundary rings, resolving pinch vertices by sharpest left turn
  const rings: Point2D[][] = [];
  const usedEdgeIndices = new Map<string, number>();
  const takeAvailableTarget = (u: number, prevU: number | null): number | null => {
    const targets = outgoing.get(u);
    if (!targets || targets.length === 0) return null;
    if (targets.length === 1 || prevU === null) {
      return targets.shift()!;
    }
    // Choose the outgoing edge with smallest positive CW angle from incoming reverse (u -> prevU)
    const pu = vertices[u]!;
    const pPrev = vertices[prevU]!;
    const revAngle = Math.atan2(pPrev.y - pu.y, pPrev.x - pu.x);
    let bestIdx = 0;
    let bestDelta = Number.POSITIVE_INFINITY;
    for (let i = 0; i < targets.length; i += 1) {
      const pv = vertices[targets[i]!]!;
      const outAngle = Math.atan2(pv.y - pu.y, pv.x - pu.x);
      let delta = revAngle - outAngle;
      while (delta <= 1e-12) delta += 2 * Math.PI;
      while (delta > 2 * Math.PI + 1e-12) delta -= 2 * Math.PI;
      if (delta < bestDelta) {
        bestDelta = delta;
        bestIdx = i;
      }
    }
    const chosen = targets[bestIdx]!;
    targets.splice(bestIdx, 1);
    return chosen;
  };

  // Mark unused helper reference cleanly
  void usedEdgeIndices;

  for (const [startU] of edgeList) {
    while ((outgoing.get(startU)?.length ?? 0) > 0) {
      const firstV = takeAvailableTarget(startU, null);
      if (firstV === null) break;
      const ringVerts: number[] = [startU];
      let prev = startU;
      let curr = firstV;
      let guard = 0;
      const maxSteps = edgeList.length + 4;
      while (curr !== startU && guard < maxSteps) {
        guard += 1;
        ringVerts.push(curr);
        const nxt = takeAvailableTarget(curr, prev);
        if (nxt === null) break;
        prev = curr;
        curr = nxt;
      }
      if (ringVerts.length >= 3) {
        const simplified = simplifyColinearRing(ringVerts.map((vid) => vertices[vid]!));
        if (simplified.length >= 3 && Math.abs(computePolygonSignedArea(simplified)) > AREA_EPS) {
          rings.push(simplified);
        }
      }
    }
  }

  return rings;
}

type BinaryBooleanOp = 'union' | 'intersect' | 'subtract' | 'combine';

/**
 * Evaluates an exact binary 2D boolean operation on two multi-polygon contour sets.
 */
function evaluateBinaryBooleanContours(
  op: BinaryBooleanOp,
  polyA: MultiPolygon2D,
  polyB: MultiPolygon2D,
  fillRuleA: 'nonzero' | 'evenodd' = 'nonzero',
  fillRuleB: 'nonzero' | 'evenodd' = 'nonzero',
): Point2D[][] {
  const aEmpty = computeContoursArea(polyA) <= AREA_EPS;
  const bEmpty = computeContoursArea(polyB) <= AREA_EPS;

  if (aEmpty && bEmpty) return [];
  if (aEmpty) {
    if (op === 'union' || op === 'combine') {
      return normalizeContoursWinding(polyB, fillRuleB);
    }
    return [];
  }
  if (bEmpty) {
    if (op === 'union' || op === 'subtract' || op === 'combine') {
      return normalizeContoursWinding(polyA, fillRuleA);
    }
    return [];
  }

  const { vertices, faces } = buildElementaryFaces([polyA, polyB]);
  const kept: ElementaryFace[] = [];

  for (const face of faces) {
    const pt = findInteriorPointOfFace(face);
    if (!pt) continue;
    const inA = pointInMultiPolygon(pt, polyA, fillRuleA);
    const inB = pointInMultiPolygon(pt, polyB, fillRuleB);

    let keep = false;
    if (op === 'union') {
      keep = inA || inB;
    } else if (op === 'intersect') {
      keep = inA && inB;
    } else if (op === 'subtract') {
      keep = inA && !inB;
    } else if (op === 'combine') {
      keep = inA !== inB;
    }

    if (keep) {
      kept.push(face);
    }
  }

  return mergeSelectedFacesToContours(vertices, kept);
}

/**
 * Simplifies / normalizes a single operand's contours to canonical CCW outer + CW hole rings.
 */
function normalizeContoursWinding(
  poly: MultiPolygon2D,
  fillRule: 'nonzero' | 'evenodd' = 'nonzero',
): Point2D[][] {
  if (poly.length === 0) return [];
  const { vertices, faces } = buildElementaryFaces([poly]);
  const kept: ElementaryFace[] = [];
  for (const face of faces) {
    const pt = findInteriorPointOfFace(face);
    if (!pt) continue;
    if (pointInMultiPolygon(pt, poly, fillRule)) {
      kept.push(face);
    }
  }
  return mergeSelectedFacesToContours(vertices, kept);
}

/**
 * Splits a multi-contour shape into independent connected components (each outer ring paired with its direct holes),
 * sorted top-to-bottom, left-to-right to match upstream `shape_boolean.py`.
 */
function splitIntoConnectedComponents(contours: MultiPolygon2D): Point2D[][][] {
  const outers: Array<{ readonly ring: Point2D[]; readonly area: number; readonly holes: Point2D[][] }> = [];
  const holes: Array<{ readonly ring: Point2D[]; readonly absArea: number }> = [];

  for (const ring of contours) {
    const area = computePolygonSignedArea(ring);
    if (area > AREA_EPS) {
      outers.push({ ring: ring.map((p) => ({ ...p })), area, holes: [] });
    } else if (area < -AREA_EPS) {
      holes.push({ ring: ring.map((p) => ({ ...p })), absArea: Math.abs(area) });
    }
  }

  for (const hole of holes) {
    const sample = hole.ring[0]!;
    let bestOuter: (typeof outers)[number] | null = null;
    let bestArea = Number.POSITIVE_INFINITY;
    for (const outer of outers) {
      if (outer.area <= hole.absArea + AREA_EPS) continue;
      if (outer.area >= bestArea) continue;
      if (pointInRing(sample, outer.ring)) {
        bestArea = outer.area;
        bestOuter = outer;
      }
    }
    if (bestOuter) {
      bestOuter.holes.push(hole.ring);
    }
  }

  const components: Point2D[][][] = outers
    .map((o) => [o.ring, ...o.holes])
    .filter((comp) => computeContoursArea(comp) > AREA_EPS);

  components.sort((a, b) => {
    const ba = computeContoursBounds(a);
    const bb = computeContoursBounds(b);
    const dy = Math.round(ba.minY * 100) - Math.round(bb.minY * 100);
    if (dy !== 0) return dy;
    return Math.round(ba.minX * 100) - Math.round(bb.minX * 100);
  });

  return components;
}

function buildFragmentResult(contours: MultiPolygon2D, precision: number): BooleanFragmentResult {
  return {
    pathD: contoursToSvgPathD(contours, precision),
    contours,
    bounds: computeContoursBounds(contours),
    area: computeContoursArea(contours),
  };
}

function evaluatePureTsBooleanOp(
  op: BooleanOpKind,
  shapes: readonly BooleanOperandShape[],
  options?: BooleanEvaluateOptions,
): BooleanOpResult {
  if (shapes.length === 0) {
    return {
      op,
      backend: 'pure-ts',
      pathD: '',
      fragments: [],
      contours: [],
      bounds: EMPTY_BOUNDS,
      area: 0,
      isEmpty: true,
    };
  }

  const precision = options?.precision ?? 4;
  const operandPolys = shapes.map((s) => ({
    contours: normalizeContoursWinding(
      operandToContours(s),
      s.type === 'path' && s.fillRule ? s.fillRule : 'nonzero',
    ),
  }));

  if (operandPolys.length === 1) {
    const single = operandPolys[0]!.contours;
    const area = computeContoursArea(single);
    const isEmpty = area <= AREA_EPS;
    const frag = isEmpty ? [] : [buildFragmentResult(single, precision)];
    return {
      op,
      backend: 'pure-ts',
      pathD: isEmpty ? '' : contoursToSvgPathD(single, precision),
      fragments: frag,
      contours: single,
      bounds: computeContoursBounds(single),
      area,
      isEmpty,
    };
  }

  if (op === 'fragment') {
    let pieces: Point2D[][][] = [];
    let covered: Point2D[][] | null = null;

    for (const { contours: operand } of operandPolys) {
      if (computeContoursArea(operand) <= AREA_EPS) continue;
      const nextPieces: Point2D[][][] = [];
      for (const piece of pieces) {
        const diff = evaluateBinaryBooleanContours('subtract', piece, operand);
        if (computeContoursArea(diff) > AREA_EPS) {
          nextPieces.push(diff);
        }
        const inter = evaluateBinaryBooleanContours('intersect', piece, operand);
        if (computeContoursArea(inter) > AREA_EPS) {
          nextPieces.push(inter);
        }
      }
      const unique = covered ? evaluateBinaryBooleanContours('subtract', operand, covered) : operand;
      if (computeContoursArea(unique) > AREA_EPS) {
        nextPieces.push(unique);
      }
      pieces = nextPieces;
      covered = covered ? evaluateBinaryBooleanContours('union', covered, operand) : operand;
    }

    const components: Point2D[][][] = [];
    for (const piece of pieces) {
      components.push(...splitIntoConnectedComponents(piece));
    }
    components.sort((a, b) => {
      const ba = computeContoursBounds(a);
      const bb = computeContoursBounds(b);
      const dy = Math.round(ba.minY * 100) - Math.round(bb.minY * 100);
      if (dy !== 0) return dy;
      return Math.round(ba.minX * 100) - Math.round(bb.minX * 100);
    });

    const fragments = components.map((comp) => buildFragmentResult(comp, precision));
    const allContours = components.flat();
    const totalArea = fragments.reduce((acc, f) => acc + f.area, 0);
    return {
      op,
      backend: 'pure-ts',
      pathD: fragments.map((f) => f.pathD).filter(Boolean).join(' '),
      fragments,
      contours: allContours,
      bounds: computeContoursBounds(allContours),
      area: totalArea,
      isEmpty: fragments.length === 0,
    };
  }

  if (op === 'partition') {
    const subject = operandPolys[0]!.contours;
    const cutters = operandPolys.slice(1).map((o) => o.contours);
    let pieces: Point2D[][][] = [];

    if (options?.excludeCutters) {
      let remaining = subject;
      for (const cutter of cutters) {
        remaining = evaluateBinaryBooleanContours('subtract', remaining, cutter);
        if (computeContoursArea(remaining) <= AREA_EPS) break;
      }
      if (computeContoursArea(remaining) > AREA_EPS) {
        pieces = [remaining];
      }
    } else {
      pieces = computeContoursArea(subject) > AREA_EPS ? [subject] : [];
      for (const cutter of cutters) {
        if (computeContoursArea(cutter) <= AREA_EPS) continue;
        const nextPieces: Point2D[][][] = [];
        for (const piece of pieces) {
          const diff = evaluateBinaryBooleanContours('subtract', piece, cutter);
          if (computeContoursArea(diff) > AREA_EPS) {
            nextPieces.push(diff);
          }
          const inter = evaluateBinaryBooleanContours('intersect', piece, cutter);
          if (computeContoursArea(inter) > AREA_EPS) {
            nextPieces.push(inter);
          }
        }
        pieces = nextPieces;
      }
    }

    const components: Point2D[][][] = [];
    for (const piece of pieces) {
      components.push(...splitIntoConnectedComponents(piece));
    }
    components.sort((a, b) => {
      const ba = computeContoursBounds(a);
      const bb = computeContoursBounds(b);
      const dy = Math.round(ba.minY * 100) - Math.round(bb.minY * 100);
      if (dy !== 0) return dy;
      return Math.round(ba.minX * 100) - Math.round(bb.minX * 100);
    });

    const fragments = components.map((comp) => buildFragmentResult(comp, precision));
    const allContours = components.flat();
    const totalArea = fragments.reduce((acc, f) => acc + f.area, 0);
    return {
      op,
      backend: 'pure-ts',
      pathD: fragments.map((f) => f.pathD).filter(Boolean).join(' '),
      fragments,
      contours: allContours,
      bounds: computeContoursBounds(allContours),
      area: totalArea,
      isEmpty: fragments.length === 0,
    };
  }

  // Binary fold operations: union | intersect | subtract | combine
  let acc = operandPolys[0]!.contours;
  for (let i = 1; i < operandPolys.length; i += 1) {
    acc = evaluateBinaryBooleanContours(op, acc, operandPolys[i]!.contours);
    if ((op === 'intersect' || op === 'subtract') && computeContoursArea(acc) <= AREA_EPS) {
      acc = [];
      break;
    }
  }

  const area = computeContoursArea(acc);
  const isEmpty = area <= AREA_EPS;
  const pathD = isEmpty ? '' : contoursToSvgPathD(acc, precision);
  const bounds = isEmpty ? EMPTY_BOUNDS : computeContoursBounds(acc);
  const fragments = isEmpty ? [] : [{ pathD, contours: acc, bounds, area }];

  return {
    op,
    backend: 'pure-ts',
    pathD,
    fragments,
    contours: acc,
    bounds,
    area,
    isEmpty,
  };
}

/**
 * Pure TypeScript 2D polygon boolean evaluation entry point.
 * Works 100% offline with zero native C/Python dependencies.
 */
export function evaluateShapeBooleanOp(
  op: BooleanOpKind,
  shapes: readonly BooleanOperandShape[],
  options?: BooleanEvaluateOptions,
): BooleanOpResult {
  return evaluatePureTsBooleanOp(op, shapes, options);
}

// ---------------------------------------------------------------------------
// PathKit WASM Engine Adapter + Factory
// ---------------------------------------------------------------------------

function evaluateWithPathKitWasm(
  pathKit: PathKitWasmLike,
  op: BooleanOpKind,
  shapes: readonly BooleanOperandShape[],
  options?: BooleanEvaluateOptions,
): BooleanOpResult {
  if (op === 'fragment' || op === 'partition' || shapes.length < 2) {
    // Delegate multi-piece Venn/partition decomposition to exact pure-TS planar engine
    return evaluatePureTsBooleanOp(op, shapes, options);
  }

  const opMap: Record<BinaryBooleanOp, unknown> = {
    union: pathKit.PathOp.UNION,
    intersect: pathKit.PathOp.INTERSECT,
    subtract: pathKit.PathOp.DIFFERENCE,
    combine: pathKit.PathOp.XOR,
  };

  const precision = options?.precision ?? 4;
  const allocated: PathKitPathLike[] = [];
  try {
    const toPkPath = (shape: BooleanOperandShape): PathKitPathLike => {
      const d =
        shape.type === 'path' && !shape.transform
          ? shape.d
          : contoursToSvgPathD(operandToContours(shape), precision);
      const p = pathKit.FromSVGString(d);
      allocated.push(p);
      return p;
    };

    let current = toPkPath(shapes[0]!);
    for (let i = 1; i < shapes.length; i += 1) {
      const next = toPkPath(shapes[i]!);
      if (typeof pathKit.MakeFromOp === 'function') {
        const merged = pathKit.MakeFromOp(current, next, opMap[op]);
        if (!merged) {
          throw new Error(`PathKit MakeFromOp returned null for op=${op}`);
        }
        allocated.push(merged);
        current = merged;
      } else if (typeof current.op === 'function') {
        const ok = current.op(next, opMap[op]);
        if (!ok) {
          throw new Error(`PathKit Path.op failed for op=${op}`);
        }
      } else {
        return evaluatePureTsBooleanOp(op, shapes, options);
      }
    }
    if (typeof current.simplify === 'function') {
      current.simplify();
    }
    const svgD = current.toSVGString().trim();
    const contours = normalizeContoursWinding(parseSvgPathToContours(svgD));
    const area = computeContoursArea(contours);
    const isEmpty = area <= AREA_EPS;
    const bounds = isEmpty ? EMPTY_BOUNDS : computeContoursBounds(contours);
    const normalizedD = isEmpty ? '' : svgD;
    return {
      op,
      backend: 'pathkit-wasm',
      pathD: normalizedD,
      fragments: isEmpty ? [] : [{ pathD: normalizedD, contours, bounds, area }],
      contours,
      bounds,
      area,
      isEmpty,
    };
  } catch {
    return evaluatePureTsBooleanOp(op, shapes, options);
  } finally {
    for (const p of allocated) {
      try {
        p.delete();
      } catch {
        // ignore cleanup error
      }
    }
  }
}

/**
 * Creates a `PathBooleanEnginePort`, preferring optional `pathkit-wasm` when installed
 * and seamlessly falling back to the built-in pure TypeScript 2D boolean engine.
 */
export async function createGeometryBooleanEngine(options?: {
  readonly preferWasm?: boolean;
}): Promise<PathBooleanEnginePort> {
  if (options?.preferWasm !== false) {
    const loaded = await loadOptionalPathKitWasm();
    if (loaded.available && loaded.module) {
      const pk = loaded.module;
      return {
        backend: 'pathkit-wasm',
        evaluate(op, shapes, evalOptions) {
          return evaluateWithPathKitWasm(pk, op, shapes, evalOptions);
        },
      };
    }
  }

  return {
    backend: 'pure-ts',
    evaluate(op, shapes, evalOptions) {
      return evaluatePureTsBooleanOp(op, shapes, evalOptions);
    },
  };
}

// ---------------------------------------------------------------------------
// Text Outline Engine Port (HarfBuzz WASM + Pure TS Font-Metrics Fallback)
// ---------------------------------------------------------------------------

interface FontAdvancesTable {
  readonly families: Readonly<
    Record<string, Readonly<Record<string, { readonly advances?: Readonly<Record<string, number>> }>>>
  >;
}

let cachedFontAdvances: FontAdvancesTable | null = null;

function getFontAdvancesTable(): FontAdvancesTable {
  if (cachedFontAdvances) return cachedFontAdvances;
  try {
    const raw = readCompilerAssetUtf8('font_advances.json');
    cachedFontAdvances = JSON.parse(raw) as FontAdvancesTable;
  } catch {
    cachedFontAdvances = { families: {} };
  }
  return cachedFontAdvances;
}

function isCjkOrFullwidthCodePoint(cp: number): boolean {
  return (
    (cp >= 0x3000 && cp <= 0x303f) ||
    (cp >= 0x3040 && cp <= 0x30ff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xff00 && cp <= 0xffef)
  );
}

function resolveAdvanceEm(
  ch: string,
  fontFamily: string | undefined,
  bold: boolean,
  italic: boolean,
): number {
  const cp = ch.codePointAt(0) ?? 0;
  if (isCjkOrFullwidthCodePoint(cp)) {
    return 1.0;
  }
  const table = getFontAdvancesTable();
  const candidates = (fontFamily ?? 'arial')
    .split(',')
    .map((s) => s.trim().replace(/^["']|["']$/g, '').toLowerCase())
    .filter(Boolean);
  let familyEntry = table.families.arial;
  for (const cand of candidates) {
    if (table.families[cand]) {
      familyEntry = table.families[cand];
      break;
    }
  }
  const styleKey = bold && italic ? 'bold-italic' : bold ? 'bold' : italic ? 'italic' : 'regular';
  const advances = familyEntry?.[styleKey]?.advances ?? familyEntry?.regular?.advances;
  const hit = advances?.[ch];
  if (typeof hit === 'number' && Number.isFinite(hit)) {
    return hit;
  }
  if (ch === ' ') return 0.28;
  if (ch >= 'A' && ch <= 'Z') return 0.65;
  return 0.55;
}

function isBoldWeight(weight: string | number | undefined): boolean {
  if (typeof weight === 'number') return weight >= 600;
  if (typeof weight === 'string') {
    const low = weight.trim().toLowerCase();
    if (low === 'bold' || low === 'bolder') return true;
    const parsed = Number(low);
    return Number.isFinite(parsed) && parsed >= 600;
  }
  return false;
}

function outlineTextPureTs(request: TextOutlineRequest): TextOutlineResult {
  const fontSize = Number.isFinite(request.fontSizePx) && request.fontSizePx > 0 ? request.fontSizePx : 16;
  const bold = isBoldWeight(request.fontWeight);
  const italic = Boolean(request.italic);
  const originX = request.x ?? 0;
  const originY = request.y ?? 0;
  const ascent = fontSize * 0.8;
  const descent = fontSize * 0.2;

  const glyphs: TextOutlineGlyphDescriptor[] = [];
  const pathParts: string[] = [];
  let cursorX = originX;

  for (const ch of Array.from(request.text)) {
    const cp = ch.codePointAt(0) ?? 0;
    const advEm = resolveAdvanceEm(ch, request.fontFamily, bold, italic);
    const xAdvance = advEm * fontSize;
    const isWhitespace = /\s/.test(ch);
    const pad = isWhitespace ? 0 : Math.min(xAdvance * 0.06, fontSize * 0.04);
    const gx0 = cursorX + pad;
    const gx1 = Math.max(gx0, cursorX + xAdvance - pad);
    const gy0 = originY - ascent;
    const gy1 = originY + descent;

    const pathD =
      isWhitespace || gx1 - gx0 <= 1e-4
        ? ''
        : `M ${formatNum(gx0, 3)} ${formatNum(gy0, 3)} L ${formatNum(gx1, 3)} ${formatNum(gy0, 3)} L ${formatNum(gx1, 3)} ${formatNum(gy1, 3)} L ${formatNum(gx0, 3)} ${formatNum(gy1, 3)} Z`;

    if (pathD) pathParts.push(pathD);

    glyphs.push({
      char: ch,
      codePoint: cp,
      xAdvance,
      xOffset: 0,
      yOffset: 0,
      bounds: {
        x: gx0,
        y: gy0,
        width: Math.max(0, gx1 - gx0),
        height: gy1 - gy0,
        minX: gx0,
        minY: gy0,
        maxX: gx1,
        maxY: gy1,
      },
      pathD,
    });
    cursorX += xAdvance;
  }

  const totalAdvancePx = cursorX - originX;
  const bounds: BoundingBox2D =
    glyphs.length === 0
      ? EMPTY_BOUNDS
      : {
          x: originX,
          y: originY - ascent,
          width: totalAdvancePx,
          height: ascent + descent,
          minX: originX,
          minY: originY - ascent,
          maxX: originX + totalAdvancePx,
          maxY: originY + descent,
        };

  return {
    backend: 'pure-ts-metrics',
    text: request.text,
    totalAdvancePx,
    bounds,
    glyphs,
    combinedPathD: pathParts.join(' '),
  };
}

function outlineTextWithHarfBuzz(hb: HarfBuzzWasmLike, request: TextOutlineRequest): TextOutlineResult {
  if (!request.fontBytes || request.fontBytes.byteLength === 0) {
    return outlineTextPureTs(request);
  }
  const fontSize = Number.isFinite(request.fontSizePx) && request.fontSizePx > 0 ? request.fontSizePx : 16;
  const originX = request.x ?? 0;
  const originY = request.y ?? 0;

  let blob: { destroy(): void } | null = null;
  let face: { destroy(): void; upem?: number } | null = null;
  let font: ReturnType<HarfBuzzWasmLike['createFont']> | null = null;
  let buffer: ReturnType<HarfBuzzWasmLike['createBuffer']> | null = null;

  try {
    blob = hb.createBlob(request.fontBytes);
    face = hb.createFace(blob, 0);
    font = hb.createFont(face);
    const upem = typeof face.upem === 'number' && face.upem > 0 ? face.upem : 1000;
    const scale = fontSize / upem;
    buffer = hb.createBuffer();
    buffer.addText(request.text);
    buffer.guessSegmentProperties();
    hb.shape(font, buffer);

    const shaped = buffer.json();
    const glyphs: TextOutlineGlyphDescriptor[] = [];
    const pathParts: string[] = [];
    let cursorX = originX;
    const ascent = fontSize * 0.8;
    const descent = fontSize * 0.2;

    for (const item of shaped) {
      const ch = request.text[item.cl] ?? '';
      const xAdvance = item.ax * scale;
      const xOffset = item.dx * scale;
      const yOffset = -item.dy * scale;
      const rawPath = typeof font.glyphToPath === 'function' ? font.glyphToPath(item.g) : '';
      const gx0 = cursorX + xOffset;
      const gy0 = originY + yOffset - ascent;
      const pathD =
        rawPath ||
        `M ${formatNum(gx0, 3)} ${formatNum(gy0, 3)} L ${formatNum(gx0 + xAdvance, 3)} ${formatNum(gy0, 3)} L ${formatNum(gx0 + xAdvance, 3)} ${formatNum(gy0 + ascent + descent, 3)} L ${formatNum(gx0, 3)} ${formatNum(gy0 + ascent + descent, 3)} Z`;
      if (pathD) pathParts.push(pathD);

      glyphs.push({
        char: ch,
        codePoint: ch.codePointAt(0) ?? 0,
        xAdvance,
        xOffset,
        yOffset,
        bounds: {
          x: gx0,
          y: gy0,
          width: Math.max(0, xAdvance),
          height: ascent + descent,
          minX: gx0,
          minY: gy0,
          maxX: gx0 + Math.max(0, xAdvance),
          maxY: gy0 + ascent + descent,
        },
        pathD,
      });
      cursorX += xAdvance;
    }

    const totalAdvancePx = cursorX - originX;
    return {
      backend: 'harfbuzzjs-wasm',
      text: request.text,
      totalAdvancePx,
      bounds: {
        x: originX,
        y: originY - ascent,
        width: totalAdvancePx,
        height: ascent + descent,
        minX: originX,
        minY: originY - ascent,
        maxX: originX + totalAdvancePx,
        maxY: originY + descent,
      },
      glyphs,
      combinedPathD: pathParts.join(' '),
    };
  } catch {
    return outlineTextPureTs(request);
  } finally {
    try {
      buffer?.destroy();
    } catch {
      // ignore
    }
    try {
      font?.destroy();
    } catch {
      // ignore
    }
    try {
      face?.destroy();
    } catch {
      // ignore
    }
    try {
      blob?.destroy();
    } catch {
      // ignore
    }
  }
}

/**
 * Creates a `TextOutlineEnginePort`, preferring optional `harfbuzzjs` when installed
 * and seamlessly falling back to deterministic pure TypeScript font-metrics descriptors.
 */
export async function createTextOutlineEngine(options?: {
  readonly preferWasm?: boolean;
}): Promise<TextOutlineEnginePort> {
  if (options?.preferWasm !== false) {
    const loaded = await loadOptionalHarfBuzzWasm();
    if (loaded.available && loaded.module) {
      const hb = loaded.module;
      return {
        backend: 'harfbuzzjs-wasm',
        outlineText(request) {
          return outlineTextWithHarfBuzz(hb, request);
        },
      };
    }
  }

  return {
    backend: 'pure-ts-metrics',
    outlineText(request) {
      return outlineTextPureTs(request);
    },
  };
}
