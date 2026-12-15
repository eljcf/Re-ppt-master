import { ANGLE_UNITS_PER_DEG, pxToEmu } from '../types.js';

/**
 * 2D affine transformation matrix `[a, b, c, d, e, f]` matching SVG's `matrix(a b c d e f)`:
 * - `x' = a * x + c * y + e`
 * - `y' = b * x + d * y + f`
 */
export type AffineMatrix = readonly [number, number, number, number, number, number];

export const IDENTITY_MATRIX: AffineMatrix = [1, 0, 0, 1, 0, 0];

/** Cubic Bézier quarter-circle approximation constant: `(4 / 3) * (sqrt(2) - 1)`. */
export const BEZIER_QUARTER_CIRCLE_K = (4 * (Math.SQRT2 - 1)) / 3;

export interface Point2D {
  readonly x: number;
  readonly y: number;
}

export type RawPathCommandCode =
  | 'M'
  | 'm'
  | 'L'
  | 'l'
  | 'H'
  | 'h'
  | 'V'
  | 'v'
  | 'C'
  | 'c'
  | 'S'
  | 's'
  | 'Q'
  | 'q'
  | 'T'
  | 't'
  | 'A'
  | 'a'
  | 'Z'
  | 'z';

export interface RawPathCommand {
  readonly cmd: RawPathCommandCode;
  readonly args: readonly number[];
}

export interface NormalizedPathCommand {
  readonly cmd: 'M' | 'L' | 'C' | 'Z';
  readonly args: readonly number[];
}

export interface CustomGeomResult {
  readonly xEmu: number;
  readonly yEmu: number;
  readonly cxEmu: number;
  readonly cyEmu: number;
  readonly minXPx: number;
  readonly minYPx: number;
  readonly widthPx: number;
  readonly heightPx: number;
  readonly custGeomXml: string;
}

export interface DecomposedRectTransform {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly rotationDeg: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  readonly hasSkew: boolean;
}

/**
 * Multiplies two 2D affine matrices `m1 * m2`.
 */
export function multiplyMatrix(m1: AffineMatrix, m2: AffineMatrix): AffineMatrix {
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

/**
 * Applies a 2D affine matrix `m` to point `(x, y)`.
 */
export function applyMatrix(m: AffineMatrix, x: number, y: number): Point2D {
  return {
    x: m[0] * x + m[2] * y + m[4],
    y: m[1] * x + m[3] * y + m[5],
  };
}

/**
 * Returns the geometric-mean linear scale `sqrt(|det(m)|)` of an affine matrix.
 */
export function matrixLinearScale(m: AffineMatrix): number {
  return Math.sqrt(Math.abs(m[0] * m[3] - m[1] * m[2]));
}

const TRANSFORM_OP_RE = /([A-Za-z]+)\s*\(([^()]*)\)/g;
const NUMBER_TOKEN_RE = /[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?/g;

function extractNumbers(raw: string): number[] {
  const out: number[] = [];
  for (const match of raw.matchAll(NUMBER_TOKEN_RE)) {
    const n = Number(match[0]);
    if (Number.isFinite(n)) {
      out.push(n);
    }
  }
  return out;
}

/**
 * Parses an SVG `transform` attribute string into a single composed 2D affine matrix.
 * Supports `matrix`, `translate`, `scale`, `rotate(a [, cx, cy])`, `skewX`, and `skewY`.
 */
export function parseTransformAttr(transformStr: string | null | undefined): AffineMatrix {
  if (!transformStr || !transformStr.trim()) {
    return IDENTITY_MATRIX;
  }

  let acc: AffineMatrix = IDENTITY_MATRIX;
  for (const match of transformStr.matchAll(TRANSFORM_OP_RE)) {
    const op = match[1]!.toLowerCase();
    const args = extractNumbers(match[2] ?? '');

    let next: AffineMatrix | null = null;
    if (op === 'matrix' && args.length >= 6) {
      next = [args[0]!, args[1]!, args[2]!, args[3]!, args[4]!, args[5]!];
    } else if (op === 'translate' && args.length >= 1) {
      const tx = args[0]!;
      const ty = args[1] ?? 0;
      next = [1, 0, 0, 1, tx, ty];
    } else if (op === 'scale' && args.length >= 1) {
      const sx = args[0]!;
      const sy = args[1] ?? sx;
      next = [sx, 0, 0, sy, 0, 0];
    } else if (op === 'rotate' && args.length >= 1) {
      const rad = (args[0]! * Math.PI) / 180;
      const cosA = Math.cos(rad);
      const sinA = Math.sin(rad);
      const rot: AffineMatrix = [cosA, sinA, -sinA, cosA, 0, 0];
      if (args.length >= 3) {
        const cx = args[1]!;
        const cy = args[2]!;
        next = multiplyMatrix(
          multiplyMatrix([1, 0, 0, 1, cx, cy], rot),
          [1, 0, 0, 1, -cx, -cy],
        );
      } else {
        next = rot;
      }
    } else if (op === 'skewx' && args.length >= 1) {
      const rad = (args[0]! * Math.PI) / 180;
      next = [1, 0, Math.tan(rad), 1, 0, 0];
    } else if (op === 'skewy' && args.length >= 1) {
      const rad = (args[0]! * Math.PI) / 180;
      next = [1, Math.tan(rad), 0, 1, 0, 0];
    }

    if (next) {
      acc = multiplyMatrix(acc, next);
    }
  }

  return acc;
}

/**
 * Decomposes an affine matrix applied to an axis-aligned rectangle `(x, y, width, height)`
 * into a DrawingML `<a:xfrm>` center-preserving frame (`x, y, width, height, rotationDeg, flipH, flipV`).
 * Sets `hasSkew = true` when the transformed basis vectors are not orthogonal.
 */
export function decomposeTransformForRect(
  matrix: AffineMatrix,
  x: number,
  y: number,
  width: number,
  height: number,
): DecomposedRectTransform {
  const [a, b, c, d] = matrix;
  const det = a * d - b * c;
  const col1Len = Math.hypot(a, b);
  const col2Len = Math.hypot(c, d);
  const dot = a * c + b * d;
  const hasSkew = col1Len > 1e-9 && col2Len > 1e-9 && Math.abs(dot) / (col1Len * col2Len) > 1e-3;

  const center = applyMatrix(matrix, x + width / 2, y + height / 2);
  const outW = Math.abs(width) * col1Len;
  const outH = Math.abs(height) * col2Len;

  let flipH = false;
  let flipV = false;
  let rotRad = Math.atan2(b, a);
  if (det < 0) {
    // Reflection: represent as flipH with adjusted rotation angle
    flipH = true;
    rotRad = Math.atan2(-b, -a);
  }
  let rotationDeg = (rotRad * 180) / Math.PI;
  rotationDeg = ((rotationDeg % 360) + 360) % 360;
  if (Math.abs(rotationDeg) < 1e-4 || Math.abs(rotationDeg - 360) < 1e-4) {
    rotationDeg = 0;
  }

  return {
    x: center.x - outW / 2,
    y: center.y - outH / 2,
    width: outW,
    height: outH,
    rotationDeg,
    flipH,
    flipV,
    hasSkew,
  };
}

/**
 * Formats DrawingML `<a:xfrm>` optional attributes (`rot`, `flipH`, `flipV`).
 */
export function formatXfrmAttributes(options: {
  readonly rotationDeg?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}): string {
  const parts: string[] = [];
  if (options.rotationDeg !== undefined && Math.abs(options.rotationDeg) > 1e-4) {
    const rot = Math.round(((options.rotationDeg % 360) + 360) % 360 * ANGLE_UNITS_PER_DEG) % (360 * ANGLE_UNITS_PER_DEG);
    if (rot !== 0) {
      parts.push(` rot="${rot}"`);
    }
  }
  if (options.flipH) {
    parts.push(' flipH="1"');
  }
  if (options.flipV) {
    parts.push(' flipV="1"');
  }
  return parts.join('');
}

// ---------------------------------------------------------------------------
// SVG Path `d` Parser & Normalizer
// ---------------------------------------------------------------------------

const COMMAND_ARITY: Readonly<Record<string, number>> = {
  M: 2,
  m: 2,
  L: 2,
  l: 2,
  H: 1,
  h: 1,
  V: 1,
  v: 1,
  C: 6,
  c: 6,
  S: 4,
  s: 4,
  Q: 4,
  q: 4,
  T: 2,
  t: 2,
  A: 7,
  a: 7,
  Z: 0,
  z: 0,
};

function isWhitespaceOrComma(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === '\f' || ch === ',';
}

function isCommandChar(ch: string): ch is RawPathCommandCode {
  return Object.prototype.hasOwnProperty.call(COMMAND_ARITY, ch);
}

/**
 * Parses an SVG path `d` string into typed raw path commands.
 * Fully supports compact SVG grammar including glued signs (`10-20`), glued decimals (`.5.5`),
 * implicit repeated commands, and compact single-digit arc flags (`A10 10 0 0120 20`).
 */
export function parseSvgPath(d: string): RawPathCommand[] {
  const commands: RawPathCommand[] = [];
  const len = d.length;
  let i = 0;
  let currentCmd: RawPathCommandCode | null = null;

  const skipSep = (): void => {
    while (i < len && isWhitespaceOrComma(d[i]!)) {
      i += 1;
    }
  };

  const readFlag = (): number | null => {
    skipSep();
    if (i >= len) return null;
    const ch = d[i]!;
    if (ch === '0' || ch === '1') {
      i += 1;
      return ch === '1' ? 1 : 0;
    }
    return null;
  };

  const readNumber = (): number | null => {
    skipSep();
    if (i >= len) return null;
    const start = i;
    if (d[i] === '+' || d[i] === '-') {
      i += 1;
    }
    let hasDigits = false;
    while (i < len && d[i]! >= '0' && d[i]! <= '9') {
      hasDigits = true;
      i += 1;
    }
    if (i < len && d[i] === '.') {
      i += 1;
      while (i < len && d[i]! >= '0' && d[i]! <= '9') {
        hasDigits = true;
        i += 1;
      }
    }
    if (!hasDigits) {
      i = start;
      return null;
    }
    if (i < len && (d[i] === 'e' || d[i] === 'E')) {
      const expStart = i;
      i += 1;
      if (i < len && (d[i] === '+' || d[i] === '-')) {
        i += 1;
      }
      let hasExpDigits = false;
      while (i < len && d[i]! >= '0' && d[i]! <= '9') {
        hasExpDigits = true;
        i += 1;
      }
      if (!hasExpDigits) {
        i = expStart;
      }
    }
    const num = Number(d.slice(start, i));
    return Number.isFinite(num) ? num : null;
  };

  while (i < len) {
    skipSep();
    if (i >= len) break;

    const ch = d[i]!;
    if (isCommandChar(ch)) {
      currentCmd = ch;
      i += 1;
      if (currentCmd === 'Z' || currentCmd === 'z') {
        commands.push({ cmd: currentCmd, args: [] });
        currentCmd = null;
        continue;
      }
    } else if (currentCmd === null) {
      // Skip unexpected garbage before first command to stay resilient
      i += 1;
      continue;
    }

    const arity = COMMAND_ARITY[currentCmd]!;
    const args: number[] = [];

    if (currentCmd === 'A' || currentCmd === 'a') {
      const rx = readNumber();
      const ry = readNumber();
      const rot = readNumber();
      const largeArc = readFlag();
      const sweep = readFlag();
      const x = readNumber();
      const y = readNumber();
      if (
        rx === null ||
        ry === null ||
        rot === null ||
        largeArc === null ||
        sweep === null ||
        x === null ||
        y === null
      ) {
        break;
      }
      args.push(rx, ry, rot, largeArc, sweep, x, y);
    } else {
      let ok = true;
      for (let k = 0; k < arity; k += 1) {
        const val = readNumber();
        if (val === null) {
          ok = false;
          break;
        }
        args.push(val);
      }
      if (!ok) {
        break;
      }
    }

    commands.push({ cmd: currentCmd, args });

    // SVG spec: implicit subsequent coordinate pairs after M/m are treated as L/l
    if (currentCmd === 'M') {
      currentCmd = 'L';
    } else if (currentCmd === 'm') {
      currentCmd = 'l';
    }
  }

  return commands;
}

function reflectControlPoint(
  cpX: number,
  cpY: number,
  cx: number,
  cy: number,
): [number, number] {
  return [2 * cx - cpX, 2 * cy - cpY];
}

function quadToCubicArgs(
  qx: number,
  qy: number,
  p0x: number,
  p0y: number,
  p3x: number,
  p3y: number,
): number[] {
  return [
    p0x + (2 / 3) * (qx - p0x),
    p0y + (2 / 3) * (qy - p0y),
    p3x + (2 / 3) * (qx - p3x),
    p3y + (2 / 3) * (qy - p3y),
    p3x,
    p3y,
  ];
}

function angleBetweenVectors(ux: number, uy: number, vx: number, vy: number): number {
  const denom = Math.sqrt((ux * ux + uy * uy) * (vx * vx + vy * vy));
  if (denom < 1e-12) return 0;
  const cosVal = Math.max(-1, Math.min(1, (ux * vx + uy * vy) / denom));
  const ang = Math.acos(cosVal);
  return ux * vy - uy * vx < 0 ? -ang : ang;
}

/**
 * Converts an SVG elliptical arc (endpoint parameterization, SVG 1.1 Appendix F.6.5)
 * into one or more cubic Bézier segments of at most 90° each.
 */
export function arcToCubicBeziers(
  x1: number,
  y1: number,
  rxIn: number,
  ryIn: number,
  phiDeg: number,
  largeArc: number,
  sweep: number,
  x2: number,
  y2: number,
): NormalizedPathCommand[] {
  if (Math.abs(x1 - x2) < 1e-10 && Math.abs(y1 - y2) < 1e-10) {
    return [];
  }

  let rx = Math.abs(rxIn);
  let ry = Math.abs(ryIn);
  if (rx < 1e-10 || ry < 1e-10) {
    return [{ cmd: 'L', args: [x2, y2] }];
  }

  const phiRad = (phiDeg * Math.PI) / 180;
  const cosPhi = Math.cos(phiRad);
  const sinPhi = Math.sin(phiRad);

  // Step 1: Compute (x1', y1')
  const dx = (x1 - x2) / 2;
  const dy = (y1 - y2) / 2;
  const x1p = cosPhi * dx + sinPhi * dy;
  const y1p = -sinPhi * dx + cosPhi * dy;

  // Step 2: Ensure radii are large enough & compute (cx', cy')
  const x1p2 = x1p * x1p;
  const y1p2 = y1p * y1p;
  let rx2 = rx * rx;
  let ry2 = ry * ry;

  const lam = x1p2 / rx2 + y1p2 / ry2;
  if (lam > 1) {
    const lamSqrt = Math.sqrt(lam);
    rx *= lamSqrt;
    ry *= lamSqrt;
    rx2 = rx * rx;
    ry2 = ry * ry;
  }

  const num = Math.max(0, rx2 * ry2 - rx2 * y1p2 - ry2 * x1p2);
  const den = rx2 * y1p2 + ry2 * x1p2;
  let sq = den > 1e-12 ? Math.sqrt(num / den) : 0;
  if ((largeArc !== 0) === (sweep !== 0)) {
    sq = -sq;
  }

  const cxp = (sq * rx * y1p) / ry;
  const cyp = (-sq * ry * x1p) / rx;

  // Step 3: Compute (cx, cy)
  const arcCx = cosPhi * cxp - sinPhi * cyp + (x1 + x2) / 2;
  const arcCy = sinPhi * cxp + cosPhi * cyp + (y1 + y2) / 2;

  // Step 4: Compute theta1 and dtheta
  const ux = (x1p - cxp) / rx;
  const uy = (y1p - cyp) / ry;
  const vx = (-x1p - cxp) / rx;
  const vy = (-y1p - cyp) / ry;

  const theta1 = angleBetweenVectors(1, 0, ux, uy);
  let dtheta = angleBetweenVectors(ux, uy, vx, vy);

  if (sweep === 0 && dtheta > 0) {
    dtheta -= 2 * Math.PI;
  } else if (sweep !== 0 && dtheta < 0) {
    dtheta += 2 * Math.PI;
  }

  const nSegs = Math.max(1, Math.ceil(Math.abs(dtheta) / (Math.PI / 2)));
  const dPerSeg = dtheta / nSegs;
  const alpha = (4 / 3) * Math.tan(dPerSeg / 4);

  const transformPt = (px: number, py: number): [number, number] => {
    const sx = rx * px;
    const sy = ry * py;
    return [cosPhi * sx - sinPhi * sy + arcCx, sinPhi * sx + cosPhi * sy + arcCy];
  };

  const out: NormalizedPathCommand[] = [];
  for (let s = 0; s < nSegs; s += 1) {
    const t1 = theta1 + s * dPerSeg;
    const t2 = theta1 + (s + 1) * dPerSeg;
    const cosT1 = Math.cos(t1);
    const sinT1 = Math.sin(t1);
    const cosT2 = Math.cos(t2);
    const sinT2 = Math.sin(t2);

    const cp1 = transformPt(cosT1 - alpha * sinT1, sinT1 + alpha * cosT1);
    const cp2 = transformPt(cosT2 + alpha * sinT2, sinT2 - alpha * cosT2);
    const ep = s === nSegs - 1 ? ([x2, y2] as [number, number]) : transformPt(cosT2, sinT2);

    out.push({
      cmd: 'C',
      args: [cp1[0], cp1[1], cp2[0], cp2[1], ep[0], ep[1]],
    });
  }
  return out;
}

/**
 * Normalizes raw SVG path commands (relative or absolute, including H/V/S/Q/T/A)
 * into absolute `M`, `L`, `C`, and `Z` commands only.
 */
export function normalizeSvgPathCommands(
  rawCommands: readonly RawPathCommand[],
): NormalizedPathCommand[] {
  const out: NormalizedPathCommand[] = [];
  let cx = 0;
  let cy = 0;
  let sx = 0;
  let sy = 0;
  let lastCubicCpX = 0;
  let lastCubicCpY = 0;
  let lastQuadCpX = 0;
  let lastQuadCpY = 0;
  let lastCmd = '';

  for (const item of rawCommands) {
    const { cmd, args } = item;
    switch (cmd) {
      case 'M': {
        cx = args[0]!;
        cy = args[1]!;
        sx = cx;
        sy = cy;
        lastCubicCpX = cx;
        lastCubicCpY = cy;
        lastQuadCpX = cx;
        lastQuadCpY = cy;
        out.push({ cmd: 'M', args: [cx, cy] });
        break;
      }
      case 'm': {
        cx += args[0]!;
        cy += args[1]!;
        sx = cx;
        sy = cy;
        lastCubicCpX = cx;
        lastCubicCpY = cy;
        lastQuadCpX = cx;
        lastQuadCpY = cy;
        out.push({ cmd: 'M', args: [cx, cy] });
        break;
      }
      case 'L': {
        cx = args[0]!;
        cy = args[1]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'l': {
        cx += args[0]!;
        cy += args[1]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'H': {
        cx = args[0]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'h': {
        cx += args[0]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'V': {
        cy = args[0]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'v': {
        cy += args[0]!;
        out.push({ cmd: 'L', args: [cx, cy] });
        break;
      }
      case 'C': {
        const [x1, y1, x2, y2, x, y] = args as [number, number, number, number, number, number];
        lastCubicCpX = x2;
        lastCubicCpY = y2;
        cx = x;
        cy = y;
        out.push({ cmd: 'C', args: [x1, y1, x2, y2, x, y] });
        break;
      }
      case 'c': {
        const x1 = cx + args[0]!;
        const y1 = cy + args[1]!;
        const x2 = cx + args[2]!;
        const y2 = cy + args[3]!;
        const x = cx + args[4]!;
        const y = cy + args[5]!;
        lastCubicCpX = x2;
        lastCubicCpY = y2;
        cx = x;
        cy = y;
        out.push({ cmd: 'C', args: [x1, y1, x2, y2, x, y] });
        break;
      }
      case 'S':
      case 's': {
        const isRel = cmd === 's';
        const [cp1x, cp1y] =
          lastCmd === 'C' || lastCmd === 'c' || lastCmd === 'S' || lastCmd === 's'
            ? reflectControlPoint(lastCubicCpX, lastCubicCpY, cx, cy)
            : [cx, cy];
        const cp2x = (isRel ? cx : 0) + args[0]!;
        const cp2y = (isRel ? cy : 0) + args[1]!;
        const x = (isRel ? cx : 0) + args[2]!;
        const y = (isRel ? cy : 0) + args[3]!;
        lastCubicCpX = cp2x;
        lastCubicCpY = cp2y;
        cx = x;
        cy = y;
        out.push({ cmd: 'C', args: [cp1x, cp1y, cp2x, cp2y, x, y] });
        break;
      }
      case 'Q':
      case 'q': {
        const isRel = cmd === 'q';
        const qx = (isRel ? cx : 0) + args[0]!;
        const qy = (isRel ? cy : 0) + args[1]!;
        const x = (isRel ? cx : 0) + args[2]!;
        const y = (isRel ? cy : 0) + args[3]!;
        const cubic = quadToCubicArgs(qx, qy, cx, cy, x, y);
        lastQuadCpX = qx;
        lastQuadCpY = qy;
        cx = x;
        cy = y;
        out.push({ cmd: 'C', args: cubic });
        break;
      }
      case 'T':
      case 't': {
        const isRel = cmd === 't';
        const [qx, qy] =
          lastCmd === 'Q' || lastCmd === 'q' || lastCmd === 'T' || lastCmd === 't'
            ? reflectControlPoint(lastQuadCpX, lastQuadCpY, cx, cy)
            : [cx, cy];
        const x = (isRel ? cx : 0) + args[0]!;
        const y = (isRel ? cy : 0) + args[1]!;
        const cubic = quadToCubicArgs(qx, qy, cx, cy, x, y);
        lastQuadCpX = qx;
        lastQuadCpY = qy;
        cx = x;
        cy = y;
        out.push({ cmd: 'C', args: cubic });
        break;
      }
      case 'A':
      case 'a': {
        const isRel = cmd === 'a';
        const x = (isRel ? cx : 0) + args[5]!;
        const y = (isRel ? cy : 0) + args[6]!;
        const segs = arcToCubicBeziers(
          cx,
          cy,
          args[0]!,
          args[1]!,
          args[2]!,
          args[3]!,
          args[4]!,
          x,
          y,
        );
        for (const seg of segs) {
          out.push(seg);
        }
        cx = x;
        cy = y;
        break;
      }
      case 'Z':
      case 'z': {
        out.push({ cmd: 'Z', args: [] });
        cx = sx;
        cy = sy;
        break;
      }
    }
    lastCmd = cmd;
  }

  return out;
}

/**
 * Parses and normalizes an SVG path `d` attribute into absolute `M/L/C/Z` commands.
 */
export function parseAndNormalizeSvgPath(d: string): NormalizedPathCommand[] {
  return normalizeSvgPathCommands(parseSvgPath(d));
}

/**
 * Parses an SVG `<polygon>` / `<polyline>` `points` attribute into 2D coordinate pairs.
 */
export function parseSvgPoints(pointsStr: string): Point2D[] {
  const nums = extractNumbers(pointsStr);
  const pts: Point2D[] = [];
  for (let i = 0; i + 1 < nums.length; i += 2) {
    pts.push({ x: nums[i]!, y: nums[i + 1]! });
  }
  return pts;
}

/**
 * Applies a 2D affine matrix to normalized `M/L/C/Z` path commands.
 */
export function transformPathCommands(
  commands: readonly NormalizedPathCommand[],
  matrix: AffineMatrix,
): NormalizedPathCommand[] {
  if (
    matrix[0] === 1 &&
    matrix[1] === 0 &&
    matrix[2] === 0 &&
    matrix[3] === 1 &&
    matrix[4] === 0 &&
    matrix[5] === 0
  ) {
    return [...commands];
  }
  const out: NormalizedPathCommand[] = [];
  for (const cmd of commands) {
    if (cmd.cmd === 'M' || cmd.cmd === 'L') {
      const p = applyMatrix(matrix, cmd.args[0]!, cmd.args[1]!);
      out.push({ cmd: cmd.cmd, args: [p.x, p.y] });
    } else if (cmd.cmd === 'C') {
      const p1 = applyMatrix(matrix, cmd.args[0]!, cmd.args[1]!);
      const p2 = applyMatrix(matrix, cmd.args[2]!, cmd.args[3]!);
      const p3 = applyMatrix(matrix, cmd.args[4]!, cmd.args[5]!);
      out.push({ cmd: 'C', args: [p1.x, p1.y, p2.x, p2.y, p3.x, p3.y] });
    } else {
      out.push(cmd);
    }
  }
  return out;
}

/**
 * Converts normalized `M/L/C/Z` path commands (and optional 2D affine transform) into
 * DrawingML EMU bounds and a complete ECMA-376 `<a:custGeom>` XML string.
 */
export function pathCommandsToCustomGeomXml(
  commands: readonly NormalizedPathCommand[],
  matrix: AffineMatrix = IDENTITY_MATRIX,
): CustomGeomResult {
  const transformed = transformPathCommands(commands, matrix);
  const allPts: Point2D[] = [];
  for (const cmd of transformed) {
    if (cmd.cmd === 'M' || cmd.cmd === 'L') {
      allPts.push({ x: cmd.args[0]!, y: cmd.args[1]! });
    } else if (cmd.cmd === 'C') {
      allPts.push({ x: cmd.args[0]!, y: cmd.args[1]! });
      allPts.push({ x: cmd.args[2]!, y: cmd.args[3]! });
      allPts.push({ x: cmd.args[4]!, y: cmd.args[5]! });
    }
  }

  if (allPts.length === 0) {
    return {
      xEmu: 0,
      yEmu: 0,
      cxEmu: 0,
      cyEmu: 0,
      minXPx: 0,
      minYPx: 0,
      widthPx: 0,
      heightPx: 0,
      custGeomXml:
        '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst/></a:custGeom>',
    };
  }

  let minX = Number.POSITIVE_INFINITY;
  let minY = Number.POSITIVE_INFINITY;
  let maxX = Number.NEGATIVE_INFINITY;
  let maxY = Number.NEGATIVE_INFINITY;
  for (const pt of allPts) {
    if (pt.x < minX) minX = pt.x;
    if (pt.y < minY) minY = pt.y;
    if (pt.x > maxX) maxX = pt.x;
    if (pt.y > maxY) maxY = pt.y;
  }

  const rawW = maxX - minX;
  const rawH = maxY - minY;
  const widthPx = rawW > 0 ? rawW : 1;
  const heightPx = rawH > 0 ? rawH : 1;
  const xEmu = pxToEmu(minX);
  const yEmu = pxToEmu(minY);
  const cxEmu = Math.max(1, pxToEmu(rawW));
  const cyEmu = Math.max(1, pxToEmu(rawH));

  const pathParts: string[] = [];
  for (const cmd of transformed) {
    if (cmd.cmd === 'M') {
      const lx = pxToEmu(cmd.args[0]! - minX);
      const ly = pxToEmu(cmd.args[1]! - minY);
      pathParts.push(`<a:moveTo><a:pt x="${lx}" y="${ly}"/></a:moveTo>`);
    } else if (cmd.cmd === 'L') {
      const lx = pxToEmu(cmd.args[0]! - minX);
      const ly = pxToEmu(cmd.args[1]! - minY);
      pathParts.push(`<a:lnTo><a:pt x="${lx}" y="${ly}"/></a:lnTo>`);
    } else if (cmd.cmd === 'C') {
      const p1x = pxToEmu(cmd.args[0]! - minX);
      const p1y = pxToEmu(cmd.args[1]! - minY);
      const p2x = pxToEmu(cmd.args[2]! - minX);
      const p2y = pxToEmu(cmd.args[3]! - minY);
      const p3x = pxToEmu(cmd.args[4]! - minX);
      const p3y = pxToEmu(cmd.args[5]! - minY);
      pathParts.push(
        `<a:cubicBezTo><a:pt x="${p1x}" y="${p1y}"/><a:pt x="${p2x}" y="${p2y}"/><a:pt x="${p3x}" y="${p3y}"/></a:cubicBezTo>`,
      );
    } else if (cmd.cmd === 'Z') {
      pathParts.push('<a:close/>');
    }
  }

  const custGeomXml =
    '<a:custGeom>' +
    '<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>' +
    '<a:rect l="l" t="t" r="r" b="b"/>' +
    `<a:pathLst><a:path w="${cxEmu}" h="${cyEmu}">${pathParts.join('')}</a:path></a:pathLst>` +
    '</a:custGeom>';

  return {
    xEmu,
    yEmu,
    cxEmu,
    cyEmu,
    minXPx: minX,
    minYPx: minY,
    widthPx,
    heightPx,
    custGeomXml,
  };
}

/**
 * Builds a cubic Bézier `<a:custGeom>` for a rectangle with elliptical corners (`rx !== ry`).
 */
export function buildRoundRectCustGeomXml(
  widthPx: number,
  heightPx: number,
  rxPx: number,
  ryPx: number,
): string {
  const rx = Math.min(Math.max(rxPx, 0), widthPx / 2);
  const ry = Math.min(Math.max(ryPx, 0), heightPx / 2);
  const wEmu = Math.max(1, pxToEmu(widthPx));
  const hEmu = Math.max(1, pxToEmu(heightPx));
  const rxEmu = pxToEmu(rx);
  const ryEmu = pxToEmu(ry);
  const cxOff = Math.round(rxEmu * BEZIER_QUARTER_CIRCLE_K);
  const cyOff = Math.round(ryEmu * BEZIER_QUARTER_CIRCLE_K);

  const pt = (x: number, y: number): string => `<a:pt x="${x}" y="${y}"/>`;
  const cubic = (c1x: number, c1y: number, c2x: number, c2y: number, ex: number, ey: number): string =>
    `<a:cubicBezTo>${pt(c1x, c1y)}${pt(c2x, c2y)}${pt(ex, ey)}</a:cubicBezTo>`;

  const parts = [
    `<a:moveTo>${pt(rxEmu, 0)}</a:moveTo>`,
    `<a:lnTo>${pt(wEmu - rxEmu, 0)}</a:lnTo>`,
    cubic(wEmu - rxEmu + cxOff, 0, wEmu, ryEmu - cyOff, wEmu, ryEmu),
    `<a:lnTo>${pt(wEmu, hEmu - ryEmu)}</a:lnTo>`,
    cubic(wEmu, hEmu - ryEmu + cyOff, wEmu - rxEmu + cxOff, hEmu, wEmu - rxEmu, hEmu),
    `<a:lnTo>${pt(rxEmu, hEmu)}</a:lnTo>`,
    cubic(rxEmu - cxOff, hEmu, 0, hEmu - ryEmu + cyOff, 0, hEmu - ryEmu),
    `<a:lnTo>${pt(0, ryEmu)}</a:lnTo>`,
    cubic(0, ryEmu - cyOff, rxEmu - cxOff, 0, rxEmu, 0),
    '<a:close/>',
  ];

  return (
    '<a:custGeom>' +
    '<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>' +
    '<a:rect l="l" t="t" r="r" b="b"/>' +
    `<a:pathLst><a:path w="${wEmu}" h="${hEmu}">${parts.join('')}</a:path></a:pathLst>` +
    '</a:custGeom>'
  );
}

/**
 * Builds normalized path commands for a rectangle (optionally with rounded corners),
 * useful when a `<rect>` undergoes a skewed affine transform.
 */
export function rectToPathCommands(
  x: number,
  y: number,
  w: number,
  h: number,
  rxIn = 0,
  ryIn = 0,
): NormalizedPathCommand[] {
  const rx = Math.min(Math.max(rxIn, 0), w / 2);
  const ry = Math.min(Math.max(ryIn, 0), h / 2);
  if (rx <= 0 || ry <= 0) {
    return [
      { cmd: 'M', args: [x, y] },
      { cmd: 'L', args: [x + w, y] },
      { cmd: 'L', args: [x + w, y + h] },
      { cmd: 'L', args: [x, y + h] },
      { cmd: 'Z', args: [] },
    ];
  }
  const kx = rx * BEZIER_QUARTER_CIRCLE_K;
  const ky = ry * BEZIER_QUARTER_CIRCLE_K;
  return [
    { cmd: 'M', args: [x + rx, y] },
    { cmd: 'L', args: [x + w - rx, y] },
    { cmd: 'C', args: [x + w - rx + kx, y, x + w, y + ry - ky, x + w, y + ry] },
    { cmd: 'L', args: [x + w, y + h - ry] },
    { cmd: 'C', args: [x + w, y + h - ry + ky, x + w - rx + kx, y + h, x + w - rx, y + h] },
    { cmd: 'L', args: [x + rx, y + h] },
    { cmd: 'C', args: [x + rx - kx, y + h, x, y + h - ry + ky, x, y + h - ry] },
    { cmd: 'L', args: [x, y + ry] },
    { cmd: 'C', args: [x, y + ry - ky, x + rx - kx, y, x + rx, y] },
    { cmd: 'Z', args: [] },
  ];
}
