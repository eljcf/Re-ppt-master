import { ScriptValidationError } from './errors.js';

const HEX_6_RE = /^#[0-9a-fA-F]{6}$/;
const HEX_3_RE = /^#[0-9a-fA-F]{3}$/;

export function assertFinitePt(value: number, label: string): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) {
    throw new ScriptValidationError(
      `${label} must be a finite number in pt, received: ${String(value)}`,
    );
  }
  return value;
}

export function assertPositivePt(value: number, label: string): number {
  assertFinitePt(value, label);
  if (value <= 0) {
    throw new ScriptValidationError(`${label} must be strictly > 0 pt, received: ${value}`);
  }
  return value;
}

export function assertFontSizePt(value: number, label = 'fontSize'): number {
  assertFinitePt(value, label);
  if (value <= 0 || value > 4000) {
    throw new ScriptValidationError(
      `Invalid ${label} (${value}): expected 0 < pt <= 4000.`,
    );
  }
  return value;
}

export function assertUnitAlpha(value: number, label = 'alpha'): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || value > 1) {
    throw new ScriptValidationError(
      `Invalid ${label} (${String(value)}): expected 0 <= alpha <= 1.`,
    );
  }
  return value;
}

export function assertNonNegativePt(value: number, label: string): number {
  assertFinitePt(value, label);
  if (value < 0) {
    throw new ScriptValidationError(`${label} must be >= 0 pt, received: ${value}`);
  }
  return value;
}

export function assertPositiveInt(value: number, label: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) {
    throw new ScriptValidationError(`${label} must be an integer >= 1, received: ${String(value)}`);
  }
  return value;
}

export function assertNonNegativeInt(value: number, label: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) {
    throw new ScriptValidationError(`${label} must be an integer >= 0, received: ${String(value)}`);
  }
  return value;
}

export function assertRangeBounds(startOffset: number, endOffset: number, totalLength: number): void {
  if (!Number.isInteger(startOffset) || !Number.isInteger(endOffset)) {
    throw new ScriptValidationError(
      `TextRange offsets must be integers, received (${String(startOffset)}, ${String(endOffset)})`,
    );
  }
  if (startOffset < 0 || endOffset < startOffset || endOffset > totalLength) {
    throw new ScriptValidationError(
      `TextRange [${startOffset}, ${endOffset}) is out of bounds for text length ${totalLength}`,
    );
  }
}

export function normalizeHexColor(color: string, label = 'color'): string {
  if (typeof color !== 'string') {
    throw new ScriptValidationError(
      `Invalid ${label} "${String(color)}": use "#RRGGBB" hex (e.g. "#EF4444") or SlidesApp.ThemeColorType.`,
    );
  }
  const trimmed = color.trim();
  if (HEX_6_RE.test(trimmed)) {
    return trimmed.toUpperCase();
  }
  if (HEX_3_RE.test(trimmed)) {
    const r = trimmed.charAt(1);
    const g = trimmed.charAt(2);
    const b = trimmed.charAt(3);
    return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  throw new ScriptValidationError(
    `Invalid ${label} "${color}": use "#RRGGBB" hex (e.g. "#EF4444") or SlidesApp.ThemeColorType.`,
  );
}

export function normalizeRotationDeg(angleDeg: number, label = 'rotation'): number {
  if (typeof angleDeg !== 'number' || !Number.isFinite(angleDeg)) {
    throw new ScriptValidationError(`${label} must be a finite angle in degrees, received: ${String(angleDeg)}`);
  }
  const mod = angleDeg % 360;
  return mod < 0 ? mod + 360 : Object.is(mod, -0) ? 0 : mod;
}

export function assertNonEmptyString(value: string, label: string): string {
  if (typeof value !== 'string' || value.trim().length === 0) {
    throw new ScriptValidationError(`${label} must be a non-empty string`);
  }
  return value;
}
