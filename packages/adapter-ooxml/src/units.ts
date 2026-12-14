import type { BoundsPt } from '@re-ppt-master/script-api';

/**
 * OOXML English Metric Units per typographic point: 1 pt = 12,700 EMU (1 inch = 72 pt = 914,400 EMU).
 */
export const EMU_PER_PT = 12_700 as const;

export interface OoxmlBoundsEmu {
  /** Horizontal offset in EMU (<a:off x="...">) */
  x: number;
  /** Vertical offset in EMU (<a:off y="...">) */
  y: number;
  /** Width extent in EMU (<a:ext cx="...">) */
  cx: number;
  /** Height extent in EMU (<a:ext cy="...">) */
  cy: number;
}

export function ptToEmu(pt: number): number {
  if (typeof pt !== 'number' || !Number.isFinite(pt)) {
    throw new RangeError(`ptToEmu requires a finite number, received: ${String(pt)}`);
  }
  const rounded = Math.round(pt * EMU_PER_PT);
  return Object.is(rounded, -0) ? 0 : rounded;
}

export function emuToPt(emu: number, precisionDecimals = 4): number {
  if (typeof emu !== 'number' || !Number.isFinite(emu)) {
    throw new RangeError(`emuToPt requires a finite number, received: ${String(emu)}`);
  }
  const raw = emu / EMU_PER_PT;
  const factor = 10 ** precisionDecimals;
  const rounded = Math.round(raw * factor) / factor;
  return Object.is(rounded, -0) ? 0 : rounded;
}

export function boundsPtToEmu(bounds: BoundsPt): OoxmlBoundsEmu {
  return {
    x: ptToEmu(bounds.left),
    y: ptToEmu(bounds.top),
    cx: ptToEmu(bounds.width),
    cy: ptToEmu(bounds.height),
  };
}

export function boundsEmuToPt(emu: OoxmlBoundsEmu, precisionDecimals = 4): BoundsPt {
  return {
    left: emuToPt(emu.x, precisionDecimals),
    top: emuToPt(emu.y, precisionDecimals),
    width: emuToPt(emu.cx, precisionDecimals),
    height: emuToPt(emu.cy, precisionDecimals),
  };
}
