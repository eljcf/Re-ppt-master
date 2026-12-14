import { describe, expect, it } from 'vitest';
import {
  boundsEmuToPt,
  boundsPtToEmu,
  EMU_PER_PT,
  emuToPt,
  OoxmlWorkspaceReplica,
  ptToEmu,
} from '@re-ppt-master/adapter-ooxml';
import { createSlidesApp } from '@re-ppt-master/script-api';

describe('@re-ppt-master/adapter-ooxml pt <-> EMU & replica mutations', () => {
  it('converts pt <-> EMU accurately using 1 pt = 12,700 EMU', () => {
    expect(EMU_PER_PT).toBe(12_700);
    expect(ptToEmu(1)).toBe(12_700);
    expect(ptToEmu(0.5)).toBe(6_350);
    expect(ptToEmu(960)).toBe(12_192_000);
    expect(ptToEmu(540)).toBe(6_858_000);
    expect(ptToEmu(0)).toBe(0);

    expect(emuToPt(12_700)).toBe(1);
    expect(emuToPt(6_350)).toBe(0.5);
    expect(emuToPt(12_192_000)).toBe(960);

    const emuRect = boundsPtToEmu({ left: 72, top: 180, width: 252, height: 48 });
    expect(emuRect).toEqual({
      x: 914_400,
      y: 2_286_000,
      cx: 3_200_400,
      cy: 609_600,
    });
    expect(boundsEmuToPt(emuRect)).toEqual({ left: 72, top: 180, width: 252, height: 48 });

    expect(() => ptToEmu(Number.POSITIVE_INFINITY)).toThrow(RangeError);
    expect(() => emuToPt(Number.NaN)).toThrow(RangeError);
  });

  it('collects ordered EMU mutations and maintains image relationship integrity without dropping opaque parts', () => {
    const replica = new OoxmlWorkspaceReplica({
      presentation: {
        id: 'deck_1',
        widthPt: 960,
        heightPt: 540,
        slides: [
          {
            id: 'p01',
            hasNotes: true,
            elements: [
              {
                kind: 'UNSUPPORTED',
                id: 'chart_1',
                nativeType: 'CHART',
                left: 80,
                top: 140,
                width: 800,
                height: 340,
              },
            ],
          },
        ],
      },
      relationshipsByPart: {},
      preservedOpaqueParts: ['ppt/charts/chart1.xml', 'ppt/notesSlides/notesSlide1.xml'],
    });

    const app = createSlidesApp(replica);
    const slide = app.getActivePresentation().getSlides()[0]!;
    slide.insertTextBox('Updated KPI', 100, 50, 300, 40);
    slide.insertImage('ppt/media/hero.png', 100, 120, 200, 150);

    const records = replica.getOrderedMutations();
    expect(records).toHaveLength(2);
    expect(records[0]?.boundsEmu).toEqual({
      x: 1_270_000,
      y: 635_000,
      cx: 3_810_000,
      cy: 508_000,
    });

    const integrity = replica.verifyIntegrity();
    expect(integrity.valid).toBe(true);
    expect(integrity.preservedOpaquePartCount).toBe(2);

    const tree = replica.toSlideTree();
    expect(tree.pages[0]?.hasNotes).toBe(true);
    expect(tree.pages[0]?.elements.some((e) => e.kind === 'UNSUPPORTED')).toBe(true);
  });
});
