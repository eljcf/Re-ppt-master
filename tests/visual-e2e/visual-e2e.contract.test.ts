import { describe, expect, it } from 'vitest';

export interface VisualRenderCheckResult {
  readonly renderer: 'libreoffice' | 'keynote' | 'powerpoint';
  readonly openedCleanlyWithoutRepairDialog: boolean;
  readonly pageCountMatches: boolean;
  readonly maxLayoutDriftPt: number;
}

export function isVisualRenderAcceptable(result: VisualRenderCheckResult): boolean {
  return (
    result.openedCleanlyWithoutRepairDialog &&
    result.pageCountMatches &&
    result.maxLayoutDriftPt <= 2
  );
}

describe('Visual client rendering E2E gate contract', () => {
  it('rejects any PPTX output that triggers a repair dialog or layout drift > 2pt', () => {
    expect(
      isVisualRenderAcceptable({
        renderer: 'keynote',
        openedCleanlyWithoutRepairDialog: true,
        pageCountMatches: true,
        maxLayoutDriftPt: 0.5,
      }),
    ).toBe(true);

    expect(
      isVisualRenderAcceptable({
        renderer: 'powerpoint',
        openedCleanlyWithoutRepairDialog: false,
        pageCountMatches: true,
        maxLayoutDriftPt: 0,
      }),
    ).toBe(false);
  });
});
