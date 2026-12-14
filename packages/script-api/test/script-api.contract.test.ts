import { describe, expect, it } from 'vitest';
import {
  createSlidesApp,
  DeletedHandleError,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  ScriptValidationError,
} from '@re-ppt-master/script-api';

function createMockHostPort(initial?: Partial<PresentationInitState>): {
  port: HostMutationPort;
  mutations: ScriptMutation[];
} {
  const mutations: ScriptMutation[] = [];
  let seq = 1;
  const state: PresentationInitState = {
    id: 'prs_01',
    widthPt: 960,
    heightPt: 540,
    slides: [
      {
        id: 'p01',
        backgroundHex: '#FFFFFF',
        elements: [
          {
            kind: 'SHAPE',
            id: 'e01',
            shapeType: 'RECTANGLE',
            left: 48,
            top: 36,
            width: 864,
            height: 48,
            text: '2026 年度平台架构演进',
          },
        ],
      },
    ],
    ...initial,
  };

  const port: HostMutationPort = {
    getInitialState: () => state,
    allocateId: (prefix) => `${prefix}_gen_${seq++}`,
    commitMutation: (m) => {
      mutations.push(m);
    },
  };

  return { port, mutations };
}

describe('@re-ppt-master/script-api pre-validation & deleted handle interception', () => {
  it('pre-validates pt dimensions, coordinates, colors, and ranges BEFORE calling HostMutationPort', () => {
    const { port, mutations } = createMockHostPort();
    const app = createSlidesApp(port);
    const slide = app.getActivePresentation().getSlides()[0]!;
    const shape = slide.getPageElementById('e01')!.asShape();

    expect(() => slide.insertShape('RECTANGLE', 10, 10, 0, 50)).toThrow(ScriptValidationError);
    expect(() => slide.insertShape('RECTANGLE', 10, 10, 100, -5)).toThrow(ScriptValidationError);
    expect(() => slide.insertTextBox('bad coord', Number.NaN, 10, 100, 40)).toThrow(
      ScriptValidationError,
    );
    expect(() => shape.setFillColor('red')).toThrow(ScriptValidationError);
    expect(() => shape.setFillColor('#GGGGGG')).toThrow(ScriptValidationError);
    expect(() => shape.getText().getRange(4, 2)).toThrow(ScriptValidationError);
    expect(() => shape.getText().getRange(0, 999)).toThrow(ScriptValidationError);
    expect(() => slide.insertTable(0, 3, 10, 10, 200, 100)).toThrow(ScriptValidationError);

    // Zero mutations leaked to HostMutationPort on validation failures!
    expect(mutations).toHaveLength(0);

    // Shorthand #RGB normalizes cleanly to uppercase #RRGGBB
    shape.setFillColor('#f0a');
    expect(shape.getFillColor()).toBe('#FF00AA');
    expect(mutations).toHaveLength(1);
  });

  it('intercepts any subsequent access to removed Shape, stale TextRange, TableCell, or removed Slide', () => {
    const { port, mutations } = createMockHostPort();
    const app = createSlidesApp(port);
    const slide = app.getActivePresentation().getSlides()[0]!;
    const shape = slide.insertTextBox('99.95%', 72, 180, 200, 48);
    const staleTextRange = shape.getText();
    const staleStyle = staleTextRange.getRange(0, 3).getTextStyle();

    const table = slide.insertTable(2, 2, 300, 180, 240, 120);
    const staleCell = table.getCell(0, 0);

    shape.remove();
    const countAfterShapeRemove = mutations.length;

    expect(() => shape.getLeft()).toThrow(DeletedHandleError);
    expect(() => shape.setWidth(300)).toThrow(DeletedHandleError);
    expect(() => shape.setFillColor('#112233')).toThrow(DeletedHandleError);
    expect(() => shape.remove()).toThrow(DeletedHandleError);
    expect(() => staleTextRange.setText('hack')).toThrow(DeletedHandleError);
    expect(() => staleStyle.setFontSize(32)).toThrow(DeletedHandleError);
    expect(mutations).toHaveLength(countAfterShapeRemove);

    // Removing parent slide invalidates all child handles including table & staleCell
    slide.remove();
    const countAfterSlideRemove = mutations.length;
    expect(() => table.getNumRows()).toThrow(DeletedHandleError);
    expect(() => staleCell.getText().setText('orphan')).toThrow(DeletedHandleError);
    expect(mutations).toHaveLength(countAfterSlideRemove);
  });

  it('supports DeckBuilder and Slide.insertSvgFragment generation extension contracts', () => {
    const { port, mutations } = createMockHostPort();
    const app = createSlidesApp(port);
    const slide = app.getActivePresentation().getSlides()[0]!;

    expect(() => slide.insertSvgFragment('<div>not svg</div>', 0, 0, 400, 200)).toThrow(
      ScriptValidationError,
    );

    const frag = slide.insertSvgFragment('<svg viewBox="0 0 400 200"></svg>', 40, 80, 400, 200);
    expect(frag.bounds.width).toBe(400);

    const createdIds = app.DeckBuilder.buildFromPlan({
      brandId: 'brand-minimal',
      slides: [{ layoutId: 'hero-cover', slots: { title: 'PTC Architecture' } }],
    });
    expect(createdIds).toHaveLength(1);
    expect(mutations.some((m) => m.type === 'insert_svg_fragment')).toBe(true);
    expect(mutations.some((m) => m.type === 'apply_deck_blueprint')).toBe(true);
  });
});
