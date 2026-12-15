import { describe, expect, it } from 'vitest';
import {
  createSlidesApp,
  DeletedHandleError,
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  ScriptValidationError,
  TypeMismatchError,
  UnsupportedScriptMethodError,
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
            placeholderRole: 'TITLE',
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
    listTemplates: (kind) => [
      { kind: kind ?? 'brand', id: 'anthropic', name: 'Anthropic Editorial' },
    ],
    inspectTemplate: (kind, id) => ({
      kind,
      id,
      name: 'Anthropic Editorial',
      canvas: { widthPt: 960, heightPt: 540 },
      palette: { primary: '#141413', accent: '#D97757' },
    }),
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
    expect(() => slide.insertLine('STRAIGHT', 100, 100, 100, 100)).toThrow(ScriptValidationError);
    expect(() => shape.setFillColor('red')).toThrow(ScriptValidationError);
    expect(() => shape.setFillColor('#GGGGGG')).toThrow(ScriptValidationError);
    expect(() => shape.getText().getTextStyle().setFontSize(5000)).toThrow(ScriptValidationError);
    expect(() => shape.getText().getRange(4, 2)).toThrow(ScriptValidationError);
    expect(() => shape.getText().getRange(0, 999)).toThrow(ScriptValidationError);
    expect(() => slide.insertTable(0, 3, 10, 10, 200, 100)).toThrow(ScriptValidationError);
    expect(() => shape.asImage()).toThrow(TypeMismatchError);

    // Zero mutations leaked to HostMutationPort on validation failures!
    expect(mutations).toHaveLength(0);

    // Shorthand #RGB normalizes cleanly to uppercase #RRGGBB
    shape.setFillColor('#f0a');
    expect(shape.getFillColor()).toBe('#FF00AA');
    expect(mutations).toHaveLength(1);
  });

  it('intercepts any subsequent access to removed Shape, Group descendants, stale TextRange, TableCell, or removed Slide', () => {
    const { port, mutations } = createMockHostPort({
      slides: [
        {
          id: 'p01',
          backgroundHex: '#FFFFFF',
          elements: [
            {
              kind: 'GROUP',
              id: 'g01',
              left: 72,
              top: 140,
              width: 252,
              height: 320,
              children: [
                {
                  kind: 'SHAPE',
                  id: 'g01_child',
                  shapeType: 'ROUND_RECTANGLE',
                  left: 72,
                  top: 140,
                  width: 252,
                  height: 60,
                  text: 'Card Header',
                },
              ],
            },
          ],
        },
      ],
    });
    const app = createSlidesApp(port);
    const prs = app.getActivePresentation();
    const slide = prs.getSlides()[0]!;
    const shape = slide.insertTextBox('99.95%', 72, 180, 200, 48);
    const staleTextRange = shape.getText();
    const staleStyle = staleTextRange.getRange(0, 3).getTextStyle();

    const group = slide.getPageElementById('g01')!.asGroup();
    const nestedChild = prs.getPageElementById('g01_child')!.asShape();
    expect(nestedChild.getText().asString()).toBe('Card Header');

    group.remove();
    expect(() => nestedChild.getText()).toThrow(DeletedHandleError);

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

  it('guards merged table slave cells, line ConnectionSite bindings, and Proxy misguessed GAS methods', () => {
    const { port, mutations } = createMockHostPort();
    const app = createSlidesApp(port);
    const slide = app.getActivePresentation().getSlides()[0]!;

    const boxA = slide.insertShape('ROUND_RECTANGLE', 60, 150, 180, 80);
    const boxB = slide.insertShape('ROUND_RECTANGLE', 360, 150, 180, 80);
    const connector = slide.insertLine('BENT', 240, 190, 360, 190);
    connector
      .setStartConnection(boxA.getConnectionSites()[3]!)
      .setEndConnection(boxB.getConnectionSites()[1]!)
      .setEndArrow('STEALTH_ARROW')
      .setDashStyle('DASH');

    expect(connector.getStartConnection()).toEqual({ elementId: boxA.getObjectId(), siteIndex: 3 });
    expect(connector.getEndArrow()).toBe('STEALTH_ARROW');

    const table = slide.insertTable(3, 3, 60, 260, 600, 180);
    const head = table.mergeCells(0, 0, 1, 3);
    head.getText().setText('Merged Header');
    expect(table.getCell(0, 1).isMergedSlave()).toBe(true);
    expect(table.getCell(0, 1).getMergeHead()).toEqual({ row: 0, col: 0 });

    const beforeInvalidMergeWrite = mutations.length;
    expect(() => table.getCell(0, 1).getText().setText('Illegal slave write')).toThrow(
      /Cell \[0,1\] is merged into head cell \[0,0\]/,
    );
    expect(() => table.removeColumn(1)).toThrow(ScriptValidationError);
    expect(mutations).toHaveLength(beforeInvalidMergeWrite);

    // Proxy misguess trap gives actionable Fix hint instead of TypeError
    expect(() => (boxA as unknown as { setText: (s: string) => void }).setText('wrong')).toThrow(
      UnsupportedScriptMethodError,
    );
  });

  it('supports DeckBuilder (create/fromActive/buildFromPlan), TemplateRegistry, and Slide.insertSvgFragment', () => {
    const { port, mutations } = createMockHostPort();
    const app = createSlidesApp(port);
    const slide = app.getActivePresentation().getSlides()[0]!;

    expect(() => slide.insertSvgFragment('<div>not svg</div>', 0, 0, 400, 200)).toThrow(
      ScriptValidationError,
    );

    const frag = slide.insertSvgFragment('<svg viewBox="0 0 400 200"></svg>', 40, 80, 400, 200);
    expect(frag.bounds.width).toBe(400);

    const session = app.DeckBuilder.fromActive({ brand: 'anthropic', layout: 'presentation_core' });
    const s2 = session.addStructuredSlide('cover', { title: '2026 Strategy' });
    session.insertNativeChart(
      s2,
      {
        chartType: 'COLUMN_CLUSTERED',
        title: 'Throughput',
        categories: ['Q1', 'Q2'],
        series: [{ name: 'RPS', values: [120, 260], colorHex: '#2563EB' }],
      },
      { left: 60, top: 140, width: 400, height: 260 },
    );
    session.insertFormula(s2, 'E = mc^2', { left: 500, top: 200, width: 300, height: 80 });

    expect(app.TemplateRegistry.list('brand')).toHaveLength(1);
    expect(app.TemplateRegistry.inspectTemplate('brand', 'anthropic').palette?.accent).toBe(
      '#D97757',
    );

    const createdIds = app.DeckBuilder.buildFromPlan({
      brandId: 'brand-minimal',
      slides: [{ layoutId: 'hero-cover', slots: { title: 'PTC Architecture' } }],
    });
    expect(createdIds).toHaveLength(1);
    expect(mutations.some((m) => m.type === 'insert_svg_fragment')).toBe(true);
    expect(mutations.some((m) => m.type === 'insert_native_chart')).toBe(true);
    expect(mutations.some((m) => m.type === 'insert_formula')).toBe(true);
    expect(mutations.some((m) => m.type === 'apply_deck_blueprint')).toBe(true);
  });
});
