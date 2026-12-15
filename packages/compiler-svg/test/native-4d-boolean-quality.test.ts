import { describe, expect, it } from 'vitest';
import {
  FileSystemTemplateCatalog,
  injectOverlayGroupsIntoSlideSvg,
  renderFormulaGroupSvg,
  renderNativeChartGroupSvg,
  renderStructuredSlideSvg,
} from '@re-ppt-master/compiler-svg';
import {
  type BooleanOperandShape,
  createGeometryBooleanEngine,
  createTextOutlineEngine,
  evaluateShapeBooleanOp,
  loadOptionalHarfBuzzWasm,
  loadOptionalPathKitWasm,
  operandToContours,
} from '../src/native/boolean-outline/wasm-geometry.js';
import {
  computeRelativeLuminance,
  computeWcagContrastRatio,
  inspectSvgQualityNative,
  measureTextWidthPx,
  PPTX_SLIDE_EMU_MAX,
  PPTX_SLIDE_EMU_MIN,
} from '../src/native/quality/svg-quality.js';

describe('Phase 4 Slice 4D: Pure-TS / Lazy-WASM Boolean Geometry & Text Outline Engine', () => {
  const rectA: BooleanOperandShape = { type: 'rect', x: 0, y: 0, width: 100, height: 100 };
  const rectB: BooleanOperandShape = { type: 'rect', x: 50, y: 0, width: 100, height: 100 };

  it('evaluates all 6 boolean operations accurately on overlapping 100x100 squares', () => {
    const union = evaluateShapeBooleanOp('union', [rectA, rectB]);
    expect(union.isEmpty).toBe(false);
    expect(union.backend).toBe('pure-ts');
    expect(union.area).toBeCloseTo(15000, 1);
    expect(union.bounds.minX).toBeCloseTo(0, 3);
    expect(union.bounds.maxX).toBeCloseTo(150, 3);
    expect(union.bounds.minY).toBeCloseTo(0, 3);
    expect(union.bounds.maxY).toBeCloseTo(100, 3);
    expect(union.pathD).toMatch(/^M .+ Z$/);

    const intersect = evaluateShapeBooleanOp('intersect', [rectA, rectB]);
    expect(intersect.isEmpty).toBe(false);
    expect(intersect.area).toBeCloseTo(5000, 1);
    expect(intersect.bounds.minX).toBeCloseTo(50, 3);
    expect(intersect.bounds.maxX).toBeCloseTo(100, 3);
    expect(intersect.pathD).toMatch(/^M .+ Z$/);

    const subtract = evaluateShapeBooleanOp('subtract', [rectA, rectB]);
    expect(subtract.isEmpty).toBe(false);
    expect(subtract.area).toBeCloseTo(5000, 1);
    expect(subtract.bounds.minX).toBeCloseTo(0, 3);
    expect(subtract.bounds.maxX).toBeCloseTo(50, 3);
    expect(subtract.pathD).toMatch(/^M .+ Z$/);

    const combine = evaluateShapeBooleanOp('combine', [rectA, rectB]);
    expect(combine.isEmpty).toBe(false);
    expect(combine.area).toBeCloseTo(10000, 1);
    expect(combine.contours.length).toBe(2);
    expect(combine.bounds.minX).toBeCloseTo(0, 3);
    expect(combine.bounds.maxX).toBeCloseTo(150, 3);
    expect((combine.pathD.match(/Z/g) ?? []).length).toBe(2);

    const fragment = evaluateShapeBooleanOp('fragment', [rectA, rectB]);
    expect(fragment.isEmpty).toBe(false);
    expect(fragment.fragments.length).toBe(3);
    expect(fragment.area).toBeCloseTo(15000, 1);
    expect(fragment.fragments[0]!.bounds.minX).toBeCloseTo(0, 2);
    expect(fragment.fragments[0]!.area).toBeCloseTo(5000, 1);
    expect(fragment.fragments[1]!.bounds.minX).toBeCloseTo(50, 2);
    expect(fragment.fragments[1]!.area).toBeCloseTo(5000, 1);
    expect(fragment.fragments[2]!.bounds.minX).toBeCloseTo(100, 2);
    expect(fragment.fragments[2]!.area).toBeCloseTo(5000, 1);

    const partition = evaluateShapeBooleanOp('partition', [rectA, rectB]);
    expect(partition.isEmpty).toBe(false);
    expect(partition.fragments.length).toBe(2);
    expect(partition.area).toBeCloseTo(10000, 1);
    expect(partition.fragments[0]!.bounds.minX).toBeCloseTo(0, 2);
    expect(partition.fragments[0]!.area).toBeCloseTo(5000, 1);
    expect(partition.fragments[1]!.bounds.minX).toBeCloseTo(50, 2);
    expect(partition.fragments[1]!.area).toBeCloseTo(5000, 1);
  });

  it('evaluates all 6 boolean operations accurately against analytical areas on overlapping circles', () => {
    const r = 50;
    const circleA: BooleanOperandShape = { type: 'circle', cx: 100, cy: 100, r, segments: 96 };
    const circleB: BooleanOperandShape = { type: 'circle', cx: 150, cy: 100, r, segments: 96 };

    // Exact analytical areas for two equal circles of radius r separated by d = r:
    const singleArea = Math.PI * r * r; // ~7853.98
    const lensArea = r * r * ((2 * Math.PI) / 3 - Math.sqrt(3) / 2); // ~3070.92
    const expectedUnion = 2 * singleArea - lensArea; // ~12637.04
    const expectedSubtract = singleArea - lensArea; // ~4783.06
    const expectedCombine = 2 * singleArea - 2 * lensArea; // ~9566.12

    const union = evaluateShapeBooleanOp('union', [circleA, circleB]);
    const intersect = evaluateShapeBooleanOp('intersect', [circleA, circleB]);
    const subtract = evaluateShapeBooleanOp('subtract', [circleA, circleB]);
    const combine = evaluateShapeBooleanOp('combine', [circleA, circleB]);
    const fragment = evaluateShapeBooleanOp('fragment', [circleA, circleB]);
    const partition = evaluateShapeBooleanOp('partition', [circleA, circleB]);

    // Within 0.5% tolerance for 96-gon circle approximation
    expect(Math.abs(union.area - expectedUnion) / expectedUnion).toBeLessThan(0.005);
    expect(Math.abs(intersect.area - lensArea) / lensArea).toBeLessThan(0.005);
    expect(Math.abs(subtract.area - expectedSubtract) / expectedSubtract).toBeLessThan(0.005);
    expect(Math.abs(combine.area - expectedCombine) / expectedCombine).toBeLessThan(0.005);

    // Sorted top-to-bottom (minY), then left-to-right (minX):
    // Both crescents reach minY=50 before the inner lens (minY=100 - r*sqrt(3)/2 ≈ 56.70).
    expect(fragment.fragments.length).toBe(3);
    expect(Math.abs(fragment.area - expectedUnion) / expectedUnion).toBeLessThan(0.005);
    expect(Math.abs(fragment.fragments[0]!.area - expectedSubtract) / expectedSubtract).toBeLessThan(0.005);
    expect(Math.abs(fragment.fragments[1]!.area - expectedSubtract) / expectedSubtract).toBeLessThan(0.005);
    expect(Math.abs(fragment.fragments[2]!.area - lensArea) / lensArea).toBeLessThan(0.005);
    expect(fragment.fragments[0]!.bounds.minY).toBeLessThan(fragment.fragments[2]!.bounds.minY);

    expect(partition.fragments.length).toBe(2);
    expect(Math.abs(partition.area - singleArea) / singleArea).toBeLessThan(0.005);
    expect(Math.abs(partition.fragments[0]!.area - expectedSubtract) / expectedSubtract).toBeLessThan(0.005);
    expect(Math.abs(partition.fragments[1]!.area - lensArea) / lensArea).toBeLessThan(0.005);
    expect(partition.fragments.every((f) => f.pathD.startsWith('M ') && f.pathD.endsWith(' Z'))).toBe(true);
  });

  it('handles disjoint, identical, and 3-operand boolean edge cases cleanly', () => {
    const farRect: BooleanOperandShape = { type: 'rect', x: 300, y: 0, width: 100, height: 100 };
    const disjointInter = evaluateShapeBooleanOp('intersect', [rectA, farRect]);
    expect(disjointInter.isEmpty).toBe(true);
    expect(disjointInter.area).toBe(0);
    expect(disjointInter.pathD).toBe('');

    const disjointUnion = evaluateShapeBooleanOp('union', [rectA, farRect]);
    expect(disjointUnion.area).toBeCloseTo(20000, 1);
    expect(disjointUnion.contours.length).toBe(2);

    const sameSub = evaluateShapeBooleanOp('subtract', [rectA, rectA]);
    expect(sameSub.isEmpty).toBe(true);
    expect(sameSub.area).toBe(0);

    const sameXor = evaluateShapeBooleanOp('combine', [rectA, rectA]);
    expect(sameXor.isEmpty).toBe(true);
    expect(sameXor.area).toBe(0);

    // 3 overlapping 100x100 squares offset by 50 each: [0..100], [50..150], [100..200]
    const rectC: BooleanOperandShape = { type: 'rect', x: 100, y: 0, width: 100, height: 100 };
    const threeUnion = evaluateShapeBooleanOp('union', [rectA, rectB, rectC]);
    expect(threeUnion.area).toBeCloseTo(20000, 1);
    const threeFragment = evaluateShapeBooleanOp('fragment', [rectA, rectB, rectC]);
    expect(threeFragment.fragments.length).toBe(4);
    expect(threeFragment.area).toBeCloseTo(20000, 1);
  });

  it('handles concentric hole subtraction, partition excludeCutters, and all SVG primitive operand types', () => {
    // Square with concentric hole -> area = 10000 - 2500 = 7500
    const outer: BooleanOperandShape = { type: 'rect', frame: [0, 0, 100, 100] };
    const hole: BooleanOperandShape = { type: 'rect', x: 25, y: 25, width: 50, height: 50 };
    const ring = evaluateShapeBooleanOp('subtract', [outer, hole]);
    expect(ring.contours.length).toBe(2);
    expect(ring.area).toBeCloseTo(7500, 1);

    // Chained intersect of the ring-with-hole path against left half [0,0,50,100] -> exact half area 3750
    const halfRing = evaluateShapeBooleanOp('intersect', [
      { type: 'path', d: ring.pathD },
      { type: 'rect', x: 0, y: 0, width: 50, height: 100 },
    ]);
    expect(halfRing.area).toBeCloseTo(3750, 1);

    // Partition with excludeCutters splits a bar into two disconnected pieces
    const bar: BooleanOperandShape = { type: 'rect', x: 0, y: 0, width: 200, height: 100 };
    const cutter: BooleanOperandShape = { type: 'rect', x: 80, y: -10, width: 40, height: 120 };
    const split = evaluateShapeBooleanOp('partition', [bar, cutter], { excludeCutters: true });
    expect(split.fragments.length).toBe(2);
    expect(split.fragments[0]!.area).toBeCloseTo(8000, 1);
    expect(split.fragments[1]!.area).toBeCloseTo(8000, 1);
    expect(split.area).toBeCloseTo(16000, 1);

    // Rounded rect, ellipse, polygon, and cubic Bezier SVG path operands
    const rounded = operandToContours({ type: 'rect', x: 0, y: 0, width: 100, height: 60, rx: 12 });
    expect(rounded.length).toBe(1);
    expect(rounded[0]!.length).toBeGreaterThan(8);

    const ellipse = evaluateShapeBooleanOp('intersect', [
      { type: 'ellipse', cx: 100, cy: 100, rx: 60, ry: 30 },
      { type: 'polygon', points: '100,50 180,50 180,150 100,150' },
    ]);
    const halfEllipse = (Math.PI * 60 * 30) / 2;
    expect(Math.abs(ellipse.area - halfEllipse) / halfEllipse).toBeLessThan(0.01);

    const pathShape = evaluateShapeBooleanOp('union', [
      { type: 'path', d: 'M 0 0 H 60 V 40 H 0 Z' },
      { type: 'path', d: 'M 40 0 C 40 0 100 0 100 0 L 100 40 L 40 40 Z' },
    ]);
    expect(pathShape.area).toBeCloseTo(4000, 1);
  });

  it('gracefully handles missing optional pathkit-wasm / harfbuzzjs and falls back seamlessly to pure TS', async () => {
    const pkLoad = await loadOptionalPathKitWasm({ forceReload: true });
    expect(pkLoad.packageName).toBe('pathkit-wasm');
    expect(typeof pkLoad.available).toBe('boolean');

    const hbLoad = await loadOptionalHarfBuzzWasm({ forceReload: true });
    expect(hbLoad.packageName).toBe('harfbuzzjs');
    expect(typeof hbLoad.available).toBe('boolean');

    // In offline repo environment without optional WASM deps, engine falls back seamlessly without throwing
    const boolEngine = await createGeometryBooleanEngine();
    expect(['pure-ts', 'pathkit-wasm']).toContain(boolEngine.backend);
    const res = boolEngine.evaluate('union', [rectA, rectB]);
    expect(res.area).toBeCloseTo(15000, 1);

    const textEngine = await createTextOutlineEngine();
    expect(['pure-ts-metrics', 'harfbuzzjs-wasm']).toContain(textEngine.backend);
    const outlined = textEngine.outlineText({
      text: 'Hello 世界',
      fontSizePx: 24,
      fontFamily: 'Arial, sans-serif',
      x: 40,
      y: 100,
    });
    expect(outlined.glyphs.length).toBe(8);
    expect(outlined.totalAdvancePx).toBeGreaterThan(80);
    expect(outlined.bounds.width).toBeCloseTo(outlined.totalAdvancePx, 3);
    expect(outlined.combinedPathD).toContain('M ');
    expect(outlined.combinedPathD).toContain('Z');
    // CJK characters advance by 1.0em = 24px
    const cjkGlyph = outlined.glyphs[6]!;
    expect(cjkGlyph.char).toBe('世');
    expect(cjkGlyph.xAdvance).toBeCloseTo(24, 3);
  });
});

describe('Phase 4 Slice 4D: Pure-TS Static SVG Quality Checker (inspectSvgQualityNative)', () => {
  it('passes clean synthesized Anthropic slides (cover, kpi_dashboard, chart+formula, table) with 0 errors', () => {
    const catalog = new FileSystemTemplateCatalog();
    const config = {
      canvas: 'ppt169' as const,
      brand: 'anthropic',
      layout: 'presentation_core',
      style: 'consulting-decision',
    };

    const coverSvg = renderStructuredSlideSvg({
      pageKey: 'cover',
      config,
      catalog,
      slideIndex: 0,
      totalSlides: 4,
      slots: {
        kicker: 'AI Engineering Architecture',
        title: 're-ppt-master: Native TS Slide Engine',
        subtitle: 'Zero-Python SVG quality & DrawingML compiler pipeline',
        author: 'Platform Team',
        date: '2026-12',
      },
    });
    const coverReport = inspectSvgQualityNative(coverSvg);
    expect(coverReport.valid).toBe(true);
    expect(coverReport.errors).toEqual([]);
    expect(coverReport.metrics.elementCount).toBeGreaterThan(5);
    expect(coverReport.metrics.textCount).toBeGreaterThan(2);
    expect(coverReport.metrics.minContrastRatio).not.toBeNull();

    const kpiSvg = renderStructuredSlideSvg({
      pageKey: 'kpi_dashboard',
      config,
      catalog,
      slideIndex: 1,
      totalSlides: 4,
      slots: {
        title: 'PTC Execution Cuts Latency & Token Cost',
        kpi_1: { label: 'Latency', value: '-68%', subtext: '4.5s per deck' },
        kpi_2: { label: 'Tokens', value: '-74%', subtext: 'Single batch' },
        kpi_3: { label: 'Editability', value: '100%', subtext: 'Native OOXML' },
        content: {
          items: [
            'Pure TS quality check executes in single-digit milliseconds.',
            'Native charts, tables, and OMML formulas pass contract checks.',
          ],
        },
        source: 'Benchmark Suite v2',
      },
    });
    const kpiReport = inspectSvgQualityNative(kpiSvg);
    expect(kpiReport.valid).toBe(true);
    expect(kpiReport.errors).toEqual([]);

    const baseChartSvg = renderStructuredSlideSvg({
      pageKey: 'chart_insight',
      config,
      catalog,
      slideIndex: 2,
      totalSlides: 4,
      slots: {
        title: 'Quarterly Throughput Scaling',
        key_message: { items: ['Throughput scales linearly across slide batches.'] },
      },
    });
    const chartOverlay = renderNativeChartGroupSvg(
      'throughput_chart',
      {
        chartType: 'COLUMN_CLUSTERED',
        title: 'Throughput',
        categories: ['Q1', 'Q2', 'Q3', 'Q4'],
        series: [{ name: 'Decks/min', values: [12, 24, 38, 56] }],
      },
      { left: 60, top: 120, width: 520, height: 320 },
    );
    const formulaOverlay = renderFormulaGroupSvg(
      'speedup_formula',
      '\\text{Speedup} = \\frac{T_{\\text{legacy}}}{T_{\\text{native}}}',
      { left: 620, top: 410, width: 280, height: 60 },
      { fontSizePt: 18, colorHex: '#191919' },
    );
    const chartSlideSvg = injectOverlayGroupsIntoSlideSvg(baseChartSvg, [chartOverlay, formulaOverlay]);
    const chartReport = inspectSvgQualityNative(chartSlideSvg);
    expect(chartReport.valid).toBe(true);
    expect(chartReport.errors).toEqual([]);
    expect(chartReport.metrics.nativeObjectCount).toBe(2);

    const tableSvg = renderStructuredSlideSvg({
      pageKey: 'table_summary',
      config,
      catalog,
      slideIndex: 3,
      totalSlides: 4,
      slots: {
        title: 'Architecture Comparison',
        table: {
          rows: [
            ['Metric', 'Legacy', 'Native TS'],
            ['Latency', '14.2s', '1.8s'],
            ['Python Deps', 'Required', 'Zero'],
          ],
        },
      },
    });
    const tableReport = inspectSvgQualityNative(tableSvg);
    expect(tableReport.valid).toBe(true);
    expect(tableReport.errors).toEqual([]);
    expect(tableReport.metrics.nativeObjectCount).toBe(1);
  });

  it('rejects malformed XML, invalid root, and out-of-range canvas EMU bounds as fatal errors', () => {
    const malformed = inspectSvgQualityNative('<svg viewBox="0 0 1280 720"><rect x="0" y="0"></svg>');
    expect(malformed.valid).toBe(false);
    expect(malformed.errors.some((e) => e.code === 'MALFORMED_XML')).toBe(true);

    const badRoot = inspectSvgQualityNative('<div id="not-svg">hello</div>');
    expect(badRoot.valid).toBe(false);
    expect(badRoot.errors.some((e) => e.code === 'INVALID_SVG_ROOT')).toBe(true);

    const tooSmall = inspectSvgQualityNative('<svg viewBox="0 0 40 40"><rect x="0" y="0" width="40" height="40" fill="#FFFFFF"/></svg>');
    expect(tooSmall.valid).toBe(false);
    expect(tooSmall.errors.some((e) => e.code === 'CANVAS_EMU_OUT_OF_RANGE')).toBe(true);

    const tooLarge = inspectSvgQualityNative('<svg viewBox="0 0 6000 4000"><rect x="0" y="0" width="6000" height="4000" fill="#FFFFFF"/></svg>');
    expect(tooLarge.valid).toBe(false);
    expect(tooLarge.errors.some((e) => e.code === 'CANVAS_EMU_OUT_OF_RANGE')).toBe(true);

    expect(PPTX_SLIDE_EMU_MIN).toBe(914_400);
    expect(PPTX_SLIDE_EMU_MAX).toBe(51_206_400);

    const missingVb = inspectSvgQualityNative('<svg width="1280" height="720"><rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/></svg>');
    expect(missingVb.valid).toBe(true);
    expect(missingVb.warnings.some((w) => w.code === 'MISSING_VIEWBOX')).toBe(true);
  });

  it('catches forbidden <script>, <foreignObject>, <iframe>, and event handlers as fatal errors', () => {
    const withScript = inspectSvgQualityNative(
      '<svg viewBox="0 0 1280 720" onload="alert(1)"><script>alert(1)</script><rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/></svg>',
    );
    expect(withScript.valid).toBe(false);
    expect(withScript.errors.some((e) => e.code === 'FORBIDDEN_ELEMENT' && e.tagName === 'script')).toBe(true);
    expect(withScript.errors.some((e) => e.code === 'FORBIDDEN_EVENT_HANDLER')).toBe(true);

    const withForeign = inspectSvgQualityNative(
      '<svg viewBox="0 0 1280 720"><foreignObject x="0" y="0" width="200" height="100"><iframe src="https://example.com"/></foreignObject></svg>',
    );
    expect(withForeign.valid).toBe(false);
    expect(withForeign.errors.some((e) => e.code === 'FORBIDDEN_ELEMENT' && e.tagName === 'foreignobject')).toBe(true);
    expect(withForeign.errors.some((e) => e.code === 'FORBIDDEN_ELEMENT' && e.tagName === 'iframe')).toBe(true);

    const withOnclick = inspectSvgQualityNative(
      '<svg viewBox="0 0 1280 720"><rect x="0" y="0" width="100" height="100" fill="#FFFFFF" onclick="doEvil()"/></svg>',
    );
    expect(withOnclick.valid).toBe(false);
    expect(withOnclick.errors.some((e) => e.code === 'FORBIDDEN_EVENT_HANDLER')).toBe(true);
  });

  it('catches broken or incomplete native object JSON metadata for chart, table, and formula', () => {
    const brokenJson = inspectSvgQualityNative(
      '<svg viewBox="0 0 1280 720">' +
        '<g id="bad-chart" data-pptx-replace-with="chart"><metadata type="application/json">{not valid json</metadata></g>' +
        '</svg>',
    );
    expect(brokenJson.valid).toBe(false);
    expect(brokenJson.errors.some((e) => e.code === 'INVALID_NATIVE_METADATA' && e.elementId === 'bad-chart')).toBe(true);

    const missingFields = inspectSvgQualityNative(
      '<svg viewBox="0 0 1280 720">' +
        '<g id="chart-no-series" data-pptx-replace-with="chart"><metadata type="application/json">{"type":"bar"}</metadata></g>' +
        '<g id="table-no-rows" data-pptx-replace-with="table"><metadata type="application/json">{"columns":["A"]}</metadata></g>' +
        '<g id="formula-no-latex" data-pptx-replace-with="formula"><metadata type="application/json">{"latex":"   "}</metadata></g>' +
        '</svg>',
    );
    expect(missingFields.valid).toBe(false);
    expect(missingFields.metrics.nativeObjectCount).toBe(3);
    expect(missingFields.errors.filter((e) => e.code === 'INVALID_NATIVE_METADATA').length).toBe(3);
  });

  it('detects canvas edge overflow and parent data-pptx-bounds overflow using font_advances.json + CJK 1.0em', () => {
    // Verify CJK 1.0em measurement directly
    expect(measureTextWidthPx('中文测试', { fontSizePx: 20 })).toBeCloseTo(80, 3);
    expect(measureTextWidthPx('MMMM', { fontSizePx: 20, fontFamily: 'Arial' })).toBeGreaterThan(60);

    const overflowSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      // Overflows canvas right edge (starts at x=1150, ~260px wide -> right ~1410 > 1280)
      '<text id="canvas-overflow" x="1150" y="100" font-size="24" fill="#111111">Canvas Edge Overflow Title</text>' +
      // Overflows parent group data-pptx-bounds (group right=300, CJK text 12 chars * 24px = 288px starting at x=120 -> right=408 > 300)
      '<g id="card-1" data-pptx-bounds="100 200 200 120">' +
      '<rect x="100" y="200" width="200" height="120" fill="#F8FAFC"/>' +
      '<text id="bounds-overflow" x="120" y="260" font-size="24" fill="#111111">这是一段明显超出卡片边界的中文文本</text>' +
      '</g>' +
      '</svg>';

    const report = inspectSvgQualityNative(overflowSvg);
    expect(report.valid).toBe(true); // warnings only, not fatal errors
    expect(report.warnings.some((w) => w.code === 'TEXT_CANVAS_OVERFLOW' && w.elementId === 'canvas-overflow')).toBe(true);
    expect(report.warnings.some((w) => w.code === 'TEXT_BOUNDS_OVERFLOW' && w.elementId === 'bounds-overflow')).toBe(true);
    expect(report.diagnostics.filter((d) => d.code === 'TEXT_OVERFLOW_RISK').length).toBeGreaterThanOrEqual(2);
  });

  it('detects overlapping sibling <text> collisions without false positives on properly spaced lines', () => {
    const collidingSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      '<g id="collision-group">' +
      '<text id="t1" x="100" y="160" font-size="28" fill="#111111">Primary Headline Text</text>' +
      '<text id="t2" x="110" y="168" font-size="28" fill="#111111">Overlapping Subtitle Text</text>' +
      '</g>' +
      '</svg>';

    const collidingReport = inspectSvgQualityNative(collidingSvg);
    expect(collidingReport.warnings.some((w) => w.code === 'TEXT_COLLISION')).toBe(true);
    expect(collidingReport.diagnostics.some((d) => d.code === 'TEXT_OVERFLOW_RISK')).toBe(true);

    const spacedSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      '<g id="clean-group">' +
      '<text id="l1" x="100" y="160" font-size="24" fill="#111111">Line One Heading</text>' +
      '<text id="l2" x="100" y="194" font-size="24" fill="#111111">Line Two Properly Spaced</text>' +
      '</g>' +
      '</svg>';

    const spacedReport = inspectSvgQualityNative(spacedSvg);
    expect(spacedReport.warnings.some((w) => w.code === 'TEXT_COLLISION')).toBe(false);
  });

  it('computes WCAG 2.1 relative luminance and flags low-contrast normal and large text', () => {
    // Black vs White = 21:1; #CCCCCC vs #FFFFFF ≈ 1.61:1
    expect(computeRelativeLuminance('#FFFFFF')).toBeCloseTo(1, 5);
    expect(computeRelativeLuminance('#000000')).toBeCloseTo(0, 5);
    expect(computeWcagContrastRatio('#000000', '#FFFFFF')).toBeCloseTo(21, 2);
    expect(computeWcagContrastRatio('#CCCCCC', '#FFFFFF')).toBeCloseTo(1.606, 2);

    const lowContrastSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      '<text id="low-normal" x="80" y="120" font-size="18" fill="#CCCCCC">Hard to read light gray</text>' +
      '<rect x="80" y="200" width="400" height="120" fill="#1E293B"/>' +
      '<text id="high-dark-card" x="100" y="270" font-size="20" fill="#FFFFFF">Crisp white on dark slate</text>' +
      '</svg>';

    const report = inspectSvgQualityNative(lowContrastSvg);
    expect(report.valid).toBe(true);
    const contrastWarnings = report.warnings.filter((w) => w.code === 'LOW_CONTRAST');
    expect(contrastWarnings.length).toBe(1);
    expect(contrastWarnings[0]!.elementId).toBe('low-normal');
    expect(report.metrics.minContrastRatio).not.toBeNull();
    expect(report.metrics.minContrastRatio!).toBeCloseTo(1.606, 2);

    // Distinguish large text (>= 3.0) vs normal text (>= 4.5): #949494 on #FFFFFF ≈ 3.03:1
    const midContrastSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      '<text id="large-ok" x="80" y="120" font-size="28" fill="#949494">Large text passes 3.0</text>' +
      '<text id="normal-fail" x="80" y="200" font-size="16" fill="#949494">Normal text fails 4.5</text>' +
      '<text id="large-fail" x="80" y="280" font-size="28" fill="#AAAAAA">Large text fails 3.0</text>' +
      '</svg>';
    const midReport = inspectSvgQualityNative(midContrastSvg);
    const lowIds = midReport.warnings.filter((w) => w.code === 'LOW_CONTRAST').map((w) => w.elementId);
    expect(lowIds).not.toContain('large-ok');
    expect(lowIds).toContain('normal-fail');
    expect(lowIds).toContain('large-fail');

    // High-contrast slide passes with zero LOW_CONTRAST warnings
    const highContrastSvg =
      '<svg viewBox="0 0 1280 720">' +
      '<rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>' +
      '<text id="crisp" x="80" y="120" font-size="18" fill="#191919">High Contrast Copy</text>' +
      '</svg>';
    const cleanReport = inspectSvgQualityNative(highContrastSvg);
    expect(cleanReport.warnings.filter((w) => w.code === 'LOW_CONTRAST')).toEqual([]);
    expect(cleanReport.metrics.minContrastRatio!).toBeGreaterThan(15);
  });
});
