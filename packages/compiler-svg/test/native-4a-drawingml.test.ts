import { describe, expect, it, vi } from 'vitest';
import {
  buildChartWorkbookXlsxBytes,
  OpcPackage,
  parsePptxToSnapshot,
  TRANSPARENT_1X1_PNG_BYTES,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import {
  evaluateDrawingMlFormula,
  evaluatePresetGeometry,
  isValidPresetShapeName,
  listPresetShapeNames,
} from '../src/native/shapes/preset-shapes.js';
import {
  applyMatrix,
  multiplyMatrix,
  parseAndNormalizeSvgPath,
  parseTransformAttr,
  pathCommandsToCustomGeomXml,
} from '../src/native/drawingml/svg-path.js';
import {
  computeBaselineTopPx,
  estimateTextWidthPx,
  resolveFontFamilyPair,
} from '../src/native/drawingml/text-metrics.js';
import {
  parseStrokeDasharray,
  PRST_DASH_PATTERNS,
} from '../src/native/drawingml/styles.js';
import {
  compileSingleSlideSvg,
  packageCompiledSlidesToPptx,
} from '../src/native/drawingml/slide-compiler.js';
import { renderStructuredSlideSvg } from '../src/synthesizer.js';
import type { NativeObjectCompilerHooks } from '../src/native/types.js';

const PNG_DATA_URI = `data:image/png;base64,${Buffer.from(TRANSPARENT_1X1_PNG_BYTES).toString('base64')}`;

/** Valid 4x2 PNG so slice aspect-ratio crop produces a non-zero `<a:srcRect>` when placed in a 100x100 square. */
const PNG_4X2_BASE64 =
  'iVBORw0KGgoAAAANSUhEUgAAAAQAAAACCAYAAAB/qH1jAAAAEElEQVR4nGP4z8DwH4YZAQAGAgH/93h2aQAAAABJRU5ErkJggg==';
const PNG_4X2_DATA_URI = `data:image/png;base64,${PNG_4X2_BASE64}`;

describe('Phase 4A: 187 OOXML Preset Shapes & Formula Evaluator', () => {
  it('loads all 187 official ST_ShapeType preset names and validates lookups', () => {
    const names = listPresetShapeNames();
    expect(names).toHaveLength(187);
    expect(new Set(names).size).toBe(187);

    expect(isValidPresetShapeName('roundRect')).toBe(true);
    expect(isValidPresetShapeName('chevron')).toBe(true);
    expect(isValidPresetShapeName('star5')).toBe(true);
    expect(isValidPresetShapeName('rightArrow')).toBe(true);
    expect(isValidPresetShapeName('flowChartDecision')).toBe(true);
    expect(isValidPresetShapeName('chartPlus')).toBe(true);
    expect(isValidPresetShapeName('notARealPreset')).toBe(false);
  });

  it('implements all 17 OOXML DrawingML formula operators accurately', () => {
    const g = { w: 200, h: 100, ss: 100, x: 30, y: 40, neg: -15, ang90: 5_400_000 };

    expect(evaluateDrawingMlFormula('val 12345', g)).toBe(12345);
    expect(evaluateDrawingMlFormula('*/ w 3 4', g)).toBe(150);
    expect(evaluateDrawingMlFormula('*/ w 1 0', g)).toBe(0);
    expect(evaluateDrawingMlFormula('+- w h x', g)).toBe(270);
    expect(evaluateDrawingMlFormula('+- w 0 x 0', g)).toBe(170); // POI harmless trailing 0
    expect(evaluateDrawingMlFormula('+/ x y 2', g)).toBe(35);
    expect(evaluateDrawingMlFormula('?: 1 10 20', g)).toBe(10);
    expect(evaluateDrawingMlFormula('?: 0 10 20', g)).toBe(20);
    expect(evaluateDrawingMlFormula('abs neg', g)).toBe(15);
    expect(evaluateDrawingMlFormula('at2 0 10', g)).toBeCloseTo(5_400_000, 3);
    expect(evaluateDrawingMlFormula('cat2 100 3 4', g)).toBeCloseTo(60, 6);
    expect(evaluateDrawingMlFormula('sat2 100 3 4', g)).toBeCloseTo(80, 6);
    expect(evaluateDrawingMlFormula('cos 100 ang90', g)).toBeCloseTo(0, 6);
    expect(evaluateDrawingMlFormula('sin 100 ang90', g)).toBeCloseTo(100, 6);
    expect(evaluateDrawingMlFormula('tan 100 cd8', g)).toBeCloseTo(100, 6); // 45 deg
    expect(evaluateDrawingMlFormula('max x y', g)).toBe(40);
    expect(evaluateDrawingMlFormula('min x y', g)).toBe(30);
    expect(evaluateDrawingMlFormula('mod 3 4 0', g)).toBeCloseTo(5, 6);
    expect(evaluateDrawingMlFormula('pin 0 150 100', g)).toBe(100);
    expect(evaluateDrawingMlFormula('pin 0 -5 100', g)).toBe(0);
    expect(evaluateDrawingMlFormula('sqrt 81', g)).toBe(9);
    // Dynamic built-in guides
    expect(evaluateDrawingMlFormula('val wd2', g)).toBe(100);
    expect(evaluateDrawingMlFormula('val hd4', g)).toBe(25);
    expect(evaluateDrawingMlFormula('val ssd10', g)).toBe(10);
  });

  it('evaluates ALL 187 preset shapes cleanly for square and rectangular frames', () => {
    const names = listPresetShapeNames();
    for (const name of names) {
      const sq = evaluatePresetGeometry(name, 914_400, 914_400);
      expect(sq.name).toBe(name);
      expect(sq.pathCount).toBeGreaterThan(0);
      for (const v of Object.values(sq.gdLst)) {
        expect(Number.isFinite(v)).toBe(true);
      }

      const rect = evaluatePresetGeometry(name, 1_828_800, 914_400);
      expect(rect.pathCount).toBeGreaterThan(0);
      if (rect.textRect) {
        expect(Number.isFinite(rect.textRect.l)).toBe(true);
        expect(Number.isFinite(rect.textRect.r)).toBe(true);
      }
    }

    const roundRect = evaluatePresetGeometry('roundRect', 1_000_000, 500_000, { adj: 25_000 });
    expect(roundRect.avLst.adj).toBe(25_000);
    expect(roundRect.gdLst.a).toBe(25_000);
    expect(roundRect.gdLst.x1).toBeCloseTo(125_000, 3);
    expect(roundRect.gdLst.x2).toBeCloseTo(875_000, 3);
    expect(roundRect.textRect?.l).toBeCloseTo(roundRect.gdLst.il!, 3);

    const chevron = evaluatePresetGeometry('chevron', 2_000_000, 1_000_000);
    expect(chevron.avLst.adj).toBe(50_000);
    expect(chevron.textRect).not.toBeNull();

    const star5 = evaluatePresetGeometry('star5', 1_000_000, 1_000_000);
    expect(star5.avLst.adj).toBe(19_098);

    const rightArrow = evaluatePresetGeometry('rightArrow', 2_000_000, 1_000_000);
    expect(rightArrow.avLst.adj1).toBe(50_000);
    expect(rightArrow.avLst.adj2).toBe(50_000);
  });
});

describe('Phase 4A: SVG Transforms & Path Compiler', () => {
  it('parses and composes 2D affine transforms accurately', () => {
    const m = parseTransformAttr('translate(100, 50) rotate(90) scale(2, 3)');
    const pt = applyMatrix(m, 10, 0);
    // scale(2,3) -> (20, 0); rotate(90) -> (0, 20); translate(100,50) -> (100, 70)
    expect(pt.x).toBeCloseTo(100, 5);
    expect(pt.y).toBeCloseTo(70, 5);

    const rotPivot = parseTransformAttr('rotate(180 50 50)');
    const p2 = applyMatrix(rotPivot, 60, 50);
    expect(p2.x).toBeCloseTo(40, 5);
    expect(p2.y).toBeCloseTo(50, 5);

    const composed = multiplyMatrix(parseTransformAttr('translate(10, 20)'), parseTransformAttr('scale(2)'));
    const p3 = applyMatrix(composed, 5, 5);
    expect(p3).toEqual({ x: 20, y: 30 });
  });

  it('parses full SVG path grammar including compact arc flags and emits valid custGeom', () => {
    // Compact arc flag syntax: A10 10 0 0120 20 (largeArc=0, sweep=1, x=20, y=20)
    const compactArc = parseAndNormalizeSvgPath('M0 0 A10 10 0 0120 20 L30 20 Z');
    expect(compactArc[0]).toEqual({ cmd: 'M', args: [0, 0] });
    const cubicArcSegs = compactArc.filter((c) => c.cmd === 'C');
    expect(cubicArcSegs.length).toBeGreaterThanOrEqual(1);
    const lastArcSeg = cubicArcSegs[cubicArcSegs.length - 1]!;
    expect(lastArcSeg.args[4]).toBeCloseTo(20, 4);
    expect(lastArcSeg.args[5]).toBeCloseTo(20, 4);

    // Quadratic Q + smooth T + relative h/v + cubic C + smooth S
    const complex = parseAndNormalizeSvgPath(
      'M10 10 h40 v20 Q70 50 90 30 T130 30 C140 10 160 10 170 30 S200 50 210 30 z',
    );
    expect(complex.every((c) => ['M', 'L', 'C', 'Z'].includes(c.cmd))).toBe(true);
    expect(complex.filter((c) => c.cmd === 'C').length).toBe(4);

    const geom = pathCommandsToCustomGeomXml(complex, parseTransformAttr('translate(20, 10)'));
    expect(geom.xEmu).toBe(Math.round(30 * 9525));
    expect(geom.cxEmu).toBeGreaterThan(0);
    expect(geom.cyEmu).toBeGreaterThan(0);
    expect(geom.custGeomXml).toContain(
      '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst>',
    );
    expect(geom.custGeomXml).toContain('<a:cubicBezTo>');
    expect(geom.custGeomXml).toContain('<a:close/>');
  });
});

describe('Phase 4A: Text Metrics, Baseline & Dash Presets', () => {
  it('resolves safe Latin + EA font pairs and computes metrics-v1 baseline + CJK widths', () => {
    const stack = resolveFontFamilyPair('Helvetica Neue, PingFang SC, sans-serif');
    expect(stack.latin).toBe('Arial');
    expect(stack.ea).toBe('Microsoft YaHei');

    const jaStack = resolveFontFamilyPair('Arial, sans-serif', 'ja-JP');
    expect(jaStack.ea).toBe('Yu Gothic');

    // SimSun 64px half-point tie test matching text_baseline.py
    const simSunTop = computeBaselineTopPx(200, 64, 'SimSun', { text: '中文' });
    expect(simSunTop).toBeLessThan(200);
    expect(simSunTop).toBeGreaterThan(120);

    const arialTop = computeBaselineTopPx(100, 32, 'Arial', { text: 'Hello' });
    expect(arialTop).toBeLessThan(100);
    expect(arialTop).toBeGreaterThan(60);

    // Width estimation: CJK wide-char 1.0em + tracking
    const cjkWidth = estimateTextWidthPx('架构重构', 20, 'Microsoft YaHei', 2);
    // 4 chars * 20px + 3 * 2px = 86px
    expect(cjkWidth).toBeCloseTo(86, 4);

    const latinWidth = estimateTextWidthPx('Hello', 20, 'Arial');
    expect(latinWidth).toBeGreaterThan(35);
    expect(latinWidth).toBeLessThan(65);
  });

  it('recognizes all 11 DrawingML prstDash styles plus custom custDash arrays', () => {
    expect(parseStrokeDasharray('none').preset).toBe('solid');
    for (const [presetName, arr] of Object.entries(PRST_DASH_PATTERNS)) {
      const parsed = parseStrokeDasharray(arr.join(' '));
      expect(parsed.preset).toBe(presetName);
    }
    const custom = parseStrokeDasharray('12 6');
    expect(custom.preset).toBeNull();
    expect(custom.values).toEqual([12, 6]);
  });
});

describe('Phase 4A: SVG DOM Elements, Styles, Hooks & Zero-Python PPTX Packager', () => {
  it('compiles gradients, patterns, shadows, glow, dashes, markers, roundRect, donut arc, text, image, use, links, and hooks', () => {
    const inlineFormulaSpy = vi.fn(
      (latex: string) =>
        `<mc:AlternateContent><mc:Choice Requires="a14"><a14:m><m:oMath><m:r><m:t>${latex}</m:t></m:r></m:oMath></a14:m></mc:Choice><mc:Fallback><a:r><a:t>${latex}</a:t></a:r></mc:Fallback></mc:AlternateContent>`,
    );
    const tableHookSpy = vi.fn((_payload, boundsPx, alloc) => {
      const id = alloc.nextShapeId();
      return {
        shapeXmlFragments: [
          `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="NativeTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${Math.round(boundsPx.x * 9525)}" y="${Math.round(boundsPx.y * 9525)}"/><a:ext cx="${Math.round(boundsPx.width * 9525)}" cy="${Math.round(boundsPx.height * 9525)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1000000"/></a:tblGrid><a:tr h="400000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>CellA</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
        ],
        slideRels: [],
        packageParts: [],
      };
    });
    const hooks: NativeObjectCompilerHooks = {
      compileInlineFormula: inlineFormulaSpy,
      compileTable: tableHookSpy,
    };

    const svg = `
      <svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720" lang="zh-CN">
        <defs>
          <linearGradient id="linG" x1="0%" y1="0%" x2="100%" y2="100%">
            <stop offset="0%" stop-color="#2563EB" stop-opacity="0.9"/>
            <stop offset="100%" stop-color="#0D9488"/>
          </linearGradient>
          <radialGradient id="radG" cx="50%" cy="50%" r="50%">
            <stop offset="0%" stop-color="#F59E0B"/>
            <stop offset="100%" stop-color="#D97706" stop-opacity="0.5"/>
          </radialGradient>
          <pattern id="pat1" data-pptx-pattern="ltUpDiag" data-pptx-fg="#334155" data-pptx-bg="#F8FAFC" width="8" height="8" patternUnits="userSpaceOnUse"/>
          <filter id="dropShdw">
            <feDropShadow dx="4" dy="6" stdDeviation="5" flood-color="#000000" flood-opacity="0.4"/>
          </filter>
          <filter id="glowEff">
            <feGaussianBlur stdDeviation="4"/>
            <feFlood flood-color="#38BDF8" flood-opacity="0.8"/>
          </filter>
          <marker id="arrowEnd" markerWidth="6" markerHeight="6" refX="5" refY="3" orient="auto">
            <polygon points="0,0 6,3 0,6" fill="#1E293B"/>
          </marker>
          <g id="reusable-dot">
            <circle cx="0" cy="0" r="10" fill="#EF4444"/>
          </g>
        </defs>

        <!-- Full-canvas background rect -> <p:bg> -->
        <rect x="0" y="0" width="1280" height="720" fill="#F8FAFC"/>

        <g id="hero-cards">
          <!-- Symmetric roundRect with linear gradient & drop shadow -->
          <rect id="card-round" x="40" y="40" width="240" height="120" rx="16" fill="url(#linG)" filter="url(#dropShdw)"/>
          <!-- Asymmetric rx != ry -> custGeom -->
          <rect id="card-ellip-corner" x="300" y="40" width="200" height="100" rx="30" ry="10" fill="url(#radG)" stroke="#1E293B" stroke-width="2" stroke-dasharray="8 4" stroke-linecap="round" stroke-linejoin="round"/>
          <!-- Preset shape override with adjustment guide -->
          <rect id="chevron-step" x="520" y="40" width="180" height="90" data-pptx-prst="chevron" data-pptx-av-adj="val 30000" fill="url(#pat1)" filter="url(#glowEff)"/>
          <!-- Donut arc ring circle -->
          <circle id="donut-seg" cx="820" cy="110" r="50" fill="none" stroke="#2563EB" stroke-width="14" stroke-dasharray="157 314" transform="rotate(-90 820 110)"/>
          <!-- Line with arrow marker -->
          <line id="conn-arrow" x1="40" y1="210" x2="260" y2="210" stroke="#1E293B" stroke-width="2" stroke-dasharray="10 5" marker-end="url(#arrowEnd)"/>
          <!-- Reusable <use> expansion -->
          <use href="#reusable-dot" x="320" y="210"/>
          <!-- Hyperlinked button -->
          <a href="https://example.com">
            <rect x="360" y="190" width="120" height="40" rx="8" fill="#111827"/>
          </a>
        </g>

        <!-- Rich text with multi-tspan, CJK, rotation, and inline formula -->
        <g id="rich-text-grp">
          <text x="640" y="300" font-size="24" font-family="Arial, Microsoft YaHei" text-anchor="middle" fill="#0F172A">
            <tspan font-weight="700">核心公式：</tspan>
            <tspan data-pptx-inline-formula="E=mc^2">E=mc²</tspan>
            <tspan dy="32" font-style="italic" text-decoration="underline" letter-spacing="1.5" baseline-shift="super">Note</tspan>
          </text>
        </g>

        <!-- Image with preserveAspectRatio="xMidYMid slice" -->
        <image id="hero-img" x="960" y="40" width="120" height="120" href="${PNG_4X2_DATA_URI}" preserveAspectRatio="xMidYMid slice"/>

        <!-- Semantic table hook delegation -->
        <g id="semantic-tbl" data-pptx-bounds="40 380 500 220" data-pptx-replace-with="table">
          <metadata type="application/json">{"rows":[["A"],["B"]]}</metadata>
          <rect x="40" y="380" width="500" height="220" fill="#FFFFFF"/>
        </g>
      </svg>
    `;

    const res = compileSingleSlideSvg(svg, { hooks });

    expect(res.backgroundXml).toContain('<p:bg>');
    expect(res.backgroundXml).toContain('val="F8FAFC"');
    expect(res.slideXml).toContain('<a:gradFill rotWithShape="1">');
    expect(res.slideXml).toContain('<a:lin ang="');
    expect(res.slideXml).toContain('<a:path path="circle"><a:fillToRect');
    expect(res.slideXml).toContain('<a:pattFill prst="ltUpDiag">');
    expect(res.slideXml).toContain('<a:outerShdw blurRad="95250"'); // 2 * 5 * 9525 = 95250
    expect(res.slideXml).toContain('<a:alpha val="30000"/>'); // 0.4 * 0.75 * 100000 = 30000
    expect(res.slideXml).toContain('<a:glow rad="38100">'); // 4 * 9525 = 38100
    expect(res.slideXml).toContain('<a:prstGeom prst="roundRect">');
    expect(res.slideXml).toContain('<a:prstGeom prst="chevron"><a:avLst><a:gd name="adj" fmla="val 30000"/></a:avLst></a:prstGeom>');
    expect(res.slideXml).toContain('<a:prstDash val="lgDash"/>');
    expect(res.slideXml).toContain('<a:custDash><a:ds d="500000" sp="250000"/></a:custDash>');
    expect(res.slideXml).toContain('<a:tailEnd type="triangle"');
    expect(res.slideXml).toContain('name="donut-seg"');
    expect(res.slideXml).toContain('<a:custGeom>');
    expect(res.slideXml).toContain('<a:srcRect l="25000" t="0" r="25000" b="0"/>');
    expect(res.slideXml).toContain('<a:hlinkClick r:id=');
    expect(res.slideXml).toContain('xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"');
    expect(res.slideXml).toContain('xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"');
    expect(res.slideXml).toContain('b="1"');
    expect(res.slideXml).toContain('i="1"');
    expect(res.slideXml).toContain('u="sng"');
    expect(res.slideXml).toContain('baseline="30000"');

    expect(inlineFormulaSpy).toHaveBeenCalledWith('E=mc^2', expect.objectContaining({ fontSizeHpt: 1800 }));
    expect(tableHookSpy).toHaveBeenCalledTimes(1);
    expect(res.animTargets.get('hero-cards')?.length).toBeGreaterThanOrEqual(7);
    expect(res.animTargets.get('semantic-tbl')?.length).toBe(1);
    expect(res.packageParts.some((p) => p.partUri.startsWith('ppt/media/image'))).toBe(true);
    expect(res.slideRels.some((r) => r.targetPartOrExternalUri === 'https://example.com')).toBe(true);
  });

  it('assembles a multi-slide PPTX with zero Python that passes verifyPptxBytesIntegrity and parses into SlideTree', () => {
    const slide1Svg = renderStructuredSlideSvg({
      pageKey: 'cover',
      slots: {
        title: 're-ppt-master Phase 4A 纯 TypeScript 引擎',
        subtitle: 'Zero-Python Native SVG to DrawingML Compiler',
        meta: 'Engineering Architecture',
        date: '2026-12',
      },
      slideIndex: 0,
      totalSlides: 3,
    });

    const slide2Svg = `
      <svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720" lang="zh-CN">
        <rect x="0" y="0" width="1280" height="720" fill="#FFFFFF"/>
        <a href="#slide-1">
          <rect id="back-btn" x="64" y="40" width="160" height="44" rx="8" fill="#2563EB"/>
        </a>
        <text x="144" y="68" font-size="16" font-weight="700" text-anchor="middle" fill="#FFFFFF">Back to Cover</text>
        <image id="logo" x="1080" y="40" width="120" height="80" href="${PNG_DATA_URI}"/>
        <g id="chart-slot" data-pptx-bounds="80 140 720 460" data-pptx-replace-with="chart">
          <metadata type="application/json">{"type":"column","categories":["Q1","Q2"],"series":[{"name":"Rev","values":[12,18]}]}</metadata>
          <rect x="80" y="140" width="720" height="460" fill="#F1F5F9"/>
        </g>
      </svg>
    `;

    const slide3Svg = renderStructuredSlideSvg({
      pageKey: 'kpi_dashboard',
      slots: {
        title: 'Hidden Appendix Metrics',
        kpi_1: 'Speed | 5x | Zero Python',
        kpi_2: 'Shapes | 187 | ECMA-376',
        kpi_3: 'Fidelity | 100% | Native',
      },
      slideIndex: 2,
      totalSlides: 3,
    });

    const chartHook: NativeObjectCompilerHooks = {
      compileChart: (_payload, boundsPx, alloc) => {
        const shapeId = alloc.nextShapeId();
        const chartIdx = alloc.nextChartIndex();
        const wbIdx = alloc.nextWorkbookIndex();
        const chartRId = alloc.nextRelId();
        const chartUri = `ppt/charts/chart${chartIdx}.xml`;
        const wbUri = `ppt/embeddings/Microsoft_Excel_Worksheet${wbIdx}.xlsx`;
        const xlsxBytes = buildChartWorkbookXlsxBytes({
          categories: ['Q1', 'Q2'],
          series: [{ name: 'Rev', values: [12, 18] }],
        });
        const chartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart>
  <c:externalData r:id="rId1"/>
</c:chartSpace>`;
        const frameXml =
          `<p:graphicFrame>` +
          `<p:nvGraphicFramePr><p:cNvPr id="${shapeId}" name="Chart ${chartIdx}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
          `<p:xfrm><a:off x="${Math.round(boundsPx.x * 9525)}" y="${Math.round(boundsPx.y * 9525)}"/><a:ext cx="${Math.round(boundsPx.width * 9525)}" cy="${Math.round(boundsPx.height * 9525)}"/></p:xfrm>` +
          `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="${chartRId}"/></a:graphicData></a:graphic>` +
          `</p:graphicFrame>`;
        return {
          shapeXmlFragments: [frameXml],
          slideRels: [
            {
              rId: chartRId,
              typeUri: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
              targetPartOrExternalUri: chartUri,
            },
          ],
          packageParts: [
            {
              partUri: chartUri,
              contentType: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
              bytes: new TextEncoder().encode(chartXml),
              rels: [
                {
                  rId: 'rId1',
                  typeUri:
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
                  target: wbUri,
                },
              ],
            },
            {
              partUri: wbUri,
              contentTypeExtDefault: {
                ext: 'xlsx',
                contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
              },
              bytes: xlsxBytes,
            },
          ],
        };
      },
    };

    const pptxBytes = packageCompiledSlidesToPptx(
      [
        { svg: slide1Svg, notes: 'Opening speaker notes for slide 1.' },
        { svg: slide2Svg, notes: 'Walk through Q1/Q2 revenue chart.' },
        { svg: slide3Svg, hidden: true },
      ],
      {
        title: 'Phase 4A Pure TS Deck',
        hooks: chartHook,
        themeColors: {
          accent1: '#D97757',
          accent2: '#2563EB',
        },
      },
    );

    const integrity = verifyPptxBytesIntegrity(pptxBytes);
    expect(integrity.zipValid).toBe(true);
    expect(integrity.malformedXmlParts).toEqual([]);
    expect(integrity.missingContentTypeParts).toEqual([]);
    expect(integrity.danglingRelationshipIds).toEqual([]);
    expect(integrity.duplicateShapeIds).toEqual([]);
    expect(integrity.valid).toBe(true);
    expect(integrity.slideCount).toBe(3);
    expect(integrity.slideTree).toBeDefined();
    expect(integrity.slideTree?.pages).toHaveLength(3);
    expect(integrity.slideTree?.pages[0]?.elements.length).toBeGreaterThan(0);
    expect(integrity.slideTree?.pages[1]?.elements.some((e) => e.kind === 'IMAGE')).toBe(true);
    expect(integrity.slideTree?.pages[2]?.isHidden).toBe(true);

    const snapshot = parsePptxToSnapshot(pptxBytes);
    expect(snapshot.presentation.slides).toHaveLength(3);
    expect(snapshot.presentation.slides[0]?.hasNotes).toBe(true);
    expect(snapshot.presentation.slides[0]?.notesText).toContain('Opening speaker notes');
    expect(snapshot.presentation.slides[1]?.notesText).toContain('Q1/Q2 revenue');
    expect(snapshot.presentation.slides[2]?.isHidden).toBe(true);

    // Verify theme color override and embedded chart/xlsx parts
    const pkg = OpcPackage.fromPptxBytes(pptxBytes);
    expect(pkg.hasPart('ppt/charts/chart1.xml')).toBe(true);
    expect(pkg.hasPart('ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx')).toBe(true);
    expect(pkg.hasPart('ppt/notesSlides/notesSlide1.xml')).toBe(true);
    expect(pkg.hasPart('ppt/notesSlides/notesSlide2.xml')).toBe(true);
    const themeXml = new TextDecoder().decode(pkg.getRawBytes('ppt/theme/theme1.xml'));
    expect(themeXml).toContain('val="D97757"');
    expect(themeXml).toContain('val="2563EB"');
  });

  it('handles feGaussianBlur+feOffset shadows, polygon/polyline/ellipse, rotated text, formula hooks, and pre-compiled media deduplication', () => {
    const formulaHookSpy = vi.fn((payload, boundsPx, fallbackText, alloc) => {
      const id = alloc.nextShapeId();
      return {
        shapeXmlFragments: [
          `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Formula ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${Math.round(boundsPx.x * 9525)}" y="${Math.round(boundsPx.y * 9525)}"/><a:ext cx="${Math.round(boundsPx.width * 9525)}" cy="${Math.round(boundsPx.height * 9525)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${String(payload.latex ?? fallbackText)}</a:t></a:r></a:p></p:txBody></p:sp>`,
        ],
        slideRels: [],
        packageParts: [],
      };
    });

    const svgA = `
      <svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720">
        <defs>
          <filter id="blurOff">
            <feGaussianBlur stdDeviation="3"/>
            <feOffset dx="2" dy="4"/>
            <feComponentTransfer><feFuncA type="linear" slope="0.5"/></feComponentTransfer>
          </filter>
        </defs>
        <ellipse id="ell" cx="200" cy="200" rx="80" ry="40" fill="#0EA5E9" filter="url(#blurOff)"/>
        <polygon id="tri" points="350,120 430,240 270,240" fill="#10B981" stroke="#065F46" stroke-width="2"/>
        <polyline id="zig" points="500,120 550,180 600,120 650,180" fill="none" stroke="#F59E0B" stroke-width="3"/>
        <text id="rot-txt" x="800" y="200" font-size="22" fill="#0F172A" transform="rotate(-15 800 200)">Rotated Label</text>
        <image id="img-a" x="900" y="40" width="80" height="80" href="${PNG_DATA_URI}"/>
        <g id="eq-grp" data-pptx-bounds="100 400 400 80" data-pptx-replace-with="formula">
          <metadata type="application/json">{"latex":"\\int_0^1 x^2 dx"}</metadata>
          <text x="120" y="450" font-size="20">integral</text>
        </g>
      </svg>
    `;

    const svgB = `
      <svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720">
        <image id="img-b" x="100" y="100" width="120" height="120" href="${PNG_4X2_DATA_URI}"/>
      </svg>
    `;

    // Compile independently so both allocate ppt/media/image1.png with different bytes
    const compiledA = compileSingleSlideSvg(svgA, { hooks: { compileFormula: formulaHookSpy } });
    const compiledB = compileSingleSlideSvg(svgB);

    expect(compiledA.slideXml).toContain('<a:outerShdw blurRad="57150"'); // 2 * 3 * 9525
    expect(compiledA.slideXml).toContain('<a:alpha val="37500"/>'); // 0.5 * 0.75 * 100000
    expect(compiledA.slideXml).toContain('name="tri"');
    expect(compiledA.slideXml).toContain('name="zig"');
    expect(compiledA.slideXml).toContain('rot="20700000"'); // -15 deg == 345 deg * 60000
    expect(formulaHookSpy).toHaveBeenCalledTimes(1);

    const pptxBytes = packageCompiledSlidesToPptx([compiledA, compiledB]);
    const integrity = verifyPptxBytesIntegrity(pptxBytes);
    expect(integrity.valid).toBe(true);
    expect(integrity.malformedXmlParts).toEqual([]);
    expect(integrity.danglingRelationshipIds).toEqual([]);
    expect(integrity.duplicateShapeIds).toEqual([]);
    expect(integrity.slideCount).toBe(2);

    const pkg = OpcPackage.fromPptxBytes(pptxBytes);
    expect(pkg.hasPart('ppt/media/image1.png')).toBe(true);
    expect(pkg.hasPart('ppt/media/image2.png')).toBe(true);
  });
});
