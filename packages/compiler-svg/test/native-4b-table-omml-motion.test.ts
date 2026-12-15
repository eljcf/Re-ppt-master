import { DOMParser, type Document } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import type { NativeIdAllocator } from '../src/native/types.js';
import { compileSemanticTableToDrawingMl } from '../src/native/tables/semantic-table.js';
import {
  compileFormulaObjectToDrawingMl,
  compileLatexToInlineOmml,
  compileLatexToOmml,
} from '../src/native/formula/latex-to-omml.js';
import {
  buildSlideTimingXml,
  listAnimationPresets,
  resolveAnimationPreset,
} from '../src/native/motion/animations.js';
import {
  buildSlideTransitionXml,
  listSupportedTransitions,
  resolveTransitionEffect,
} from '../src/native/motion/transitions.js';

const PML_NS = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const DML_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

function createMockAllocator(startShapeId = 10): NativeIdAllocator {
  let shapeId = startShapeId;
  let relIdx = 1;
  let chartIdx = 1;
  let chartExIdx = 1;
  let wbIdx = 1;
  let mediaIdx = 1;
  return {
    nextShapeId: () => shapeId++,
    nextRelId: () => `rId${relIdx++}`,
    nextChartIndex: () => chartIdx++,
    nextChartExIndex: () => chartExIdx++,
    nextWorkbookIndex: () => wbIdx++,
    nextMediaIndex: () => mediaIdx++,
  };
}

function parseStrictXml(xml: string): Document {
  const errors: string[] = [];
  const parser = new DOMParser({
    onError: (level, message) => {
      errors.push(`${level}: ${message}`);
    },
  });
  const doc = parser.parseFromString(xml, 'application/xml');
  if (errors.length > 0) {
    throw new Error(`XML parse errors:\n${errors.join('\n')}\nXML:\n${xml}`);
  }
  return doc;
}

function parseSlideFragment(fragmentXml: string): Document {
  const wrapped = `<p:sld xmlns:a="${DML_NS}" xmlns:r="${REL_NS}" xmlns:p="${PML_NS}">${fragmentXml}</p:sld>`;
  return parseStrictXml(wrapped);
}

describe('Phase 4 Slice 4B: Native Semantic Table Compiler', () => {
  it('compiles ppt-master.semantic-table.v2 with merged cells, rich runs, and per-edge borders to valid DrawingML', () => {
    const allocator = createMockAllocator(20);
    const payload = {
      schema: 'ppt-master.semantic-table.v2',
      name: 'quarterly_metrics',
      x: 64,
      y: 160,
      width: 1152,
      height: 360,
      column_widths: [3, 2, 2, 2],
      row_heights: [56, 60, 60, 60],
      style: {
        font_family: 'Arial',
        font_size: 16,
        header_font_size: 18,
        header_fill: '#D97757',
        header_text: '#FFFFFF',
        body_fill: '#FFFFFF',
        body_text: '#111827',
        band_fill: '#F8FAFC',
        border_color: '#E2E8F0',
        border_width: 1,
        padding: { left: 12, right: 12, top: 6, bottom: 6 },
        valign: 'middle',
      },
      columns: [
        { text: '维度 / Metric', align: 'left', bold: true },
        { text: 'Q1-Q2 汇总', align: 'center', bold: true, col_span: 2 },
        { merge_continuation: true },
        { text: 'Q3 Target', align: 'right', bold: true },
      ],
      rows: [
        [
          { text: 'Core Engine', row_span: 2, valign: 'top', fill: '#FEF3C7', bold: true },
          { text: '420 ms', align: 'r' },
          { text: '185 ms', align: 'r' },
          {
            runs: [
              { text: '110 ms ', bold: true, color: '#0D9488' },
              { text: '(-74%)', italic: true, color: '#64748B' },
            ],
            align: 'right',
          },
        ],
        [
          { merge_continuation: true },
          { text: '100%', align: 'r' },
          { text: '52%', align: 'r' },
          {
            text: '38%',
            align: 'r',
            bold: true,
            borders: {
              top: { style: 'dashed', color: '#D97757', width: 2 },
              bottom: { style: 'none' },
            },
          },
        ],
        [
          { text: '2D Merged Block', colSpan: 2, rowSpan: 1, align: 'center', italic: true },
          '',
          { text: 'Native OOXML', align: 'center' },
          { text: 'Pass', align: 'right', color: '#059669' },
        ],
      ],
    };

    const result = compileSemanticTableToDrawingMl(
      payload,
      { x: 64, y: 160, width: 1152, height: 360 },
      allocator,
    );

    expect(result.shapeXmlFragments).toHaveLength(1);
    expect(result.slideRels).toHaveLength(0);
    expect(result.packageParts).toHaveLength(0);

    const xml = result.shapeXmlFragments[0]!;
    const doc = parseSlideFragment(xml);

    // Verify <p:graphicFrame> -> <a:tbl> structure
    expect(xml).toContain('<p:graphicFrame>');
    expect(xml).toContain('uri="http://schemas.openxmlformats.org/drawingml/2006/table"');
    expect(xml).toContain('<a:tblPr firstRow="1" bandRow="1">');
    expect(xml).toContain('name="quarterly_metrics"');
    expect(xml).toContain('id="20"');

    // Verify grid columns sum exactly to extCx
    const gridCols = Array.from(doc.getElementsByTagName('a:gridCol'));
    expect(gridCols).toHaveLength(4);
    const totalW = gridCols.reduce((acc, el) => acc + Number(el.getAttribute('w')), 0);
    expect(totalW).toBe(1152 * 9525);
    expect(Number(gridCols[0]!.getAttribute('w'))).toBeGreaterThan(
      Number(gridCols[1]!.getAttribute('w')),
    );

    // Verify rows sum exactly to extCy
    const trs = Array.from(doc.getElementsByTagName('a:tr'));
    expect(trs).toHaveLength(4);
    const totalH = trs.reduce((acc, el) => acc + Number(el.getAttribute('h')), 0);
    expect(totalH).toBe(360 * 9525);

    // Verify horizontal merge on row 0: (0,1) has gridSpan="2", (0,2) has hMerge="1"
    const row0Cells = Array.from(trs[0]!.getElementsByTagName('a:tc'));
    expect(row0Cells).toHaveLength(4);
    expect(row0Cells[1]!.getAttribute('gridSpan')).toBe('2');
    expect(row0Cells[2]!.getAttribute('hMerge')).toBe('1');

    // Verify vertical merge on col 0 rows 1..2: (1,0) has rowSpan="2", (2,0) has vMerge="1"
    const row1Cells = Array.from(trs[1]!.getElementsByTagName('a:tc'));
    const row2Cells = Array.from(trs[2]!.getElementsByTagName('a:tc'));
    expect(row1Cells[0]!.getAttribute('rowSpan')).toBe('2');
    expect(row2Cells[0]!.getAttribute('vMerge')).toBe('1');
    expect(row1Cells[0]!.getElementsByTagName('a:tcPr')[0]!.getAttribute('anchor')).toBe('t');

    // Verify rich runs, CJK lang, and custom dashed/none border overrides
    expect(xml).toContain('lang="zh-CN"');
    expect(xml).toContain('<a:t xml:space="preserve">110 ms </a:t>');
    expect(xml).toContain('i="1"');
    expect(xml).toContain('val="0D9488"');
    expect(xml).toContain('<a:prstDash val="dash"/>');
    expect(xml).toContain('<a:lnB><a:noFill/></a:lnB>');
  });

  it('handles 2D merged regions (rowSpan + colSpan) and sparse HTML-style rows cleanly', () => {
    const allocator = createMockAllocator(5);
    const payload = {
      schema: 'ppt-master.semantic-table.v2',
      columns: [
        { text: 'Corner 2x2', rowSpan: 2, colSpan: 2 },
        { text: 'Col 3' },
      ],
      rows: [
        [{ text: 'Row 2 Col 3' }],
        [{ text: 'A' }, { text: 'B' }, { text: 'C' }],
      ],
    };

    const result = compileSemanticTableToDrawingMl(
      payload,
      { x: 0, y: 0, width: 600, height: 180 },
      allocator,
    );
    const doc = parseSlideFragment(result.shapeXmlFragments[0]!);
    const trs = Array.from(doc.getElementsByTagName('a:tr'));
    expect(trs).toHaveLength(3);

    const r0 = Array.from(trs[0]!.getElementsByTagName('a:tc'));
    const r1 = Array.from(trs[1]!.getElementsByTagName('a:tc'));
    expect(r0).toHaveLength(3);
    expect(r1).toHaveLength(3);

    // (0,0) head: rowSpan="2" gridSpan="2"
    expect(r0[0]!.getAttribute('rowSpan')).toBe('2');
    expect(r0[0]!.getAttribute('gridSpan')).toBe('2');
    // (0,1) top-right of merge: rowSpan="2" hMerge="1"
    expect(r0[1]!.getAttribute('rowSpan')).toBe('2');
    expect(r0[1]!.getAttribute('hMerge')).toBe('1');
    // (1,0) bottom-left of merge: gridSpan="2" vMerge="1"
    expect(r1[0]!.getAttribute('gridSpan')).toBe('2');
    expect(r1[0]!.getAttribute('vMerge')).toBe('1');
    // (1,1) interior of merge: hMerge="1" vMerge="1"
    expect(r1[1]!.getAttribute('hMerge')).toBe('1');
    expect(r1[1]!.getAttribute('vMerge')).toBe('1');
    // (1,2) non-merged cell preserved properly
    expect(r1[2]!.textContent).toBe('Row 2 Col 3');
  });
});

describe('Phase 4 Slice 4B: Pure TS LaTeX & mhchem -> OMML Formula Compiler', () => {
  it('compiles Transformer Attention formula with softmax, delimiters, fraction, transpose, and sqrt', () => {
    const latex = String.raw`\text{Attention}(Q, K, V) = \softmax\left(\frac{Q K^\top}{\sqrt{d_k}}\right) V`;
    const omml = compileLatexToOmml(latex, { fontSizePt: 22, colorHex: '#0F172A' });
    const doc = parseStrictXml(omml);

    expect(doc.documentElement?.nodeName).toBe('m:oMathPara');
    expect(omml).toContain('<m:oMath>');
    expect(omml).toContain('<m:rPr><m:nor m:val="on"/></m:rPr>');
    expect(omml).toContain('<m:t>softmax</m:t>');
    expect(omml).toContain('<m:d>');
    expect(omml).toContain('<m:f>');
    expect(omml).toContain('<m:sSup>');
    expect(omml).toContain('\u22A4'); // \top
    expect(omml).toContain('<m:rad>');
    expect(omml).toContain('<m:degHide m:val="on"/>');
    expect(omml).toContain('<m:sSub>');
    expect(omml).toContain('<m:ctrlPr>');
    expect(omml).toContain('val="0F172A"');
    expect(omml).toContain('sz="2200"');
  });

  it('compiles summation, integral, limits, Greek letters, accents, bars, fonts, and colors', () => {
    const sumIntegral = String.raw`\sum_{i=1}^{n} \int_{0}^{\infty} \alpha_i e^{-\lambda x_i} \, dx`;
    const omml1 = compileLatexToOmml(sumIntegral);
    const doc1 = parseStrictXml(omml1);
    const narys = Array.from(doc1.getElementsByTagName('m:nary'));
    expect(narys).toHaveLength(2);
    expect(omml1).toContain('m:val="\u2211"'); // sum
    expect(omml1).toContain('m:val="\u222B"'); // integral
    expect(omml1).toContain('m:val="undOvr"');
    expect(omml1).toContain('m:val="subSup"');
    expect(omml1).toContain('\u221E'); // infinity
    expect(omml1).toContain('\u03B1'); // alpha
    expect(omml1).toContain('\u03BB'); // lambda

    const limitFormula = String.raw`\lim_{x \to 0} \frac{\sin x}{x} = 1`;
    const omml2 = compileLatexToOmml(limitFormula);
    parseStrictXml(omml2);
    expect(omml2).toContain('<m:limLow>');
    expect(omml2).toContain('<m:t>lim</m:t>');
    expect(omml2).toContain('<m:t>sin</m:t>');
    expect(omml2).toContain('\u2192');

    const styledFormula = String.raw`\sqrt[3]{\hat{x} + \bar{y} + \vec{v} + \overline{AB} + \underline{z}} + \binom{n}{k} + \mathbb{R} + \mathcal{L} + \color{#DC2626}{\mathbf{W}}`;
    const omml3 = compileLatexToOmml(styledFormula);
    parseStrictXml(omml3);
    expect(omml3).toContain('<m:degHide m:val="off"/>');
    expect(omml3).toContain('<m:acc>');
    expect(omml3).toContain('<m:barPr><m:pos m:val="top"/>');
    expect(omml3).toContain('<m:barPr><m:pos m:val="bot"/>');
    expect(omml3).toContain('<m:type m:val="noBar"/>');
    expect(omml3).toContain('<m:scr m:val="double-struck"/>');
    expect(omml3).toContain('<m:scr m:val="script"/>');
    expect(omml3).toContain('<m:sty m:val="b"/>');
    expect(omml3).toContain('val="DC2626"');
  });

  it('compiles matrices, piecewise cases, and aligned equation arrays cleanly', () => {
    const matrixLatex = String.raw`A = \begin{pmatrix} a_{11} & a_{12} \\ a_{21} & a_{22} \end{pmatrix} + \begin{bmatrix} 1 & 0 \\ 0 & 1 \end{bmatrix}`;
    const ommlMat = compileLatexToOmml(matrixLatex);
    const docMat = parseStrictXml(ommlMat);
    expect(docMat.getElementsByTagName('m:m').length).toBe(2);
    expect(docMat.getElementsByTagName('m:mr').length).toBe(4);
    expect(ommlMat).toContain('<m:begChr m:val="("/>');
    expect(ommlMat).toContain('<m:begChr m:val="["/>');

    const casesLatex = String.raw`f(x) = \begin{cases} x^2 & x \ge 0 \\ -x & x < 0 \end{cases}`;
    const ommlCases = compileLatexToOmml(casesLatex);
    parseStrictXml(ommlCases);
    expect(ommlCases).toContain('<m:eqArr>');
    expect(ommlCases).toContain('&lt;');
    expect(ommlCases).toContain('\u2265');

    const alignLatex = String.raw`\begin{align*} E &= mc^2 \\ F &= ma \end{align*}`;
    const ommlAlign = compileLatexToOmml(alignLatex);
    const docAlign = parseStrictXml(ommlAlign);
    expect(docAlign.getElementsByTagName('m:eqArr').length).toBe(1);
  });

  it('compiles mhchem chemical equations including subscripts, charges, and equilibrium arrows', () => {
    const chem1 = compileLatexToOmml(String.raw`\ce{2H2 + O2 -> 2H2O}`);
    const doc1 = parseStrictXml(chem1);
    expect(doc1.getElementsByTagName('m:sSub').length).toBe(3);
    expect(chem1).toContain('\u2192');
    expect(chem1).toContain('<m:nor m:val="on"/>');

    const chem2 = compileLatexToOmml(String.raw`\ce{SO4^2- + Ba^2+ <=> BaSO4}`);
    const doc2 = parseStrictXml(chem2);
    expect(doc2.getElementsByTagName('m:sSubSup').length).toBe(1);
    expect(doc2.getElementsByTagName('m:sSup').length).toBe(1);
    expect(chem2).toContain('\u21CC'); // equilibrium arrow

    const inlineOmml = compileLatexToInlineOmml(String.raw`E = mc^2`, {
      fontSizeHpt: 1800,
      colorHex: '#1E293B',
    });
    const inlineDoc = parseStrictXml(inlineOmml);
    expect(inlineDoc.documentElement?.nodeName).toBe('m:oMath');
    expect(inlineOmml).not.toContain('m:oMathPara');
  });

  it('wraps block formula in ECMA-376/MCE mc:AlternateContent + a14:m envelope', () => {
    const allocator = createMockAllocator(50);
    const compiled = compileFormulaObjectToDrawingMl(
      {
        name: 'attention_eq',
        latex: String.raw`\text{Attention}(Q,K,V) = \softmax\left(\frac{QK^\top}{\sqrt{d_k}}\right)V`,
        font_size: 28,
        color: '#111827',
        align: 'center',
      },
      { x: 100, y: 200, width: 800, height: 120 },
      'Attention(Q,K,V) = softmax(QK^T / sqrt(d_k))V',
      allocator,
    );

    expect(compiled.shapeXmlFragments).toHaveLength(1);
    const xml = compiled.shapeXmlFragments[0]!;
    const doc = parseSlideFragment(xml);

    expect(xml).toContain('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">');
    expect(xml).toContain('Requires="a14"');
    expect(xml).toContain('<a14:m><m:oMathPara');
    expect(xml).toContain('<mc:Fallback>');
    expect(doc.getElementsByTagName('a14:m').length).toBe(1);
    expect(doc.getElementsByTagName('p:sp').length).toBe(2);
    expect(compiled.extraSlideNamespaces?.a14).toBe(
      'http://schemas.microsoft.com/office/drawing/2010/main',
    );
  });
});

describe('Phase 4 Slice 4B: 203-Preset Animation Timing XML Generator', () => {
  it('loads and verifies all 203 PowerPoint-native animation presets across 4 categories', () => {
    const all = listAnimationPresets();
    expect(all).toHaveLength(203);
    expect(listAnimationPresets('entrance')).toHaveLength(53);
    expect(listAnimationPresets('emphasis')).toHaveLength(33);
    expect(listAnimationPresets('path')).toHaveLength(64);
    expect(listAnimationPresets('exit')).toHaveLength(53);

    expect(resolveAnimationPreset('fade')?.key).toBe('entrance_fade');
    expect(resolveAnimationPreset('fly_left')).toMatchObject({
      key: 'entrance_fly',
      defaultOptions: { direction: 'left' },
    });
    expect(resolveAnimationPreset('emphasis-shimmer')?.key).toBe('emphasis_shimmer');
    expect(resolveAnimationPreset('pulse')?.key).toBe('emphasis_flash_bulb');
    expect(resolveAnimationPreset('path_circle')?.key).toBe('path_circle');
    expect(resolveAnimationPreset('exit_fade')?.key).toBe('exit_fade');
    expect(resolveAnimationPreset('unknown_nonexistent_effect')).toBeNull();
  });

  it('generates valid well-formed <p:timing> XML with unique cTn IDs and target spid for all 203 presets', () => {
    const all = listAnimationPresets();
    const targetMap = new Map<string, number>([['hero_card', 42]]);

    for (const preset of all) {
      const timingXml = buildSlideTimingXml(
        [
          {
            elementId: 'hero_card',
            preset: preset.key,
            trigger: 'on-click',
            durationSec: 0.6,
            delaySec: 0.1,
          },
        ],
        targetMap,
      );
      expect(timingXml).not.toBeNull();
      const xml = timingXml!;
      expect(xml).not.toContain('ns0:');
      expect(xml).toContain('spid="42"');

      const doc = parseSlideFragment(xml);
      const ctns = Array.from(doc.getElementsByTagName('p:cTn'));
      const ids = ctns.map((el) => el.getAttribute('id'));
      expect(ids.every((id) => id !== null && /^\d+$/.test(id))).toBe(true);
      expect(new Set(ids).size).toBe(ids.length);

      const spTgts = Array.from(doc.getElementsByTagName('p:spTgt'));
      expect(spTgts.length).toBeGreaterThanOrEqual(1);
      expect(spTgts.every((el) => el.getAttribute('spid') === '42')).toBe(true);
    }
  });

  it('builds multi-step mixed triggers (on-click, with-previous, after-previous) and multi-spid element maps', () => {
    const targets = {
      title_box: 11,
      kpi_group: [12, 13],
      chart_box: 14,
    };
    const timingXml = buildSlideTimingXml(
      [
        { elementId: 'title_box', preset: 'fade', trigger: 'after-previous', durationSec: 0.4 },
        { elementId: 'kpi_group', preset: 'fly_left', trigger: 'on-click', durationSec: 0.5, delaySec: 0.2 },
        { elementId: 'chart_box', preset: 'entrance_wipe', trigger: 'with-previous', durationSec: 0.8 },
      ],
      targets,
    );

    expect(timingXml).not.toBeNull();
    const xml = timingXml!;
    const doc = parseSlideFragment(xml);

    expect(xml).toContain('nodeType="tmRoot"');
    expect(xml).toContain('nodeType="mainSeq"');
    expect(xml).toContain('nodeType="afterEffect"');
    expect(xml).toContain('nodeType="clickEffect"');
    expect(xml).toContain('nodeType="withEffect"');
    expect(xml).toContain('spid="11"');
    expect(xml).toContain('spid="12"');
    expect(xml).toContain('spid="13"');
    expect(xml).toContain('spid="14"');
    // fly_left alias resolves to direction="left" -> presetSubtype="8"
    expect(xml).toContain('presetSubtype="8"');

    // Verify all cTn IDs remain strictly unique
    const ids = Array.from(doc.getElementsByTagName('p:cTn')).map((el) => el.getAttribute('id'));
    expect(new Set(ids).size).toBe(ids.length);

    // Unmatched elements return null
    expect(buildSlideTimingXml([{ elementId: 'missing', preset: 'fade' }], targets)).toBeNull();
    expect(buildSlideTimingXml([], targets)).toBeNull();
  });
});

describe('Phase 4 Slice 4B: 48-Effect Slide Transition XML Generator', () => {
  it('lists all 48 native PowerPoint transitions across subtle, exciting, and dynamic_content', () => {
    const all = listSupportedTransitions();
    expect(all).toHaveLength(48);
    expect(listSupportedTransitions('subtle')).toHaveLength(12);
    expect(listSupportedTransitions('exciting')).toHaveLength(29);
    expect(listSupportedTransitions('dynamic_content')).toHaveLength(7);
  });

  it('generates valid well-formed XML for every one of the 48 transitions and all documented aliases', () => {
    const all = listSupportedTransitions();
    for (const def of all) {
      const xml = buildSlideTransitionXml({ effect: def.key, durationSec: 0.75 });
      expect(xml).not.toBeNull();
      const doc = parseSlideFragment(xml!);
      expect(doc.getElementsByTagName('p:transition').length).toBeGreaterThanOrEqual(1);
      expect(xml!).toContain('p14:dur="750"');
    }

    // Verify every alias mentioned in contract resolves and emits valid XML
    const aliases = [
      'morph',
      'fade',
      'push',
      'wipe',
      'split',
      'reveal',
      'randomBar',
      'shape',
      'uncover',
      'cover',
      'flash',
      'dissolve',
      'checker',
      'blinds',
      'clock',
      'ripple',
      'honeycomb',
      'glitter',
      'vortex',
      'shred',
      'switch',
      'flip',
      'gallery',
      'cube',
      'doors',
      'box',
      'comb',
      'zoom',
      'cut',
      'pull',
      'strips',
      'wheel',
      'wedge',
      'circle',
      'diamond',
      'plus',
      'newsflash',
      'random',
      'pan',
      'ferris',
      'conveyor',
      'rotate',
      'window',
      'orbit',
      'flythrough',
      'curtains',
      'wind',
      'prestige',
      'fracture',
      'crush',
      'peelOff',
      'pageCurlDouble',
      'airplane',
      'origami',
      'fallOver',
      'drape',
      'prism',
    ];
    for (const alias of aliases) {
      expect(resolveTransitionEffect(alias)).not.toBeNull();
      const xml = buildSlideTransitionXml({ effect: alias, durationSec: 0.6 });
      expect(xml).not.toBeNull();
      parseSlideFragment(xml!);
    }
  });

  it('emits exact MCE AlternateContent for morph (p159), curtains/pageCurlDouble (p15), ripple (p14), and direct p:transition for fade', () => {
    const morphXml = buildSlideTransitionXml({
      effect: 'morph',
      durationSec: 1.2,
      advanceAfterSec: 5,
    });
    expect(morphXml).not.toBeNull();
    parseSlideFragment(morphXml!);
    expect(morphXml).toContain('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">');
    expect(morphXml).toContain('xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"');
    expect(morphXml).toContain('p14:dur="1200"');
    expect(morphXml).toContain('advTm="5000"');
    expect(morphXml).toContain('<p159:morph option="byObject"/>');
    expect(morphXml).toContain('<mc:Fallback><p:transition advTm="5000"><p:fade/></p:transition></mc:Fallback>');

    const curlDoubleXml = buildSlideTransitionXml({ effect: 'pageCurlDouble', durationSec: 0.8 });
    expect(curlDoubleXml).not.toBeNull();
    parseSlideFragment(curlDoubleXml!);
    expect(curlDoubleXml).toContain('Requires="p15"');
    expect(curlDoubleXml).toContain('<p15:prstTrans prst="pageCurlDouble" invX="1"/>');

    const rippleXml = buildSlideTransitionXml({ effect: 'ripple', durationSec: 0.9 });
    expect(rippleXml).not.toBeNull();
    parseSlideFragment(rippleXml!);
    expect(rippleXml).toContain('Requires="p14"');
    expect(rippleXml).toContain('<p14:ripple/>');

    const fadeXml = buildSlideTransitionXml({ effect: 'fade', durationSec: 0.4, advanceOnClick: true });
    expect(fadeXml).not.toBeNull();
    parseSlideFragment(fadeXml!);
    expect(fadeXml).toContain('<p:transition p14:dur="400" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" advClick="1"><p:fade/></p:transition>');

    expect(buildSlideTransitionXml({ effect: 'none' })).toBeNull();
    expect(buildSlideTransitionXml(null)).toBeNull();
    expect(buildSlideTransitionXml({ effect: 'none', advanceAfterSec: 3 })).toBe(
      '<p:transition advTm="3000"/>',
    );
  });
});
