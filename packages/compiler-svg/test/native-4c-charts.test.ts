import { DOMParser, type Document } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import {
  buildBlankSlideXml,
  createBlankPptxBytes,
  OpcPackage,
  readWorksheetFromXlsxBytes,
  updateNativeChartDataInPackage,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { renderNativeChartGroupSvg } from '../src/synthesizer.js';
import type { CompiledNativeObjectResult, NativeIdAllocator } from '../src/native/types.js';
import {
  compileNativeChartToDrawingMl,
  CT_CHART,
  CT_CHART_COLOR_STYLE,
  CT_CHART_STYLE,
  CT_CHARTEX,
  CT_XLSX,
  normalizeNativeChartType,
  NS_A,
  NS_P,
  NS_R,
  REL_TYPE_CHART,
  REL_TYPE_CHART_COLOR_STYLE,
  REL_TYPE_CHART_STYLE,
  REL_TYPE_CHARTEX,
  REL_TYPE_PACKAGE,
  SUPPORTED_NATIVE_CHART_TYPES,
} from '../src/native/charts/chart-compiler.js';

const REL_TYPE_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
const REL_TYPE_SLIDE_LAYOUT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
const CT_SLIDE =
  'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';

const utf8Decoder = new TextDecoder('utf-8');

function createTestAllocator(startRel = 2): NativeIdAllocator {
  let shapeId = 10;
  let relId = startRel;
  let chartIdx = 0;
  let chartExIdx = 0;
  let workbookIdx = 0;
  let mediaIdx = 0;
  return {
    nextShapeId: () => {
      shapeId += 1;
      return shapeId;
    },
    nextRelId: () => {
      const id = `rId${relId}`;
      relId += 1;
      return id;
    },
    nextChartIndex: () => {
      chartIdx += 1;
      return chartIdx;
    },
    nextChartExIndex: () => {
      chartExIdx += 1;
      return chartExIdx;
    },
    nextWorkbookIndex: () => {
      workbookIdx += 1;
      return workbookIdx;
    },
    nextMediaIndex: () => {
      mediaIdx += 1;
      return mediaIdx;
    },
  };
}

function assertWellFormedXml(xmlText: string, label: string): Document {
  const errors: string[] = [];
  const parser = new DOMParser({
    onError: (level, msg) => {
      if (level === 'error' || level === 'fatalError') {
        errors.push(`${label} [${level}]: ${String(msg)}`);
      }
    },
  });
  const doc = parser.parseFromString(xmlText, 'application/xml');
  expect(errors, `XML parse errors for ${label}`).toEqual([]);
  expect(doc.documentElement, `Missing root element for ${label}`).toBeTruthy();
  return doc;
}

function assertWellFormedSlideFragment(fragmentXml: string, label: string): void {
  const wrapped =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<p:spTree xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">${fragmentXml}</p:spTree>`;
  assertWellFormedXml(wrapped, label);
}

function addBlankSlideToPackage(pkg: OpcPackage): { slideUri: string; slideIndex: number } {
  const slideUri = pkg.allocatePartNumberedUri('ppt/slides', 'slide', 'xml');
  pkg.setXmlPart(slideUri, buildBlankSlideXml());
  pkg.ensureContentTypeOverride(slideUri, CT_SLIDE);
  pkg.rels.addRelationship(slideUri, REL_TYPE_SLIDE_LAYOUT, 'ppt/slideLayouts/slideLayout1.xml', {
    preferredId: 'rId1',
  });

  const presDoc = pkg.getMutableXmlDom('ppt/presentation.xml');
  const root = presDoc.documentElement!;
  let sldIdLst = root.getElementsByTagName('p:sldIdLst')[0];
  if (!sldIdLst) {
    sldIdLst = presDoc.createElementNS(NS_P, 'p:sldIdLst');
    const sldSz = root.getElementsByTagName('p:sldSz')[0];
    if (sldSz) {
      root.insertBefore(sldIdLst, sldSz);
    } else {
      root.appendChild(sldIdLst);
    }
  }
  const presRelId = pkg.rels.addRelationship('ppt/presentation.xml', REL_TYPE_SLIDE, slideUri);
  const sldIdNum = pkg.allocateSlideNumericId();
  const sldIdEl = presDoc.createElementNS(NS_P, 'p:sldId');
  sldIdEl.setAttribute('id', String(sldIdNum));
  sldIdEl.setAttributeNS(NS_R, 'r:id', presRelId);
  sldIdLst.appendChild(sldIdEl);

  const slideCount = sldIdLst.getElementsByTagName('p:sldId').length;
  return { slideUri, slideIndex: slideCount - 1 };
}

function attachCompiledChartToSlide(
  pkg: OpcPackage,
  slideUri: string,
  compiled: CompiledNativeObjectResult,
): void {
  const slideDoc = pkg.getMutableXmlDom(slideUri);
  const sldRoot = slideDoc.documentElement!;

  if (compiled.extraSlideNamespaces) {
    for (const [prefix, uri] of Object.entries(compiled.extraSlideNamespaces)) {
      const attrName = `xmlns:${prefix}`;
      if (!sldRoot.hasAttribute(attrName)) {
        sldRoot.setAttributeNS('http://www.w3.org/2000/xmlns/', attrName, uri);
      }
    }
  }

  const spTree = sldRoot.getElementsByTagName('p:spTree')[0]!;
  const nsDecls = [
    `xmlns:p="${NS_P}"`,
    `xmlns:a="${NS_A}"`,
    `xmlns:r="${NS_R}"`,
    ...Object.entries(compiled.extraSlideNamespaces ?? {}).map(
      ([prefix, uri]) => `xmlns:${prefix}="${uri}"`,
    ),
  ].join(' ');

  for (const fragment of compiled.shapeXmlFragments) {
    const parser = new DOMParser();
    const wrapperDoc = parser.parseFromString(`<root ${nsDecls}>${fragment}</root>`, 'application/xml');
    const firstChild = wrapperDoc.documentElement?.firstChild;
    if (firstChild) {
      const imported = slideDoc.importNode(firstChild, true);
      spTree.appendChild(imported);
    }
  }

  for (const rel of compiled.slideRels) {
    pkg.rels.addRelationship(slideUri, rel.typeUri, rel.targetPartOrExternalUri, {
      preferredId: rel.rId,
      ...(rel.targetMode ? { targetMode: rel.targetMode } : {}),
    });
  }

  for (const part of compiled.packageParts) {
    pkg.setBinaryPart(part.partUri, part.bytes);
    if (part.contentType) {
      pkg.ensureContentTypeOverride(part.partUri, part.contentType);
    }
    if (part.contentTypeExtDefault) {
      pkg.ensureContentTypeDefault(
        part.contentTypeExtDefault.ext,
        part.contentTypeExtDefault.contentType,
      );
    }
    if (part.rels) {
      for (const rel of part.rels) {
        pkg.rels.addRelationship(part.partUri, rel.typeUri, rel.target, {
          preferredId: rel.rId,
          isRawRelativeTarget: true,
          ...(rel.targetMode ? { targetMode: rel.targetMode } : {}),
        });
      }
    }
  }
}

interface ChartTestCase {
  readonly label: string;
  readonly payload: Record<string, unknown>;
  readonly expectedFlavor: 'classic' | 'chartex';
  readonly xmlSnippets: readonly string[];
  readonly forbiddenXmlSnippets?: readonly string[];
  readonly expectedWorkbookFirstCell: string;
  readonly expectedMinWorkbookRows: number;
}

const DEFAULT_BOUNDS = { x: 80, y: 120, width: 560, height: 340 };
const DEFAULT_STYLE = { colors: ['#D97757', '#334155', '#2563EB', '#0D9488'], font_family: 'Arial' };

const ALL_CHART_TEST_CASES: readonly ChartTestCase[] = [
  // 1. column / column_clustered
  {
    label: '01_column_clustered',
    payload: {
      name: 'ChartColClustered',
      type: 'column_clustered',
      title: 'Quarterly Revenue',
      show_legend: true,
      data_labels: true,
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [
        { name: '2025', values: [120, 145, 160, 190] },
        { name: '2026', values: [150, 180, 210, 245] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barChart>',
      '<c:barDir val="col"/>',
      '<c:grouping val="clustered"/>',
      '<c:dLbls>',
      '<c:showVal val="1"/>',
      '<c:legend>',
      '<c:catAx>',
      '<c:valAx>',
      'Sheet1!$A$2:$A$5',
      'Sheet1!$B$2:$B$5',
      'Sheet1!$C$2:$C$5',
      '<a:srgbClr val="D97757"/>',
      '<a:srgbClr val="334155"/>',
      '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 2. column_stacked
  {
    label: '02_column_stacked',
    payload: {
      name: 'ChartColStacked',
      type: 'column_stacked',
      title: 'Stacked Mix',
      data_labels: true,
      categories: ['Q1', 'Q2', 'Q3'],
      series: [
        { name: 'Core', values: [60, 70, 80] },
        { name: 'Cloud', values: [30, 45, 65] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barDir val="col"/>',
      '<c:grouping val="stacked"/>',
      '<c:overlap val="100"/>',
      '<c:dLblPos val="ctr"/>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 3. column_percent_stacked
  {
    label: '03_column_percent_stacked',
    payload: {
      name: 'ChartColPctStacked',
      type: 'column_percent_stacked',
      categories: ['Q1', 'Q2'],
      series: [
        { name: 'Self-Serve', values: [40, 55] },
        { name: 'Enterprise', values: [60, 45] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barDir val="col"/>',
      '<c:grouping val="percentStacked"/>',
      '<c:overlap val="100"/>',
      'formatCode="0%"',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 3,
  },
  // 4. bar / bar_clustered
  {
    label: '04_bar_clustered',
    payload: {
      name: 'ChartBarClustered',
      type: 'bar_clustered',
      categories: ['Alpha', 'Beta', 'Gamma'],
      series: [{ name: 'Score', values: [88, 76, 94] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barDir val="bar"/>',
      '<c:grouping val="clustered"/>',
      '<c:orientation val="maxMin"/>',
      '<c:axPos val="l"/>',
      '<c:axPos val="b"/>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 5. bar_stacked
  {
    label: '05_bar_stacked',
    payload: {
      name: 'ChartBarStacked',
      type: 'bar_stacked',
      categories: ['APAC', 'EMEA'],
      series: [
        { name: 'Direct', values: [45, 38] },
        { name: 'Partner', values: [25, 32] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:barDir val="bar"/>', '<c:grouping val="stacked"/>', '<c:overlap val="100"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 3,
  },
  // 6. bar_percent_stacked
  {
    label: '06_bar_percent_stacked',
    payload: {
      name: 'ChartBarPctStacked',
      type: 'bar_percent_stacked',
      categories: ['Mobile', 'Web'],
      series: [
        { name: 'Organic', values: [70, 50] },
        { name: 'Paid', values: [30, 50] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barDir val="bar"/>',
      '<c:grouping val="percentStacked"/>',
      '<c:overlap val="100"/>',
      'formatCode="0%"',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 3,
  },
  // 7. line
  {
    label: '07_line',
    payload: {
      name: 'ChartLine',
      type: 'line',
      categories: ['Jan', 'Feb', 'Mar', 'Apr'],
      series: [{ name: 'DAU', values: [10, 14, 19, 25] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:lineChart>', '<c:grouping val="standard"/>', '<c:marker><c:symbol val="none"/></c:marker>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 8. line_markers
  {
    label: '08_line_markers',
    payload: {
      name: 'ChartLineMarkers',
      type: 'line_markers',
      categories: ['Jan', 'Feb', 'Mar'],
      series: [{ name: 'Conversion', values: [3.2, 4.1, 4.9] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:lineChart>', '<c:marker><c:symbol val="circle"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 9. area
  {
    label: '09_area',
    payload: {
      name: 'ChartArea',
      type: 'area',
      categories: ['W1', 'W2', 'W3'],
      series: [{ name: 'Throughput', values: [220, 290, 340] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:areaChart>', '<c:grouping val="standard"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 10. area_stacked
  {
    label: '10_area_stacked',
    payload: {
      name: 'ChartAreaStacked',
      type: 'area_stacked',
      categories: ['W1', 'W2', 'W3'],
      series: [
        { name: 'Read', values: [120, 140, 165] },
        { name: 'Write', values: [50, 62, 78] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:areaChart>', '<c:grouping val="stacked"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 11. pie
  {
    label: '11_pie',
    payload: {
      name: 'ChartPie',
      type: 'pie',
      show_legend: true,
      categories: ['North', 'South', 'East', 'West'],
      series: [{ name: 'Share', values: [35, 25, 22, 18] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:pieChart>', '<c:varyColors val="1"/>', '<c:dPt><c:idx val="0"/>', '<c:firstSliceAng val="0"/>'],
    forbiddenXmlSnippets: ['<c:catAx>', '<c:valAx>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 12. doughnut
  {
    label: '12_doughnut',
    payload: {
      name: 'ChartDoughnut',
      type: 'doughnut',
      hole_size: 65,
      categories: ['Done', 'In Progress', 'Todo'],
      series: [{ name: 'Tasks', values: [60, 25, 15] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:doughnutChart>', '<c:holeSize val="65"/>', '<c:dPt><c:idx val="0"/>'],
    forbiddenXmlSnippets: ['<c:catAx>', '<c:valAx>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 13a. pie_of_pie (of_pie)
  {
    label: '13a_pie_of_pie',
    payload: {
      name: 'ChartPieOfPie',
      type: 'pie_of_pie',
      categories: ['Major A', 'Major B', 'Minor 1', 'Minor 2'],
      series: [{ name: 'Breakdown', values: [55, 30, 9, 6] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:ofPieChart>', '<c:ofPieType val="pie"/>', '<c:secondPieSize val="75"/>'],
    forbiddenXmlSnippets: ['<c:catAx>', '<c:valAx>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 13b. bar_of_pie
  {
    label: '13b_bar_of_pie',
    payload: {
      name: 'ChartBarOfPie',
      type: 'bar_of_pie',
      categories: ['Primary', 'Tail 1', 'Tail 2'],
      series: [{ name: 'Split', values: [78, 14, 8] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:ofPieChart>', '<c:ofPieType val="bar"/>', '<c:serLines/>'],
    forbiddenXmlSnippets: ['<c:catAx>', '<c:valAx>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 14. radar
  {
    label: '14_radar',
    payload: {
      name: 'ChartRadar',
      type: 'radar',
      categories: ['Speed', 'Quality', 'Cost', 'UX', 'Scale'],
      series: [
        { name: 'v1', values: [70, 80, 65, 75, 60] },
        { name: 'v2', values: [92, 95, 88, 90, 94] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:radarChart>', '<c:radarStyle val="marker"/>', '<c:catAx>', '<c:valAx>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 6,
  },
  // 15a. combo (explicit plots with primary & secondary axis)
  {
    label: '15a_combo',
    payload: {
      name: 'ChartCombo',
      type: 'combo',
      title: 'Revenue vs Margin',
      show_legend: true,
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      plots: [
        {
          type: 'column',
          axis: 'primary',
          series: [{ name: 'Revenue ($M)', values: [12, 15, 19, 24] }],
        },
        {
          type: 'line',
          axis: 'secondary',
          line_style: 'lineMarker',
          series: [{ name: 'Margin (%)', values: [18, 21, 24, 27] }],
        },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:barChart>',
      '<c:lineChart>',
      '<c:axId val="2068027336"/>',
      '<c:axId val="2113994440"/>',
      '<c:axId val="2080229232"/>',
      '<c:axId val="2098941040"/>',
      '<c:axPos val="l"/>',
      '<c:axPos val="r"/>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 15b. dual_axis (flat series auto-split to primary column + secondary line)
  {
    label: '15b_dual_axis',
    payload: {
      name: 'ChartDualAxis',
      type: 'dual_axis',
      categories: ['2023', '2024', '2025'],
      series: [
        { name: 'Users (K)', values: [50, 120, 260] },
        { name: 'Retention %', values: [72, 79, 86] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: ['<c:barChart>', '<c:lineChart>', '<c:axPos val="l"/>', '<c:axPos val="r"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 4,
  },
  // 16. scatter
  {
    label: '16_scatter',
    payload: {
      name: 'ChartScatter',
      type: 'scatter',
      scatter_style: 'lineMarker',
      series: [
        { name: 'Latency vs QPS', x: [100, 250, 500, 1000], y: [12, 18, 31, 64] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:scatterChart>',
      '<c:scatterStyle val="lineMarker"/>',
      '<c:xVal>',
      '<c:yVal>',
      'Sheet1!$A$2:$A$5',
      'Sheet1!$B$2:$B$5',
      '<c:valAx>',
    ],
    forbiddenXmlSnippets: ['<c:catAx>'],
    expectedWorkbookFirstCell: 'Latency vs QPS X',
    expectedMinWorkbookRows: 5,
  },
  // 17. bubble
  {
    label: '17_bubble',
    payload: {
      name: 'ChartBubble',
      type: 'bubble',
      series: [
        {
          name: 'Segments',
          x: [10, 25, 42],
          y: [30, 55, 48],
          sizes: [12, 28, 45],
        },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'classic',
    xmlSnippets: [
      '<c:bubbleChart>',
      '<c:xVal>',
      '<c:yVal>',
      '<c:bubbleSize>',
      '<c:bubble3D val="0"/>',
      'Sheet1!$C$2:$C$4',
      '<c:valAx>',
    ],
    forbiddenXmlSnippets: ['<c:catAx>'],
    expectedWorkbookFirstCell: 'Segments X',
    expectedMinWorkbookRows: 4,
  },
  // 18. waterfall (ChartEx)
  {
    label: '18_waterfall',
    payload: {
      name: 'ChartWaterfall',
      type: 'waterfall',
      title: 'ARR Bridge',
      categories: ['Start', 'New', 'Expansion', 'Churn', 'End'],
      series: [{ name: 'ARR', values: [100, 45, 22, -15, 152] }],
      subtotals: [0, 4],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="waterfall"',
      '<cx:subtotals><cx:idx val="0"/><cx:idx val="4"/></cx:subtotals>',
      '<cx:externalData r:id="rId1" cx:autoUpdate="0"/>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 6,
  },
  // 19. funnel (ChartEx)
  {
    label: '19_funnel',
    payload: {
      name: 'ChartFunnel',
      type: 'funnel',
      title: 'Sales Funnel',
      categories: ['Visits', 'Signups', 'Qualified', 'Closed'],
      series: [{ name: 'Leads', values: [10000, 2400, 620, 180] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: ['<cx:chartSpace', 'layoutId="funnel"', '<cx:catScaling gapWidth="0.06"/>'],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 20. treemap (ChartEx, multi-level hierarchy)
  {
    label: '20_treemap',
    payload: {
      name: 'ChartTreemap',
      type: 'treemap',
      title: 'Spend Hierarchy',
      levels: [
        ['Cloud', 'Cloud', 'Data', 'Data'],
        ['Compute', 'Storage', 'Warehouse', 'Streaming'],
      ],
      values: [420, 180, 260, 140],
      parent_label_layout: 'banner',
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="treemap"',
      '<cx:numDim type="size">',
      '<cx:parentLabelLayout val="banner"/>',
      'Sheet1!$A$2:$B$5',
      'Sheet1!$C$2:$C$5',
    ],
    expectedWorkbookFirstCell: 'Level 1',
    expectedMinWorkbookRows: 5,
  },
  // 21. sunburst (ChartEx)
  {
    label: '21_sunburst',
    payload: {
      name: 'ChartSunburst',
      type: 'sunburst',
      title: 'Product Taxonomy',
      categories: ['AI', 'Infra', 'Apps', 'Security'],
      series: [{ name: 'Share', values: [40, 28, 20, 12] }],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="sunburst"',
      '<cx:numDim type="size">',
      '<cx:dataLabels pos="ctr">',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 5,
  },
  // 22a. histogram (ChartEx)
  {
    label: '22a_histogram',
    payload: {
      name: 'ChartHistogram',
      type: 'histogram',
      title: 'Latency Distribution',
      values: [11, 14, 15, 19, 21, 22, 24, 29, 34, 41],
      bin_count: 5,
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="clusteredColumn"',
      '<cx:binning intervalClosed="r"><cx:binCount val="5"/></cx:binning>',
      'Sheet1!$B$2:$B$11',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 11,
  },
  // 22b. pareto (ChartEx)
  {
    label: '22b_pareto',
    payload: {
      name: 'ChartPareto',
      type: 'pareto',
      title: 'Defect Causes',
      categories: ['Timeout', 'Auth', 'Schema', 'OOM', 'Other'],
      values: [48, 27, 14, 7, 4],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="clusteredColumn"',
      'layoutId="paretoLine" ownerIdx="0"',
      '<cx:units unit="percentage"/>',
    ],
    expectedWorkbookFirstCell: 'Category',
    expectedMinWorkbookRows: 6,
  },
  // 22c. box_whisker (ChartEx)
  {
    label: '22c_box_whisker',
    payload: {
      name: 'ChartBoxWhisker',
      type: 'box_whisker',
      title: 'Score Spread',
      series: [
        { name: 'Team A', categories: ['Sprint 1', 'Sprint 1', 'Sprint 1', 'Sprint 2', 'Sprint 2', 'Sprint 2'], values: [62, 74, 88, 70, 81, 95] },
        { name: 'Team B', categories: ['Sprint 1', 'Sprint 1', 'Sprint 1', 'Sprint 2', 'Sprint 2', 'Sprint 2'], values: [58, 69, 77, 73, 85, 92] },
      ],
      style: DEFAULT_STYLE,
    },
    expectedFlavor: 'chartex',
    xmlSnippets: [
      '<cx:chartSpace',
      'layoutId="boxWhisker"',
      '<cx:statistics quartileMethod="exclusive"/>',
      '<cx:visibility meanMarker="1" outliers="1"/>',
    ],
    expectedWorkbookFirstCell: 'Team A Category',
    expectedMinWorkbookRows: 7,
  },
];

describe('Phase 4 Slice 4C: Pure TS 22-type Native Chart + ChartEx XML Compiler', () => {
  it('exports SUPPORTED_NATIVE_CHART_TYPES covering all 22 chart families and resolves aliases', () => {
    expect(SUPPORTED_NATIVE_CHART_TYPES.length).toBeGreaterThanOrEqual(22);
    const required = [
      'column',
      'column_clustered',
      'column_stacked',
      'column_percent_stacked',
      'bar',
      'bar_clustered',
      'bar_stacked',
      'bar_percent_stacked',
      'line',
      'line_markers',
      'area',
      'area_stacked',
      'pie',
      'doughnut',
      'of_pie',
      'pie_of_pie',
      'bar_of_pie',
      'radar',
      'combo',
      'dual_axis',
      'scatter',
      'bubble',
      'waterfall',
      'funnel',
      'treemap',
      'sunburst',
      'histogram',
      'pareto',
      'box_whisker',
    ];
    for (const typeName of required) {
      expect(SUPPORTED_NATIVE_CHART_TYPES).toContain(typeName);
    }

    expect(normalizeNativeChartType('COLUMN_STACKED')).toMatchObject({
      baseType: 'column',
      grouping: 'stacked',
    });
    expect(normalizeNativeChartType('column', { grouping: 'percentStacked' })).toMatchObject({
      baseType: 'column',
      grouping: 'percentStacked',
    });
    expect(normalizeNativeChartType('line', { line_style: 'lineMarker' })).toMatchObject({
      baseType: 'line',
      lineStyle: 'lineMarker',
    });
    expect(normalizeNativeChartType('bar_of_pie')).toMatchObject({
      baseType: 'of_pie',
      ofPieType: 'bar',
    });
    expect(normalizeNativeChartType('dual_axis')).toMatchObject({
      baseType: 'combo',
      flavor: 'classic_combo',
    });
    expect(() => normalizeNativeChartType('unknown_3d_chart')).toThrow(/Unsupported native chart type/);
  });

  for (const tc of ALL_CHART_TEST_CASES) {
    it(`compiles ${tc.label} to well-formed XML + readable .xlsx workbook`, () => {
      const allocator = createTestAllocator();
      const result = compileNativeChartToDrawingMl(tc.payload, DEFAULT_BOUNDS, allocator);

      expect(result.shapeXmlFragments).toHaveLength(1);
      expect(result.slideRels).toHaveLength(1);
      assertWellFormedSlideFragment(result.shapeXmlFragments[0]!, `${tc.label}:slideFragment`);

      const chartPart = result.packageParts.find(
        (p) => p.partUri.startsWith('ppt/charts/chart') && p.partUri.endsWith('.xml'),
      );
      const workbookPart = result.packageParts.find((p) => p.partUri.endsWith('.xlsx'));
      expect(chartPart).toBeDefined();
      expect(workbookPart).toBeDefined();

      const chartXml = utf8Decoder.decode(chartPart!.bytes);
      assertWellFormedXml(chartXml, `${tc.label}:${chartPart!.partUri}`);

      for (const snippet of tc.xmlSnippets) {
        expect(chartXml, `${tc.label} missing expected XML snippet: ${snippet}`).toContain(snippet);
      }
      for (const forbidden of tc.forbiddenXmlSnippets ?? []) {
        expect(chartXml, `${tc.label} should not contain: ${forbidden}`).not.toContain(forbidden);
      }

      // Check workbook readability and content type
      expect(workbookPart!.partUri).toMatch(/^ppt\/embeddings\/Microsoft_Excel_Worksheet\d+\.xlsx$/);
      expect(workbookPart!.contentTypeExtDefault).toEqual({ ext: 'xlsx', contentType: CT_XLSX });
      const rows = readWorksheetFromXlsxBytes(workbookPart!.bytes);
      expect(rows.length).toBeGreaterThanOrEqual(tc.expectedMinWorkbookRows);
      expect(rows[0]?.[0]).toBe(tc.expectedWorkbookFirstCell);

      if (tc.expectedFlavor === 'classic') {
        expect(chartPart!.partUri).toMatch(/^ppt\/charts\/chart\d+\.xml$/);
        expect(chartPart!.contentType).toBe(CT_CHART);
        expect(chartPart!.rels).toEqual([
          {
            rId: 'rId1',
            typeUri: REL_TYPE_PACKAGE,
            target: expect.stringMatching(/^\.\.\/embeddings\/Microsoft_Excel_Worksheet\d+\.xlsx$/),
          },
        ]);
        expect(result.slideRels[0]!.typeUri).toBe(REL_TYPE_CHART);
        expect(result.shapeXmlFragments[0]!).toContain('<p:graphicFrame>');
        expect(result.shapeXmlFragments[0]!).toContain('<c:chart ');
      } else {
        expect(chartPart!.partUri).toMatch(/^ppt\/charts\/chartEx\d+\.xml$/);
        expect(chartPart!.contentType).toBe(CT_CHARTEX);
        expect(result.slideRels[0]!.typeUri).toBe(REL_TYPE_CHARTEX);
        expect(result.shapeXmlFragments[0]!).toContain('<mc:AlternateContent');
        expect(result.shapeXmlFragments[0]!).toContain('Requires="cx1"');
        expect(result.shapeXmlFragments[0]!).toContain('<cx:chart ');
        expect(result.shapeXmlFragments[0]!).toContain('<mc:Fallback><p:sp>');

        const stylePart = result.packageParts.find((p) =>
          /^ppt\/charts\/style\d+\.xml$/.test(p.partUri),
        );
        const colorsPart = result.packageParts.find((p) =>
          /^ppt\/charts\/colors\d+\.xml$/.test(p.partUri),
        );
        expect(stylePart?.contentType).toBe(CT_CHART_STYLE);
        expect(colorsPart?.contentType).toBe(CT_CHART_COLOR_STYLE);
        assertWellFormedXml(utf8Decoder.decode(stylePart!.bytes), `${tc.label}:style`);
        assertWellFormedXml(utf8Decoder.decode(colorsPart!.bytes), `${tc.label}:colors`);
        expect(chartPart!.rels).toEqual([
          {
            rId: 'rId1',
            typeUri: REL_TYPE_PACKAGE,
            target: expect.stringMatching(/^\.\.\/embeddings\/Microsoft_Excel_Worksheet\d+\.xlsx$/),
          },
          {
            rId: 'rId2',
            typeUri: REL_TYPE_CHART_STYLE,
            target: expect.stringMatching(/^style\d+\.xml$/),
          },
          {
            rId: 'rId3',
            typeUri: REL_TYPE_CHART_COLOR_STYLE,
            target: expect.stringMatching(/^colors\d+\.xml$/),
          },
        ]);
      }
    });
  }

  it('compiles exact JSON payloads emitted by renderNativeChartGroupSvg across synthesizer chart types', () => {
    const synthTypes = [
      'COLUMN_CLUSTERED',
      'COLUMN_STACKED',
      'BAR_CLUSTERED',
      'BAR_STACKED',
      'LINE',
      'LINE_MARKERS',
      'AREA',
      'PIE',
      'DOUGHNUT',
      'SCATTER',
      'RADAR',
      'WATERFALL',
      'FUNNEL',
      'TREEMAP',
    ] as const;

    const allocator = createTestAllocator();
    for (const chartType of synthTypes) {
      const svg = renderNativeChartGroupSvg(
        `synth_${chartType.toLowerCase()}`,
        {
          chartType,
          title: `Synth ${chartType}`,
          categories: ['10', '20', '30', '40'],
          series: [
            { name: 'Actual', values: [12, 24, 31, 45], colorHex: '#2563EB' },
            { name: 'Target', values: [15, 22, 30, 40], colorHex: '#D97757' },
          ],
          showLegend: true,
          showDataLabels: true,
        },
        { left: 60, top: 90, width: 420, height: 260 },
      );

      const metaMatch = /<metadata type="application\/json">([\s\S]*?)<\/metadata>/.exec(svg);
      expect(metaMatch, `Missing metadata JSON for ${chartType}`).toBeTruthy();
      const rawJson = metaMatch![1]!
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>');
      const payload = JSON.parse(rawJson) as Record<string, unknown>;

      const compiled = compileNativeChartToDrawingMl(
        payload,
        {
          x: Number(payload.x),
          y: Number(payload.y),
          width: Number(payload.width),
          height: Number(payload.height),
        },
        allocator,
      );
      expect(compiled.shapeXmlFragments).toHaveLength(1);
      assertWellFormedSlideFragment(compiled.shapeXmlFragments[0]!, `synth:${chartType}`);
    }
  });

  it('embeds ALL 22+ chart types into a single OpcPackage .pptx passing verifyPptxBytesIntegrity with 0 errors', () => {
    const pkg = OpcPackage.fromPptxBytes(createBlankPptxBytes({ title: '22-Chart Integrity Deck' }));
    const allocator = createTestAllocator(2);

    // Distribute all 26 test cases across slides (4 charts per slide) to verify multi-chart slides + unique IDs
    const chunkSize = 4;
    for (let i = 0; i < ALL_CHART_TEST_CASES.length; i += chunkSize) {
      const { slideUri } = addBlankSlideToPackage(pkg);
      const batch = ALL_CHART_TEST_CASES.slice(i, i + chunkSize);
      // Reset per-slide rel IDs cleanly while keeping chart/chartEx/workbook indices global
      let slideRelCounter = 2;
      let slideShapeCounter = 2;
      const slideAllocator: NativeIdAllocator = {
        nextShapeId: () => {
          slideShapeCounter += 1;
          return slideShapeCounter;
        },
        nextRelId: () => {
          const r = `rId${slideRelCounter}`;
          slideRelCounter += 1;
          return r;
        },
        nextChartIndex: () => allocator.nextChartIndex(),
        nextChartExIndex: () => allocator.nextChartExIndex(),
        nextWorkbookIndex: () => allocator.nextWorkbookIndex(),
        nextMediaIndex: () => allocator.nextMediaIndex(),
      };

      batch.forEach((tc, slotIdx) => {
        const col = slotIdx % 2;
        const row = Math.floor(slotIdx / 2);
        const compiled = compileNativeChartToDrawingMl(
          tc.payload,
          { x: 40 + col * 610, y: 40 + row * 330, width: 580, height: 300 },
          slideAllocator,
        );
        attachCompiledChartToSlide(pkg, slideUri, compiled);
      });
    }

    const pptxBytes = pkg.toPptxBytes();
    const report = verifyPptxBytesIntegrity(pptxBytes);

    expect(report.zipValid).toBe(true);
    expect(report.malformedXmlParts).toEqual([]);
    expect(report.missingContentTypeParts).toEqual([]);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.duplicateShapeIds).toEqual([]);
    expect(report.valid).toBe(true);
    expect(report.slideCount).toBe(Math.ceil(ALL_CHART_TEST_CASES.length / chunkSize));
    expect(report.slideTree).toBeDefined();
    expect(report.slideTree?.pages.length).toBe(report.slideCount);
    const chartNodes = (report.slideTree?.pages ?? []).flatMap((p) =>
      p.elements.filter((el) => el.kind === 'UNSUPPORTED' && el.nativeType === 'CHART'),
    );
    expect(chartNodes).toHaveLength(ALL_CHART_TEST_CASES.length);

    // Hot-update round-trip test via updateNativeChartDataInPackage on both Classic and ChartEx charts!
    const reopened = OpcPackage.fromPptxBytes(pptxBytes);
    const classicUpdate = updateNativeChartDataInPackage(reopened, {
      slideIndex: 0,
      chartId: 'ChartColClustered',
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [
        { name: '2025 Revised', values: [130, 155, 175, 205] },
        { name: '2026 Revised', values: [165, 195, 225, 260] },
      ],
    });
    expect(classicUpdate.chartFlavor).toBe('classic');
    expect(classicUpdate.workbookPartUri).toMatch(/^ppt\/embeddings\/Microsoft_Excel_Worksheet\d+\.xlsx$/);

    const chartExUpdate = updateNativeChartDataInPackage(reopened, {
      chartId: 'ChartWaterfall',
      categories: ['Start', 'New', 'Expansion', 'Churn', 'End'],
      series: [{ name: 'ARR Updated', values: [110, 50, 25, -10, 175] }],
    });
    expect(chartExUpdate.chartFlavor).toBe('chartex');
    expect(chartExUpdate.workbookPartUri).toMatch(/^ppt\/embeddings\/Microsoft_Excel_Worksheet\d+\.xlsx$/);

    const updatedReport = verifyPptxBytesIntegrity(reopened.toPptxBytes());
    expect(updatedReport.valid).toBe(true);
    expect(updatedReport.malformedXmlParts).toEqual([]);
    expect(updatedReport.danglingRelationshipIds).toEqual([]);
    expect(updatedReport.duplicateShapeIds).toEqual([]);
  });

  it('escapes XML special characters and rejects invalid bounds or missing series', () => {
    const allocator = createTestAllocator();
    const res = compileNativeChartToDrawingMl(
      {
        name: 'Chart "A" & <B>',
        type: 'column',
        title: 'Revenue > $10M & < $20M "Q1"',
        categories: ['R&D', 'Ops <Core>', 'Sales "Direct"'],
        series: [{ name: 'A & B <Net>', values: [10, 20, 30] }],
        show_legend: true,
        legend_position: 'right',
        data_labels: {
          show_value: true,
          show_category: true,
          number_format: '#,##0',
          color: '#1E293B',
          bold: true,
        },
        style: { colors: ['#1D4ED8'], font_family: 'PingFang SC' },
      },
      DEFAULT_BOUNDS,
      allocator,
    );

    assertWellFormedSlideFragment(res.shapeXmlFragments[0]!, 'escaped-slide');
    const chartXml = utf8Decoder.decode(res.packageParts[0]!.bytes);
    assertWellFormedXml(chartXml, 'escaped-chart');
    expect(chartXml).toContain('Revenue &gt; $10M &amp; &lt; $20M "Q1"');
    expect(chartXml).toContain('<c:legendPos val="r"/>');
    expect(chartXml).toContain('<c:showCatName val="1"/>');
    expect(chartXml).toContain('formatCode="#,##0"');

    const wbRows = readWorksheetFromXlsxBytes(res.packageParts[1]!.bytes);
    expect(wbRows[0]).toEqual(['Category', 'A & B <Net>']);
    expect(wbRows[1]).toEqual(['R&D', 10]);

    expect(() =>
      compileNativeChartToDrawingMl(
        { type: 'column', categories: ['A'], series: [{ name: 'S', values: [1] }] },
        { x: 0, y: 0, width: 0, height: 100 },
        allocator,
      ),
    ).toThrow(RangeError);

    expect(() =>
      compileNativeChartToDrawingMl(
        { type: 'column', categories: ['A'], series: [] },
        DEFAULT_BOUNDS,
        allocator,
      ),
    ).toThrow(/non-empty series/);
  });
});
