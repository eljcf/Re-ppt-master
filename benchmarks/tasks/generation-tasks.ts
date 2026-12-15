import {
  OpcPackage,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import type { BenchmarkTaskDefinition } from './contracts.js';

const dec = new TextDecoder();

export interface PlainBeautifySlideSource {
  readonly title: string;
  readonly bullets: readonly string[];
}

export interface GenerationBenchmarkTask extends BenchmarkTaskDefinition {
  readonly category: 'generation' | 'beautify';
  readonly brand: string;
  readonly style?: string;
  readonly layout?: string;
  readonly deck?: string;
  readonly canvas?: string;
  readonly script: string;
  readonly expectedSlideCount: number;
  readonly expectedTurns: number;
  readonly expectedTempFiles: 0;
  /** Real upstream `workflows/generate-pptx.md` baseline turn count (Strategist + Executor per-slide I/O + gates). */
  readonly baselineTurns: number;
  /** Number of serial Python CLI invocations required by upstream generate/beautify pipeline. */
  readonly baselinePythonSubprocesses: number;
  /** Realistic upstream visual/editability baseline score (0..100). */
  readonly baselineVisualScore: number;
  /** Optional plain source slides used to synthesize an unstyled input `.pptx` for `beautify` tasks. */
  readonly sourcePlainSlides?: readonly PlainBeautifySlideSource[];
  readonly verify: (pptxBytes: Uint8Array) => void;
}

function assertCondition(condition: boolean, message: string): void {
  if (!condition) {
    throw new Error(`Generation task verification failed: ${message}`);
  }
}

function assertOpcAndSlideCount(pptxBytes: Uint8Array, expectedSlides: number): OpcPackage {
  const report = verifyPptxBytesIntegrity(pptxBytes);
  assertCondition(
    report.valid,
    `OPC integrity failed: malformed=[${report.malformedXmlParts.join(',')}], missingCT=[${report.missingContentTypeParts.join(',')}], danglingRels=[${report.danglingRelationshipIds.join(',')}], dupIds=[${report.duplicateShapeIds.join(',')}]`,
  );
  assertCondition(
    report.slideCount === expectedSlides,
    `Expected ${expectedSlides} slides, got ${report.slideCount}`,
  );
  return OpcPackage.fromPptxBytes(pptxBytes);
}

function readAllSlidesXml(pkg: OpcPackage): string {
  return pkg
    .listPartUris()
    .filter((u) => /^ppt\/slides\/slide\d+\.xml$/.test(u))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))
    .map((u) => dec.decode(pkg.getRawBytes(u)!))
    .join('\n');
}

function extractNormalizedSlideText(allSlidesXml: string): string {
  const tokens: string[] = [];
  const re = /<a:t(?:\s[^>]*)?>([\s\S]*?)<\/a:t>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(allSlidesXml)) !== null) {
    const raw = (m[1] ?? '')
      .replace(/&amp;/g, '&')
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'");
    if (raw.trim().length > 0) {
      tokens.push(raw.trim());
    }
  }
  return tokens.join(' ').replace(/\s+/g, ' ');
}

function assertHasNativeShapes(allSlidesXml: string): void {
  assertCondition(allSlidesXml.includes('<p:sp>'), 'Missing native editable <p:sp> shapes');
}

function assertHasNativeChartAndWorkbook(
  pkg: OpcPackage,
  minCharts = 1,
  expectedFlavor?: 'classic' | 'chartex',
): void {
  const parts = pkg.listPartUris();
  const chartParts = parts.filter((u) => /^ppt\/charts\/chart[^/]*\.xml$/i.test(u));
  const xlsxParts = parts.filter((u) => /^ppt\/embeddings\/.*\.xlsx$/i.test(u));
  assertCondition(
    chartParts.length >= minCharts,
    `Expected >= ${minCharts} native chart XML parts, found ${chartParts.length} (${chartParts.join(', ')})`,
  );
  assertCondition(
    xlsxParts.length >= minCharts,
    `Expected >= ${minCharts} embedded .xlsx workbooks, found ${xlsxParts.length}`,
  );
  const combinedChartXml = chartParts.map((u) => dec.decode(pkg.getRawBytes(u)!)).join('\n');
  if (expectedFlavor === 'classic') {
    assertCondition(
      combinedChartXml.includes('<c:chart'),
      'Expected classic DrawingML <c:chart> XML payload',
    );
  } else if (expectedFlavor === 'chartex') {
    assertCondition(
      combinedChartXml.includes('<cx:chart') || combinedChartXml.includes('<c:chart'),
      'Expected native <cx:chart> or <c:chart> XML payload',
    );
  } else {
    assertCondition(
      combinedChartXml.includes('<c:chart') || combinedChartXml.includes('<cx:chart'),
      'Expected native <c:chart> or <cx:chart> XML payload',
    );
  }
}

function assertHasNativeTable(allSlidesXml: string): void {
  assertCondition(allSlidesXml.includes('<a:tbl>'), 'Missing native editable <a:tbl> table');
}

function assertHasNativeOmmlFormula(allSlidesXml: string): void {
  assertCondition(
    allSlidesXml.includes('oMath'),
    'Missing native Office Math (<m:oMath> / <m:oMathPara>) equation XML',
  );
}

export const GENERATION_BENCHMARK_TASKS: readonly GenerationBenchmarkTask[] = Object.freeze([
  {
    id: 'G01',
    title: 'Anthropic product-launch deck: cover + kpi_dashboard + COLUMN_CLUSTERED chart',
    category: 'generation',
    brand: 'anthropic',
    style: 'product-launch',
    layout: 'presentation_core',
    prompt:
      'Generate a 3-slide Anthropic product-launch deck with a cover slide, a 3-KPI executive dashboard, and a native clustered column chart showing quarterly throughput.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 15,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "anthropic", style: "product-launch", layout: "presentation_core" });
      s.addStructuredSlide("cover", {
        kicker: "2026 PLATFORM LAUNCH",
        title: "Agentic Slide Engine",
        subtitle: "PTC + Native DrawingML Architecture"
      });
      s.addStructuredSlide("kpi_dashboard", {
        title: "Production Efficiency Benchmarks",
        kpi_1: { label: "Latency Drop", value: "-68%", subtext: "vs sequential pipeline" },
        kpi_2: { label: "Token Savings", value: "-84%", subtext: "single inline script" },
        kpi_3: { label: "Native Fidelity", value: "100%", subtext: "zero raster fallback" }
      });
      const cSlide = s.addStructuredSlide("chart_insight", {
        title: "Quarterly Cluster Throughput (k RPS)",
        key_message: { items: ["Throughput tripled across 4 quarters with zero OPC errors."] }
      });
      s.insertNativeChart(cSlide, {
        chartType: "COLUMN_CLUSTERED",
        title: "Cluster Throughput",
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "PTC Engine", values: [120, 190, 275, 390], colorHex: "#D97757" },
          { name: "Legacy Flow", values: [65, 72, 80, 88], colorHex: "#64748B" }
        ],
        showLegend: true,
        showDataLabels: true
      }, { left: 56, top: 140, width: 540, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
      assertCondition(xml.includes('Agentic Slide Engine'), 'Cover title missing');
    },
  },
  {
    id: 'G02',
    title: 'McKinsey mbb-consulting deck: section + comparison + table_summary (<a:tbl>)',
    category: 'generation',
    brand: 'mckinsey',
    style: 'mbb-consulting',
    layout: 'presentation_core',
    prompt:
      'Build a 3-slide McKinsey consulting deck with a section divider, a legacy-vs-PTC architecture comparison, and a native editable regional margin table.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 15,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "mckinsey", style: "mbb-consulting", layout: "presentation_core" });
      s.addStructuredSlide("section", {
        section_number: "01",
        CHAPTER_TITLE: "Enterprise Operating Economics",
        CHAPTER_DESC: "Margin expansion driven by programmatic tooling"
      });
      s.addStructuredSlide("comparison", {
        PAGE_TITLE: "Legacy Roundtrip vs PTC Unified Architecture",
        LEFT_TITLE: "Legacy SVG Roundtrip",
        LEFT_CONTENT: { items: ["37 markdown specs injected upfront", "20+ file write round-trips", "Lossy table rebuild cliff"] },
        RIGHT_TITLE: "re-ppt-master PTC Engine",
        RIGHT_CONTENT: { items: ["103-line SKILL.md + AST doc", "Single inline stdin script", "Byte-exact OOXML preservation"] }
      });
      s.addStructuredSlide("table_summary", {
        PAGE_TITLE: "Regional Margin & Net Retention Matrix",
        table: {
          rows: [
            ["Region", "ARR ($M)", "YoY Growth", "NDR"],
            ["North America", "142.5", "+38%", "128%"],
            ["EMEA", "86.0", "+31%", "121%"],
            ["APAC", "64.8", "+54%", "134%"]
          ]
        },
        KEY_MESSAGE: { items: ["APAC leads expansion velocity at +54% YoY."] },
        SOURCE: "FY26 Operating Audit"
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeTable(xml);
      assertCondition(xml.includes('North America') && xml.includes('134%'), 'Native table cells missing');
    },
  },
  {
    id: 'G03',
    title: 'Tencent operating-review deck: kpi_dashboard + LINE_MARKERS chart',
    category: 'generation',
    brand: 'tencent',
    style: 'operating-review',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide Tencent operating-review deck with a KPI dashboard and a native line-with-markers chart tracking monthly active teams.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 13,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "tencent", style: "operating-review", layout: "presentation_core" });
      s.addStructuredSlide("kpi_dashboard", {
        title: "Q4 Cloud Collaboration Operating Metrics",
        kpi_1: { label: "Active Orgs", value: "48.2K", subtext: "+41% YoY" },
        kpi_2: { label: "Doc Sync P99", value: "29ms", subtext: "Multi-region mesh" },
        kpi_3: { label: "Retention", value: "96.4%", subtext: "Enterprise tier" }
      });
      const slide2 = s.addStructuredSlide("chart_insight", {
        title: "Monthly Active Enterprise Teams (Thousands)",
        key_message: { items: ["Steady compounding adoption across Q1-Q4 cohorts."] }
      });
      s.insertNativeChart(slide2, {
        chartType: "LINE_MARKERS",
        title: "MAU Growth Trend",
        categories: ["Jan", "Mar", "May", "Jul", "Sep", "Nov"],
        series: [
          { name: "Enterprise", values: [18, 24, 31, 37, 43, 48], colorHex: "#3458B0" },
          { name: "Mid-Market", values: [12, 15, 19, 22, 26, 30], colorHex: "#0052D9" }
        ],
        showLegend: true,
        showDataLabels: true
      }, { left: 56, top: 140, width: 540, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
    },
  },
  {
    id: 'G04',
    title: 'Google product-launch deck: cover + three_card + PIE chart',
    category: 'generation',
    brand: 'google',
    style: 'product-launch',
    layout: 'presentation_core',
    prompt:
      'Generate a 3-slide Google product-launch deck with a cover, a three-card platform overview, and a native PIE chart of workload distribution.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 15,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "google", style: "product-launch", layout: "presentation_core" });
      s.addStructuredSlide("cover", {
        title: "Cloud AI Runtime 2026",
        subtitle: "Unified Tooling for Multimodal Developer Agents"
      });
      s.addStructuredSlide("three_card", {
        title: "Three Core Runtime Pillars",
        card_1: { label: "Sub-50ms Sandboxing", items: ["Isolated QuickJS WASM", "Zero ambient host fs access"] },
        card_2: { label: "Native OOXML Graph", items: ["Editable shapes & charts", "Preserved slide masters"] },
        card_3: { label: "Offline Code Index", items: ["AST-derived signatures", "Zero stale prompt drift"] }
      });
      const pieSlide = s.addStructuredSlide("chart_insight", {
        title: "Enterprise Workload Mix (%)",
        key_message: { items: ["Automated reporting accounts for 52% of slide volume."] }
      });
      s.insertNativeChart(pieSlide, {
        chartType: "PIE",
        title: "Workload Distribution",
        categories: ["Reporting", "Sales Pitch", "Tech Specs", "Training"],
        series: [{ name: "Share", values: [52, 24, 15, 9] }],
        showLegend: true
      }, { left: 56, top: 140, width: 520, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
    },
  },
  {
    id: 'G05',
    title: 'NVIDIA technical-deepdive deck: data_story + OMML formula + SCATTER chart',
    category: 'generation',
    brand: 'nvidia',
    style: 'technical-deepdive',
    layout: 'presentation_core',
    prompt:
      'Create a 2-slide NVIDIA technical-deepdive deck featuring a data story slide with a native OMML attention formula and a native SCATTER plot of batch size vs throughput.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 14,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "nvidia", style: "technical-deepdive", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("data_story", {
        title: "FlashAttention Tensor Core Scaling Law",
        headline: "Fused SRAM tiling eliminates HBM bottleneck across 128K context windows",
        body: { items: ["Native Office Math OMML formula embedded below for direct PowerPoint editing."] }
      });
      s.insertFormula(
        s1,
        "\\\\text{Attention}(Q,K,V) = \\\\text{softmax}\\\\left(\\\\frac{QK^T}{\\\\sqrt{d_k}}\\\\right)V",
        { left: 96, top: 340, width: 760, height: 100 },
        { fontSizePt: 22, colorHex: "#1A1A1A", align: "CENTER" }
      );
      const s2 = s.addStructuredSlide("chart_insight", {
        title: "GPU Arithmetic Intensity vs Achieved TFLOPS",
        key_message: { items: ["FP8 kernels sustain near-roofline efficiency above intensity 160."] }
      });
      s.insertNativeChart(s2, {
        chartType: "SCATTER",
        title: "Roofline Scatter",
        categories: ["32", "64", "128", "256", "512"],
        series: [{ name: "B200 FP8", values: [420, 810, 1480, 2150, 2490], colorHex: "#76B900" }],
        showLegend: true
      }, { left: 56, top: 140, width: 540, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeOmmlFormula(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
    },
  },
  {
    id: 'G06',
    title: 'Huawei operating-review deck: two_column + DOUGHNUT chart',
    category: 'generation',
    brand: 'huawei',
    style: 'operating-review',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide Huawei operating-review deck featuring a two-column strategic breakdown and a native DOUGHNUT chart of regional cloud revenue share.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 13,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "huawei", style: "operating-review", layout: "presentation_core" });
      s.addStructuredSlide("two_column", {
        PAGE_TITLE: "Dual-Engine Infrastructure Strategy",
        LEFT_TITLE: "Ascend Compute Fabric",
        LEFT_CONTENT: { items: ["High-density optical interconnect", "Deterministic cluster scheduling", "Sub-millisecond failover"] },
        RIGHT_TITLE: "Harmony Enterprise Ecosystem",
        RIGHT_CONTENT: { items: ["Unified cross-device telemetry", "Hardware-backed security enclave", "Zero-trust enterprise sync"] }
      });
      const s2 = s.addStructuredSlide("chart_insight", {
        title: "Cloud Revenue Mix by Vertical",
        key_message: { items: ["Manufacturing and telecom verticals represent 64% of cloud bookings."] }
      });
      s.insertNativeChart(s2, {
        chartType: "DOUGHNUT",
        title: "Vertical Revenue Share",
        categories: ["Telecom", "Manufacturing", "Finance", "Public Sector"],
        series: [{ name: "Share", values: [36, 28, 22, 14] }],
        showLegend: true
      }, { left: 56, top: 140, width: 520, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
    },
  },
  {
    id: 'G07',
    title: 'Alibaba investor-pitch deck: cover + timeline + closing with speaker notes',
    category: 'generation',
    brand: 'alibaba',
    style: 'investor-pitch',
    layout: 'presentation_core',
    prompt:
      'Create a 3-slide Alibaba investor-pitch deck with a cover, a 4-phase rollout timeline, and a closing slide with executive speaker notes.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 15,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "alibaba", style: "investor-pitch", layout: "presentation_core" });
      s.addStructuredSlide("cover", {
        title: "Commerce Intelligence Cloud",
        subtitle: "FY2026 Global Merchant Growth Briefing"
      }, { notes: "Welcome investors and highlight GMV acceleration." });
      s.addStructuredSlide("timeline", {
        title: "Four-Quarter Commerce AI Rollout",
        step_1: "Q1 | Unified Catalog | Cross-border SKU indexing",
        step_2: "Q2 | Smart Logistics | Predictive fulfillment routing",
        step_3: "Q3 | Merchant Copilot | Automated campaign studio",
        step_4: "Q4 | Global Scale | 12 regional fulfillment hubs",
        takeaway: "All milestones on schedule for Q4 margin inflection."
      });
      s.addStructuredSlide("closing", {
        title: "Building Resilient Global Commerce",
        subtitle: "Investor Relations · FY2026",
        items: { items: ["Q&A Session", "Live Platform Walkthrough"] }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertCondition(xml.includes('Commerce Intelligence Cloud'), 'Cover title missing');
      const notes1 = pkg.getRawBytes('ppt/notesSlides/notesSlide1.xml');
      assertCondition(
        notes1 !== undefined && dec.decode(notes1).includes('Welcome investors'),
        'Slide 1 speaker notes missing',
      );
    },
  },
  {
    id: 'G08',
    title: 'AWS technical-deepdive deck: RADAR chart + OMML Amdahl Law formula',
    category: 'generation',
    brand: 'aws',
    style: 'technical-deepdive',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide AWS technical-deepdive deck comparing multi-region resilience across 5 axes in a native RADAR chart plus an OMML Amdahl Law equation.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 14,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "aws", style: "technical-deepdive", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("chart_insight", {
        title: "Multi-Region Resilience Capability Radar",
        key_message: { items: ["Cell-based isolation improves blast-radius containment across all 5 dimensions."] }
      });
      s.insertNativeChart(s1, {
        chartType: "RADAR",
        title: "Architecture Resilience Score",
        categories: ["Availability", "Throughput", "Security", "Cost", "Observability"],
        series: [
          { name: "Cell Architecture", values: [96, 92, 95, 88, 94], colorHex: "#FF9900" },
          { name: "Legacy Monolith", values: [72, 68, 78, 65, 60], colorHex: "#232F3E" }
        ],
        showLegend: true
      }, { left: 56, top: 140, width: 540, height: 320 });
      const s2 = s.addStructuredSlide("data_story", {
        title: "Parallel Speedup Bound (Amdahl Law)",
        headline: "Eliminating serial I/O unlocks asymptotic multi-core scaling",
        body: { items: ["Reducing serial fraction p from 0.35 to 0.05 lifts 8-core speedup from 2.3x to 5.9x."] }
      });
      s.insertFormula(
        s2,
        "S_{\\\\text{latency}}(s) = \\\\frac{1}{(1 - p) + \\\\frac{p}{s}}",
        { left: 160, top: 340, width: 640, height: 100 },
        { fontSizePt: 22, colorHex: "#232F3E", align: "CENTER" }
      );
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
      assertHasNativeOmmlFormula(xml);
    },
  },
  {
    id: 'G09',
    title: 'BCG mbb-consulting deck: ChartEx WATERFALL EBITDA bridge + table_summary',
    category: 'generation',
    brand: 'bcg',
    style: 'mbb-consulting',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide BCG consulting deck with a native ChartEx WATERFALL EBITDA bridge chart and a native cost-driver summary table.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 14,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "bcg", style: "mbb-consulting", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("chart_insight", {
        title: "FY2026 EBITDA Value Bridge ($M)",
        key_message: { items: ["Volume expansion and pricing discipline drive +$34M net EBITDA uplift."] }
      });
      s.insertNativeChart(s1, {
        chartType: "WATERFALL",
        title: "EBITDA Bridge",
        categories: ["FY25 Base", "Volume", "Pricing", "FX Drag", "FY26 Target"],
        series: [{ name: "EBITDA ($M)", values: [100, 28, 14, -8, 134] }],
        showLegend: false
      }, { left: 56, top: 140, width: 540, height: 320 });
      s.addStructuredSlide("table_summary", {
        PAGE_TITLE: "Value Creation Lever Breakdown",
        table: {
          rows: [
            ["Lever", "Impact ($M)", "Owner", "Confidence"],
            ["Volume Growth", "+28.0", "Commercial", "High"],
            ["Price Realization", "+14.0", "Product", "High"],
            ["FX Hedging", "-8.0", "Treasury", "Medium"]
          ]
        }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'chartex');
      assertHasNativeTable(xml);
    },
  },
  {
    id: 'G10',
    title: 'Microsoft investor-pitch deck: ChartEx FUNNEL conversion + kpi_dashboard',
    category: 'generation',
    brand: 'microsoft',
    style: 'investor-pitch',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide Microsoft investor-pitch deck with a native ChartEx FUNNEL sales conversion chart and an enterprise adoption KPI dashboard.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 13,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "microsoft", style: "investor-pitch", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("chart_insight", {
        title: "Enterprise Copilot Conversion Funnel",
        key_message: { items: ["42% of pilot accounts expand to enterprise-wide seats within 90 days."] }
      });
      s.insertNativeChart(s1, {
        chartType: "FUNNEL",
        title: "Sales Conversion Funnel",
        categories: ["Qualified Leads", "Active Trials", "Pilot Teams", "Paid Enterprise"],
        series: [{ name: "Accounts", values: [1000, 540, 290, 122] }],
        showLegend: false
      }, { left: 56, top: 140, width: 540, height: 320 });
      s.addStructuredSlide("kpi_dashboard", {
        title: "Enterprise Seat Expansion KPIs",
        kpi_1: { label: "Trial-to-Pilot", value: "53.7%", subtext: "+9pp QoQ" },
        kpi_2: { label: "Payback Period", value: "7.4 mo", subtext: "Enterprise ACV" },
        kpi_3: { label: "Seat Expansion", value: "136%", subtext: "Net dollar retention" }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'chartex');
    },
  },
  {
    id: 'G11',
    title: 'IBM operating-review deck: ChartEx TREEMAP cost allocation + comparison',
    category: 'generation',
    brand: 'ibm',
    style: 'operating-review',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide IBM operating-review deck with a native ChartEx TREEMAP cloud spend breakdown and a hybrid-vs-onprem comparison slide.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 13,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const s = DeckBuilder.fromActive({ brand: "ibm", style: "operating-review", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("chart_insight", {
        title: "Hybrid Cloud Spend Allocation ($M)",
        key_message: { items: ["Inference and vector indexing account for 58% of cluster budget."] }
      });
      s.insertNativeChart(s1, {
        chartType: "TREEMAP",
        title: "Spend Treemap",
        categories: ["AI Inference", "Vector Storage", "Data Pipelines", "Observability", "Security"],
        series: [{ name: "Spend ($M)", values: [42, 24, 18, 12, 10] }],
        showLegend: false
      }, { left: 56, top: 140, width: 540, height: 320 });
      s.addStructuredSlide("comparison", {
        PAGE_TITLE: "Hybrid Cloud vs Legacy Mainframe TCO",
        LEFT_TITLE: "Legacy Siloed Clusters",
        LEFT_CONTENT: { items: ["38% average compute utilization", "Manual quarterly capacity upgrades"] },
        RIGHT_TITLE: "Unified Hybrid Fabric",
        RIGHT_CONTENT: { items: ["79% elastic compute utilization", "Automated policy-driven placement"] }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'chartex');
    },
  },
  {
    id: 'G12',
    title: '中国电信 deck template: 5G & Cloud executive review (cover + kpi + table)',
    category: 'generation',
    brand: '中国电信',
    deck: '中国电信',
    style: 'operating-review',
    prompt:
      '使用中国电信整包模板生成 3 页政企云网融合年度汇报 PPT，包含封面、核心指标看板与分省业务进度原生表格。',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 16,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "中国电信", deck: "中国电信", style: "operating-review" });
      s.addStructuredSlide("cover", {
        kicker: "2026 年度政企云网融合汇报",
        title: "天翼云算力网络高质量发展",
        subtitle: "云网协同 · 安全可信 · 绿色低碳"
      });
      s.addStructuredSlide("kpi_dashboard", {
        title: "年度核心算网经营指标达成",
        kpi_1: { label: "智算规模", value: "35 EFLOPS", subtext: "同比增长 62%" },
        kpi_2: { label: "政企上云率", value: "88.5%", subtext: "覆盖 31 省市" },
        kpi_3: { label: "网络可用性", value: "99.995%", subtext: "骨干零中断" }
      });
      s.addStructuredSlide("table_summary", {
        PAGE_TITLE: "重点区域云网业务交付进度表",
        table: {
          rows: [
            ["区域", "智算节点", "签约额(亿元)", "交付状态"],
            ["华东区", "14", "68.5", "已达标"],
            ["华南区", "11", "54.2", "已达标"],
            ["华北区", "9", "46.8", "加速推进"]
          ]
        }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      const text = extractNormalizedSlideText(xml);
      assertHasNativeShapes(xml);
      assertHasNativeTable(xml);
      assertCondition(text.includes('天翼云算力网络高质量发展'), 'Chinese telecom cover title missing');
      assertCondition(text.includes('35 EFLOPS'), 'KPI text missing');
    },
  },
  {
    id: 'G13',
    title: '中汽研 duty-manual dark-field deck: cover + two_column + timeline',
    category: 'generation',
    brand: '中汽研',
    deck: '中汽研',
    style: 'duty-manual',
    prompt:
      '使用中汽研模板与 duty-manual 暗色风格生成 3 页智能网联汽车安全测试规程手册，涵盖封面、双栏测试边界与四阶段认证流程。',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 15,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "中汽研", deck: "中汽研", style: "duty-manual" });
      s.addStructuredSlide("cover", {
        kicker: "智能网联安全测试规范 · V2.6",
        title: "高阶智驾封闭场地验收操作手册",
        subtitle: "中汽研标准院 · 功能安全与预期功能安全"
      });
      s.addStructuredSlide("two_column", {
        PAGE_TITLE: "测试安全边界与紧急接管守则",
        LEFT_TITLE: "场地准入与传感器标定",
        LEFT_CONTENT: { items: ["激光雷达与毫米波雷达联合标定误差 < 0.2°", "测试前完成 RTK 差分定位精度复核"] },
        RIGHT_TITLE: "应急接管与数据留痕",
        RIGHT_CONTENT: { items: ["安全员全程保持双手待命状态", "黑匣子原始 CAN 与视觉流同步落盘"] }
      });
      s.addStructuredSlide("timeline", {
        title: "四阶段整车智驾认证闭环",
        step_1: "阶段一 | 仿真预审 | 1000+ 极端长尾场景",
        step_2: "阶段二 | 封闭场地 | AEB/NOA 实车极限测试",
        step_3: "阶段三 | 开放道路 | 复杂城区交通流验证",
        step_4: "阶段四 | 报告签发 | 合规证书与追溯归档"
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      const text = extractNormalizedSlideText(xml);
      assertHasNativeShapes(xml);
      assertCondition(text.includes('高阶智驾封闭场地验收操作手册'), 'CATARC cover title missing');
      assertCondition(xml.includes('0F172A'), 'Expected duty-manual dark-field background (#0F172A)');
    },
  },
  {
    id: 'G14',
    title: 'Scientific multi-OMML equations deck (Bayes, Cross-Entropy & Transformer scaling)',
    category: 'generation',
    brand: 'anthropic',
    style: 'technical-deepdive',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide technical deepdive deck presenting Bayesian inference and Cross-Entropy loss compiled into native editable Office Math (OMML) equations.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 13,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "anthropic", style: "technical-deepdive", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("data_story", {
        title: "Bayesian Posterior & Cross-Entropy Objective",
        headline: "Offline LaTeX to Office Math compilation requires zero external TeX runtime"
      });
      s.insertFormula(
        s1,
        "P(\\\\theta \\\\mid D) = \\\\frac{P(D \\\\mid \\\\theta) P(\\\\theta)}{\\\\int P(D \\\\mid \\\\theta') P(\\\\theta') d\\\\theta'}",
        { left: 80, top: 240, width: 800, height: 96 },
        { fontSizePt: 20, colorHex: "#191919", align: "CENTER" }
      );
      s.insertFormula(
        s1,
        "\\\\mathcal{L}(\\\\theta) = -\\\\frac{1}{N} \\\\sum_{i=1}^{N} \\\\log p_{\\\\theta}(y_i \\\\mid x_i)",
        { left: 80, top: 360, width: 800, height: 96 },
        { fontSizePt: 20, colorHex: "#D97757", align: "CENTER" }
      );
      s.addStructuredSlide("closing", {
        title: "100% Native Editable Equations",
        subtitle: "Double-click directly in PowerPoint or Keynote Equation Editor"
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeOmmlFormula(xml);
      const oMathMatches = xml.match(/<m:oMath\b/g) ?? [];
      assertCondition(oMathMatches.length >= 2, `Expected >= 2 native <m:oMath> formulas, found ${oMathMatches.length}`);
    },
  },
  {
    id: 'G15',
    title: 'Multi-chart executive pack: BAR_CLUSTERED + AREA + COLUMN_STACKED (3 charts + 3 .xlsx)',
    category: 'generation',
    brand: 'nvidia',
    style: 'investor-pitch',
    layout: 'presentation_core',
    prompt:
      'Build a 3-slide executive data deck containing three distinct native editable charts (BAR_CLUSTERED, AREA, COLUMN_STACKED), each backed by its own embedded Excel workbook.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 18,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "nvidia", style: "investor-pitch", layout: "presentation_core" });
      const s1 = s.addStructuredSlide("chart_insight", { title: "Benchmark Speedup by Workload" });
      s.insertNativeChart(s1, {
        chartType: "BAR_CLUSTERED",
        title: "Inference Speedup (x)",
        categories: ["LLM 70B", "Vision", "ASR", "RecSys"],
        series: [{ name: "Speedup", values: [4.2, 3.6, 5.1, 2.9], colorHex: "#76B900" }],
        showDataLabels: true
      }, { left: 56, top: 140, width: 540, height: 320 });

      const s2 = s.addStructuredSlide("chart_insight", { title: "Cumulative Token Volume (Trillions)" });
      s.insertNativeChart(s2, {
        chartType: "AREA",
        title: "Cumulative Tokens",
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [{ name: "Production", values: [12, 28, 54, 96], colorHex: "#76B900" }],
        showLegend: true
      }, { left: 56, top: 140, width: 540, height: 320 });

      const s3 = s.addStructuredSlide("chart_insight", { title: "Stacked Revenue Mix ($B)" });
      s.insertNativeChart(s3, {
        chartType: "COLUMN_STACKED",
        title: "Revenue by Segment",
        categories: ["FY24", "FY25", "FY26E"],
        series: [
          { name: "Data Center", values: [47, 92, 138], colorHex: "#76B900" },
          { name: "Networking", values: [12, 21, 34], colorHex: "#1A1A1A" }
        ],
        showLegend: true,
        showDataLabels: true
      }, { left: 56, top: 140, width: 540, height: 320 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 3, 'classic');
    },
  },
  {
    id: 'G16',
    title: 'Raw SVG slide compilation (addSvgSlide) + slide transition & animation spec',
    category: 'generation',
    brand: 'google',
    style: 'product-launch',
    layout: 'presentation_core',
    prompt:
      'Generate a 2-slide custom vector deck using addSvgSlide with custom diagram primitives, morph slide transition, and native DrawingML compilation.',
    expectedSlideCount: 2,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 14,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 91,
    script: `
      const s = DeckBuilder.fromActive({ brand: "google", style: "product-launch", layout: "presentation_core" });
      const svg1 = [
        '<svg viewBox="0 0 1280 720">',
        '  <rect x="0" y="0" width="1280" height="720" fill="#F8FAFC"/>',
        '  <rect id="hero_box" x="96" y="140" width="1088" height="440" rx="24" fill="#FFFFFF" stroke="#E2E8F0" stroke-width="2"/>',
        '  <rect x="96" y="140" width="1088" height="10" rx="5" fill="#4285F4"/>',
        '  <text x="160" y="290" font-size="48" font-weight="700" fill="#202124">Custom SVG Architecture Canvas</text>',
        '  <text x="160" y="360" font-size="24" fill="#5F6368">Compiled natively to editable PowerPoint DrawingML primitives</text>',
        '</svg>'
      ].join('');
      const sl1 = s.addSvgSlide(svg1, { notes: "Walk through custom SVG canvas compilation." });
      s.setSlideTransition(sl1, { effect: "fade", durationSec: 0.6 });

      const sl2 = s.addStructuredSlide("closing", {
        title: "Zero Raster Flattening",
        subtitle: "Every vector node compiles to native editable OOXML shapes"
      });
      s.setSlideTransition(sl2, { effect: "morph", durationSec: 0.8 });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 2);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertCondition(xml.includes('Custom SVG Architecture Canvas'), 'Custom SVG text missing');
      assertCondition(xml.includes('transition') || xml.includes('morph'), 'Slide transition missing');
    },
  },
  {
    id: 'G17',
    title: 'Hybrid Track-A + Track-B Board Deck (Templates + Chart + SlidesApp Table/Line/SVG Fragment)',
    category: 'generation',
    brand: 'mckinsey',
    style: 'mbb-consulting',
    layout: 'presentation_core',
    prompt:
      'Build a 3-slide hybrid board deck combining Track-B DeckBuilder structured cover & native COLUMN_CLUSTERED chart with a Track-A SlidesApp slide containing a merged native Table, a bound connector Line, and an inline insertSvgFragment badge.',
    expectedSlideCount: 3,
    expectedTurns: 1,
    expectedTempFiles: 0,
    baselineTurns: 18,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    script: `
      const session = DeckBuilder.fromActive({ brand: "mckinsey", style: "mbb-consulting", layout: "presentation_core" });
      const prs = SlidesApp.getActivePresentation();

      session.addStructuredSlide("cover", {
        title: "Hybrid Track-A & Track-B Board Review",
        subtitle: "Templates + Native Charts + Programmatic SlidesApp Tables"
      });

      const s2 = session.addStructuredSlide("chart_insight", {
        title: "Annual Savings Trajectory ($M)"
      });
      session.insertNativeChart(s2, {
        chartType: "COLUMN_CLUSTERED",
        title: "Savings ($M)",
        categories: ["Y1", "Y2", "Y3"],
        series: [{ name: "Net Savings", values: [14, 32, 58], colorHex: "#2251FF" }],
        showDataLabels: true
      }, { left: 56, top: 140, width: 520, height: 320 });

      const s3 = prs.appendSlide();
      const hdr = s3.insertTextBox("Track-A Merged Matrix & Connector Architecture", 48, 32, 620, 44);
      hdr.getText().getTextStyle().setFontSize(24).setBold(true).setForegroundColor("#051C2C");

      const tbl = s3.insertTable(3, 3, 48, 110, 560, 180);
      const head = tbl.mergeCells(0, 0, 1, 3);
      head.setFillColor("#051C2C").getText().setText("Unified Governance SLA");
      head.getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
      tbl.getCell(1, 0).getText().setText("OPC Integrity");
      tbl.getCell(1, 1).getText().setText("100%");
      tbl.getCell(1, 2).getText().setText("PASS");
      tbl.getCell(2, 0).getText().setText("Zero Temp Files");
      tbl.getCell(2, 1).getText().setText("0 files");
      tbl.getCell(2, 2).getText().setText("PASS");

      const n1 = s3.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, 48, 340, 180, 56).setFillColor("#F5F7FA");
      n1.getText().setText("QuickJS Sandbox");
      const n2 = s3.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, 300, 340, 180, 56).setFillColor("#F5F7FA");
      n2.getText().setText("Atomic Commit");
      s3.insertLine(SlidesApp.LineCategory.STRAIGHT, 228, 368, 300, 368)
        .setStartConnection(n1.getConnectionSites()[3])
        .setEndConnection(n2.getConnectionSites()[1])
        .setEndArrow(SlidesApp.ArrowStyle.FILL_ARROW)
        .setStrokeColor("#2251FF")
        .setWeight(2);

      s3.insertSvgFragment(
        '<svg viewBox="0 0 200 44"><rect x="0" y="0" width="200" height="44" rx="10" fill="#2251FF"/><text x="100" y="28" font-size="15" font-weight="bold" fill="#FFFFFF" text-anchor="middle">HYBRID DECK OK</text></svg>',
        700, 32, 200, 44
      );
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      assertHasNativeShapes(xml);
      assertHasNativeChartAndWorkbook(pkg, 1, 'classic');
      assertHasNativeTable(xml);
      assertCondition(xml.includes('gridSpan="3"'), 'Merged table header missing on slide 3');
      assertCondition(xml.includes('stCxn') && xml.includes('endCxn'), 'Bound connector missing on slide 3');
      assertCondition(xml.includes('HYBRID DECK OK'), 'Compiled SVG fragment missing on slide 3');
    },
  },
  {
    id: 'G18',
    title: 'Multi-slide beautify #1: Plain 3-slide SaaS QBR -> Anthropic mbb-consulting (1:1 text)',
    category: 'beautify',
    brand: 'anthropic',
    style: 'mbb-consulting',
    layout: 'presentation_core',
    prompt:
      'Beautify the plain 3-slide SaaS QBR deck into an Anthropic mbb-consulting visual design while preserving 100% of every slide headline and bullet point verbatim (1:1 text preservation).',
    expectedSlideCount: 3,
    expectedTurns: 2,
    expectedTempFiles: 0,
    baselineTurns: 18,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    sourcePlainSlides: [
      {
        title: 'Q4 Enterprise SaaS Business Review',
        bullets: ['Prepared for Executive Board', 'FY2026 Annual Planning Cycle'],
      },
      {
        title: 'Key Growth Metrics Exceeded Plan',
        bullets: ['ARR reached $48.5M (+62% YoY)', 'Net Dollar Retention hit 129%', 'Gross Margin expanded to 84.2%'],
      },
      {
        title: 'Legacy vs Modern Platform Posture',
        bullets: ['Manual quarterly audits took 14 days', 'Automated PTC pipeline completes in 3 minutes'],
      },
    ],
    script: `
      const s = DeckBuilder.fromActive({ brand: "anthropic", style: "mbb-consulting", layout: "presentation_core" });
      s.addStructuredSlide("cover", {
        title: "Q4 Enterprise SaaS Business Review",
        subtitle: "Prepared for Executive Board · FY2026 Annual Planning Cycle"
      });
      s.addStructuredSlide("kpi_dashboard", {
        title: "Key Growth Metrics Exceeded Plan",
        kpi_1: { label: "ARR reached $48.5M", value: "+62% YoY", subtext: "ARR reached $48.5M (+62% YoY)" },
        kpi_2: { label: "Net Dollar Retention", value: "129%", subtext: "Net Dollar Retention hit 129%" },
        kpi_3: { label: "Gross Margin", value: "84.2%", subtext: "Gross Margin expanded to 84.2%" }
      });
      s.addStructuredSlide("comparison", {
        PAGE_TITLE: "Legacy vs Modern Platform Posture",
        LEFT_TITLE: "Before Automation",
        LEFT_CONTENT: { items: ["Manual quarterly audits took 14 days"] },
        RIGHT_TITLE: "After PTC Adoption",
        RIGHT_CONTENT: { items: ["Automated PTC pipeline completes in 3 minutes"] }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      const text = extractNormalizedSlideText(xml);
      assertHasNativeShapes(xml);
      const requiredVerbatim = [
        'Q4 Enterprise SaaS Business Review',
        'Prepared for Executive Board',
        'FY2026 Annual Planning Cycle',
        'Key Growth Metrics Exceeded Plan',
        'ARR reached $48.5M (+62% YoY)',
        'Net Dollar Retention hit 129%',
        'Gross Margin expanded to 84.2%',
        'Legacy vs Modern Platform Posture',
        'Manual quarterly audits took 14 days',
        'Automated PTC pipeline completes in 3 minutes',
      ];
      for (const txt of requiredVerbatim) {
        assertCondition(text.includes(txt), `Beautify 1:1 text lost: "${txt}"`);
      }
    },
  },
  {
    id: 'G19',
    title: 'Multi-slide beautify #2: Plain 3-slide launch notes -> Tencent product-launch (1:1 text)',
    category: 'beautify',
    brand: 'tencent',
    style: 'product-launch',
    layout: 'presentation_core',
    prompt:
      'Beautify the plain 3-slide product launch outline into a Tencent product-launch visual deck using cover, three_card, and timeline layouts while keeping all original product copy verbatim.',
    expectedSlideCount: 3,
    expectedTurns: 2,
    expectedTempFiles: 0,
    baselineTurns: 18,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    sourcePlainSlides: [
      {
        title: 'WorkBuddy Slide Copilot 3.0',
        bullets: ['Zero-Latency Enterprise Deck Authoring'],
      },
      {
        title: 'Core Release Capabilities',
        bullets: ['Instant SlideTree Snapshot', 'Sandboxed QuickJS Execution', 'Lossless SmartArt Preservation'],
      },
      {
        title: 'Launch Rollout Schedule',
        bullets: ['Beta Preview in May', 'Enterprise GA in July', 'Global Marketplace in September'],
      },
    ],
    script: `
      const s = DeckBuilder.fromActive({ brand: "tencent", style: "product-launch", layout: "presentation_core" });
      s.addStructuredSlide("cover", {
        title: "WorkBuddy Slide Copilot 3.0",
        subtitle: "Zero-Latency Enterprise Deck Authoring"
      });
      s.addStructuredSlide("three_card", {
        title: "Core Release Capabilities",
        card_1: { label: "Perception", items: ["Instant SlideTree Snapshot"] },
        card_2: { label: "Execution", items: ["Sandboxed QuickJS Execution"] },
        card_3: { label: "Fidelity", items: ["Lossless SmartArt Preservation"] }
      });
      s.addStructuredSlide("timeline", {
        title: "Launch Rollout Schedule",
        step_1: { label: "Phase 1", items: ["Beta Preview in May"] },
        step_2: { label: "Phase 2", items: ["Enterprise GA in July"] },
        step_3: { label: "Phase 3", items: ["Global Marketplace in September"] }
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      const text = extractNormalizedSlideText(xml);
      assertHasNativeShapes(xml);
      const requiredVerbatim = [
        'WorkBuddy Slide Copilot 3.0',
        'Zero-Latency Enterprise Deck Authoring',
        'Core Release Capabilities',
        'Instant SlideTree Snapshot',
        'Sandboxed QuickJS Execution',
        'Lossless SmartArt Preservation',
        'Launch Rollout Schedule',
        'Beta Preview in May',
        'Enterprise GA in July',
        'Global Marketplace in September',
      ];
      for (const txt of requiredVerbatim) {
        assertCondition(text.includes(txt), `Beautify 1:1 text lost: "${txt}"`);
      }
    },
  },
  {
    id: 'G20',
    title: 'Multi-slide beautify #3: Plain 3-slide ops review -> Huawei operating-review hybrid (1:1 text)',
    category: 'beautify',
    brand: 'huawei',
    style: 'operating-review',
    layout: 'presentation_core',
    prompt:
      'Beautify the plain 3-slide SRE operations review into a Huawei operating-review deck with data_story, native table_summary, closing slide, and an inline SVG status ribbon while preserving 100% of source copy.',
    expectedSlideCount: 3,
    expectedTurns: 2,
    expectedTempFiles: 0,
    baselineTurns: 18,
    baselinePythonSubprocesses: 6,
    baselineVisualScore: 90,
    sourcePlainSlides: [
      {
        title: 'Global SRE Reliability Summary',
        bullets: ['Zero Severity-1 Outages in H2', 'Automated rollback cut MTTR by 71%'],
      },
      {
        title: 'Core Service SLA Matrix',
        bullets: ['Auth Gateway 99.995%', 'Slide Compiler 99.98%', 'Asset Broker 99.99%'],
      },
      {
        title: 'Next Quarter Reliability Commitments',
        bullets: ['Expand active-active failover across 5 regions'],
      },
    ],
    script: `
      const s = DeckBuilder.fromActive({ brand: "huawei", style: "operating-review", layout: "presentation_core" });
      const sl1 = s.addStructuredSlide("data_story", {
        title: "Global SRE Reliability Summary",
        headline: "Zero Severity-1 Outages in H2",
        body: { items: ["Automated rollback cut MTTR by 71%"] }
      });
      sl1.insertSvgFragment(
        '<svg viewBox="0 0 180 38"><rect x="0" y="0" width="180" height="38" rx="8" fill="#CF0A2C"/><text x="90" y="24" font-size="14" font-weight="bold" fill="#FFFFFF" text-anchor="middle">SLA GREEN</text></svg>',
        732, 30, 180, 38
      );
      s.addStructuredSlide("table_summary", {
        PAGE_TITLE: "Core Service SLA Matrix",
        table: {
          rows: [
            ["Service", "Observed SLA", "Status"],
            ["Auth Gateway", "Auth Gateway 99.995%", "PASS"],
            ["Slide Compiler", "Slide Compiler 99.98%", "PASS"],
            ["Asset Broker", "Asset Broker 99.99%", "PASS"]
          ]
        }
      });
      s.addStructuredSlide("closing", {
        title: "Next Quarter Reliability Commitments",
        subtitle: "Expand active-active failover across 5 regions"
      });
    `.trim(),
    verify: (pptxBytes) => {
      const pkg = assertOpcAndSlideCount(pptxBytes, 3);
      const xml = readAllSlidesXml(pkg);
      const text = extractNormalizedSlideText(xml);
      assertHasNativeShapes(xml);
      assertHasNativeTable(xml);
      assertCondition(text.includes('SLA GREEN'), 'Hybrid SVG status ribbon missing');
      const requiredVerbatim = [
        'Global SRE Reliability Summary',
        'Zero Severity-1 Outages in H2',
        'Automated rollback cut MTTR by 71%',
        'Core Service SLA Matrix',
        'Auth Gateway 99.995%',
        'Slide Compiler 99.98%',
        'Asset Broker 99.99%',
        'Next Quarter Reliability Commitments',
        'Expand active-active failover across 5 regions',
      ];
      for (const txt of requiredVerbatim) {
        assertCondition(text.includes(txt), `Beautify 1:1 text lost: "${txt}"`);
      }
    },
  },
]);
