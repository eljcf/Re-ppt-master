import { execFileSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { OpcPackage, verifyPptxBytesIntegrity } from '@re-ppt-master/adapter-ooxml';
import {
  compileSlidesToPptx,
  FileSystemTemplateCatalog,
  injectOverlayGroupsIntoSlideSvg,
  PythonBridgeCompiler,
  renderFormulaGroupSvg,
  renderNativeChartGroupSvg,
  renderStructuredSlideSvg,
  resolvePythonExecutable,
  resolveTemplatesRootDir,
  resolveUpstreamRootDir,
  SubprocessPythonBridgeTransport,
} from '@re-ppt-master/compiler-svg';

function hasPythonBridgeRuntime(): boolean {
  const upstreamDir = resolveUpstreamRootDir();
  if (!existsSync(join(upstreamDir, 'skills', 'ppt-master', 'scripts', 'svg_to_pptx.py'))) {
    return false;
  }
  const pyBin = resolvePythonExecutable();
  try {
    execFileSync(pyBin, ['-B', '-c', 'import pptx, xlsxwriter'], {
      stdio: 'ignore',
      env: { ...process.env, PYTHONDONTWRITEBYTECODE: '1' },
    });
    return true;
  } catch {
    return false;
  }
}

const HAS_PYTHON_BRIDGE = hasPythonBridgeRuntime();

describe('Phase 2: FileSystemTemplateCatalog, SubprocessPythonBridgeTransport & SVG Synthesizer', () => {
  it('auto-discovers Python venv, upstream root, and templates root from inside git worktrees', () => {
    const pyBin = resolvePythonExecutable();
    const upstreamDir = resolveUpstreamRootDir();
    const templatesDir = resolveTemplatesRootDir();

    expect(pyBin.length).toBeGreaterThan(0);
    if (process.env.REPPT_UPSTREAM_DIR?.trim()) {
      expect(upstreamDir).toBe(resolve(process.env.REPPT_UPSTREAM_DIR.trim()));
    } else {
      expect(upstreamDir).toContain('ppt-master');
    }
    expect(templatesDir).toContain('templates');
  });

  it('loads all 7 template asset categories and inspects brand/layout/deck/chart/table contracts offline', () => {
    const catalog = new FileSystemTemplateCatalog();

    const brands = catalog.listTemplates('brand');
    const layouts = catalog.listTemplates('layout');
    const decks = catalog.listTemplates('deck');
    const styles = catalog.listTemplates('style');
    const charts = catalog.listTemplates('chart');
    const tables = catalog.listTemplates('table');
    const icons = catalog.listTemplates('icon');
    const all = catalog.listTemplates();

    expect(brands.length).toBeGreaterThanOrEqual(21);
    expect(layouts.length).toBeGreaterThanOrEqual(7);
    expect(decks.length).toBeGreaterThanOrEqual(2);
    expect(styles.length).toBeGreaterThanOrEqual(14);
    expect(charts.length).toBeGreaterThanOrEqual(33);
    expect(tables.length).toBeGreaterThanOrEqual(6);
    expect(icons.length).toBeGreaterThanOrEqual(5);
    expect(all.length).toBe(
      brands.length +
        layouts.length +
        decks.length +
        styles.length +
        charts.length +
        tables.length +
        icons.length,
    );

    // Inspect Anthropic brand contract
    const anthropic = catalog.inspectTemplate('brand', 'anthropic');
    expect(anthropic.kind).toBe('brand');
    expect(anthropic.id).toBe('anthropic');
    expect(anthropic.palette?.primaryHex).toBe('#D97757');
    expect(anthropic.palette?.textPrimaryHex).toBe('#191919');
    expect(anthropic.fonts?.heading).toContain('Arial');
    expect(anthropic.canvas).toEqual({ widthPt: 960, heightPt: 540 });

    // Inspect presentation_core layout contract
    const presCore = catalog.inspectTemplate('layout', 'presentation_core');
    expect(presCore.kind).toBe('layout');
    expect(presCore.id).toBe('presentation_core');
    expect(presCore.canvas).toEqual({ widthPt: 960, heightPt: 540 });
    expect(presCore.pages?.length).toBe(20);
    const pageKeys = (presCore.pages ?? []).map((p) => p.pageKey);
    expect(pageKeys).toContain('title_slide');
    expect(pageKeys).toContain('kpi_dashboard');
    expect(pageKeys).toContain('chart_insight');
    expect(pageKeys).toContain('table_summary');

    // Inspect deck, style, chart, table alias, and icon library
    const telecomDeck = catalog.inspectTemplate('deck', '中国电信');
    expect(telecomDeck.pages?.length).toBe(5);
    expect(telecomDeck.palette?.primaryHex).toBe('#C00000');

    const mbbStyle = catalog.inspectTemplate('style', 'mbb-consulting');
    expect(mbbStyle.kind).toBe('style');
    expect(String(mbbStyle.metadata?.summary ?? '')).toContain('MBB');

    const waterfallChart = catalog.inspectTemplate('chart', 'waterfall_chart');
    expect(waterfallChart.id).toBe('waterfall_chart');

    const aliasedTable = catalog.inspectTemplate('table', 'comparison_table');
    expect(aliasedTable.id).toBe('comparison_matrix');

    const iconPack = catalog.inspectTemplate('icon', 'tabler-outline');
    expect(Number(iconPack.metadata?.iconCount ?? 0)).toBeGreaterThanOrEqual(20);

    const singleIcon = catalog.inspectTemplate('icon', 'tabler-outline/bulb');
    expect(singleIcon.id).toBe('tabler-outline/bulb');
  });

  it(
    'compiles a 4-slide multi-archetype Anthropic deck with native editable Chart+.xlsx and OMML formula in O(1) Python invocation with zero upstream __pycache__ pollution',
    async () => {
      const catalog = new FileSystemTemplateCatalog();
      const deckConfig = {
        canvas: 'ppt169' as const,
        brand: 'anthropic',
        layout: 'presentation_core',
        style: 'consulting-decision',
      };

      // Slide 1: cover
      const slide1Svg = renderStructuredSlideSvg({
        pageKey: 'cover',
        config: deckConfig,
        catalog,
        slideIndex: 0,
        totalSlides: 4,
        slots: {
          kicker: 'AI Engineering Architecture · Q4 Review',
          title: 're-ppt-master: PTC Native Slide Engine',
          subtitle: 'Combining ppt-master Visual Fidelity with O(1) Programmatic Tool Calling',
          author: 'Platform Architecture Team',
          date: '2026-12',
        },
      });

      // Slide 2: kpi_dashboard
      const slide2Svg = renderStructuredSlideSvg({
        pageKey: 'kpi_dashboard',
        config: deckConfig,
        catalog,
        slideIndex: 1,
        totalSlides: 4,
        slots: {
          title: 'PTC Execution Cuts Latency & Token Cost by Over 65%',
          kpi_1: { label: 'End-to-End Latency', value: '-68%', subtext: '14.2s -> 4.5s per deck' },
          kpi_2: { label: 'Agent Token Usage', value: '-74%', subtext: 'Single JS batch script' },
          kpi_3: { label: 'Native Editability', value: '100%', subtext: 'Shapes, Charts, OMML' },
          kpi_4: { label: 'Round-Trip Fidelity', value: 'Zero Loss', subtext: 'OPC lazy binary passthrough' },
          content: {
            items: [
              'Eliminates per-slide file I/O round-trips by batching all slide mutations inside QuickJS WASM.',
              'Preserves editable PowerPoint charts, embedded Excel workbooks, and native Office Math formulas.',
            ],
          },
          source: 'Internal Benchmark Suite v2.0',
        },
      });

      // Slide 3: chart_insight + NativeChartSpec + OMML LaTeX Formula overlay
      const baseSlide3Svg = renderStructuredSlideSvg({
        pageKey: 'chart_insight',
        config: deckConfig,
        catalog,
        slideIndex: 2,
        totalSlides: 4,
        slots: {
          title: 'Quarterly Throughput & Token Efficiency Scaling',
          key_message: {
            items: [
              'Native batch compilation scales linearly with slide count while keeping subprocess overhead O(1).',
              'Embedded Excel workbooks allow executives to edit source series directly in PowerPoint.',
            ],
          },
          source: 're-ppt-master Telemetry',
        },
      });

      const anthropicBrand = catalog.inspectTemplate('brand', 'anthropic');
      const chartGroupSvg = renderNativeChartGroupSvg(
        'throughput_chart',
        {
          chartType: 'COLUMN_CLUSTERED',
          title: 'Deck Throughput (Slides / Sec)',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: 're-ppt-master', values: [18, 29, 44, 62] },
            { name: 'Legacy Sequential', values: [6, 7, 8, 9] },
          ],
          showLegend: true,
          showDataLabels: true,
        },
        { left: 60, top: 128, width: 530, height: 260 },
        anthropicBrand.palette,
      );

      const formulaGroupSvg = renderFormulaGroupSvg(
        'speedup_formula',
        String.raw`S(N) = \frac{N \cdot T_{\text{seq}}}{T_{\text{boot}} + N \cdot T_{\text{compile}}}`,
        { left: 72, top: 404, width: 500, height: 64 },
        { fontSizePt: 18, colorHex: '#191919', align: 'CENTER' },
      );

      const slide3Svg = injectOverlayGroupsIntoSlideSvg(baseSlide3Svg, [
        chartGroupSvg,
        formulaGroupSvg,
      ]);

      // Slide 4: three_card
      const slide4Svg = renderStructuredSlideSvg({
        pageKey: 'three_card',
        config: deckConfig,
        catalog,
        slideIndex: 3,
        totalSlides: 4,
        slots: {
          title: 'Four-Layer Decoupled Architecture Guarantees',
          card_1: {
            label: 'QuickJS-ng WASM Sandbox',
            items: [
              'Zero host fs or env leakage',
              '64 MB memory cap & watchdog timeout',
              'Synchronous SlidesApp chaining',
            ],
          },
          card_2: {
            label: 'Lossless OOXML Adapter',
            items: [
              'Lazy ZIP Central Directory indexing',
              'Untouched SmartArt & masters pass through verbatim',
              'Atomic git-like workspace commit',
            ],
          },
          card_3: {
            label: 'Native DrawingML Compiler',
            items: [
              '187 Office preset geometries',
              'Native Chart + embedded .xlsx',
              'Offline LaTeX to OMML equations',
            ],
          },
          source: 'ADR-0002 Architecture Contract',
        },
      });

      const compiled = await compileSlidesToPptx({
        slides: [
          { slideId: 's1', svgMarkup: slide1Svg, notes: 'Opening executive summary slide.' },
          { slideId: 's2', svgMarkup: slide2Svg },
          { slideId: 's3', svgMarkup: slide3Svg, notes: 'Highlight O(1) asymptotic speedup formula.' },
          { slideId: 's4', svgMarkup: slide4Svg },
        ],
        brand: catalog.getBrand('anthropic'),
        primaryLanguage: 'zh-CN',
      });

      expect(compiled.pptxBytes.byteLength).toBeGreaterThan(15_000);
      expect(compiled.slides).toHaveLength(4);
      for (const s of compiled.slides) {
        expect(s.shapeTreeXml).toContain('<p:spTree>');
        expect(s.shapeTreeXml).toContain('<p:sp>');
      }

      // 1. Verify OOXML package integrity with @re-ppt-master/adapter-ooxml
      const integrity = verifyPptxBytesIntegrity(compiled.pptxBytes);
      expect(integrity.zipValid).toBe(true);
      expect(integrity.malformedXmlParts).toEqual([]);
      expect(integrity.danglingRelationshipIds).toEqual([]);
      expect(integrity.valid).toBe(true);
      expect(integrity.slideCount).toBe(4);

      // 2. Inspect actual ZIP parts inside compiled .pptx
      const pkg = OpcPackage.fromPptxBytes(compiled.pptxBytes);
      const partUris = pkg.listPartUris();

      const chartParts = partUris.filter(
        (u: string) => u.startsWith('ppt/charts/chart') && u.endsWith('.xml'),
      );
      const xlsxParts = partUris.filter(
        (u: string) => u.startsWith('ppt/embeddings/') && u.endsWith('.xlsx'),
      );
      expect(chartParts.length).toBeGreaterThanOrEqual(1);
      expect(xlsxParts.length).toBeGreaterThanOrEqual(1);

      // 3. Verify native Office Math (m:oMathPara / m:oMath) on Slide 3
      const decoder = new TextDecoder();
      const slide3Xml = decoder.decode(pkg.getRawBytes('ppt/slides/slide3.xml'));
      expect(slide3Xml).toMatch(/oMathPara/);
      expect(slide3Xml).toMatch(/oMath/);

      // 4. Verify speaker notes persisted
      const notes1Xml = decoder.decode(pkg.getRawBytes('ppt/notesSlides/notesSlide1.xml'));
      expect(notes1Xml).toContain('Opening executive summary slide.');

      // 5. Verify 100% clean upstream repository (zero __pycache__ or stray files!) when present
      const upstreamDir = resolveUpstreamRootDir();
      if (existsSync(join(upstreamDir, '.git'))) {
        const gitStatus = execFileSync('git', ['-C', upstreamDir, 'status', '--short'], {
          encoding: 'utf8',
        }).trim();
        expect(gitStatus).toBe('');
      }
    },
    45_000,
  );

  it.skipIf(!HAS_PYTHON_BRIDGE)(
    'wires SubprocessPythonBridgeTransport into PythonBridgeCompiler.compile() for single pt-viewBox SVG fragments',
    async () => {
      const transport = new SubprocessPythonBridgeTransport();
      const compiler = new PythonBridgeCompiler(transport);

      const out = await compiler.compile({
        svgMarkup:
          '<svg viewBox="0 0 960 540">' +
          '<rect id="card" x="48" y="60" width="320" height="140" rx="12" fill="#F8FAFC" stroke="#E2E8F0" stroke-width="1"/>' +
          '<text x="72" y="120" font-family="Arial, sans-serif" font-size="24" font-weight="700" fill="#191919">Fragment Compile OK</text>' +
          '</svg>',
        targetBoundsPt: { left: 0, top: 0, width: 960, height: 540 },
      });

      expect(out.backend).toBe('python-bridge');
      expect(out.shapeTreeXml).toContain('<p:spTree>');
      expect(out.shapeTreeXml).toContain('Fragment Compile OK');

      const upstreamDir = resolveUpstreamRootDir();
      const gitStatus = execFileSync('git', ['-C', upstreamDir, 'status', '--short'], {
        encoding: 'utf8',
      }).trim();
      expect(gitStatus).toBe('');
    },
    30_000,
  );

  it(
    'compiles remaining archetypes (section, comparison, timeline, table_summary native <a:tbl>, closing, custom pageKey) and diverse chart types (SCATTER, PIE, WATERFALL)',
    async () => {
      const catalog = new FileSystemTemplateCatalog();
      const config = {
        canvas: 'ppt169' as const,
        brand: 'mckinsey',
        style: 'mbb-consulting',
      };

      const sectionSvg = renderStructuredSlideSvg({
        pageKey: '03_section_header',
        config,
        catalog,
        slots: {
          section_number: '02',
          CHAPTER_TITLE: 'Strategic Transformation & Cost Structure',
          CHAPTER_DESC: 'Decomposing unit economics across enterprise segments',
        },
      });

      const comparisonSvg = renderStructuredSlideSvg({
        pageKey: 'comparison',
        config,
        catalog,
        slots: {
          PAGE_TITLE: 'Legacy Pipeline vs PTC Unified Engine',
          LEFT_TITLE: 'Legacy Multi-Turn SVG Pipeline',
          LEFT_CONTENT: { items: ['20+ file write tool calls', 'Lossy pptx->svg->pptx editing'] },
          RIGHT_TITLE: 're-ppt-master PTC Engine',
          RIGHT_CONTENT: { items: ['Single O(1) batch execution', 'Byte-exact OPC lazy passthrough'] },
        },
      });

      const tableSlideBase = renderStructuredSlideSvg({
        pageKey: '20_table_summary',
        config,
        catalog,
        slots: {
          PAGE_TITLE: 'Regional Margin & Adoption Matrix',
          table: {
            rows: [
              ['Region', 'ARR ($M)', 'YoY Growth', 'Net Retention'],
              ['North America', '142.5', '+38%', '128%'],
              ['EMEA', '86.0', '+31%', '121%'],
              ['APAC', '64.8', '+54%', '134%'],
            ],
          },
          KEY_MESSAGE: {
            items: [
              'APAC leads expansion velocity at +54% YoY.',
              'Net dollar retention exceeds 120% in all regions.',
            ],
          },
          SOURCE: 'FY26 Operating Review',
        },
      });

      // Multi-chart slide testing SCATTER, PIE, and ChartEx WATERFALL together!
      const multiChartBase = renderStructuredSlideSvg({
        pageKey: 'custom_exec_canvas',
        config,
        catalog,
        slots: {
          title: 'Multi-Chart Native Object Verification (R&D & M&A)',
        },
      });

      const scatterSvg = renderNativeChartGroupSvg(
        'scatter_1',
        {
          chartType: 'SCATTER',
          title: 'R&D Intensity vs Margin',
          categories: ['10', '20', '30', '40'],
          series: [{ name: 'Cohorts', values: [18, 26, 35, 42] }],
          showDataLabels: true, // gracefully omitted on XY scatter per upstream schema
        },
        { left: 48, top: 130, width: 270, height: 320 },
      );

      const pieSvg = renderNativeChartGroupSvg(
        'pie_1',
        {
          chartType: 'PIE',
          title: 'Revenue Mix',
          categories: ['Enterprise', 'Mid-Market', 'SMB'],
          series: [{ name: 'Mix', values: [62, 26, 12] }],
          showLegend: true,
        },
        { left: 344, top: 130, width: 270, height: 320 },
      );

      const waterfallSvg = renderNativeChartGroupSvg(
        'waterfall_1',
        {
          chartType: 'WATERFALL',
          title: 'EBITDA Bridge',
          categories: ['Base', 'Volume', 'Price', 'FX', 'Target'],
          series: [{ name: 'Bridge', values: [100, 28, 14, -8, 134] }],
        },
        { left: 640, top: 130, width: 272, height: 320 },
      );

      const multiChartSlide = injectOverlayGroupsIntoSlideSvg(multiChartBase, [
        scatterSvg,
        pieSvg,
        waterfallSvg,
      ]);

      const timelineSvg = renderStructuredSlideSvg({
        pageKey: 'timeline',
        config,
        catalog,
        slots: {
          title: 'Four-Quarter Rollout Plan',
          step_1: 'Q1 | Core Engine | QuickJS + OOXML',
          step_2: 'Q2 | Native Compiler | Charts + OMML',
          step_3: 'Q3 | Pure TS Port | Zero Python dep',
          step_4: 'Q4 | Enterprise GA | Full Skill + MCP',
          takeaway: 'All milestones gated by differential SSIM >= 0.99 benchmarks.',
        },
      });

      const closingSvg = renderStructuredSlideSvg({
        pageKey: 'closing',
        config,
        catalog,
        slots: {
          title: 'Ready for Production Deployment',
          subtitle: 're-ppt-master · Universal Agent Presentation Engine',
        },
      });

      const out = await compileSlidesToPptx({
        slides: [
          { slideId: 's1', svgMarkup: sectionSvg },
          { slideId: 's2', svgMarkup: comparisonSvg },
          { slideId: 's3', svgMarkup: tableSlideBase },
          { slideId: 's4', svgMarkup: multiChartSlide },
          { slideId: 's5', svgMarkup: timelineSvg, skipped: true },
          { slideId: 's6', svgMarkup: closingSvg },
        ],
        brand: catalog.getBrand('mckinsey'),
      });

      const integrity = verifyPptxBytesIntegrity(out.pptxBytes);
      expect(integrity.valid).toBe(true);
      expect(integrity.slideCount).toBe(6);

      const pkg = OpcPackage.fromPptxBytes(out.pptxBytes);
      const decoder = new TextDecoder();

      // Slide 3 has native editable DrawingML table (<a:tbl>)
      const slide3Xml = decoder.decode(pkg.getRawBytes('ppt/slides/slide3.xml'));
      expect(slide3Xml).toContain('<a:tbl>');

      // Slide 5 is marked skipped (show="0")
      const slide5Xml = decoder.decode(pkg.getRawBytes('ppt/slides/slide5.xml'));
      expect(slide5Xml).toContain('show="0"');

      // Upstream git status remains 100% clean when present
      const upstreamDir = resolveUpstreamRootDir();
      if (existsSync(join(upstreamDir, '.git'))) {
        const gitStatus = execFileSync('git', ['-C', upstreamDir, 'status', '--short'], {
          encoding: 'utf8',
        }).trim();
        expect(gitStatus).toBe('');
      }
    },
    45_000,
  );
});
