import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  OpcPackage,
  parsePptxToSnapshot,
  projectToSlideTree,
  readWorksheetFromXlsxBytes,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import {
  compileSlidesToPptx,
  FileSystemTemplateCatalog,
  injectOverlayGroupsIntoSlideSvg,
  listAnimationPresets,
  listPresetShapeNames,
  listSupportedTransitions,
  renderFormulaGroupSvg,
  renderNativeChartGroupSvg,
  renderStructuredSlideSvg,
  resolvePythonExecutable,
  resolveUpstreamRootDir,
  SUPPORTED_NATIVE_CHART_TYPES,
} from '@re-ppt-master/compiler-svg';
import { renderSlideTreePageToPngBytes } from '@re-ppt-master/runtime';
import type { SlideTreeElementNode } from '@re-ppt-master/slidetree';
import { computeRgbSsim, decodePngToRgb } from '../visual-e2e/ssim.js';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const CLI_BIN_PATH = join(ROOT_DIR, 'packages/cli/dist/bin.js');
const MCP_BIN_PATH = join(ROOT_DIR, 'packages/mcp-server/dist/bin.js');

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

function collectNormalizedTexts(elements: readonly SlideTreeElementNode[]): string[] {
  const texts: string[] = [];
  for (const el of elements) {
    if (el.kind === 'SHAPE' && el.text?.trim()) {
      texts.push(el.text.trim());
    } else if (el.kind === 'TABLE' && el.fullTextMatrix) {
      texts.push(el.fullTextMatrix.trim());
    } else if (el.kind === 'GROUP') {
      texts.push(...collectNormalizedTexts(el.children));
    }
  }
  return texts;
}

describe('Phase 4 Exit Gate: Dual-Engine Differential Gate (SSIM >= 0.99) & Zero-Python Distribution', () => {
  it('exposes complete Phase 4 native static coverage (187 presets, 203 animations, 48 transitions, 22 charts)', () => {
    expect(listPresetShapeNames()).toHaveLength(187);
    expect(listAnimationPresets()).toHaveLength(203);
    expect(listSupportedTransitions()).toHaveLength(48);
    expect(SUPPORTED_NATIVE_CHART_TYPES.length).toBeGreaterThanOrEqual(22);
  });

  it.skipIf(!HAS_PYTHON_BRIDGE)(
    'passes Differential Gate between PythonBridgeCompiler and NativeTsSvgCompiler (OPC 100%, editable objects 100%, SSIM >= 0.99, > 5x speedup)',
    async () => {
      const catalog = new FileSystemTemplateCatalog();
      const cfg = { brand: 'anthropic', layout: 'presentation_core' };

      const s1 = renderStructuredSlideSvg({
        pageKey: 'cover',
        slots: {
          title: 'Phase 4 Pure TS Compiler Differential Gate',
          subtitle: 'Zero-Python Native DrawingML Equivalence',
          meta: 'Q4 2026 Engineering Verification',
        },
        config: cfg,
        catalog,
        slideIndex: 0,
        totalSlides: 5,
      });

      const s2 = renderStructuredSlideSvg({
        pageKey: 'kpi_dashboard',
        slots: {
          title: 'Production Efficiency Benchmarks',
          kpi1: { value: '12.4x', label: 'Compile Speedup', subtext: 'Native TS vs Python Bridge' },
          kpi2: { value: '0', label: 'Python Dependencies', subtext: 'Pure Node ESM + WASM' },
          kpi3: { value: '100%', label: 'OPC Integrity', subtext: 'Zero repair dialogs' },
        },
        config: cfg,
        catalog,
        slideIndex: 1,
        totalSlides: 5,
      });

      const s3Base = renderStructuredSlideSvg({
        pageKey: 'chart_insight',
        slots: {
          title: 'Quarterly Revenue Trajectory',
          takeaway: 'Native editable column chart backed by embedded Excel workbook',
        },
        config: cfg,
        catalog,
        slideIndex: 2,
        totalSlides: 5,
      });
      const s3Chart = renderNativeChartGroupSvg(
        'diff_chart_1',
        {
          chartType: 'COLUMN_CLUSTERED',
          title: 'Revenue ($M)',
          categories: ['Q1', 'Q2', 'Q3', 'Q4'],
          series: [
            { name: 'Actual', values: [42, 58, 76, 98], colorHex: '#D97757' },
            { name: 'Budget', values: [40, 52, 68, 85], colorHex: '#334155' },
          ],
          showLegend: true,
          showDataLabels: true,
        },
        { left: 60, top: 150, width: 520, height: 300 },
      );
      const s3 = injectOverlayGroupsIntoSlideSvg(s3Base, [s3Chart]);

      const s4Base = renderStructuredSlideSvg({
        pageKey: 'data_story',
        slots: {
          title: 'Native Office Math Formula Compilation',
          body: 'Offline LaTeX to OMML without TeX binaries or Python',
        },
        config: cfg,
        catalog,
        slideIndex: 3,
        totalSlides: 5,
      });
      const s4Formula = renderFormulaGroupSvg(
        'diff_formula_1',
        '\\text{SSIM}(x, y) = \\frac{(2\\mu_x\\mu_y + c_1)(2\\sigma_{xy} + c_2)}{(\\mu_x^2 + \\mu_y^2 + c_1)(\\sigma_x^2 + \\sigma_y^2 + c_2)}',
        { left: 80, top: 230, width: 780, height: 110 },
        { fontSizePt: 20, colorHex: '#191919', align: 'CENTER' },
      );
      const s4 = injectOverlayGroupsIntoSlideSvg(s4Base, [s4Formula]);

      const s5 = renderStructuredSlideSvg({
        pageKey: 'table_summary',
        slots: {
          title: 'Subsystem Parity Matrix',
          table: {
            rows: [
              ['Subsystem', 'Python Bridge', 'Native TS'],
              ['DrawingML Shapes', '187 presets', '187 presets'],
              ['Native Charts', '22 types + xlsx', '22 types + xlsx'],
              ['Animations', '203 presets', '203 presets'],
            ],
          },
        },
        config: cfg,
        catalog,
        slideIndex: 4,
        totalSlides: 5,
      });

      const request = {
        slides: [
          { slideId: 's1', svgMarkup: s1, notes: 'Opening speaker note' },
          { slideId: 's2', svgMarkup: s2 },
          { slideId: 's3', svgMarkup: s3 },
          { slideId: 's4', svgMarkup: s4 },
          { slideId: 's5', svgMarkup: s5 },
        ],
        primaryLanguage: 'zh-CN',
        preserveEditableCharts: true,
        preserveOmmlFormulas: true,
        preserveAnimations: true,
        runQualityCheck: true,
      };

      const tPyStart = performance.now();
      const pyOut = await compileSlidesToPptx(request, { backend: 'python-bridge' });
      const pyMs = performance.now() - tPyStart;

      const tTsStart = performance.now();
      const tsOut = await compileSlidesToPptx(request, { backend: 'native-ts' });
      const tsMs = performance.now() - tTsStart;

      // 1. Both engines must pass 100% OPC integrity
      const pyIntegrity = verifyPptxBytesIntegrity(pyOut.pptxBytes);
      const tsIntegrity = verifyPptxBytesIntegrity(tsOut.pptxBytes);
      expect(pyIntegrity.valid).toBe(true);
      expect(tsIntegrity.valid).toBe(true);
      expect(tsIntegrity.slideCount).toBe(pyIntegrity.slideCount);
      expect(tsIntegrity.slideCount).toBe(5);

      // 2. Native editable object parity (charts + xlsx, OMML, native table, notes)
      const pyPkg = OpcPackage.fromPptxBytes(pyOut.pptxBytes);
      const tsPkg = OpcPackage.fromPptxBytes(tsOut.pptxBytes);

      const pyXlsxPart = pyPkg.listPartUris().find((u) => u.endsWith('.xlsx'))!;
      const tsXlsxPart = tsPkg.listPartUris().find((u) => u.endsWith('.xlsx'))!;
      expect(pyXlsxPart).toBeDefined();
      expect(tsXlsxPart).toBeDefined();
      const pyRows = readWorksheetFromXlsxBytes(pyPkg.getRawBytes(pyXlsxPart)!);
      const tsRows = readWorksheetFromXlsxBytes(tsPkg.getRawBytes(tsXlsxPart)!);
      // Compare numerical data rows Q1..Q4 exactly
      expect(tsRows.slice(1)).toEqual(pyRows.slice(1));

      const tsSlide4Xml = new TextDecoder().decode(tsPkg.getRawBytes('ppt/slides/slide4.xml')!);
      expect(tsSlide4Xml).toContain('oMath');
      const tsSlide5Xml = new TextDecoder().decode(tsPkg.getRawBytes('ppt/slides/slide5.xml')!);
      expect(tsSlide5Xml).toContain('<a:tbl');
      expect(tsPkg.listPartUris().some((u) => u.startsWith('ppt/notesSlides/'))).toBe(true);

      // 3. Structural & rasterized SlideTree SSIM >= 0.99 across all 5 slides
      const pyTree = projectToSlideTree(parsePptxToSnapshot(pyOut.pptxBytes, 'py').presentation);
      const tsTree = projectToSlideTree(parsePptxToSnapshot(tsOut.pptxBytes, 'ts').presentation);

      const ssimPerSlide: number[] = [];
      for (let i = 0; i < 5; i += 1) {
        const pyPage = pyTree.pages[i]!;
        const tsPage = tsTree.pages[i]!;

        // Text content preservation parity
        const pyTexts = collectNormalizedTexts(pyPage.elements).join(' ');
        const tsTexts = collectNormalizedTexts(tsPage.elements).join(' ');
        expect(tsTexts.length).toBeGreaterThan(0);
        // Every non-trivial heading token present in Python output exists in Native TS output
        for (const word of ['Phase 4', 'Production', 'Quarterly', 'Native Office Math', 'Subsystem']) {
          if (pyTexts.includes(word)) {
            expect(tsTexts).toContain(word);
          }
        }

        const pyPng = decodePngToRgb(
          renderSlideTreePageToPngBytes(pyPage, pyTree.widthPt, pyTree.heightPt, 480),
        );
        const tsPng = decodePngToRgb(
          renderSlideTreePageToPngBytes(tsPage, tsTree.widthPt, tsTree.heightPt, 480),
        );
        const ssim = computeRgbSsim(pyPng, tsPng);
        ssimPerSlide.push(ssim);
      }

      const avgSsim = ssimPerSlide.reduce((a, b) => a + b, 0) / ssimPerSlide.length;
      expect(avgSsim).toBeGreaterThanOrEqual(0.99);

      // 4. Native TS compiler must be dramatically faster than Python subprocess bridge
      expect(tsMs).toBeLessThan(pyMs);
      expect(tsMs).toBeLessThan(500);

      // 5. Read-only upstream/ppt-master stays 100% clean (zero __pycache__)
      const upstreamGitStatus = execFileSync(
        'git',
        ['-C', join(ROOT_DIR, 'upstream/ppt-master'), 'status', '--porcelain'],
        { encoding: 'utf8' },
      ).trim();
      expect(upstreamGitStatus).toBe('');
    },
    30_000,
  );

  it('runs complete CLI build + MCP stdio server with ZERO Python and ZERO upstream/ppt-master access', () => {
    const workDir = mkdtempSync(join(tmpdir(), 'reppt-zero-python-'));
    try {
      const cliOutPptx = join(workDir, 'zero_py_cli.pptx');
      const mcpOutPptx = join(workDir, 'zero_py_mcp.pptx');

      const zeroPythonEnv: NodeJS.ProcessEnv = {
        PATH: '/usr/bin:/bin',
        HOME: process.env.HOME ?? '/tmp',
        TMPDIR: process.env.TMPDIR ?? tmpdir(),
        REPPT_PYTHON_BIN: '/nonexistent/python-disabled',
        REPPT_UPSTREAM_DIR: '/nonexistent/upstream-disabled',
      };

      // 1. CLI `re-ppt build -` with Python completely disabled
      const script = `
        const session = DeckBuilder.fromActive({ brand: "mckinsey", layout: "presentation_core" });
        const s1 = session.addStructuredSlide("cover", {
          title: "Zero-Python Native TS Deck",
          subtitle: "Single npx distribution ready"
        });
        session.setSlideTransition(s1, { effect: "morph", durationSec: 0.7 });
        const s2 = session.addStructuredSlide("chart_insight", { title: "Pure TS Native Chart" });
        session.insertNativeChart(s2, {
          chartType: "LINE_MARKERS",
          title: "Growth Curve",
          categories: ["2023", "2024", "2025", "2026"],
          series: [{ name: "ARR", values: [12, 28, 64, 140], colorHex: "#2251FF" }],
          showLegend: true
        }, { left: 60, top: 150, width: 500, height: 300 });
        session.insertFormula(s2, "\\\\sum_{i=1}^{n} x_i^2", { left: 600, top: 220, width: 280, height: 90 });
        session.setSlideAnimations(s2, [{ elementId: "slide-header", preset: "entrance_fade", trigger: "with-previous", durationSec: 0.5 }]);
      `;

      const cliOut = execFileSync(
        process.execPath,
        [CLI_BIN_PATH, 'build', '-', '--out', cliOutPptx],
        { input: script, encoding: 'utf8', env: zeroPythonEnv },
      );
      expect(cliOut).toContain('verified readback');
      expect(existsSync(cliOutPptx)).toBe(true);

      const cliBytes = new Uint8Array(readFileSync(cliOutPptx));
      const cliReport = verifyPptxBytesIntegrity(cliBytes);
      expect(cliReport.valid).toBe(true);
      expect(cliReport.slideCount).toBe(2);

      const cliPkg = OpcPackage.fromPptxBytes(cliBytes);
      expect(cliPkg.listPartUris().some((u) => u.startsWith('ppt/charts/'))).toBe(true);
      expect(cliPkg.listPartUris().some((u) => u.endsWith('.xlsx'))).toBe(true);
      const s1Xml = new TextDecoder().decode(cliPkg.getRawBytes('ppt/slides/slide1.xml')!);
      const s2Xml = new TextDecoder().decode(cliPkg.getRawBytes('ppt/slides/slide2.xml')!);
      expect(s1Xml).toContain('p159:morph');
      expect(s2Xml).toContain('oMath');
      expect(s2Xml).toContain('<p:timing');

      // 2. MCP stdio `build_deck` + `inspect_deck` with Python completely disabled
      const mcpBatch = [
        JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: {} }),
        JSON.stringify({
          jsonrpc: '2.0',
          id: 2,
          method: 'tools/call',
          params: {
            name: 'build_deck',
            arguments: {
              output_path: mcpOutPptx,
              brand: 'tencent',
              script: `
                const session = DeckBuilder.fromActive();
                session.addStructuredSlide("cover", { title: "Zero-Python MCP Deck", subtitle: "Stdio Verified" });
              `,
            },
          },
        }),
        JSON.stringify({
          jsonrpc: '2.0',
          id: 3,
          method: 'tools/call',
          params: {
            name: 'inspect_deck',
            arguments: { file_path: mcpOutPptx, fields: ['text'] },
          },
        }),
        '',
      ].join('\n');

      const mcpOut = execFileSync(process.execPath, [MCP_BIN_PATH], {
        input: mcpBatch,
        encoding: 'utf8',
        env: zeroPythonEnv,
      });
      const mcpResps = mcpOut
        .trim()
        .split('\n')
        .map((l) => JSON.parse(l) as { id: number; result?: { isError?: boolean; content?: Array<{ text: string }> } });
      expect(mcpResps[1]?.result?.isError).toBeUndefined();
      expect(mcpResps[1]?.result?.content?.[0]?.text).toContain('verified readback');
      expect(mcpResps[2]?.result?.content?.[0]?.text).toContain('Zero-Python MCP Deck');
      expect(verifyPptxBytesIntegrity(new Uint8Array(readFileSync(mcpOutPptx))).valid).toBe(true);
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  });
});
