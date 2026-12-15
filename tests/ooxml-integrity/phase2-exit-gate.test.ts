import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { deflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import {
  OpcPackage,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const CLI_BIN_PATH = join(ROOT_DIR, 'packages/cli/dist/bin.js');

function crc32(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i]!;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeSolidRgbPng(width: number, height: number, rgb: [number, number, number]): Uint8Array {
  const signature = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const makeChunk = (type: string, data: Buffer): Buffer => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  };

  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8; // bit depth
  ihdr[9] = 2; // truecolor RGB

  const rowLen = 1 + width * 3;
  const raw = Buffer.alloc(rowLen * height);
  for (let y = 0; y < height; y += 1) {
    const rowStart = y * rowLen;
    raw[rowStart] = 0;
    for (let x = 0; x < width; x += 1) {
      const px = rowStart + 1 + x * 3;
      raw[px] = rgb[0];
      raw[px + 1] = rgb[1];
      raw[px + 2] = rgb[2];
    }
  }
  const idat = deflateSync(raw);
  return new Uint8Array(
    Buffer.concat([
      signature,
      makeChunk('IHDR', ihdr),
      makeChunk('IDAT', idat),
      makeChunk('IEND', Buffer.alloc(0)),
    ]),
  );
}

describe('Phase 2 Exit Gate: 10-slide single-command build & Track-A + Track-B hybrid composition', () => {
  it(
    'builds a 10-slide Anthropic executive PPTX with native editable charts+.xlsx, OMML formula, merged native table, center-cropped image, and SVG fragment in a single `re-ppt build -` call',
    () => {
      const workDir = mkdtempSync(join(tmpdir(), 'reppt-phase2-gate-'));
      try {
        const outPptx = join(workDir, 'executive_10slides.pptx');
        // Write a real 400x200 (2:1 wide) PNG into the whitelisted output directory
        const bannerPngPath = join(workDir, 'banner_2to1.png');
        writeFileSync(bannerPngPath, makeSolidRgbPng(400, 200, [217, 119, 87]));

        const buildScript = `
          const brands = TemplateRegistry.list("brand");
          const anthropic = TemplateRegistry.inspectTemplate("brand", "anthropic");
          console.log("brands=" + brands.length + ",accent=" + (anthropic.palette && anthropic.palette.primary));

          const session = DeckBuilder.fromActive({ brand: "anthropic", layout: "presentation_core" });
          const prs = SlidesApp.getActivePresentation();

          // Slides 1..9: Track-B structured & native object slides
          const s1 = session.addStructuredSlide("cover", {
            title: "2026 AI Agent Infrastructure Review",
            subtitle: "PTC + Slide Script Native OOXML Engine",
            meta: "Q4 Board Briefing"
          }, { notes: "Executive opening note for slide 1" });

          session.addStructuredSlide("section", {
            sectionNumber: "01",
            title: "Performance & Throughput Metrics",
            subtitle: "End-to-end latency & token efficiency"
          });

          session.addStructuredSlide("kpi_dashboard", {
            title: "Core Production KPIs",
            kpi1: { value: "62%", label: "Latency Drop", subtext: "vs legacy workflow" },
            kpi2: { value: "78%", label: "Token Reduction", subtext: "zero full-doc injection" },
            kpi3: { value: "100%", label: "Lossless Fidelity", subtext: "untouched XML byte-exact" }
          });

          const s4 = session.addStructuredSlide("chart_insight", {
            title: "Quarterly Cluster Throughput (k RPS)",
            takeaway: "Native double-clickable chart backed by embedded Excel workbook"
          });
          session.insertNativeChart(s4, {
            chartType: "COLUMN_CLUSTERED",
            title: "Cluster Throughput",
            categories: ["Q1", "Q2", "Q3", "Q4"],
            series: [
              { name: "PTC Engine", values: [120, 185, 240, 310], colorHex: "#D97757" },
              { name: "Legacy Baseline", values: [65, 72, 80, 88], colorHex: "#64748B" }
            ],
            showLegend: true,
            showDataLabels: true
          }, { left: 56, top: 150, width: 520, height: 320 });

          const s5 = session.addStructuredSlide("data_story", {
            title: "Scaled Dot-Product Attention & Speedup Law",
            body: "Compiled offline directly into native PowerPoint Office Math (OMML)"
          });
          session.insertFormula(
            s5,
            "\\\\text{Attention}(Q,K,V) = \\\\text{softmax}\\\\left(\\\\frac{QK^T}{\\\\sqrt{d_k}}\\\\right)V",
            { left: 80, top: 220, width: 800, height: 120 },
            { fontSizePt: 22, colorHex: "#141413", align: "CENTER" }
          );

          session.addStructuredSlide("comparison", {
            title: "Architecture Comparison",
            leftTitle: "Legacy Roundtrip",
            leftItems: ["37 markdown docs injected", "20+ tool turns per deck", "pptx -> svg -> pptx loss"],
            rightTitle: "PTC + Slide Script",
            rightItems: ["103-line SKILL.md + AST doc", "Single stdin script commit", "Byte-exact W3C DOM mutation"]
          });

          session.addStructuredSlide("three_card", {
            title: "Four-Layer Isolation Guarantees",
            card1: { title: "Layer 2 API", text: "Zero external dependencies, pure pt units" },
            card2: { title: "Layer 3 Dual Engine", text: "Lossless OOXML DOM + PythonBridge SVG" },
            card3: { title: "Layer 4 Sandbox", text: "QuickJS-ng WASM + Poisoned Workspace Lock" }
          });

          session.addStructuredSlide("timeline", {
            title: "Rollout Milestones",
            step1: { title: "Phase 0", text: "ADR & 8-package scaffold" },
            step2: { title: "Phase 1", text: "SlideTree + QuickJS + OOXML DOM" },
            step3: { title: "Phase 2", text: "Image/Table + PythonBridge + Templates" }
          });

          session.addStructuredSlide("closing", {
            title: "Ready for Enterprise Agent Deployment",
            subtitle: "CLI · 5-Tool Code Mode MCP · Universal Skill"
          });

          // Slide 10: Hybrid Track-A SlidesApp native merged Table + center-cropped Image.replace + local SVG badge
          const s10 = prs.appendSlide();
          s10.insertTextBox("Hybrid Track-A Matrix & Center-Cropped Media", 48, 32, 620, 48)
             .getText().getTextStyle().setFontSize(26).setBold(true).setForegroundColor("#141413");

          const sqImg = s10.insertImage("banner_2to1.png", 720, 120, 180, 180);
          sqImg.setAltTitle("Executive Hero Visual").replace("banner_2to1.png", true);

          const tbl = s10.insertTable(4, 3, 48, 120, 640, 260);
          const head = tbl.mergeCells(0, 0, 1, 3);
          head.setFillColor("#141413").getText().setText("Subsystem SLA & Memory Footprint");
          head.getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
          tbl.getCell(1, 0).getText().setText("QuickJS Sandbox");
          tbl.getCell(1, 1).getText().setText("64 MB cap");
          tbl.getCell(1, 2).getText().setText("PASS");
          tbl.getCell(2, 0).getText().setText("AST Doc Search");
          tbl.getCell(2, 1).getText().setText("0.16 ms/query");
          tbl.getCell(2, 2).getText().setText("PASS");
          tbl.getCell(3, 0).getText().setText("OPC Readback");
          tbl.getCell(3, 1).getText().setText("0 dangling rIds");
          tbl.getCell(3, 2).getText().setText("PASS");

          s10.insertSvgFragment(
            '<svg viewBox="0 0 180 44"><rect x="0" y="0" width="180" height="44" rx="10" fill="#D97757"/><text x="90" y="28" font-size="16" font-weight="bold" fill="#FFFFFF" text-anchor="middle">PHASE 2 READY</text></svg>',
            720, 32, 180, 44
          );
        `;

        const stdout = execFileSync(
          process.execPath,
          [CLI_BIN_PATH, 'build', '-', '--out', outPptx, '--brand', 'anthropic'],
          { input: buildScript, encoding: 'utf8' },
        );
        expect(stdout).toContain('verified readback');
        expect(stdout).toContain('brands=21');

        const pptxBytes = new Uint8Array(readFileSync(outPptx));
        const report = verifyPptxBytesIntegrity(pptxBytes);
        expect(report.valid).toBe(true);
        expect(report.slideCount).toBe(10);
        expect(report.danglingRelationshipIds).toEqual([]);
        expect(report.duplicateShapeIds).toEqual([]);

        const pkg = OpcPackage.fromPptxBytes(pptxBytes);
        const parts = pkg.listPartUris();
        // Native chart + embedded Excel workbook exist!
        expect(parts.some((p) => /^ppt\/charts\/chart.*\.xml$/.test(p))).toBe(true);
        expect(parts.some((p) => /^ppt\/embeddings\/.*\.xlsx$/.test(p))).toBe(true);

        // Native Office Math OMML exists on Slide 5!
        const slide5Xml = new TextDecoder().decode(pkg.getRawBytes('ppt/slides/slide5.xml')!);
        expect(slide5Xml).toContain('oMath');

        // Native merged Table + 25% left/right center-cropped Image + grafted SVG fragment exist on Slide 10!
        const slide10Xml = new TextDecoder().decode(pkg.getRawBytes('ppt/slides/slide10.xml')!);
        expect(slide10Xml).toContain('gridSpan="3"');
        expect(slide10Xml).toContain('l="25000"');
        expect(slide10Xml).toContain('r="25000"');
        expect(slide10Xml).toContain('PHASE 2 READY');

        // CLI `inspect --pages 9 --fields table` shows exact merged topology
        const tableSlice = execFileSync(
          process.execPath,
          [CLI_BIN_PATH, 'inspect', outPptx, '--pages', '9', '--fields', 'table'],
          { encoding: 'utf8' },
        );
        expect(tableSlice).toContain('span=1x3');
        expect(tableSlice).toContain('->[0,0]');
        expect(tableSlice).toContain('Subsystem SLA & Memory Footprint');
      } finally {
        rmSync(workDir, { recursive: true, force: true });
      }
    },
    30_000,
  );
});
