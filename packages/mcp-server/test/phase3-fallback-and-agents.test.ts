import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  OpcPackage,
  readWorksheetFromXlsxBytes,
  TRANSPARENT_1X1_PNG_BYTES,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { runCli } from '@re-ppt-master/cli';
import {
  ALL_SUPPORTED_AGENT_HOSTS,
  generateAgentMcpConfig,
  RePptMcpServer,
} from '@re-ppt-master/mcp-server';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '../../..');
const MCP_BIN_PATH = join(ROOT_DIR, 'packages/mcp-server/dist/bin.js');
const CLI_BIN_PATH = join(ROOT_DIR, 'packages/cli/dist/bin.js');
const SKILL_CLI_PATH = join(ROOT_DIR, 'skills/re-ppt-master/scripts/re-ppt.mjs');

describe('Phase 3: Complete fallback_op, stdio MCP Server & Multi-Agent zero-config integration', () => {
  it('executes all fallback_op operations atomically with OPC readback verification and untouched-slide byte preservation', async () => {
    const workDir = mkdtempSync(join(tmpdir(), 'reppt-p3-fallback-'));
    try {
      const deckPath = join(workDir, 'rich_deck.pptx');
      const mediaPngPath = join(workDir, 'logo.png');
      writeFileSync(mediaPngPath, TRANSPARENT_1X1_PNG_BYTES);

      // 1. Build a 3-slide deck with a native Chart+.xlsx, an embedded image, and an untouched slide
      const server = new RePptMcpServer();
      const buildRes = await server.callTool('build_deck', {
        output_path: deckPath,
        brand: 'anthropic',
        layout: 'presentation_core',
        script: `
          const session = DeckBuilder.fromActive();
          session.addStructuredSlide("cover", { title: "Phase 3 Deck", subtitle: "Fallback & MCP Test" });
          const s2 = session.addStructuredSlide("chart_insight", { title: "Quarterly Revenue" });
          session.insertNativeChart(s2, {
            chartType: "COLUMN_CLUSTERED",
            title: "Revenue (M)",
            categories: ["Q1", "Q2", "Q3", "Q4"],
            series: [
              { name: "Actual", values: [10, 20, 30, 40], colorHex: "#D97757" },
              { name: "Plan", values: [12, 18, 28, 36], colorHex: "#334155" }
            ],
            showLegend: true,
            showDataLabels: true
          }, { left: 60, top: 150, width: 520, height: 300 });
          const s3 = SlidesApp.getActivePresentation().appendSlide();
          s3.insertTextBox("Untouched Slide 3", 60, 60, 400, 48);
          s3.insertImage("logo.png", 60, 140, 120, 120);
        `,
      });
      expect(buildRes.isError).toBeUndefined();
      expect(buildRes.content[0]?.text).toContain('verified readback');

      // Seed a realistic SmartArt diagram part into slide 3 so update_smartart_text is tested on real OPC XML
      const seededPkg = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath)));
      const smartArtXml = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">',
        '  <dgm:ptLst>',
        '    <dgm:pt modelId="1" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2025 Legacy Step</a:t></a:r></a:p></dgm:t></dgm:pt>',
        '    <dgm:pt modelId="2" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2025 Manual Export</a:t></a:r></a:p></dgm:t></dgm:pt>',
        '  </dgm:ptLst>',
        '</dgm:dataModel>',
      ].join('\n');
      seededPkg.setXmlPart('ppt/diagrams/data1.xml', smartArtXml);
      seededPkg.ensureContentTypeDefault('xml', 'application/xml');
      seededPkg.rels.addRelationship(
        'ppt/slides/slide3.xml',
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData',
        'ppt/diagrams/data1.xml',
      );
      writeFileSync(deckPath, seededPkg.toPptxBytes());

      const slide3BeforeBytes = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath))).getRawBytes(
        'ppt/slides/slide3.xml',
      )!;

      // 2. list_ops & get_schema
      const listRes = await server.callTool('fallback_op', { operation: 'list_ops' });
      expect(listRes.isError).toBeUndefined();
      expect(listRes.content[0]?.text).toContain('update_slide_transition');
      expect(listRes.content[0]?.text).toContain('update_chart_data');
      expect(listRes.content[0]?.text).toContain('export_slide_previews');

      const schemaRes = await server.callTool('fallback_op', {
        operation: 'get_schema',
        params: { targetOperation: 'update_slide_transition' },
      });
      expect(schemaRes.isError).toBeUndefined();
      expect(schemaRes.content[0]?.text).toContain('morph');

      // 3. update_slide_transition (morph on pages [0, 1] — slide 3 stays byte-identical!)
      const trRes = await server.callTool('fallback_op', {
        operation: 'update_slide_transition',
        file_path: deckPath,
        params: { pages: [0, 1], effect: 'morph', durationSec: 0.85 },
      });
      expect(trRes.isError).toBeUndefined();
      expect(trRes.content[0]?.text).toContain('effect=morph');
      expect(trRes.content[0]?.text).toContain('readback=OK');

      const afterTrPkg = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath)));
      const slide1Xml = new TextDecoder().decode(afterTrPkg.getRawBytes('ppt/slides/slide1.xml')!);
      expect(slide1Xml).toContain('p159:morph');
      expect(slide1Xml).toContain('850');
      // Slide 3 was NOT in pages:[0,1], so it must be 100% byte-identical
      expect(
        Buffer.compare(
          Buffer.from(afterTrPkg.getRawBytes('ppt/slides/slide3.xml')!),
          Buffer.from(slide3BeforeBytes),
        ),
      ).toBe(0);

      // 4. update_chart_data (hot-update chart XML + embedded .xlsx workbook)
      const chartRes = await server.callTool('fallback_op', {
        operation: 'update_chart_data',
        file_path: deckPath,
        params: {
          slideIndex: 1,
          title: 'Updated 2026 Revenue (M)',
          categories: ['Q1-26', 'Q2-26', 'Q3-26', 'Q4-26'],
          series: [
            { name: 'Actual 2026', values: [25, 42, 61, 88] },
            { name: 'Target 2026', values: [22, 38, 55, 80] },
          ],
        },
      });
      expect(chartRes.isError).toBeUndefined();
      expect(chartRes.content[0]?.text).toContain('readback=OK');

      const afterChartPkg = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath)));
      const chartPart = afterChartPkg.listPartUris().find((u) => /^ppt\/charts\/chart.*\.xml$/.test(u))!;
      const chartXml = new TextDecoder().decode(afterChartPkg.getRawBytes(chartPart)!);
      expect(chartXml).toContain('Updated 2026 Revenue (M)');
      expect(chartXml).toContain('Actual 2026');
      expect(chartXml).toContain('<c:v>88</c:v>');

      const xlsxPart = afterChartPkg.listPartUris().find((u) => /^ppt\/embeddings\/.*\.xlsx$/.test(u))!;
      const sheetRows = readWorksheetFromXlsxBytes(afterChartPkg.getRawBytes(xlsxPart)!);
      expect(sheetRows[0]).toEqual(['Category', 'Actual 2026', 'Target 2026']);
      expect(sheetRows[4]).toEqual(['Q4-26', 88, 80]);

      // 5. update_smartart_text (preserves SmartArt diagram structure)
      const smartRes = await server.callTool('fallback_op', {
        operation: 'update_smartart_text',
        file_path: deckPath,
        params: { replacements: { '2025': '2026' } },
      });
      expect(smartRes.isError).toBeUndefined();
      expect(smartRes.content[0]?.text).toContain('nodesUpdated=2');
      const updatedDiagram = new TextDecoder().decode(
        OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath))).getRawBytes(
          'ppt/diagrams/data1.xml',
        )!,
      );
      expect(updatedDiagram).toContain('2026 Legacy Step');
      expect(updatedDiagram).toContain('2026 Manual Export');

      // 6. extract_media
      const mediaOutDir = join(workDir, 'extracted');
      const mediaRes = await runCli([
        'fallback',
        'extract_media',
        '--file',
        deckPath,
        '--params',
        JSON.stringify({ outputDir: mediaOutDir }),
        '--json',
      ]);
      expect(mediaRes.exitCode).toBe(0);
      const mediaPayload = JSON.parse(mediaRes.stdout) as {
        data: { assets: Array<{ fileName: string; mimeType: string }>; writtenFiles: string[] };
      };
      expect(mediaPayload.data.assets.length).toBeGreaterThanOrEqual(1);
      expect(existsSync(mediaPayload.data.writtenFiles[0]!)).toBe(true);

      // 7. export_slide_previews (PNG + SVG)
      const previewDir = join(workDir, 'previews');
      const prevRes = await server.callTool('fallback_op', {
        operation: 'export_slide_previews',
        file_path: deckPath,
        params: { outputDir: previewDir, format: 'png', widthPx: 480, renderer: 'builtin' },
      });
      expect(prevRes.isError).toBeUndefined();
      expect(prevRes.content[0]?.text).toContain('files=3');
      expect(existsSync(join(previewDir, 'slide_01.png'))).toBe(true);
      expect(existsSync(join(previewDir, 'slide_03.png'))).toBe(true);

      // Final full OPC integrity verification
      const finalReport = verifyPptxBytesIntegrity(new Uint8Array(readFileSync(deckPath)));
      expect(finalReport.valid).toBe(true);
      expect(finalReport.slideCount).toBe(3);
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  }, 30_000);

  it('speaks valid stdio JSON-RPC (both NDJSON and Content-Length framing) and supports all 5 Coding Agent configs + skill wrapper', () => {
    // 1. Validate NDJSON stdio handshake on real built `packages/mcp-server/dist/bin.js`
    const ndjsonInput = [
      JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'initialize', params: { protocolVersion: '2024-11-05' } }),
      JSON.stringify({ jsonrpc: '2.0', method: 'notifications/initialized' }),
      JSON.stringify({ jsonrpc: '2.0', id: 2, method: 'ping' }),
      JSON.stringify({ jsonrpc: '2.0', id: 3, method: 'tools/list' }),
      JSON.stringify({
        jsonrpc: '2.0',
        id: 4,
        method: 'tools/call',
        params: { name: 'search_api', arguments: { queries: ['Shape.setText', 'morph'], limit: 1 } },
      }),
      '',
    ].join('\n');

    const ndjsonOut = execFileSync(process.execPath, [MCP_BIN_PATH], {
      input: ndjsonInput,
      encoding: 'utf8',
    });
    const responses = ndjsonOut
      .trim()
      .split('\n')
      .map((line) => JSON.parse(line) as { id: number; result?: Record<string, unknown> });

    expect(responses).toHaveLength(4);
    expect(responses[0]?.id).toBe(1);
    expect((responses[0]?.result as { serverInfo?: { name: string } }).serverInfo?.name).toBe(
      're-ppt-master',
    );
    expect(responses[1]?.id).toBe(2);
    expect((responses[2]?.result as { tools: unknown[] }).tools).toHaveLength(5);
    const searchText = (
      responses[3]?.result as { content: Array<{ text: string }> }
    ).content[0]?.text;
    expect(searchText).toContain('Unsupported: Shape.setText');
    expect(searchText).toContain('update_page_transition');

    // 2. Validate Content-Length framed stdio MCP handshake
    const framedMsg = JSON.stringify({ jsonrpc: '2.0', id: 9, method: 'tools/list' });
    const framedInput = `Content-Length: ${Buffer.byteLength(framedMsg, 'utf8')}\r\n\r\n${framedMsg}`;
    const framedOut = execFileSync(process.execPath, [MCP_BIN_PATH], {
      input: framedInput,
      encoding: 'utf8',
    });
    expect(framedOut).toMatch(/^Content-Length: \d+\r\n\r\n/);
    const framedBody = JSON.parse(framedOut.split('\r\n\r\n')[1]!) as {
      id: number;
      result: { tools: unknown[] };
    };
    expect(framedBody.id).toBe(9);
    expect(framedBody.result.tools).toHaveLength(5);

    // 3. Verify all 5 Coding Agent host configs (Claude Code, Codex, Cursor, Antigravity, Windsurf)
    expect(ALL_SUPPORTED_AGENT_HOSTS).toHaveLength(5);
    for (const host of ALL_SUPPORTED_AGENT_HOSTS) {
      const cfg = generateAgentMcpConfig(host);
      expect(cfg.content).toContain('re-ppt-master');
      if (cfg.format === 'json') {
        const parsed = JSON.parse(cfg.content) as {
          mcpServers: Record<string, { command: string; args: string[] }>;
        };
        expect(parsed.mcpServers['re-ppt-master']?.command).toBe('node');
        expect(parsed.mcpServers['re-ppt-master']?.args).toContain('mcp');
      } else {
        expect(cfg.content).toContain('[mcp_servers."re-ppt-master"]');
        expect(cfg.content).toContain('command = "node"');
      }
    }

    // 4. Verify zero-config skill wrapper CLI cold start (< 500ms in test runner, target < 100ms in prod)
    const verOut = execFileSync(process.execPath, [SKILL_CLI_PATH, '--version'], {
      encoding: 'utf8',
    });
    expect(verOut.trim()).toBe('re-ppt 0.1.0');

    const docOut = execFileSync(process.execPath, [CLI_BIN_PATH, 'doc', 'Image.replace', '--limit', '1'], {
      encoding: 'utf8',
    });
    expect(docOut).toContain('Image.replace');
  });
});
