#!/usr/bin/env node
/**
 * End-to-end PPTX generation, lossless edit, OPC integrity, and headless LibreOffice
 * (soffice -> PDF -> pdftoppm PNG) render verification script.
 *
 * Flags:
 *   --require-soffice   Exit 1 if `soffice` or `pdftoppm` is not installed.
 */
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import {
  accessSync,
  constants as fsConstants,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, delimiter, dirname, extname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const CLI_BIN = join(ROOT_DIR, 'packages/cli/dist/bin.js');
const ADAPTER_DIST = join(ROOT_DIR, 'packages/adapter-ooxml/dist/index.js');

const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

const args = new Set(process.argv.slice(2));
const requireSoffice = args.has('--require-soffice');
for (const arg of args) {
  if (arg !== '--require-soffice') {
    console.error(`[fail] Unknown argument: ${arg}`);
    process.exit(1);
  }
}

function assert(condition, message) {
  if (!condition) {
    throw new Error(message);
  }
}

function findExecutable(name) {
  const pathEnv = process.env.PATH ?? '';
  for (const dir of pathEnv.split(delimiter)) {
    if (!dir) continue;
    const candidate = join(dir, name);
    try {
      accessSync(candidate, fsConstants.X_OK);
      if (statSync(candidate).isFile()) {
        return candidate;
      }
    } catch {
      // continue searching PATH
    }
  }
  return null;
}

function sha256Hex(bytes) {
  return createHash('sha256').update(bytes).digest('hex');
}

function findDisallowedTempFiles(dir, found = []) {
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) {
      findDisallowedTempFiles(full, found);
    } else if (entry.name.endsWith('.js') || entry.name.endsWith('.svg')) {
      found.push(full);
    }
  }
  return found;
}

function runCommand(cmd, cmdArgs, options = {}) {
  const result = spawnSync(cmd, cmdArgs, {
    encoding: 'utf8',
    ...options,
  });
  if (result.error) {
    throw new Error(`Failed to execute ${cmd}: ${result.error.message}`);
  }
  if (result.status !== 0) {
    const stderr = (result.stderr ?? '').trim();
    const stdout = (result.stdout ?? '').trim();
    throw new Error(
      `${cmd} ${cmdArgs.join(' ')} exited with code ${result.status}` +
        (stderr ? `\nstderr: ${stderr}` : '') +
        (stdout ? `\nstdout: ${stdout}` : ''),
    );
  }
  return result;
}

function readSlideXmlTexts(pkg) {
  const decoder = new TextDecoder();
  const texts = new Map();
  for (const uri of pkg.listPartUris()) {
    if (/^ppt\/slides\/slide\d+\.xml$/i.test(uri)) {
      const bytes = pkg.getRawBytes(uri);
      if (bytes) {
        texts.set(uri, decoder.decode(bytes));
      }
    }
  }
  return texts;
}

function countOccurrences(haystack, needle) {
  if (!needle) return 0;
  let count = 0;
  let idx = 0;
  while ((idx = haystack.indexOf(needle, idx)) !== -1) {
    count += 1;
    idx += needle.length;
  }
  return count;
}

async function main() {
  assert(existsSync(CLI_BIN), `Missing built CLI binary: ${CLI_BIN}. Run \`pnpm build\` first.`);
  assert(
    existsSync(ADAPTER_DIST),
    `Missing built adapter-ooxml dist: ${ADAPTER_DIST}. Run \`pnpm build\` first.`,
  );

  const { OpcPackage, verifyPptxBytesIntegrity } = await import(pathToFileURL(ADAPTER_DIST).href);

  const zeroPythonEnv = {
    ...process.env,
    REPPT_PYTHON_BIN: process.env.REPPT_PYTHON_BIN || '/nonexistent/python-disabled',
    REPPT_UPSTREAM_DIR: process.env.REPPT_UPSTREAM_DIR || '/nonexistent/upstream-disabled',
  };

  const workDir = mkdtempSync(join(tmpdir(), 'reppt-verify-lo-'));
  try {
    const generatedPath = join(workDir, 'generated.pptx');
    const editedPath = join(workDir, 'edited.pptx');

    // 1. Generate 4-slide deck (cover + KPI + native chart + OMML formula + notes) via stdin
    const buildScript = `
const session = DeckBuilder.fromActive({
  canvas: "ppt169",
  brand: "anthropic",
  layout: "presentation_core",
});

session.addStructuredSlide(
  "cover",
  {
    title: "2025 Q4 Runtime Render Verification",
    subtitle: "PTC + Native DrawingML Zero-Python Engine",
    meta: "CI Verification Deck",
  },
  { notes: "Speaker note: cover slide for 2025 Q4 verification." }
);

session.addStructuredSlide(
  "kpi_dashboard",
  {
    title: "Core Reliability KPIs",
    kpi1: { value: "99.98%", label: "OPC Validity", subtext: "auto readback" },
    kpi2: { value: "0", label: "Temp Scripts", subtext: "inline stdin" },
    kpi3: { value: "100%", label: "Zero Python", subtext: "pure TS runtime" },
  },
  { notes: "Speaker note: KPI overview." }
);

const chartSlide = session.addStructuredSlide(
  "chart_insight",
  {
    title: "Quarterly Throughput (k RPS)",
    takeaway: "Native clustered column chart backed by embedded Excel workbook.",
  },
  { notes: "Speaker note: native chart slide." }
);
session.insertNativeChart(
  chartSlide,
  {
    chartType: "COLUMN_CLUSTERED",
    title: "Throughput",
    categories: ["Q1", "Q2", "Q3", "Q4"],
    series: [
      { name: "PTC Engine", values: [120, 185, 260, 390], colorHex: "#D97757" },
      { name: "Baseline", values: [60, 72, 84, 96], colorHex: "#64748B" },
    ],
    showLegend: true,
    showDataLabels: true,
  },
  { left: 56, top: 150, width: 520, height: 310 }
);

const formulaSlide = session.addStructuredSlide(
  "data_story",
  {
    title: "Scaling Law & Native OMML",
    body: "Compiled offline directly into editable Office Math (OMML).",
  },
  { notes: "Speaker note: OMML formula slide." }
);
session.insertFormula(
  formulaSlide,
  "\\\\text{Speedup} = \\\\frac{T_{\\\\text{legacy}}}{T_{\\\\text{PTC}}} \\\\ge 2.4\\\\times",
  { left: 80, top: 220, width: 800, height: 110 },
  { fontSizePt: 22, colorHex: "#141413", align: "CENTER" }
);
`;

    runCommand(process.execPath, [CLI_BIN, 'build', '-', '--out', generatedPath], {
      input: buildScript,
      env: zeroPythonEnv,
      timeout: 60_000,
    });

    const genBytes = new Uint8Array(readFileSync(generatedPath));
    assert(genBytes.byteLength > 0, 'generated.pptx is empty.');
    const genReport = verifyPptxBytesIntegrity(genBytes);
    assert(genReport.valid, `generated.pptx failed OPC integrity: ${JSON.stringify(genReport)}`);
    assert(
      genReport.slideCount === 4,
      `generated.pptx expected 4 slides, got ${genReport.slideCount}.`,
    );

    const genPkg = OpcPackage.fromPptxBytes(genBytes);
    const genParts = genPkg.listPartUris();
    assert(
      genParts.some((u) => /^ppt\/charts\/[^/]+\.xml$/i.test(u)),
      'generated.pptx missing native chart XML part.',
    );
    assert(
      genParts.some((u) => /^ppt\/embeddings\/.+\.xlsx$/i.test(u)),
      'generated.pptx missing embedded .xlsx workbook for chart.',
    );
    assert(
      genParts.some((u) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(u)),
      'generated.pptx missing speaker notesSlide part.',
    );

    const genSlideXml = readSlideXmlTexts(genPkg);
    const genAllSlideXml = [...genSlideXml.values()].join('\n');
    assert(genAllSlideXml.includes('m:oMath'), 'generated.pptx missing native OMML <m:oMath>.');
    assert(
      countOccurrences(genAllSlideXml, '2025 Q4') >= 1,
      'generated.pptx missing expected "2025 Q4" text on cover slide.',
    );
    const untouchedGenSlide4 = genPkg.getRawBytes('ppt/slides/slide4.xml');
    assert(untouchedGenSlide4, 'generated.pptx missing ppt/slides/slide4.xml.');
    const untouchedSlide4Hash = sha256Hex(untouchedGenSlide4);

    console.log(
      `[ok] generated.pptx: ${genReport.slideCount} slides, ${genBytes.byteLength} bytes, OPC valid (chart, xlsx, OMML, notes).`,
    );

    // 2. Edit the generated .pptx into edited.pptx via stdin (lossless text replacement + badge + notes)
    const editScript = `
const prs = SlidesApp.getActivePresentation();
prs.replaceAllText("2025 Q4", "2026 Q1");
const s0 = prs.getSlides()[0];
const badge = s0.insertTextBox("VERIFIED: 2026 Q1", 60, 440, 260, 40);
badge.getText().getTextStyle().setFontSize(14).setForegroundColor("#1E293B");
badge.getText().getRange(0, 9).getTextStyle().setBold(true).setForegroundColor("#15803D");
prs.getSlides()[1].getNotesPage().getSpeakerNotesShape().getText().setText("Updated KPI note for 2026 Q1.");
`;

    runCommand(
      process.execPath,
      [CLI_BIN, 'exec', '-', '--file', generatedPath, '--out', editedPath],
      {
        input: editScript,
        env: zeroPythonEnv,
        timeout: 60_000,
      },
    );

    const editBytes = new Uint8Array(readFileSync(editedPath));
    assert(editBytes.byteLength > 0, 'edited.pptx is empty.');
    const editReport = verifyPptxBytesIntegrity(editBytes);
    assert(editReport.valid, `edited.pptx failed OPC integrity: ${JSON.stringify(editReport)}`);
    assert(
      editReport.slideCount === 4,
      `edited.pptx expected 4 slides, got ${editReport.slideCount}.`,
    );

    const editPkg = OpcPackage.fromPptxBytes(editBytes);
    const editParts = editPkg.listPartUris();
    assert(
      editParts.some((u) => /^ppt\/charts\/[^/]+\.xml$/i.test(u)),
      'edited.pptx lost native chart XML part.',
    );
    assert(
      editParts.some((u) => /^ppt\/embeddings\/.+\.xlsx$/i.test(u)),
      'edited.pptx lost embedded .xlsx workbook.',
    );
    const editSlideXml = readSlideXmlTexts(editPkg);
    const editAllSlideXml = [...editSlideXml.values()].join('\n');
    assert(editAllSlideXml.includes('m:oMath'), 'edited.pptx lost native OMML <m:oMath>.');
    assert(
      countOccurrences(editAllSlideXml, '2025 Q4') === 0,
      'edited.pptx still contains "2025 Q4" after replaceAllText.',
    );
    assert(
      countOccurrences(editAllSlideXml, '2026 Q1') >= 2,
      'edited.pptx missing expected "2026 Q1" replacement and badge.',
    );
    const untouchedEditSlide4 = editPkg.getRawBytes('ppt/slides/slide4.xml');
    assert(untouchedEditSlide4, 'edited.pptx missing ppt/slides/slide4.xml.');
    assert(
      sha256Hex(untouchedEditSlide4) === untouchedSlide4Hash,
      'edited.pptx unexpectedly mutated untouched ppt/slides/slide4.xml.',
    );

    console.log(
      `[ok] edited.pptx: ${editReport.slideCount} slides, ${editBytes.byteLength} bytes, OPC valid, slide4.xml byte-exact.`,
    );

    const strayBeforeRender = findDisallowedTempFiles(workDir);
    assert(
      strayBeforeRender.length === 0,
      `Unexpected temp .js/.svg files left behind: ${strayBeforeRender.join(', ')}`,
    );

    // 3. Headless LibreOffice + pdftoppm rasterization
    const sofficeBin = findExecutable('soffice');
    const pdftoppmBin = findExecutable('pdftoppm');
    const missing = [];
    if (!sofficeBin) missing.push('soffice');
    if (!pdftoppmBin) missing.push('pdftoppm');

    if (missing.length > 0) {
      console.log(
        `[skip] LibreOffice headless render skipped: missing ${missing.join(', ')} in PATH. PPTX generation, edit & OPC checks passed.`,
      );
      if (requireSoffice) {
        console.error('[fail] --require-soffice is set; failing because required render binaries are missing.');
        process.exitCode = 1;
      }
      return;
    }

    const targets = [
      { pptxPath: generatedPath, expectedPages: 4 },
      { pptxPath: editedPath, expectedPages: 4 },
    ];

    for (const { pptxPath, expectedPages } of targets) {
      const stem = basename(pptxPath, extname(pptxPath));
      const renderDir = join(workDir, `render-${stem}`);
      const profileDir = join(workDir, `lo-profile-${stem}`);
      const homeDir = join(workDir, `lo-home-${stem}`);
      mkdirSync(renderDir, { recursive: true });
      mkdirSync(profileDir, { recursive: true });
      mkdirSync(homeDir, { recursive: true });

      runCommand(
        sofficeBin,
        [
          '--headless',
          '--nologo',
          '--nodefault',
          '--norestore',
          '--nolockcheck',
          `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
          '--convert-to',
          'pdf',
          '--outdir',
          renderDir,
          pptxPath,
        ],
        {
          env: { ...zeroPythonEnv, HOME: homeDir },
          timeout: 120_000,
        },
      );

      const pdfPath = join(renderDir, `${stem}.pdf`);
      assert(existsSync(pdfPath), `LibreOffice did not produce expected PDF: ${pdfPath}`);
      const pdfSize = statSync(pdfPath).size;
      assert(pdfSize > 0, `Rendered PDF is empty: ${pdfPath}`);

      const pngPrefix = join(renderDir, 'page');
      runCommand(pdftoppmBin, ['-png', '-r', '100', pdfPath, pngPrefix], {
        env: zeroPythonEnv,
        timeout: 60_000,
      });

      const pngFiles = readdirSync(renderDir)
        .filter((name) => /^page-\d+\.png$/.test(name))
        .sort();
      assert(
        pngFiles.length === expectedPages,
        `${stem}.pdf expected ${expectedPages} rasterized PNG pages, got ${pngFiles.length} (${pngFiles.join(', ')}).`,
      );

      let totalPngBytes = 0;
      for (const file of pngFiles) {
        const pngPath = join(renderDir, file);
        const buf = readFileSync(pngPath);
        assert(buf.length > PNG_MAGIC.length, `Rendered PNG is empty/truncated: ${pngPath}`);
        assert(
          buf.subarray(0, PNG_MAGIC.length).equals(PNG_MAGIC),
          `Rendered PNG has invalid header: ${pngPath}`,
        );
        totalPngBytes += buf.length;
      }

      console.log(
        `[ok] render ${stem}.pptx -> ${stem}.pdf (${pdfSize} bytes) -> ${pngFiles.length} PNG pages (${totalPngBytes} bytes total).`,
      );
    }

    const strayAfterRender = findDisallowedTempFiles(workDir);
    assert(
      strayAfterRender.length === 0,
      `Unexpected temp .js/.svg files left behind after render: ${strayAfterRender.join(', ')}`,
    );

    console.log('[ok] All LibreOffice headless render & OPC checks PASSED.');
  } finally {
    rmSync(workDir, { recursive: true, force: true });
  }
}

main().catch((err) => {
  console.error(`[fail] ${err instanceof Error ? err.message : String(err)}`);
  process.exit(1);
});
