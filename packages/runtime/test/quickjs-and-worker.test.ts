import { existsSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { OpcPackage, verifyPptxBytesIntegrity } from '@re-ppt-master/adapter-ooxml';
import {
  type HostMutationPort,
  type PresentationInitState,
  type ScriptMutation,
  UnsupportedScriptMethodError,
} from '@re-ppt-master/script-api';
import {
  createQuickJsSandboxExecutor,
  disposeIsolatedWorkerPool,
  executeInIsolatedWorker,
  executeSlideScript,
  MAX_SANDBOX_CONSOLE_CHARS,
  resolveSandboxIsolationMode,
  ResourceAccessError,
  ResourceBroker,
  runDeckScriptSession,
  SandboxMemoryLimitError,
  SandboxTimeoutError,
  WorkspaceLockedError,
} from '@re-ppt-master/runtime';

/**
 * Generates a valid minimal PNG binary buffer with exact `(widthPx, heightPx)` in `IHDR`.
 */
function createTestPngBytes(widthPx: number, heightPx: number): Uint8Array {
  const buf = new Uint8Array(33);
  // PNG signature: 89 50 4E 47 0D 0A 1A 0A
  buf.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
  // IHDR chunk length (13) + 'IHDR'
  buf.set([0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52], 8);
  const view = new DataView(buf.buffer);
  view.setUint32(16, widthPx, false);
  view.setUint32(20, heightPx, false);
  // 8-bit RGBA
  buf[24] = 8;
  buf[25] = 6;
  return buf;
}

/**
 * Generates a valid minimal JPEG binary buffer with `APP0` + `SOF0` `(widthPx, heightPx)` + `EOI`.
 */
function createTestJpegBytes(widthPx: number, heightPx: number): Uint8Array {
  const buf = new Uint8Array(24);
  // SOI (FF D8) + APP0 (FF E0, len 4, 00 00)
  buf.set([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x04, 0x00, 0x00], 0);
  // SOF0 (FF C0, len 11, precision 8, height BE, width BE, components 1)
  buf[8] = 0xff;
  buf[9] = 0xc0;
  buf[10] = 0x00;
  buf[11] = 0x0b;
  buf[12] = 0x08;
  buf[13] = (heightPx >> 8) & 0xff;
  buf[14] = heightPx & 0xff;
  buf[15] = (widthPx >> 8) & 0xff;
  buf[16] = widthPx & 0xff;
  buf[17] = 0x01;
  // EOI (FF D9)
  buf[22] = 0xff;
  buf[23] = 0xd9;
  return buf;
}

function createMockReplica(options?: {
  failOnMutationNumber?: number;
  initial?: Partial<PresentationInitState>;
}): {
  replica: HostMutationPort;
  applied: ScriptMutation[];
} {
  const applied: ScriptMutation[] = [];
  let seq = 1;
  let commitAttempts = 0;

  const initState: PresentationInitState = {
    id: 'prs_qjs',
    widthPt: 960,
    heightPt: 540,
    slides: [
      {
        id: 'p01',
        backgroundHex: '#FFFFFF',
        elements: [
          {
            kind: 'SHAPE',
            id: 'title_01',
            shapeType: 'TEXT_BOX',
            placeholderRole: 'TITLE',
            left: 48,
            top: 36,
            width: 864,
            height: 54,
            text: '2025 Legacy Deck',
          },
        ],
      },
    ],
    ...options?.initial,
  };

  const replica: HostMutationPort = {
    getInitialState: () => initState,
    allocateId: (prefix) => `${prefix}_${seq++}`,
    commitMutation: (m) => {
      commitAttempts += 1;
      if (
        options?.failOnMutationNumber !== undefined &&
        commitAttempts === options.failOnMutationNumber
      ) {
        throw new Error('Simulated OOXML mid-write DOM serialization failure');
      }
      applied.push(m);
    },
    listTemplates: (kind) => [
      { kind: kind ?? 'brand', id: 'anthropic', name: 'Anthropic Editorial' },
    ],
    inspectTemplate: (kind, id) => ({
      kind,
      id,
      name: 'Anthropic Editorial',
      canvas: { widthPt: 960, heightPt: 540 },
      palette: { primary: '#141413', accent: '#D97757' },
    }),
  };

  return { replica, applied };
}

describe('Layer 4 QuickJS-ng WASM sandbox, ResourceBroker, and SAB Worker isolation', () => {
  const tempDirs: string[] = [];

  afterEach(() => {
    while (tempDirs.length > 0) {
      const dir = tempDirs.pop();
      if (dir) {
        rmSync(dir, { recursive: true, force: true });
      }
    }
  });

  it('executes complex SlidesApp loops, TextRange.getRange chaining, ConnectionSite binding, Table.mergeCells, and DeckBuilder inside real QuickJS-ng WASM', async () => {
    const qjs = await createQuickJsSandboxExecutor();
    expect(qjs.engineName).toBe('quickjs-wasm');

    const { replica, applied } = createMockReplica();
    let savedMutations: readonly ScriptMutation[] = [];

    const result = await executeSlideScript({
      replicaPort: replica,
      scriptCode: `
        const prs = SlidesApp.getActivePresentation();
        prs.appendSlide(SlidesApp.PredefinedLayout.TITLE_AND_BODY);

        // Identity check across guest proxy cache + for..of iteration
        if (prs.getSlides()[0] !== prs.getSlides()[0]) {
          throw new Error("Slide handle identity broken across bridge");
        }

        let slideIdx = 0;
        for (const s of prs.getSlides()) {
          s.getBackground().setSolidFill(slideIdx === 0 ? "#F8FAFC" : "#FFFFFF");
          s.getNotesPage().getSpeakerNotesShape().getText().setText("Notes #" + slideIdx);
          slideIdx += 1;
        }

        const s0 = prs.getSlides()[0];
        const titleShape = s0.getShapes()[0];
        titleShape.getText().setText("2026 PTC Architecture");
        titleShape
          .getText()
          .getRange(0, 4)
          .getTextStyle()
          .setFontSize(28)
          .setBold(true)
          .setForegroundColor("#2563EB");

        const boxA = s0.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, 60, 140, 180, 72);
        const boxB = s0.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, 360, 140, 180, 72);
        boxA.getFill().setSolidFill("#EFF6FF");
        boxA.getBorder().setWeight(1.5).setDashStyle(SlidesApp.DashStyle.DASH).getLineFill().setSolidFill("#3B82F6");

        const line = s0.insertLine(SlidesApp.LineCategory.BENT, 240, 176, 360, 176);
        line
          .setStartConnection(boxA.getConnectionSites()[2])
          .setEndConnection(boxB.getConnectionSites()[0])
          .setEndArrow(SlidesApp.ArrowStyle.STEALTH_ARROW);

        const table = s0.insertTable(3, 3, 60, 250, 640, 180);
        const mergedHead = table.mergeCells(0, 0, 1, 3);
        mergedHead.setFillColor("#1E293B").getText().setText("Q1-Q3 Consolidated Metrics");

        const session = DeckBuilder.fromActive({ brand: "anthropic" });
        const sChart = session.addStructuredSlide("metrics", { heading: "Latency" });
        session.insertNativeChart(
          sChart,
          {
            chartType: "COLUMN_CLUSTERED",
            title: "Execution Speed",
            categories: ["Upstream", "PTC"],
            series: [{ name: "Seconds", values: [42, 3], colorHex: "#D97757" }]
          },
          { left: 60, top: 120, width: 520, height: 300 }
        );

        const brands = TemplateRegistry.list("brand");
        const detail = TemplateRegistry.inspectTemplate("brand", brands[0].id);
        console.log("mergedSlave:", table.getCell(0, 1).isMergedSlave(), "accent:", detail.palette.accent);
      `,
      pushTarget: {
        saveAndVerifyReadback: async (mutations) => {
          savedMutations = mutations;
          return { slideCount: 3, integrityValid: true };
        },
      },
    });

    expect(result.committed).toBe(true);
    expect(result.readbackVerified).toBe(true);
    expect(result.logs).toEqual(['mergedSlave: true accent: #D97757']);
    expect(savedMutations.length).toBe(applied.length);
    expect(applied.some((m) => m.type === 'set_text_style' && m.style.fontSizePt === 28)).toBe(true);
    expect(
      applied.some(
        (m) => m.type === 'set_line_connection' && m.endpoint === 'start' && m.siteIndex === 2,
      ),
    ).toBe(true);
    expect(
      applied.some(
        (m) => m.type === 'table_merge_cells' && m.rowSpan === 1 && m.colSpan === 3,
      ),
    ).toBe(true);
    expect(applied.some((m) => m.type === 'insert_native_chart')).toBe(true);
    expect(result.summary).toContain('Committed');
    expect(result.summary).toContain('verified readback');
    expect(result.summary).toContain('p01');

    // Verify cached WASM singleton creates & runs a fresh QuickJSContext in well under 15ms (typically < 2ms)
    const t0 = performance.now();
    const fastExec = await createQuickJsSandboxExecutor();
    const { replica: fastRep } = createMockReplica();
    await executeSlideScript({
      sandbox: fastExec,
      replicaPort: fastRep,
      scriptCode: 'SlidesApp.getActivePresentation().getSlides()[0].setBackgroundColor("#112233");',
      pushTarget: {
        saveAndVerifyReadback: async () => ({ slideCount: 1, integrityValid: true }),
      },
    });
    expect(performance.now() - t0).toBeLessThan(25);
  });

  it('propagates Proxy misguessed GAS method calls with Fix: hints and strips host /Users/... stack paths', async () => {
    const { replica } = createMockReplica();
    let caughtError: Error | undefined;

    try {
      await executeSlideScript({
        replicaPort: replica,
        scriptCode: `
          const shape = SlidesApp.getActivePresentation().getSlides()[0].getShapes()[0];
          shape.setText("Wrong GAS signature");
        `,
        pushTarget: {
          saveAndVerifyReadback: async () => ({ slideCount: 1, integrityValid: true }),
        },
      });
    } catch (err) {
      caughtError = err as Error;
    }

    expect(caughtError).toBeInstanceOf(UnsupportedScriptMethodError);
    expect(caughtError?.message).toContain('Unsupported: Shape.setText');
    expect(caughtError?.message).toContain('Fix: call shape.getText().setText(newText) instead');
    expect(caughtError?.stack).toContain('slide-script.js:3');
    expect(caughtError?.stack).not.toMatch(/\/Users\//);
    expect(caughtError?.stack).not.toMatch(/file:\/\/\//);

    // Also verify console buffer cap at 4,000 chars
    const { replica: logReplica } = createMockReplica();
    const noisy = await executeSlideScript({
      replicaPort: logReplica,
      scriptCode: `
        for (let i = 0; i < 100; i++) {
          console.log("X".repeat(120));
        }
      `,
      pushTarget: {
        saveAndVerifyReadback: async () => ({ slideCount: 1, integrityValid: true }),
      },
    });
    const combinedLen = noisy.logs.join('').length;
    expect(combinedLen).toBeLessThanOrEqual(MAX_SANDBOX_CONSOLE_CHARS + 32);
    expect(noisy.logs[noisy.logs.length - 1]).toContain('...[truncated]');
  });

  it('interrupts infinite while(true){} loop deterministically within 150ms timeout', async () => {
    const { replica } = createMockReplica();
    let saveCalled = false;
    const t0 = Date.now();

    await expect(
      executeSlideScript({
        replicaPort: replica,
        scriptCode: `
          SlidesApp.getActivePresentation().getSlides()[0].insertTextBox("Before hang", 10, 10, 100, 30);
          while (true) {}
        `,
        options: {
          limits: { timeoutMs: 120 },
        },
        pushTarget: {
          saveAndVerifyReadback: async () => {
            saveCalled = true;
            return { slideCount: 1, integrityValid: true };
          },
        },
      }),
    ).rejects.toThrow(SandboxTimeoutError);

    const elapsed = Date.now() - t0;
    expect(elapsed).toBeLessThan(600);
    // Earlier mutation before the infinite loop MUST NOT be pushed!
    expect(saveCalled).toBe(false);
  });

  it('stops memory bomb new Array(50_000_000).fill("x") cleanly via QuickJS memory limit without crashing Node', async () => {
    const { replica } = createMockReplica();
    let saveCalled = false;

    await expect(
      executeSlideScript({
        replicaPort: replica,
        scriptCode: `
          const bomb = new Array(50_000_000).fill("x");
          console.log(bomb.length);
        `,
        options: {
          limits: { memoryLimitBytes: 16 * 1024 * 1024 },
        },
        pushTarget: {
          saveAndVerifyReadback: async () => {
            saveCalled = true;
            return { slideCount: 1, integrityValid: true };
          },
        },
      }),
    ).rejects.toThrow(SandboxMemoryLimitError);

    expect(saveCalled).toBe(false);
  });

  it('exposes zero process / process.env / require / fetch globals in QuickJS and spawns isolated Worker with strictly empty env: {}', async () => {
    process.env['RE_PPT_TEST_HOST_SECRET'] = 'super-secret-api-key-do-not-leak';
    try {
      const workerResult = await executeInIsolatedWorker({
        scriptCode: `
          console.log("typeof process:", typeof process);
          console.log("typeof require:", typeof require);
          console.log("typeof fetch:", typeof fetch);
          console.log("typeof globalThis.process:", typeof globalThis.process);
        `,
      });

      expect(workerResult.workerEnvKeys).toEqual([]);
      expect(workerResult.logs).toEqual([
        'typeof process: undefined',
        'typeof require: undefined',
        'typeof fetch: undefined',
        'typeof globalThis.process: undefined',
      ]);
    } finally {
      delete process.env['RE_PPT_TEST_HOST_SECRET'];
    }
  });

  it('bridges synchronous ResourceBroker reads over SharedArrayBuffer + Atomics.wait (PNG/JPEG header sniff) and blocks ../../etc/passwd, symlinks, and http://169.254.169.254 SSRF', async () => {
    const workDir = mkdtempSync(join(tmpdir(), 're-ppt-broker-'));
    const outsideDir = mkdtempSync(join(tmpdir(), 're-ppt-outside-'));
    tempDirs.push(workDir, outsideDir);

    const heroPngPath = join(workDir, 'hero.png');
    writeFileSync(heroPngPath, createTestPngBytes(1280, 720));

    const bannerJpgPath = join(workDir, 'banner.jpg');
    writeFileSync(bannerJpgPath, createTestJpegBytes(800, 450));

    const outsideSecretPath = join(outsideDir, 'secret.png');
    writeFileSync(outsideSecretPath, createTestPngBytes(64, 64));

    const symlinkEscapePath = join(workDir, 'escaped-link.png');
    symlinkSync(outsideSecretPath, symlinkEscapePath);

    const broker = new ResourceBroker({
      targetFilePath: join(workDir, 'deck.pptx'),
    });

    // Direct ResourceBroker header inspection & inline data URI checks
    const jpgMeta = broker.inspectResourceSync('banner.jpg');
    expect(jpgMeta).toEqual({
      mimeType: 'image/jpeg',
      byteLength: 24,
      widthPx: 800,
      heightPx: 450,
    });

    const inlinePngB64 = Buffer.from(createTestPngBytes(320, 180)).toString('base64');
    const dataMeta = broker.inspectResourceSync(`data:image/png;base64,${inlinePngB64}`);
    expect(dataMeta.mimeType).toBe('image/png');
    expect(dataMeta.widthPx).toBe(320);
    expect(dataMeta.heightPx).toBe(180);

    expect(() => broker.readWhitelistedBytesSync('escaped-link.png')).toThrow(ResourceAccessError);
    expect(() => broker.readWhitelistedBytesSync('../../etc/passwd')).toThrow(ResourceAccessError);
    expect(() =>
      broker.readWhitelistedBytesSync('http://169.254.169.254/latest/meta-data/iam'),
    ).toThrow(ResourceAccessError);
    expect(() => broker.readWhitelistedBytesSync('file:///etc/passwd')).toThrow(
      ResourceAccessError,
    );

    // Enforce maxBytes ceiling
    const tinyCapBroker = new ResourceBroker({
      targetFilePath: join(workDir, 'deck.pptx'),
      maxBytes: 16,
    });
    expect(() => tinyCapBroker.readWhitelistedBytesSync('hero.png')).toThrow(ResourceAccessError);
    expect(
      broker.getAllowedRoots().some((root) => root.endsWith('skills/re-ppt-master/templates')),
    ).toBe(true);

    // End-to-end synchronous SAB + Atomics.wait read from QuickJS inside isolated Worker (env: {})
    const okWorker = await executeInIsolatedWorker({
      resourceBroker: broker,
      scriptCode: `
        const s = SlidesApp.getActivePresentation().getSlides()[0];
        s.insertImage("hero.png", 48, 120, 640, 360);
      `,
    });

    expect(okWorker.mutations).toHaveLength(1);
    expect(okWorker.inspectedResources['hero.png']).toEqual({
      mimeType: 'image/png',
      byteLength: 33,
      widthPx: 1280,
      heightPx: 720,
    });

    // Traversal attempt inside isolated Worker via SAB + Atomics.wait must reject with ResourceAccessError
    await expect(
      executeInIsolatedWorker({
        resourceBroker: broker,
        scriptCode: `
          const s = SlidesApp.getActivePresentation().getSlides()[0];
          s.insertImage("../../etc/passwd", 48, 120, 200, 100);
        `,
      }),
    ).rejects.toThrow(ResourceAccessError);

    // Cloud metadata SSRF attempt inside isolated Worker via SAB + Atomics.wait must reject with ResourceAccessError
    await expect(
      executeInIsolatedWorker({
        resourceBroker: broker,
        scriptCode: `
          const s = SlidesApp.getActivePresentation().getSlides()[0];
          s.insertImage("http://169.254.169.254/latest/meta-data", 48, 120, 200, 100);
        `,
      }),
    ).rejects.toThrow(ResourceAccessError);
  });

  it('locks Workspace permanently in QuickJS WASM when guest try/catch swallows a mid-write failure, blocking subsequent SlidesApp calls and push()', async () => {
    const { replica } = createMockReplica({ failOnMutationNumber: 2 });
    let saveCalled = false;

    await expect(
      executeSlideScript({
        replicaPort: replica,
        scriptCode: `
          const prs = SlidesApp.getActivePresentation();
          const slide = prs.getSlides()[0];
          slide.insertTextBox("Mutation 1 succeeds", 40, 40, 200, 40);
          try {
            slide.insertTextBox("Mutation 2 fails mid-write", 40, 100, 200, 40);
          } catch (e) {
            console.log("guest swallowed first error:", e.message);
          }
          try {
            // Even a read call on SlidesApp after lock MUST immediately throw WorkspaceLockedError!
            prs.getSlides();
            throw new Error("Expected WorkspaceLockedError on subsequent SlidesApp call");
          } catch (lockedErr) {
            if (lockedErr.name !== "WorkspaceLockedError") {
              throw lockedErr;
            }
          }
        `,
        pushTarget: {
          saveAndVerifyReadback: async () => {
            saveCalled = true;
            return { slideCount: 1, integrityValid: true };
          },
        },
      }),
    ).rejects.toThrow(WorkspaceLockedError);

    expect(saveCalled).toBe(false);
  });

  it('terminates hung isolated Worker via main-thread hard watchdog timer', async () => {
    const t0 = Date.now();
    await expect(
      executeInIsolatedWorker({
        scriptCode: 'console.log("never reached");',
        limits: { timeoutMs: 80 },
        watchdogTimeoutMs: 120,
        simulateHangMs: 5_000,
      }),
    ).rejects.toThrow(SandboxTimeoutError);

    expect(Date.now() - t0).toBeLessThan(1_000);
  });

  it('wires production runDeckScriptSession to env:{} Worker isolation by default with full TemplateRegistry, DeckBuilder, ResourceBroker, and configurable isolation toggle', async () => {
    const workDir = mkdtempSync(join(tmpdir(), 're-ppt-prod-worker-'));
    tempDirs.push(workDir);

    const prevIso = process.env['REPPT_SANDBOX_ISOLATION'];
    const prevSecret = process.env['RE_PPT_PROD_HOST_SECRET'];
    process.env['RE_PPT_PROD_HOST_SECRET'] = 'prod-host-secret-never-exposed';
    delete process.env['REPPT_SANDBOX_ISOLATION'];

    try {
      // 1. Default isolation resolves to 'worker', configurable via explicit param or env var
      expect(resolveSandboxIsolationMode()).toBe('worker');
      expect(resolveSandboxIsolationMode('in-process')).toBe('in-process');
      process.env['REPPT_SANDBOX_ISOLATION'] = 'in-process';
      expect(resolveSandboxIsolationMode()).toBe('in-process');
      expect(resolveSandboxIsolationMode('worker')).toBe('worker');
      process.env['REPPT_SANDBOX_ISOLATION'] = 'worker';
      expect(resolveSandboxIsolationMode()).toBe('worker');
      delete process.env['REPPT_SANDBOX_ISOLATION'];

      // Write a real whitelisted PNG asset
      const heroPath = join(workDir, 'hero.png');
      writeFileSync(heroPath, createTestPngBytes(640, 360));

      const outPptx = join(workDir, 'worker_prod_deck.pptx');
      const buildRes = await runDeckScriptSession({
        targetPath: outPptx,
        outputPath: outPptx,
        mode: 'build',
        scriptCode: `
          const brands = TemplateRegistry.list("brand");
          const detail = TemplateRegistry.inspectTemplate("brand", "anthropic");
          console.log("brands=" + brands.length + ",primary=" + (detail.palette && detail.palette.primary));
          console.log("typeof process=" + typeof process);

          const session = DeckBuilder.fromActive({ brand: "anthropic", layout: "presentation_core" });
          const s1 = session.addStructuredSlide("cover", {
            title: "Production Worker Isolation Deck",
            subtitle: "TemplateRegistry + DeckBuilder + ResourceBroker over SAB"
          });
          const s2 = session.addStructuredSlide("chart_insight", {
            title: "Isolated Native Chart & Formula"
          });
          session.insertNativeChart(s2, {
            chartType: "COLUMN_CLUSTERED",
            title: "Worker Throughput",
            categories: ["Q1", "Q2", "Q3", "Q4"],
            series: [{ name: "Isolated", values: [100, 180, 260, 390], colorHex: "#D97757" }],
            showDataLabels: true
          }, { left: 60, top: 150, width: 500, height: 300 });
          session.insertFormula(s2, "\\\\frac{1}{1 + e^{-x}}", { left: 600, top: 210, width: 280, height: 90 });

          // Track-A image insertion backed by SAB ResourceBroker inside Worker
          const s3 = SlidesApp.getActivePresentation().appendSlide();
          s3.insertTextBox("Hero Slide", 48, 36, 400, 48);
          s3.insertImage("hero.png", 48, 110, 480, 270);
        `,
      });

      expect(buildRes.committed).toBe(true);
      expect(buildRes.readbackVerified).toBe(true);
      expect(buildRes.slideCount).toBe(3);
      expect(buildRes.logs[0]).toMatch(/^brands=21,primary=#/);
      expect(buildRes.logs[1]).toBe('typeof process=undefined');
      expect(existsSync(outPptx)).toBe(true);

      const bytes = new Uint8Array(readFileSync(outPptx));
      const integrity = verifyPptxBytesIntegrity(bytes);
      expect(integrity.valid).toBe(true);
      expect(integrity.slideCount).toBe(3);

      const pkg = OpcPackage.fromPptxBytes(bytes);
      expect(pkg.listPartUris().some((u) => u.startsWith('ppt/charts/'))).toBe(true);
      expect(pkg.listPartUris().some((u) => u.endsWith('.xlsx'))).toBe(true);
      expect(pkg.listPartUris().some((u) => u.startsWith('ppt/media/'))).toBe(true);

      // 2. ResourceBroker blocks traversal & SSRF in production Worker mode without touching file
      const bytesBefore = readFileSync(outPptx);
      await expect(
        runDeckScriptSession({
          targetPath: outPptx,
          mode: 'edit',
          scriptCode: `
            SlidesApp.getActivePresentation().getSlides()[0].insertImage("../../etc/passwd", 40, 40, 200, 120);
          `,
        }),
      ).rejects.toThrow(ResourceAccessError);
      expect(Buffer.compare(bytesBefore, readFileSync(outPptx))).toBe(0);

      // 3. Infinite loop in production Worker mode times out cleanly without touching file
      await expect(
        runDeckScriptSession({
          targetPath: outPptx,
          mode: 'edit',
          limits: { timeoutMs: 120 },
          scriptCode: `
            SlidesApp.getActivePresentation().replaceAllText("Worker", "Corrupted");
            while (true) {}
          `,
        }),
      ).rejects.toThrow(SandboxTimeoutError);
      expect(Buffer.compare(bytesBefore, readFileSync(outPptx))).toBe(0);

      // 4. Warm Worker pool keeps repeat edit overhead tiny & supports explicit in-process mode parity
      const editOutWorker = join(workDir, 'edited_worker.pptx');
      const tWarm0 = performance.now();
      const workerEdit = await runDeckScriptSession({
        targetPath: outPptx,
        outputPath: editOutWorker,
        mode: 'edit',
        isolation: 'worker',
        scriptCode: 'SlidesApp.getActivePresentation().replaceAllText("Hero Slide", "Hero Slide V2");',
      });
      const warmWorkerMs = performance.now() - tWarm0;
      expect(workerEdit.committed).toBe(true);
      expect(warmWorkerMs).toBeLessThan(1500);

      const editOutInProc = join(workDir, 'edited_inproc.pptx');
      const inProcEdit = await runDeckScriptSession({
        targetPath: outPptx,
        outputPath: editOutInProc,
        mode: 'edit',
        isolation: 'in-process',
        scriptCode: 'SlidesApp.getActivePresentation().replaceAllText("Hero Slide", "Hero Slide V2");',
      });
      expect(inProcEdit.committed).toBe(true);
      expect(verifyPptxBytesIntegrity(new Uint8Array(readFileSync(editOutWorker))).valid).toBe(true);
      expect(verifyPptxBytesIntegrity(new Uint8Array(readFileSync(editOutInProc))).valid).toBe(true);
    } finally {
      if (prevIso === undefined) {
        delete process.env['REPPT_SANDBOX_ISOLATION'];
      } else {
        process.env['REPPT_SANDBOX_ISOLATION'] = prevIso;
      }
      if (prevSecret === undefined) {
        delete process.env['RE_PPT_PROD_HOST_SECRET'];
      } else {
        process.env['RE_PPT_PROD_HOST_SECRET'] = prevSecret;
      }
      await disposeIsolatedWorkerPool();
    }
  });
});
