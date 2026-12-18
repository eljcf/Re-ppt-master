import { execFileSync } from 'node:child_process';
import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  createBlankPptxBytes,
  ensureNotesMasterPart,
  OpcPackage,
  type OoxmlPackageSnapshot,
  OoxmlWorkspaceReplica,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { runCli } from '@re-ppt-master/cli';
import { executeSlideScript } from '@re-ppt-master/runtime';

const ROOT_DIR = resolve(dirname(fileURLToPath(import.meta.url)), '../..');

describe('OOXML save/reopen integrity & 4-layer architecture guardrails', () => {
  it('enforces SKILL.md <= 120 lines and zero external / Node fs / OOXML dependencies in @re-ppt-master/script-api', () => {
    const skillMdPath = join(ROOT_DIR, 'skills/re-ppt-master/SKILL.md');
    const skillLines = readFileSync(skillMdPath, 'utf8').split('\n');
    // `wc -l` counts newline characters; total lines including any trailing newline must be <= 120.
    const wcLineCount = skillLines[skillLines.length - 1] === ''
      ? skillLines.length - 1
      : skillLines.length;
    expect(wcLineCount).toBeLessThanOrEqual(120);

    const scriptApiPkg = JSON.parse(
      readFileSync(join(ROOT_DIR, 'packages/script-api/package.json'), 'utf8'),
    ) as {
      dependencies?: Record<string, string>;
      devDependencies?: Record<string, string>;
    };
    expect(Object.keys(scriptApiPkg.dependencies ?? {})).toHaveLength(0);
    expect(Object.keys(scriptApiPkg.devDependencies ?? {})).toHaveLength(0);

    const scriptApiSrcDir = join(ROOT_DIR, 'packages/script-api/src');
    for (const entry of readdirSync(scriptApiSrcDir)) {
      if (!entry.endsWith('.ts')) continue;
      const src = readFileSync(join(scriptApiSrcDir, entry), 'utf8');
      expect(src).not.toMatch(/from\s+['"]node:/);
      expect(src).not.toMatch(/from\s+['"](fs|path|child_process|jszip|fast-xml-parser)['"]/);
      expect(src).not.toMatch(/@re-ppt-master\/(adapter-ooxml|compiler-svg|runtime|cli|mcp-server)/);
    }
  });

  it('preserves relationship IDs, speaker notes, untouched slides, and UNSUPPORTED objects across save & reopen', async () => {
    let persistedSnapshot: OoxmlPackageSnapshot = {
      presentation: {
        id: 'enterprise_deck',
        widthPt: 960,
        heightPt: 540,
        slides: [
          {
            id: 'p01',
            backgroundHex: '#FFFFFF',
            hasNotes: true,
            elements: [
              {
                kind: 'SHAPE' as const,
                id: 'title_1',
                shapeType: 'TEXT_BOX' as const,
                left: 48,
                top: 36,
                width: 864,
                height: 48,
                text: '2025 Q4 Review',
              },
              {
                kind: 'UNSUPPORTED' as const,
                id: 'smartart_1',
                nativeType: 'SMARTART',
                left: 80,
                top: 120,
                width: 800,
                height: 320,
              },
            ],
          },
          {
            id: 'p02',
            backgroundHex: '#F7F6F2',
            elements: [],
          },
        ],
      },
      relationshipsByPart: {},
      preservedOpaqueParts: [
        'ppt/diagrams/data1.xml',
        'ppt/notesSlides/notesSlide1.xml',
        'ppt/slideMasters/slideMaster1.xml',
      ],
    };

    const replica = new OoxmlWorkspaceReplica(persistedSnapshot);
    await executeSlideScript({
      scriptCode: `
        const prs = SlidesApp.getActivePresentation();
        prs.replaceAllText("2025 Q4", "2026 Q1");
        const s0 = prs.getSlides()[0];
        s0.insertImage("ppt/media/logo.png", 820, 24, 96, 32);
      `,
      replicaPort: replica,
      pushTarget: {
        saveAndVerifyReadback: async () => {
          persistedSnapshot = replica.exportPackageSnapshot();
          const report = new OoxmlWorkspaceReplica(persistedSnapshot).verifyIntegrity();
          return {
            slideCount: report.slideCount,
            integrityValid: report.valid,
          };
        },
      },
    });

    const reopened = new OoxmlWorkspaceReplica(persistedSnapshot);
    const report = reopened.verifyIntegrity();
    expect(report.valid).toBe(true);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.preservedOpaquePartCount).toBe(3);

    const tree = reopened.toSlideTree();
    expect(tree.slideCount).toBe(2);
    expect(tree.pages[0]?.hasNotes).toBe(true);
    expect(tree.pages[0]?.elements[0]?.kind === 'SHAPE' && tree.pages[0].elements[0].text).toBe(
      '2026 Q1 Review',
    );
    expect(
      tree.pages[0]?.elements.some(
        (e) => e.kind === 'UNSUPPORTED' && e.nativeType === 'SMARTART',
      ),
    ).toBe(true);
  });

  it('Phase 1 Exit Gate: runs real subprocess CLI across a 20-slide PPTX (3-column dynamic card layout + batch title resize/quarter replace) with 100% byte-identical untouched slides & SmartArt', async () => {
    const workDir = mkdtempSync(join(tmpdir(), 'reppt-phase1-gate-'));
    const cliBinPath = join(ROOT_DIR, 'packages/cli/dist/bin.js');
    try {
      const deckPath = join(workDir, 'enterprise20.pptx');
      const setupRes = await runCli(['build', '-', '--out', deckPath], {
        stdinText: `
          const prs = SlidesApp.getActivePresentation();
          for (let i = 0; i < 20; i++) {
            const s = prs.appendSlide();
            if (i === 7) {
              s.insertTextBox("Static Architecture Principles", 48, 36, 864, 48);
            } else {
              s.insertTextBox("2025 Q4 Quarterly Review - Section " + (i + 1), 48, 36, 864, 48);
            }
          }
          const s0 = prs.getSlides()[0];
          s0.insertShape("ROUND_RECTANGLE", 20, 200, 180, 160).getText().setText("Latency: 82ms");
          s0.insertShape("ROUND_RECTANGLE", 250, 220, 180, 160).getText().setText("Throughput: 120k RPS");
          s0.insertShape("ROUND_RECTANGLE", 520, 190, 180, 160).getText().setText("SLA: 99.99%");
        `,
      });
      expect(setupRes.exitCode).toBe(0);

      // Inject an opaque SmartArt part into the OPC package to prove 100% byte-for-byte survival
      const seededPkg = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath)));
      const smartArtBytes = new TextEncoder().encode(
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst><!-- Custom SmartArt Payload --></dgm:ptLst></dgm:dataModel>',
      );
      seededPkg.setBinaryPart('ppt/diagrams/data1.xml', smartArtBytes);
      seededPkg.ensureContentTypeDefault('xml', 'application/xml');
      writeFileSync(deckPath, seededPkg.toPptxBytes());

      const beforePkg = OpcPackage.fromPptxBytes(new Uint8Array(readFileSync(deckPath)));
      const beforeUntouchedSlide8 = beforePkg.getRawBytes('ppt/slides/slide8.xml')!;
      expect(beforeUntouchedSlide8).toBeDefined();

      const editScript = `
        const prs = SlidesApp.getActivePresentation();
        const replaced = prs.replaceAllText("2025 Q4", "2026 Q1");
        const slides = prs.getSlides();
        for (let i = 0; i < slides.length; i++) {
          if (i === 7) continue;
          const titleBox = slides[i].getShapes()[0];
          titleBox.getText().getTextStyle().setFontSize(28).setBold(true).setForegroundColor("#0F172A");
        }

        const s0 = slides[0];
        const cards = s0.getShapes().slice(1);
        const marginX = 48;
        const gap = 24;
        const cardW = (prs.getPageWidth() - marginX * 2 - gap * 2) / 3;
        for (let c = 0; c < cards.length; c++) {
          const card = cards[c];
          card.setLeft(marginX + c * (cardW + gap)).setTop(160).setWidth(cardW).setHeight(260);
          card.setFillColor("#F8FAFC").setContentAlignment("MIDDLE");
          const colonIdx = card.getText().asString().indexOf(":");
          if (colonIdx > 0) {
            card.getText().getRange(0, colonIdx).getTextStyle().setBold(true).setForegroundColor("#2563EB");
          }
        }
        const link1 = s0.insertLine("STRAIGHT", marginX + cardW, 290, marginX + cardW + gap, 290);
        link1.setStartConnection(cards[0].getConnectionSites()[3]).setEndConnection(cards[1].getConnectionSites()[1]).setEndArrow("STEALTH_ARROW");
        console.log("replaced=" + replaced);
      `;

      const execOut = execFileSync(
        process.execPath,
        [cliBinPath, 'exec', '-', '--file', deckPath],
        { input: editScript, encoding: 'utf8' },
      );
      expect(execOut).toContain('verified readback');
      expect(execOut).toContain('replaced=19');

      const afterBytes = new Uint8Array(readFileSync(deckPath));
      const afterPkg = OpcPackage.fromPptxBytes(afterBytes);
      expect(
        Buffer.compare(
          Buffer.from(afterPkg.getRawBytes('ppt/slides/slide8.xml')!),
          Buffer.from(beforeUntouchedSlide8),
        ),
      ).toBe(0);
      expect(
        Buffer.compare(
          Buffer.from(afterPkg.getRawBytes('ppt/diagrams/data1.xml')!),
          Buffer.from(smartArtBytes),
        ),
      ).toBe(0);

      const integrity = verifyPptxBytesIntegrity(afterBytes);
      expect(integrity.valid).toBe(true);
      expect(integrity.slideCount).toBe(20);

      const inspectOut = execFileSync(
        process.execPath,
        [cliBinPath, 'inspect', deckPath, '--pages', '0,7', '--fields', 'text'],
        { encoding: 'utf8' },
      );
      expect(inspectOut).toContain('2026 Q1 Quarterly Review - Section 1');
      expect(inspectOut).toContain('Static Architecture Principles');
      expect(inspectOut).not.toContain('├──');
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  });

  it('always emits ECMA-376 notesMaster1.xml and notesMaster relationships whenever notesSlides are authored via SlidesApp or NativeTsSvgCompiler', () => {
    const workDir = mkdtempSync(join(tmpdir(), 'reppt-notesmaster-gate-'));
    try {
      const outPath = join(workDir, 'with_notes.pptx');
      const cliBinPath = join(ROOT_DIR, 'packages/cli/dist/bin.js');
      execFileSync(process.execPath, [cliBinPath, 'build', '-', '--out', outPath], {
        input: `
          const session = DeckBuilder.fromActive({ brand: "anthropic" });
          session.addStructuredSlide("cover", { title: "Notes Master Gate", subtitle: "ECMA-376" }, { notes: "Track B speaker note" });
          const s2 = SlidesApp.getActivePresentation().appendSlide();
          s2.insertTextBox("Track A Slide", 48, 36, 400, 48);
          s2.getNotesPage().getSpeakerNotesShape().getText().setText("Track A speaker note");
        `,
        encoding: 'utf8',
      });

      const bytes = new Uint8Array(readFileSync(outPath));
      expect(verifyPptxBytesIntegrity(bytes).valid).toBe(true);
      const pkg = OpcPackage.fromPptxBytes(bytes);
      const notesMasterUri = 'ppt/notesMasters/notesMaster1.xml';
      expect(pkg.hasPart(notesMasterUri)).toBe(true);
      const presXml = new TextDecoder().decode(pkg.getRawBytes('ppt/presentation.xml')!);
      expect(presXml).toContain('<p:notesMasterIdLst');

      // notesMaster must reference a dedicated theme part (not shared with any slideMaster)
      // so Microsoft PowerPoint opens the deck without a repair dialog.
      const themeRelType = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
      const slideMasterThemes = new Set(
        pkg
          .listPartUris()
          .filter((u) => /^ppt\/slideMasters\/[^/]+\.xml$/i.test(u))
          .flatMap((u) =>
            pkg.rels.findRelationshipsByType(u, themeRelType).map((r) => r.resolvedTarget),
          ),
      );
      const notesMasterThemeRels = pkg.rels.findRelationshipsByType(notesMasterUri, themeRelType);
      expect(notesMasterThemeRels).toHaveLength(1);
      const notesThemeUri = notesMasterThemeRels[0]!.resolvedTarget;
      expect(pkg.hasPart(notesThemeUri)).toBe(true);
      expect(slideMasterThemes.has(notesThemeUri)).toBe(false);
      const contentTypesXml = new TextDecoder().decode(pkg.getRawBytes('[Content_Types].xml')!);
      const escapedNotesTheme = notesThemeUri.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      expect(contentTypesXml).toMatch(
        new RegExp(
          `<Override[^>]*PartName="/${escapedNotesTheme}"[^>]*ContentType="application/vnd\\.openxmlformats-officedocument\\.theme\\+xml"`,
        ),
      );
      const notesSlides = pkg
        .listPartUris()
        .filter((u) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(u));
      expect(notesSlides.length).toBeGreaterThanOrEqual(2);
      for (const nsUri of notesSlides) {
        const rels = pkg.rels.listRelationships(nsUri);
        expect(
          rels.some(
            (r) =>
              r.typeUri ===
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster' &&
              pkg.hasPart(r.resolvedTarget),
          ),
          `${nsUri} must link to an existing notesMaster part`,
        ).toBe(true);
      }
    } finally {
      rmSync(workDir, { recursive: true, force: true });
    }
  });

  it('ensureNotesMasterPart avoids existing themeN collisions, is idempotent, and replaces dangling notesMaster rels', () => {
    const pkg = OpcPackage.fromPptxBytes(createBlankPptxBytes({ widthPt: 960, heightPt: 540 }));
    const theme1Bytes = pkg.getRawBytes('ppt/theme/theme1.xml')!;
    pkg.setBinaryPart('ppt/theme/theme2.xml', new Uint8Array(theme1Bytes));
    pkg.ensureContentTypeOverride(
      'ppt/theme/theme2.xml',
      'application/vnd.openxmlformats-officedocument.theme+xml',
    );
    // Inject a dangling notesMaster relationship pointing to a missing non-canonical target
    const nmRelType =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster';
    pkg.rels.addRelationship('ppt/presentation.xml', nmRelType, 'ppt/notesMasters/missing9.xml');

    const uri1 = ensureNotesMasterPart(pkg);
    const uri2 = ensureNotesMasterPart(pkg);
    expect(uri1).toBe('ppt/notesMasters/notesMaster1.xml');
    expect(uri2).toBe(uri1);

    const nmRels = pkg.rels.findRelationshipsByType('ppt/presentation.xml', nmRelType);
    expect(nmRels).toHaveLength(1);
    expect(nmRels[0]!.resolvedTarget).toBe('ppt/notesMasters/notesMaster1.xml');

    const themeRelType =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
    const nmThemeRels = pkg.rels.findRelationshipsByType(uri1, themeRelType);
    expect(nmThemeRels).toHaveLength(1);
    expect(nmThemeRels[0]!.resolvedTarget).toBe('ppt/theme/theme3.xml');
    expect(pkg.hasPart('ppt/theme/theme3.xml')).toBe(true);
    expect(pkg.hasPart('ppt/theme/theme4.xml')).toBe(false);
    expect(verifyPptxBytesIntegrity(pkg.toPptxBytes()).valid).toBe(true);
  });
});
