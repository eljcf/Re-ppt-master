import { mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync } from 'fflate';
import { afterEach, describe, expect, it } from 'vitest';
import {
  createBlankPptxBytes,
  OoxmlDocumentAdapter,
  OoxmlWorkspaceReplica,
  TRANSPARENT_1X1_PNG_BYTES,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { createSlidesApp } from '@re-ppt-master/script-api';
import { formatSlideTree } from '@re-ppt-master/slidetree';

const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 're-ppt-ooxml-test-'));
  tempDirs.push(dir);
  return dir;
}

afterEach(() => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!;
    rmSync(dir, { recursive: true, force: true });
  }
});

describe('Blank PPTX generation, full SlidesApp DOM editing, and atomic disk readback', () => {
  it('generates a complete 14-part ECMA-376 blank .pptx with 100% OPC integrity', () => {
    const bytes = createBlankPptxBytes({
      widthPt: 960,
      heightPt: 540,
      title: 'Zero Repair Blank Presentation',
    });

    const entries = Object.keys(unzipSync(bytes));
    const expectedParts = [
      '[Content_Types].xml',
      '_rels/.rels',
      'docProps/core.xml',
      'docProps/app.xml',
      'ppt/presentation.xml',
      'ppt/_rels/presentation.xml.rels',
      'ppt/presProps.xml',
      'ppt/viewProps.xml',
      'ppt/tableStyles.xml',
      'ppt/theme/theme1.xml',
      'ppt/slideMasters/slideMaster1.xml',
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      'ppt/slideLayouts/slideLayout1.xml',
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    ];
    for (const part of expectedParts) {
      expect(entries).toContain(part);
    }

    const report = verifyPptxBytesIntegrity(bytes);
    expect(report.valid).toBe(true);
    expect(report.zipValid).toBe(true);
    expect(report.slideCount).toBe(0);
    expect(report.malformedXmlParts).toEqual([]);
    expect(report.missingContentTypeParts).toEqual([]);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.duplicateShapeIds).toEqual([]);
    expect(report.slideTree?.widthPt).toBe(960);
    expect(report.slideTree?.heightPt).toBe(540);
  });

  it('round-trips blank .pptx -> rich SlidesApp edits -> atomic disk save -> reopen with exact SlideTree match', async () => {
    const dir = makeTempDir();
    const outPath = join(dir, 'roundtrip-deck.pptx');
    const adapter = new OoxmlDocumentAdapter();

    const blankBytes = createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Phase 1 E2E' });
    const replica = OoxmlWorkspaceReplica.fromPptxBytes(blankBytes, 'phase1_e2e');
    const app = createSlidesApp(replica);
    const prs = app.getActivePresentation();

    // Slide lifecycle: append, background, notes, duplicate, move, skipped, remove
    const s1 = prs.appendSlide(app.PredefinedLayout.BLANK);
    s1.setBackgroundColor('#0F172A');
    s1.setNotesText('Opening remarks\nEmphasize latency drop');

    // Shapes, rich UTF-16 run splitting across paragraphs, lists, fills, borders, rotation
    const heroBox = s1.insertTextBox('ARR $128M\n+42% YoY Growth', 48, 36, 600, 96);
    heroBox
      .setContentAlignment(app.ContentAlignment.MIDDLE)
      .setFillColor('#1E293B', 0.9)
      .setRotation(15)
      .setTitle('Hero KPI')
      .setDescription('Primary ARR card');
    heroBox.getBorder().setWeight(1.5).setDashStyle(app.DashStyle.DASH).getLineFill().setSolidFill('#38BDF8');

    // Split run [4, 9) -> "$128M" and cross-line or second-line range [10, 14) -> "+42%"
    heroBox
      .getText()
      .getRange(4, 9)
      .getTextStyle()
      .setFontSize(36)
      .setBold(true)
      .setForegroundColor('#38BDF8')
      .setFontFamily('Inter');
    heroBox
      .getText()
      .getRange(10, 14)
      .getTextStyle()
      .setFontSize(20)
      .setItalic(true)
      .setUnderline(true)
      .setForegroundColor(app.ThemeColorType.ACCENT1);
    heroBox
      .getText()
      .getParagraphStyle()
      .setParagraphAlignment(app.ParagraphAlignment.CENTER)
      .setLineSpacing(1.3)
      .setSpaceAbove(4)
      .setSpaceBelow(6);

    const listBox = s1.insertTextBox('Zero regex XML hacks\nByte-for-byte lossless OPC', 48, 160, 420, 120);
    listBox.getText().applyListPreset(app.ListPreset.DISC_CIRCLE_SQUARE);

    // Connector binding between two shapes + reverse flipH/flipV geometry
    const nodeA = s1.insertShape(app.ShapeType.ROUND_RECTANGLE, 540, 160, 140, 64);
    nodeA.getText().setText('Gateway');
    const nodeB = s1.insertShape(app.ShapeType.CHEVRON, 740, 240, 140, 64);
    nodeB.getText().setText('Engine');
    const clonedBadge = nodeB.duplicate();
    clonedBadge.setTop(320);

    // Draw connector backwards from nodeB to nodeA to exercise flipH & flipV round-trip
    const conn = s1.insertLine(app.LineCategory.BENT, 740, 272, 680, 192);
    conn
      .setStartConnection(nodeB.getConnectionSites()[1]!)
      .setEndConnection(nodeA.getConnectionSites()[3]!)
      .setStrokeColor('#94A3B8')
      .setWeight(2)
      .setDashStyle(app.DashStyle.DOT)
      .setEndArrow(app.ArrowStyle.STEALTH_ARROW);
    conn.sendToBack();

    // Base64 image insert, alt text, in-place replace, and temporary image removal (orphan rel cleanup)
    const pngDataUri = `data:image/png;base64,${Buffer.from(TRANSPARENT_1X1_PNG_BYTES).toString('base64')}`;
    const img = s1.insertImage(pngDataUri, 540, 36, 120, 80);
    img.setAltTitle('Architecture Topology');
    img.replace(pngDataUri, true);

    const tempImg = s1.insertImage(pngDataUri, 700, 36, 60, 60);
    tempImg.remove();

    // Table creation, row/col ops, cell merge, fill & text
    const tbl = s1.insertTable(2, 2, 48, 310, 420, 160);
    tbl.appendColumn();
    tbl.appendRow();
    const mergedHead = tbl.mergeCells(0, 0, 1, 3);
    mergedHead.setFillColor('#1E293B');
    mergedHead.getText().setText('Subsystem Benchmark');
    tbl.getCell(1, 0).getText().setText('OpcPackage');
    tbl.getCell(1, 1).getText().setText('0.8ms');
    tbl.getCell(1, 2).getText().setText('100%');

    // Duplicate s1 -> s2, hide s2, add temp s3 and remove s3, reorder slides
    const s2 = s1.duplicate();
    s2.setSkipped(true);
    s2.setNotesText('Backup appendix slide');
    const tempSlide = prs.appendSlide();
    tempSlide.insertTextBox('Ephemeral', 40, 40, 200, 40);
    tempSlide.remove();
    s2.move(0);
    s2.move(1);

    const preSaveTree = replica.toSlideTree();
    const preSaveText = formatSlideTree(preSaveTree);

    // Atomic save + automatic readback verification
    const report = await adapter.saveAndVerifyReadback(outPath, replica);
    expect(report.valid).toBe(true);
    expect(report.slideCount).toBe(2);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.duplicateShapeIds).toEqual([]);
    expect(report.malformedXmlParts).toEqual([]);
    expect(report.missingContentTypeParts).toEqual([]);

    // Confirm zero leftover .tmp files in target directory
    const dirFiles = readdirSync(dir);
    expect(dirFiles).toEqual(['roundtrip-deck.pptx']);

    // Reopen from disk twice to prove 100% SlideTree fidelity & deterministic IDs
    const loadedSnap1 = await adapter.loadSnapshot(outPath);
    const reopened1 = adapter.createReplica(loadedSnap1);
    const reopenedTree1 = reopened1.toSlideTree();
    expect(formatSlideTree(reopenedTree1)).toBe(preSaveText);

    const loadedSnap2 = await adapter.loadSnapshot(outPath);
    const reopened2 = adapter.createReplica(loadedSnap2);
    expect(formatSlideTree(reopened2.toSlideTree())).toBe(preSaveText);

    // Verify rich runs, speaker notes, hidden state, table merge, and connector arrow survived XML round-trip
    const page0 = reopenedTree1.pages[0]!;
    expect(page0.hasNotes).toBe(true);
    expect(page0.notesText).toBe('Opening remarks\nEmphasize latency drop');
    expect(reopenedTree1.pages[1]?.isHidden).toBe(true);
    expect(reopenedTree1.pages[1]?.notesText).toBe('Backup appendix slide');

    const reopenedHero = page0.elements.find(
      (e) => e.kind === 'SHAPE' && e.text?.includes('ARR $128M'),
    );
    expect(reopenedHero?.kind).toBe('SHAPE');
    if (reopenedHero?.kind === 'SHAPE') {
      expect(reopenedHero.rotationDeg).toBe(15);
      expect(reopenedHero.style?.valign).toBe('MIDDLE');
      expect(reopenedHero.style?.align).toBe('CENTER');
      expect(reopenedHero.style?.lineSpacing).toBe(1.3);
      const bigRun = reopenedHero.style?.runs?.find((r) => r.fontSizePt === 36);
      expect(bigRun).toMatchObject({
        start: 4,
        end: 9,
        fontSizePt: 36,
        bold: true,
        colorHex: '#38BDF8',
        fontFamily: 'Inter',
      });
    }

    const reopenedConn = page0.elements[0]!;
    expect(reopenedConn.kind).toBe('LINE');
    if (reopenedConn.kind === 'LINE') {
      expect(reopenedConn.category).toBe('BENT');
      expect(reopenedConn.arrow).toBe('end');
      expect(reopenedConn.connector).toEqual({
        fromElementId: 'p256_s5',
        fromSite: 1,
        toElementId: 'p256_s4',
        toSite: 3,
      });
    }

    const reopenedTbl = page0.elements.find((e) => e.kind === 'TABLE');
    expect(reopenedTbl?.kind).toBe('TABLE');
    if (reopenedTbl?.kind === 'TABLE') {
      expect(reopenedTbl.rows).toBe(3);
      expect(reopenedTbl.columns).toBe(3);
      expect(reopenedTbl.hasMergedCells).toBe(true);
      const slave01 = reopenedTbl.cells?.find((c) => c.r === 0 && c.c === 1);
      expect(slave01?.mergedInto).toEqual([0, 0]);
    }
  });

  it('cleans up temporary .tmp file and leaves existing target intact when readback verification fails', async () => {
    const dir = makeTempDir();
    const targetPath = join(dir, 'protected.pptx');
    const originalBytes = createBlankPptxBytes({ title: 'Original Protected File' });
    writeFileSync(targetPath, originalBytes);

    const badReplica = OoxmlWorkspaceReplica.fromPptxBytes(originalBytes);
    const badPkg = badReplica.getOpcPackage()!;
    // Inject a dangling relationship into presentation.xml.rels to trigger readback verification failure
    badPkg.rels.addRelationship(
      'ppt/presentation.xml',
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide',
      'ppt/slides/nonExistentSlide999.xml',
    );

    const adapter = new OoxmlDocumentAdapter();
    await expect(adapter.saveAndVerifyReadback(targetPath, badReplica)).rejects.toThrow(
      /OPC readback verification failed/,
    );

    // No leftover .tmp.*.pptx files
    expect(readdirSync(dir)).toEqual(['protected.pptx']);
    // Original file on disk is 100% byte-identical!
    expect(Buffer.compare(readFileSync(targetPath), Buffer.from(originalBytes))).toBe(0);
  });

  it('detects corrupt ZIP, malformed XML, missing Content_Types coverage, duplicate cNvPr IDs, and splits runs across paragraph boundaries', () => {
    // 1. Corrupt ZIP
    const corruptZipReport = verifyPptxBytesIntegrity(new Uint8Array([0x00, 0x01, 0x02, 0x03]));
    expect(corruptZipReport.valid).toBe(false);
    expect(corruptZipReport.zipValid).toBe(false);

    // 2. Cross-paragraph UTF-16 getRange run splitting + removeList + setEnd/setStart on Line
    const baseBytes = createBlankPptxBytes();
    const replica = OoxmlWorkspaceReplica.fromPptxBytes(baseBytes);
    const app = createSlidesApp(replica);
    const slide = app.getActivePresentation().appendSlide();

    // "Alpha\nBeta" -> 'Alpha' [0..5), '\n' [5..6), 'Beta' [6..10)
    // Range [3, 8) spans "ha" in paragraph 0 + "\n" + "Be" in paragraph 1!
    const box = slide.insertTextBox('Alpha\nBeta', 40, 40, 300, 80);
    box.getText().applyListPreset(app.ListPreset.DIGIT_ALPHA_ROMAN);
    box.getText().getListStyle().removeList();
    box.getText().getRange(3, 8).getTextStyle().setBold(true).setForegroundColor('#DC2626');

    const line = slide.insertLine(app.LineCategory.CURVED, 100, 200, 300, 280);
    line.setStart(320, 300).setEnd(80, 180);

    const validOut = replica.toPptxBytes();
    expect(verifyPptxBytesIntegrity(validOut).valid).toBe(true);

    const reopened = OoxmlWorkspaceReplica.fromPptxBytes(validOut).toSlideTree();
    const reopenedShape = reopened.pages[0]?.elements[0];
    expect(reopenedShape?.kind).toBe('SHAPE');
    if (reopenedShape?.kind === 'SHAPE') {
      expect(reopenedShape.isList).toBeUndefined();
      expect(reopenedShape.style?.runs).toMatchObject([
        { start: 0, end: 3 },
        { start: 3, end: 5, bold: true, colorHex: '#DC2626' },
        { start: 6, end: 8, bold: true, colorHex: '#DC2626' },
        { start: 8, end: 10 },
      ]);
    }

    // 3. Inject malformed XML, unlisted binary extension, and duplicate cNvPr ID and verify detection
    const tampered = unzipSync(validOut);
    const enc = new TextEncoder();
    tampered['ppt/custom/mystery.bin'] = new Uint8Array([1, 2, 3]);
    const slideXml = new TextDecoder().decode(tampered['ppt/slides/slide1.xml']!);
    tampered['ppt/slides/slide1.xml'] = enc.encode(
      slideXml.replace('id="3"', 'id="2"'), // duplicate cNvPr id="2"
    );
    const dupReport = verifyPptxBytesIntegrity(
      OoxmlWorkspaceReplica.fromPptxBytes(validOut).getOpcPackage()
        ? (() => {
            const pkg = OoxmlWorkspaceReplica.fromPptxBytes(validOut).getOpcPackage()!;
            pkg.setBinaryPart('ppt/custom/mystery.bin', new Uint8Array([1, 2, 3]));
            pkg.setBinaryPart(
              'ppt/slides/slide1.xml',
              enc.encode(slideXml.replace('id="3"', 'id="2"')),
            );
            return pkg.toPptxBytes();
          })()
        : validOut,
    );
    expect(dupReport.valid).toBe(false);
    expect(dupReport.missingContentTypeParts).toContain('ppt/custom/mystery.bin');
    expect(dupReport.duplicateShapeIds).toContain('ppt/slides/slide1.xml#cNvPr:2');

    const badXmlPkg = OoxmlWorkspaceReplica.fromPptxBytes(validOut).getOpcPackage()!;
    badXmlPkg.setBinaryPart('ppt/tableStyles.xml', enc.encode('<a:tblStyleLst><unclosed></a:tblStyleLst>'));
    const malformedReport = verifyPptxBytesIntegrity(badXmlPkg.toPptxBytes());
    expect(malformedReport.valid).toBe(false);
    expect(malformedReport.malformedXmlParts).toContain('ppt/tableStyles.xml');
  });
});
