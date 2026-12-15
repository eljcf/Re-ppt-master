import { execFileSync } from 'node:child_process';
import { cpSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  BUILTIN_API_ENTRIES,
  BUILTIN_ENUM_ENTRIES,
  BUILTIN_FALLBACK_ROUTES,
  BUILTIN_MISGUESS_ENTRIES,
  type DocSearchHit,
  extractApiCatalogFromScriptApiSource,
  formatDocEntryCompact,
  formatDocSearchResults,
  OfflineDocIndex,
  stemEnglishToken,
  tokenizeBilingual,
  trigramCosineSimilarity,
  verifyCatalogFreshness,
} from '@re-ppt-master/doc-index';

const THIS_DIR = dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = resolve(THIS_DIR, '../../..');
const SCRIPT_API_SRC_DIR = resolve(REPO_ROOT, 'packages/script-api/src');

describe('@re-ppt-master/doc-index — Build-time TS AST Extractor & Freshness Guard', () => {
  it('verifies 100% single-source-of-truth freshness against live packages/script-api/src', () => {
    const freshness = verifyCatalogFreshness(SCRIPT_API_SRC_DIR);
    expect(freshness).toEqual({ fresh: true });
  });

  it('extracts all 11 exported as-const enums and >= 55 public AST methods while skipping @internal and _-prefixed members', () => {
    const extracted = extractApiCatalogFromScriptApiSource(SCRIPT_API_SRC_DIR);

    expect(extracted.enums.map((e) => e.enumName)).toEqual([
      'ShapeType',
      'LineCategory',
      'ContentAlignment',
      'ParagraphAlignment',
      'ListPreset',
      'PredefinedLayout',
      'PlaceholderType',
      'ThemeColorType',
      'DashStyle',
      'ArrowStyle',
      'PageElementType',
    ]);
    expect(BUILTIN_ENUM_ENTRIES).toHaveLength(11);

    expect(extracted.apis.length).toBeGreaterThanOrEqual(55);
    expect(BUILTIN_API_ENTRIES.length).toBe(extracted.apis.length);

    const symbols = new Set(extracted.apis.map((a) => a.symbol));

    // Must cover all required core + extension classes
    const expectedSymbols = [
      'Presentation.getSlides',
      'Presentation.appendSlide',
      'Presentation.replaceAllText',
      'Slide.insertTextBox',
      'Slide.insertShape',
      'Slide.insertImage',
      'Slide.insertLine',
      'Slide.insertTable',
      'Slide.insertSvgFragment',
      'PageElement.getLeft',
      'PageElement.bringToFront',
      'PageElement.remove',
      'Shape.setContentAlignment',
      'Shape.getText',
      'Shape.getFill',
      'Shape.getBorder',
      'Image.replace',
      'Line.setStartConnection',
      'Line.setEndArrow',
      'Table.getCell',
      'Table.mergeCells',
      'TableCell.getText',
      'TableCell.setFillColor',
      'TableRow.getCell',
      'TableColumn.getCell',
      'Group.getChildren',
      'TextRange.setText',
      'TextRange.getRange',
      'TextStyle.setFontSize',
      'TextStyle.setBold',
      'ParagraphStyle.setParagraphAlignment',
      'ListStyle.applyListPreset',
      'Border.setWeight',
      'SolidFill.setSolidFill',
      'PageBackground.setSolidFill',
      'NotesPage.getSpeakerNotesShape',
      'DeckBuilder.create',
      'DeckBuilder.fromActive',
      'DeckBuildSession.addStructuredSlide',
      'DeckBuildSession.insertNativeChart',
      'DeckBuildSession.insertFormula',
      'TemplateRegistry.list',
      'TemplateRegistry.inspectTemplate',
    ];
    for (const sym of expectedSymbols) {
      expect(symbols.has(sym), `Expected AST catalog to contain ${sym}`).toBe(true);
    }

    // Must skip @internal and _-prefixed methods
    for (const sym of symbols) {
      const methodPart = sym.split('.')[1] ?? '';
      expect(methodPart.startsWith('_')).toBe(false);
    }
    expect(symbols.has('Slide.hydrateElement')).toBe(false);
    expect(symbols.has('PageElement._bindParentGroup')).toBe(false);
    expect(symbols.has('Table._getCellMetaInternal')).toBe(false);

    // Must expand referenced *Name enum hints automatically
    const contentAlign = extracted.apis.find((a) => a.symbol === 'Shape.setContentAlignment');
    expect(contentAlign?.enumHint).toBe(
      'ContentAlignmentName (SlidesApp.ContentAlignment): TOP | MIDDLE | BOTTOM',
    );
  });

  it('detects stale catalog drift when script-api source signatures change', () => {
    const tempSrc = mkdtempSync(join(tmpdir(), 're-ppt-doc-freshness-'));
    try {
      cpSync(SCRIPT_API_SRC_DIR, tempSrc, { recursive: true });
      const modelsFile = join(tempSrc, 'models.ts');
      const mutated = readFileSync(modelsFile, 'utf8').replace(
        'public getId(): string {',
        'public getId(): string {\n    return this.id;\n  }\n  public brandNewUnindexedMethod(flag: boolean): number { return flag ? 1 : 0;',
      );
      writeFileSync(modelsFile, mutated, 'utf8');

      const check = verifyCatalogFreshness(tempSrc);
      expect(check.fresh).toBe(false);
      expect(check.diffSummary).toContain('Presentation.brandNewUnindexedMethod');
    } finally {
      rmSync(tempSrc, { recursive: true, force: true });
    }
  });
});

describe('@re-ppt-master/doc-index — 4-Channel Recall & RRF Fusion Search Engine', () => {
  const doc = new OfflineDocIndex();

  it('Channel 1: short-circuits exact symbols (case-insensitive) and bare method names', () => {
    const exactFull = doc.search('shape.setcontentalignment', { limit: 1 });
    expect(exactFull[0]?.entry.kind).toBe('api');
    if (exactFull[0]?.entry.kind === 'api') {
      expect(exactFull[0].entry.symbol).toBe('Shape.setContentAlignment');
    }

    const exactBare = doc.search('mergeCells', { limit: 1 });
    expect(exactBare[0]?.entry.kind).toBe('api');
    if (exactBare[0]?.entry.kind === 'api') {
      expect(exactBare[0].entry.symbol).toBe('Table.mergeCells');
    }

    const deckSessionMethod = doc.search('insertFormula', { limit: 1 });
    expect(deckSessionMethod[0]?.entry.kind).toBe('api');
    if (deckSessionMethod[0]?.entry.kind === 'api') {
      expect(deckSessionMethod[0].entry.symbol).toBe('DeckBuildSession.insertFormula');
    }
  });

  it('Channel 1: auto-corrects GAS, python-pptx, and HTML DOM misguesses', () => {
    expect(formatDocSearchResults(doc.search('Shape.setText', { limit: 1 }))).toBe(
      'Unsupported: Shape.setText\nFix: call getText().setText() instead',
    );

    const misguessExpectations: ReadonlyArray<readonly [string, string]> = [
      ['Shape.getTextString', 'asString()'],
      ['Shape.setFontSize', 'getTextStyle().setFontSize'],
      ['Shape.setFontColor', 'setForegroundColor'],
      ['TableCell.setText', 'cell.getText().setText'],
      ['Slide.addShape', 'slide.insertShape'],
      ['slide.shapes.add_textbox', 'slide.insertTextBox'],
      ['Slide.addTextBox', 'slide.insertTextBox'],
      ['Image.setUrl', 'image.replace'],
      ['Image.setSource', 'image.replace'],
      ['Shape.delete', 'element.remove()'],
      ['Slide.deleteSlide', 'slide.remove()'],
      ['Presentation.save', 'automatically'],
      ['Presentation.saveAndClose', 'automatically'],
    ];

    for (const [badQuery, expectedFixFragment] of misguessExpectations) {
      const hits: readonly DocSearchHit[] = doc.search(badQuery, { limit: 1 });
      expect(hits[0]?.entry.kind, `Expected ${badQuery} to hit misguess`).toBe('misguess');
      const formatted = formatDocSearchResults(hits);
      expect(formatted).toContain('Unsupported:');
      expect(formatted).toContain(expectedFixFragment);
    }
  });

  it('Channel 2: resolves bilingual natural-language queries via BM25F, light stemming, and Chinese domain vocab + 2-grams', () => {
    expect(stemEnglishToken('alignment')).toBe(stemEnglishToken('align'));
    expect(stemEnglishToken('replaced')).toBe(stemEnglishToken('replace'));
    expect(stemEnglishToken('images')).toBe(stemEnglishToken('image'));

    const cjkTokens = tokenizeBilingual('设置文本框垂直居中');
    expect(cjkTokens).toContain('垂直居中');
    expect(cjkTokens).toContain('文本框');

    const r1 = formatDocSearchResults(doc.search('设置文本框垂直居中', { limit: 1 }));
    expect(r1).toContain('Shape.setContentAlignment');
    expect(r1).toContain('TOP | MIDDLE | BOTTOM');

    const r2 = formatDocSearchResults(doc.search('原地替换图片保持裁剪', { limit: 1 }));
    expect(r2).toContain('Image.replace');

    const r3 = formatDocSearchResults(doc.search('局部文字加粗改字号', { limit: 3 }));
    expect(r3).toMatch(/TextRange\.getRange|TextStyle\.setBold|TextStyle\.setFontSize/);
    expect(r3).toContain('TextRange.getRange');

    const r4 = formatDocSearchResults(doc.search('合并表格单元格', { limit: 1 }));
    expect(r4).toContain('Table.mergeCells');

    const r5 = formatDocSearchResults(doc.search('插入可编辑原生柱状图', { limit: 1 }));
    expect(r5).toContain('DeckBuildSession.insertNativeChart');

    const r6 = formatDocSearchResults(doc.search('replace cropped images in place', { limit: 1 }));
    expect(r6).toContain('Image.replace');

    const r7 = formatDocSearchResults(doc.search('添加项目符号列表', { limit: 2 }));
    expect(r7).toContain('applyListPreset');

    const r8 = formatDocSearchResults(doc.search('插入LaTeX数学公式', { limit: 1 }));
    expect(r8).toContain('DeckBuildSession.insertFormula');
  });

  it('Channel 3: recovers from typos and vowel-dropped abbreviations via character 3-gram cosine similarity', () => {
    expect(trigramCosineSimilarity('setContentAlign', 'setContentAlignment')).toBeGreaterThan(0.75);

    const typo1 = formatDocSearchResults(doc.search('setContentAlign', { limit: 1 }));
    expect(typo1).toContain('Shape.setContentAlignment');

    const typo2 = formatDocSearchResults(doc.search('replceAllText', { limit: 1 }));
    expect(typo2).toContain('Presentation.replaceAllText');

    const typo3 = formatDocSearchResults(doc.search('replceAllTxt', { limit: 1 }));
    expect(typo3).toContain('Presentation.replaceAllText');

    const typo4 = formatDocSearchResults(doc.search('insrtTbl', { limit: 1 }));
    expect(typo4).toContain('Slide.insertTable');
  });

  it('Channel 4: routes long-tail non-script intents to fallback_op entries', () => {
    const fbTransition = formatDocSearchResults(
      doc.search('设置幻灯片页面转场平滑切换', { limit: 1 }),
    );
    expect(fbTransition).toContain('[fallback_op] update_page_transition');

    const fbTransitionAlias = formatDocSearchResults(
      doc.search('update_slide_transition', { limit: 1 }),
    );
    expect(fbTransitionAlias).toContain('[fallback_op] update_page_transition');

    const fbChart = formatDocSearchResults(doc.search('更新存量图表数据', { limit: 1 }));
    expect(fbChart).toContain('[fallback_op] update_chart_data');

    const fbPreview = formatDocSearchResults(doc.search('导出图片预览', { limit: 1 }));
    expect(fbPreview).toContain('[fallback_op] export_slide_previews');

    const fbMedia = formatDocSearchResults(doc.search('提取媒体资源', { limit: 1 }));
    expect(fbMedia).toContain('[fallback_op] extract_media');
  });

  it('enforces compact 2-5 line plain-text formatting and executes 10-query batch in < 15ms without loading typescript at runtime', () => {
    const allEntries = [
      ...BUILTIN_API_ENTRIES,
      ...BUILTIN_MISGUESS_ENTRIES,
      ...BUILTIN_FALLBACK_ROUTES,
    ];
    for (const entry of allEntries) {
      const formatted = formatDocEntryCompact(entry);
      const lineCount = formatted.split('\n').length;
      expect(lineCount).toBeGreaterThanOrEqual(2);
      expect(lineCount).toBeLessThanOrEqual(5);
      expect(formatted).not.toMatch(/[├└│─]/);
    }

    const batchQueries = [
      'Shape.setText',
      '设置文本框垂直居中',
      '原地替换图片保持裁剪',
      '局部文字加粗改字号',
      '合并表格单元格',
      '插入可编辑原生柱状图',
      'setContentAlign',
      'replceAllText',
      '设置幻灯片页面转场平滑切换',
      '导出图片预览',
    ];

    // Warm one search, then measure 10-query batch latency
    doc.search('Shape.getText');
    const t0 = performance.now();
    const batchResults = doc.searchBatch(batchQueries, { limit: 2 });
    const elapsedMs = performance.now() - t0;

    expect(Object.keys(batchResults)).toHaveLength(10);
    for (const q of batchQueries) {
      expect(batchResults[q]!.length).toBeGreaterThanOrEqual(1);
    }
    expect(elapsedMs).toBeLessThan(15);

    // Verify cold runtime search in isolated Node process does NOT load `typescript` and runs fast
    const distIndexUrl = new URL('../dist/index.js', import.meta.url).href;
    const probeStdout = execFileSync(
      process.execPath,
      [
        '-e',
        `
        import(${JSON.stringify(distIndexUrl)}).then(async (mod) => {
          const { createRequire } = await import('node:module');
          const req = createRequire(import.meta.url);
          const tsResolved = req.resolve('typescript');
          const idx = new mod.OfflineDocIndex();
          idx.search('Shape.getText', { limit: 1 });
          const tStart = performance.now();
          const res = idx.search('设置文本框垂直居中', { limit: 1 });
          const dt = performance.now() - tStart;
          const tsLoaded = Boolean(req.cache[tsResolved]);
          console.log(JSON.stringify({ dt, tsLoaded, sym: res[0]?.entry?.symbol }));
        });
        `,
      ],
      { encoding: 'utf8' },
    ).trim();

    const probe = JSON.parse(probeStdout) as { dt: number; tsLoaded: boolean; sym: string };
    expect(probe.tsLoaded).toBe(false);
    expect(probe.sym).toBe('Shape.setContentAlignment');
    expect(probe.dt).toBeLessThan(25);
  });
});
