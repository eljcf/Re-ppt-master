import { describe, expect, it } from 'vitest';
import {
  formatPt,
  formatSlideTree,
  hasBoxDrawingCharacters,
  parsePageRangeSpec,
  type SlideTreeJson,
  type SlideTreePresentationNode,
} from '@re-ppt-master/slidetree';

const SAMPLE_TREE: SlideTreePresentationNode = {
  slideCount: 2,
  widthPt: 960.0,
  heightPt: 540.0,
  pages: [
    {
      pageIndex: 0,
      id: 'p01',
      backgroundHex: '#FFFFFF',
      hasNotes: true,
      elements: [
        {
          kind: 'SHAPE',
          id: 'e01',
          role: 'TITLE',
          bounds: { x: 48, y: 36.0, w: 864, h: 48 },
          text: '2026 年度平台架构演进',
        },
        {
          kind: 'SHAPE',
          id: 'e02',
          bounds: { x: 72, y: 180.5, w: 252, h: 280 },
          isList: true,
          text: '高可用网关\n全球多活 SLA 提升至 99.95%',
        },
        {
          kind: 'IMAGE',
          id: 'e03',
          bounds: { x: 356, y: 180, w: 252, h: 180 },
          alt: '数据中心拓扑图',
        },
        {
          kind: 'TABLE',
          id: 'e04',
          rows: 4,
          columns: 3,
          bounds: { x: 640, y: 180, w: 252, h: 180 },
          hasMergedCells: true,
        },
      ],
    },
    {
      pageIndex: 1,
      id: 'p02',
      backgroundHex: '#F7F6F2',
      elements: [
        {
          kind: 'LINE',
          id: 'e05',
          category: 'STRAIGHT',
          connector: { fromElementId: 'e01', fromSite: 2, toElementId: 'e02', toSite: 0 },
          bounds: { x: 120, y: 90, w: 240, h: 0 },
        },
        {
          kind: 'UNSUPPORTED',
          id: 'e06',
          nativeType: 'chart',
          bounds: { x: 80, y: 140, w: 800, h: 340 },
        },
      ],
    },
  ],
};

describe('@re-ppt-master/slidetree compact text serializer', () => {
  it('renders 2-space indented SlideTree with zero box-drawing characters, trimmed pt decimals, and UNSUPPORTED tags', () => {
    const out = formatSlideTree(SAMPLE_TREE);

    expect(hasBoxDrawingCharacters(out)).toBe(false);
    expect(out).not.toContain('├──');
    expect(out).not.toContain('└──');
    expect(out).not.toContain('960.0');

    const lines = out.split('\n');
    expect(lines[0]).toBe('Presentation (slideCount=2, size=960x540pt)');
    expect(lines[1]).toBe('  Page 0 [p01] bg=#FFFFFF (4) [notes]');
    expect(lines[2]).toBe('    SHAPE [e01] TITLE (48,36 864x48) "2026 年度平台架构演进"');
    expect(lines[3]).toBe(
      '    SHAPE [e02] (72,180.5 252x280) [list] "高可用网关\\n全球多活 SLA 提升至 99.95%"',
    );
    expect(lines[4]).toBe('    IMAGE [e03] (356,180 252x180) alt="数据中心拓扑图"');
    expect(lines[5]).toBe('    TABLE [e04] 4x3 (640,180 252x180) [merged]');
    expect(lines[6]).toBe('  Page 1 [p02] bg=#F7F6F2 (2)');
    expect(lines[7]).toBe('    LINE [e05] STRAIGHT connector e01#2->e02#0 (120,90 240x0)');
    expect(lines[8]).toBe('    UNSUPPORTED(CHART) [e06] (80,140 800x340)');
  });

  it('outputs compact line-text for --fields by default and emits JSON only when json=true', () => {
    const compactText = formatSlideTree(SAMPLE_TREE, { fields: ['text'] });
    expect(compactText).not.toContain('"elementId"');
    expect(compactText).not.toContain('{');
    expect(compactText).toBe(
      [
        'Page 0 [p01]',
        '  e01 SHAPE "2026 年度平台架构演进"',
        '  e02 SHAPE "高可用网关\\n全球多活 SLA 提升至 99.95%"',
      ].join('\n'),
    );

    const explicitJson = formatSlideTree(SAMPLE_TREE, { pageIndices: [1], json: true });
    const parsed = JSON.parse(explicitJson) as SlideTreeJson;
    expect(parsed.version).toBe('1.0');
    expect(parsed.presentation.slideCount).toBe(2);
    expect(parsed.slides).toHaveLength(1);
    expect(parsed.slides[0]?.id).toBe('p02');
    expect(parsed.pages).toHaveLength(1);
    expect(parsed.pages[0]?.id).toBe('p02');
  });

  it('normalizes pt decimals including -0, .0, and 1-2 non-zero decimal places', () => {
    expect(formatPt(-0)).toBe('0');
    expect(formatPt(-0.001)).toBe('0');
    expect(formatPt(48.0)).toBe('48');
    expect(formatPt(180.5)).toBe('180.5');
    expect(formatPt(152.5)).toBe('152.5');
    expect(formatPt(33.333)).toBe('33.33');
  });

  it('parses page range specifications ("0,2,4-6") with deduplication/sorting and throws RangeError on malformed tokens', () => {
    expect(parsePageRangeSpec('0,2,4-6')).toEqual([0, 2, 4, 5, 6]);
    expect(parsePageRangeSpec(' 4-6 , 2 , 5 , 0 , 2-3 ')).toEqual([0, 2, 3, 4, 5, 6]);
    expect(parsePageRangeSpec('3-3')).toEqual([3]);

    expect(() => parsePageRangeSpec('')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('   ')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('0,,2')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('0,abc')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('-1')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('6-4')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('2-')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('1.5')).toThrow(RangeError);
    expect(() => parsePageRangeSpec('1-2-3')).toThrow(RangeError);

    const multiPageDeck: SlideTreePresentationNode = {
      slideCount: 6,
      widthPt: 960,
      heightPt: 540,
      pages: [0, 1, 2, 3, 4, 5].map((idx) => ({
        pageIndex: idx,
        id: `p${idx}`,
        backgroundHex: '#FFFFFF',
        elements: [
          {
            kind: 'SHAPE',
            id: `s${idx}`,
            bounds: { x: 10, y: 10, w: 100, h: 40 },
            text: `Slide ${idx}`,
          },
        ],
      })),
    };

    const sliced = formatSlideTree(multiPageDeck, { pagesSpec: '0,2,4-5' });
    expect(sliced).toBe(
      [
        'Presentation (slideCount=6, size=960x540pt)',
        '  Page 0 [p0] bg=#FFFFFF (1)',
        '    SHAPE [s0] (10,10 100x40) "Slide 0"',
        '  Page 2 [p2] bg=#FFFFFF (1)',
        '    SHAPE [s2] (10,10 100x40) "Slide 2"',
        '  Page 4 [p4] bg=#FFFFFF (1)',
        '    SHAPE [s4] (10,10 100x40) "Slide 4"',
        '  Page 5 [p5] bg=#FFFFFF (1)',
        '    SHAPE [s5] (10,10 100x40) "Slide 5"',
      ].join('\n'),
    );
  });

  it('renders nested GROUP hierarchies, presentation theme header, page layout/hidden flags, geometries, connectors with unbound ?, and UNSUPPORTED titles', () => {
    const complexDeck: SlideTreePresentationNode = {
      slideCount: 1,
      widthPt: 960,
      heightPt: 540,
      theme: {
        name: 'Corporate Modern',
        colors: { dk1: '#000000', lt1: '#FFFFFF' },
      },
      pages: [
        {
          pageIndex: 0,
          id: 'p257',
          layoutName: 'TWO_COLUMNS',
          backgroundHex: 'gradient(#1E293B->#0F172A)',
          isHidden: true,
          elements: [
            {
              kind: 'LINE',
              id: 'p257_l1',
              category: 'BENT',
              connector: { fromElementId: 'p257_s3', fromSite: 2 },
              bounds: { x: 120, y: 90, w: 240, h: 0 },
              arrow: 'end',
            },
            {
              kind: 'LINE',
              id: 'p257_l2',
              category: 'CURVED',
              connector: { toElementId: 'p257_s4', toSite: 0 },
              bounds: { x: 120, y: 120, w: 180, h: 40 },
              arrow: 'both',
            },
            {
              kind: 'GROUP',
              id: 'g_outer',
              bounds: { x: 72, y: 140, w: 252, h: 320 },
              children: [
                {
                  kind: 'SHAPE',
                  id: 'g_card_bg',
                  geometryType: 'ROUND_RECTANGLE',
                  bounds: { x: 72, y: 140, w: 252, h: 320 },
                  rotationDeg: 15,
                  hasLink: true,
                  hasFormula: true,
                  text: '核心指标卡',
                },
                {
                  kind: 'SHAPE',
                  id: 'g_plain_rect',
                  geometryType: 'RECTANGLE',
                  bounds: { x: 80, y: 150, w: 100, h: 20 },
                  rotationDeg: 0,
                  text: '默认矩形省略几何名',
                },
                {
                  kind: 'GROUP',
                  id: 'g_inner',
                  bounds: { x: 92, y: 180, w: 120, h: 60 },
                  children: [
                    {
                      kind: 'IMAGE',
                      id: 'g1_child',
                      bounds: { x: 92, y: 180, w: 48, h: 48 },
                      isCropped: true,
                      hasLink: true,
                      alt: '盾牌图标',
                    },
                    {
                      kind: 'SHAPE',
                      id: 'g1_label',
                      geometryType: 'TEXT_BOX',
                      bounds: { x: 148, y: 188, w: 64, h: 24 },
                      text: '99.99%',
                    },
                  ],
                },
              ],
            },
            {
              kind: 'UNSUPPORTED',
              id: 'p257_u1',
              nativeType: 'smartart',
              bounds: { x: 360, y: 140, w: 520, h: 320 },
              title: 'Architecture Flow',
            },
          ],
        },
      ],
    };

    const treeOut = formatSlideTree(complexDeck);
    expect(hasBoxDrawingCharacters(treeOut)).toBe(false);
    expect(treeOut).toBe(
      [
        'Presentation (slideCount=1, size=960x540pt, theme="Corporate Modern")',
        '  Page 0 [p257] layout=TWO_COLUMNS bg=gradient(#1E293B->#0F172A) (4) [hidden]',
        '    LINE [p257_l1] BENT connector p257_s3#2->? (120,90 240x0) arrow=end',
        '    LINE [p257_l2] CURVED connector ?->p257_s4#0 (120,120 180x40) arrow=both',
        '    GROUP [g_outer] (72,140 252x320) (3)',
        '      SHAPE [g_card_bg] ROUND_RECTANGLE (72,140 252x320) rot=15 [link] [formula] "核心指标卡"',
        '      SHAPE [g_plain_rect] (80,150 100x20) "默认矩形省略几何名"',
        '      GROUP [g_inner] (92,180 120x60) (2)',
        '        IMAGE [g1_child] (92,180 48x48) [crop] [link] alt="盾牌图标"',
        '        SHAPE [g1_label] (148,188 64x24) "99.99%"',
        '    UNSUPPORTED(SMARTART) [p257_u1] (360,140 520x320) title="Architecture Flow"',
      ].join('\n'),
    );

    // Filtering by GROUP ID includes its entire subtree in both tree mode and --fields mode
    const groupTreeFiltered = formatSlideTree(complexDeck, { elementIds: ['g_inner'] });
    expect(groupTreeFiltered).toBe(
      [
        'Presentation (slideCount=1, size=960x540pt, theme="Corporate Modern")',
        '  Page 0 [p257] layout=TWO_COLUMNS bg=gradient(#1E293B->#0F172A) (1) [hidden]',
        '    GROUP [g_inner] (92,180 120x60) (2)',
        '      IMAGE [g1_child] (92,180 48x48) [crop] [link] alt="盾牌图标"',
        '      SHAPE [g1_label] (148,188 64x24) "99.99%"',
      ].join('\n'),
    );

    const groupFieldsFiltered = formatSlideTree(complexDeck, {
      elementIds: ['g_outer'],
      fields: ['text'],
    });
    expect(groupFieldsFiltered).toBe(
      [
        'Page 0 [p257]',
        '  g_card_bg SHAPE "核心指标卡"',
        '  g_plain_rect SHAPE "默认矩形省略几何名"',
        '  g1_label SHAPE "99.99%"',
      ].join('\n'),
    );

    // Filtering by nested child inside a GROUP locates that descendant cleanly
    const nestedChildTree = formatSlideTree(complexDeck, { elementIds: ['g1_child'] });
    expect(nestedChildTree).toBe(
      [
        'Presentation (slideCount=1, size=960x540pt, theme="Corporate Modern")',
        '  Page 0 [p257] layout=TWO_COLUMNS bg=gradient(#1E293B->#0F172A) (1) [hidden]',
        '    IMAGE [g1_child] (92,180 48x48) [crop] [link] alt="盾牌图标"',
      ].join('\n'),
    );

    const nestedChildGeo = formatSlideTree(complexDeck, {
      elementIds: ['g1_label'],
      fields: ['text', 'geo'],
    });
    expect(nestedChildGeo).toBe('Page 0 [p257]\n  g1_label SHAPE "99.99%" (148,188 64x24)');
  });

  it('truncates SHAPE text at 80 Unicode code points (and IMAGE alt / TABLE summary at 60) in tree mode, with ZERO truncation in --fields text', () => {
    // >120 Unicode code points including emojis (surrogate pairs), embedded newline inside first 80 chars, and CJK
    const longParagraph1 = '🚀'.repeat(30) + '核心推理延迟下降55%并实现全球跨区域多活容灾切换能力验证';
    const longParagraph2 = '第二段完整保留：单节点并发吞吐提升至3.2倍，P99稳定在80ms以内，支持零停机热升级与全链路秒级回滚。';
    const fullText = `${longParagraph1}\n${longParagraph2}`;
    expect(Array.from(fullText).length).toBeGreaterThan(110);

    const exact80Text = '甲'.repeat(80);
    const longAlt = '图'.repeat(65);
    const longTableSummary = '列'.repeat(62);

    const deck: SlideTreePresentationNode = {
      slideCount: 1,
      widthPt: 960,
      heightPt: 540,
      pages: [
        {
          pageIndex: 0,
          id: 'p_trunc',
          backgroundHex: '#FFFFFF',
          elements: [
            {
              kind: 'SHAPE',
              id: 's_long',
              bounds: { x: 48, y: 36, w: 864, h: 120 },
              text: fullText,
            },
            {
              kind: 'SHAPE',
              id: 's_exact80',
              bounds: { x: 48, y: 170, w: 864, h: 40 },
              text: exact80Text,
            },
            {
              kind: 'SHAPE',
              id: 's_empty',
              bounds: { x: 0, y: 0, w: 960, h: 540 },
              text: '   ',
            },
            {
              kind: 'IMAGE',
              id: 'img_long_alt',
              bounds: { x: 48, y: 220, w: 200, h: 120 },
              alt: longAlt,
            },
            {
              kind: 'TABLE',
              id: 'tbl_long_preview',
              rows: 2,
              columns: 3,
              bounds: { x: 300, y: 220, w: 400, h: 120 },
              textSummary: longTableSummary,
              fullTextMatrix: '模块|吞吐量|可用性\n网关层|120k QPS|99.99%\n计算层|45k QPS|99.95%',
            },
          ],
        },
      ],
    };

    const defaultTree = formatSlideTree(deck);
    const expected80Prefix = Array.from(fullText).slice(0, 80).join('').replace(/\n/g, '\\n');
    expect(defaultTree).toContain(`SHAPE [s_long] (48,36 864x120) "${expected80Prefix}..."`);
    expect(defaultTree).toContain(`SHAPE [s_exact80] (48,170 864x40) "${exact80Text}"`);
    expect(defaultTree).toContain('SHAPE [s_empty] (0,0 960x540)');
    expect(defaultTree).not.toContain('[s_empty] (0,0 960x540) "');
    expect(defaultTree).toContain(`alt="${'图'.repeat(60)}..."`);
    expect(defaultTree).toContain(`TABLE [tbl_long_preview] 2x3 (300,220 400x120) "${'列'.repeat(60)}..."`);

    // --fields text MUST NEVER truncate and MUST filter out empty/decorative elements
    const fieldsText = formatSlideTree(deck, { fields: ['text'] });
    expect(fieldsText).not.toContain('...');
    expect(fieldsText).not.toContain('s_empty');
    expect(fieldsText).not.toContain('img_long_alt');
    expect(fieldsText).toBe(
      [
        'Page 0 [p_trunc]',
        `  s_long SHAPE "${longParagraph1}\\n${longParagraph2}"`,
        `  s_exact80 SHAPE "${exact80Text}"`,
        '  tbl_long_preview TABLE "模块|吞吐量|可用性\\n网关层|120k QPS|99.99%\\n计算层|45k QPS|99.95%"',
      ].join('\n'),
    );
  });

  it('formats --fields style, --fields table (merged cells), --fields notes, --fields theme, --fields geo, and multi-field combinations per spec §5.2', () => {
    const richDeck: SlideTreePresentationNode = {
      slideCount: 1,
      widthPt: 960,
      heightPt: 540,
      theme: {
        name: 'Office Theme',
        colors: {
          dk1: '#000000',
          lt1: '#FFFFFF',
          dk2: '#1F497D',
          lt2: '#EEECE1',
          accent1: '#4F81BD',
          accent2: '#C0504D',
          accent3: '#9BBB59',
          accent4: '#8064A2',
          accent5: '#4BACC6',
          accent6: '#F79646',
        },
        majorFont: 'Calibri Light',
        majorEaFont: 'PingFang SC',
        minorFont: 'Calibri',
        minorEaFont: 'PingFang SC',
        layouts: ['TITLE', 'TITLE_AND_BODY', 'SECTION_HEADER', 'TWO_COLUMNS', 'BLANK'],
      },
      pages: [
        {
          pageIndex: 0,
          id: 'p256',
          backgroundHex: '#FFFFFF',
          hasNotes: true,
          notesText:
            '各位下午好，这一页重点展示本季度核心架构在网关接入、推理计算与向量检索三个维度的性能提升。',
          elements: [
            {
              kind: 'SHAPE',
              id: 'p256_s2',
              role: 'TITLE',
              bounds: { x: 48, y: 36, w: 864, h: 48 },
              text: '核心架构升级概览',
              style: {
                fontFamily: 'PingFang SC',
                fontSizePt: 28,
                bold: true,
                colorHex: '#1A1A1A',
                align: 'LEFT',
                valign: 'MIDDLE',
              },
            },
            {
              kind: 'SHAPE',
              id: 'p256_s3',
              bounds: { x: 72, y: 180, w: 252, h: 280 },
              rotationDeg: 90,
              isList: true,
              text: '340%\n吞吐提升',
              style: {
                fillHex: '#F5F7FA',
                strokeHex: '#E5E7EB',
                strokeWeightPt: 1,
                fontFamily: 'PingFang SC',
                fontSizePt: 14,
                lineSpacing: 1.3,
                italic: true,
                colorHex: '#333333',
                align: 'LEFT',
                valign: 'TOP',
                runs: [
                  { start: 0, end: 3, fontSizePt: 34, bold: true, colorHex: '#2563EB' },
                  { start: 3, end: 4, fontSizePt: 14, colorHex: '#64748B' },
                ],
              },
            },
            {
              kind: 'IMAGE',
              id: 'p256_s4',
              bounds: { x: 356, y: 180, w: 252, h: 180 },
              isCropped: true,
              style: {
                strokeHex: '#CBD5E1',
                strokeWeightPt: 1.5,
              },
            },
            {
              kind: 'TABLE',
              id: 'p256_s5',
              rows: 4,
              columns: 3,
              bounds: { x: 640, y: 180, w: 252, h: 180 },
              colWidthsPt: [84, 84, 84],
              rowHeightsPt: [36, 48, 48, 48],
              cells: [
                {
                  r: 0,
                  c: 0,
                  rowSpan: 1,
                  colSpan: 3,
                  fillHex: '#1E293B',
                  colorHex: '#FFFFFF',
                  bold: true,
                  text: '核心子系统性能基准对比',
                },
                { r: 0, c: 1, mergedInto: [0, 0], text: '' },
                { r: 0, c: 2, mergedInto: [0, 0], text: '' },
                { r: 1, c: 0, text: '网关接入层' },
                { r: 1, c: 1, text: '120k QPS' },
                { r: 1, c: 2, text: '99.99%' },
                { r: 2, c: 0, text: '推理计算层' },
                { r: 2, c: 1, text: '45k QPS' },
                { r: 2, c: 2, text: '99.95%' },
                { r: 3, c: 0, text: '向量检索层' },
                { r: 3, c: 1, text: '85k QPS' },
                { r: 3, c: 2, text: '99.98%' },
              ],
            },
          ],
        },
      ],
    };

    // 1. --fields style
    expect(formatSlideTree(richDeck, { fields: ['style'] })).toBe(
      [
        'Page 0 [p256] bg=#FFFFFF',
        '  p256_s2 SHAPE TITLE font="PingFang SC" size=28 bold color=#1A1A1A align=LEFT valign=MIDDLE',
        '  p256_s3 SHAPE fill=#F5F7FA stroke=#E5E7EB/1 font="PingFang SC" size=14 lineSpacing=1.3 italic color=#333333 align=LEFT valign=TOP [list] runs=[0..3:size=34,bold,#2563EB; 3..4:size=14,#64748B]',
        '  p256_s4 IMAGE stroke=#CBD5E1/1.5 [crop]',
      ].join('\n'),
    );

    // 2. --fields table
    expect(formatSlideTree(richDeck, { fields: ['table'] })).toBe(
      [
        'Page 0 [p256]',
        '  p256_s5 TABLE 4x3 (640,180 252x180) cols=[84,84,84] rows=[36,48,48,48]',
        '    [0,0] span=1x3 fill=#1E293B color=#FFFFFF bold "核心子系统性能基准对比"',
        '    [0,1] ->[0,0]',
        '    [0,2] ->[0,0]',
        '    [1,0] "网关接入层" | [1,1] "120k QPS" | [1,2] "99.99%"',
        '    [2,0] "推理计算层" | [2,1] "45k QPS" | [2,2] "99.95%"',
        '    [3,0] "向量检索层" | [3,1] "85k QPS" | [3,2] "99.98%"',
      ].join('\n'),
    );

    // 3. --fields text reconstructs table text from cells when fullTextMatrix is absent
    expect(formatSlideTree(richDeck, { elementIds: ['p256_s5'], fields: ['text'] })).toBe(
      [
        'Page 0 [p256]',
        '  p256_s5 TABLE "核心子系统性能基准对比\\n网关接入层|120k QPS|99.99%\\n推理计算层|45k QPS|99.95%\\n向量检索层|85k QPS|99.98%"',
      ].join('\n'),
    );

    // 4. --fields notes
    expect(formatSlideTree(richDeck, { fields: ['notes'] })).toBe(
      [
        'Page 0 [p256] [notes]',
        '  "各位下午好，这一页重点展示本季度核心架构在网关接入、推理计算与向量检索三个维度的性能提升。"',
      ].join('\n'),
    );

    // 5. --fields theme
    expect(formatSlideTree(richDeck, { fields: ['theme'] })).toBe(
      [
        'Theme "Office Theme"',
        '  colors dk1=#000000 lt1=#FFFFFF dk2=#1F497D lt2=#EEECE1 accent1=#4F81BD accent2=#C0504D accent3=#9BBB59 accent4=#8064A2 accent5=#4BACC6 accent6=#F79646',
        '  fonts major="Calibri Light" (ea="PingFang SC") minor="Calibri" (ea="PingFang SC")',
        '  layouts ["TITLE", "TITLE_AND_BODY", "SECTION_HEADER", "TWO_COLUMNS", "BLANK"]',
      ].join('\n'),
    );

    // 6. --fields geo (with rotation) & multi-field text,style
    expect(
      formatSlideTree(richDeck, {
        elementIds: ['p256_s2', 'p256_s3'],
        fields: ['geo'],
      }),
    ).toBe(
      [
        'Page 0 [p256]',
        '  p256_s2 SHAPE (48,36 864x48)',
        '  p256_s3 SHAPE (72,180 252x280) rot=90',
      ].join('\n'),
    );

    expect(
      formatSlideTree(richDeck, {
        elementIds: ['p256_s2'],
        fields: ['text', 'style'],
      }),
    ).toBe(
      [
        'Page 0 [p256] bg=#FFFFFF',
        '  p256_s2 SHAPE TITLE "核心架构升级概览" font="PingFang SC" size=28 bold color=#1A1A1A align=LEFT valign=MIDDLE',
      ].join('\n'),
    );

    // 7. --json v1.0 schema + backward-compatible fields
    const richJson = JSON.parse(formatSlideTree(richDeck, { json: true })) as SlideTreeJson;
    expect(richJson.version).toBe('1.0');
    expect(richJson.presentation).toEqual({
      slideCount: 1,
      widthPt: 960,
      heightPt: 540,
      themeName: 'Office Theme',
      themeColors: richDeck.theme?.colors,
    });
    expect(richJson.slideCount).toBe(1);
    expect(richJson.widthPt).toBe(960);
    expect(richJson.heightPt).toBe(540);
    expect(richJson.pages).toHaveLength(1);
    expect(richJson.slides).toHaveLength(1);
    expect(richJson.slides[0]?.elements[0]).toMatchObject({
      id: 'p256_s2',
      kind: 'SHAPE',
      placeholderRole: 'TITLE',
      boxPt: { x: 48, y: 36, w: 864, h: 48 },
      text: '核心架构升级概览',
    });
    expect(richJson.slides[0]?.elements[3]).toMatchObject({
      id: 'p256_s5',
      kind: 'TABLE',
      flags: ['merged'],
      tableMeta: {
        rows: 4,
        cols: 3,
        merged: true,
      },
    });
  });
});
