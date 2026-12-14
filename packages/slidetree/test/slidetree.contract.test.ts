import { describe, expect, it } from 'vitest';
import {
  formatSlideTree,
  hasBoxDrawingCharacters,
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
    const parsed = JSON.parse(explicitJson) as { pages: Array<{ id: string }> };
    expect(parsed.pages).toHaveLength(1);
    expect(parsed.pages[0]?.id).toBe('p02');
  });
});
