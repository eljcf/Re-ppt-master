import {
  ContentAlignment,
  LineCategory,
  ListPreset,
  ShapeType,
} from '@re-ppt-master/script-api';

export interface ApiSymbolDocEntry {
  readonly kind: 'api';
  readonly symbol: string;
  readonly category: 'presentation' | 'slide' | 'shape' | 'text' | 'image' | 'line' | 'table' | 'extension';
  readonly via: string;
  readonly signature: string;
  readonly enumHint?: string;
  readonly keywords: readonly string[];
}

export interface MisguessDocEntry {
  readonly kind: 'misguess';
  readonly unsupportedSymbol: string;
  readonly aliases: readonly string[];
  readonly fix: string;
}

export interface FallbackRouteDocEntry {
  readonly kind: 'fallback';
  readonly operation: string;
  readonly summary: string;
  readonly runHint: string;
  readonly keywords: readonly string[];
}

export type DocCatalogEntry = ApiSymbolDocEntry | MisguessDocEntry | FallbackRouteDocEntry;

export const BUILTIN_API_ENTRIES: readonly ApiSymbolDocEntry[] = [
  {
    kind: 'api',
    symbol: 'Presentation.replaceAllText',
    category: 'presentation',
    via: 'SlidesApp.getActivePresentation()',
    signature: 'replaceAllText(findText: string, replaceText: string): number',
    keywords: ['替换全部文本', '批量替换文字', 'replace all text', 'find replace'],
  },
  {
    kind: 'api',
    symbol: 'Slide.insertTextBox',
    category: 'slide',
    via: 'SlidesApp.getActivePresentation().getSlides()[index]',
    signature: 'insertTextBox(text: string, leftPt: number, topPt: number, widthPt: number, heightPt: number): Shape',
    keywords: ['插入文本框', '新建文字', 'textbox', 'insert text'],
  },
  {
    kind: 'api',
    symbol: 'Slide.insertShape',
    category: 'slide',
    via: 'SlidesApp.getActivePresentation().getSlides()[index]',
    signature: 'insertShape(shapeType: ShapeTypeName, leftPt: number, topPt: number, widthPt: number, heightPt: number): Shape',
    enumHint: `ShapeTypeName (SlidesApp.ShapeType): ${Object.keys(ShapeType).join(' | ')}`,
    keywords: ['插入形状', '矩形', '圆角矩形', 'insert shape', 'rectangle'],
  },
  {
    kind: 'api',
    symbol: 'Slide.insertLine',
    category: 'line',
    via: 'SlidesApp.getActivePresentation().getSlides()[index]',
    signature: 'insertLine(lineCategory: LineCategoryName, startXPt: number, startYPt: number, endXPt: number, endYPt: number): Line',
    enumHint: `LineCategoryName (SlidesApp.LineCategory): ${Object.keys(LineCategory).join(' | ')}`,
    keywords: ['插入线条', '分割线', '连接线', 'straight line'],
  },
  {
    kind: 'api',
    symbol: 'Slide.insertTable',
    category: 'table',
    via: 'SlidesApp.getActivePresentation().getSlides()[index]',
    signature: 'insertTable(rows: number, columns: number, leftPt: number, topPt: number, widthPt: number, heightPt: number): Table',
    keywords: ['插入表格', '新建表格', 'table', 'rows columns'],
  },
  {
    kind: 'api',
    symbol: 'Slide.insertSvgFragment',
    category: 'extension',
    via: 'SlidesApp.getActivePresentation().getSlides()[index]',
    signature: 'insertSvgFragment(svgMarkup: string, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number): SvgFragmentSpec',
    keywords: ['SVG片段', '编译原生DrawingML', '高美感图表组件', 'svg fragment'],
  },
  {
    kind: 'api',
    symbol: 'Shape.setContentAlignment',
    category: 'shape',
    via: 'slide.getPageElementById(id).asShape()',
    signature: 'setContentAlignment(alignment: ContentAlignmentName): this',
    enumHint: `ContentAlignmentName (SlidesApp.ContentAlignment): ${Object.keys(ContentAlignment).join(' | ')}`,
    keywords: ['设置文本框垂直居中', '垂直对齐', '居中对齐', 'vertical center middle alignment'],
  },
  {
    kind: 'api',
    symbol: 'Shape.setFillColor',
    category: 'shape',
    via: 'slide.getPageElementById(id).asShape()',
    signature: 'setFillColor(hexColor: string): this',
    keywords: ['填充颜色', '背景色', 'fill color hex'],
  },
  {
    kind: 'api',
    symbol: 'TextRange.setText',
    category: 'text',
    via: 'shape.getText()',
    signature: 'setText(newText: string): this',
    keywords: ['修改文本', '设置文字内容', 'set text string'],
  },
  {
    kind: 'api',
    symbol: 'TextRange.applyListPreset',
    category: 'text',
    via: 'shape.getText()',
    signature: 'applyListPreset(preset: ListPresetName): this',
    enumHint: `ListPresetName (SlidesApp.ListPreset): ${Object.keys(ListPreset).join(' | ')}`,
    keywords: ['项目符号', '编号列表', 'bullet list preset'],
  },
  {
    kind: 'api',
    symbol: 'TextStyle.setFontSize',
    category: 'text',
    via: 'shape.getText().getRange(start, end).getTextStyle()',
    signature: 'setFontSize(fontSizePt: number): this',
    keywords: ['设置字号', '字体大小', '局部放大数字', 'font size pt'],
  },
  {
    kind: 'api',
    symbol: 'Image.replace',
    category: 'image',
    via: 'slide.getPageElementById(id).asImage()',
    signature: 'replace(imageSourceUri: string, cropToFit?: boolean): this',
    keywords: ['原地换图', '替换图片', 'replace image crop'],
  },
  {
    kind: 'api',
    symbol: 'DeckBuilder.buildFromPlan',
    category: 'extension',
    via: 'SlidesApp.DeckBuilder',
    signature: 'buildFromPlan(plan: DeckPlanInput): string[]',
    keywords: ['从零生成整套PPT', '模板生成', 'brand layout deck template build'],
  },
];

export const BUILTIN_MISGUESS_ENTRIES: readonly MisguessDocEntry[] = [
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setText',
    aliases: ['shape.settext', 'settext on shape'],
    fix: 'call getText().setText() instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Shape.setFontSize',
    aliases: ['shape.setfontsize', 'textrange.setfontsize'],
    fix: 'call getText().getTextStyle().setFontSize(pt) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Slide.addShape',
    aliases: ['slide.addshape', 'slide.addtextbox', 'Slide.addTextBox'],
    fix: 'call slide.insertShape(...) or slide.insertTextBox(...) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Image.setUrl',
    aliases: ['image.seturl', 'image.setsrc', 'Image.setSource'],
    fix: 'call image.replace(imageSourceUri, true) instead',
  },
  {
    kind: 'misguess',
    unsupportedSymbol: 'Presentation.save',
    aliases: ['presentation.save', 'prs.save', 'SlidesApp.save'],
    fix: 'runtime commits, saves, and verifies readback automatically; omit manual save()',
  },
];

export const BUILTIN_FALLBACK_ROUTES: readonly FallbackRouteDocEntry[] = [
  {
    kind: 'fallback',
    operation: 'update_page_transition',
    summary: 'Configure slide transition / Morph (平滑切换) animation parameters',
    runHint: 're-ppt fallback update_page_transition --schema',
    keywords: ['设置幻灯片页面转场平滑切换', '转场动画', 'morph transition'],
  },
  {
    kind: 'fallback',
    operation: 'update_native_chart_data',
    summary: 'Update embedded workbook series on UNSUPPORTED(CHART) elements',
    runHint: 're-ppt fallback update_native_chart_data --schema',
    keywords: ['修改原生图表数据', 'UNSUPPORTED(CHART)', 'chart series workbook'],
  },
  {
    kind: 'fallback',
    operation: 'update_smartart_text',
    summary: 'Update node labels inside UNSUPPORTED(SMARTART) diagrams without flattening',
    runHint: 're-ppt fallback update_smartart_text --schema',
    keywords: ['修改SmartArt文字', 'UNSUPPORTED(SMARTART)', 'smartart diagram'],
  },
];
