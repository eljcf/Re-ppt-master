import {
  DeletedHandleError,
  ScriptValidationError,
  TypeMismatchError,
  UnsupportedScriptMethodError,
} from './errors.js';
import {
  DeckBuilderNamespace,
  type DeckPresentationBridge,
  type SvgFragmentSpec,
  TemplateRegistryNamespace,
  validateSvgFragmentBounds,
  validateSvgMarkup,
} from './extensions.js';
import {
  ArrowStyle,
  type ArrowStyleName,
  type BoundsPt,
  ContentAlignment,
  type ContentAlignmentName,
  DashStyle,
  type DashStyleName,
  type ElementInitState,
  type HostMutationPort,
  LineCategory,
  type LineCategoryName,
  type LineEndpointBinding,
  ListPreset,
  type ListPresetName,
  PageElementType,
  type PageElementKind,
  ParagraphAlignment,
  type ParagraphAlignmentName,
  type PlaceholderRole,
  PlaceholderType,
  type PlaceholderTypeName,
  PredefinedLayout,
  type PredefinedLayoutName,
  ShapeType,
  type ShapeTypeName,
  type SlideInitState,
  type SvgFragmentCompileOptions,
  type TableCellMeta,
  ThemeColorType,
  type ThemeColorTypeName,
} from './port.js';
import {
  assertFinitePt,
  assertFontSizePt,
  assertNonEmptyString,
  assertNonNegativeInt,
  assertNonNegativePt,
  assertPositiveInt,
  assertPositivePt,
  assertRangeBounds,
  assertUnitAlpha,
  normalizeHexColor,
  normalizeRotationDeg,
} from './validation.js';

const PASS_THROUGH_PROPS = new Set<string>([
  'then',
  'toJSON',
  'valueOf',
  'toString',
  'constructor',
  'prototype',
  'asymmetricMatch',
  'nodeType',
  '_isMockFunction',
  '$$typeof',
  'inspect',
]);

const MISGUESS_FIXES: Readonly<Record<string, string>> = {
  'Shape.setText': 'call shape.getText().setText(newText) instead',
  'Shape.getTextString': 'call shape.getText().asString() instead',
  'Shape.setFontSize': 'call shape.getText().getTextStyle().setFontSize(pt) instead',
  'Shape.setFontColor': 'call shape.getText().getTextStyle().setForegroundColor(hex) instead',
  'Shape.delete': 'call shape.remove() instead',
  'TableCell.setText': 'call cell.getText().setText(newText) instead',
  'Slide.addShape': 'call slide.insertShape(type, left, top, width, height) instead',
  'Slide.addTextBox': 'call slide.insertTextBox(text, left, top, width, height) instead',
  'Slide.deleteSlide': 'call slide.remove() instead',
  'Slide.delete': 'call slide.remove() instead',
  'Image.setUrl': 'call image.replace(imageSource, crop?) instead',
  'Image.setSource': 'call image.replace(imageSource, crop?) instead',
  'Image.delete': 'call image.remove() instead',
  'Presentation.save': 'no-op needed: host commits, saves & readback-verifies automatically on script exit',
  'Presentation.saveAndClose':
    'no-op needed: host commits, saves & readback-verifies automatically on script exit',
};

function guardHandle<T extends object>(instance: T, className: string): T {
  return new Proxy(instance, {
    get(target, prop) {
      if (typeof prop === 'symbol') {
        const val = Reflect.get(target, prop, target);
        return typeof val === 'function' ? val.bind(target) : val;
      }
      if (prop in target) {
        const val = Reflect.get(target, prop, target);
        return typeof val === 'function' ? val.bind(target) : val;
      }
      if (PASS_THROUGH_PROPS.has(prop) || prop.startsWith('_') || prop.startsWith('@@')) {
        return undefined;
      }
      const qualified = `${className}.${prop}`;
      const fix =
        MISGUESS_FIXES[qualified] ??
        `run \`re-ppt doc ${className}\` (or \`search_api\`) to inspect supported ${className} methods`;
      return () => {
        throw new UnsupportedScriptMethodError(qualified, fix);
      };
    },
  });
}

interface TextOwner {
  assertAlive(): void;
  assertMutable?(): void;
  getSlideId(): string;
  getElementId(): string;
  getRawText(): string;
  setRawText(next: string): void;
  getCellCoord(): { row: number; col: number } | undefined;
}

/**
 * Character-level text styling handle (`fontSize`, `foregroundColor`, `fontFamily`, `bold`, `italic`, `underline`).
 */
export class TextStyle {
  private readonly port: HostMutationPort;
  private readonly owner: TextOwner;
  private readonly getRangeOffsets: () => { start: number; end: number };

  constructor(
    port: HostMutationPort,
    owner: TextOwner,
    getRangeOffsets: () => { start: number; end: number },
  ) {
    this.port = port;
    this.owner = owner;
    this.getRangeOffsets = getRangeOffsets;
  }

  /**
   * Sets font size in `pt` (`0 < pt <= 4000`) for the target text range.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 设置字号 字体大小 fontSize pt
   */
  public setFontSize(fontSizePt: number): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const validPt = assertFontSizePt(fontSizePt, 'fontSize');
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { fontSizePt: validPt },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Sets text foreground color using `#RRGGBB` hex or `SlidesApp.ThemeColorType`.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 设置文字颜色 字体颜色 setForegroundColor hex color
   */
  public setForegroundColor(colorHexOrTheme: string): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    if (typeof colorHexOrTheme === 'string' && colorHexOrTheme in ThemeColorType) {
      this.port.commitMutation({
        type: 'set_text_style',
        slideId: this.owner.getSlideId(),
        elementId: this.owner.getElementId(),
        startOffset: start,
        endOffset: end,
        style: { themeColor: colorHexOrTheme as ThemeColorTypeName },
        ...(cell !== undefined ? { cell } : {}),
      });
      return this;
    }
    const normalized = normalizeHexColor(colorHexOrTheme, 'foregroundColor');
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { foregroundHex: normalized },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Sets Latin and East Asian font family name for the target text range.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 设置字体 字体家族 setFontFamily PingFang Arial
   */
  public setFontFamily(fontFamily: string): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const validFamily = assertNonEmptyString(fontFamily, 'fontFamily');
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { fontFamily: validFamily },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Toggles bold weight on the target text range.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 加粗 粗体 setBold bold
   */
  public setBold(bold: boolean): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { bold: Boolean(bold) },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Toggles italic posture on the target text range.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 斜体 setItalic italic
   */
  public setItalic(italic: boolean): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { italic: Boolean(italic) },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Toggles underline decoration on the target text range.
   * @category text
   * @via shape.getText().getTextStyle()
   * @keywords 下划线 setUnderline underline
   */
  public setUnderline(underline: boolean): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { underline: Boolean(underline) },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }
}

/**
 * Paragraph-level alignment and line-spacing handle (`ParagraphAlignment`, `lineSpacing`, `spaceAbove`, `spaceBelow`).
 */
export class ParagraphStyle {
  private readonly port: HostMutationPort;
  private readonly owner: TextOwner;
  private readonly getRangeOffsets: () => { start: number; end: number };

  constructor(
    port: HostMutationPort,
    owner: TextOwner,
    getRangeOffsets: () => { start: number; end: number },
  ) {
    this.port = port;
    this.owner = owner;
    this.getRangeOffsets = getRangeOffsets;
  }

  /**
   * Sets horizontal paragraph alignment (`LEFT`, `CENTER`, `RIGHT`, `JUSTIFIED`).
   * @category text
   * @via shape.getText().getParagraphStyle()
   * @keywords 段落水平对齐 居中对齐 左对齐 右对齐 setParagraphAlignment CENTER LEFT RIGHT
   */
  public setParagraphAlignment(alignment: ParagraphAlignmentName): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (!(alignment in ParagraphAlignment)) {
      throw new ScriptValidationError(
        `Invalid ParagraphAlignment "${String(alignment)}": expected ${Object.keys(ParagraphAlignment).join(' | ')}`,
      );
    }
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_paragraph_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { alignment },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Sets paragraph line-spacing multiplier (e.g. `1.2` or `1.5`, or percentage `120`).
   * @category text
   * @via shape.getText().getParagraphStyle()
   * @keywords 行距 行高 setLineSpacing line spacing
   */
  public setLineSpacing(multiplier: number): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const valid = assertPositivePt(multiplier, 'lineSpacing');
    const normalized = valid > 10 ? valid / 100 : valid;
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_paragraph_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { lineSpacing: normalized },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Sets spacing before paragraph in `pt`.
   * @category text
   * @via shape.getText().getParagraphStyle()
   * @keywords 段前距 setSpaceAbove
   */
  public setSpaceAbove(pt: number): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const valid = assertNonNegativePt(pt, 'spaceAbove');
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_paragraph_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { spaceAbovePt: valid },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }

  /**
   * Sets spacing after paragraph in `pt`.
   * @category text
   * @via shape.getText().getParagraphStyle()
   * @keywords 段后距 setSpaceBelow
   */
  public setSpaceBelow(pt: number): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const valid = assertNonNegativePt(pt, 'spaceBelow');
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_paragraph_style',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
      style: { spaceBelowPt: valid },
      ...(cell !== undefined ? { cell } : {}),
    });
    return this;
  }
}

/**
 * Paragraph bullet and numbered list handle (`ListStyle`).
 */
export class ListStyle {
  private readonly port: HostMutationPort;
  private readonly owner: TextOwner;
  private readonly getRangeOffsets: () => { start: number; end: number };

  constructor(
    port: HostMutationPort,
    owner: TextOwner,
    getRangeOffsets: () => { start: number; end: number },
  ) {
    this.port = port;
    this.owner = owner;
    this.getRangeOffsets = getRangeOffsets;
  }

  /**
   * Applies bullet or numbered list preset (`SlidesApp.ListPreset`) to paragraphs in range.
   * @category text
   * @via shape.getText().getListStyle()
   * @keywords 项目符号 列表编号 applyListPreset bullet numbered list
   */
  public applyListPreset(preset: ListPresetName): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (!(preset in ListPreset)) {
      throw new ScriptValidationError(
        `Invalid ListPreset: "${String(preset)}". Expected ${Object.keys(ListPreset).join(' | ')}`,
      );
    }
    const { start, end } = this.getRangeOffsets();
    this.port.commitMutation({
      type: 'apply_list_preset',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      preset,
      startOffset: start,
      endOffset: end,
    });
    return this;
  }

  /**
   * Removes bullet or numbered list markers from paragraphs in range.
   * @category text
   * @via shape.getText().getListStyle()
   * @keywords 取消项目符号 移除列表 removeList
   */
  public removeList(): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const { start, end } = this.getRangeOffsets();
    this.port.commitMutation({
      type: 'remove_list',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      startOffset: start,
      endOffset: end,
    });
    return this;
  }
}

/**
 * Rich text content & sub-range handle (`TextRange`), backed by UTF-16 offset DrawingML `<a:r>` run splitting.
 */
export class TextRange {
  private readonly port: HostMutationPort;
  private readonly owner: TextOwner;
  private readonly fixedRange?: { start: number; end: number };

  constructor(
    port: HostMutationPort,
    owner: TextOwner,
    fixedRange?: { start: number; end: number },
  ) {
    this.port = port;
    this.owner = owner;
    this.fixedRange = fixedRange;
    return guardHandle(this, 'TextRange');
  }

  private resolveOffsets(): { start: number; end: number } {
    const fullText = this.owner.getRawText();
    if (!this.fixedRange) {
      return { start: 0, end: fullText.length };
    }
    assertRangeBounds(this.fixedRange.start, this.fixedRange.end, fullText.length);
    return this.fixedRange;
  }

  /**
   * Returns plain string content of this text range (`\n` between paragraphs).
   * @category text
   * @via shape.getText()
   * @keywords 读取文字 获取文本内容 asString get text
   */
  public asString(): string {
    this.owner.assertAlive();
    const { start, end } = this.resolveOffsets();
    return this.owner.getRawText().slice(start, end);
  }

  /**
   * Returns true if this text range contains zero characters or only whitespace.
   * @category text
   * @via shape.getText()
   * @keywords 判断文本为空 isEmpty
   */
  public isEmpty(): boolean {
    return this.asString().length === 0;
  }

  public getLength(): number {
    return this.asString().length;
  }

  /**
   * Replaces the content of this text range with `newText`.
   * @category text
   * @via shape.getText()
   * @keywords 修改文本 设置文字 setText write text
   */
  public setText(newText: string): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (typeof newText !== 'string') {
      throw new ScriptValidationError('TextRange.setText expects a string');
    }
    const current = this.owner.getRawText();
    const { start, end } = this.resolveOffsets();
    const updated = current.slice(0, start) + newText + current.slice(end);
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      text: updated,
      ...(cell !== undefined ? { cell } : {}),
    });
    this.owner.setRawText(updated);
    return this;
  }

  /**
   * Appends text to the end of this range and returns a `TextRange` covering the newly appended substring.
   * @category text
   * @via shape.getText()
   * @keywords 追加文字 appendText
   */
  public appendText(suffix: string): TextRange {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (typeof suffix !== 'string') {
      throw new ScriptValidationError('TextRange.appendText expects a string');
    }
    const { start, end } = this.resolveOffsets();
    const current = this.owner.getRawText();
    const updated = current.slice(0, end) + suffix + current.slice(end);
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      text: updated,
      ...(cell !== undefined ? { cell } : {}),
    });
    this.owner.setRawText(updated);
    if (this.fixedRange) {
      this.fixedRange.end = end + suffix.length;
    }
    return new TextRange(this.port, this.owner, {
      start: end,
      end: end + suffix.length,
    });
  }

  /**
   * Inserts `text` at relative `startOffset` within this range and returns the inserted `TextRange`.
   * @category text
   * @via shape.getText()
   * @keywords 插入文字 insertText
   */
  public insertText(startOffset: number, text: string): TextRange {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (typeof text !== 'string') {
      throw new ScriptValidationError('TextRange.insertText expects a string');
    }
    const base = this.resolveOffsets();
    assertRangeBounds(startOffset, startOffset, base.end - base.start);
    const absPos = base.start + startOffset;
    const current = this.owner.getRawText();
    const updated = current.slice(0, absPos) + text + current.slice(absPos);
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      text: updated,
      ...(cell !== undefined ? { cell } : {}),
    });
    this.owner.setRawText(updated);
    return new TextRange(this.port, this.owner, {
      start: absPos,
      end: absPos + text.length,
    });
  }

  /**
   * Clears the entire text range or relative `[startOffset, endOffset)` sub-range.
   * @category text
   * @via shape.getText()
   * @keywords 清空文本 删除文字 clear
   */
  public clear(startOffset?: number, endOffset?: number): this {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    if (startOffset === undefined && endOffset === undefined) {
      return this.setText('');
    }
    const base = this.resolveOffsets();
    const relStart = startOffset ?? 0;
    const relEnd = endOffset ?? base.end - base.start;
    assertRangeBounds(relStart, relEnd, base.end - base.start);
    const current = this.owner.getRawText();
    const updated = current.slice(0, base.start + relStart) + current.slice(base.start + relEnd);
    const cell = this.owner.getCellCoord();
    this.port.commitMutation({
      type: 'set_text',
      slideId: this.owner.getSlideId(),
      elementId: this.owner.getElementId(),
      text: updated,
      ...(cell !== undefined ? { cell } : {}),
    });
    this.owner.setRawText(updated);
    return this;
  }

  /**
   * Extracts UTF-16 `[startOffset, endOffset)` sub-range for partial rich-text `<a:r>` styling.
   * @category text
   * @via shape.getText()
   * @keywords 局部富文本 子区间样式 部分文字加粗变色 getRange substring run
   */
  public getRange(startOffset: number, endOffset: number): TextRange {
    this.owner.assertAlive();
    const base = this.resolveOffsets();
    assertRangeBounds(startOffset, endOffset, base.end - base.start);
    const absStart = base.start + startOffset;
    const absEnd = base.start + endOffset;
    return new TextRange(this.port, this.owner, { start: absStart, end: absEnd });
  }

  /**
   * Replaces all occurrences of `findText` within this text range and returns replacement count.
   * @category text
   * @via shape.getText()
   * @keywords 替换形状内文本 replaceAllText
   */
  public replaceAllText(findText: string, replaceText: string, matchCase = true): number {
    this.owner.assertAlive();
    this.owner.assertMutable?.();
    const validFind = assertNonEmptyString(findText, 'findText');
    if (typeof replaceText !== 'string') {
      throw new ScriptValidationError('replaceText must be a string');
    }
    const target = this.asString();
    const { replaced, count } = replaceStringOccurrences(target, validFind, replaceText, matchCase);
    if (count > 0) {
      this.setText(replaced);
    }
    return count;
  }

  /**
   * Returns character-level `TextStyle` handle for this range.
   * @category text
   * @via shape.getText()
   * @keywords 获取文字样式 getTextStyle
   */
  public getTextStyle(): TextStyle {
    this.owner.assertAlive();
    return new TextStyle(this.port, this.owner, () => this.resolveOffsets());
  }

  /**
   * Returns paragraph-level `ParagraphStyle` handle for this range.
   * @category text
   * @via shape.getText()
   * @keywords 获取段落样式 对齐行距 getParagraphStyle
   */
  public getParagraphStyle(): ParagraphStyle {
    this.owner.assertAlive();
    return new ParagraphStyle(this.port, this.owner, () => this.resolveOffsets());
  }

  /**
   * Returns bullet/numbered `ListStyle` handle for this range.
   * @category text
   * @via shape.getText()
   * @keywords 获取列表样式 项目符号 getListStyle
   */
  public getListStyle(): ListStyle {
    this.owner.assertAlive();
    return new ListStyle(this.port, this.owner, () => this.resolveOffsets());
  }

  /**
   * Convenience shortcut equivalent to `getListStyle().applyListPreset(preset)`.
   * @category text
   * @via shape.getText()
   * @keywords 设置项目符号列表 applyListPreset
   */
  public applyListPreset(preset: ListPresetName): this {
    this.getListStyle().applyListPreset(preset);
    return this;
  }
}

function replaceStringOccurrences(
  input: string,
  findText: string,
  replaceText: string,
  matchCase: boolean,
): { replaced: string; count: number } {
  if (findText.length === 0) {
    return { replaced: input, count: 0 };
  }
  if (matchCase) {
    const parts = input.split(findText);
    const count = parts.length - 1;
    return { replaced: count > 0 ? parts.join(replaceText) : input, count };
  }
  const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const regex = new RegExp(escaped, 'gi');
  let count = 0;
  const replaced = input.replace(regex, () => {
    count += 1;
    return replaceText;
  });
  return { replaced, count };
}

export class SolidFill {
  private readonly onSetSolid: (hex: string, alpha?: number) => void;
  private readonly onSetTransparent: () => void;
  private readonly getHex: () => string | undefined;

  constructor(
    getHex: () => string | undefined,
    onSetSolid: (hex: string, alpha?: number) => void,
    onSetTransparent: () => void,
  ) {
    this.getHex = getHex;
    this.onSetSolid = onSetSolid;
    this.onSetTransparent = onSetTransparent;
  }

  public getColorHex(): string | undefined {
    return this.getHex();
  }

  public setSolidFill(hexColor: string, alpha?: number): this {
    const normalized = normalizeHexColor(hexColor, 'solidFill');
    const validAlpha = alpha !== undefined ? assertUnitAlpha(alpha, 'alpha') : undefined;
    this.onSetSolid(normalized, validAlpha);
    return this;
  }

  public setTransparent(): this {
    this.onSetTransparent();
    return this;
  }
}

export class LineFill {
  private readonly onSetSolid: (hex: string) => void;
  private readonly getHex: () => string | undefined;

  constructor(getHex: () => string | undefined, onSetSolid: (hex: string) => void) {
    this.getHex = getHex;
    this.onSetSolid = onSetSolid;
  }

  public getColorHex(): string | undefined {
    return this.getHex();
  }

  public setSolidFill(hexColor: string): this {
    const normalized = normalizeHexColor(hexColor, 'lineFill');
    this.onSetSolid(normalized);
    return this;
  }
}

export class Border {
  private readonly assertOwnerAlive: () => void;
  private readonly getStroke: () => { hex?: string; weightPt: number; dash: DashStyleName };
  private readonly commitBorder: (patch: {
    strokeHex?: string | null;
    weightPt?: number;
    dashStyle?: DashStyleName;
  }) => void;

  constructor(
    assertOwnerAlive: () => void,
    getStroke: () => { hex?: string; weightPt: number; dash: DashStyleName },
    commitBorder: (patch: {
      strokeHex?: string | null;
      weightPt?: number;
      dashStyle?: DashStyleName;
    }) => void,
  ) {
    this.assertOwnerAlive = assertOwnerAlive;
    this.getStroke = getStroke;
    this.commitBorder = commitBorder;
  }

  public getWeight(): number {
    this.assertOwnerAlive();
    return this.getStroke().weightPt;
  }

  public setWeight(weightPt: number): this {
    this.assertOwnerAlive();
    const valid = assertNonNegativePt(weightPt, 'borderWeight');
    this.commitBorder({ weightPt: valid });
    return this;
  }

  public getDashStyle(): DashStyleName {
    this.assertOwnerAlive();
    return this.getStroke().dash;
  }

  public setDashStyle(style: DashStyleName): this {
    this.assertOwnerAlive();
    if (!(style in DashStyle)) {
      throw new ScriptValidationError(
        `Invalid DashStyle "${String(style)}": expected ${Object.keys(DashStyle).join(' | ')}`,
      );
    }
    this.commitBorder({ dashStyle: style });
    return this;
  }

  public getLineFill(): LineFill {
    this.assertOwnerAlive();
    return new LineFill(
      () => {
        this.assertOwnerAlive();
        return this.getStroke().hex;
      },
      (hex) => {
        this.assertOwnerAlive();
        this.commitBorder({ strokeHex: hex });
      },
    );
  }

  public setTransparent(): this {
    this.assertOwnerAlive();
    this.commitBorder({ strokeHex: null, weightPt: 0 });
    return this;
  }
}

export class ConnectionSite {
  private readonly element: PageElement;
  private readonly siteIndex: number;

  constructor(element: PageElement, siteIndex: number) {
    this.element = element;
    this.siteIndex = siteIndex;
  }

  public getPageElement(): PageElement {
    this.element.assertAlive();
    return this.element;
  }

  public getIndex(): number {
    this.element.assertAlive();
    return this.siteIndex;
  }
}

export abstract class PageElement {
  protected readonly port: HostMutationPort;
  protected readonly slide: Slide;
  protected readonly id: string;
  protected readonly elementKind: PageElementKind;
  protected leftPt: number;
  protected topPt: number;
  protected widthPt: number;
  protected heightPt: number;
  protected rotationDeg: number;
  protected titleText: string;
  protected descriptionText: string;
  protected parentGroup?: Group;
  private removed = false;

  protected constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    kind: PageElementKind,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
    rotationDeg = 0,
    titleText = '',
    descriptionText = '',
  ) {
    this.port = port;
    this.slide = slide;
    this.id = id;
    this.elementKind = kind;
    this.leftPt = leftPt;
    this.topPt = topPt;
    this.widthPt = widthPt;
    this.heightPt = heightPt;
    this.rotationDeg = rotationDeg;
    this.titleText = titleText;
    this.descriptionText = descriptionText;
  }

  /** @internal */
  public _bindParentGroup(group: Group): void {
    this.parentGroup = group;
  }

  /** @internal */
  public _markRemovedCascade(): void {
    this.removed = true;
  }

  public assertAlive(): void {
    if (this.isRemoved()) {
      throw new DeletedHandleError(this.elementKind, this.id);
    }
  }

  public isRemoved(): boolean {
    return (
      this.removed ||
      this.slide.isRemoved() ||
      (this.parentGroup !== undefined && this.parentGroup.isRemoved())
    );
  }

  /**
   * Returns deterministic stable element handle ID matching `SlideTree` `[<id>]`.
   * @category shape
   * @via slide.getPageElements()[i]
   * @keywords 获取元素ID getObjectId handle
   */
  public getObjectId(): string {
    this.assertAlive();
    return this.id;
  }

  public getPageElementType(): PageElementKind {
    this.assertAlive();
    return this.elementKind;
  }

  public getLeft(): number {
    this.assertAlive();
    return this.leftPt;
  }

  public getTop(): number {
    this.assertAlive();
    return this.topPt;
  }

  public getWidth(): number {
    this.assertAlive();
    return this.widthPt;
  }

  public getHeight(): number {
    this.assertAlive();
    return this.heightPt;
  }

  /**
   * Moves element horizontal `left` position in global `pt`.
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 设置横坐标 X坐标移动 setLeft position
   */
  public setLeft(leftPt: number): this {
    this.assertAlive();
    const valid = assertFinitePt(leftPt, 'left');
    this.commitBounds(valid, this.topPt, this.widthPt, this.heightPt);
    return this;
  }

  /**
   * Moves element vertical `top` position in global `pt`.
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 设置纵坐标 Y坐标移动 setTop position
   */
  public setTop(topPt: number): this {
    this.assertAlive();
    const valid = assertFinitePt(topPt, 'top');
    this.commitBounds(this.leftPt, valid, this.widthPt, this.heightPt);
    return this;
  }

  /**
   * Resizes element `width` in `pt` (`width > 0`).
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 设置宽度 调整大小 setWidth resize
   */
  public setWidth(widthPt: number): this {
    this.assertAlive();
    const valid = assertPositivePt(widthPt, 'width');
    this.commitBounds(this.leftPt, this.topPt, valid, this.heightPt);
    return this;
  }

  /**
   * Resizes element `height` in `pt` (`height > 0`).
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 设置高度 调整大小 setHeight resize
   */
  public setHeight(heightPt: number): this {
    this.assertAlive();
    const valid = assertPositivePt(heightPt, 'height');
    this.commitBounds(this.leftPt, this.topPt, this.widthPt, valid);
    return this;
  }

  public getRotation(): number {
    this.assertAlive();
    return this.rotationDeg;
  }

  /**
   * Sets clockwise rotation angle in degrees (`0 ~ 360`).
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 旋转角度 setRotation rotate
   */
  public setRotation(angleDeg: number): this {
    this.assertAlive();
    const normalized = normalizeRotationDeg(angleDeg, 'rotation');
    this.port.commitMutation({
      type: 'update_element_meta',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      rotationDeg: normalized,
    });
    this.rotationDeg = normalized;
    return this;
  }

  public getTitle(): string {
    this.assertAlive();
    return this.titleText;
  }

  public setTitle(title: string): this {
    this.assertAlive();
    if (typeof title !== 'string') {
      throw new ScriptValidationError('setTitle expects a string');
    }
    this.port.commitMutation({
      type: 'update_element_meta',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      title,
    });
    this.titleText = title;
    return this;
  }

  public getDescription(): string {
    this.assertAlive();
    return this.descriptionText;
  }

  /**
   * Sets element Alt Text (`descr`) description preserved in OOXML `<p:cNvPr descr="...">`.
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 无障碍描述 替代文本 setDescription alt text
   */
  public setDescription(altText: string): this {
    this.assertAlive();
    if (typeof altText !== 'string') {
      throw new ScriptValidationError('setDescription expects a string');
    }
    this.port.commitMutation({
      type: 'update_element_meta',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      description: altText,
    });
    this.descriptionText = altText;
    return this;
  }

  public bringToFront(): this {
    this.assertAlive();
    this.port.commitMutation({
      type: 'reorder_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      action: 'FRONT',
    });
    this.slide._reorderElementInternal(this, 'FRONT');
    return this;
  }

  public bringForward(): this {
    this.assertAlive();
    this.port.commitMutation({
      type: 'reorder_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      action: 'FORWARD',
    });
    this.slide._reorderElementInternal(this, 'FORWARD');
    return this;
  }

  public sendBackward(): this {
    this.assertAlive();
    this.port.commitMutation({
      type: 'reorder_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      action: 'BACKWARD',
    });
    this.slide._reorderElementInternal(this, 'BACKWARD');
    return this;
  }

  public sendToBack(): this {
    this.assertAlive();
    this.port.commitMutation({
      type: 'reorder_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      action: 'BACK',
    });
    this.slide._reorderElementInternal(this, 'BACK');
    return this;
  }

  /**
   * Clones this page element on the same slide and returns the new handle.
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 复制元素 克隆形状 duplicate clone
   */
  public duplicate(): PageElement {
    this.assertAlive();
    return this.slide._duplicateElementInternal(this);
  }

  protected commitBounds(left: number, top: number, width: number, height: number): void {
    this.port.commitMutation({
      type: 'update_bounds',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      bounds: { left, top, width, height },
    });
    this.leftPt = left;
    this.topPt = top;
    this.widthPt = width;
    this.heightPt = height;
  }

  /**
   * Removes this page element from its slide and tombstones the handle.
   * @category shape
   * @via slide.getPageElementById(id)
   * @keywords 删除元素 移除形状 remove
   */
  public remove(): void {
    this.assertAlive();
    this.port.commitMutation({
      type: 'remove_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
    });
    this._markRemovedCascade();
    this.slide._notifyElementRemoved(this.id);
  }

  public asShape(): Shape {
    this.assertAlive();
    if (this instanceof Shape) {
      return this;
    }
    throw new TypeMismatchError(this.id, this.elementKind, 'asShape');
  }

  public asImage(): Image {
    this.assertAlive();
    if (this instanceof Image) {
      return this;
    }
    throw new TypeMismatchError(this.id, this.elementKind, 'asImage');
  }

  public asLine(): Line {
    this.assertAlive();
    if (this instanceof Line) {
      return this;
    }
    throw new TypeMismatchError(this.id, this.elementKind, 'asLine');
  }

  public asTable(): Table {
    this.assertAlive();
    if (this instanceof Table) {
      return this;
    }
    throw new TypeMismatchError(this.id, this.elementKind, 'asTable');
  }

  public asGroup(): Group {
    this.assertAlive();
    if (this instanceof Group) {
      return this;
    }
    throw new TypeMismatchError(this.id, this.elementKind, 'asGroup');
  }
}

export class Shape extends PageElement {
  private readonly shapeType: ShapeTypeName;
  private readonly placeholderRole: PlaceholderRole | undefined;
  private textValue: string;
  private fillHex: string | undefined;
  private fillAlpha: number | undefined;
  private strokeHex: string | undefined;
  private strokeWeightPt: number;
  private strokeDash: DashStyleName;
  private contentAlignment: ContentAlignmentName;

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    shapeType: ShapeTypeName,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
    initialText = '',
    fillHex?: string,
    contentAlignment: ContentAlignmentName = 'TOP',
    options?: {
      placeholderRole?: PlaceholderRole;
      strokeHex?: string;
      strokeWeightPt?: number;
      strokeDash?: DashStyleName;
      rotationDeg?: number;
      title?: string;
      description?: string;
    },
  ) {
    super(
      port,
      slide,
      id,
      PageElementType.SHAPE,
      leftPt,
      topPt,
      widthPt,
      heightPt,
      options?.rotationDeg ?? 0,
      options?.title ?? '',
      options?.description ?? '',
    );
    this.shapeType = shapeType;
    this.placeholderRole = options?.placeholderRole;
    this.textValue = initialText;
    this.fillHex = fillHex;
    this.strokeHex = options?.strokeHex;
    this.strokeWeightPt = options?.strokeWeightPt ?? 0;
    this.strokeDash = options?.strokeDash ?? 'SOLID';
    this.contentAlignment = contentAlignment;
    return guardHandle(this, 'Shape');
  }

  public getShapeType(): ShapeTypeName {
    this.assertAlive();
    return this.shapeType;
  }

  /**
   * Returns placeholder role (`TITLE`, `SUBTITLE`, `BODY`, `FOOTER`, etc.) or `null` if regular shape.
   * @category shape
   * @via slide.getShapes()[i]
   * @keywords 占位符类型 标题占位符 getPlaceholderType TITLE BODY
   */
  public getPlaceholderType(): PlaceholderTypeName | null {
    this.assertAlive();
    return this.placeholderRole ?? null;
  }

  public getFillColor(): string | undefined {
    this.assertAlive();
    return this.fillHex;
  }

  /**
   * Sets solid fill hex color (`#RRGGBB` or `#RGB`) on this shape.
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 设置形状背景色 填充颜色 setFillColor fill
   */
  public setFillColor(hexColor: string, alpha?: number): this {
    this.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'fillColor');
    const validAlpha = alpha !== undefined ? assertUnitAlpha(alpha, 'alpha') : undefined;
    this.port.commitMutation({
      type: 'set_shape_fill',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      colorHex: normalized,
      ...(validAlpha !== undefined ? { alpha: validAlpha } : {}),
    });
    this.fillHex = normalized;
    this.fillAlpha = validAlpha;
    return this;
  }

  /**
   * Returns GAS-compatible `SolidFill` handle (`getFill().setSolidFill('#F8FAFC')` / `.setTransparent()`).
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 形状填充 透明背景 getFill setSolidFill setTransparent
   */
  public getFill(): SolidFill {
    this.assertAlive();
    return new SolidFill(
      () => {
        this.assertAlive();
        return this.fillHex;
      },
      (hex, alpha) => {
        this.setFillColor(hex, alpha);
      },
      () => {
        this.assertAlive();
        this.port.commitMutation({
          type: 'set_shape_fill',
          slideId: this.slide.getObjectId(),
          elementId: this.id,
          colorHex: null,
        });
        this.fillHex = undefined;
        this.fillAlpha = undefined;
      },
    );
  }

  /**
   * Returns `Border` handle for configuring stroke color, weight in `pt`, and dash style.
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 形状边框 描边线宽虚线 getBorder stroke border
   */
  public getBorder(): Border {
    this.assertAlive();
    return new Border(
      () => this.assertAlive(),
      () => ({
        hex: this.strokeHex,
        weightPt: this.strokeWeightPt,
        dash: this.strokeDash,
      }),
      (patch) => {
        this.port.commitMutation({
          type: 'set_shape_border',
          slideId: this.slide.getObjectId(),
          elementId: this.id,
          ...patch,
        });
        if (patch.strokeHex !== undefined) {
          this.strokeHex = patch.strokeHex ?? undefined;
        }
        if (patch.weightPt !== undefined) {
          this.strokeWeightPt = patch.weightPt;
        }
        if (patch.dashStyle !== undefined) {
          this.strokeDash = patch.dashStyle;
        }
      },
    );
  }

  public getContentAlignment(): ContentAlignmentName {
    this.assertAlive();
    return this.contentAlignment;
  }

  /**
   * Sets vertical text alignment inside the shape (`TOP`, `MIDDLE`, `BOTTOM`).
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 设置文本框垂直居中 垂直对齐 顶部底部对齐 setContentAlignment TOP MIDDLE BOTTOM
   */
  public setContentAlignment(alignment: ContentAlignmentName): this {
    this.assertAlive();
    if (!(alignment in ContentAlignment)) {
      throw new ScriptValidationError(
        `Invalid ContentAlignment: "${String(alignment)}". Expected TOP | MIDDLE | BOTTOM`,
      );
    }
    this.port.commitMutation({
      type: 'set_content_alignment',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      alignment,
    });
    this.contentAlignment = alignment;
    return this;
  }

  /**
   * Returns the 4 cardinal `ConnectionSite` anchor points (`0: TOP`, `1: LEFT`, `2: BOTTOM`, `3: RIGHT`).
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 连接点 锚点 连接线绑定 getConnectionSites connector
   */
  public getConnectionSites(): ConnectionSite[] {
    this.assertAlive();
    return [0, 1, 2, 3].map((idx) => new ConnectionSite(this, idx));
  }

  /**
   * Returns `TextRange` handle for reading/editing text and rich styles inside this shape.
   * @category shape
   * @via slide.getPageElementById(id).asShape()
   * @keywords 获取文本框内容 读写文字 getText TextRange
   */
  public getText(): TextRange {
    this.assertAlive();
    const self = this;
    return new TextRange(this.port, {
      assertAlive: () => self.assertAlive(),
      getSlideId: () => self.slide.getObjectId(),
      getElementId: () => self.id,
      getRawText: () => self.textValue,
      setRawText: (next) => {
        self.textValue = next;
      },
      getCellCoord: () => undefined,
    });
  }

  /** @internal */
  public _getCloneState(): ElementInitState {
    return {
      kind: 'SHAPE',
      id: this.id,
      shapeType: this.shapeType,
      left: this.leftPt,
      top: this.topPt,
      width: this.widthPt,
      height: this.heightPt,
      text: this.textValue,
      ...(this.fillHex !== undefined ? { fillHex: this.fillHex } : {}),
      ...(this.fillAlpha !== undefined ? { fillAlpha: this.fillAlpha } : {}),
      ...(this.strokeHex !== undefined ? { strokeHex: this.strokeHex } : {}),
      ...(this.strokeWeightPt > 0 ? { strokeWeightPt: this.strokeWeightPt } : {}),
      ...(this.placeholderRole !== undefined ? { placeholderRole: this.placeholderRole } : {}),
      contentAlignment: this.contentAlignment,
    };
  }

  /** @internal */
  public _replaceTextInternal(findText: string, replaceText: string, matchCase = true): number {
    if (this.isRemoved() || findText.length === 0) {
      return 0;
    }
    const { replaced, count } = replaceStringOccurrences(
      this.textValue,
      findText,
      replaceText,
      matchCase,
    );
    if (count > 0) {
      this.textValue = replaced;
    }
    return count;
  }
}

export class Image extends PageElement {
  private sourceUri: string;
  private altTitle: string;
  private cropped: boolean;
  private strokeHex: string | undefined;
  private strokeWeightPt: number;
  private strokeDash: DashStyleName;

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    sourceUri: string,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
    altTitle = '',
    options?: {
      description?: string;
      rotationDeg?: number;
      isCropped?: boolean;
      strokeHex?: string;
      strokeWeightPt?: number;
      strokeDash?: DashStyleName;
    },
  ) {
    super(
      port,
      slide,
      id,
      PageElementType.IMAGE,
      leftPt,
      topPt,
      widthPt,
      heightPt,
      options?.rotationDeg ?? 0,
      altTitle,
      options?.description ?? altTitle,
    );
    this.sourceUri = sourceUri;
    this.altTitle = altTitle;
    this.cropped = Boolean(options?.isCropped);
    this.strokeHex = options?.strokeHex;
    this.strokeWeightPt = options?.strokeWeightPt ?? 0;
    this.strokeDash = options?.strokeDash ?? 'SOLID';
    return guardHandle(this, 'Image');
  }

  public getSourceUri(): string {
    this.assertAlive();
    return this.sourceUri;
  }

  public isCropped(): boolean {
    this.assertAlive();
    return this.cropped;
  }

  public getAltTitle(): string {
    this.assertAlive();
    return this.altTitle;
  }

  /**
   * Updates image Alt Text (`descr` / `title`) without altering media or crop geometry.
   * @category image
   * @via slide.getImages()[i]
   * @keywords 设置图片描述 替代文本 setAltTitle alt
   */
  public setAltTitle(altTitle: string): this {
    this.assertAlive();
    if (typeof altTitle !== 'string') {
      throw new ScriptValidationError('Image.setAltTitle expects a string');
    }
    this.port.commitMutation({
      type: 'set_image_alt_title',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      altTitle,
    });
    this.altTitle = altTitle;
    this.descriptionText = altTitle;
    return this;
  }

  /**
   * Replaces image media in-place while preserving Z-order, rounded/custom clipping frame, border, animations, and existing Alt Text.
   * @category image
   * @via slide.getPageElementById(id).asImage()
   * @keywords 原地替换图片保持裁剪 换图不改层级 Image.replace center crop
   */
  public replace(imageSourceUri: string, cropToFit = true): this {
    this.assertAlive();
    const validUri = assertNonEmptyString(imageSourceUri, 'imageSourceUri');
    const cropFlag = Boolean(cropToFit);
    this.port.commitMutation({
      type: 'replace_image',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      sourceUri: validUri,
      cropToFit: cropFlag,
    });
    this.sourceUri = validUri;
    this.cropped = cropFlag;
    return this;
  }

  /**
   * Returns `Border` handle for image frame stroke styling.
   * @category image
   * @via slide.getPageElementById(id).asImage()
   * @keywords 图片边框 Image.getBorder
   */
  public getBorder(): Border {
    this.assertAlive();
    return new Border(
      () => this.assertAlive(),
      () => ({
        hex: this.strokeHex,
        weightPt: this.strokeWeightPt,
        dash: this.strokeDash,
      }),
      (patch) => {
        this.port.commitMutation({
          type: 'set_shape_border',
          slideId: this.slide.getObjectId(),
          elementId: this.id,
          ...patch,
        });
        if (patch.strokeHex !== undefined) this.strokeHex = patch.strokeHex ?? undefined;
        if (patch.weightPt !== undefined) this.strokeWeightPt = patch.weightPt;
        if (patch.dashStyle !== undefined) this.strokeDash = patch.dashStyle;
      },
    );
  }
}

export class Line extends PageElement {
  private readonly lineCategory: LineCategoryName;
  private startXPt: number;
  private startYPt: number;
  private endXPt: number;
  private endYPt: number;
  private strokeHex: string;
  private weightPt: number;
  private dashStyle: DashStyleName;
  private startArrow: ArrowStyleName;
  private endArrow: ArrowStyleName;
  private startConn: LineEndpointBinding | undefined;
  private endConn: LineEndpointBinding | undefined;

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    lineCategory: LineCategoryName,
    startX: number,
    startY: number,
    endX: number,
    endY: number,
    strokeHex = '#000000',
    weightPt = 1,
    options?: {
      dashStyle?: DashStyleName;
      startArrow?: ArrowStyleName;
      endArrow?: ArrowStyleName;
      startConnection?: LineEndpointBinding;
      endConnection?: LineEndpointBinding;
      rotationDeg?: number;
    },
  ) {
    super(
      port,
      slide,
      id,
      PageElementType.LINE,
      Math.min(startX, endX),
      Math.min(startY, endY),
      Math.abs(endX - startX),
      Math.abs(endY - startY),
      options?.rotationDeg ?? 0,
    );
    this.lineCategory = lineCategory;
    this.startXPt = startX;
    this.startYPt = startY;
    this.endXPt = endX;
    this.endYPt = endY;
    this.strokeHex = strokeHex;
    this.weightPt = weightPt;
    this.dashStyle = options?.dashStyle ?? 'SOLID';
    this.startArrow = options?.startArrow ?? 'NONE';
    this.endArrow = options?.endArrow ?? 'NONE';
    this.startConn = options?.startConnection;
    this.endConn = options?.endConnection;
    return guardHandle(this, 'Line');
  }

  private syncBoundingBox(): void {
    this.leftPt = Math.min(this.startXPt, this.endXPt);
    this.topPt = Math.min(this.startYPt, this.endYPt);
    this.widthPt = Math.abs(this.endXPt - this.startXPt);
    this.heightPt = Math.abs(this.endYPt - this.startYPt);
  }

  public getLineCategory(): LineCategoryName {
    this.assertAlive();
    return this.lineCategory;
  }

  public getStart(): { left: number; top: number; x: number; y: number } {
    this.assertAlive();
    return {
      left: this.startXPt,
      top: this.startYPt,
      x: this.startXPt,
      y: this.startYPt,
    };
  }

  /**
   * Moves line start coordinate `(leftPt, topPt)`.
   * @category line
   * @via slide.getLines()[i]
   * @keywords 设置线条起点 setStart
   */
  public setStart(leftPt: number, topPt: number): this {
    this.assertAlive();
    const sx = assertFinitePt(leftPt, 'startLeft');
    const sy = assertFinitePt(topPt, 'startTop');
    if (sx === this.endXPt && sy === this.endYPt) {
      throw new ScriptValidationError('Line start and end points cannot coincide at 0x0 length');
    }
    this.port.commitMutation({
      type: 'update_line_endpoints',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      startX: sx,
      startY: sy,
      endX: this.endXPt,
      endY: this.endYPt,
    });
    this.startXPt = sx;
    this.startYPt = sy;
    this.syncBoundingBox();
    return this;
  }

  public getEnd(): { left: number; top: number; x: number; y: number } {
    this.assertAlive();
    return {
      left: this.endXPt,
      top: this.endYPt,
      x: this.endXPt,
      y: this.endYPt,
    };
  }

  /**
   * Moves line end coordinate `(leftPt, topPt)`.
   * @category line
   * @via slide.getLines()[i]
   * @keywords 设置线条终点 setEnd
   */
  public setEnd(leftPt: number, topPt: number): this {
    this.assertAlive();
    const ex = assertFinitePt(leftPt, 'endLeft');
    const ey = assertFinitePt(topPt, 'endTop');
    if (this.startXPt === ex && this.startYPt === ey) {
      throw new ScriptValidationError('Line start and end points cannot coincide at 0x0 length');
    }
    this.port.commitMutation({
      type: 'update_line_endpoints',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      startX: this.startXPt,
      startY: this.startYPt,
      endX: ex,
      endY: ey,
    });
    this.endXPt = ex;
    this.endYPt = ey;
    this.syncBoundingBox();
    return this;
  }

  /**
   * Binds line start endpoint to a shape `ConnectionSite` (`<a:stCxn>`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 绑定连接线起点 流程图连线 setStartConnection connector
   */
  public setStartConnection(site: ConnectionSite): this {
    this.assertAlive();
    if (!(site instanceof ConnectionSite)) {
      throw new ScriptValidationError('setStartConnection expects a ConnectionSite from shape.getConnectionSites()');
    }
    const targetId = site.getPageElement().getObjectId();
    const siteIndex = site.getIndex();
    this.port.commitMutation({
      type: 'set_line_connection',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      endpoint: 'start',
      targetElementId: targetId,
      siteIndex,
    });
    this.startConn = { elementId: targetId, siteIndex };
    return this;
  }

  /**
   * Binds line end endpoint to a shape `ConnectionSite` (`<a:endCxn>`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 绑定连接线终点 流程图连线 setEndConnection connector
   */
  public setEndConnection(site: ConnectionSite): this {
    this.assertAlive();
    if (!(site instanceof ConnectionSite)) {
      throw new ScriptValidationError('setEndConnection expects a ConnectionSite from shape.getConnectionSites()');
    }
    const targetId = site.getPageElement().getObjectId();
    const siteIndex = site.getIndex();
    this.port.commitMutation({
      type: 'set_line_connection',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      endpoint: 'end',
      targetElementId: targetId,
      siteIndex,
    });
    this.endConn = { elementId: targetId, siteIndex };
    return this;
  }

  public getStartConnection(): LineEndpointBinding | undefined {
    this.assertAlive();
    return this.startConn;
  }

  public getEndConnection(): LineEndpointBinding | undefined {
    this.assertAlive();
    return this.endConn;
  }

  public getLineFill(): LineFill {
    this.assertAlive();
    return new LineFill(
      () => this.getStrokeColor(),
      (hex) => {
        this.setStrokeColor(hex);
      },
    );
  }

  /**
   * Sets line stroke hex color (`#RRGGBB`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 设置线条颜色 setStrokeColor
   */
  public setStrokeColor(hexColor: string): this {
    this.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'strokeColor');
    this.port.commitMutation({
      type: 'set_line_style',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      strokeHex: normalized,
    });
    this.strokeHex = normalized;
    return this;
  }

  /**
   * Sets line stroke weight in `pt`.
   * @category line
   * @via slide.getLines()[i]
   * @keywords 设置线宽 线条粗细 setWeight
   */
  public setWeight(weightPt: number): this {
    this.assertAlive();
    const valid = assertPositivePt(weightPt, 'lineWeight');
    this.port.commitMutation({
      type: 'set_line_style',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      weightPt: valid,
    });
    this.weightPt = valid;
    return this;
  }

  /**
   * Sets line dash style (`SOLID`, `DOT`, `DASH`, `LONG_DASH`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 虚线样式 setDashStyle
   */
  public setDashStyle(style: DashStyleName): this {
    this.assertAlive();
    if (!(style in DashStyle)) {
      throw new ScriptValidationError(
        `Invalid DashStyle "${String(style)}": expected ${Object.keys(DashStyle).join(' | ')}`,
      );
    }
    this.port.commitMutation({
      type: 'set_line_style',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      dashStyle: style,
    });
    this.dashStyle = style;
    return this;
  }

  /**
   * Sets start arrowhead style (`SlidesApp.ArrowStyle`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 起点箭头 setStartArrow
   */
  public setStartArrow(style: ArrowStyleName): this {
    this.assertAlive();
    if (!(style in ArrowStyle)) {
      throw new ScriptValidationError(
        `Invalid ArrowStyle "${String(style)}": expected ${Object.keys(ArrowStyle).join(' | ')}`,
      );
    }
    this.port.commitMutation({
      type: 'set_line_style',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      startArrow: style,
    });
    this.startArrow = style;
    return this;
  }

  /**
   * Sets end arrowhead style (`SlidesApp.ArrowStyle`).
   * @category line
   * @via slide.getLines()[i]
   * @keywords 终点箭头 带箭头连接线 setEndArrow arrow
   */
  public setEndArrow(style: ArrowStyleName): this {
    this.assertAlive();
    if (!(style in ArrowStyle)) {
      throw new ScriptValidationError(
        `Invalid ArrowStyle "${String(style)}": expected ${Object.keys(ArrowStyle).join(' | ')}`,
      );
    }
    this.port.commitMutation({
      type: 'set_line_style',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      endArrow: style,
    });
    this.endArrow = style;
    return this;
  }

  public getStrokeColor(): string {
    this.assertAlive();
    return this.strokeHex;
  }

  public getWeight(): number {
    this.assertAlive();
    return this.weightPt;
  }

  public getDashStyle(): DashStyleName {
    this.assertAlive();
    return this.dashStyle;
  }

  public getStartArrow(): ArrowStyleName {
    this.assertAlive();
    return this.startArrow;
  }

  public getEndArrow(): ArrowStyleName {
    this.assertAlive();
    return this.endArrow;
  }
}

export class TableRow {
  private readonly table: Table;
  private readonly rowIndex: number;

  constructor(table: Table, rowIndex: number) {
    this.table = table;
    this.rowIndex = rowIndex;
  }

  public getNumCells(): number {
    this.table.assertAlive();
    return this.table.getNumColumns();
  }

  public getCell(columnIndex: number): TableCell {
    return this.table.getCell(this.rowIndex, columnIndex);
  }

  public remove(): void {
    this.table.removeRow(this.rowIndex);
  }
}

export class TableColumn {
  private readonly table: Table;
  private readonly colIndex: number;

  constructor(table: Table, colIndex: number) {
    this.table = table;
    this.colIndex = colIndex;
  }

  public getNumCells(): number {
    this.table.assertAlive();
    return this.table.getNumRows();
  }

  public getCell(rowIndex: number): TableCell {
    return this.table.getCell(rowIndex, this.colIndex);
  }

  public remove(): void {
    this.table.removeColumn(this.colIndex);
  }
}

export class TableCell {
  private readonly port: HostMutationPort;
  private readonly table: Table;
  private readonly rowIndex: number;
  private readonly colIndex: number;

  constructor(port: HostMutationPort, table: Table, rowIndex: number, colIndex: number) {
    this.port = port;
    this.table = table;
    this.rowIndex = rowIndex;
    this.colIndex = colIndex;
    return guardHandle(this, 'TableCell');
  }

  public getRowIndex(): number {
    this.table.assertAlive();
    return this.rowIndex;
  }

  public getColumnIndex(): number {
    this.table.assertAlive();
    return this.colIndex;
  }

  public getRowSpan(): number {
    this.table.assertAlive();
    return this.table._getCellMetaInternal(this.rowIndex, this.colIndex).rowSpan ?? 1;
  }

  public getColSpan(): number {
    this.table.assertAlive();
    return this.table._getCellMetaInternal(this.rowIndex, this.colIndex).colSpan ?? 1;
  }

  public isMerged(): boolean {
    this.table.assertAlive();
    const meta = this.table._getCellMetaInternal(this.rowIndex, this.colIndex);
    return (
      meta.mergedInto !== undefined ||
      (meta.rowSpan !== undefined && meta.rowSpan > 1) ||
      (meta.colSpan !== undefined && meta.colSpan > 1)
    );
  }

  public isMergedSlave(): boolean {
    this.table.assertAlive();
    return this.table._getCellMetaInternal(this.rowIndex, this.colIndex).mergedInto !== undefined;
  }

  public getMergeHead(): { row: number; col: number } {
    this.table.assertAlive();
    const mergedInto = this.table._getCellMetaInternal(this.rowIndex, this.colIndex).mergedInto;
    if (mergedInto) {
      return { row: mergedInto[0], col: mergedInto[1] };
    }
    return { row: this.rowIndex, col: this.colIndex };
  }

  /**
   * Sets solid fill background color (`#RRGGBB`) on this table cell (rejects merged slave cells).
   * @category table
   * @via table.getCell(row, col)
   * @keywords 设置单元格背景色 表头底色 setFillColor cell fill
   */
  public setFillColor(hexColor: string): this {
    this.table.assertAlive();
    this.table._assertNotMergedSlaveInternal(this.rowIndex, this.colIndex);
    const normalized = normalizeHexColor(hexColor, 'cellFillColor');
    this.port.commitMutation({
      type: 'set_table_cell_fill',
      slideId: this.table._getSlideIdInternal(),
      elementId: this.table.getObjectId(),
      row: this.rowIndex,
      col: this.colIndex,
      colorHex: normalized,
    });
    this.table._setCellFillInternal(this.rowIndex, this.colIndex, normalized);
    return this;
  }

  public getFill(): SolidFill {
    this.table.assertAlive();
    return new SolidFill(
      () => this.table._getCellMetaInternal(this.rowIndex, this.colIndex).fillHex,
      (hex) => {
        this.setFillColor(hex);
      },
      () => {
        this.table.assertAlive();
      },
    );
  }

  /**
   * Returns `TextRange` for this cell; mutating a merged slave cell throws `ScriptValidationError` pointing to the head cell.
   * @category table
   * @via table.getCell(row, col)
   * @keywords 读写单元格文字 表格内容 TableCell.getText
   */
  public getText(): TextRange {
    this.table.assertAlive();
    const tableRef = this.table;
    const row = this.rowIndex;
    const col = this.colIndex;
    return new TextRange(this.port, {
      assertAlive: () => {
        tableRef.assertAlive();
        tableRef._assertCellInBoundsInternal(row, col);
      },
      assertMutable: () => {
        tableRef._assertNotMergedSlaveInternal(row, col);
      },
      getSlideId: () => tableRef._getSlideIdInternal(),
      getElementId: () => tableRef.getObjectId(),
      getRawText: () => tableRef._getCellTextInternal(row, col),
      setRawText: (next) => tableRef._setCellTextInternal(row, col, next),
      getCellCoord: () => ({ row, col }),
    });
  }
}

export class Table extends PageElement {
  private numRows: number;
  private numCols: number;
  private readonly cells: string[][];
  private readonly cellMeta: TableCellMeta[][];

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    rows: number,
    cols: number,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
    initialCells?: string[][],
    initialMeta?: TableCellMeta[][],
  ) {
    super(port, slide, id, PageElementType.TABLE, leftPt, topPt, widthPt, heightPt);
    this.numRows = rows;
    this.numCols = cols;
    this.cells = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: cols }, (__, c) => initialCells?.[r]?.[c] ?? ''),
    );
    this.cellMeta = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: cols }, (__, c) => {
        const src = initialMeta?.[r]?.[c];
        return src
          ? {
              ...src,
              ...(src.mergedInto ? { mergedInto: [...src.mergedInto] as [number, number] } : {}),
            }
          : {};
      }),
    );
    return guardHandle(this, 'Table');
  }

  public getNumRows(): number {
    this.assertAlive();
    return this.numRows;
  }

  public getNumColumns(): number {
    this.assertAlive();
    return this.numCols;
  }

  public getRow(rowIndex: number): TableRow {
    this.assertAlive();
    assertNonNegativeInt(rowIndex, 'rowIndex');
    if (rowIndex >= this.numRows) {
      throw new ScriptValidationError(`Table.getRow(${rowIndex}) out of bounds for ${this.numRows} rows`);
    }
    return new TableRow(this, rowIndex);
  }

  public getColumn(columnIndex: number): TableColumn {
    this.assertAlive();
    assertNonNegativeInt(columnIndex, 'columnIndex');
    if (columnIndex >= this.numCols) {
      throw new ScriptValidationError(
        `Table.getColumn(${columnIndex}) out of bounds for ${this.numCols} columns`,
      );
    }
    return new TableColumn(this, columnIndex);
  }

  /**
   * Returns `TableCell` at `(rowIndex, columnIndex)` (`0-based`).
   * @category table
   * @via slide.getTables()[i]
   * @keywords 获取表格单元格 Table.getCell
   */
  public getCell(rowIndex: number, columnIndex: number): TableCell {
    this.assertAlive();
    this._assertCellInBoundsInternal(rowIndex, columnIndex);
    return new TableCell(this.port, this, rowIndex, columnIndex);
  }

  /**
   * Appends a new empty row at the bottom of the table.
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格追加一行 新增行 Table.appendRow
   */
  public appendRow(): TableRow {
    return this.insertRow(this.numRows);
  }

  /**
   * Inserts a new row at `0 <= index <= numRows` (rejects splitting across vertical merged spans).
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格插入行 Table.insertRow
   */
  public insertRow(index: number): TableRow {
    this.assertAlive();
    if (!Number.isInteger(index) || index < 0 || index > this.numRows) {
      throw new ScriptValidationError(
        `Table.insertRow(${String(index)}) out of bounds (expected 0..${this.numRows})`,
      );
    }
    if (index > 0 && index < this.numRows) {
      for (let c = 0; c < this.numCols; c += 1) {
        const meta = this.cellMeta[index]?.[c];
        if (meta?.mergedInto && meta.mergedInto[0] < index) {
          throw new ScriptValidationError(
            `Cannot insertRow(${index}) through vertically merged span headed at [${meta.mergedInto[0]},${meta.mergedInto[1]}].`,
          );
        }
      }
    }
    this.port.commitMutation({
      type: 'table_insert_row',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      rowIndex: index,
    });
    this.cells.splice(index, 0, Array.from({ length: this.numCols }, () => ''));
    this.cellMeta.splice(index, 0, Array.from({ length: this.numCols }, () => ({})));
    this.numRows += 1;
    this._shiftMergeHeadsOnRowChange(index, 1);
    return new TableRow(this, index);
  }

  /**
   * Removes row at `0 <= index < numRows` (table must retain at least 1 row; rejects tearing merged spans).
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格删除行 Table.removeRow
   */
  public removeRow(index: number): void {
    this.assertAlive();
    if (!Number.isInteger(index) || index < 0 || index >= this.numRows) {
      throw new ScriptValidationError(
        `Table.removeRow(${String(index)}) out of bounds (expected 0..${this.numRows - 1})`,
      );
    }
    if (this.numRows <= 1) {
      throw new ScriptValidationError('Cannot remove the last remaining row of a Table');
    }
    for (let c = 0; c < this.numCols; c += 1) {
      const meta = this.cellMeta[index]?.[c];
      if ((meta?.rowSpan ?? 1) > 1) {
        throw new ScriptValidationError(
          `Cannot removeRow(${index}) containing multi-row merged head cell [${index},${c}] (rowSpan=${meta?.rowSpan}).`,
        );
      }
      if (meta?.mergedInto && meta.mergedInto[0] !== index) {
        throw new ScriptValidationError(
          `Cannot removeRow(${index}) cutting through vertical merge headed at [${meta.mergedInto[0]},${meta.mergedInto[1]}].`,
        );
      }
    }
    this.port.commitMutation({
      type: 'table_remove_row',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      rowIndex: index,
    });
    this.cells.splice(index, 1);
    this.cellMeta.splice(index, 1);
    this.numRows -= 1;
    this._shiftMergeHeadsOnRowChange(index, -1);
  }

  /**
   * Appends a new column at the right edge of the table.
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格追加一列 新增列 Table.appendColumn
   */
  public appendColumn(): TableColumn {
    return this.insertColumn(this.numCols);
  }

  /**
   * Inserts a new column at `0 <= index <= numCols`.
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格插入列 Table.insertColumn
   */
  public insertColumn(index: number): TableColumn {
    this.assertAlive();
    if (!Number.isInteger(index) || index < 0 || index > this.numCols) {
      throw new ScriptValidationError(
        `Table.insertColumn(${String(index)}) out of bounds (expected 0..${this.numCols})`,
      );
    }
    if (index > 0 && index < this.numCols) {
      for (let r = 0; r < this.numRows; r += 1) {
        const meta = this.cellMeta[r]?.[index];
        if (meta?.mergedInto && meta.mergedInto[1] < index) {
          throw new ScriptValidationError(
            `Cannot insertColumn(${index}) through horizontally merged span headed at [${meta.mergedInto[0]},${meta.mergedInto[1]}].`,
          );
        }
      }
    }
    this.port.commitMutation({
      type: 'table_insert_column',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      colIndex: index,
    });
    for (let r = 0; r < this.numRows; r += 1) {
      this.cells[r]?.splice(index, 0, '');
      this.cellMeta[r]?.splice(index, 0, {});
    }
    this.numCols += 1;
    this._shiftMergeHeadsOnColChange(index, 1);
    return new TableColumn(this, index);
  }

  /**
   * Removes column at `0 <= index < numCols` (table must retain at least 1 column).
   * @category table
   * @via slide.getTables()[i]
   * @keywords 表格删除列 Table.removeColumn
   */
  public removeColumn(index: number): void {
    this.assertAlive();
    if (!Number.isInteger(index) || index < 0 || index >= this.numCols) {
      throw new ScriptValidationError(
        `Table.removeColumn(${String(index)}) out of bounds (expected 0..${this.numCols - 1})`,
      );
    }
    if (this.numCols <= 1) {
      throw new ScriptValidationError('Cannot remove the last remaining column of a Table');
    }
    for (let r = 0; r < this.numRows; r += 1) {
      const meta = this.cellMeta[r]?.[index];
      if ((meta?.colSpan ?? 1) > 1) {
        throw new ScriptValidationError(
          `Cannot removeColumn(${index}) containing multi-column merged head cell [${r},${index}] (colSpan=${meta?.colSpan}).`,
        );
      }
      if (meta?.mergedInto && meta.mergedInto[1] !== index) {
        throw new ScriptValidationError(
          `Cannot removeColumn(${index}) cutting through horizontal merge headed at [${meta.mergedInto[0]},${meta.mergedInto[1]}].`,
        );
      }
    }
    this.port.commitMutation({
      type: 'table_remove_column',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      colIndex: index,
    });
    for (let r = 0; r < this.numRows; r += 1) {
      this.cells[r]?.splice(index, 1);
      this.cellMeta[r]?.splice(index, 1);
    }
    this.numCols -= 1;
    this._shiftMergeHeadsOnColChange(index, -1);
  }

  /**
   * Merges rectangular cell range `[startRow..startRow+rowSpan-1, startCol..startCol+colSpan-1]` into head cell `[startRow, startCol]`.
   * @category table
   * @via slide.getTables()[i]
   * @keywords 合并单元格 跨列跨行表头 Table.mergeCells gridSpan rowSpan
   */
  public mergeCells(
    startRow: number,
    startCol: number,
    rowSpan: number,
    colSpan: number,
  ): TableCell {
    this.assertAlive();
    assertNonNegativeInt(startRow, 'startRow');
    assertNonNegativeInt(startCol, 'startCol');
    assertPositiveInt(rowSpan, 'rowSpan');
    assertPositiveInt(colSpan, 'colSpan');
    if (rowSpan === 1 && colSpan === 1) {
      throw new ScriptValidationError('mergeCells requires rowSpan > 1 or colSpan > 1');
    }
    if (startRow + rowSpan > this.numRows || startCol + colSpan > this.numCols) {
      throw new ScriptValidationError(
        `mergeCells(${startRow}, ${startCol}, ${rowSpan}, ${colSpan}) exceeds ${this.numRows}x${this.numCols} table bounds`,
      );
    }
    for (let r = startRow; r < startRow + rowSpan; r += 1) {
      for (let c = startCol; c < startCol + colSpan; c += 1) {
        const meta = this.cellMeta[r]?.[c];
        if (meta?.mergedInto || (meta?.rowSpan ?? 1) > 1 || (meta?.colSpan ?? 1) > 1) {
          throw new ScriptValidationError(
            `mergeCells range overlaps an already merged cell at [${r},${c}]`,
          );
        }
      }
    }

    this.port.commitMutation({
      type: 'table_merge_cells',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      startRow,
      startCol,
      rowSpan,
      colSpan,
    });

    for (let r = startRow; r < startRow + rowSpan; r += 1) {
      for (let c = startCol; c < startCol + colSpan; c += 1) {
        const rowMeta = this.cellMeta[r]!;
        if (r === startRow && c === startCol) {
          rowMeta[c] = { ...rowMeta[c], rowSpan, colSpan, mergedInto: undefined };
        } else {
          rowMeta[c] = { rowSpan: 1, colSpan: 1, mergedInto: [startRow, startCol] };
          this.cells[r]![c] = '';
        }
      }
    }
    return this.getCell(startRow, startCol);
  }

  private _shiftMergeHeadsOnRowChange(pivotRow: number, delta: 1 | -1): void {
    for (let r = 0; r < this.numRows; r += 1) {
      for (let c = 0; c < this.numCols; c += 1) {
        const head = this.cellMeta[r]?.[c]?.mergedInto;
        if (head && head[0] >= pivotRow) {
          this.cellMeta[r]![c] = {
            ...this.cellMeta[r]![c],
            mergedInto: [head[0] + delta, head[1]],
          };
        }
      }
    }
  }

  private _shiftMergeHeadsOnColChange(pivotCol: number, delta: 1 | -1): void {
    for (let r = 0; r < this.numRows; r += 1) {
      for (let c = 0; c < this.numCols; c += 1) {
        const head = this.cellMeta[r]?.[c]?.mergedInto;
        if (head && head[1] >= pivotCol) {
          this.cellMeta[r]![c] = {
            ...this.cellMeta[r]![c],
            mergedInto: [head[0], head[1] + delta],
          };
        }
      }
    }
  }

  /** @internal */
  public _assertCellInBoundsInternal(rowIndex: number, columnIndex: number): void {
    if (
      !Number.isInteger(rowIndex) ||
      !Number.isInteger(columnIndex) ||
      rowIndex < 0 ||
      rowIndex >= this.numRows ||
      columnIndex < 0 ||
      columnIndex >= this.numCols
    ) {
      throw new ScriptValidationError(
        `Table.getCell(${String(rowIndex)}, ${String(columnIndex)}) out of bounds for ${this.numRows}x${this.numCols} table`,
      );
    }
  }

  /** @internal */
  public _assertNotMergedSlaveInternal(rowIndex: number, columnIndex: number): void {
    this._assertCellInBoundsInternal(rowIndex, columnIndex);
    const mergedInto = this.cellMeta[rowIndex]?.[columnIndex]?.mergedInto;
    if (mergedInto) {
      throw new ScriptValidationError(
        `Cell [${rowIndex},${columnIndex}] is merged into head cell [${mergedInto[0]},${mergedInto[1]}]; mutate table.getCell(${mergedInto[0]}, ${mergedInto[1]}) instead.`,
      );
    }
  }

  /** @internal */
  public _getCellMetaInternal(row: number, col: number): TableCellMeta {
    return this.cellMeta[row]?.[col] ?? {};
  }

  /** @internal */
  public _setCellFillInternal(row: number, col: number, hex: string): void {
    const rowMeta = this.cellMeta[row];
    if (rowMeta) {
      rowMeta[col] = { ...rowMeta[col], fillHex: hex };
    }
  }

  /** @internal */
  public _getSlideIdInternal(): string {
    return this.slide.getObjectId();
  }

  /** @internal */
  public _getCellTextInternal(row: number, col: number): string {
    return this.cells[row]?.[col] ?? '';
  }

  /** @internal */
  public _setCellTextInternal(row: number, col: number, value: string): void {
    const targetRow = this.cells[row];
    if (targetRow) {
      targetRow[col] = value;
    }
  }

  /** @internal */
  public _replaceTextInternal(findText: string, replaceText: string, matchCase = true): number {
    if (this.isRemoved() || findText.length === 0) {
      return 0;
    }
    let count = 0;
    for (let r = 0; r < this.numRows; r += 1) {
      const row = this.cells[r];
      if (!row) continue;
      for (let c = 0; c < this.numCols; c += 1) {
        if (this.cellMeta[r]?.[c]?.mergedInto) continue;
        const cellVal = row[c] ?? '';
        const res = replaceStringOccurrences(cellVal, findText, replaceText, matchCase);
        if (res.count > 0) {
          row[c] = res.replaced;
          count += res.count;
        }
      }
    }
    return count;
  }
}

export class Group extends PageElement {
  private readonly children: PageElement[];

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
    children: PageElement[],
    rotationDeg = 0,
  ) {
    super(port, slide, id, PageElementType.GROUP, leftPt, topPt, widthPt, heightPt, rotationDeg);
    this.children = children;
    for (const child of children) {
      child._bindParentGroup(this);
    }
    return guardHandle(this, 'Group');
  }

  /**
   * Returns direct child elements inside this group (already projected to global slide `pt` coordinates).
   * @category shape
   * @via slide.getGroups()[i]
   * @keywords 获取编组子元素 Group.getChildren
   */
  public getChildren(): PageElement[] {
    this.assertAlive();
    return this.children.filter((c) => !c.isRemoved());
  }

  public getPageElementById(id: string): PageElement | null {
    this.assertAlive();
    for (const child of this.children) {
      if (child.isRemoved()) continue;
      if (child.getObjectId() === id) return child;
      if (child instanceof Group) {
        const nested = child.getPageElementById(id);
        if (nested) return nested;
      }
    }
    return null;
  }

  /** @internal */
  public override _markRemovedCascade(): void {
    super._markRemovedCascade();
    for (const child of this.children) {
      child._markRemovedCascade();
    }
  }

  /** @internal */
  public _replaceTextInternal(findText: string, replaceText: string, matchCase = true): number {
    if (this.isRemoved()) return 0;
    let count = 0;
    for (const child of this.children) {
      if (child instanceof Shape || child instanceof Table || child instanceof Group) {
        count += child._replaceTextInternal(findText, replaceText, matchCase);
      }
    }
    return count;
  }
}

export class UnsupportedPageElement extends PageElement {
  private readonly nativeType: string;

  constructor(
    port: HostMutationPort,
    slide: Slide,
    id: string,
    nativeType: string,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
  ) {
    super(port, slide, id, PageElementType.UNSUPPORTED, leftPt, topPt, widthPt, heightPt);
    this.nativeType = nativeType;
    return guardHandle(this, 'UnsupportedPageElement');
  }

  public getNativeType(): string {
    this.assertAlive();
    return this.nativeType;
  }
}

export class PageBackground {
  private readonly slide: Slide;

  constructor(slide: Slide) {
    this.slide = slide;
  }

  public getSolidFill(): { getColorHex(): string } {
    this.slide.assertAlive();
    return {
      getColorHex: () => this.slide.getBackgroundColor(),
    };
  }

  public setSolidFill(hexColor: string, alpha?: number): this {
    this.slide.setBackgroundColor(hexColor, alpha);
    return this;
  }
}

export class SpeakerNotesShape {
  private readonly slide: Slide;

  constructor(slide: Slide) {
    this.slide = slide;
  }

  public getText(): {
    asString(): string;
    setText(notes: string): void;
  } {
    const slideRef = this.slide;
    return {
      asString: () => slideRef.getNotesText(),
      setText: (notes: string) => {
        slideRef.setNotesText(notes);
      },
    };
  }
}

export class NotesPage {
  private readonly slide: Slide;

  constructor(slide: Slide) {
    this.slide = slide;
  }

  public getSpeakerNotesShape(): SpeakerNotesShape {
    this.slide.assertAlive();
    return new SpeakerNotesShape(this.slide);
  }
}

export class Slide {
  private readonly port: HostMutationPort;
  private readonly presentation: Presentation;
  private readonly id: string;
  private backgroundHex: string;
  private notesText: string;
  private skipped: boolean;
  private readonly elements: PageElement[] = [];
  private removed = false;

  constructor(
    port: HostMutationPort,
    presentation: Presentation,
    init: SlideInitState,
  ) {
    this.port = port;
    this.presentation = presentation;
    this.id = init.id;
    this.backgroundHex = init.backgroundHex ?? '#FFFFFF';
    this.notesText = init.notesText ?? '';
    this.skipped = Boolean(init.isHidden);
    for (const el of init.elements) {
      this.elements.push(this.hydrateElement(el));
    }
    return guardHandle(this, 'Slide');
  }

  /** @internal */
  public hydrateElement(el: ElementInitState): PageElement {
    switch (el.kind) {
      case 'SHAPE':
        return new Shape(
          this.port,
          this,
          el.id,
          el.shapeType,
          el.left,
          el.top,
          el.width,
          el.height,
          el.text,
          el.fillHex,
          el.contentAlignment ?? 'TOP',
          {
            placeholderRole: el.placeholderRole,
            strokeHex: el.strokeHex,
            strokeWeightPt: el.strokeWeightPt,
            strokeDash: el.strokeDash,
            rotationDeg: el.rotationDeg,
            title: el.title,
            description: el.description,
          },
        );
      case 'IMAGE':
        return new Image(
          this.port,
          this,
          el.id,
          el.sourceUri,
          el.left,
          el.top,
          el.width,
          el.height,
          el.altTitle ?? '',
          {
            description: el.description,
            rotationDeg: el.rotationDeg,
            isCropped: el.isCropped,
            strokeHex: el.strokeHex,
            strokeWeightPt: el.strokeWeightPt,
            strokeDash: el.strokeDash,
          },
        );
      case 'LINE':
        return new Line(
          this.port,
          this,
          el.id,
          el.lineCategory,
          el.startX,
          el.startY,
          el.endX,
          el.endY,
          el.strokeHex ?? '#000000',
          el.weightPt ?? 1,
          {
            dashStyle: el.dashStyle,
            startArrow: el.startArrow,
            endArrow: el.endArrow,
            startConnection: el.startConnection,
            endConnection: el.endConnection,
            rotationDeg: el.rotationDeg,
          },
        );
      case 'TABLE':
        return new Table(
          this.port,
          this,
          el.id,
          el.rows,
          el.columns,
          el.left,
          el.top,
          el.width,
          el.height,
          el.cells,
          el.cellMeta,
        );
      case 'GROUP':
        return new Group(
          this.port,
          this,
          el.id,
          el.left,
          el.top,
          el.width,
          el.height,
          el.children.map((c) => this.hydrateElement(c)),
          el.rotationDeg ?? 0,
        );
      case 'UNSUPPORTED':
        return new UnsupportedPageElement(
          this.port,
          this,
          el.id,
          el.nativeType,
          el.left,
          el.top,
          el.width,
          el.height,
        );
    }
  }

  public assertAlive(): void {
    if (this.removed) {
      throw new DeletedHandleError('SLIDE', this.id);
    }
  }

  public isRemoved(): boolean {
    return this.removed;
  }

  public getObjectId(): string {
    this.assertAlive();
    return this.id;
  }

  /**
   * Returns `PageBackground` handle (`slide.getBackground().setSolidFill('#0F172A')`).
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 幻灯片背景 页面底色 getBackground setSolidFill
   */
  public getBackground(): PageBackground {
    this.assertAlive();
    return new PageBackground(this);
  }

  public getBackgroundColor(): string {
    this.assertAlive();
    return this.backgroundHex;
  }

  /**
   * Sets solid slide background color (`#RRGGBB`).
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 设置页面背景色 setBackgroundColor
   */
  public setBackgroundColor(hexColor: string, alpha?: number): this {
    this.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'backgroundColor');
    const validAlpha = alpha !== undefined ? assertUnitAlpha(alpha, 'alpha') : undefined;
    this.port.commitMutation({
      type: 'set_slide_background',
      slideId: this.id,
      colorHex: normalized,
      ...(validAlpha !== undefined ? { alpha: validAlpha } : {}),
    });
    this.backgroundHex = normalized;
    return this;
  }

  public getPageElements(): PageElement[] {
    this.assertAlive();
    return this.elements.filter((el) => !el.isRemoved());
  }

  /**
   * Finds any element on this slide (including nested `GROUP` descendants) by deterministic `SlideTree` ID.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 按ID查找元素 获取页面对象 getPageElementById
   */
  public getPageElementById(elementId: string): PageElement | null {
    this.assertAlive();
    for (const el of this.elements) {
      if (el.isRemoved()) continue;
      if (el.getObjectId() === elementId) return el;
      if (el instanceof Group) {
        const nested = el.getPageElementById(elementId);
        if (nested) return nested;
      }
    }
    return null;
  }

  public getShapes(): Shape[] {
    this.assertAlive();
    return this.elements.filter((el): el is Shape => !el.isRemoved() && el instanceof Shape);
  }

  public getImages(): Image[] {
    this.assertAlive();
    return this.elements.filter((el): el is Image => !el.isRemoved() && el instanceof Image);
  }

  public getLines(): Line[] {
    this.assertAlive();
    return this.elements.filter((el): el is Line => !el.isRemoved() && el instanceof Line);
  }

  public getTables(): Table[] {
    this.assertAlive();
    return this.elements.filter((el): el is Table => !el.isRemoved() && el instanceof Table);
  }

  public getGroups(): Group[] {
    this.assertAlive();
    return this.elements.filter((el): el is Group => !el.isRemoved() && el instanceof Group);
  }

  /**
   * Finds the first shape matching `PlaceholderType` (`TITLE`, `SUBTITLE`, `BODY`, `FOOTER`, etc.).
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 获取标题占位符 查找占位符 getPlaceholder TITLE BODY
   */
  public getPlaceholder(placeholderType: PlaceholderTypeName): PageElement | null {
    this.assertAlive();
    if (!(placeholderType in PlaceholderType)) {
      throw new ScriptValidationError(`Invalid PlaceholderType "${String(placeholderType)}"`);
    }
    for (const el of this.elements) {
      if (el.isRemoved()) continue;
      if (el instanceof Shape && el.getPlaceholderType() === placeholderType) {
        return el;
      }
    }
    return null;
  }

  /**
   * Inserts a native preset geometry shape (`SlidesApp.ShapeType`) in `pt` coordinates.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 插入形状 矩形 圆角矩形 椭圆 箭头 insertShape
   */
  public insertShape(
    shapeType: ShapeTypeName,
    leftPt = 48,
    topPt = 120,
    widthPt = 240,
    heightPt = 120,
  ): Shape {
    this.assertAlive();
    if (!(shapeType in ShapeType)) {
      throw new ScriptValidationError(
        `Invalid ShapeType: "${String(shapeType)}". Expected ${Object.keys(ShapeType).join(' | ')}`,
      );
    }
    const left = assertFinitePt(leftPt, 'left');
    const top = assertFinitePt(topPt, 'top');
    const width = assertPositivePt(widthPt, 'width');
    const height = assertPositivePt(heightPt, 'height');
    const elementId = this.port.allocateId('e');

    this.port.commitMutation({
      type: 'insert_shape',
      slideId: this.id,
      elementId,
      shapeType,
      bounds: { left, top, width, height },
    });

    const shape = new Shape(this.port, this, elementId, shapeType, left, top, width, height);
    this.elements.push(shape);
    return shape;
  }

  /**
   * Inserts a text box shape with initial text at `(leftPt, topPt, widthPt, heightPt)`.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 插入文本框 新建文字 insertTextBox textbox
   */
  public insertTextBox(
    text: string,
    leftPt = 48,
    topPt = 36,
    widthPt = 400,
    heightPt = 48,
  ): Shape {
    this.assertAlive();
    if (typeof text !== 'string') {
      throw new ScriptValidationError('insertTextBox text must be a string');
    }
    const left = assertFinitePt(leftPt, 'left');
    const top = assertFinitePt(topPt, 'top');
    const width = assertPositivePt(widthPt, 'width');
    const height = assertPositivePt(heightPt, 'height');
    const elementId = this.port.allocateId('e');

    this.port.commitMutation({
      type: 'insert_shape',
      slideId: this.id,
      elementId,
      shapeType: ShapeType.TEXT_BOX,
      bounds: { left, top, width, height },
      initialText: text,
    });

    const box = new Shape(
      this.port,
      this,
      elementId,
      ShapeType.TEXT_BOX,
      left,
      top,
      width,
      height,
      text,
    );
    this.elements.push(box);
    return box;
  }

  /**
   * Inserts an image from a whitelisted workspace path or `data:image/...` URI in `pt` coordinates.
   * @category image
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 插入图片 添加配图 insertImage
   */
  public insertImage(
    sourceUri: string,
    leftPt = 48,
    topPt = 120,
    widthPt = 320,
    heightPt = 200,
  ): Image {
    this.assertAlive();
    const validUri = assertNonEmptyString(sourceUri, 'sourceUri');
    const left = assertFinitePt(leftPt, 'left');
    const top = assertFinitePt(topPt, 'top');
    const width = assertPositivePt(widthPt, 'width');
    const height = assertPositivePt(heightPt, 'height');
    const elementId = this.port.allocateId('e');

    this.port.commitMutation({
      type: 'insert_image',
      slideId: this.id,
      elementId,
      sourceUri: validUri,
      bounds: { left, top, width, height },
    });

    const img = new Image(this.port, this, elementId, validUri, left, top, width, height);
    this.elements.push(img);
    return img;
  }

  /**
   * Inserts a straight, bent, or curved line/connector (`SlidesApp.LineCategory`) between two `pt` points.
   * @category line
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 插入线条 分割线 连接线 insertLine STRAIGHT BENT CURVED
   */
  public insertLine(
    lineCategory: LineCategoryName,
    startXPt: number,
    startYPt: number,
    endXPt: number,
    endYPt: number,
  ): Line {
    this.assertAlive();
    if (!(lineCategory in LineCategory)) {
      throw new ScriptValidationError(`Invalid LineCategory: "${String(lineCategory)}"`);
    }
    const startX = assertFinitePt(startXPt, 'startX');
    const startY = assertFinitePt(startYPt, 'startY');
    const endX = assertFinitePt(endXPt, 'endX');
    const endY = assertFinitePt(endYPt, 'endY');
    if (startX === endX && startY === endY) {
      throw new ScriptValidationError('insertLine start and end points cannot coincide at 0x0 length');
    }
    const elementId = this.port.allocateId('e');

    this.port.commitMutation({
      type: 'insert_line',
      slideId: this.id,
      elementId,
      lineCategory,
      startX,
      startY,
      endX,
      endY,
    });

    const line = new Line(this.port, this, elementId, lineCategory, startX, startY, endX, endY);
    this.elements.push(line);
    return line;
  }

  /**
   * Inserts a native DrawingML table (`rows x columns`) at `(leftPt, topPt, widthPt, heightPt)`.
   * @category table
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 插入表格 新建数据表 insertTable
   */
  public insertTable(
    rows: number,
    columns: number,
    leftPt = 48,
    topPt = 120,
    widthPt = 864,
    heightPt = 280,
  ): Table {
    this.assertAlive();
    const validRows = assertPositiveInt(rows, 'rows');
    const validCols = assertPositiveInt(columns, 'columns');
    const left = assertFinitePt(leftPt, 'left');
    const top = assertFinitePt(topPt, 'top');
    const width = assertPositivePt(widthPt, 'width');
    const height = assertPositivePt(heightPt, 'height');
    const elementId = this.port.allocateId('e');

    this.port.commitMutation({
      type: 'insert_table',
      slideId: this.id,
      elementId,
      rows: validRows,
      columns: validCols,
      bounds: { left, top, width, height },
    });

    const table = new Table(
      this.port,
      this,
      elementId,
      validRows,
      validCols,
      left,
      top,
      width,
      height,
    );
    this.elements.push(table);
    return table;
  }

  /**
   * Compiles an SVG fragment into native editable DrawingML shapes/charts/formulas on this slide.
   * @category extension
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 注入SVG片段 矢量图示转原生形状 insertSvgFragment
   */
  public insertSvgFragment(
    svgMarkup: string,
    leftPt = 0,
    topPt = 0,
    widthPt = this.presentation.getPageWidth(),
    heightPt = this.presentation.getPageHeight(),
    options?: SvgFragmentCompileOptions,
  ): SvgFragmentSpec {
    this.assertAlive();
    const validMarkup = validateSvgMarkup(svgMarkup);
    const bounds = validateSvgFragmentBounds(leftPt, topPt, widthPt, heightPt);
    const fragmentId = this.port.allocateId('f');

    this.port.commitMutation({
      type: 'insert_svg_fragment',
      slideId: this.id,
      fragmentId,
      svgMarkup: validMarkup,
      bounds,
      ...(options !== undefined ? { options } : {}),
    });

    return {
      id: fragmentId,
      slideId: this.id,
      svgMarkup: validMarkup,
      bounds,
    };
  }

  /**
   * Replaces all occurrences of `findText` across shapes and tables on this single slide.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 单页批量替换文字 Slide.replaceAllText
   */
  public replaceAllText(findText: string, replaceText: string, matchCase = true): number {
    this.assertAlive();
    const validFind = assertNonEmptyString(findText, 'findText');
    if (typeof replaceText !== 'string') {
      throw new ScriptValidationError('replaceText must be a string');
    }
    const occurrences = this._replaceTextInternal(validFind, replaceText, matchCase);
    this.port.commitMutation({
      type: 'replace_slide_text',
      slideId: this.id,
      findText: validFind,
      replaceText,
      matchCase,
      occurrences,
    });
    return occurrences;
  }

  /**
   * Returns `NotesPage` handle (`slide.getNotesPage().getSpeakerNotesShape().getText().setText(...)`).
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 演讲者备注 备注页 getNotesPage speaker notes
   */
  public getNotesPage(): NotesPage {
    this.assertAlive();
    return new NotesPage(this);
  }

  public getNotesText(): string {
    this.assertAlive();
    return this.notesText;
  }

  public setNotesText(notes: string): this {
    this.assertAlive();
    if (typeof notes !== 'string') {
      throw new ScriptValidationError('setNotesText expects a string');
    }
    this.port.commitMutation({
      type: 'set_slide_notes',
      slideId: this.id,
      notesText: notes,
    });
    this.notesText = notes;
    return this;
  }

  public isSkipped(): boolean {
    this.assertAlive();
    return this.skipped;
  }

  /**
   * Marks or unmarks this slide as hidden (`show="0"` -> `[hidden]` in `SlideTree`).
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 隐藏幻灯片 跳过页面 setSkipped hidden
   */
  public setSkipped(skipped: boolean): this {
    this.assertAlive();
    const flag = Boolean(skipped);
    this.port.commitMutation({
      type: 'set_slide_skipped',
      slideId: this.id,
      skipped: flag,
    });
    this.skipped = flag;
    return this;
  }

  /**
   * Duplicates this slide immediately after its current position and returns the new `Slide`.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 复制幻灯片 克隆整页 Slide.duplicate
   */
  public duplicate(): Slide {
    this.assertAlive();
    return this.presentation._duplicateSlideInternal(this);
  }

  /**
   * Moves this slide to `0-based` `targetIndex` within the presentation.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 移动幻灯片顺序 调整页码排序 Slide.move
   */
  public move(targetIndex: number): this {
    this.assertAlive();
    this.presentation._moveSlideInternal(this, targetIndex);
    return this;
  }

  /**
   * Removes this slide and invalidates all element handles belonging to it.
   * @category slide
   * @via SlidesApp.getActivePresentation().getSlides()[index]
   * @keywords 删除幻灯片 Slide.remove
   */
  public remove(): void {
    this.assertAlive();
    this.port.commitMutation({
      type: 'remove_slide',
      slideId: this.id,
    });
    this.removed = true;
    this.presentation._notifySlideRemoved(this.id);
  }

  /** @internal */
  public _registerElementInternal(el: PageElement): void {
    this.elements.push(el);
  }

  /** @internal */
  public _reorderElementInternal(
    el: PageElement,
    action: 'FRONT' | 'FORWARD' | 'BACKWARD' | 'BACK',
  ): void {
    const idx = this.elements.indexOf(el);
    if (idx < 0) return;
    this.elements.splice(idx, 1);
    if (action === 'FRONT') {
      this.elements.push(el);
    } else if (action === 'BACK') {
      this.elements.unshift(el);
    } else if (action === 'FORWARD') {
      this.elements.splice(Math.min(this.elements.length, idx + 1), 0, el);
    } else {
      this.elements.splice(Math.max(0, idx - 1), 0, el);
    }
  }

  /** @internal */
  public _duplicateElementInternal(source: PageElement): PageElement {
    const newId = this.port.allocateId('e');
    this.port.commitMutation({
      type: 'duplicate_element',
      slideId: this.id,
      sourceElementId: source.getObjectId(),
      newElementId: newId,
    });
    let cloned: PageElement;
    if (source instanceof Shape) {
      cloned = this.hydrateElement({ ...source._getCloneState(), id: newId });
    } else if (source instanceof Image) {
      cloned = new Image(
        this.port,
        this,
        newId,
        source.getSourceUri(),
        source.getLeft(),
        source.getTop(),
        source.getWidth(),
        source.getHeight(),
        source.getAltTitle(),
      );
    } else if (source instanceof Line) {
      const st = source.getStart();
      const en = source.getEnd();
      cloned = new Line(
        this.port,
        this,
        newId,
        source.getLineCategory(),
        st.x,
        st.y,
        en.x,
        en.y,
        source.getStrokeColor(),
        source.getWeight(),
      );
    } else if (source instanceof Table) {
      cloned = new Table(
        this.port,
        this,
        newId,
        source.getNumRows(),
        source.getNumColumns(),
        source.getLeft(),
        source.getTop(),
        source.getWidth(),
        source.getHeight(),
      );
    } else {
      cloned = new UnsupportedPageElement(
        this.port,
        this,
        newId,
        source instanceof UnsupportedPageElement ? source.getNativeType() : 'UNKNOWN',
        source.getLeft(),
        source.getTop(),
        source.getWidth(),
        source.getHeight(),
      );
    }
    this.elements.push(cloned);
    return cloned;
  }

  /** @internal */
  public _exportCloneStates(): ElementInitState[] {
    const out: ElementInitState[] = [];
    for (const el of this.getPageElements()) {
      if (el instanceof Shape) {
        out.push({ ...el._getCloneState(), id: this.port.allocateId('e') });
      }
    }
    return out;
  }

  /** @internal */
  public _notifyElementRemoved(_elementId: string): void {
    // Element flags itself removed; retained in list for deterministic handle checks.
  }

  /** @internal */
  public _replaceTextInternal(findText: string, replaceText: string, matchCase = true): number {
    if (this.removed) return 0;
    let count = 0;
    for (const el of this.elements) {
      if (el instanceof Shape || el instanceof Table || el instanceof Group) {
        count += el._replaceTextInternal(findText, replaceText, matchCase);
      }
    }
    return count;
  }
}

export class Presentation {
  private readonly port: HostMutationPort;
  private readonly id: string;
  private widthPt: number;
  private heightPt: number;
  private readonly slides: Slide[] = [];

  constructor(port: HostMutationPort) {
    this.port = port;
    const init = port.getInitialState();
    this.id = init.id;
    this.widthPt = init.widthPt;
    this.heightPt = init.heightPt;
    for (const slideInit of init.slides) {
      this.slides.push(new Slide(port, this, slideInit));
    }
    return guardHandle(this, 'Presentation');
  }

  public getId(): string {
    return this.id;
  }

  public getPageWidth(): number {
    return this.widthPt;
  }

  public getPageHeight(): number {
    return this.heightPt;
  }

  /**
   * Returns ordered `0-based` array of active `Slide` objects in the presentation.
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 获取全部幻灯片 遍历页面 getSlides
   */
  public getSlides(): Slide[] {
    return this.slides.filter((s) => !s.isRemoved());
  }

  /**
   * Finds a `Slide` by deterministic `SlideTree` page ID (e.g. `p256`).
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 按ID获取幻灯片 getSlideById
   */
  public getSlideById(slideId: string): Slide | null {
    const found = this.slides.find((s) => !s.isRemoved() && s.getObjectId() === slideId);
    return found ?? null;
  }

  /**
   * Finds a `PageElement` across all slides (including nested `GROUP` children) by `SlideTree` ID.
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 全局按ID查找元素 Presentation.getPageElementById
   */
  public getPageElementById(elementId: string): PageElement | null {
    for (const slide of this.getSlides()) {
      const hit = slide.getPageElementById(elementId);
      if (hit) return hit;
    }
    return null;
  }

  /**
   * Appends a new slide at the end of the presentation (optionally cloning a source `Slide` or applying a `PredefinedLayout`).
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 新建幻灯片 末尾加页 appendSlide
   */
  public appendSlide(layoutOrSourceSlide?: PredefinedLayoutName | Slide): Slide {
    return this.insertSlide(this.getSlides().length, layoutOrSourceSlide);
  }

  /**
   * Inserts a new slide at `0 <= insertionIndex <= slideCount` (supports `PredefinedLayout` or source `Slide` clone).
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 指定位置插入幻灯片 insertSlide
   */
  public insertSlide(
    insertionIndex: number,
    layoutOrSourceSlide?: PredefinedLayoutName | Slide,
  ): Slide {
    const active = this.getSlides();
    if (!Number.isInteger(insertionIndex) || insertionIndex < 0 || insertionIndex > active.length) {
      throw new ScriptValidationError(
        `insertSlide(${String(insertionIndex)}) out of bounds (expected 0..${active.length})`,
      );
    }

    if (layoutOrSourceSlide instanceof Slide) {
      layoutOrSourceSlide.assertAlive();
      return this._duplicateSlideAtIndexInternal(layoutOrSourceSlide, insertionIndex);
    }

    let layout: PredefinedLayoutName | undefined;
    if (layoutOrSourceSlide !== undefined) {
      if (!(layoutOrSourceSlide in PredefinedLayout)) {
        throw new ScriptValidationError(
          `Invalid PredefinedLayout "${String(layoutOrSourceSlide)}": expected ${Object.keys(PredefinedLayout).join(' | ')}`,
        );
      }
      layout = layoutOrSourceSlide;
    }

    const slideId = this.port.allocateId('s');
    this.port.commitMutation({
      type: 'insert_slide',
      slideId,
      index: insertionIndex,
      ...(layout !== undefined ? { layout } : {}),
    });
    const slide = new Slide(this.port, this, {
      id: slideId,
      backgroundHex: '#FFFFFF',
      elements: [],
    });
    this._insertSlideHandleAtActiveIndex(slide, insertionIndex);
    return slide;
  }

  /**
   * Replaces all occurrences of `findText` across every shape and table cell in the presentation.
   * @category presentation
   * @via SlidesApp.getActivePresentation()
   * @keywords 替换全部文本 全稿批量替换文字 replaceAllText find replace
   */
  public replaceAllText(findText: string, replaceText: string, matchCase = true): number {
    const validFind = assertNonEmptyString(findText, 'findText');
    if (typeof replaceText !== 'string') {
      throw new ScriptValidationError('replaceText must be a string');
    }
    let occurrences = 0;
    for (const slide of this.getSlides()) {
      occurrences += slide._replaceTextInternal(validFind, replaceText, matchCase);
    }
    this.port.commitMutation({
      type: 'replace_all_text',
      findText: validFind,
      replaceText,
      matchCase,
      occurrences,
    });
    return occurrences;
  }

  private _insertSlideHandleAtActiveIndex(slide: Slide, activeIndex: number): void {
    const active = this.getSlides();
    if (activeIndex >= active.length) {
      this.slides.push(slide);
      return;
    }
    const anchor = active[activeIndex]!;
    const rawIdx = this.slides.indexOf(anchor);
    if (rawIdx >= 0) {
      this.slides.splice(rawIdx, 0, slide);
    } else {
      this.slides.push(slide);
    }
  }

  /** @internal */
  public _duplicateSlideInternal(source: Slide): Slide {
    const active = this.getSlides();
    const sourceId = source.getObjectId();
    const sourceIdx = active.findIndex((s) => s.getObjectId() === sourceId);
    const insertIdx = sourceIdx >= 0 ? sourceIdx + 1 : active.length;
    return this._duplicateSlideAtIndexInternal(source, insertIdx);
  }

  private _duplicateSlideAtIndexInternal(source: Slide, insertIdx: number): Slide {
    const newSlideId = this.port.allocateId('s');
    this.port.commitMutation({
      type: 'duplicate_slide',
      sourceSlideId: source.getObjectId(),
      newSlideId,
      index: insertIdx,
    });
    const clone = new Slide(this.port, this, {
      id: newSlideId,
      backgroundHex: source.getBackgroundColor(),
      notesText: source.getNotesText(),
      isHidden: source.isSkipped(),
      elements: source._exportCloneStates(),
    });
    this._insertSlideHandleAtActiveIndex(clone, insertIdx);
    return clone;
  }

  /** @internal */
  public _moveSlideInternal(slide: Slide, targetIndex: number): void {
    const active = this.getSlides();
    if (!Number.isInteger(targetIndex) || targetIndex < 0 || targetIndex >= active.length) {
      throw new ScriptValidationError(
        `Slide.move(${String(targetIndex)}) out of bounds (expected 0..${active.length - 1})`,
      );
    }
    const targetSlideId = slide.getObjectId();
    this.port.commitMutation({
      type: 'move_slide',
      slideId: targetSlideId,
      targetIndex,
    });
    const rawIdx = this.slides.findIndex((s) => !s.isRemoved() && s.getObjectId() === targetSlideId);
    const movedHandle = rawIdx >= 0 ? this.slides.splice(rawIdx, 1)[0]! : slide;
    this._insertSlideHandleAtActiveIndex(movedHandle, targetIndex);
  }

  /** @internal */
  public _resizeCanvasInternal(widthPt: number, heightPt: number): void {
    this.widthPt = widthPt;
    this.heightPt = heightPt;
  }

  /** @internal */
  public _registerGeneratedSlideInternal(
    slideId: string,
    backgroundHex?: string,
    notesText?: string,
  ): Slide {
    const slide = new Slide(this.port, this, {
      id: slideId,
      backgroundHex: backgroundHex ?? '#FFFFFF',
      ...(notesText !== undefined ? { notesText, hasNotes: notesText.length > 0 } : {}),
      elements: [],
    });
    this.slides.push(slide);
    return slide;
  }

  /** @internal */
  public _notifySlideRemoved(_slideId: string): void {
    // Slide marks itself removed so existing JS references trigger DeletedHandleError.
  }
}

export interface SlidesAppInstance {
  getActivePresentation(): Presentation;
  readonly ShapeType: typeof ShapeType;
  readonly LineCategory: typeof LineCategory;
  readonly ContentAlignment: typeof ContentAlignment;
  readonly ParagraphAlignment: typeof ParagraphAlignment;
  readonly ListPreset: typeof ListPreset;
  readonly PredefinedLayout: typeof PredefinedLayout;
  readonly PlaceholderType: typeof PlaceholderType;
  readonly ThemeColorType: typeof ThemeColorType;
  readonly DashStyle: typeof DashStyle;
  readonly ArrowStyle: typeof ArrowStyle;
  readonly PageElementType: typeof PageElementType;
  readonly DeckBuilder: DeckBuilderNamespace<Slide, Shape, PageElement>;
  readonly TemplateRegistry: TemplateRegistryNamespace;
}

export function createSlidesApp(port: HostMutationPort): SlidesAppInstance {
  let activePresentation: Presentation | undefined;
  const ensurePresentation = (): Presentation => {
    if (!activePresentation) {
      activePresentation = new Presentation(port);
    }
    return activePresentation;
  };

  const bridge: DeckPresentationBridge<Slide, Shape, PageElement> = {
    getPresentationHandle: () => ensurePresentation(),
    resizeCanvasInternal: (w, h) => ensurePresentation()._resizeCanvasInternal(w, h),
    registerGeneratedSlideInternal: (slideId, bg, notes) =>
      ensurePresentation()._registerGeneratedSlideInternal(slideId, bg, notes),
    assertSlideAliveInternal: (slide) => {
      if (!(slide instanceof Slide)) {
        throw new ScriptValidationError('Expected a valid Slide handle');
      }
      return slide.getObjectId();
    },
    registerChartElementInternal: (slide, elementId, bounds: BoundsPt) => {
      const el = new UnsupportedPageElement(
        port,
        slide,
        elementId,
        'CHART',
        bounds.left,
        bounds.top,
        bounds.width,
        bounds.height,
      );
      slide._registerElementInternal(el);
      return el;
    },
    registerFormulaShapeInternal: (slide, elementId, bounds: BoundsPt, latex) => {
      const shape = new Shape(
        port,
        slide,
        elementId,
        ShapeType.TEXT_BOX,
        bounds.left,
        bounds.top,
        bounds.width,
        bounds.height,
        latex,
      );
      slide._registerElementInternal(shape);
      return shape;
    },
  };

  const deckBuilder = new DeckBuilderNamespace<Slide, Shape, PageElement>(port, () => bridge);
  const templateRegistry = new TemplateRegistryNamespace(port);

  return {
    getActivePresentation: ensurePresentation,
    ShapeType,
    LineCategory,
    ContentAlignment,
    ParagraphAlignment,
    ListPreset,
    PredefinedLayout,
    PlaceholderType,
    ThemeColorType,
    DashStyle,
    ArrowStyle,
    PageElementType,
    DeckBuilder: deckBuilder,
    TemplateRegistry: templateRegistry,
  };
}
