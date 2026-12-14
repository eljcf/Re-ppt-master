import { DeletedHandleError, ScriptValidationError } from './errors.js';
import {
  DeckBuilderNamespace,
  type SvgFragmentSpec,
  validateSvgFragmentBounds,
  validateSvgMarkup,
} from './extensions.js';
import {
  ContentAlignment,
  type ContentAlignmentName,
  type ElementInitState,
  type HostMutationPort,
  LineCategory,
  type LineCategoryName,
  ListPreset,
  type ListPresetName,
  PageElementType,
  type PageElementKind,
  ShapeType,
  type ShapeTypeName,
  type SlideInitState,
} from './port.js';
import {
  assertFinitePt,
  assertNonEmptyString,
  assertPositiveInt,
  assertPositivePt,
  assertRangeBounds,
  normalizeHexColor,
} from './validation.js';

interface TextOwner {
  assertAlive(): void;
  getSlideId(): string;
  getElementId(): string;
  getRawText(): string;
  setRawText(next: string): void;
  getCellCoord(): { row: number; col: number } | undefined;
}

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

  public setFontSize(fontSizePt: number): this {
    this.owner.assertAlive();
    const validPt = assertPositivePt(fontSizePt, 'fontSize');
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

  public setForegroundColor(hexColor: string): this {
    this.owner.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'foregroundColor');
    const { start, end } = this.getRangeOffsets();
    const cell = this.owner.getCellCoord();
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

  public setFontFamily(fontFamily: string): this {
    this.owner.assertAlive();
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

  public setBold(bold: boolean): this {
    this.owner.assertAlive();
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

  public setItalic(italic: boolean): this {
    this.owner.assertAlive();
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
}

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
  }

  private resolveOffsets(): { start: number; end: number } {
    const fullText = this.owner.getRawText();
    if (!this.fixedRange) {
      return { start: 0, end: fullText.length };
    }
    assertRangeBounds(this.fixedRange.start, this.fixedRange.end, fullText.length);
    return this.fixedRange;
  }

  public asString(): string {
    this.owner.assertAlive();
    const { start, end } = this.resolveOffsets();
    return this.owner.getRawText().slice(start, end);
  }

  public getLength(): number {
    return this.asString().length;
  }

  public setText(newText: string): this {
    this.owner.assertAlive();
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

  public appendText(suffix: string): this {
    this.owner.assertAlive();
    if (typeof suffix !== 'string') {
      throw new ScriptValidationError('TextRange.appendText expects a string');
    }
    return this.setText(this.asString() + suffix);
  }

  public getRange(startOffset: number, endOffset: number): TextRange {
    this.owner.assertAlive();
    const base = this.resolveOffsets();
    const absStart = base.start + startOffset;
    const absEnd = base.start + endOffset;
    assertRangeBounds(startOffset, endOffset, base.end - base.start);
    return new TextRange(this.port, this.owner, { start: absStart, end: absEnd });
  }

  public getTextStyle(): TextStyle {
    this.owner.assertAlive();
    return new TextStyle(this.port, this.owner, () => this.resolveOffsets());
  }

  public applyListPreset(preset: ListPresetName): this {
    this.owner.assertAlive();
    if (!(preset in ListPreset)) {
      throw new ScriptValidationError(`Invalid ListPreset: "${String(preset)}"`);
    }
    const { start, end } = this.resolveOffsets();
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
  ) {
    this.port = port;
    this.slide = slide;
    this.id = id;
    this.elementKind = kind;
    this.leftPt = leftPt;
    this.topPt = topPt;
    this.widthPt = widthPt;
    this.heightPt = heightPt;
  }

  public assertAlive(): void {
    if (this.removed || this.slide.isRemoved()) {
      throw new DeletedHandleError(this.elementKind, this.id);
    }
  }

  public isRemoved(): boolean {
    return this.removed || this.slide.isRemoved();
  }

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

  public setLeft(leftPt: number): this {
    this.assertAlive();
    const valid = assertFinitePt(leftPt, 'left');
    this.commitBounds(valid, this.topPt, this.widthPt, this.heightPt);
    return this;
  }

  public setTop(topPt: number): this {
    this.assertAlive();
    const valid = assertFinitePt(topPt, 'top');
    this.commitBounds(this.leftPt, valid, this.widthPt, this.heightPt);
    return this;
  }

  public setWidth(widthPt: number): this {
    this.assertAlive();
    const valid = assertPositivePt(widthPt, 'width');
    this.commitBounds(this.leftPt, this.topPt, valid, this.heightPt);
    return this;
  }

  public setHeight(heightPt: number): this {
    this.assertAlive();
    const valid = assertPositivePt(heightPt, 'height');
    this.commitBounds(this.leftPt, this.topPt, this.widthPt, valid);
    return this;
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

  public remove(): void {
    this.assertAlive();
    this.port.commitMutation({
      type: 'remove_element',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
    });
    this.removed = true;
    this.slide._notifyElementRemoved(this.id);
  }

  public asShape(): Shape {
    this.assertAlive();
    if (this instanceof Shape) {
      return this;
    }
    throw new ScriptValidationError(`Element [${this.id}] is ${this.elementKind}, not SHAPE`);
  }

  public asImage(): Image {
    this.assertAlive();
    if (this instanceof Image) {
      return this;
    }
    throw new ScriptValidationError(`Element [${this.id}] is ${this.elementKind}, not IMAGE`);
  }

  public asLine(): Line {
    this.assertAlive();
    if (this instanceof Line) {
      return this;
    }
    throw new ScriptValidationError(`Element [${this.id}] is ${this.elementKind}, not LINE`);
  }

  public asTable(): Table {
    this.assertAlive();
    if (this instanceof Table) {
      return this;
    }
    throw new ScriptValidationError(`Element [${this.id}] is ${this.elementKind}, not TABLE`);
  }
}

export class Shape extends PageElement {
  private readonly shapeType: ShapeTypeName;
  private textValue: string;
  private fillHex: string | undefined;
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
  ) {
    super(port, slide, id, PageElementType.SHAPE, leftPt, topPt, widthPt, heightPt);
    this.shapeType = shapeType;
    this.textValue = initialText;
    this.fillHex = fillHex;
    this.contentAlignment = contentAlignment;
  }

  public getShapeType(): ShapeTypeName {
    this.assertAlive();
    return this.shapeType;
  }

  public getFillColor(): string | undefined {
    this.assertAlive();
    return this.fillHex;
  }

  public setFillColor(hexColor: string): this {
    this.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'fillColor');
    this.port.commitMutation({
      type: 'set_shape_fill',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      colorHex: normalized,
    });
    this.fillHex = normalized;
    return this;
  }

  public getContentAlignment(): ContentAlignmentName {
    this.assertAlive();
    return this.contentAlignment;
  }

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
  public _replaceTextInternal(findText: string, replaceText: string): number {
    if (this.isRemoved() || findText.length === 0) {
      return 0;
    }
    const parts = this.textValue.split(findText);
    if (parts.length <= 1) {
      return 0;
    }
    this.textValue = parts.join(replaceText);
    return parts.length - 1;
  }
}

export class Image extends PageElement {
  private sourceUri: string;
  private altTitle: string;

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
  ) {
    super(port, slide, id, PageElementType.IMAGE, leftPt, topPt, widthPt, heightPt);
    this.sourceUri = sourceUri;
    this.altTitle = altTitle;
  }

  public getSourceUri(): string {
    this.assertAlive();
    return this.sourceUri;
  }

  public getAltTitle(): string {
    this.assertAlive();
    return this.altTitle;
  }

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
    return this;
  }

  public replace(imageSourceUri: string, cropToFit = true): this {
    this.assertAlive();
    const validUri = assertNonEmptyString(imageSourceUri, 'imageSourceUri');
    this.port.commitMutation({
      type: 'replace_image',
      slideId: this.slide.getObjectId(),
      elementId: this.id,
      sourceUri: validUri,
      cropToFit: Boolean(cropToFit),
    });
    this.sourceUri = validUri;
    return this;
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
    );
    this.lineCategory = lineCategory;
    this.startXPt = startX;
    this.startYPt = startY;
    this.endXPt = endX;
    this.endYPt = endY;
    this.strokeHex = strokeHex;
    this.weightPt = weightPt;
  }

  public getLineCategory(): LineCategoryName {
    this.assertAlive();
    return this.lineCategory;
  }

  public getStart(): { x: number; y: number } {
    this.assertAlive();
    return { x: this.startXPt, y: this.startYPt };
  }

  public getEnd(): { x: number; y: number } {
    this.assertAlive();
    return { x: this.endXPt, y: this.endYPt };
  }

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

  public getStrokeColor(): string {
    this.assertAlive();
    return this.strokeHex;
  }

  public getWeight(): number {
    this.assertAlive();
    return this.weightPt;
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
  }

  public getRowIndex(): number {
    this.table.assertAlive();
    return this.rowIndex;
  }

  public getColumnIndex(): number {
    this.table.assertAlive();
    return this.colIndex;
  }

  public getText(): TextRange {
    this.table.assertAlive();
    const tableRef = this.table;
    const row = this.rowIndex;
    const col = this.colIndex;
    return new TextRange(this.port, {
      assertAlive: () => tableRef.assertAlive(),
      getSlideId: () => tableRef._getSlideIdInternal(),
      getElementId: () => tableRef.getObjectId(),
      getRawText: () => tableRef._getCellTextInternal(row, col),
      setRawText: (next) => tableRef._setCellTextInternal(row, col, next),
      getCellCoord: () => ({ row, col }),
    });
  }
}

export class Table extends PageElement {
  private readonly numRows: number;
  private readonly numCols: number;
  private readonly cells: string[][];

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
  ) {
    super(port, slide, id, PageElementType.TABLE, leftPt, topPt, widthPt, heightPt);
    this.numRows = rows;
    this.numCols = cols;
    this.cells = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: cols }, (__, c) => initialCells?.[r]?.[c] ?? ''),
    );
  }

  public getNumRows(): number {
    this.assertAlive();
    return this.numRows;
  }

  public getNumColumns(): number {
    this.assertAlive();
    return this.numCols;
  }

  public getCell(rowIndex: number, columnIndex: number): TableCell {
    this.assertAlive();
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
    return new TableCell(this.port, this, rowIndex, columnIndex);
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
  public _replaceTextInternal(findText: string, replaceText: string): number {
    if (this.isRemoved() || findText.length === 0) {
      return 0;
    }
    let count = 0;
    for (let r = 0; r < this.numRows; r += 1) {
      const row = this.cells[r];
      if (!row) continue;
      for (let c = 0; c < this.numCols; c += 1) {
        const cellVal = row[c] ?? '';
        const parts = cellVal.split(findText);
        if (parts.length > 1) {
          row[c] = parts.join(replaceText);
          count += parts.length - 1;
        }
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
  }

  public getNativeType(): string {
    this.assertAlive();
    return this.nativeType;
  }
}

export class Slide {
  private readonly port: HostMutationPort;
  private readonly presentation: Presentation;
  private readonly id: string;
  private backgroundHex: string;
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
    for (const el of init.elements) {
      this.elements.push(this.hydrateElement(el));
    }
  }

  private hydrateElement(el: ElementInitState): PageElement {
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

  public getBackgroundColor(): string {
    this.assertAlive();
    return this.backgroundHex;
  }

  public setBackgroundColor(hexColor: string): this {
    this.assertAlive();
    const normalized = normalizeHexColor(hexColor, 'backgroundColor');
    this.port.commitMutation({
      type: 'set_slide_background',
      slideId: this.id,
      colorHex: normalized,
    });
    this.backgroundHex = normalized;
    return this;
  }

  public getPageElements(): PageElement[] {
    this.assertAlive();
    return this.elements.filter((el) => !el.isRemoved());
  }

  public getPageElementById(elementId: string): PageElement | null {
    this.assertAlive();
    const found = this.elements.find((el) => !el.isRemoved() && el.getObjectId() === elementId);
    return found ?? null;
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

  public insertShape(
    shapeType: ShapeTypeName,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
  ): Shape {
    this.assertAlive();
    if (!(shapeType in ShapeType)) {
      throw new ScriptValidationError(`Invalid ShapeType: "${String(shapeType)}"`);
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

  public insertTextBox(
    text: string,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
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

  public insertImage(
    sourceUri: string,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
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

  public insertTable(
    rows: number,
    columns: number,
    leftPt: number,
    topPt: number,
    widthPt: number,
    heightPt: number,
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
   * Extension method bridging SVG fragments to Layer 3 `compiler-svg` native DrawingML compilation.
   */
  public insertSvgFragment(
    svgMarkup: string,
    leftPt = 0,
    topPt = 0,
    widthPt = this.presentation.getPageWidth(),
    heightPt = this.presentation.getPageHeight(),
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
    });

    return {
      id: fragmentId,
      slideId: this.id,
      svgMarkup: validMarkup,
      bounds,
    };
  }

  public duplicate(): Slide {
    this.assertAlive();
    return this.presentation._duplicateSlideInternal(this);
  }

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
  public _notifyElementRemoved(_elementId: string): void {
    // Element flags itself removed; retained in list for deterministic handle checks.
  }

  /** @internal */
  public _replaceTextInternal(findText: string, replaceText: string): number {
    if (this.removed) return 0;
    let count = 0;
    for (const el of this.elements) {
      if (el instanceof Shape || el instanceof Table) {
        count += el._replaceTextInternal(findText, replaceText);
      }
    }
    return count;
  }
}

export class Presentation {
  private readonly port: HostMutationPort;
  private readonly id: string;
  private readonly widthPt: number;
  private readonly heightPt: number;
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

  public getSlides(): Slide[] {
    return this.slides.filter((s) => !s.isRemoved());
  }

  public getSlideById(slideId: string): Slide | null {
    const found = this.slides.find((s) => !s.isRemoved() && s.getObjectId() === slideId);
    return found ?? null;
  }

  public appendSlide(): Slide {
    const slideId = this.port.allocateId('s');
    const activeCount = this.getSlides().length;
    this.port.commitMutation({
      type: 'insert_slide',
      slideId,
      index: activeCount,
    });
    const slide = new Slide(this.port, this, {
      id: slideId,
      backgroundHex: '#FFFFFF',
      elements: [],
    });
    this.slides.push(slide);
    return slide;
  }

  public replaceAllText(findText: string, replaceText: string): number {
    const validFind = assertNonEmptyString(findText, 'findText');
    if (typeof replaceText !== 'string') {
      throw new ScriptValidationError('replaceText must be a string');
    }
    let occurrences = 0;
    for (const slide of this.getSlides()) {
      occurrences += slide._replaceTextInternal(validFind, replaceText);
    }
    this.port.commitMutation({
      type: 'replace_all_text',
      findText: validFind,
      replaceText,
      occurrences,
    });
    return occurrences;
  }

  /** @internal */
  public _duplicateSlideInternal(source: Slide): Slide {
    const active = this.getSlides();
    const sourceIdx = active.indexOf(source);
    const insertIdx = sourceIdx >= 0 ? sourceIdx + 1 : active.length;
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
      elements: [],
    });
    const rawIdx = this.slides.indexOf(source);
    if (rawIdx >= 0) {
      this.slides.splice(rawIdx + 1, 0, clone);
    } else {
      this.slides.push(clone);
    }
    return clone;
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
  readonly ListPreset: typeof ListPreset;
  readonly PageElementType: typeof PageElementType;
  readonly DeckBuilder: DeckBuilderNamespace;
}

export function createSlidesApp(port: HostMutationPort): SlidesAppInstance {
  let activePresentation: Presentation | undefined;
  const deckBuilder = new DeckBuilderNamespace(port);

  return {
    getActivePresentation(): Presentation {
      if (!activePresentation) {
        activePresentation = new Presentation(port);
      }
      return activePresentation;
    },
    ShapeType,
    LineCategory,
    ContentAlignment,
    ListPreset,
    PageElementType,
    DeckBuilder: deckBuilder,
  };
}
