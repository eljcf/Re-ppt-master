// AUTO-GENERATED FROM packages/script-api/src BY ast-extractor.ts — DO NOT EDIT MANUALLY.
import type { ApiSymbolDocEntry, EnumCatalogEntry } from './types.js';
export const GENERATED_ENUM_ENTRIES: readonly EnumCatalogEntry[] = [
  {
    "enumName": "ShapeType",
    "typeAliasName": "ShapeTypeName",
    "qualifiedName": "SlidesApp.ShapeType",
    "values": [
      "RECTANGLE",
      "ROUND_RECTANGLE",
      "ELLIPSE",
      "TEXT_BOX",
      "RIGHT_ARROW",
      "LEFT_ARROW",
      "UP_ARROW",
      "DOWN_ARROW",
      "CHEVRON",
      "DIAMOND",
      "TRIANGLE",
      "HEXAGON",
      "PENTAGON",
      "STAR_5",
      "PARALLELOGRAM",
      "TRAPEZOID",
      "CLOUD",
      "CALLOUT_RECTANGLE",
      "CUSTOM_PATH"
    ]
  },
  {
    "enumName": "LineCategory",
    "typeAliasName": "LineCategoryName",
    "qualifiedName": "SlidesApp.LineCategory",
    "values": [
      "STRAIGHT",
      "BENT",
      "CURVED"
    ]
  },
  {
    "enumName": "ContentAlignment",
    "typeAliasName": "ContentAlignmentName",
    "qualifiedName": "SlidesApp.ContentAlignment",
    "values": [
      "TOP",
      "MIDDLE",
      "BOTTOM"
    ]
  },
  {
    "enumName": "ParagraphAlignment",
    "typeAliasName": "ParagraphAlignmentName",
    "qualifiedName": "SlidesApp.ParagraphAlignment",
    "values": [
      "START",
      "LEFT",
      "CENTER",
      "RIGHT",
      "END",
      "JUSTIFIED"
    ]
  },
  {
    "enumName": "ListPreset",
    "typeAliasName": "ListPresetName",
    "qualifiedName": "SlidesApp.ListPreset",
    "values": [
      "DISC_CIRCLE_SQUARE",
      "DIGIT_ALPHA_ROMAN",
      "ARROW_DIAMOND_DISC",
      "CHECKBOX",
      "DIAMONDX_ARROW_HOLLOWSQUARE"
    ]
  },
  {
    "enumName": "PredefinedLayout",
    "typeAliasName": "PredefinedLayoutName",
    "qualifiedName": "SlidesApp.PredefinedLayout",
    "values": [
      "BLANK",
      "TITLE",
      "TITLE_AND_BODY",
      "SECTION_HEADER",
      "TITLE_AND_TWO_COLUMNS",
      "TITLE_ONLY",
      "ONE_COLUMN_TEXT",
      "MAIN_POINT",
      "BIG_NUMBER"
    ]
  },
  {
    "enumName": "PlaceholderType",
    "typeAliasName": "PlaceholderTypeName",
    "qualifiedName": "SlidesApp.PlaceholderType",
    "values": [
      "NONE",
      "TITLE",
      "CENTER_TITLE",
      "SUBTITLE",
      "BODY",
      "OBJECT",
      "HEADER",
      "FOOTER",
      "SLIDE_NUMBER",
      "DATE_AND_TIME"
    ]
  },
  {
    "enumName": "ThemeColorType",
    "typeAliasName": "ThemeColorTypeName",
    "qualifiedName": "SlidesApp.ThemeColorType",
    "values": [
      "DARK1",
      "LIGHT1",
      "DARK2",
      "LIGHT2",
      "ACCENT1",
      "ACCENT2",
      "ACCENT3",
      "ACCENT4",
      "ACCENT5",
      "ACCENT6",
      "HYPERLINK",
      "FOLLOWED_HYPERLINK"
    ]
  },
  {
    "enumName": "DashStyle",
    "typeAliasName": "DashStyleName",
    "qualifiedName": "SlidesApp.DashStyle",
    "values": [
      "SOLID",
      "DOT",
      "DASH",
      "DASH_DOT",
      "LONG_DASH",
      "LONG_DASH_DOT"
    ]
  },
  {
    "enumName": "ArrowStyle",
    "typeAliasName": "ArrowStyleName",
    "qualifiedName": "SlidesApp.ArrowStyle",
    "values": [
      "NONE",
      "STEALTH_ARROW",
      "FILL_ARROW",
      "OPEN_ARROW",
      "FILL_CIRCLE",
      "FILL_DIAMOND",
      "FILL_SQUARE"
    ]
  },
  {
    "enumName": "PageElementType",
    "typeAliasName": "PageElementKind",
    "qualifiedName": "SlidesApp.PageElementType",
    "values": [
      "SHAPE",
      "IMAGE",
      "LINE",
      "TABLE",
      "GROUP",
      "UNSUPPORTED"
    ]
  }
];

export const GENERATED_API_ENTRIES: readonly ApiSymbolDocEntry[] = [
  {
    "kind": "api",
    "symbol": "Presentation.getId",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getId(): string",
    "keywords": [
      "Presentation.getId",
      "get id"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.getPageWidth",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getPageWidth(): number",
    "keywords": [
      "Presentation.getPageWidth",
      "get page width"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.getPageHeight",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getPageHeight(): number",
    "keywords": [
      "Presentation.getPageHeight",
      "get page height"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.getSlides",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getSlides(): Slide[]",
    "summary": "Returns ordered `0-based` array of active `Slide` objects in the presentation.",
    "keywords": [
      "获取全部幻灯片",
      "遍历页面",
      "getSlides"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.getSlideById",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getSlideById(slideId: string): Slide | null",
    "summary": "Finds a `Slide` by deterministic `SlideTree` page ID (e.g. `p256`).",
    "keywords": [
      "按ID获取幻灯片",
      "getSlideById"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.getPageElementById",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "getPageElementById(elementId: string): PageElement | null",
    "summary": "Finds a `PageElement` across all slides (including nested `GROUP` children) by `SlideTree` ID.",
    "keywords": [
      "全局按ID查找元素",
      "Presentation.getPageElementById"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.appendSlide",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "appendSlide(layoutOrSourceSlide?: PredefinedLayoutName | Slide): Slide",
    "summary": "Appends a new slide at the end of the presentation (optionally cloning a source `Slide` or applying a `PredefinedLayout`).",
    "enumHint": "PredefinedLayoutName (SlidesApp.PredefinedLayout): BLANK | TITLE | TITLE_AND_BODY | SECTION_HEADER | TITLE_AND_TWO_COLUMNS | TITLE_ONLY | ONE_COLUMN_TEXT | MAIN_POINT | BIG_NUMBER",
    "keywords": [
      "新建幻灯片",
      "末尾加页",
      "appendSlide"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.insertSlide",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "insertSlide(insertionIndex: number, layoutOrSourceSlide?: PredefinedLayoutName | Slide): Slide",
    "summary": "Inserts a new slide at `0 <= insertionIndex <= slideCount` (supports `PredefinedLayout` or source `Slide` clone).",
    "enumHint": "PredefinedLayoutName (SlidesApp.PredefinedLayout): BLANK | TITLE | TITLE_AND_BODY | SECTION_HEADER | TITLE_AND_TWO_COLUMNS | TITLE_ONLY | ONE_COLUMN_TEXT | MAIN_POINT | BIG_NUMBER",
    "keywords": [
      "指定位置插入幻灯片",
      "insertSlide"
    ]
  },
  {
    "kind": "api",
    "symbol": "Presentation.replaceAllText",
    "category": "presentation",
    "via": "SlidesApp.getActivePresentation()",
    "signature": "replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number",
    "summary": "Replaces all occurrences of `findText` across every shape and table cell in the presentation.",
    "keywords": [
      "替换全部文本",
      "全稿批量替换文字",
      "replaceAllText",
      "find",
      "replace"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.assertAlive",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "assertAlive(): void",
    "keywords": [
      "Slide.assertAlive",
      "assert alive"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.isRemoved",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "isRemoved(): boolean",
    "keywords": [
      "Slide.isRemoved",
      "is removed"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getObjectId",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getObjectId(): string",
    "keywords": [
      "Slide.getObjectId",
      "get object id"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getBackground",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getBackground(): PageBackground",
    "summary": "Returns `PageBackground` handle (`slide.getBackground().setSolidFill('#0F172A')`).",
    "keywords": [
      "幻灯片背景",
      "页面底色",
      "getBackground",
      "setSolidFill"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getBackgroundColor",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getBackgroundColor(): string",
    "keywords": [
      "Slide.getBackgroundColor",
      "get background color"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.setBackgroundColor",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "setBackgroundColor(hexColor: string, alpha?: number): this",
    "summary": "Sets solid slide background color (`#RRGGBB`).",
    "keywords": [
      "设置页面背景色",
      "setBackgroundColor"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getPageElements",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getPageElements(): PageElement[]",
    "keywords": [
      "Slide.getPageElements",
      "get page elements"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getPageElementById",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getPageElementById(elementId: string): PageElement | null",
    "summary": "Finds any element on this slide (including nested `GROUP` descendants) by deterministic `SlideTree` ID.",
    "keywords": [
      "按ID查找元素",
      "获取页面对象",
      "getPageElementById"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getShapes",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getShapes(): Shape[]",
    "keywords": [
      "Slide.getShapes",
      "get shapes"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getImages",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getImages(): Image[]",
    "keywords": [
      "Slide.getImages",
      "get images"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getLines",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getLines(): Line[]",
    "keywords": [
      "Slide.getLines",
      "get lines"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getTables",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getTables(): Table[]",
    "keywords": [
      "Slide.getTables",
      "get tables"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getGroups",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getGroups(): Group[]",
    "keywords": [
      "Slide.getGroups",
      "get groups"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getPlaceholder",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getPlaceholder(placeholderType: PlaceholderTypeName): PageElement | null",
    "summary": "Finds the first shape matching `PlaceholderType` (`TITLE`, `SUBTITLE`, `BODY`, `FOOTER`, etc.).",
    "enumHint": "PlaceholderTypeName (SlidesApp.PlaceholderType): NONE | TITLE | CENTER_TITLE | SUBTITLE | BODY | OBJECT | HEADER | FOOTER | SLIDE_NUMBER | DATE_AND_TIME",
    "keywords": [
      "获取标题占位符",
      "查找占位符",
      "getPlaceholder",
      "TITLE",
      "BODY"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertShape",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertShape(shapeType: ShapeTypeName, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number): Shape",
    "summary": "Inserts a native preset geometry shape (`SlidesApp.ShapeType`) in `pt` coordinates.",
    "enumHint": "ShapeTypeName (SlidesApp.ShapeType): RECTANGLE | ROUND_RECTANGLE | ELLIPSE | TEXT_BOX | RIGHT_ARROW | LEFT_ARROW | UP_ARROW | DOWN_ARROW | CHEVRON | DIAMOND | TRIANGLE | HEXAGON | PENTAGON | STAR_5 | PARALLELOGRAM | TRAPEZOID | CLOUD | CALLOUT_RECTANGLE | CUSTOM_PATH",
    "keywords": [
      "插入形状",
      "矩形",
      "圆角矩形",
      "椭圆",
      "箭头",
      "insertShape"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertTextBox",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertTextBox(text: string, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number): Shape",
    "summary": "Inserts a text box shape with initial text at `(leftPt, topPt, widthPt, heightPt)`.",
    "keywords": [
      "插入文本框",
      "新建文字",
      "insertTextBox",
      "textbox"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertImage",
    "category": "image",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertImage(sourceUri: string, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number): Image",
    "summary": "Inserts an image from a whitelisted workspace path or `data:image/...` URI in `pt` coordinates.",
    "keywords": [
      "插入图片",
      "添加配图",
      "insertImage"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertLine",
    "category": "line",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertLine(lineCategory: LineCategoryName, startXPt: number, startYPt: number, endXPt: number, endYPt: number): Line",
    "summary": "Inserts a straight, bent, or curved line/connector (`SlidesApp.LineCategory`) between two `pt` points.",
    "enumHint": "LineCategoryName (SlidesApp.LineCategory): STRAIGHT | BENT | CURVED",
    "keywords": [
      "插入线条",
      "分割线",
      "连接线",
      "insertLine",
      "STRAIGHT",
      "BENT",
      "CURVED"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertTable",
    "category": "table",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertTable(rows: number, columns: number, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number): Table",
    "summary": "Inserts a native DrawingML table (`rows x columns`) at `(leftPt, topPt, widthPt, heightPt)`.",
    "keywords": [
      "插入表格",
      "新建数据表",
      "insertTable"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.insertSvgFragment",
    "category": "extension",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "insertSvgFragment(svgMarkup: string, leftPt?: number, topPt?: number, widthPt?: number, heightPt?: number, options?: SvgFragmentCompileOptions): SvgFragmentSpec",
    "summary": "Compiles an SVG fragment into native editable DrawingML shapes/charts/formulas on this slide.",
    "keywords": [
      "注入SVG片段",
      "矢量图示转原生形状",
      "insertSvgFragment"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.replaceAllText",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number",
    "summary": "Replaces all occurrences of `findText` across shapes and tables on this single slide.",
    "keywords": [
      "单页批量替换文字",
      "Slide.replaceAllText"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getNotesPage",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getNotesPage(): NotesPage",
    "summary": "Returns `NotesPage` handle (`slide.getNotesPage().getSpeakerNotesShape().getText().setText(...)`).",
    "keywords": [
      "演讲者备注",
      "备注页",
      "getNotesPage",
      "speaker",
      "notes"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.getNotesText",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "getNotesText(): string",
    "keywords": [
      "Slide.getNotesText",
      "get notes text"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.setNotesText",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "setNotesText(notes: string): this",
    "keywords": [
      "Slide.setNotesText",
      "set notes text"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.isSkipped",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "isSkipped(): boolean",
    "keywords": [
      "Slide.isSkipped",
      "is skipped"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.setSkipped",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "setSkipped(skipped: boolean): this",
    "summary": "Marks or unmarks this slide as hidden (`show=\"0\"` -> `[hidden]` in `SlideTree`).",
    "keywords": [
      "隐藏幻灯片",
      "跳过页面",
      "setSkipped",
      "hidden"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.duplicate",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "duplicate(): Slide",
    "summary": "Duplicates this slide immediately after its current position and returns the new `Slide`.",
    "keywords": [
      "复制幻灯片",
      "克隆整页",
      "Slide.duplicate"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.move",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "move(targetIndex: number): this",
    "summary": "Moves this slide to `0-based` `targetIndex` within the presentation.",
    "keywords": [
      "移动幻灯片顺序",
      "调整页码排序",
      "Slide.move"
    ]
  },
  {
    "kind": "api",
    "symbol": "Slide.remove",
    "category": "slide",
    "via": "SlidesApp.getActivePresentation().getSlides()[index]",
    "signature": "remove(): void",
    "summary": "Removes this slide and invalidates all element handles belonging to it.",
    "keywords": [
      "删除幻灯片",
      "Slide.remove"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.assertAlive",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "assertAlive(): void",
    "keywords": [
      "PageElement.assertAlive",
      "assert alive"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.isRemoved",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "isRemoved(): boolean",
    "keywords": [
      "PageElement.isRemoved",
      "is removed"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getObjectId",
    "category": "shape",
    "via": "slide.getPageElements()[i]",
    "signature": "getObjectId(): string",
    "summary": "Returns deterministic stable element handle ID matching `SlideTree` `[<id>]`.",
    "keywords": [
      "获取元素ID",
      "getObjectId",
      "handle"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getPageElementType",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getPageElementType(): PageElementKind",
    "enumHint": "PageElementKind (SlidesApp.PageElementType): SHAPE | IMAGE | LINE | TABLE | GROUP | UNSUPPORTED",
    "keywords": [
      "PageElement.getPageElementType",
      "get page element type"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getLeft",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getLeft(): number",
    "keywords": [
      "PageElement.getLeft",
      "get left"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getTop",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getTop(): number",
    "keywords": [
      "PageElement.getTop",
      "get top"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getWidth",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getWidth(): number",
    "keywords": [
      "PageElement.getWidth",
      "get width"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getHeight",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getHeight(): number",
    "keywords": [
      "PageElement.getHeight",
      "get height"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setLeft",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setLeft(leftPt: number): this",
    "summary": "Moves element horizontal `left` position in global `pt`.",
    "keywords": [
      "设置横坐标",
      "X坐标移动",
      "setLeft",
      "position"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setTop",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setTop(topPt: number): this",
    "summary": "Moves element vertical `top` position in global `pt`.",
    "keywords": [
      "设置纵坐标",
      "Y坐标移动",
      "setTop",
      "position"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setWidth",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setWidth(widthPt: number): this",
    "summary": "Resizes element `width` in `pt` (`width > 0`).",
    "keywords": [
      "设置宽度",
      "调整大小",
      "setWidth",
      "resize"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setHeight",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setHeight(heightPt: number): this",
    "summary": "Resizes element `height` in `pt` (`height > 0`).",
    "keywords": [
      "设置高度",
      "调整大小",
      "setHeight",
      "resize"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getRotation",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getRotation(): number",
    "keywords": [
      "PageElement.getRotation",
      "get rotation"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setRotation",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setRotation(angleDeg: number): this",
    "summary": "Sets clockwise rotation angle in degrees (`0 ~ 360`).",
    "keywords": [
      "旋转角度",
      "setRotation",
      "rotate"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getTitle",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getTitle(): string",
    "keywords": [
      "PageElement.getTitle",
      "get title"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setTitle",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setTitle(title: string): this",
    "keywords": [
      "PageElement.setTitle",
      "set title"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.getDescription",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "getDescription(): string",
    "keywords": [
      "PageElement.getDescription",
      "get description"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.setDescription",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "setDescription(altText: string): this",
    "summary": "Sets element Alt Text (`descr`) description preserved in OOXML `<p:cNvPr descr=\"...\">`.",
    "keywords": [
      "无障碍描述",
      "替代文本",
      "setDescription",
      "alt",
      "text"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.bringToFront",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "bringToFront(): this",
    "keywords": [
      "PageElement.bringToFront",
      "bring to front"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.bringForward",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "bringForward(): this",
    "keywords": [
      "PageElement.bringForward",
      "bring forward"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.sendBackward",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "sendBackward(): this",
    "keywords": [
      "PageElement.sendBackward",
      "send backward"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.sendToBack",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "sendToBack(): this",
    "keywords": [
      "PageElement.sendToBack",
      "send to back"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.duplicate",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "duplicate(): PageElement",
    "summary": "Clones this page element on the same slide and returns the new handle.",
    "keywords": [
      "复制元素",
      "克隆形状",
      "duplicate",
      "clone"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.remove",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "remove(): void",
    "summary": "Removes this page element from its slide and tombstones the handle.",
    "keywords": [
      "删除元素",
      "移除形状",
      "remove"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.asShape",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "asShape(): Shape",
    "keywords": [
      "PageElement.asShape",
      "as shape"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.asImage",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "asImage(): Image",
    "keywords": [
      "PageElement.asImage",
      "as image"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.asLine",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "asLine(): Line",
    "keywords": [
      "PageElement.asLine",
      "as line"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.asTable",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "asTable(): Table",
    "keywords": [
      "PageElement.asTable",
      "as table"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageElement.asGroup",
    "category": "shape",
    "via": "slide.getPageElementById(id)",
    "signature": "asGroup(): Group",
    "keywords": [
      "PageElement.asGroup",
      "as group"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getShapeType",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getShapeType(): ShapeTypeName",
    "enumHint": "ShapeTypeName (SlidesApp.ShapeType): RECTANGLE | ROUND_RECTANGLE | ELLIPSE | TEXT_BOX | RIGHT_ARROW | LEFT_ARROW | UP_ARROW | DOWN_ARROW | CHEVRON | DIAMOND | TRIANGLE | HEXAGON | PENTAGON | STAR_5 | PARALLELOGRAM | TRAPEZOID | CLOUD | CALLOUT_RECTANGLE | CUSTOM_PATH",
    "keywords": [
      "Shape.getShapeType",
      "get shape type"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getPlaceholderType",
    "category": "shape",
    "via": "slide.getShapes()[i]",
    "signature": "getPlaceholderType(): PlaceholderTypeName | null",
    "summary": "Returns placeholder role (`TITLE`, `SUBTITLE`, `BODY`, `FOOTER`, etc.) or `null` if regular shape.",
    "enumHint": "PlaceholderTypeName (SlidesApp.PlaceholderType): NONE | TITLE | CENTER_TITLE | SUBTITLE | BODY | OBJECT | HEADER | FOOTER | SLIDE_NUMBER | DATE_AND_TIME",
    "keywords": [
      "占位符类型",
      "标题占位符",
      "getPlaceholderType",
      "TITLE",
      "BODY"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getFillColor",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getFillColor(): string | undefined",
    "keywords": [
      "Shape.getFillColor",
      "get fill color"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.setFillColor",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "setFillColor(hexColor: string, alpha?: number): this",
    "summary": "Sets solid fill hex color (`#RRGGBB` or `#RGB`) on this shape.",
    "keywords": [
      "设置形状背景色",
      "填充颜色",
      "setFillColor",
      "fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getFill",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getFill(): SolidFill",
    "summary": "Returns GAS-compatible `SolidFill` handle (`getFill().setSolidFill('#F8FAFC')` / `.setTransparent()`).",
    "keywords": [
      "形状填充",
      "透明背景",
      "getFill",
      "setSolidFill",
      "setTransparent"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getBorder",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getBorder(): Border",
    "summary": "Returns `Border` handle for configuring stroke color, weight in `pt`, and dash style.",
    "keywords": [
      "形状边框",
      "描边线宽虚线",
      "getBorder",
      "stroke",
      "border"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getContentAlignment",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getContentAlignment(): ContentAlignmentName",
    "enumHint": "ContentAlignmentName (SlidesApp.ContentAlignment): TOP | MIDDLE | BOTTOM",
    "keywords": [
      "Shape.getContentAlignment",
      "get content alignment"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.setContentAlignment",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "setContentAlignment(alignment: ContentAlignmentName): this",
    "summary": "Sets vertical text alignment inside the shape (`TOP`, `MIDDLE`, `BOTTOM`).",
    "enumHint": "ContentAlignmentName (SlidesApp.ContentAlignment): TOP | MIDDLE | BOTTOM",
    "keywords": [
      "设置文本框垂直居中",
      "垂直对齐",
      "顶部底部对齐",
      "setContentAlignment",
      "TOP",
      "MIDDLE",
      "BOTTOM"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getConnectionSites",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getConnectionSites(): ConnectionSite[]",
    "summary": "Returns the 4 cardinal `ConnectionSite` anchor points (`0: TOP`, `1: LEFT`, `2: BOTTOM`, `3: RIGHT`).",
    "keywords": [
      "连接点",
      "锚点",
      "连接线绑定",
      "getConnectionSites",
      "connector"
    ]
  },
  {
    "kind": "api",
    "symbol": "Shape.getText",
    "category": "shape",
    "via": "slide.getPageElementById(id).asShape()",
    "signature": "getText(): TextRange",
    "summary": "Returns `TextRange` handle for reading/editing text and rich styles inside this shape.",
    "keywords": [
      "获取文本框内容",
      "读写文字",
      "getText",
      "TextRange"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.getSourceUri",
    "category": "image",
    "via": "slide.getPageElementById(id).asImage()",
    "signature": "getSourceUri(): string",
    "keywords": [
      "Image.getSourceUri",
      "get source uri"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.isCropped",
    "category": "image",
    "via": "slide.getPageElementById(id).asImage()",
    "signature": "isCropped(): boolean",
    "keywords": [
      "Image.isCropped",
      "is cropped"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.getAltTitle",
    "category": "image",
    "via": "slide.getPageElementById(id).asImage()",
    "signature": "getAltTitle(): string",
    "keywords": [
      "Image.getAltTitle",
      "get alt title"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.setAltTitle",
    "category": "image",
    "via": "slide.getImages()[i]",
    "signature": "setAltTitle(altTitle: string): this",
    "summary": "Updates image Alt Text (`descr` / `title`) without altering media or crop geometry.",
    "keywords": [
      "设置图片描述",
      "替代文本",
      "setAltTitle",
      "alt"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.replace",
    "category": "image",
    "via": "slide.getPageElementById(id).asImage()",
    "signature": "replace(imageSourceUri: string, cropToFit?: boolean): this",
    "summary": "Replaces image media in-place while preserving Z-order, rounded/custom clipping frame, border, animations, and existing Alt Text.",
    "keywords": [
      "原地替换图片保持裁剪",
      "换图不改层级",
      "Image.replace",
      "center",
      "crop"
    ]
  },
  {
    "kind": "api",
    "symbol": "Image.getBorder",
    "category": "image",
    "via": "slide.getPageElementById(id).asImage()",
    "signature": "getBorder(): Border",
    "summary": "Returns `Border` handle for image frame stroke styling.",
    "keywords": [
      "图片边框",
      "Image.getBorder"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getLineCategory",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getLineCategory(): LineCategoryName",
    "enumHint": "LineCategoryName (SlidesApp.LineCategory): STRAIGHT | BENT | CURVED",
    "keywords": [
      "Line.getLineCategory",
      "get line category"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getStart",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getStart(): { left: number; top: number; x: number; y: number }",
    "keywords": [
      "Line.getStart",
      "get start"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setStart",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setStart(leftPt: number, topPt: number): this",
    "summary": "Moves line start coordinate `(leftPt, topPt)`.",
    "keywords": [
      "设置线条起点",
      "setStart"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getEnd",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getEnd(): { left: number; top: number; x: number; y: number }",
    "keywords": [
      "Line.getEnd",
      "get end"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setEnd",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setEnd(leftPt: number, topPt: number): this",
    "summary": "Moves line end coordinate `(leftPt, topPt)`.",
    "keywords": [
      "设置线条终点",
      "setEnd"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setStartConnection",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setStartConnection(site: ConnectionSite): this",
    "summary": "Binds line start endpoint to a shape `ConnectionSite` (`<a:stCxn>`).",
    "keywords": [
      "绑定连接线起点",
      "流程图连线",
      "setStartConnection",
      "connector"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setEndConnection",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setEndConnection(site: ConnectionSite): this",
    "summary": "Binds line end endpoint to a shape `ConnectionSite` (`<a:endCxn>`).",
    "keywords": [
      "绑定连接线终点",
      "流程图连线",
      "setEndConnection",
      "connector"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getStartConnection",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getStartConnection(): LineEndpointBinding | undefined",
    "keywords": [
      "Line.getStartConnection",
      "get start connection"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getEndConnection",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getEndConnection(): LineEndpointBinding | undefined",
    "keywords": [
      "Line.getEndConnection",
      "get end connection"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getLineFill",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getLineFill(): LineFill",
    "keywords": [
      "Line.getLineFill",
      "get line fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setStrokeColor",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setStrokeColor(hexColor: string): this",
    "summary": "Sets line stroke hex color (`#RRGGBB`).",
    "keywords": [
      "设置线条颜色",
      "setStrokeColor"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setWeight",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setWeight(weightPt: number): this",
    "summary": "Sets line stroke weight in `pt`.",
    "keywords": [
      "设置线宽",
      "线条粗细",
      "setWeight"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setDashStyle",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setDashStyle(style: DashStyleName): this",
    "summary": "Sets line dash style (`SOLID`, `DOT`, `DASH`, `LONG_DASH`).",
    "enumHint": "DashStyleName (SlidesApp.DashStyle): SOLID | DOT | DASH | DASH_DOT | LONG_DASH | LONG_DASH_DOT",
    "keywords": [
      "虚线样式",
      "setDashStyle"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setStartArrow",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setStartArrow(style: ArrowStyleName): this",
    "summary": "Sets start arrowhead style (`SlidesApp.ArrowStyle`).",
    "enumHint": "ArrowStyleName (SlidesApp.ArrowStyle): NONE | STEALTH_ARROW | FILL_ARROW | OPEN_ARROW | FILL_CIRCLE | FILL_DIAMOND | FILL_SQUARE",
    "keywords": [
      "起点箭头",
      "setStartArrow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.setEndArrow",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "setEndArrow(style: ArrowStyleName): this",
    "summary": "Sets end arrowhead style (`SlidesApp.ArrowStyle`).",
    "enumHint": "ArrowStyleName (SlidesApp.ArrowStyle): NONE | STEALTH_ARROW | FILL_ARROW | OPEN_ARROW | FILL_CIRCLE | FILL_DIAMOND | FILL_SQUARE",
    "keywords": [
      "终点箭头",
      "带箭头连接线",
      "setEndArrow",
      "arrow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getStrokeColor",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getStrokeColor(): string",
    "keywords": [
      "Line.getStrokeColor",
      "get stroke color"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getWeight",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getWeight(): number",
    "keywords": [
      "Line.getWeight",
      "get weight"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getDashStyle",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getDashStyle(): DashStyleName",
    "enumHint": "DashStyleName (SlidesApp.DashStyle): SOLID | DOT | DASH | DASH_DOT | LONG_DASH | LONG_DASH_DOT",
    "keywords": [
      "Line.getDashStyle",
      "get dash style"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getStartArrow",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getStartArrow(): ArrowStyleName",
    "enumHint": "ArrowStyleName (SlidesApp.ArrowStyle): NONE | STEALTH_ARROW | FILL_ARROW | OPEN_ARROW | FILL_CIRCLE | FILL_DIAMOND | FILL_SQUARE",
    "keywords": [
      "Line.getStartArrow",
      "get start arrow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Line.getEndArrow",
    "category": "line",
    "via": "slide.getLines()[i]",
    "signature": "getEndArrow(): ArrowStyleName",
    "enumHint": "ArrowStyleName (SlidesApp.ArrowStyle): NONE | STEALTH_ARROW | FILL_ARROW | OPEN_ARROW | FILL_CIRCLE | FILL_DIAMOND | FILL_SQUARE",
    "keywords": [
      "Line.getEndArrow",
      "get end arrow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.getNumRows",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "getNumRows(): number",
    "keywords": [
      "Table.getNumRows",
      "get num rows"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.getNumColumns",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "getNumColumns(): number",
    "keywords": [
      "Table.getNumColumns",
      "get num columns"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.getRow",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "getRow(rowIndex: number): TableRow",
    "keywords": [
      "Table.getRow",
      "get row"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.getColumn",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "getColumn(columnIndex: number): TableColumn",
    "keywords": [
      "Table.getColumn",
      "get column"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.getCell",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "getCell(rowIndex: number, columnIndex: number): TableCell",
    "summary": "Returns `TableCell` at `(rowIndex, columnIndex)` (`0-based`).",
    "keywords": [
      "获取表格单元格",
      "Table.getCell"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.appendRow",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "appendRow(): TableRow",
    "summary": "Appends a new empty row at the bottom of the table.",
    "keywords": [
      "表格追加一行",
      "新增行",
      "Table.appendRow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.insertRow",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "insertRow(index: number): TableRow",
    "summary": "Inserts a new row at `0 <= index <= numRows` (rejects splitting across vertical merged spans).",
    "keywords": [
      "表格插入行",
      "Table.insertRow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.removeRow",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "removeRow(index: number): void",
    "summary": "Removes row at `0 <= index < numRows` (table must retain at least 1 row; rejects tearing merged spans).",
    "keywords": [
      "表格删除行",
      "Table.removeRow"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.appendColumn",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "appendColumn(): TableColumn",
    "summary": "Appends a new column at the right edge of the table.",
    "keywords": [
      "表格追加一列",
      "新增列",
      "Table.appendColumn"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.insertColumn",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "insertColumn(index: number): TableColumn",
    "summary": "Inserts a new column at `0 <= index <= numCols`.",
    "keywords": [
      "表格插入列",
      "Table.insertColumn"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.removeColumn",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "removeColumn(index: number): void",
    "summary": "Removes column at `0 <= index < numCols` (table must retain at least 1 column).",
    "keywords": [
      "表格删除列",
      "Table.removeColumn"
    ]
  },
  {
    "kind": "api",
    "symbol": "Table.mergeCells",
    "category": "table",
    "via": "slide.getTables()[i]",
    "signature": "mergeCells(startRow: number, startCol: number, rowSpan: number, colSpan: number): TableCell",
    "summary": "Merges rectangular cell range `[startRow..startRow+rowSpan-1, startCol..startCol+colSpan-1]` into head cell `[startRow, startCol]`.",
    "keywords": [
      "合并单元格",
      "跨列跨行表头",
      "Table.mergeCells",
      "gridSpan",
      "rowSpan"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getRowIndex",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getRowIndex(): number",
    "keywords": [
      "TableCell.getRowIndex",
      "get row index"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getColumnIndex",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getColumnIndex(): number",
    "keywords": [
      "TableCell.getColumnIndex",
      "get column index"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getRowSpan",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getRowSpan(): number",
    "keywords": [
      "TableCell.getRowSpan",
      "get row span"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getColSpan",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getColSpan(): number",
    "keywords": [
      "TableCell.getColSpan",
      "get col span"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.isMerged",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "isMerged(): boolean",
    "keywords": [
      "TableCell.isMerged",
      "is merged"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.isMergedSlave",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "isMergedSlave(): boolean",
    "keywords": [
      "TableCell.isMergedSlave",
      "is merged slave"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getMergeHead",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getMergeHead(): { row: number; col: number }",
    "keywords": [
      "TableCell.getMergeHead",
      "get merge head"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.setFillColor",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "setFillColor(hexColor: string): this",
    "summary": "Sets solid fill background color (`#RRGGBB`) on this table cell (rejects merged slave cells).",
    "keywords": [
      "设置单元格背景色",
      "表头底色",
      "setFillColor",
      "cell",
      "fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getFill",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getFill(): SolidFill",
    "keywords": [
      "TableCell.getFill",
      "get fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableCell.getText",
    "category": "table",
    "via": "table.getCell(row, col)",
    "signature": "getText(): TextRange",
    "summary": "Returns `TextRange` for this cell; mutating a merged slave cell throws `ScriptValidationError` pointing to the head cell.",
    "keywords": [
      "读写单元格文字",
      "表格内容",
      "TableCell.getText"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableRow.getNumCells",
    "category": "table",
    "via": "table.getRow(rowIndex)",
    "signature": "getNumCells(): number",
    "keywords": [
      "TableRow.getNumCells",
      "get num cells"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableRow.getCell",
    "category": "table",
    "via": "table.getRow(rowIndex)",
    "signature": "getCell(columnIndex: number): TableCell",
    "keywords": [
      "TableRow.getCell",
      "get cell"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableRow.remove",
    "category": "table",
    "via": "table.getRow(rowIndex)",
    "signature": "remove(): void",
    "keywords": [
      "TableRow.remove",
      "remove"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableColumn.getNumCells",
    "category": "table",
    "via": "table.getColumn(columnIndex)",
    "signature": "getNumCells(): number",
    "keywords": [
      "TableColumn.getNumCells",
      "get num cells"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableColumn.getCell",
    "category": "table",
    "via": "table.getColumn(columnIndex)",
    "signature": "getCell(rowIndex: number): TableCell",
    "keywords": [
      "TableColumn.getCell",
      "get cell"
    ]
  },
  {
    "kind": "api",
    "symbol": "TableColumn.remove",
    "category": "table",
    "via": "table.getColumn(columnIndex)",
    "signature": "remove(): void",
    "keywords": [
      "TableColumn.remove",
      "remove"
    ]
  },
  {
    "kind": "api",
    "symbol": "Group.getChildren",
    "category": "shape",
    "via": "slide.getGroups()[i]",
    "signature": "getChildren(): PageElement[]",
    "summary": "Returns direct child elements inside this group (already projected to global slide `pt` coordinates).",
    "keywords": [
      "获取编组子元素",
      "Group.getChildren"
    ]
  },
  {
    "kind": "api",
    "symbol": "Group.getPageElementById",
    "category": "shape",
    "via": "slide.getGroups()[i]",
    "signature": "getPageElementById(id: string): PageElement | null",
    "keywords": [
      "Group.getPageElementById",
      "get page element by id"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.asString",
    "category": "text",
    "via": "shape.getText()",
    "signature": "asString(): string",
    "summary": "Returns plain string content of this text range (`\\n` between paragraphs).",
    "keywords": [
      "读取文字",
      "获取文本内容",
      "asString",
      "get",
      "text"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.isEmpty",
    "category": "text",
    "via": "shape.getText()",
    "signature": "isEmpty(): boolean",
    "summary": "Returns true if this text range contains zero characters or only whitespace.",
    "keywords": [
      "判断文本为空",
      "isEmpty"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.getLength",
    "category": "text",
    "via": "shape.getText()",
    "signature": "getLength(): number",
    "keywords": [
      "TextRange.getLength",
      "get length"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.setText",
    "category": "text",
    "via": "shape.getText()",
    "signature": "setText(newText: string): this",
    "summary": "Replaces the content of this text range with `newText`.",
    "keywords": [
      "修改文本",
      "设置文字",
      "setText",
      "write",
      "text"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.appendText",
    "category": "text",
    "via": "shape.getText()",
    "signature": "appendText(suffix: string): TextRange",
    "summary": "Appends text to the end of this range and returns a `TextRange` covering the newly appended substring.",
    "keywords": [
      "追加文字",
      "appendText"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.insertText",
    "category": "text",
    "via": "shape.getText()",
    "signature": "insertText(startOffset: number, text: string): TextRange",
    "summary": "Inserts `text` at relative `startOffset` within this range and returns the inserted `TextRange`.",
    "keywords": [
      "插入文字",
      "insertText"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.clear",
    "category": "text",
    "via": "shape.getText()",
    "signature": "clear(startOffset?: number, endOffset?: number): this",
    "summary": "Clears the entire text range or relative `[startOffset, endOffset)` sub-range.",
    "keywords": [
      "清空文本",
      "删除文字",
      "clear"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.getRange",
    "category": "text",
    "via": "shape.getText()",
    "signature": "getRange(startOffset: number, endOffset: number): TextRange",
    "summary": "Extracts UTF-16 `[startOffset, endOffset)` sub-range for partial rich-text `<a:r>` styling.",
    "keywords": [
      "局部富文本",
      "子区间样式",
      "部分文字加粗变色",
      "getRange",
      "substring",
      "run"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.replaceAllText",
    "category": "text",
    "via": "shape.getText()",
    "signature": "replaceAllText(findText: string, replaceText: string, matchCase?: boolean): number",
    "summary": "Replaces all occurrences of `findText` within this text range and returns replacement count.",
    "keywords": [
      "替换形状内文本",
      "replaceAllText"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.getTextStyle",
    "category": "text",
    "via": "shape.getText()",
    "signature": "getTextStyle(): TextStyle",
    "summary": "Returns character-level `TextStyle` handle for this range.",
    "keywords": [
      "获取文字样式",
      "getTextStyle"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.getParagraphStyle",
    "category": "text",
    "via": "shape.getText()",
    "signature": "getParagraphStyle(): ParagraphStyle",
    "summary": "Returns paragraph-level `ParagraphStyle` handle for this range.",
    "keywords": [
      "获取段落样式",
      "对齐行距",
      "getParagraphStyle"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.getListStyle",
    "category": "text",
    "via": "shape.getText()",
    "signature": "getListStyle(): ListStyle",
    "summary": "Returns bullet/numbered `ListStyle` handle for this range.",
    "keywords": [
      "获取列表样式",
      "项目符号",
      "getListStyle"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextRange.applyListPreset",
    "category": "text",
    "via": "shape.getText()",
    "signature": "applyListPreset(preset: ListPresetName): this",
    "summary": "Convenience shortcut equivalent to `getListStyle().applyListPreset(preset)`.",
    "enumHint": "ListPresetName (SlidesApp.ListPreset): DISC_CIRCLE_SQUARE | DIGIT_ALPHA_ROMAN | ARROW_DIAMOND_DISC | CHECKBOX | DIAMONDX_ARROW_HOLLOWSQUARE",
    "keywords": [
      "设置项目符号列表",
      "applyListPreset"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setFontSize",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setFontSize(fontSizePt: number): this",
    "summary": "Sets font size in `pt` (`0 < pt <= 4000`) for the target text range.",
    "keywords": [
      "设置字号",
      "字体大小",
      "fontSize",
      "pt"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setForegroundColor",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setForegroundColor(colorHexOrTheme: string): this",
    "summary": "Sets text foreground color using `#RRGGBB` hex or `SlidesApp.ThemeColorType`.",
    "keywords": [
      "设置文字颜色",
      "字体颜色",
      "setForegroundColor",
      "hex",
      "color"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setFontFamily",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setFontFamily(fontFamily: string): this",
    "summary": "Sets Latin and East Asian font family name for the target text range.",
    "keywords": [
      "设置字体",
      "字体家族",
      "setFontFamily",
      "PingFang",
      "Arial"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setBold",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setBold(bold: boolean): this",
    "summary": "Toggles bold weight on the target text range.",
    "keywords": [
      "加粗",
      "粗体",
      "setBold",
      "bold"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setItalic",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setItalic(italic: boolean): this",
    "summary": "Toggles italic posture on the target text range.",
    "keywords": [
      "斜体",
      "setItalic",
      "italic"
    ]
  },
  {
    "kind": "api",
    "symbol": "TextStyle.setUnderline",
    "category": "text",
    "via": "shape.getText().getTextStyle()",
    "signature": "setUnderline(underline: boolean): this",
    "summary": "Toggles underline decoration on the target text range.",
    "keywords": [
      "下划线",
      "setUnderline",
      "underline"
    ]
  },
  {
    "kind": "api",
    "symbol": "ParagraphStyle.setParagraphAlignment",
    "category": "text",
    "via": "shape.getText().getParagraphStyle()",
    "signature": "setParagraphAlignment(alignment: ParagraphAlignmentName): this",
    "summary": "Sets horizontal paragraph alignment (`LEFT`, `CENTER`, `RIGHT`, `JUSTIFIED`).",
    "enumHint": "ParagraphAlignmentName (SlidesApp.ParagraphAlignment): START | LEFT | CENTER | RIGHT | END | JUSTIFIED",
    "keywords": [
      "段落水平对齐",
      "居中对齐",
      "左对齐",
      "右对齐",
      "setParagraphAlignment",
      "CENTER",
      "LEFT",
      "RIGHT"
    ]
  },
  {
    "kind": "api",
    "symbol": "ParagraphStyle.setLineSpacing",
    "category": "text",
    "via": "shape.getText().getParagraphStyle()",
    "signature": "setLineSpacing(multiplier: number): this",
    "summary": "Sets paragraph line-spacing multiplier (e.g. `1.2` or `1.5`, or percentage `120`).",
    "keywords": [
      "行距",
      "行高",
      "setLineSpacing",
      "line",
      "spacing"
    ]
  },
  {
    "kind": "api",
    "symbol": "ParagraphStyle.setSpaceAbove",
    "category": "text",
    "via": "shape.getText().getParagraphStyle()",
    "signature": "setSpaceAbove(pt: number): this",
    "summary": "Sets spacing before paragraph in `pt`.",
    "keywords": [
      "段前距",
      "setSpaceAbove"
    ]
  },
  {
    "kind": "api",
    "symbol": "ParagraphStyle.setSpaceBelow",
    "category": "text",
    "via": "shape.getText().getParagraphStyle()",
    "signature": "setSpaceBelow(pt: number): this",
    "summary": "Sets spacing after paragraph in `pt`.",
    "keywords": [
      "段后距",
      "setSpaceBelow"
    ]
  },
  {
    "kind": "api",
    "symbol": "ListStyle.applyListPreset",
    "category": "text",
    "via": "shape.getText().getListStyle()",
    "signature": "applyListPreset(preset: ListPresetName): this",
    "summary": "Applies bullet or numbered list preset (`SlidesApp.ListPreset`) to paragraphs in range.",
    "enumHint": "ListPresetName (SlidesApp.ListPreset): DISC_CIRCLE_SQUARE | DIGIT_ALPHA_ROMAN | ARROW_DIAMOND_DISC | CHECKBOX | DIAMONDX_ARROW_HOLLOWSQUARE",
    "keywords": [
      "项目符号",
      "列表编号",
      "applyListPreset",
      "bullet",
      "numbered",
      "list"
    ]
  },
  {
    "kind": "api",
    "symbol": "ListStyle.removeList",
    "category": "text",
    "via": "shape.getText().getListStyle()",
    "signature": "removeList(): this",
    "summary": "Removes bullet or numbered list markers from paragraphs in range.",
    "keywords": [
      "取消项目符号",
      "移除列表",
      "removeList"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.getWeight",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "getWeight(): number",
    "keywords": [
      "Border.getWeight",
      "get weight"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.setWeight",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "setWeight(weightPt: number): this",
    "keywords": [
      "Border.setWeight",
      "set weight"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.getDashStyle",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "getDashStyle(): DashStyleName",
    "enumHint": "DashStyleName (SlidesApp.DashStyle): SOLID | DOT | DASH | DASH_DOT | LONG_DASH | LONG_DASH_DOT",
    "keywords": [
      "Border.getDashStyle",
      "get dash style"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.setDashStyle",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "setDashStyle(style: DashStyleName): this",
    "enumHint": "DashStyleName (SlidesApp.DashStyle): SOLID | DOT | DASH | DASH_DOT | LONG_DASH | LONG_DASH_DOT",
    "keywords": [
      "Border.setDashStyle",
      "set dash style"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.getLineFill",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "getLineFill(): LineFill",
    "keywords": [
      "Border.getLineFill",
      "get line fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "Border.setTransparent",
    "category": "shape",
    "via": "shape.getBorder()",
    "signature": "setTransparent(): this",
    "keywords": [
      "Border.setTransparent",
      "set transparent"
    ]
  },
  {
    "kind": "api",
    "symbol": "SolidFill.getColorHex",
    "category": "shape",
    "via": "shape.getFill()",
    "signature": "getColorHex(): string | undefined",
    "keywords": [
      "SolidFill.getColorHex",
      "get color hex"
    ]
  },
  {
    "kind": "api",
    "symbol": "SolidFill.setSolidFill",
    "category": "shape",
    "via": "shape.getFill()",
    "signature": "setSolidFill(hexColor: string, alpha?: number): this",
    "keywords": [
      "SolidFill.setSolidFill",
      "set solid fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "SolidFill.setTransparent",
    "category": "shape",
    "via": "shape.getFill()",
    "signature": "setTransparent(): this",
    "keywords": [
      "SolidFill.setTransparent",
      "set transparent"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageBackground.getSolidFill",
    "category": "slide",
    "via": "slide.getBackground()",
    "signature": "getSolidFill(): { getColorHex(): string }",
    "keywords": [
      "PageBackground.getSolidFill",
      "get solid fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "PageBackground.setSolidFill",
    "category": "slide",
    "via": "slide.getBackground()",
    "signature": "setSolidFill(hexColor: string, alpha?: number): this",
    "keywords": [
      "PageBackground.setSolidFill",
      "set solid fill"
    ]
  },
  {
    "kind": "api",
    "symbol": "NotesPage.getSpeakerNotesShape",
    "category": "slide",
    "via": "slide.getNotesPage()",
    "signature": "getSpeakerNotesShape(): SpeakerNotesShape",
    "keywords": [
      "NotesPage.getSpeakerNotesShape",
      "get speaker notes shape"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuilder.create",
    "category": "extension",
    "via": "DeckBuilder",
    "signature": "create(config?: DeckSessionConfig): DeckBuildSession",
    "summary": "Initializes a new presentation build session bound to canvas & orthogonal template combination.",
    "keywords": [
      "从零创建PPT",
      "绑定品牌版式模板",
      "DeckBuilder.create",
      "brand",
      "layout",
      "deck",
      "style"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuilder.fromActive",
    "category": "extension",
    "via": "DeckBuilder",
    "signature": "fromActive(config?: DeckSessionConfig): DeckBuildSession",
    "summary": "Attaches a generation session onto the currently active presentation for hybrid editing + generation.",
    "keywords": [
      "存量PPT混排生页",
      "挂载构建会话",
      "DeckBuilder.fromActive"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuilder.validateBrandTokens",
    "category": "extension",
    "via": "SlidesApp.DeckBuilder",
    "signature": "validateBrandTokens(spec: BrandTokenSpec): BrandTokenSpec",
    "summary": "Validates brand color & typography tokens before batch deck synthesis.",
    "keywords": [
      "校验品牌色字体",
      "validateBrandTokens",
      "brand",
      "tokens"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuilder.buildFromPlan",
    "category": "extension",
    "via": "SlidesApp.DeckBuilder",
    "signature": "buildFromPlan(plan: DeckPlanInput): string[]",
    "summary": "Batch builds slides from a declarative blueprint plan (`brandId` + `slides` slots/SVG).",
    "keywords": [
      "批量蓝图生成PPT",
      "buildFromPlan",
      "blueprint"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.getPresentation",
    "category": "extension",
    "via": "DeckBuilder.create(config) / DeckBuilder.fromActive()",
    "signature": "getPresentation(): unknown",
    "summary": "Returns the active `Presentation` handle associated with this build session.",
    "keywords": [
      "获取文稿",
      "Presentation",
      "active",
      "presentation"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.addStructuredSlide",
    "category": "extension",
    "via": "DeckBuilder.create(config) / DeckBuilder.fromActive()",
    "signature": "addStructuredSlide(pageKey: string, slots: Record<string, string | SlotPayload>, options?: SlideBuildOptions): Slide",
    "summary": "Populates a structured layout/deck page prototype by `pageKey` and compiles a native Slide.",
    "keywords": [
      "模板建页",
      "结构化幻灯片",
      "addStructuredSlide",
      "layout",
      "deck",
      "slots"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.addSvgSlide",
    "category": "extension",
    "via": "DeckBuilder.create(config) / DeckBuilder.fromActive()",
    "signature": "addSvgSlide(svgMarkup: string, options?: SlideBuildOptions): Slide",
    "summary": "Compiles a full-slide normalized SVG (`viewBox=\"0 0 1280 720\"` or `960x540`) into a native DrawingML Slide.",
    "keywords": [
      "SVG整页编译",
      "原生形状幻灯片",
      "addSvgSlide",
      "svg_to_pptx"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.insertNativeChart",
    "category": "extension",
    "via": "DeckBuilder.fromActive()",
    "signature": "insertNativeChart(slide: Slide, spec: NativeChartSpec, boxPt: BoxPt): PageElement",
    "summary": "Inserts a native double-clickable editable PowerPoint chart with embedded Excel `.xlsx` workbook.",
    "keywords": [
      "插入原生图表",
      "Excel柱状图折线图饼图",
      "insertNativeChart",
      "chart",
      "workbook"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.insertFormula",
    "category": "extension",
    "via": "DeckBuilder.fromActive()",
    "signature": "insertFormula(slide: Slide, latex: string, boxPt: BoxPt, style?: FormulaStyleOptions): Shape",
    "summary": "Compiles a LaTeX / mhchem expression offline into a native Office Math (OMML) equation shape.",
    "keywords": [
      "插入数学公式",
      "LaTeX",
      "OMML原生公式",
      "insertFormula",
      "math",
      "equation"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.setSlideAnimations",
    "category": "extension",
    "via": "DeckBuilder.fromActive()",
    "signature": "setSlideAnimations(slide: Slide, animations: ObjectAnimationSpec[]): this",
    "summary": "Configures object-level entrance/emphasis/exit animation presets on a slide.",
    "keywords": [
      "设置元素动画",
      "入场动画",
      "setSlideAnimations",
      "animation"
    ]
  },
  {
    "kind": "api",
    "symbol": "DeckBuildSession.setSlideTransition",
    "category": "extension",
    "via": "DeckBuilder.fromActive()",
    "signature": "setSlideTransition(slide: Slide, transition: SlideTransitionSpec): this",
    "summary": "Configures slide transition effect (including `morph`, `fade`, `push`) and duration.",
    "keywords": [
      "设置页面切换",
      "平滑切换转场",
      "setSlideTransition",
      "morph",
      "transition"
    ]
  },
  {
    "kind": "api",
    "symbol": "TemplateRegistry.list",
    "category": "extension",
    "via": "TemplateRegistry",
    "signature": "list(kind?: TemplateAssetKind): TemplateSummary[]",
    "summary": "Lists available built-in and registered template summaries offline.",
    "keywords": [
      "查询模板列表",
      "品牌模板",
      "版式模板",
      "TemplateRegistry.list",
      "brands",
      "layouts",
      "decks",
      "styles"
    ]
  },
  {
    "kind": "api",
    "symbol": "TemplateRegistry.inspectTemplate",
    "category": "extension",
    "via": "TemplateRegistry",
    "signature": "inspectTemplate(kind: TemplateAssetKind, id: string): TemplateContractDetail",
    "summary": "Inspects slot contracts, palette, typography, and page roster of a specific template.",
    "keywords": [
      "查看模板详情",
      "槽位契约",
      "inspectTemplate",
      "slot",
      "capacity",
      "palette"
    ]
  }
];
