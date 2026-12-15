export const ShapeType = {
  RECTANGLE: 'RECTANGLE',
  ROUND_RECTANGLE: 'ROUND_RECTANGLE',
  ELLIPSE: 'ELLIPSE',
  TEXT_BOX: 'TEXT_BOX',
  RIGHT_ARROW: 'RIGHT_ARROW',
  LEFT_ARROW: 'LEFT_ARROW',
  UP_ARROW: 'UP_ARROW',
  DOWN_ARROW: 'DOWN_ARROW',
  CHEVRON: 'CHEVRON',
  DIAMOND: 'DIAMOND',
  TRIANGLE: 'TRIANGLE',
  HEXAGON: 'HEXAGON',
  PENTAGON: 'PENTAGON',
  STAR_5: 'STAR_5',
  PARALLELOGRAM: 'PARALLELOGRAM',
  TRAPEZOID: 'TRAPEZOID',
  CLOUD: 'CLOUD',
  CALLOUT_RECTANGLE: 'CALLOUT_RECTANGLE',
  CUSTOM_PATH: 'CUSTOM_PATH',
} as const;
export type ShapeTypeName = (typeof ShapeType)[keyof typeof ShapeType];

export const LineCategory = {
  STRAIGHT: 'STRAIGHT',
  BENT: 'BENT',
  CURVED: 'CURVED',
} as const;
export type LineCategoryName = (typeof LineCategory)[keyof typeof LineCategory];

export const ContentAlignment = {
  TOP: 'TOP',
  MIDDLE: 'MIDDLE',
  BOTTOM: 'BOTTOM',
} as const;
export type ContentAlignmentName = (typeof ContentAlignment)[keyof typeof ContentAlignment];

export const ParagraphAlignment = {
  START: 'START',
  LEFT: 'LEFT',
  CENTER: 'CENTER',
  RIGHT: 'RIGHT',
  END: 'END',
  JUSTIFIED: 'JUSTIFIED',
} as const;
export type ParagraphAlignmentName =
  (typeof ParagraphAlignment)[keyof typeof ParagraphAlignment];

export const ListPreset = {
  DISC_CIRCLE_SQUARE: 'DISC_CIRCLE_SQUARE',
  DIGIT_ALPHA_ROMAN: 'DIGIT_ALPHA_ROMAN',
  ARROW_DIAMOND_DISC: 'ARROW_DIAMOND_DISC',
  CHECKBOX: 'CHECKBOX',
  DIAMONDX_ARROW_HOLLOWSQUARE: 'DIAMONDX_ARROW_HOLLOWSQUARE',
} as const;
export type ListPresetName = (typeof ListPreset)[keyof typeof ListPreset];

export const PredefinedLayout = {
  BLANK: 'BLANK',
  TITLE: 'TITLE',
  TITLE_AND_BODY: 'TITLE_AND_BODY',
  SECTION_HEADER: 'SECTION_HEADER',
  TITLE_AND_TWO_COLUMNS: 'TITLE_AND_TWO_COLUMNS',
  TITLE_ONLY: 'TITLE_ONLY',
  ONE_COLUMN_TEXT: 'ONE_COLUMN_TEXT',
  MAIN_POINT: 'MAIN_POINT',
  BIG_NUMBER: 'BIG_NUMBER',
} as const;
export type PredefinedLayoutName = (typeof PredefinedLayout)[keyof typeof PredefinedLayout];

export const PlaceholderType = {
  NONE: 'NONE',
  TITLE: 'TITLE',
  CENTER_TITLE: 'CENTER_TITLE',
  SUBTITLE: 'SUBTITLE',
  BODY: 'BODY',
  OBJECT: 'OBJECT',
  HEADER: 'HEADER',
  FOOTER: 'FOOTER',
  SLIDE_NUMBER: 'SLIDE_NUMBER',
  DATE_AND_TIME: 'DATE_AND_TIME',
} as const;
export type PlaceholderTypeName = (typeof PlaceholderType)[keyof typeof PlaceholderType];
export type PlaceholderRole = Exclude<PlaceholderTypeName, 'NONE'>;

export const ThemeColorType = {
  DARK1: 'DARK1',
  LIGHT1: 'LIGHT1',
  DARK2: 'DARK2',
  LIGHT2: 'LIGHT2',
  ACCENT1: 'ACCENT1',
  ACCENT2: 'ACCENT2',
  ACCENT3: 'ACCENT3',
  ACCENT4: 'ACCENT4',
  ACCENT5: 'ACCENT5',
  ACCENT6: 'ACCENT6',
  HYPERLINK: 'HYPERLINK',
  FOLLOWED_HYPERLINK: 'FOLLOWED_HYPERLINK',
} as const;
export type ThemeColorTypeName = (typeof ThemeColorType)[keyof typeof ThemeColorType];

export const DashStyle = {
  SOLID: 'SOLID',
  DOT: 'DOT',
  DASH: 'DASH',
  DASH_DOT: 'DASH_DOT',
  LONG_DASH: 'LONG_DASH',
  LONG_DASH_DOT: 'LONG_DASH_DOT',
} as const;
export type DashStyleName = (typeof DashStyle)[keyof typeof DashStyle];

export const ArrowStyle = {
  NONE: 'NONE',
  STEALTH_ARROW: 'STEALTH_ARROW',
  FILL_ARROW: 'FILL_ARROW',
  OPEN_ARROW: 'OPEN_ARROW',
  FILL_CIRCLE: 'FILL_CIRCLE',
  FILL_DIAMOND: 'FILL_DIAMOND',
  FILL_SQUARE: 'FILL_SQUARE',
} as const;
export type ArrowStyleName = (typeof ArrowStyle)[keyof typeof ArrowStyle];

export const PageElementType = {
  SHAPE: 'SHAPE',
  IMAGE: 'IMAGE',
  LINE: 'LINE',
  TABLE: 'TABLE',
  GROUP: 'GROUP',
  UNSUPPORTED: 'UNSUPPORTED',
} as const;
export type PageElementKind = (typeof PageElementType)[keyof typeof PageElementType];

export interface BoundsPt {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface BoxPt {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface TextRunStyleInit {
  start: number;
  end: number;
  fontSizePt?: number;
  foregroundHex?: string;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
}

export interface ShapeInitState extends BoundsPt {
  kind: 'SHAPE';
  id: string;
  shapeType: ShapeTypeName;
  text: string;
  fillHex?: string;
  fillAlpha?: number;
  strokeHex?: string;
  strokeWeightPt?: number;
  strokeDash?: DashStyleName;
  rotationDeg?: number;
  title?: string;
  description?: string;
  contentAlignment?: ContentAlignmentName;
  paragraphAlignment?: ParagraphAlignmentName;
  lineSpacing?: number;
  fontFamily?: string;
  fontSizePt?: number;
  textColorHex?: string;
  bold?: boolean;
  italic?: boolean;
  runs?: TextRunStyleInit[];
  placeholderRole?: PlaceholderRole;
  isList?: boolean;
  hasLink?: boolean;
  hasFormula?: boolean;
}

export interface ImageCropFraction {
  left: number;
  top: number;
  right: number;
  bottom: number;
}

export interface ImageInitState extends BoundsPt {
  kind: 'IMAGE';
  id: string;
  sourceUri: string;
  altTitle?: string;
  description?: string;
  rotationDeg?: number;
  isCropped?: boolean;
  cropRect?: ImageCropFraction;
  strokeHex?: string;
  strokeWeightPt?: number;
  strokeDash?: DashStyleName;
  hasLink?: boolean;
}

export interface LineEndpointBinding {
  elementId: string;
  siteIndex: number;
}

export interface LineInitState {
  kind: 'LINE';
  id: string;
  lineCategory: LineCategoryName;
  startX: number;
  startY: number;
  endX: number;
  endY: number;
  strokeHex?: string;
  weightPt?: number;
  dashStyle?: DashStyleName;
  startArrow?: ArrowStyleName;
  endArrow?: ArrowStyleName;
  startConnection?: LineEndpointBinding;
  endConnection?: LineEndpointBinding;
  rotationDeg?: number;
  title?: string;
  description?: string;
}

export interface TableCellMeta {
  rowSpan?: number;
  colSpan?: number;
  /** Present when this cell is a merged slave covered by `[headRow, headCol]`. */
  mergedInto?: [number, number];
  fillHex?: string;
  textColorHex?: string;
  bold?: boolean;
  fontSizePt?: number;
  align?: ParagraphAlignmentName;
}

export interface TableInitState extends BoundsPt {
  kind: 'TABLE';
  id: string;
  rows: number;
  columns: number;
  cells: string[][];
  hasMergedCells?: boolean;
  cellMeta?: TableCellMeta[][];
  columnWidthsPt?: number[];
  rowHeightsPt?: number[];
  rotationDeg?: number;
  title?: string;
  description?: string;
}

export interface GroupInitState extends BoundsPt {
  kind: 'GROUP';
  id: string;
  rotationDeg?: number;
  title?: string;
  description?: string;
  /** Descendants inside a Group carry global slide `pt` coordinates. */
  children: ElementInitState[];
}

export interface UnsupportedElementInitState extends BoundsPt {
  kind: 'UNSUPPORTED';
  id: string;
  nativeType: string;
  rotationDeg?: number;
  title?: string;
  description?: string;
}

export type ElementInitState =
  | ShapeInitState
  | ImageInitState
  | LineInitState
  | TableInitState
  | GroupInitState
  | UnsupportedElementInitState;

export interface SlideInitState {
  id: string;
  layoutName?: string;
  backgroundHex?: string;
  /** Rich effective background token such as `#FFFFFF`, `gradient(#1E293B->#0F172A)`, or `image` */
  backgroundToken?: string;
  hasNotes?: boolean;
  notesText?: string;
  isHidden?: boolean;
  elements: ElementInitState[];
}

export interface PresentationThemeMeta {
  name: string;
  colors: Record<string, string>;
  majorFont?: string;
  majorEaFont?: string;
  minorFont?: string;
  minorEaFont?: string;
  layouts?: string[];
}

export interface PresentationInitState {
  id: string;
  widthPt: number;
  heightPt: number;
  theme?: PresentationThemeMeta;
  slides: SlideInitState[];
}

export interface TextStylePatch {
  fontSizePt?: number;
  foregroundHex?: string;
  themeColor?: ThemeColorTypeName;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
}

export interface ParagraphStylePatch {
  alignment?: ParagraphAlignmentName;
  lineSpacing?: number;
  spaceAbovePt?: number;
  spaceBelowPt?: number;
}

export type TemplateAssetKind = 'brand' | 'layout' | 'deck' | 'style' | 'chart' | 'table' | 'icon';

export interface TemplateSummary {
  readonly kind: TemplateAssetKind;
  readonly id: string;
  readonly name: string;
  readonly summary?: string;
  readonly tags?: readonly string[];
}

export interface TemplateSlotContract {
  readonly key: string;
  readonly role: string;
  readonly maxChars?: number;
  readonly required?: boolean;
  readonly description?: string;
}

export interface TemplatePagePrototype {
  readonly pageKey: string;
  readonly title: string;
  readonly slots: readonly TemplateSlotContract[];
}

export interface TemplateContractDetail {
  readonly kind: TemplateAssetKind;
  readonly id: string;
  readonly name: string;
  readonly canvas?: { widthPt: number; heightPt: number };
  readonly palette?: Record<string, string>;
  readonly fonts?: { heading?: string; body?: string; mono?: string };
  readonly pages?: readonly TemplatePagePrototype[];
  readonly metadata?: Record<string, unknown>;
}

export interface SlotPayload {
  readonly text?: string;
  readonly items?: readonly string[];
  readonly value?: string | number;
  readonly label?: string;
  readonly subtext?: string;
  readonly rows?: readonly (readonly string[])[];
}

export interface SlideBuildOptions {
  readonly notes?: string;
  readonly skipped?: boolean;
  readonly backgroundHex?: string;
}

export interface NativeChartSeriesSpec {
  readonly name: string;
  readonly values: readonly number[];
  readonly colorHex?: string;
}

export interface NativeChartSpec {
  readonly chartType:
    | 'COLUMN_CLUSTERED'
    | 'COLUMN_STACKED'
    | 'BAR_CLUSTERED'
    | 'BAR_STACKED'
    | 'LINE'
    | 'LINE_MARKERS'
    | 'AREA'
    | 'PIE'
    | 'DOUGHNUT'
    | 'SCATTER'
    | 'RADAR'
    | 'WATERFALL'
    | 'FUNNEL'
    | 'TREEMAP';
  readonly title?: string;
  readonly categories: readonly string[];
  readonly series: readonly NativeChartSeriesSpec[];
  readonly showLegend?: boolean;
  readonly showDataLabels?: boolean;
}

export interface FormulaStyleOptions {
  readonly fontSizePt?: number;
  readonly colorHex?: string;
  readonly align?: ParagraphAlignmentName;
}

export interface ObjectAnimationSpec {
  readonly elementId: string;
  readonly preset: string;
  readonly trigger?: 'on-click' | 'with-previous' | 'after-previous';
  readonly durationSec?: number;
  readonly delaySec?: number;
}

export interface SlideTransitionSpec {
  readonly effect: string;
  readonly durationSec?: number;
  readonly advanceAfterSec?: number;
}

export interface SvgFragmentCompileOptions {
  readonly preserveEditableCharts?: boolean;
  readonly preserveOmmlFormulas?: boolean;
  readonly preserveAnimations?: boolean;
}

export type CanvasPresetName =
  | 'ppt169'
  | 'ppt43'
  | 'a4_landscape'
  | 'a4_portrait'
  | 'xiaohongshu';

export interface DeckSessionConfig {
  readonly canvas?: CanvasPresetName | { widthPt: number; heightPt: number };
  readonly brand?: string;
  readonly style?: string;
  readonly layout?: string;
  readonly deck?: string;
}

export interface DeckBlueprintMutationPayload {
  brandId?: string;
  deckTemplateId?: string;
  styleId?: string;
  layoutTemplateId?: string;
  slides: Array<{
    slideId: string;
    layoutId: string;
    slots: Record<string, string>;
    svgFragment?: string;
  }>;
}

export type ScriptMutation =
  | {
      type: 'replace_all_text';
      findText: string;
      replaceText: string;
      matchCase?: boolean;
      occurrences: number;
    }
  | {
      type: 'replace_slide_text';
      slideId: string;
      findText: string;
      replaceText: string;
      matchCase: boolean;
      occurrences: number;
    }
  | { type: 'insert_slide'; slideId: string; index: number; layout?: PredefinedLayoutName }
  | { type: 'duplicate_slide'; sourceSlideId: string; newSlideId: string; index: number }
  | { type: 'move_slide'; slideId: string; targetIndex: number }
  | { type: 'remove_slide'; slideId: string }
  | { type: 'set_slide_skipped'; slideId: string; skipped: boolean }
  | { type: 'set_slide_notes'; slideId: string; notesText: string }
  | { type: 'set_slide_background'; slideId: string; colorHex: string; alpha?: number }
  | {
      type: 'insert_shape';
      slideId: string;
      elementId: string;
      shapeType: ShapeTypeName;
      bounds: BoundsPt;
      initialText?: string;
    }
  | {
      type: 'insert_image';
      slideId: string;
      elementId: string;
      sourceUri: string;
      bounds: BoundsPt;
    }
  | {
      type: 'insert_line';
      slideId: string;
      elementId: string;
      lineCategory: LineCategoryName;
      startX: number;
      startY: number;
      endX: number;
      endY: number;
    }
  | {
      type: 'insert_table';
      slideId: string;
      elementId: string;
      rows: number;
      columns: number;
      bounds: BoundsPt;
    }
  | {
      type: 'insert_svg_fragment';
      slideId: string;
      fragmentId: string;
      svgMarkup: string;
      bounds: BoundsPt;
      options?: SvgFragmentCompileOptions;
    }
  | { type: 'update_bounds'; slideId: string; elementId: string; bounds: BoundsPt }
  | {
      type: 'update_element_meta';
      slideId: string;
      elementId: string;
      rotationDeg?: number;
      title?: string;
      description?: string;
    }
  | {
      type: 'reorder_element';
      slideId: string;
      elementId: string;
      action: 'FRONT' | 'FORWARD' | 'BACKWARD' | 'BACK';
    }
  | {
      type: 'duplicate_element';
      slideId: string;
      sourceElementId: string;
      newElementId: string;
    }
  | { type: 'remove_element'; slideId: string; elementId: string }
  | {
      type: 'set_text';
      slideId: string;
      elementId: string;
      text: string;
      cell?: { row: number; col: number };
    }
  | {
      type: 'set_text_style';
      slideId: string;
      elementId: string;
      startOffset: number;
      endOffset: number;
      style: TextStylePatch;
      cell?: { row: number; col: number };
    }
  | {
      type: 'set_paragraph_style';
      slideId: string;
      elementId: string;
      startOffset: number;
      endOffset: number;
      style: ParagraphStylePatch;
      cell?: { row: number; col: number };
    }
  | {
      type: 'apply_list_preset';
      slideId: string;
      elementId: string;
      preset: ListPresetName;
      startOffset: number;
      endOffset: number;
    }
  | {
      type: 'remove_list';
      slideId: string;
      elementId: string;
      startOffset: number;
      endOffset: number;
    }
  | {
      type: 'set_shape_fill';
      slideId: string;
      elementId: string;
      colorHex: string | null;
      alpha?: number;
    }
  | {
      type: 'set_shape_border';
      slideId: string;
      elementId: string;
      strokeHex?: string | null;
      weightPt?: number;
      dashStyle?: DashStyleName;
    }
  | {
      type: 'set_content_alignment';
      slideId: string;
      elementId: string;
      alignment: ContentAlignmentName;
    }
  | {
      type: 'update_line_endpoints';
      slideId: string;
      elementId: string;
      startX: number;
      startY: number;
      endX: number;
      endY: number;
    }
  | {
      type: 'set_line_connection';
      slideId: string;
      elementId: string;
      endpoint: 'start' | 'end';
      targetElementId: string;
      siteIndex: number;
    }
  | {
      type: 'set_line_style';
      slideId: string;
      elementId: string;
      strokeHex?: string;
      weightPt?: number;
      dashStyle?: DashStyleName;
      startArrow?: ArrowStyleName;
      endArrow?: ArrowStyleName;
    }
  | {
      type: 'replace_image';
      slideId: string;
      elementId: string;
      sourceUri: string;
      cropToFit: boolean;
    }
  | { type: 'set_image_alt_title'; slideId: string; elementId: string; altTitle: string }
  | { type: 'table_insert_row'; slideId: string; elementId: string; rowIndex: number }
  | { type: 'table_remove_row'; slideId: string; elementId: string; rowIndex: number }
  | { type: 'table_insert_column'; slideId: string; elementId: string; colIndex: number }
  | { type: 'table_remove_column'; slideId: string; elementId: string; colIndex: number }
  | {
      type: 'table_merge_cells';
      slideId: string;
      elementId: string;
      startRow: number;
      startCol: number;
      rowSpan: number;
      colSpan: number;
    }
  | {
      type: 'set_table_cell_fill';
      slideId: string;
      elementId: string;
      row: number;
      col: number;
      colorHex: string;
    }
  | {
      type: 'configure_deck_session';
      config: DeckSessionConfig;
      widthPt: number;
      heightPt: number;
    }
  | {
      type: 'add_structured_slide';
      slideId: string;
      pageKey: string;
      slots: Record<string, string | SlotPayload>;
      config: DeckSessionConfig;
      options?: SlideBuildOptions;
    }
  | {
      type: 'add_svg_slide';
      slideId: string;
      svgMarkup: string;
      config: DeckSessionConfig;
      options?: SlideBuildOptions;
    }
  | {
      type: 'insert_native_chart';
      slideId: string;
      elementId: string;
      spec: NativeChartSpec;
      bounds: BoundsPt;
    }
  | {
      type: 'insert_formula';
      slideId: string;
      elementId: string;
      latex: string;
      bounds: BoundsPt;
      style?: FormulaStyleOptions;
    }
  | {
      type: 'set_slide_animations';
      slideId: string;
      animations: ObjectAnimationSpec[];
    }
  | {
      type: 'set_slide_transition';
      slideId: string;
      transition: SlideTransitionSpec;
    }
  | { type: 'apply_deck_blueprint'; payload: DeckBlueprintMutationPayload };

/**
 * Engine-agnostic host port bridging Layer 2 (Slide Script API) to Layer 3/4.
 * Pre-validation happens in Layer 2 BEFORE `commitMutation` is ever called.
 */
export interface HostMutationPort {
  getInitialState(): PresentationInitState;
  allocateId(prefix: 's' | 'e' | 'f'): string;
  commitMutation(mutation: ScriptMutation): void;
  /** Optional synchronous template catalog lookup delegated to Layer 3/4 host */
  listTemplates?(kind?: TemplateAssetKind): TemplateSummary[];
  /** Optional synchronous template contract detail lookup delegated to Layer 3/4 host */
  inspectTemplate?(kind: TemplateAssetKind, id: string): TemplateContractDetail;
}
