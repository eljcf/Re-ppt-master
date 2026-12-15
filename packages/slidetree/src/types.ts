export interface SlideTreeBoundsPt {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface SlideTreeConnectorBinding {
  fromElementId?: string;
  fromSite?: number;
  toElementId?: string;
  toSite?: number;
}

export interface SlideTreeRunStyleSummary {
  start: number;
  end: number;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  colorHex?: string;
  fontFamily?: string;
}

export interface SlideTreeComputedStyle {
  fillHex?: string;
  strokeHex?: string;
  strokeWeightPt?: number;
  fontFamily?: string;
  fontSizePt?: number;
  bold?: boolean;
  italic?: boolean;
  lineSpacing?: number;
  colorHex?: string;
  align?: 'START' | 'LEFT' | 'CENTER' | 'RIGHT' | 'END' | 'JUSTIFIED';
  valign?: 'TOP' | 'MIDDLE' | 'BOTTOM';
  runs?: SlideTreeRunStyleSummary[];
}

export type SlideTreePlaceholderRole =
  | 'TITLE'
  | 'CENTER_TITLE'
  | 'SUBTITLE'
  | 'BODY'
  | 'OBJECT'
  | 'HEADER'
  | 'FOOTER'
  | 'SLIDE_NUMBER'
  | 'DATE_AND_TIME';

export interface SlideTreeShapeNode {
  kind: 'SHAPE';
  id: string;
  bounds: SlideTreeBoundsPt;
  role?: SlideTreePlaceholderRole;
  /** Non-rectangle geometry name (e.g. `ROUND_RECTANGLE`, `ELLIPSE`, `CHEVRON`); omitted for `RECTANGLE`/`TEXT_BOX`. */
  geometryType?: string;
  rotationDeg?: number;
  text?: string;
  isList?: boolean;
  hasLink?: boolean;
  hasFormula?: boolean;
  fillHex?: string;
  fontSizePt?: number;
  style?: SlideTreeComputedStyle;
}

export interface SlideTreeImageNode {
  kind: 'IMAGE';
  id: string;
  bounds: SlideTreeBoundsPt;
  rotationDeg?: number;
  isCropped?: boolean;
  alt?: string;
  hasLink?: boolean;
  style?: Pick<SlideTreeComputedStyle, 'strokeHex' | 'strokeWeightPt'>;
}

export interface SlideTreeLineNode {
  kind: 'LINE';
  id: string;
  bounds: SlideTreeBoundsPt;
  category: 'STRAIGHT' | 'BENT' | 'CURVED';
  connector?: SlideTreeConnectorBinding;
  arrow?: 'start' | 'end' | 'both';
  strokeHex?: string;
  weightPt?: number;
  rotationDeg?: number;
}

export interface SlideTreeTableCellSnapshot {
  r: number;
  c: number;
  rowSpan?: number;
  colSpan?: number;
  mergedInto?: [number, number];
  fillHex?: string;
  colorHex?: string;
  bold?: boolean;
  text: string;
}

export interface SlideTreeTableNode {
  kind: 'TABLE';
  id: string;
  bounds: SlideTreeBoundsPt;
  rows: number;
  columns: number;
  rotationDeg?: number;
  hasMergedCells?: boolean;
  /** Short first-row preview in default tree mode; full multi-row matrix text in `--fields text` */
  textSummary?: string;
  fullTextMatrix?: string;
  colWidthsPt?: number[];
  rowHeightsPt?: number[];
  cells?: SlideTreeTableCellSnapshot[];
}

export interface SlideTreeGroupNode {
  kind: 'GROUP';
  id: string;
  /** Group bounds and all descendants MUST already be resolved to global slide pt coordinates. */
  bounds: SlideTreeBoundsPt;
  rotationDeg?: number;
  children: SlideTreeElementNode[];
}

export interface SlideTreeUnsupportedNode {
  kind: 'UNSUPPORTED';
  id: string;
  nativeType: string;
  bounds: SlideTreeBoundsPt;
  title?: string;
}

export type SlideTreeElementNode =
  | SlideTreeShapeNode
  | SlideTreeImageNode
  | SlideTreeLineNode
  | SlideTreeTableNode
  | SlideTreeGroupNode
  | SlideTreeUnsupportedNode;

export interface SlideTreePageNode {
  pageIndex: number;
  id: string;
  layoutName?: string;
  /** Effective resolved background token: `#FFFFFF`, `gradient(#1E293B->#0F172A)`, or `image` */
  backgroundHex?: string;
  hasNotes?: boolean;
  notesText?: string;
  isHidden?: boolean;
  elements: SlideTreeElementNode[];
}

export interface SlideTreeThemeSnapshot {
  name: string;
  colors: Record<string, string>;
  majorFont?: string;
  majorEaFont?: string;
  minorFont?: string;
  minorEaFont?: string;
  layouts?: string[];
}

export interface SlideTreePresentationNode {
  slideCount: number;
  widthPt: number;
  heightPt: number;
  theme?: SlideTreeThemeSnapshot;
  pages: SlideTreePageNode[];
}

export type SlideTreeFieldName =
  | 'text'
  | 'style'
  | 'geo'
  | 'table'
  | 'notes'
  | 'theme'
  | 'bounds'
  | 'type'
  | 'role'
  | 'fill'
  | 'fontSize'
  | 'alt';

export interface FormatSlideTreeOptions {
  pageIndices?: number[];
  /** Raw page range filter string such as `"0,2,4-6"` */
  pagesSpec?: string;
  elementIds?: string[];
  fields?: SlideTreeFieldName[];
  json?: boolean;
}

export interface PageElementNodeJson {
  id: string;
  kind: 'SHAPE' | 'IMAGE' | 'TABLE' | 'LINE' | 'GROUP' | 'UNSUPPORTED';
  unsupportedType?:
    | 'CHART'
    | 'SMARTART'
    | 'VIDEO'
    | 'AUDIO'
    | 'OLE_OBJECT'
    | 'MODEL_3D'
    | 'INK'
    | string;
  placeholderRole?: string;
  geometryType?: string;
  boxPt: { x: number; y: number; w: number; h: number };
  rotationDeg?: number;
  flags?: Array<'list' | 'link' | 'merged' | 'crop' | 'formula' | 'locked'>;
  text?: string;
  alt?: string;
  title?: string;
  connector?: {
    category: 'STRAIGHT' | 'BENT' | 'CURVED';
    start?: { elementId: string; siteIndex: number };
    end?: { elementId: string; siteIndex: number };
    arrow?: 'start' | 'end' | 'both';
  };
  tableMeta?: {
    rows: number;
    cols: number;
    merged: boolean;
    colWidthsPt?: number[];
    rowHeightsPt?: number[];
    cells?: Array<{
      r: number;
      c: number;
      rowSpan: number;
      colSpan: number;
      mergedInto?: [number, number];
      text: string;
    }>;
  };
  style?: Record<string, unknown>;
  children?: PageElementNodeJson[];
}

export interface SlideNodeJson {
  index: number;
  id: string;
  layoutName?: string;
  background: string;
  hidden: boolean;
  hasNotes: boolean;
  notesText?: string;
  elements: PageElementNodeJson[];
}

export interface SlideTreeJson {
  version: '1.0';
  presentation: {
    slideCount: number;
    widthPt: number;
    heightPt: number;
    themeName?: string;
    themeColors?: Record<string, string>;
  };
  slides: SlideNodeJson[];
  /** Backward-compatible top-level mirrors */
  slideCount: number;
  widthPt: number;
  heightPt: number;
  pages: SlideTreePageNode[];
}
