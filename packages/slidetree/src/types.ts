export interface SlideTreeBoundsPt {
  x: number;
  y: number;
  w: number;
  h: number;
}

export interface SlideTreeConnectorBinding {
  fromElementId: string;
  fromSite: number;
  toElementId: string;
  toSite: number;
}

export interface SlideTreeShapeNode {
  kind: 'SHAPE';
  id: string;
  bounds: SlideTreeBoundsPt;
  role?: 'TITLE' | 'SUBTITLE' | 'BODY' | 'FOOTER';
  text?: string;
  isList?: boolean;
  hasLink?: boolean;
  fillHex?: string;
  fontSizePt?: number;
}

export interface SlideTreeImageNode {
  kind: 'IMAGE';
  id: string;
  bounds: SlideTreeBoundsPt;
  alt?: string;
  hasLink?: boolean;
}

export interface SlideTreeLineNode {
  kind: 'LINE';
  id: string;
  bounds: SlideTreeBoundsPt;
  category: 'STRAIGHT' | 'BENT' | 'CURVED';
  connector?: SlideTreeConnectorBinding;
  strokeHex?: string;
}

export interface SlideTreeTableNode {
  kind: 'TABLE';
  id: string;
  bounds: SlideTreeBoundsPt;
  rows: number;
  columns: number;
  hasMergedCells?: boolean;
  textSummary?: string;
}

export interface SlideTreeGroupNode {
  kind: 'GROUP';
  id: string;
  /** Group bounds and all descendants MUST already be resolved to global slide pt coordinates. */
  bounds: SlideTreeBoundsPt;
  children: SlideTreeElementNode[];
}

export interface SlideTreeUnsupportedNode {
  kind: 'UNSUPPORTED';
  id: string;
  nativeType: string;
  bounds: SlideTreeBoundsPt;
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
  backgroundHex?: string;
  hasNotes?: boolean;
  isHidden?: boolean;
  elements: SlideTreeElementNode[];
}

export interface SlideTreePresentationNode {
  slideCount: number;
  widthPt: number;
  heightPt: number;
  pages: SlideTreePageNode[];
}

export type SlideTreeFieldName =
  | 'text'
  | 'bounds'
  | 'type'
  | 'role'
  | 'fill'
  | 'fontSize'
  | 'alt';

export interface FormatSlideTreeOptions {
  pageIndices?: number[];
  elementIds?: string[];
  fields?: SlideTreeFieldName[];
  json?: boolean;
}
