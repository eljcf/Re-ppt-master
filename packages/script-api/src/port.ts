export const ShapeType = {
  RECTANGLE: 'RECTANGLE',
  ROUND_RECTANGLE: 'ROUND_RECTANGLE',
  ELLIPSE: 'ELLIPSE',
  TEXT_BOX: 'TEXT_BOX',
  RIGHT_ARROW: 'RIGHT_ARROW',
  CHEVRON: 'CHEVRON',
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

export const ListPreset = {
  DISC_CIRCLE_SQUARE: 'DISC_CIRCLE_SQUARE',
  DIGIT_ALPHA_ROMAN: 'DIGIT_ALPHA_ROMAN',
  ARROW_DIAMOND_DISC: 'ARROW_DIAMOND_DISC',
} as const;
export type ListPresetName = (typeof ListPreset)[keyof typeof ListPreset];

export const PageElementType = {
  SHAPE: 'SHAPE',
  IMAGE: 'IMAGE',
  LINE: 'LINE',
  TABLE: 'TABLE',
  UNSUPPORTED: 'UNSUPPORTED',
} as const;
export type PageElementKind = (typeof PageElementType)[keyof typeof PageElementType];

export type PlaceholderRole = 'TITLE' | 'SUBTITLE' | 'BODY' | 'FOOTER';

export interface BoundsPt {
  left: number;
  top: number;
  width: number;
  height: number;
}

export interface ShapeInitState extends BoundsPt {
  kind: 'SHAPE';
  id: string;
  shapeType: ShapeTypeName;
  text: string;
  fillHex?: string;
  contentAlignment?: ContentAlignmentName;
  placeholderRole?: PlaceholderRole;
  isList?: boolean;
}

export interface ImageInitState extends BoundsPt {
  kind: 'IMAGE';
  id: string;
  sourceUri: string;
  altTitle?: string;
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
}

export interface TableInitState extends BoundsPt {
  kind: 'TABLE';
  id: string;
  rows: number;
  columns: number;
  cells: string[][];
  hasMergedCells?: boolean;
}

export interface UnsupportedElementInitState extends BoundsPt {
  kind: 'UNSUPPORTED';
  id: string;
  nativeType: string;
}

export type ElementInitState =
  | ShapeInitState
  | ImageInitState
  | LineInitState
  | TableInitState
  | UnsupportedElementInitState;

export interface SlideInitState {
  id: string;
  backgroundHex?: string;
  hasNotes?: boolean;
  isHidden?: boolean;
  elements: ElementInitState[];
}

export interface PresentationInitState {
  id: string;
  widthPt: number;
  heightPt: number;
  slides: SlideInitState[];
}

export interface TextStylePatch {
  fontSizePt?: number;
  foregroundHex?: string;
  fontFamily?: string;
  bold?: boolean;
  italic?: boolean;
}

export interface DeckBlueprintMutationPayload {
  brandId?: string;
  deckTemplateId?: string;
  slides: Array<{
    slideId: string;
    layoutId: string;
    slots: Record<string, string>;
    svgFragment?: string;
  }>;
}

export type ScriptMutation =
  | { type: 'replace_all_text'; findText: string; replaceText: string; occurrences: number }
  | { type: 'insert_slide'; slideId: string; index: number }
  | { type: 'duplicate_slide'; sourceSlideId: string; newSlideId: string; index: number }
  | { type: 'remove_slide'; slideId: string }
  | { type: 'set_slide_background'; slideId: string; colorHex: string }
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
    }
  | { type: 'update_bounds'; slideId: string; elementId: string; bounds: BoundsPt }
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
      type: 'apply_list_preset';
      slideId: string;
      elementId: string;
      preset: ListPresetName;
      startOffset: number;
      endOffset: number;
    }
  | { type: 'set_shape_fill'; slideId: string; elementId: string; colorHex: string }
  | {
      type: 'set_content_alignment';
      slideId: string;
      elementId: string;
      alignment: ContentAlignmentName;
    }
  | { type: 'set_line_style'; slideId: string; elementId: string; strokeHex?: string; weightPt?: number }
  | {
      type: 'replace_image';
      slideId: string;
      elementId: string;
      sourceUri: string;
      cropToFit: boolean;
    }
  | { type: 'set_image_alt_title'; slideId: string; elementId: string; altTitle: string }
  | { type: 'apply_deck_blueprint'; payload: DeckBlueprintMutationPayload };

/**
 * Engine-agnostic host port bridging Layer 2 (Slide Script API) to Layer 3/4.
 * Pre-validation happens in Layer 2 BEFORE `commitMutation` is ever called.
 */
export interface HostMutationPort {
  getInitialState(): PresentationInitState;
  allocateId(prefix: 's' | 'e' | 'f'): string;
  commitMutation(mutation: ScriptMutation): void;
}
