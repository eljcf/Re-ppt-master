export {
  DeletedHandleError,
  ScriptApiError,
  ScriptValidationError,
  UnsupportedScriptMethodError,
} from './errors.js';

export {
  assertFinitePt,
  assertNonEmptyString,
  assertNonNegativePt,
  assertPositiveInt,
  assertPositivePt,
  assertRangeBounds,
  normalizeHexColor,
} from './validation.js';

export {
  ContentAlignment,
  type ContentAlignmentName,
  type BoundsPt,
  type DeckBlueprintMutationPayload,
  type ElementInitState,
  type HostMutationPort,
  type ImageInitState,
  LineCategory,
  type LineCategoryName,
  type LineInitState,
  ListPreset,
  type ListPresetName,
  PageElementType,
  type PageElementKind,
  type PlaceholderRole,
  type PresentationInitState,
  type ScriptMutation,
  ShapeType,
  type ShapeTypeName,
  type ShapeInitState,
  type SlideInitState,
  type TableInitState,
  type TextStylePatch,
  type UnsupportedElementInitState,
} from './port.js';

export {
  type BrandTokenSpec,
  DeckBuilderNamespace,
  type DeckPlanInput,
  type DeckSlideDraft,
  type SvgFragmentSpec,
  validateSvgFragmentBounds,
  validateSvgMarkup,
} from './extensions.js';

export {
  createSlidesApp,
  Image,
  Line,
  PageElement,
  Presentation,
  Shape,
  Slide,
  type SlidesAppInstance,
  Table,
  TableCell,
  TextRange,
  TextStyle,
  UnsupportedPageElement,
} from './models.js';
