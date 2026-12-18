export {
  boundsEmuToPt,
  boundsPtToEmu,
  EMU_PER_PT,
  emuToPt,
  type OoxmlBoundsEmu,
  ptToEmu,
} from './units.js';

export {
  buildBlankSlideXml,
  buildDefaultNotesMasterXml,
  buildNotesSlideXml,
  createBlankPptxBytes,
  type CreateBlankPptxOptions,
  ensureNotesMasterPart,
  TRANSPARENT_1X1_PNG_BYTES,
} from './blank-pptx.js';

export {
  buildChartWorkbookXlsxBytes,
  buildWorksheetXlsxBytes,
  type ChartWorksheetInput,
  type ChartWorksheetSeriesData,
  columnIndexToExcelLetter,
  readWorksheetFromXlsxBytes,
  type WorksheetCellValue,
} from './xlsx-writer.js';

export {
  applySlideTransitionsToPackage,
  type ChartSeriesUpdateInput,
  type ExtractedMediaAsset,
  extractMediaFromPackage,
  type SlideTransitionFallbackParams,
  type SlideTransitionFallbackResult,
  type UpdateChartDataFallbackParams,
  type UpdateChartDataFallbackResult,
  updateNativeChartDataInPackage,
  type UpdateSmartArtTextFallbackParams,
  type UpdateSmartArtTextFallbackResult,
  updateSmartArtTextInPackage,
} from './fallback-ops.js';

export {
  makeRelativeOpcTarget,
  normalizePartUri,
  OpcPackage,
  OpcRelationshipManager,
  type OpcResolvedRelationship,
  ownerPartUriForRels,
  relsPartUriFor,
  resolveOpcTargetUri,
} from './opc-package.js';

export {
  type GroupAffineTransform,
  IDENTITY_AFFINE_TRANSFORM,
  parsePptxToSnapshot,
} from './snapshot-parser.js';

export {
  type OoxmlBytesIntegrityReport,
  verifyPptxBytesIntegrity,
} from './integrity.js';

export {
  computeCenterCropSrcRect,
  detectImageFormatFromBytes,
  type ImageDimensions,
  type OoxmlSrcRect,
  sniffImageDimensions,
} from './image-utils.js';

export {
  type GraftCompiledShapesOptions,
  type GraftCompiledSlidesOptions,
  graftCompiledShapesIntoSlideWithMutator,
  graftCompiledSlidesWithMutator,
} from './pptx-graft.js';

export {
  OoxmlDocumentAdapter,
  type OoxmlDocumentAdapterPort,
  type OoxmlIntegrityReport,
  type OoxmlMutationRecord,
  type OoxmlPackageSnapshot,
  type OoxmlRelationshipEntry,
  type OoxmlReplicaOptions,
  type OoxmlResourceResolver,
  OoxmlWorkspaceReplica,
  projectToSlideTree,
} from './adapter.js';
