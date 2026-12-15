export {
  type ApiDocCategory,
  type ApiSymbolDocEntry,
  BUILTIN_API_ENTRIES,
  BUILTIN_ENUM_ENTRIES,
  BUILTIN_FALLBACK_ROUTES,
  BUILTIN_MISGUESS_ENTRIES,
  type DocCatalogEntry,
  type EnumCatalogEntry,
  type FallbackRouteDocEntry,
  type MisguessDocEntry,
} from './catalog.js';

export {
  GENERATED_API_ENTRIES,
  GENERATED_ENUM_ENTRIES,
} from './generated-catalog.js';

export { MISGUESS_CATALOG_ENTRIES } from './misguess-catalog.js';
export { FALLBACK_CATALOG_ENTRIES } from './fallback-catalog.js';

export {
  type CatalogFreshnessResult,
  extractApiCatalogFromScriptApiSource,
  type ExtractedScriptApiCatalog,
  renderGeneratedCatalogModule,
  verifyCatalogFreshness,
} from './ast-extractor.js';

export {
  type DocIndexPort,
  type DocSearchHit,
  type DocSearchOptions,
  type DocSearchResultItem,
  extractCharTrigrams,
  formatDocEntryCompact,
  formatDocSearchResults,
  OfflineDocIndex,
  stemEnglishToken,
  tokenizeBilingual,
  trigramCosineSimilarity,
} from './search.js';
