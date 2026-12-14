export {
  type ApiSymbolDocEntry,
  BUILTIN_API_ENTRIES,
  BUILTIN_FALLBACK_ROUTES,
  BUILTIN_MISGUESS_ENTRIES,
  type DocCatalogEntry,
  type FallbackRouteDocEntry,
  type MisguessDocEntry,
} from './catalog.js';

export {
  type DocIndexPort,
  type DocSearchOptions,
  type DocSearchResultItem,
  formatDocEntryCompact,
  formatDocSearchResults,
  OfflineDocIndex,
} from './search.js';
