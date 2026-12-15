import { FALLBACK_CATALOG_ENTRIES } from './fallback-catalog.js';
import {
  GENERATED_API_ENTRIES,
  GENERATED_ENUM_ENTRIES,
} from './generated-catalog.js';
import { MISGUESS_CATALOG_ENTRIES } from './misguess-catalog.js';
import type {
  ApiSymbolDocEntry,
  EnumCatalogEntry,
  FallbackRouteDocEntry,
  MisguessDocEntry,
} from './types.js';

export type {
  ApiDocCategory,
  ApiSymbolDocEntry,
  DocCatalogEntry,
  EnumCatalogEntry,
  FallbackRouteDocEntry,
  MisguessDocEntry,
} from './types.js';

export const BUILTIN_ENUM_ENTRIES: readonly EnumCatalogEntry[] = GENERATED_ENUM_ENTRIES;
export const BUILTIN_API_ENTRIES: readonly ApiSymbolDocEntry[] = GENERATED_API_ENTRIES;
export const BUILTIN_MISGUESS_ENTRIES: readonly MisguessDocEntry[] = MISGUESS_CATALOG_ENTRIES;
export const BUILTIN_FALLBACK_ROUTES: readonly FallbackRouteDocEntry[] = FALLBACK_CATALOG_ENTRIES;
