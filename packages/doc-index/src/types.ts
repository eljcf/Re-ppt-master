export type ApiDocCategory =
  | 'presentation'
  | 'slide'
  | 'shape'
  | 'text'
  | 'image'
  | 'line'
  | 'table'
  | 'extension';

export interface EnumCatalogEntry {
  readonly enumName: string;
  readonly typeAliasName: string;
  readonly qualifiedName: string;
  readonly values: readonly string[];
}

export interface ApiSymbolDocEntry {
  readonly kind: 'api';
  readonly symbol: string;
  readonly category: ApiDocCategory;
  readonly via: string;
  readonly signature: string;
  readonly summary?: string;
  readonly enumHint?: string;
  readonly pitfall?: string;
  readonly keywords: readonly string[];
}

export interface MisguessDocEntry {
  readonly kind: 'misguess';
  readonly unsupportedSymbol: string;
  readonly aliases: readonly string[];
  readonly fix: string;
}

export interface FallbackRouteDocEntry {
  readonly kind: 'fallback';
  readonly operation: string;
  readonly aliases?: readonly string[];
  readonly summary: string;
  readonly runHint: string;
  readonly keywords: readonly string[];
}

export type DocCatalogEntry = ApiSymbolDocEntry | MisguessDocEntry | FallbackRouteDocEntry;
