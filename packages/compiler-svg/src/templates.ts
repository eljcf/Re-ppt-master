import type { BoundsPt } from '@re-ppt-master/script-api';

export type TemplateCategory = 'brand' | 'layout' | 'deck';

export interface BrandTemplateMeta {
  readonly category: 'brand';
  readonly id: string;
  readonly name: string;
  readonly palette: {
    readonly primaryHex: string;
    readonly secondaryHex: string;
    readonly accentHex: string;
    readonly surfaceHex: string;
    readonly textPrimaryHex: string;
    readonly textMutedHex: string;
  };
  readonly typography: {
    readonly headingFont: string;
    readonly bodyFont: string;
    readonly monoFont?: string;
  };
}

export interface LayoutSlotMeta {
  readonly key: string;
  readonly role: 'title' | 'subtitle' | 'body' | 'metric' | 'chart' | 'media' | 'table';
  readonly boundsPt: BoundsPt;
  readonly required?: boolean;
}

export interface LayoutTemplateMeta {
  readonly category: 'layout';
  readonly id: string;
  readonly name: string;
  readonly widthPt: number;
  readonly heightPt: number;
  readonly slots: readonly LayoutSlotMeta[];
}

export interface DeckTemplateMeta {
  readonly category: 'deck';
  readonly id: string;
  readonly name: string;
  readonly defaultBrandId: string;
  readonly recommendedLayouts: readonly string[];
  readonly tags: readonly string[];
}

export type TemplateMetadata = BrandTemplateMeta | LayoutTemplateMeta | DeckTemplateMeta;

export interface TemplateRegistryPort {
  list(category?: TemplateCategory): readonly TemplateMetadata[];
  getBrand(id: string): BrandTemplateMeta | undefined;
  getLayout(id: string): LayoutTemplateMeta | undefined;
  getDeck(id: string): DeckTemplateMeta | undefined;
}
