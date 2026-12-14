import type { BoundsPt, HostMutationPort } from './port.js';
import {
  assertNonEmptyString,
  assertNonNegativePt,
  assertPositivePt,
  normalizeHexColor,
} from './validation.js';
import { ScriptValidationError } from './errors.js';

export interface SvgFragmentSpec {
  readonly id: string;
  readonly slideId: string;
  readonly svgMarkup: string;
  readonly bounds: BoundsPt;
}

export interface BrandTokenSpec {
  readonly id: string;
  readonly primaryHex: string;
  readonly accentHex: string;
  readonly backgroundHex: string;
  readonly headingFont: string;
  readonly bodyFont: string;
}

export interface DeckSlideDraft {
  layoutId: string;
  slots: Record<string, string>;
  svgFragment?: string;
}

export interface DeckPlanInput {
  brandId?: string;
  deckTemplateId?: string;
  slides: DeckSlideDraft[];
}

export function validateSvgMarkup(svgMarkup: string): string {
  const trimmed = assertNonEmptyString(svgMarkup, 'svgMarkup').trim();
  if (!trimmed.startsWith('<svg') && !trimmed.startsWith('<g')) {
    throw new ScriptValidationError('svgMarkup must start with <svg or <g root element');
  }
  return trimmed;
}

export function validateSvgFragmentBounds(
  left: number,
  top: number,
  width: number,
  height: number,
): BoundsPt {
  return {
    left: assertNonNegativePt(left, 'svgFragment.left'),
    top: assertNonNegativePt(top, 'svgFragment.top'),
    width: assertPositivePt(width, 'svgFragment.width'),
    height: assertPositivePt(height, 'svgFragment.height'),
  };
}

/**
 * Explicit generation extension namespace (`SlidesApp.DeckBuilder`) for high-aesthetic
 * batch deck construction using `brand` / `layout` / `deck` templates & `compiler-svg`.
 */
export class DeckBuilderNamespace {
  private readonly port: HostMutationPort;

  constructor(port: HostMutationPort) {
    this.port = port;
  }

  public validateBrandTokens(spec: BrandTokenSpec): BrandTokenSpec {
    return {
      id: assertNonEmptyString(spec.id, 'brand.id'),
      primaryHex: normalizeHexColor(spec.primaryHex, 'brand.primaryHex'),
      accentHex: normalizeHexColor(spec.accentHex, 'brand.accentHex'),
      backgroundHex: normalizeHexColor(spec.backgroundHex, 'brand.backgroundHex'),
      headingFont: assertNonEmptyString(spec.headingFont, 'brand.headingFont'),
      bodyFont: assertNonEmptyString(spec.bodyFont, 'brand.bodyFont'),
    };
  }

  public buildFromPlan(plan: DeckPlanInput): string[] {
    if (!Array.isArray(plan.slides) || plan.slides.length === 0) {
      throw new ScriptValidationError('DeckPlanInput.slides must contain at least 1 slide');
    }

    const allocatedSlides = plan.slides.map((draft, idx) => {
      const layoutId = assertNonEmptyString(draft.layoutId, `slides[${idx}].layoutId`);
      const svgFragment =
        draft.svgFragment !== undefined ? validateSvgMarkup(draft.svgFragment) : undefined;
      return {
        slideId: this.port.allocateId('s'),
        layoutId,
        slots: { ...draft.slots },
        ...(svgFragment !== undefined ? { svgFragment } : {}),
      };
    });

    this.port.commitMutation({
      type: 'apply_deck_blueprint',
      payload: {
        ...(plan.brandId !== undefined ? { brandId: assertNonEmptyString(plan.brandId, 'brandId') } : {}),
        ...(plan.deckTemplateId !== undefined
          ? { deckTemplateId: assertNonEmptyString(plan.deckTemplateId, 'deckTemplateId') }
          : {}),
        slides: allocatedSlides,
      },
    });

    return allocatedSlides.map((s) => s.slideId);
  }
}
