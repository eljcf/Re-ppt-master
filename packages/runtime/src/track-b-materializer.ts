import type { OoxmlWorkspaceReplica } from '@re-ppt-master/adapter-ooxml';
import {
  type BatchSvgSlideInput,
  boundsPtToSvgPx,
  compileSlidesToPptx,
  FileSystemTemplateCatalog,
  injectOverlayGroupsIntoSlideSvg,
  normalizeSlideSvgMarkup,
  renderFormulaGroupSvg,
  renderNativeChartGroupSvg,
  renderStructuredSlideSvg,
  resolveCanvasDimensionsPx,
  resolveDeckVisualTheme,
} from '@re-ppt-master/compiler-svg';
import type {
  BoundsPt,
  DeckSessionConfig,
  ObjectAnimationSpec,
  ScriptMutation,
  SlideTransitionSpec,
} from '@re-ppt-master/script-api';

const TRACK_B_MUTATION_TYPES = new Set<ScriptMutation['type']>([
  'configure_deck_session',
  'add_structured_slide',
  'add_svg_slide',
  'apply_deck_blueprint',
  'insert_native_chart',
  'insert_formula',
  'insert_svg_fragment',
  'set_slide_animations',
  'set_slide_transition',
]);

export function hasTrackBMutations(mutations: readonly ScriptMutation[]): boolean {
  return mutations.some((m) => TRACK_B_MUTATION_TYPES.has(m.type));
}

function buildPositionedFragmentOverlayGroup(
  fragmentId: string,
  svgMarkup: string,
  boundsPt: BoundsPt,
): string {
  const rectPx = boundsPtToSvgPx(boundsPt);
  const trimmed = svgMarkup.trim().replace(/^<\?xml\b[^?]*\?>\s*/i, '');
  if (trimmed.startsWith('<g')) {
    if (rectPx.x === 0 && rectPx.y === 0) {
      return trimmed;
    }
    return `<g id="${fragmentId}" transform="translate(${rectPx.x} ${rectPx.y})">${trimmed}</g>`;
  }

  const rescaled = normalizeSlideSvgMarkup(trimmed, {
    widthPx: Math.max(1, Math.round(rectPx.width)),
    heightPx: Math.max(1, Math.round(rectPx.height)),
  });
  const innerMatch = /^<svg\b[^>]*>([\s\S]*?)<\/svg>\s*$/i.exec(rescaled);
  const inner = innerMatch?.[1] ?? trimmed;
  if (rectPx.x === 0 && rectPx.y === 0) {
    return `<g id="${fragmentId}">${inner}</g>`;
  }
  return `<g id="${fragmentId}" transform="translate(${rectPx.x} ${rectPx.y})">${inner}</g>`;
}

interface PlannedFullSlide {
  slideId: string;
  mutationOrderIndex: number;
  kind: 'structured' | 'raw_svg';
  pageKey?: string;
  slots?: Record<string, unknown>;
  rawSvg?: string;
  config: DeckSessionConfig;
  notes?: string;
  skipped?: boolean;
  backgroundHex?: string;
  overlays: string[];
  animations: ObjectAnimationSpec[];
  transition?: SlideTransitionSpec;
}

interface PlannedTrackAOverlay {
  targetSlideId: string;
  placeholderElementId: string;
  overlayGroupSvg: string;
}

/**
 * Materializes all Track-B generation & hybrid overlay mutations (`DeckBuilder`,
 * `addStructuredSlide`, `addSvgSlide`, `insertNativeChart`, `insertFormula`,
 * `insertSvgFragment`, animations, transitions) onto `OoxmlWorkspaceReplica`
 * using $O(1)$ batch `PythonBridgeCompiler` execution before atomic OPC save.
 */
export async function materializeTrackBMutationsOnReplica(
  replica: OoxmlWorkspaceReplica,
  mutations: readonly ScriptMutation[],
  options: {
    readonly mode: 'edit' | 'build';
    readonly catalog?: FileSystemTemplateCatalog;
  },
): Promise<void> {
  if (!hasTrackBMutations(mutations)) {
    return;
  }

  const catalog = options.catalog ?? new FileSystemTemplateCatalog();
  let activeConfig: DeckSessionConfig = {};

  const fullSlideMap = new Map<string, PlannedFullSlide>();
  const orderedFullSlides: PlannedFullSlide[] = [];
  const trackAOverlays: PlannedTrackAOverlay[] = [];
  const postTrackBMutationsToReplay: ScriptMutation[] = [];

  for (let idx = 0; idx < mutations.length; idx += 1) {
    const m = mutations[idx]!;
    switch (m.type) {
      case 'configure_deck_session': {
        activeConfig = { ...activeConfig, ...m.config };
        break;
      }
      case 'add_structured_slide': {
        const mergedConfig: DeckSessionConfig = { ...activeConfig, ...m.config };
        const plan: PlannedFullSlide = {
          slideId: m.slideId,
          mutationOrderIndex: idx,
          kind: 'structured',
          pageKey: m.pageKey,
          slots: m.slots,
          config: mergedConfig,
          notes: m.options?.notes,
          skipped: m.options?.skipped,
          backgroundHex: m.options?.backgroundHex,
          overlays: [],
          animations: [],
        };
        fullSlideMap.set(m.slideId, plan);
        orderedFullSlides.push(plan);
        break;
      }
      case 'add_svg_slide': {
        const mergedConfig: DeckSessionConfig = { ...activeConfig, ...m.config };
        const plan: PlannedFullSlide = {
          slideId: m.slideId,
          mutationOrderIndex: idx,
          kind: 'raw_svg',
          rawSvg: m.svgMarkup,
          config: mergedConfig,
          notes: m.options?.notes,
          skipped: m.options?.skipped,
          backgroundHex: m.options?.backgroundHex,
          overlays: [],
          animations: [],
        };
        fullSlideMap.set(m.slideId, plan);
        orderedFullSlides.push(plan);
        break;
      }
      case 'apply_deck_blueprint': {
        const bpConfig: DeckSessionConfig = {
          ...activeConfig,
          ...(m.payload.brandId ? { brand: m.payload.brandId } : {}),
          ...(m.payload.deckTemplateId ? { deck: m.payload.deckTemplateId } : {}),
          ...(m.payload.styleId ? { style: m.payload.styleId } : {}),
          ...(m.payload.layoutTemplateId ? { layout: m.payload.layoutTemplateId } : {}),
        };
        for (const s of m.payload.slides) {
          const overlays: string[] = [];
          if (s.svgFragment) {
            overlays.push(
              buildPositionedFragmentOverlayGroup(
                `${s.slideId}_frag`,
                s.svgFragment,
                { left: 0, top: 0, width: 960, height: 540 },
              ),
            );
          }
          const plan: PlannedFullSlide = {
            slideId: s.slideId,
            mutationOrderIndex: idx,
            kind: 'structured',
            pageKey: s.layoutId,
            slots: s.slots,
            config: bpConfig,
            overlays,
            animations: [],
          };
          fullSlideMap.set(s.slideId, plan);
          orderedFullSlides.push(plan);
        }
        break;
      }
      case 'insert_native_chart': {
        const hostSlide = fullSlideMap.get(m.slideId);
        const theme = resolveDeckVisualTheme(hostSlide?.config ?? activeConfig, catalog);
        const chartSvg = renderNativeChartGroupSvg(
          m.elementId,
          m.spec,
          m.bounds,
          theme.chartColors,
        );
        if (hostSlide) {
          hostSlide.overlays.push(chartSvg);
        } else {
          trackAOverlays.push({
            targetSlideId: m.slideId,
            placeholderElementId: m.elementId,
            overlayGroupSvg: chartSvg,
          });
        }
        break;
      }
      case 'insert_formula': {
        const hostSlide = fullSlideMap.get(m.slideId);
        const theme = resolveDeckVisualTheme(hostSlide?.config ?? activeConfig, catalog);
        const formulaSvg = renderFormulaGroupSvg(m.elementId, m.latex, m.bounds, {
          colorHex: m.style?.colorHex ?? theme.textPrimaryHex,
          fontSizePt: m.style?.fontSizePt,
          align: m.style?.align,
        });
        if (hostSlide) {
          hostSlide.overlays.push(formulaSvg);
        } else {
          trackAOverlays.push({
            targetSlideId: m.slideId,
            placeholderElementId: m.elementId,
            overlayGroupSvg: formulaSvg,
          });
        }
        break;
      }
      case 'insert_svg_fragment': {
        const fragGroup = buildPositionedFragmentOverlayGroup(
          m.fragmentId,
          m.svgMarkup,
          m.bounds,
        );
        const hostSlide = fullSlideMap.get(m.slideId);
        if (hostSlide) {
          hostSlide.overlays.push(fragGroup);
        } else {
          trackAOverlays.push({
            targetSlideId: m.slideId,
            placeholderElementId: m.fragmentId,
            overlayGroupSvg: fragGroup,
          });
        }
        break;
      }
      case 'set_slide_notes': {
        const hostSlide = fullSlideMap.get(m.slideId);
        if (hostSlide) {
          hostSlide.notes = m.notesText;
        }
        break;
      }
      case 'set_slide_skipped': {
        const hostSlide = fullSlideMap.get(m.slideId);
        if (hostSlide) {
          hostSlide.skipped = m.skipped;
        }
        break;
      }
      case 'set_slide_animations': {
        const hostSlide = fullSlideMap.get(m.slideId);
        if (hostSlide) {
          hostSlide.animations.push(...m.animations);
        }
        break;
      }
      case 'set_slide_transition': {
        const hostSlide = fullSlideMap.get(m.slideId);
        if (hostSlide) {
          hostSlide.transition = m.transition;
        }
        break;
      }
      default: {
        // Track-A post-generation tweak on a Track-B slide (e.g. `s1.insertTable(...)` or `prs.replaceAllText(...)`)
        if (m.type === 'replace_all_text') {
          if (orderedFullSlides.length > 0) {
            postTrackBMutationsToReplay.push(m);
          }
        } else if ('slideId' in m && fullSlideMap.has(m.slideId)) {
          postTrackBMutationsToReplay.push(m);
        }
        break;
      }
    }
  }

  // 1. Batch-compile and graft full Track-B slides in O(1) Python subprocess call
  if (orderedFullSlides.length > 0) {
    const total = orderedFullSlides.length;
    const batchSlides: BatchSvgSlideInput[] = orderedFullSlides.map((plan, i) => {
      const baseSvg =
        plan.kind === 'structured'
          ? renderStructuredSlideSvg({
              pageKey: plan.pageKey ?? 'content',
              slots: (plan.slots ?? {}) as Record<string, string>,
              config: plan.config,
              options: {
                ...(plan.backgroundHex ? { backgroundHex: plan.backgroundHex } : {}),
                ...(plan.notes ? { notes: plan.notes } : {}),
                ...(plan.skipped !== undefined ? { skipped: plan.skipped } : {}),
              },
              catalog,
              slideIndex: i,
              totalSlides: total,
            })
          : normalizeSlideSvgMarkup(plan.rawSvg ?? '<svg viewBox="0 0 1280 720"></svg>');

      const finalSvg = injectOverlayGroupsIntoSlideSvg(baseSvg, plan.overlays);
      return {
        slideId: plan.slideId,
        svgMarkup: finalSvg,
        ...(plan.notes ? { notes: plan.notes } : {}),
        ...(plan.skipped !== undefined ? { skipped: plan.skipped } : {}),
        ...(plan.transition ? { transition: plan.transition } : {}),
        ...(plan.animations.length > 0 ? { animations: plan.animations } : {}),
      };
    });

    const compiled = await compileSlidesToPptx({
      slides: batchSlides,
      canvas: activeConfig.canvas,
      primaryLanguage: 'zh-CN',
      preserveEditableCharts: true,
      preserveOmmlFormulas: true,
      preserveAnimations: true,
    });

    replica.graftCompiledSlides(compiled.pptxBytes, {
      targetSlideIds: orderedFullSlides.map((s) => s.slideId),
      adoptThemeIfBlank: options.mode === 'build',
    });

    // Replay any Track-A SlidesApp mutations applied on top of Track-B slides
    for (const postMutation of postTrackBMutationsToReplay) {
      replica.commitMutation(postMutation);
    }
  }

  // 2. Batch-compile and graft standalone overlays onto Track-A slides
  if (trackAOverlays.length > 0) {
    const canvasPx = resolveCanvasDimensionsPx(activeConfig.canvas);
    const carrierSlides: BatchSvgSlideInput[] = trackAOverlays.map((ov, idx) => ({
      slideId: `overlay_${idx + 1}`,
      svgMarkup:
        `<svg xmlns="http://www.w3.org/2000/svg" width="${canvasPx.widthPx}" height="${canvasPx.heightPx}" ` +
        `viewBox="0 0 ${canvasPx.widthPx} ${canvasPx.heightPx}" lang="zh-CN">` +
        `${ov.overlayGroupSvg}</svg>`,
    }));

    const compiledOverlays = await compileSlidesToPptx({
      slides: carrierSlides,
      canvas: activeConfig.canvas,
      primaryLanguage: 'zh-CN',
      preserveEditableCharts: true,
      preserveOmmlFormulas: true,
      preserveAnimations: false,
      runQualityCheck: false,
    });

    for (let i = 0; i < trackAOverlays.length; i += 1) {
      const ov = trackAOverlays[i]!;
      replica.graftCompiledShapesIntoSlide(ov.targetSlideId, compiledOverlays.pptxBytes, {
        sourceSlideIndex: i,
        removePlaceholderElementId: ov.placeholderElementId,
      });
    }
  }
}
