import { ScriptValidationError } from './errors.js';
import type {
  BoundsPt,
  BoxPt,
  CanvasPresetName,
  DeckSessionConfig,
  FormulaStyleOptions,
  HostMutationPort,
  NativeChartSpec,
  ObjectAnimationSpec,
  SlideBuildOptions,
  SlideTransitionSpec,
  SlotPayload,
  TemplateAssetKind,
  TemplateContractDetail,
  TemplateSummary,
} from './port.js';
import {
  assertFinitePt,
  assertFontSizePt,
  assertNonEmptyString,
  assertNonNegativePt,
  assertPositivePt,
  normalizeHexColor,
} from './validation.js';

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
  styleId?: string;
  layoutTemplateId?: string;
  slides: DeckSlideDraft[];
}

const CANVAS_PRESET_SIZES: Record<CanvasPresetName, { widthPt: number; heightPt: number }> = {
  ppt169: { widthPt: 960, heightPt: 540 },
  ppt43: { widthPt: 720, heightPt: 540 },
  a4_landscape: { widthPt: 842, heightPt: 595 },
  a4_portrait: { widthPt: 595, heightPt: 842 },
  xiaohongshu: { widthPt: 540, heightPt: 720 },
};

export function resolveCanvasDimensionsPt(
  canvas?: CanvasPresetName | { widthPt: number; heightPt: number },
): { widthPt: number; heightPt: number } {
  if (!canvas) {
    return CANVAS_PRESET_SIZES.ppt169;
  }
  if (typeof canvas === 'string') {
    const preset = CANVAS_PRESET_SIZES[canvas];
    if (!preset) {
      throw new ScriptValidationError(
        `Invalid canvas preset "${canvas}": expected ppt169 | ppt43 | a4_landscape | a4_portrait | xiaohongshu.`,
      );
    }
    return preset;
  }
  return {
    widthPt: assertPositivePt(canvas.widthPt, 'canvas.widthPt'),
    heightPt: assertPositivePt(canvas.heightPt, 'canvas.heightPt'),
  };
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

function validateBoxPt(box: BoxPt, label: string): BoundsPt {
  if (!box || typeof box !== 'object') {
    throw new ScriptValidationError(`${label} must be a { left, top, width, height } object in pt`);
  }
  return {
    left: assertFinitePt(box.left, `${label}.left`),
    top: assertFinitePt(box.top, `${label}.top`),
    width: assertPositivePt(box.width, `${label}.width`),
    height: assertPositivePt(box.height, `${label}.height`),
  };
}

/**
 * Internal presentation bridge used by `DeckBuildSession` to register newly synthesized slides
 * and elements directly on the active `Presentation` handle in the same script turn.
 */
export interface DeckPresentationBridge<TSlide, TShape, TElement> {
  getPresentationHandle(): unknown;
  resizeCanvasInternal(widthPt: number, heightPt: number): void;
  registerGeneratedSlideInternal(slideId: string, backgroundHex?: string, notesText?: string): TSlide;
  assertSlideAliveInternal(slide: TSlide): string;
  registerChartElementInternal(slide: TSlide, elementId: string, bounds: BoundsPt, title?: string): TElement;
  registerFormulaShapeInternal(slide: TSlide, elementId: string, bounds: BoundsPt, latex: string): TShape;
}

/**
 * High-aesthetic deck build session combining `brand` / `layout` / `deck` / `style` templates
 * with native chart, OMML formula, SVG compilation, and `SlidesApp` post-edit handles.
 */
export class DeckBuildSession<TSlide = unknown, TShape = unknown, TElement = unknown> {
  private readonly port: HostMutationPort;
  private readonly bridge: DeckPresentationBridge<TSlide, TShape, TElement>;
  private readonly config: DeckSessionConfig;

  constructor(
    port: HostMutationPort,
    bridge: DeckPresentationBridge<TSlide, TShape, TElement>,
    config: DeckSessionConfig = {},
  ) {
    this.port = port;
    this.bridge = bridge;
    this.config = config;
  }

  /**
   * Returns the active `Presentation` handle associated with this build session.
   * @category extension
   * @via DeckBuilder.create(config) / DeckBuilder.fromActive()
   * @keywords 获取文稿 Presentation active presentation
   */
  public getPresentation(): unknown {
    return this.bridge.getPresentationHandle();
  }

  /**
   * Populates a structured layout/deck page prototype by `pageKey` and compiles a native Slide.
   * @category extension
   * @via DeckBuilder.create(config) / DeckBuilder.fromActive()
   * @keywords 模板建页 结构化幻灯片 addStructuredSlide layout deck slots
   */
  public addStructuredSlide(
    pageKey: string,
    slots: Record<string, string | SlotPayload>,
    options?: SlideBuildOptions,
  ): TSlide {
    const validKey = assertNonEmptyString(pageKey, 'pageKey');
    if (!slots || typeof slots !== 'object') {
      throw new ScriptValidationError('addStructuredSlide slots must be an object');
    }
    if (options?.backgroundHex !== undefined) {
      normalizeHexColor(options.backgroundHex, 'options.backgroundHex');
    }
    const slideId = this.port.allocateId('s');
    this.port.commitMutation({
      type: 'add_structured_slide',
      slideId,
      pageKey: validKey,
      slots: { ...slots },
      config: this.config,
      ...(options !== undefined ? { options } : {}),
    });
    return this.bridge.registerGeneratedSlideInternal(
      slideId,
      options?.backgroundHex,
      options?.notes,
    );
  }

  /**
   * Compiles a full-slide normalized SVG (`viewBox="0 0 1280 720"` or `960x540`) into a native DrawingML Slide.
   * @category extension
   * @via DeckBuilder.create(config) / DeckBuilder.fromActive()
   * @keywords SVG整页编译 原生形状幻灯片 addSvgSlide svg_to_pptx
   */
  public addSvgSlide(svgMarkup: string, options?: SlideBuildOptions): TSlide {
    const validMarkup = validateSvgMarkup(svgMarkup);
    if (options?.backgroundHex !== undefined) {
      normalizeHexColor(options.backgroundHex, 'options.backgroundHex');
    }
    const slideId = this.port.allocateId('s');
    this.port.commitMutation({
      type: 'add_svg_slide',
      slideId,
      svgMarkup: validMarkup,
      config: this.config,
      ...(options !== undefined ? { options } : {}),
    });
    return this.bridge.registerGeneratedSlideInternal(
      slideId,
      options?.backgroundHex,
      options?.notes,
    );
  }

  /**
   * Inserts a native double-clickable editable PowerPoint chart with embedded Excel `.xlsx` workbook.
   * @category extension
   * @via DeckBuilder.fromActive()
   * @keywords 插入原生图表 Excel柱状图折线图饼图 insertNativeChart chart workbook
   */
  public insertNativeChart(slide: TSlide, spec: NativeChartSpec, boxPt: BoxPt): TElement {
    const slideId = this.bridge.assertSlideAliveInternal(slide);
    if (!spec || typeof spec !== 'object') {
      throw new ScriptValidationError('NativeChartSpec must be an object');
    }
    assertNonEmptyString(spec.chartType, 'spec.chartType');
    if (!Array.isArray(spec.categories) || spec.categories.length === 0) {
      throw new ScriptValidationError('NativeChartSpec.categories must be a non-empty array');
    }
    if (!Array.isArray(spec.series) || spec.series.length === 0) {
      throw new ScriptValidationError('NativeChartSpec.series must be a non-empty array');
    }
    for (const s of spec.series) {
      assertNonEmptyString(s.name, 'series.name');
      if (!Array.isArray(s.values) || s.values.length !== spec.categories.length) {
        throw new ScriptValidationError(
          `Series "${s.name}" values length (${s.values?.length ?? 0}) must match categories length (${spec.categories.length})`,
        );
      }
      if (s.colorHex !== undefined) {
        normalizeHexColor(s.colorHex, 'series.colorHex');
      }
    }
    const bounds = validateBoxPt(boxPt, 'chartBoxPt');
    const elementId = this.port.allocateId('e');
    this.port.commitMutation({
      type: 'insert_native_chart',
      slideId,
      elementId,
      spec,
      bounds,
    });
    return this.bridge.registerChartElementInternal(slide, elementId, bounds, spec.title);
  }

  /**
   * Compiles a LaTeX / mhchem expression offline into a native Office Math (OMML) equation shape.
   * @category extension
   * @via DeckBuilder.fromActive()
   * @keywords 插入数学公式 LaTeX OMML原生公式 insertFormula math equation
   */
  public insertFormula(
    slide: TSlide,
    latex: string,
    boxPt: BoxPt,
    style?: FormulaStyleOptions,
  ): TShape {
    const slideId = this.bridge.assertSlideAliveInternal(slide);
    const validLatex = assertNonEmptyString(latex, 'latex');
    const bounds = validateBoxPt(boxPt, 'formulaBoxPt');
    if (style?.fontSizePt !== undefined) {
      assertFontSizePt(style.fontSizePt, 'formula.fontSizePt');
    }
    if (style?.colorHex !== undefined) {
      normalizeHexColor(style.colorHex, 'formula.colorHex');
    }
    const elementId = this.port.allocateId('e');
    this.port.commitMutation({
      type: 'insert_formula',
      slideId,
      elementId,
      latex: validLatex,
      bounds,
      ...(style !== undefined ? { style } : {}),
    });
    return this.bridge.registerFormulaShapeInternal(slide, elementId, bounds, validLatex);
  }

  /**
   * Configures object-level entrance/emphasis/exit animation presets on a slide.
   * @category extension
   * @via DeckBuilder.fromActive()
   * @keywords 设置元素动画 入场动画 setSlideAnimations animation
   */
  public setSlideAnimations(slide: TSlide, animations: ObjectAnimationSpec[]): this {
    const slideId = this.bridge.assertSlideAliveInternal(slide);
    if (!Array.isArray(animations)) {
      throw new ScriptValidationError('animations must be an array');
    }
    for (const anim of animations) {
      assertNonEmptyString(anim.elementId, 'animation.elementId');
      assertNonEmptyString(anim.preset, 'animation.preset');
    }
    this.port.commitMutation({
      type: 'set_slide_animations',
      slideId,
      animations: [...animations],
    });
    return this;
  }

  /**
   * Configures slide transition effect (including `morph`, `fade`, `push`) and duration.
   * @category extension
   * @via DeckBuilder.fromActive()
   * @keywords 设置页面切换 平滑切换转场 setSlideTransition morph transition
   */
  public setSlideTransition(slide: TSlide, transition: SlideTransitionSpec): this {
    const slideId = this.bridge.assertSlideAliveInternal(slide);
    if (!transition || typeof transition !== 'object') {
      throw new ScriptValidationError('transition must be an object');
    }
    assertNonEmptyString(transition.effect, 'transition.effect');
    this.port.commitMutation({
      type: 'set_slide_transition',
      slideId,
      transition: { ...transition },
    });
    return this;
  }
}

/**
 * Offline template asset catalog namespace (`TemplateRegistry`) for querying built-in
 * `brand` / `layout` / `deck` / `style` / `chart` / `table` / `icon` templates.
 */
export class TemplateRegistryNamespace {
  private readonly port: HostMutationPort;

  constructor(port: HostMutationPort) {
    this.port = port;
  }

  /**
   * Lists available built-in and registered template summaries offline.
   * @category extension
   * @via TemplateRegistry
   * @keywords 查询模板列表 品牌模板 版式模板 TemplateRegistry.list brands layouts decks styles
   */
  public list(kind?: TemplateAssetKind): TemplateSummary[] {
    if (
      kind !== undefined &&
      !['brand', 'layout', 'deck', 'style', 'chart', 'table', 'icon'].includes(kind)
    ) {
      throw new ScriptValidationError(
        `Invalid template kind "${String(kind)}": expected brand | layout | deck | style | chart | table | icon.`,
      );
    }
    return this.port.listTemplates ? this.port.listTemplates(kind) : [];
  }

  /**
   * Inspects slot contracts, palette, typography, and page roster of a specific template.
   * @category extension
   * @via TemplateRegistry
   * @keywords 查看模板详情 槽位契约 inspectTemplate slot capacity palette
   */
  public inspectTemplate(kind: TemplateAssetKind, id: string): TemplateContractDetail {
    const validId = assertNonEmptyString(id, 'templateId');
    if (!['brand', 'layout', 'deck', 'style', 'chart', 'table', 'icon'].includes(kind)) {
      throw new ScriptValidationError(`Invalid template kind "${String(kind)}"`);
    }
    if (!this.port.inspectTemplate) {
      throw new ScriptValidationError(
        `Template catalog host port is not attached; cannot inspect ${kind}:${validId}.`,
      );
    }
    return this.port.inspectTemplate(kind, validId);
  }
}

/**
 * Explicit generation extension namespace (`DeckBuilder` / `SlidesApp.DeckBuilder`) for high-aesthetic
 * batch deck construction using `brand` / `layout` / `deck` templates & `compiler-svg`.
 */
export class DeckBuilderNamespace<TSlide = unknown, TShape = unknown, TElement = unknown> {
  private readonly port: HostMutationPort;
  private readonly getBridge?: () => DeckPresentationBridge<TSlide, TShape, TElement>;

  constructor(
    port: HostMutationPort,
    getBridge?: () => DeckPresentationBridge<TSlide, TShape, TElement>,
  ) {
    this.port = port;
    this.getBridge = getBridge;
  }

  /**
   * Initializes a new presentation build session bound to canvas & orthogonal template combination.
   * @category extension
   * @via DeckBuilder
   * @keywords 从零创建PPT 绑定品牌版式模板 DeckBuilder.create brand layout deck style
   */
  public create(config: DeckSessionConfig = {}): DeckBuildSession<TSlide, TShape, TElement> {
    const dims = resolveCanvasDimensionsPt(config.canvas);
    if (config.brand !== undefined) assertNonEmptyString(config.brand, 'config.brand');
    if (config.style !== undefined) assertNonEmptyString(config.style, 'config.style');
    if (config.layout !== undefined) assertNonEmptyString(config.layout, 'config.layout');
    if (config.deck !== undefined) assertNonEmptyString(config.deck, 'config.deck');

    this.port.commitMutation({
      type: 'configure_deck_session',
      config: { ...config },
      widthPt: dims.widthPt,
      heightPt: dims.heightPt,
    });

    if (!this.getBridge) {
      throw new ScriptValidationError('DeckBuilder presentation bridge is not initialized');
    }
    const bridge = this.getBridge();
    bridge.resizeCanvasInternal(dims.widthPt, dims.heightPt);
    return new DeckBuildSession(this.port, bridge, config);
  }

  /**
   * Attaches a generation session onto the currently active presentation for hybrid editing + generation.
   * @category extension
   * @via DeckBuilder
   * @keywords 存量PPT混排生页 挂载构建会话 DeckBuilder.fromActive
   */
  public fromActive(config: DeckSessionConfig = {}): DeckBuildSession<TSlide, TShape, TElement> {
    if (!this.getBridge) {
      throw new ScriptValidationError('DeckBuilder presentation bridge is not initialized');
    }
    if (Object.keys(config).length > 0) {
      const dims = resolveCanvasDimensionsPt(config.canvas);
      this.port.commitMutation({
        type: 'configure_deck_session',
        config: { ...config },
        widthPt: dims.widthPt,
        heightPt: dims.heightPt,
      });
    }
    return new DeckBuildSession(this.port, this.getBridge(), config);
  }

  /**
   * Validates brand color & typography tokens before batch deck synthesis.
   * @category extension
   * @via SlidesApp.DeckBuilder
   * @keywords 校验品牌色字体 validateBrandTokens brand tokens
   */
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

  /**
   * Batch builds slides from a declarative blueprint plan (`brandId` + `slides` slots/SVG).
   * @category extension
   * @via SlidesApp.DeckBuilder
   * @keywords 批量蓝图生成PPT buildFromPlan blueprint
   */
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
        ...(plan.styleId !== undefined ? { styleId: assertNonEmptyString(plan.styleId, 'styleId') } : {}),
        ...(plan.layoutTemplateId !== undefined
          ? { layoutTemplateId: assertNonEmptyString(plan.layoutTemplateId, 'layoutTemplateId') }
          : {}),
        slides: allocatedSlides,
      },
    });

    if (this.getBridge) {
      const bridge = this.getBridge();
      for (const s of allocatedSlides) {
        bridge.registerGeneratedSlideInternal(s.slideId);
      }
    }

    return allocatedSlides.map((s) => s.slideId);
  }
}
