import type { Element, Node } from '@xmldom/xmldom';
import {
  buildNotesSlideXml,
  createBlankPptxBytes,
  EMU_PER_PT,
  ensureNotesMasterPart,
  normalizePartUri,
  OpcPackage,
  resolveOpcTargetUri,
} from '@re-ppt-master/adapter-ooxml';
import {
  type AuxiliaryPackagePart,
  escapeXmlAttr,
  type NativeIdAllocator,
  type NativeObjectCompilerHooks,
  normalizeHex6,
  type SlideRelationshipSpec,
} from '../types.js';
import {
  convertSvgDomToDrawingMl,
  createDefaultNativeIdAllocator,
  REL_TYPE_SLIDE,
} from './elements.js';

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';

const REL_TYPE_SLIDE_LAYOUT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
const REL_TYPE_NOTES_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';
const REL_TYPE_NOTES_MASTER =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster';

const CT_SLIDE =
  'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
const CT_NOTES_SLIDE =
  'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
const CT_XLSX =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

export interface CompileSingleSlideOptions {
  readonly allocator?: NativeIdAllocator;
  readonly hooks?: NativeObjectCompilerHooks;
  readonly extractBackground?: boolean;
  readonly defaultWidthPx?: number;
  readonly defaultHeightPx?: number;
  readonly primaryLanguage?: string;
  /** Sets `show="0"` on `<p:sld>` to mark the slide as hidden / skipped. */
  readonly hidden?: boolean;
  /** Optional raw `<p:transition>...</p:transition>` XML fragment inserted after `<p:clrMapOvr>`. */
  readonly transitionXml?: string;
  /** Optional raw `<p:timing>...</p:timing>` XML fragment inserted after `<p:transition>`. */
  readonly timingXml?: string;
}

export interface CompiledSlideResult {
  readonly slideXml: string;
  readonly shapeTreeXml: string;
  readonly slideRels: readonly SlideRelationshipSpec[];
  readonly packageParts: readonly AuxiliaryPackagePart[];
  readonly animTargets: Map<string, number[]>;
  readonly widthEmu: number;
  readonly heightEmu: number;
  readonly backgroundXml?: string;
  readonly extraSlideNamespaces?: Readonly<Record<string, string>>;
}

function buildShapeTreeXml(shapeXmlFragments: readonly string[]): string {
  return (
    '<p:spTree>' +
    '<p:nvGrpSpPr>' +
    '<p:cNvPr id="1" name=""/>' +
    '<p:cNvGrpSpPr/>' +
    '<p:nvPr/>' +
    '</p:nvGrpSpPr>' +
    '<p:grpSpPr>' +
    '<a:xfrm>' +
    '<a:off x="0" y="0"/>' +
    '<a:ext cx="0" cy="0"/>' +
    '<a:chOff x="0" y="0"/>' +
    '<a:chExt cx="0" cy="0"/>' +
    '</a:xfrm>' +
    '</p:grpSpPr>' +
    shapeXmlFragments.join('') +
    '</p:spTree>'
  );
}

function buildSlideDocumentXml(options: {
  readonly shapeTreeXml: string;
  readonly backgroundXml?: string;
  readonly extraSlideNamespaces?: Readonly<Record<string, string>>;
  readonly hidden?: boolean;
  readonly transitionXml?: string;
  readonly timingXml?: string;
}): string {
  const nsDecls: string[] = [
    `xmlns:a="${NS_A}"`,
    `xmlns:r="${NS_R}"`,
    `xmlns:p="${NS_P}"`,
  ];
  const seenPrefixes = new Set(['a', 'r', 'p']);
  if (options.extraSlideNamespaces) {
    for (const [prefix, uri] of Object.entries(options.extraSlideNamespaces)) {
      if (!prefix || seenPrefixes.has(prefix)) continue;
      seenPrefixes.add(prefix);
      nsDecls.push(`xmlns:${prefix}="${escapeXmlAttr(uri)}"`);
    }
  }

  const showAttr = options.hidden ? ' show="0"' : '';
  const bgXml = options.backgroundXml ?? '';
  const transitionXml = options.transitionXml ?? '';
  const timingXml = options.timingXml ?? '';

  return (
    `${XML_DECLARATION}\n` +
    `<p:sld ${nsDecls.join(' ')}${showAttr}>` +
    `<p:cSld>${bgXml}${options.shapeTreeXml}</p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>' +
    transitionXml +
    timingXml +
    '</p:sld>'
  );
}

/**
 * Compiles one SVG slide document into a complete OOXML PresentationML `<p:sld>` XML document,
 * `<p:spTree>` fragment, slide relationships, auxiliary package parts, and animation target map.
 */
export function compileSingleSlideSvg(
  svgMarkup: string,
  options?: CompileSingleSlideOptions,
): CompiledSlideResult {
  const domResult = convertSvgDomToDrawingMl(svgMarkup, {
    ...(options?.allocator !== undefined ? { allocator: options.allocator } : {}),
    ...(options?.hooks !== undefined ? { hooks: options.hooks } : {}),
    ...(options?.extractBackground !== undefined
      ? { extractBackground: options.extractBackground }
      : {}),
    ...(options?.defaultWidthPx !== undefined ? { defaultWidthPx: options.defaultWidthPx } : {}),
    ...(options?.defaultHeightPx !== undefined ? { defaultHeightPx: options.defaultHeightPx } : {}),
    ...(options?.primaryLanguage !== undefined ? { primaryLanguage: options.primaryLanguage } : {}),
  });

  const shapeTreeXml = buildShapeTreeXml(domResult.shapeXmlFragments);
  const slideXml = buildSlideDocumentXml({
    shapeTreeXml,
    ...(domResult.backgroundXml !== undefined ? { backgroundXml: domResult.backgroundXml } : {}),
    extraSlideNamespaces: domResult.extraSlideNamespaces,
    ...(options?.hidden !== undefined ? { hidden: options.hidden } : {}),
    ...(options?.transitionXml !== undefined ? { transitionXml: options.transitionXml } : {}),
    ...(options?.timingXml !== undefined ? { timingXml: options.timingXml } : {}),
  });

  return {
    slideXml,
    shapeTreeXml,
    slideRels: domResult.slideRels,
    packageParts: domResult.packageParts,
    animTargets: domResult.animTargets,
    widthEmu: domResult.widthEmu,
    heightEmu: domResult.heightEmu,
    ...(domResult.backgroundXml !== undefined ? { backgroundXml: domResult.backgroundXml } : {}),
    extraSlideNamespaces: domResult.extraSlideNamespaces,
  };
}

// ---------------------------------------------------------------------------
// Zero-Python PPTX Packager (`packageCompiledSlidesToPptx`)
// ---------------------------------------------------------------------------

export type ThemeColorSlotName =
  | 'dk1'
  | 'lt1'
  | 'dk2'
  | 'lt2'
  | 'accent1'
  | 'accent2'
  | 'accent3'
  | 'accent4'
  | 'accent5'
  | 'accent6'
  | 'hlink'
  | 'folHlink';

export type ThemeColorOverrides = Partial<Record<ThemeColorSlotName, string>>;

export interface PackageSlideDescriptor {
  /** Either an already-compiled slide result or raw SVG markup (one of `compiled` or `svg` is required). */
  readonly compiled?: CompiledSlideResult;
  readonly svg?: string;
  readonly notes?: string;
  /** Marks slide as hidden (`show="0"` on `<p:sld>`). */
  readonly hidden?: boolean;
  readonly transitionXml?: string;
  readonly timingXml?: string;
}

export type PackageSlideInput = string | CompiledSlideResult | PackageSlideDescriptor;

export interface PackageCompiledSlidesOptions {
  readonly title?: string;
  readonly widthPt?: number;
  readonly heightPt?: number;
  readonly themeColors?: ThemeColorOverrides;
  readonly hooks?: NativeObjectCompilerHooks;
  readonly extractBackground?: boolean;
  readonly primaryLanguage?: string;
}

function isCompiledSlideResult(val: unknown): val is CompiledSlideResult {
  return (
    typeof val === 'object' &&
    val !== null &&
    'slideXml' in val &&
    'shapeTreeXml' in val &&
    'slideRels' in val
  );
}

function isElement(node: Node | null | undefined): node is Element {
  return Boolean(node && node.nodeType === 1);
}

function localName(el: Element): string {
  if (el.localName) return el.localName;
  const tag = el.tagName || el.nodeName || '';
  const idx = tag.indexOf(':');
  return idx >= 0 ? tag.slice(idx + 1) : tag;
}

function findChildByLocal(parent: Element, name: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const ch = parent.childNodes.item(i);
    if (isElement(ch) && localName(ch) === name) return ch;
  }
  return null;
}

function injectSlideRootModifiers(
  slideXml: string,
  options: {
    readonly hidden?: boolean;
    readonly transitionXml?: string;
    readonly timingXml?: string;
  },
): string {
  let xml = slideXml;
  if (options.hidden && !/<p:sld\b[^>]*\bshow="0"/.test(xml)) {
    xml = xml.replace(/<p:sld\b([^>]*)>/, '<p:sld$1 show="0">');
  }
  if (options.transitionXml && !xml.includes('<p:transition')) {
    if (xml.includes('<p:timing')) {
      xml = xml.replace('<p:timing', `${options.transitionXml}<p:timing`);
    } else {
      xml = xml.replace('</p:sld>', `${options.transitionXml}</p:sld>`);
    }
  }
  if (options.timingXml && !xml.includes('<p:timing')) {
    xml = xml.replace('</p:sld>', `${options.timingXml}</p:sld>`);
  }
  return xml;
}

function bytesEqual(a: Uint8Array, b: Uint8Array): boolean {
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i += 1) {
    if (a[i] !== b[i]) return false;
  }
  return true;
}

function splitPartUriForReallocation(
  partUri: string,
): { dir: string; prefix: string; ext: string } | null {
  const norm = normalizePartUri(partUri);
  const slash = norm.lastIndexOf('/');
  const dir = slash >= 0 ? norm.slice(0, slash) : '';
  const file = slash >= 0 ? norm.slice(slash + 1) : norm;
  const m = /^([A-Za-z_-]+?)(\d+)\.([A-Za-z0-9]+)$/.exec(file);
  if (!m) return null;
  return { dir, prefix: m[1]!, ext: m[3]! };
}

function defaultContentTypeForExtension(ext: string): string | undefined {
  const lower = ext.toLowerCase();
  if (lower === 'png') return 'image/png';
  if (lower === 'jpeg' || lower === 'jpg') return 'image/jpeg';
  if (lower === 'gif') return 'image/gif';
  if (lower === 'svg') return 'image/svg+xml';
  if (lower === 'xlsx') return CT_XLSX;
  if (lower === 'xml') return 'application/xml';
  if (lower === 'rels') return 'application/vnd.openxmlformats-package.relationships+xml';
  return undefined;
}

function applyThemeColorOverrides(pkg: OpcPackage, overrides: ThemeColorOverrides): void {
  const entries = Object.entries(overrides).filter(([, v]) => Boolean(v));
  if (entries.length === 0 || !pkg.hasPart('ppt/theme/theme1.xml')) return;

  const themeDoc = pkg.getMutableXmlDom('ppt/theme/theme1.xml');
  const root = themeDoc.documentElement;
  if (!root) return;
  const themeElements = findChildByLocal(root, 'themeElements');
  const clrScheme = themeElements ? findChildByLocal(themeElements, 'clrScheme') : null;
  if (!clrScheme) return;

  for (const [slotName, rawHex] of entries) {
    if (!rawHex) continue;
    const hex6 = normalizeHex6(rawHex);
    const slotEl = findChildByLocal(clrScheme, slotName);
    if (!slotEl) continue;

    while (slotEl.firstChild) {
      slotEl.removeChild(slotEl.firstChild);
    }
    const srgbEl = themeDoc.createElementNS(NS_A, 'a:srgbClr');
    srgbEl.setAttribute('val', hex6);
    slotEl.appendChild(srgbEl);
  }
}

function updateAppPropertiesCounts(
  pkg: OpcPackage,
  slideCount: number,
  notesCount: number,
  hiddenCount: number,
): void {
  if (!pkg.hasPart('docProps/app.xml')) return;
  const appDoc = pkg.getMutableXmlDom('docProps/app.xml');
  const root = appDoc.documentElement;
  if (!root) return;

  const setCount = (tagName: string, value: number): void => {
    const el = findChildByLocal(root, tagName);
    if (el) {
      el.textContent = String(value);
    }
  };
  setCount('Slides', slideCount);
  setCount('Notes', notesCount);
  setCount('HiddenSlides', hiddenCount);
}

/**
 * Assembles one or more compiled slides (or raw SVGs) into a 100% ECMA-376 valid `.pptx`
 * archive (`Uint8Array`) using `@re-ppt-master/adapter-ooxml` — ZERO Python / ZERO `python-pptx`.
 *
 * Supports speaker notes (`notesSlideN.xml`), hidden/skipped slides (`show="0"`), embedded
 * charts/workbooks/media parts, slide transitions/timing XML, `[Content_Types].xml`, and
 * theme color overrides.
 */
export function packageCompiledSlidesToPptx(
  slidesInput: readonly PackageSlideInput[],
  options?: PackageCompiledSlidesOptions,
): Uint8Array {
  // Shared deck-wide counters for raw SVG compilation so media/chart/workbook URIs never collide
  let sharedChartIdx = 0;
  let sharedChartExIdx = 0;
  let sharedWorkbookIdx = 0;
  let sharedMediaIdx = 0;

  interface PreparedSlide {
    readonly compiled: CompiledSlideResult;
    readonly notes?: string;
    readonly hidden: boolean;
    readonly transitionXml?: string;
    readonly timingXml?: string;
  }

  const prepared: PreparedSlide[] = slidesInput.map((item) => {
    if (typeof item === 'string') {
      const perSlideAllocator: NativeIdAllocator = {
        ...createDefaultNativeIdAllocator(),
        nextChartIndex: () => ++sharedChartIdx,
        nextChartExIndex: () => ++sharedChartExIdx,
        nextWorkbookIndex: () => ++sharedWorkbookIdx,
        nextMediaIndex: () => ++sharedMediaIdx,
      };
      const compiled = compileSingleSlideSvg(item, {
        allocator: perSlideAllocator,
        ...(options?.hooks !== undefined ? { hooks: options.hooks } : {}),
        ...(options?.extractBackground !== undefined
          ? { extractBackground: options.extractBackground }
          : {}),
        ...(options?.primaryLanguage !== undefined
          ? { primaryLanguage: options.primaryLanguage }
          : {}),
      });
      return { compiled, hidden: false };
    }

    if (isCompiledSlideResult(item)) {
      return { compiled: item, hidden: false };
    }

    let compiled: CompiledSlideResult;
    if (item.compiled) {
      compiled = item.compiled;
    } else if (item.svg !== undefined) {
      const perSlideAllocator: NativeIdAllocator = {
        ...createDefaultNativeIdAllocator(),
        nextChartIndex: () => ++sharedChartIdx,
        nextChartExIndex: () => ++sharedChartExIdx,
        nextWorkbookIndex: () => ++sharedWorkbookIdx,
        nextMediaIndex: () => ++sharedMediaIdx,
      };
      compiled = compileSingleSlideSvg(item.svg, {
        allocator: perSlideAllocator,
        ...(options?.hooks !== undefined ? { hooks: options.hooks } : {}),
        ...(options?.extractBackground !== undefined
          ? { extractBackground: options.extractBackground }
          : {}),
        ...(options?.primaryLanguage !== undefined
          ? { primaryLanguage: options.primaryLanguage }
          : {}),
        ...(item.hidden !== undefined ? { hidden: item.hidden } : {}),
        ...(item.transitionXml !== undefined ? { transitionXml: item.transitionXml } : {}),
        ...(item.timingXml !== undefined ? { timingXml: item.timingXml } : {}),
      });
    } else {
      throw new Error('Each slide entry must provide either `compiled` or `svg`');
    }

    return {
      compiled,
      ...(item.notes !== undefined ? { notes: item.notes } : {}),
      hidden: Boolean(item.hidden),
      ...(item.transitionXml !== undefined ? { transitionXml: item.transitionXml } : {}),
      ...(item.timingXml !== undefined ? { timingXml: item.timingXml } : {}),
    };
  });

  const firstSlide = prepared[0]?.compiled;
  const widthPt =
    options?.widthPt ?? (firstSlide && firstSlide.widthEmu > 0 ? firstSlide.widthEmu / EMU_PER_PT : 960);
  const heightPt =
    options?.heightPt ??
    (firstSlide && firstSlide.heightEmu > 0 ? firstSlide.heightEmu / EMU_PER_PT : 540);

  const blankBytes = createBlankPptxBytes({
    widthPt,
    heightPt,
    ...(options?.title !== undefined ? { title: options.title } : {}),
  });
  const pkg = OpcPackage.fromPptxBytes(blankBytes);

  if (options?.themeColors) {
    applyThemeColorOverrides(pkg, options.themeColors);
  }

  // Locate or insert <p:sldIdLst> in strict PRESENTATION_CHILD_ORDER (before <p:sldSz>)
  const presDoc = pkg.getMutableXmlDom('ppt/presentation.xml');
  const presRoot = presDoc.documentElement;
  if (!presRoot) {
    throw new Error('Blank presentation.xml missing documentElement');
  }
  let sldIdLst = findChildByLocal(presRoot, 'sldIdLst');
  if (!sldIdLst) {
    sldIdLst = presDoc.createElementNS(NS_P, 'p:sldIdLst');
    const sldSz = findChildByLocal(presRoot, 'sldSz');
    if (sldSz) {
      presRoot.insertBefore(sldIdLst, sldSz);
    } else {
      presRoot.appendChild(sldIdLst);
    }
  }

  let notesCount = 0;
  let hiddenCount = 0;

  for (let i = 0; i < prepared.length; i += 1) {
    const entry = prepared[i]!;
    const slideNum = i + 1;
    const slideUri = `ppt/slides/slide${slideNum}.xml`;

    if (entry.hidden) {
      hiddenCount += 1;
    }

    // 1. Register auxiliary package parts (remapping URI if two pre-compiled slides collided)
    const partUriRemap = new Map<string, string>();
    for (const part of entry.compiled.packageParts) {
      const origNorm = normalizePartUri(part.partUri);
      let targetUri = origNorm;
      if (pkg.hasPart(targetUri)) {
        const existingBytes = pkg.getRawBytes(targetUri);
        if (!existingBytes || !bytesEqual(existingBytes, part.bytes)) {
          const split = splitPartUriForReallocation(origNorm);
          if (split) {
            targetUri = pkg.allocatePartNumberedUri(split.dir, split.prefix, split.ext);
          }
        }
      }
      partUriRemap.set(origNorm, targetUri);

      pkg.setBinaryPart(targetUri, part.bytes);
      if (part.contentType) {
        pkg.ensureContentTypeOverride(targetUri, part.contentType);
      } else if (part.contentTypeExtDefault) {
        pkg.ensureContentTypeDefault(
          part.contentTypeExtDefault.ext,
          part.contentTypeExtDefault.contentType,
        );
      } else {
        const dot = targetUri.lastIndexOf('.');
        const ext = dot >= 0 ? targetUri.slice(dot + 1).toLowerCase() : '';
        const inferred = defaultContentTypeForExtension(ext);
        if (ext && inferred) {
          pkg.ensureContentTypeDefault(ext, inferred);
        }
      }
    }

    // 2. Register outgoing relationships for auxiliary parts (e.g. chart1.xml -> workbook1.xlsx, chartEx1.xml -> style1.xml)
    for (const part of entry.compiled.packageParts) {
      if (!part.rels || part.rels.length === 0) continue;
      const origSourceUri = normalizePartUri(part.partUri);
      const sourceUri = partUriRemap.get(origSourceUri) ?? origSourceUri;
      for (const rel of part.rels) {
        if (rel.targetMode === 'External') {
          pkg.rels.addRelationship(sourceUri, rel.typeUri, rel.target, {
            targetMode: 'External',
            preferredId: rel.rId,
          });
        } else {
          // Determine whether `rel.target` is already a package-root URI (`ppt/...`) or relative to `origSourceUri` (`../embeddings/...`, `style1.xml`)
          const normAsRoot = normalizePartUri(rel.target);
          const resolvedFromSource = resolveOpcTargetUri(origSourceUri, rel.target);
          const canonicalOrigTarget =
            partUriRemap.has(resolvedFromSource) || pkg.hasPart(resolvedFromSource)
              ? resolvedFromSource
              : normAsRoot;
          const mappedTarget = partUriRemap.get(canonicalOrigTarget) ?? canonicalOrigTarget;
          pkg.rels.addRelationship(sourceUri, rel.typeUri, mappedTarget, {
            preferredId: rel.rId,
          });
        }
      }
    }

    // 3. Write slide XML + Content Type + Layout relationship
    const finalSlideXml = injectSlideRootModifiers(entry.compiled.slideXml, {
      hidden: entry.hidden,
      ...(entry.transitionXml !== undefined ? { transitionXml: entry.transitionXml } : {}),
      ...(entry.timingXml !== undefined ? { timingXml: entry.timingXml } : {}),
    });
    pkg.setXmlPart(slideUri, finalSlideXml);
    pkg.ensureContentTypeOverride(slideUri, CT_SLIDE);

    // Reserve rId1 for slideLayout1.xml unless a custom slideRel already explicitly used rId1
    const slideRelIds = new Set(entry.compiled.slideRels.map((r) => r.rId));
    pkg.rels.addRelationship(
      slideUri,
      REL_TYPE_SLIDE_LAYOUT,
      'ppt/slideLayouts/slideLayout1.xml',
      slideRelIds.has('rId1') ? undefined : { preferredId: 'rId1' },
    );

    // 4. Register slide relationships (images, charts, hyperlinks, internal slide jumps)
    for (const rel of entry.compiled.slideRels) {
      if (rel.targetMode === 'External') {
        pkg.rels.addRelationship(slideUri, rel.typeUri, rel.targetPartOrExternalUri, {
          targetMode: 'External',
          preferredId: rel.rId,
        });
      } else {
        const normTarget = normalizePartUri(rel.targetPartOrExternalUri);
        const mappedTarget = partUriRemap.get(normTarget) ?? normTarget;
        pkg.rels.addRelationship(slideUri, rel.typeUri, mappedTarget, {
          preferredId: rel.rId,
        });
      }
    }

    // 5. Optional speaker notes (`notesSlideN.xml`) with mandatory ECMA-376 `notesMaster` link
    if (entry.notes !== undefined && entry.notes.trim().length > 0) {
      notesCount += 1;
      const notesUri = `ppt/notesSlides/notesSlide${slideNum}.xml`;
      const notesMasterUri = ensureNotesMasterPart(pkg);
      pkg.setXmlPart(notesUri, buildNotesSlideXml(entry.notes));
      pkg.ensureContentTypeOverride(notesUri, CT_NOTES_SLIDE);
      pkg.rels.addRelationship(slideUri, REL_TYPE_NOTES_SLIDE, notesUri);
      pkg.rels.addRelationship(notesUri, REL_TYPE_NOTES_MASTER, notesMasterUri);
      pkg.rels.addRelationship(notesUri, REL_TYPE_SLIDE, slideUri);
    }

    // 6. Register slide in presentation.xml + presentation.xml.rels
    const presRId = pkg.rels.addRelationship('ppt/presentation.xml', REL_TYPE_SLIDE, slideUri);
    const sldNumericId = pkg.allocateSlideNumericId();
    const sldIdEl = presDoc.createElementNS(NS_P, 'p:sldId');
    sldIdEl.setAttribute('id', String(sldNumericId));
    sldIdEl.setAttributeNS(NS_R, 'r:id', presRId);
    sldIdLst.appendChild(sldIdEl);
  }

  updateAppPropertiesCounts(pkg, prepared.length, notesCount, hiddenCount);
  return pkg.toPptxBytes();
}
