import type { Document, Element } from '@xmldom/xmldom';
import { detectImageFormatFromBytes, sniffImageDimensions } from './image-utils.js';
import { basenamePosix, normalizePartUri, type OpcPackage } from './opc-package.js';
import {
  buildChartWorkbookXlsxBytes,
  columnIndexToExcelLetter,
} from './xlsx-writer.js';
import {
  createAEl,
  createNsElement,
  createPEl,
  docRoot,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  insertChildInOrder,
  localNameOf,
  NS_A,
  NS_C,
  NS_CX,
  NS_MC,
  NS_P,
  NS_R,
} from './xml-utils.js';

const NS_P14 = 'http://schemas.microsoft.com/office/powerpoint/2010/main';
const NS_P159 = 'http://schemas.microsoft.com/office/powerpoint/2015/09/main';
const REL_TYPE_CHART =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const REL_TYPE_CHARTEX = 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
const REL_TYPE_PACKAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package';
const REL_TYPE_DIAGRAM_DATA =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData';
const REL_TYPE_DIAGRAM_DRAWING =
  'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';

const SLD_CHILD_ORDER = ['cSld', 'clrMapOvr', 'transition', 'timing', 'extLst'] as const;

export interface SlideTransitionFallbackParams {
  /** 0-based slide indices to update; omit to apply to all slides. */
  readonly pages?: readonly number[];
  /** Transition effect name (e.g. morph, fade, push, wipe, split, cut, cover, uncover, zoom, dissolve, none). */
  readonly effect: string;
  /** Transition duration in seconds (default 0.7 for morph, 0.5 otherwise). */
  readonly durationSec?: number;
  /** Direction for directional transitions (l, r, u, d, lu, ru, ld, rd). */
  readonly direction?: string;
  /** Whether clicking advances the slide (default true). */
  readonly advanceOnClick?: boolean;
  /** Optional auto-advance timer in seconds. */
  readonly advanceAfterSec?: number;
  /** Morph matching mode (`byObject` | `byWord` | `byChar`), default `byObject`. */
  readonly morphOption?: 'byObject' | 'byWord' | 'byChar';
}

export interface SlideTransitionFallbackResult {
  readonly touchedSlideIndices: readonly number[];
  readonly effect: string;
  readonly durationMs: number;
}

export interface ChartSeriesUpdateInput {
  readonly name?: string;
  readonly values: readonly number[];
  readonly xValues?: readonly number[];
}

export interface UpdateChartDataFallbackParams {
  /** Optional 0-based slide index containing the chart (auto-detected if omitted). */
  readonly slideIndex?: number;
  /** Optional SlideTree element ID, graphicFrame name, or chart part URI (e.g. `chart1.xml`). */
  readonly chartId?: string;
  /** Optional updated chart title. */
  readonly title?: string;
  /** Optional updated category labels. */
  readonly categories?: readonly string[];
  /** Updated series values (and optional names / xValues). */
  readonly series: readonly ChartSeriesUpdateInput[];
}

export interface UpdateChartDataFallbackResult {
  readonly slideIndex: number;
  readonly chartPartUri: string;
  readonly workbookPartUri?: string;
  readonly updatedSeriesCount: number;
  readonly categoryCount: number;
  readonly chartFlavor: 'classic' | 'chartex';
}

export interface UpdateSmartArtTextFallbackParams {
  /** Optional 0-based slide index (auto-scans all slides if omitted). */
  readonly slideIndex?: number;
  /** Optional exact/substring replacement map applied to SmartArt text runs. */
  readonly replacements?: Readonly<Record<string, string>>;
  /** Optional positional node texts replacing non-empty SmartArt node paragraphs in order. */
  readonly nodeTexts?: readonly string[];
}

export interface UpdateSmartArtTextFallbackResult {
  readonly updatedDiagramParts: readonly string[];
  readonly updatedDrawingParts: readonly string[];
  readonly nodesUpdated: number;
}

export interface ExtractedMediaAsset {
  readonly partUri: string;
  readonly fileName: string;
  readonly mimeType: string;
  readonly byteLength: number;
  readonly widthPx?: number;
  readonly heightPx?: number;
  readonly bytes: Uint8Array;
}

const MIME_BY_EXT: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  mp4: 'video/mp4',
  m4v: 'video/mp4',
  mov: 'video/quicktime',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
};

const VALID_DIRECTIONS = new Set(['l', 'r', 'u', 'd', 'lu', 'ru', 'ld', 'rd']);

const STANDARD_TRANSITION_TAGS: Readonly<Record<string, { tag: string; dirAttr?: boolean; orientAttr?: boolean }>> = {
  fade: { tag: 'fade' },
  cut: { tag: 'cut' },
  push: { tag: 'push', dirAttr: true },
  wipe: { tag: 'wipe', dirAttr: true },
  pull: { tag: 'pull', dirAttr: true },
  cover: { tag: 'cover', dirAttr: true },
  uncover: { tag: 'pull', dirAttr: true },
  split: { tag: 'split', orientAttr: true },
  blinds: { tag: 'blinds', orientAttr: true },
  checker: { tag: 'checker', orientAttr: true },
  comb: { tag: 'comb', orientAttr: true },
  randombar: { tag: 'randomBar', orientAttr: true },
  dissolve: { tag: 'dissolve' },
  zoom: { tag: 'zoom' },
  circle: { tag: 'circle' },
  diamond: { tag: 'diamond' },
  plus: { tag: 'plus' },
  wedge: { tag: 'wedge' },
  wheel: { tag: 'wheel' },
  strips: { tag: 'strips', dirAttr: true },
  newsflash: { tag: 'newsflash' },
  random: { tag: 'random' },
};

function listOrderedSlidePartUris(pkg: OpcPackage): string[] {
  const ordered: string[] = [];
  if (pkg.hasPart('ppt/presentation.xml')) {
    const presDoc = pkg.readXmlDom('ppt/presentation.xml');
    const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
    for (const sldIdEl of findDirectChildren(sldIdLst, 'sldId')) {
      const rId = getAttr(sldIdEl, 'id', NS_R);
      if (!rId) continue;
      const rel = pkg.rels.getRelationshipById('ppt/presentation.xml', rId);
      if (rel && rel.targetMode !== 'External' && pkg.hasPart(rel.resolvedTarget)) {
        ordered.push(rel.resolvedTarget);
      }
    }
  }
  return ordered;
}

function durationSecToSpd(durationSec: number): 'fast' | 'med' | 'slow' {
  if (durationSec <= 0.45) return 'fast';
  if (durationSec >= 1.1) return 'slow';
  return 'med';
}

function removeExistingTransitions(sldRoot: Element): void {
  for (const child of findDirectChildren(sldRoot)) {
    const ln = localNameOf(child);
    if (ln === 'transition') {
      sldRoot.removeChild(child);
    } else if (ln === 'AlternateContent') {
      if (findDescendants(child, 'transition').length > 0) {
        sldRoot.removeChild(child);
      }
    }
  }
}

function ensureNamespaceAttr(root: Element, prefix: string, uri: string): void {
  const attrName = `xmlns:${prefix}`;
  if (!root.hasAttribute(attrName)) {
    root.setAttributeNS('http://www.w3.org/2000/xmlns/', attrName, uri);
  }
}

function createTransitionElement(
  doc: Document,
  effectLower: string,
  durationMs: number,
  spd: 'fast' | 'med' | 'slow',
  params: SlideTransitionFallbackParams,
): Element {
  const setCommonAttrs = (trEl: Element): void => {
    trEl.setAttribute('spd', spd);
    trEl.setAttributeNS(NS_P14, 'p14:dur', String(durationMs));
    if (params.advanceOnClick === false) {
      trEl.setAttribute('advClick', '0');
    }
    if (params.advanceAfterSec !== undefined && params.advanceAfterSec >= 0) {
      trEl.setAttribute('advTm', String(Math.round(params.advanceAfterSec * 1000)));
    }
  };

  const root = docRoot(doc);
  ensureNamespaceAttr(root, 'p14', NS_P14);

  if (effectLower === 'morph') {
    ensureNamespaceAttr(root, 'mc', NS_MC);
    const ac = createNsElement(doc, NS_MC, 'mc:AlternateContent');
    const choice = createNsElement(doc, NS_MC, 'mc:Choice');
    choice.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:p159', NS_P159);
    choice.setAttribute('Requires', 'p159');

    const trMorph = createPEl(doc, 'transition');
    setCommonAttrs(trMorph);
    const morphEl = createNsElement(doc, NS_P159, 'p159:morph');
    morphEl.setAttribute('option', params.morphOption ?? 'byObject');
    trMorph.appendChild(morphEl);
    choice.appendChild(trMorph);
    ac.appendChild(choice);

    const fallback = createNsElement(doc, NS_MC, 'mc:Fallback');
    const trFallback = createPEl(doc, 'transition');
    setCommonAttrs(trFallback);
    trFallback.appendChild(createPEl(doc, 'fade'));
    fallback.appendChild(trFallback);
    ac.appendChild(fallback);
    return ac;
  }

  const spec = STANDARD_TRANSITION_TAGS[effectLower] ?? STANDARD_TRANSITION_TAGS.fade!;
  const trEl = createPEl(doc, 'transition');
  setCommonAttrs(trEl);
  const effEl = createPEl(doc, spec.tag);
  if (spec.dirAttr) {
    const dir = params.direction?.toLowerCase();
    effEl.setAttribute('dir', dir && VALID_DIRECTIONS.has(dir) ? dir : 'l');
  }
  if (spec.orientAttr) {
    const dir = params.direction?.toLowerCase();
    effEl.setAttribute('orient', dir === 'v' || dir === 'vert' ? 'vert' : 'horz');
  }
  trEl.appendChild(effEl);
  return trEl;
}

/**
 * Losslessly applies or removes OOXML `<p:transition>` (including Office 365 `<p159:morph>`
 * wrapped in `<mc:AlternateContent>`) on selected slides without touching unselected slides.
 */
export function applySlideTransitionsToPackage(
  pkg: OpcPackage,
  params: SlideTransitionFallbackParams,
): SlideTransitionFallbackResult {
  const slideUris = listOrderedSlidePartUris(pkg);
  if (slideUris.length === 0) {
    throw new Error('Presentation contains no slides to update transitions on.');
  }

  const effectLower = (params.effect ?? '').trim().toLowerCase();
  if (!effectLower) {
    throw new Error('update_slide_transition requires a non-empty `effect` (e.g. "morph", "fade", "push", "none").');
  }

  const isSupported =
    effectLower === 'none' ||
    effectLower === 'morph' ||
    Object.prototype.hasOwnProperty.call(STANDARD_TRANSITION_TAGS, effectLower);
  if (!isSupported) {
    const supported = ['morph', 'none', ...Object.keys(STANDARD_TRANSITION_TAGS)].join(', ');
    throw new Error(`Unsupported transition effect "${params.effect}". Supported: ${supported}.`);
  }

  const targetIndices =
    params.pages && params.pages.length > 0
      ? [...new Set(params.pages)]
      : slideUris.map((_, idx) => idx);

  for (const idx of targetIndices) {
    if (!Number.isInteger(idx) || idx < 0 || idx >= slideUris.length) {
      throw new RangeError(
        `Transition target page index ${String(idx)} out of bounds (0..${slideUris.length - 1}).`,
      );
    }
  }

  const defaultDur = effectLower === 'morph' ? 0.75 : 0.5;
  const durationSec =
    params.durationSec !== undefined && Number.isFinite(params.durationSec) && params.durationSec > 0
      ? params.durationSec
      : defaultDur;
  const durationMs = Math.max(100, Math.round(durationSec * 1000));
  const spd = durationSecToSpd(durationSec);

  for (const idx of targetIndices) {
    const slideUri = slideUris[idx]!;
    const slideDoc = pkg.getMutableXmlDom(slideUri);
    const sldRoot = docRoot(slideDoc);
    removeExistingTransitions(sldRoot);

    if (effectLower !== 'none') {
      const transitionNode = createTransitionElement(slideDoc, effectLower, durationMs, spd, params);
      // Place directly before <p:timing> or <p:extLst> according to ECMA-376 CT_Slide sequence
      const timing = findDirectChild(sldRoot, 'timing');
      const extLst = findDirectChild(sldRoot, 'extLst');
      if (localNameOf(transitionNode) === 'transition') {
        insertChildInOrder(sldRoot, transitionNode, SLD_CHILD_ORDER);
      } else if (timing) {
        sldRoot.insertBefore(transitionNode, timing);
      } else if (extLst) {
        sldRoot.insertBefore(transitionNode, extLst);
      } else {
        sldRoot.appendChild(transitionNode);
      }
    }
  }

  return {
    touchedSlideIndices: targetIndices,
    effect: effectLower,
    durationMs,
  };
}

function createCEl(doc: Document, local: string): Element {
  return createNsElement(doc, NS_C, `c:${local}`);
}

function clearChildren(el: Element): void {
  while (el.firstChild) {
    el.removeChild(el.firstChild);
  }
}

function writeStringCache(doc: Document, parentStrRef: Element, formula: string, values: readonly string[]): void {
  let fEl = findDirectChild(parentStrRef, 'f');
  if (!fEl) {
    fEl = createCEl(doc, 'f');
    parentStrRef.insertBefore(fEl, parentStrRef.firstChild);
  }
  fEl.textContent = formula;

  let cache = findDirectChild(parentStrRef, 'strCache');
  if (!cache) {
    cache = createCEl(doc, 'strCache');
    parentStrRef.appendChild(cache);
  }
  clearChildren(cache);

  const ptCount = createCEl(doc, 'ptCount');
  ptCount.setAttribute('val', String(values.length));
  cache.appendChild(ptCount);

  values.forEach((val, idx) => {
    const pt = createCEl(doc, 'pt');
    pt.setAttribute('idx', String(idx));
    const v = createCEl(doc, 'v');
    v.textContent = val;
    pt.appendChild(v);
    cache!.appendChild(pt);
  });
}

function writeNumCache(doc: Document, parentNumRef: Element, formula: string, values: readonly number[]): void {
  let fEl = findDirectChild(parentNumRef, 'f');
  if (!fEl) {
    fEl = createCEl(doc, 'f');
    parentNumRef.insertBefore(fEl, parentNumRef.firstChild);
  }
  fEl.textContent = formula;

  const existingCache = findDirectChild(parentNumRef, 'numCache');
  const prevFmtCode = existingCache
    ? findDirectChild(existingCache, 'formatCode')?.textContent ?? 'General'
    : 'General';

  let cache = existingCache;
  if (!cache) {
    cache = createCEl(doc, 'numCache');
    parentNumRef.appendChild(cache);
  }
  clearChildren(cache);

  const fmtCode = createCEl(doc, 'formatCode');
  fmtCode.textContent = prevFmtCode;
  cache.appendChild(fmtCode);

  const ptCount = createCEl(doc, 'ptCount');
  ptCount.setAttribute('val', String(values.length));
  cache.appendChild(ptCount);

  values.forEach((val, idx) => {
    const pt = createCEl(doc, 'pt');
    pt.setAttribute('idx', String(idx));
    const v = createCEl(doc, 'v');
    v.textContent = String(val);
    pt.appendChild(v);
    cache!.appendChild(pt);
  });
}

function locateTargetChart(
  pkg: OpcPackage,
  params: UpdateChartDataFallbackParams,
): { slideIndex: number; chartPartUri: string; chartFlavor: 'classic' | 'chartex' } {
  const slideUris = listOrderedSlidePartUris(pkg);
  const searchIndices =
    params.slideIndex !== undefined ? [params.slideIndex] : slideUris.map((_, i) => i);

  for (const sIdx of searchIndices) {
    const slideUri = slideUris[sIdx];
    if (!slideUri) {
      throw new RangeError(`Chart slideIndex ${String(sIdx)} out of bounds.`);
    }
    const rels = pkg.rels.listRelationships(slideUri);
    const chartRels = rels.filter(
      (r) =>
        r.targetMode !== 'External' &&
        (r.typeUri === REL_TYPE_CHART || r.typeUri === REL_TYPE_CHARTEX) &&
        pkg.hasPart(r.resolvedTarget),
    );
    if (chartRels.length === 0) continue;

    if (!params.chartId) {
      const first = chartRels[0]!;
      return {
        slideIndex: sIdx,
        chartPartUri: first.resolvedTarget,
        chartFlavor: first.typeUri === REL_TYPE_CHARTEX ? 'chartex' : 'classic',
      };
    }

    const wanted = params.chartId.trim();
    // Match by part URI or basename directly
    const directRel = chartRels.find(
      (r) =>
        r.resolvedTarget === normalizePartUri(wanted) ||
        basenamePosix(r.resolvedTarget).toLowerCase() === wanted.toLowerCase(),
    );
    if (directRel) {
      return {
        slideIndex: sIdx,
        chartPartUri: directRel.resolvedTarget,
        chartFlavor: directRel.typeUri === REL_TYPE_CHARTEX ? 'chartex' : 'classic',
      };
    }

    // Match via slide's <p:graphicFrame> cNvPr id/name or canonical SlideTree ID (pNNN_sM)
    const slideDoc = pkg.readXmlDom(slideUri);
    const idSuffixMatch = /_s(\d+)$/.exec(wanted);
    const wantedCNvPrId = idSuffixMatch ? Number.parseInt(idSuffixMatch[1]!, 10) : undefined;

    for (const gf of findDescendants(slideDoc.documentElement, 'graphicFrame')) {
      const nv = findDirectChild(gf, 'nvGraphicFramePr');
      const cNvPr = findDirectChild(nv, 'cNvPr');
      const cId = Number.parseInt(getAttr(cNvPr, 'id') ?? '', 10);
      const cName = getAttr(cNvPr, 'name') ?? '';
      const matchedNode =
        (wantedCNvPrId !== undefined && cId === wantedCNvPrId) ||
        cName.toLowerCase() === wanted.toLowerCase();
      if (!matchedNode) continue;

      const chartRefEl =
        findDescendants(gf, 'chart')[0] ??
        findDescendants(gf, 'chartSpace')[0];
      const rId = getAttr(chartRefEl, 'id', NS_R);
      if (rId) {
        const hitRel = chartRels.find((r) => r.rId === rId);
        if (hitRel) {
          return {
            slideIndex: sIdx,
            chartPartUri: hitRel.resolvedTarget,
            chartFlavor: hitRel.typeUri === REL_TYPE_CHARTEX ? 'chartex' : 'classic',
          };
        }
      }
    }
  }

  throw new Error(
    `No native chart found${params.slideIndex !== undefined ? ` on slide ${params.slideIndex}` : ''}${params.chartId ? ` matching "${params.chartId}"` : ''}.`,
  );
}

/**
 * Hot-updates native chart XML (`<c:chartSpace>` or `<cx:chartSpace>`) AND synchronizes
 * its linked embedded Excel `.xlsx` workbook (`ppt/embeddings/*.xlsx`) in-place without
 * disturbing chart styling or any untouched slides.
 */
export function updateNativeChartDataInPackage(
  pkg: OpcPackage,
  params: UpdateChartDataFallbackParams,
): UpdateChartDataFallbackResult {
  if (!Array.isArray(params.series) || params.series.length === 0) {
    throw new Error('update_chart_data requires a non-empty `series` array.');
  }

  const target = locateTargetChart(pkg, params);
  const chartDoc = pkg.getMutableXmlDom(target.chartPartUri);
  const chartRoot = docRoot(chartDoc);

  let effectiveCategories = params.categories ? [...params.categories] : [];
  const normalizedSeries: Array<{ name: string; values: number[]; xValues?: number[] }> = [];
  let isXyMode = false;

  if (target.chartFlavor === 'classic') {
    if (params.title !== undefined) {
      const titleEl = findDescendants(chartRoot, 'title')[0];
      if (titleEl) {
        const tNodes = findDescendants(titleEl, 't');
        if (tNodes.length > 0) {
          tNodes[0]!.textContent = params.title;
          for (let i = 1; i < tNodes.length; i += 1) {
            tNodes[i]!.textContent = '';
          }
        }
      }
    }

    const serNodes = findDescendants(chartRoot, 'ser');
    if (serNodes.length === 0) {
      throw new Error(`Chart part "${target.chartPartUri}" contains no <c:ser> elements.`);
    }

    // Infer existing categories if caller omitted them
    if (effectiveCategories.length === 0) {
      const existingCatPts = findDescendants(findDirectChild(serNodes[0], 'cat'), 'pt');
      effectiveCategories = existingCatPts.map(
        (pt, idx) => findDirectChild(pt, 'v')?.textContent ?? `Cat ${idx + 1}`,
      );
    }

    const updateCount = Math.min(serNodes.length, params.series.length);
    for (let sIdx = 0; sIdx < updateCount; sIdx += 1) {
      const serEl = serNodes[sIdx]!;
      const patch: ChartSeriesUpdateInput = params.series[sIdx]!;
      const colLetter = columnIndexToExcelLetter(sIdx + 1);
      const endRow = Math.max(2, patch.values.length + 1);

      // Update series name
      let seriesName = patch.name;
      const txEl = findDirectChild(serEl, 'tx');
      if (seriesName !== undefined) {
        if (txEl) {
          const strRef = findDirectChild(txEl, 'strRef');
          if (strRef) {
            writeStringCache(chartDoc, strRef, `Sheet1!$${colLetter}$1`, [seriesName]);
          } else {
            const vEl = findDirectChild(txEl, 'v');
            if (vEl) {
              vEl.textContent = seriesName;
            }
          }
        }
      } else {
        const existingName =
          findDescendants(txEl, 'v')[0]?.textContent?.trim() || `Series ${sIdx + 1}`;
        seriesName = existingName;
      }

      const xValEl = findDirectChild(serEl, 'xVal');
      const yValEl = findDirectChild(serEl, 'yVal');
      if (xValEl && yValEl) {
        isXyMode = true;
        const xCol = columnIndexToExcelLetter(sIdx * 2);
        const yCol = columnIndexToExcelLetter(sIdx * 2 + 1);
        const xVals = patch.xValues ?? patch.values.map((_: number, idx: number) => idx + 1);

        let xNumRef = findDirectChild(xValEl, 'numRef');
        if (!xNumRef) {
          clearChildren(xValEl);
          xNumRef = createCEl(chartDoc, 'numRef');
          xValEl.appendChild(xNumRef);
        }
        writeNumCache(chartDoc, xNumRef, `Sheet1!$${xCol}$2:$${xCol}$${endRow}`, xVals);

        let yNumRef = findDirectChild(yValEl, 'numRef');
        if (!yNumRef) {
          clearChildren(yValEl);
          yNumRef = createCEl(chartDoc, 'numRef');
          yValEl.appendChild(yNumRef);
        }
        writeNumCache(chartDoc, yNumRef, `Sheet1!$${yCol}$2:$${yCol}$${endRow}`, patch.values);

        normalizedSeries.push({ name: seriesName, values: [...patch.values], xValues: [...xVals] });
      } else {
        // Standard category + value series
        const catEl = findDirectChild(serEl, 'cat');
        if (catEl && effectiveCategories.length > 0) {
          const catEndRow = effectiveCategories.length + 1;
          let strRef = findDirectChild(catEl, 'strRef');
          if (!strRef) {
            clearChildren(catEl);
            strRef = createCEl(chartDoc, 'strRef');
            catEl.appendChild(strRef);
          }
          writeStringCache(chartDoc, strRef, `Sheet1!$A$2:$A$${catEndRow}`, effectiveCategories);
        }

        const valEl = findDirectChild(serEl, 'val');
        if (valEl) {
          let numRef = findDirectChild(valEl, 'numRef');
          if (!numRef) {
            clearChildren(valEl);
            numRef = createCEl(chartDoc, 'numRef');
            valEl.appendChild(numRef);
          }
          writeNumCache(chartDoc, numRef, `Sheet1!$${colLetter}$2:$${colLetter}$${endRow}`, patch.values);
        }

        normalizedSeries.push({ name: seriesName, values: [...patch.values] });
      }
    }
  } else {
    // ChartEx (<cx:chartSpace>)
    const dataNodes = findDescendants(chartRoot, 'data');
    if (params.title !== undefined) {
      const txNodes = findDescendants(findDescendants(chartRoot, 'title')[0], 't');
      if (txNodes.length > 0) {
        txNodes[0]!.textContent = params.title;
      }
    }
    const updateCount = Math.min(dataNodes.length, params.series.length);
    for (let sIdx = 0; sIdx < updateCount; sIdx += 1) {
      const dataEl = dataNodes[sIdx]!;
      const patch: ChartSeriesUpdateInput = params.series[sIdx]!;
      const seriesName = patch.name ?? `Series ${sIdx + 1}`;
      const colLetter = columnIndexToExcelLetter(sIdx + 1);
      const endRow = Math.max(2, patch.values.length + 1);

      const strDim = findDirectChild(dataEl, 'strDim');
      if (strDim && effectiveCategories.length > 0) {
        const fEl = findDirectChild(strDim, 'f');
        if (fEl) fEl.textContent = `Sheet1!$A$2:$A$${effectiveCategories.length + 1}`;
        let lvl = findDirectChild(strDim, 'lvl');
        if (!lvl) {
          lvl = createNsElement(chartDoc, NS_CX, 'cx:lvl');
          strDim.appendChild(lvl);
        }
        clearChildren(lvl);
        lvl.setAttribute('ptCount', String(effectiveCategories.length));
        effectiveCategories.forEach((cat, idx) => {
          const pt = createNsElement(chartDoc, NS_CX, 'cx:pt');
          pt.setAttribute('idx', String(idx));
          pt.textContent = cat;
          lvl!.appendChild(pt);
        });
      }

      const numDim = findDirectChild(dataEl, 'numDim');
      if (numDim) {
        const fEl = findDirectChild(numDim, 'f');
        if (fEl) fEl.textContent = `Sheet1!$${colLetter}$2:$${colLetter}$${endRow}`;
        let lvl = findDirectChild(numDim, 'lvl');
        if (!lvl) {
          lvl = createNsElement(chartDoc, NS_CX, 'cx:lvl');
          numDim.appendChild(lvl);
        }
        clearChildren(lvl);
        lvl.setAttribute('ptCount', String(patch.values.length));
        patch.values.forEach((val: number, idx: number) => {
          const pt = createNsElement(chartDoc, NS_CX, 'cx:pt');
          pt.setAttribute('idx', String(idx));
          pt.textContent = String(val);
          lvl!.appendChild(pt);
        });
      }
      normalizedSeries.push({ name: seriesName, values: [...patch.values] });
    }
  }

  // Synchronize embedded .xlsx workbook linked from chart.xml.rels
  let workbookPartUri: string | undefined;
  const chartRels = pkg.rels.listRelationships(target.chartPartUri);
  const workbookRel = chartRels.find(
    (r) =>
      r.targetMode !== 'External' &&
      (r.typeUri === REL_TYPE_PACKAGE || r.resolvedTarget.toLowerCase().endsWith('.xlsx')) &&
      pkg.hasPart(r.resolvedTarget),
  );
  if (workbookRel) {
    workbookPartUri = workbookRel.resolvedTarget;
    const xlsxBytes = buildChartWorkbookXlsxBytes({
      categories: effectiveCategories,
      series: normalizedSeries,
      xyMode: isXyMode,
    });
    pkg.setBinaryPart(workbookPartUri, xlsxBytes);
  }

  return {
    slideIndex: target.slideIndex,
    chartPartUri: target.chartPartUri,
    ...(workbookPartUri ? { workbookPartUri } : {}),
    updatedSeriesCount: normalizedSeries.length,
    categoryCount: effectiveCategories.length,
    chartFlavor: target.chartFlavor,
  };
}

/**
 * Losslessly updates text nodes inside native SmartArt (`ppt/diagrams/data*.xml` and paired
 * `ppt/diagrams/drawing*.xml`) without exploding SmartArt into flat shapes.
 */
export function updateSmartArtTextInPackage(
  pkg: OpcPackage,
  params: UpdateSmartArtTextFallbackParams,
): UpdateSmartArtTextFallbackResult {
  const hasReplacements =
    params.replacements !== undefined && Object.keys(params.replacements).length > 0;
  const hasNodeTexts = Array.isArray(params.nodeTexts) && params.nodeTexts.length > 0;
  if (!hasReplacements && !hasNodeTexts) {
    throw new Error('update_smartart_text requires `replacements` or `nodeTexts`.');
  }

  const diagramDataParts = new Set<string>();
  const diagramDrawingParts = new Set<string>();

  if (params.slideIndex !== undefined) {
    const slideUris = listOrderedSlidePartUris(pkg);
    const slideUri = slideUris[params.slideIndex];
    if (!slideUri) {
      throw new RangeError(`SmartArt slideIndex ${String(params.slideIndex)} out of bounds.`);
    }
    for (const rel of pkg.rels.listRelationships(slideUri)) {
      if (rel.targetMode === 'External' || !pkg.hasPart(rel.resolvedTarget)) continue;
      if (rel.typeUri === REL_TYPE_DIAGRAM_DATA || /^ppt\/diagrams\/data\d+\.xml$/i.test(rel.resolvedTarget)) {
        diagramDataParts.add(rel.resolvedTarget);
      } else if (
        rel.typeUri === REL_TYPE_DIAGRAM_DRAWING ||
        /^ppt\/diagrams\/drawing\d+\.xml$/i.test(rel.resolvedTarget)
      ) {
        diagramDrawingParts.add(rel.resolvedTarget);
      }
    }
  } else {
    for (const uri of pkg.listPartUris()) {
      if (/^ppt\/diagrams\/data\d+\.xml$/i.test(uri)) {
        diagramDataParts.add(uri);
      } else if (/^ppt\/diagrams\/drawing\d+\.xml$/i.test(uri)) {
        diagramDrawingParts.add(uri);
      }
    }
  }

  if (diagramDataParts.size === 0 && diagramDrawingParts.size === 0) {
    throw new Error('No SmartArt diagram parts (`ppt/diagrams/data*.xml`) found in presentation.');
  }

  const applyToTextNodes = (partUri: string, isDataModel: boolean): number => {
    const doc = pkg.readXmlDom(partUri);
    const textContainers = isDataModel
      ? findDescendants(doc.documentElement, 'pt')
          .map((pt) => findDirectChild(pt, 't'))
          .filter((t): t is Element => t !== null)
      : findDescendants(doc.documentElement, 'txBody');

    let updated = 0;
    let nodeCursor = 0;

    for (const container of textContainers) {
      const aTNodes = findDescendants(container, 't').filter((n) => n.namespaceURI === NS_A || n.nodeName === 'a:t');
      if (aTNodes.length === 0) continue;

      const joined = aTNodes.map((n) => n.textContent ?? '').join('');
      if (joined.trim().length === 0) continue;

      let nextText = joined;
      if (hasNodeTexts && nodeCursor < params.nodeTexts!.length) {
        nextText = params.nodeTexts![nodeCursor]!;
        nodeCursor += 1;
      }
      if (hasReplacements) {
        for (const [findStr, replStr] of Object.entries(params.replacements!)) {
          if (findStr.length > 0 && nextText.includes(findStr)) {
            nextText = nextText.split(findStr).join(replStr);
          }
        }
      }

      if (nextText !== joined) {
        pkg.markDirty(partUri);
        aTNodes[0]!.textContent = nextText;
        for (let i = 1; i < aTNodes.length; i += 1) {
          aTNodes[i]!.textContent = '';
        }
        updated += 1;
      }
    }

    // Fallback when diagram data stores bare <a:t> without nested <dgm:t> wrapper
    if (updated === 0 && isDataModel && hasReplacements) {
      const allAT = findDescendants(doc.documentElement, 't').filter(
        (n) => n.namespaceURI === NS_A || n.nodeName === 'a:t',
      );
      for (const tNode of allAT) {
        let cur = tNode.textContent ?? '';
        let changed = false;
        for (const [findStr, replStr] of Object.entries(params.replacements!)) {
          if (findStr.length > 0 && cur.includes(findStr)) {
            cur = cur.split(findStr).join(replStr);
            changed = true;
          }
        }
        if (changed) {
          pkg.markDirty(partUri);
          tNode.textContent = cur;
          updated += 1;
        }
      }
    }

    return updated;
  };

  let totalNodesUpdated = 0;
  const touchedData: string[] = [];
  const touchedDrawings: string[] = [];

  for (const dataUri of diagramDataParts) {
    const c = applyToTextNodes(dataUri, true);
    if (c > 0) {
      touchedData.push(dataUri);
      totalNodesUpdated += c;
    }
  }
  for (const drawUri of diagramDrawingParts) {
    const c = applyToTextNodes(drawUri, false);
    if (c > 0) {
      touchedDrawings.push(drawUri);
      totalNodesUpdated += c;
    }
  }

  return {
    updatedDiagramParts: touchedData,
    updatedDrawingParts: touchedDrawings,
    nodesUpdated: totalNodesUpdated,
  };
}

/**
 * Extracts all embedded media files (`ppt/media/*`) losslessly from an `OpcPackage`.
 */
export function extractMediaFromPackage(pkg: OpcPackage): ExtractedMediaAsset[] {
  const mediaUris = pkg
    .listPartUris()
    .filter((u) => /^ppt\/media\/.+/i.test(u))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

  const assets: ExtractedMediaAsset[] = [];
  for (const partUri of mediaUris) {
    const raw = pkg.getRawBytes(partUri);
    if (!raw) continue;
    const fileName = basenamePosix(partUri);
    const dot = fileName.lastIndexOf('.');
    const ext = dot >= 0 ? fileName.slice(dot + 1).toLowerCase() : '';
    const detected = detectImageFormatFromBytes(raw);
    const mimeType =
      detected?.mimeType || MIME_BY_EXT[ext] || 'application/octet-stream';
    const dims = sniffImageDimensions(raw);
    assets.push({
      partUri,
      fileName,
      mimeType,
      byteLength: raw.byteLength,
      ...(dims ? { widthPx: dims.width, heightPx: dims.height } : {}),
      bytes: new Uint8Array(raw),
    });
  }
  return assets;
}

export function createParagraphWithText(doc: Document, text: string): Element {
  const p = createAEl(doc, 'p');
  const r = createAEl(doc, 'r');
  const t = createAEl(doc, 't');
  t.textContent = text;
  r.appendChild(t);
  p.appendChild(r);
  return p;
}
