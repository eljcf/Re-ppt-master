import { existsSync, readFileSync } from 'node:fs';
import { extname } from 'node:path';
import type { Document, Element, Node } from '@xmldom/xmldom';
import type {
  ArrowStyleName,
  BoundsPt,
  DashStyleName,
  ListPresetName,
  ParagraphStylePatch,
  PredefinedLayoutName,
  PresentationInitState,
  ScriptMutation,
  SlideInitState,
  TextStylePatch,
} from '@re-ppt-master/script-api';
import {
  buildBlankSlideXml,
  buildNotesSlideXml,
  TRANSPARENT_1X1_PNG_BYTES,
} from './blank-pptx.js';
import type { OoxmlRelationshipEntry } from './adapter.js';
import {
  computeCenterCropSrcRect,
  detectImageFormatFromBytes,
  sniffImageDimensions,
} from './image-utils.js';
import { normalizePartUri, ownerPartUriForRels, type OpcPackage } from './opc-package.js';
import {
  buildSlideElementIdMap,
  computeParentAffineTransformForDomNode,
  inverseProjectGlobalPtToLocalEmu,
  parseDrawableElementDom,
  parseOpcPackageToSnapshot,
  parseSlideFromPackage,
  projectLocalEmuToGlobalPt,
  type SlideElementParseEnv,
} from './snapshot-parser.js';
import { DeckInheritanceResolver } from './theme-and-inheritance.js';
import { boundsPtToEmu, type OoxmlBoundsEmu, ptToEmu } from './units.js';
import {
  appendChildEl,
  ARROW_STYLE_TO_OOXML,
  BLIPFILL_CHILD_ORDER,
  CNVCXNSPPR_CHILD_ORDER,
  CONTENT_ALIGN_TO_ANCHOR,
  createAEl,
  createPEl,
  CSLD_CHILD_ORDER,
  CT_NOTES_SLIDE,
  CT_SLIDE,
  DASH_STYLE_TO_OOXML,
  docRoot,
  DRAWABLE_SPTREE_NAMES,
  encodeUtf8,
  escapeXmlAttr,
  escapeXmlText,
  FILL_NODE_NAMES,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getIntAttr,
  insertBeforeEl,
  insertChildInOrder,
  isElementNode,
  lineCategoryToPrst,
  LN_CHILD_ORDER,
  localNameOf,
  NS_A,
  NS_P,
  NS_R,
  PARA_ALIGN_TO_ALGN,
  parseXmlDom,
  PPR_CHILD_ORDER,
  PRESENTATION_CHILD_ORDER,
  REL_TYPE_IMAGE,
  REL_TYPE_NOTES_MASTER,
  REL_TYPE_NOTES_SLIDE,
  REL_TYPE_SLIDE,
  REL_TYPE_SLIDE_LAYOUT,
  removeChildrenByLocalNames,
  RPR_CHILD_ORDER,
  setRAttr,
  SHAPE_TYPE_TO_PRST,
  SPPR_CHILD_ORDER,
  TC_CHILD_ORDER,
  TCPR_CHILD_ORDER,
  THEME_COLOR_TO_SCHEME,
} from './xml-utils.js';

export type OoxmlResourceResolver = (uri: string) => Uint8Array;

interface ElementHandleRecord {
  canonicalSlideId: string;
  cNvPrId: number;
  canonicalElementId: string;
}

const IMAGE_MIME_BY_EXT: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  bmp: 'image/bmp',
};

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function stripHashHex(hex: string): string {
  const clean = hex.replace(/^#/, '').toUpperCase();
  if (clean.length === 3) {
    return `${clean[0]}${clean[0]}${clean[1]}${clean[1]}${clean[2]}${clean[2]}`;
  }
  return clean;
}

function createSolidFillElement(doc: Document, colorHex: string, alpha?: number): Element {
  const solidFill = createAEl(doc, 'solidFill');
  const srgbClr = createAEl(doc, 'srgbClr');
  srgbClr.setAttribute('val', stripHashHex(colorHex));
  if (alpha !== undefined && alpha < 1) {
    const alphaEl = createAEl(doc, 'alpha');
    alphaEl.setAttribute('val', String(Math.round(Math.max(0, Math.min(1, alpha)) * 100_000)));
    srgbClr.appendChild(alphaEl);
  }
  solidFill.appendChild(srgbClr);
  return solidFill;
}

function appendDrawableToSpTree(spTree: Element, drawableEl: Element): void {
  const extLst = findDirectChild(spTree, 'extLst');
  if (extLst) {
    spTree.insertBefore(drawableEl, extLst);
  } else {
    spTree.appendChild(drawableEl);
  }
}

function importFragmentElement(targetDoc: Document, xmlFragment: string): Element {
  const fragDoc = parseXmlDom(xmlFragment, 'fragment.xml');
  return targetDoc.importNode(docRoot(fragDoc), true) as Element;
}

function findDrawableElementByCNvPrId(container: Element, targetCNvPrId: number): Element | null {
  for (const child of findDirectChildren(container)) {
    const lname = localNameOf(child);
    if (lname === 'nvGrpSpPr' || lname === 'grpSpPr' || lname === 'extLst') continue;

    let candidate: Element | null = child;
    if (lname === 'AlternateContent') {
      const choice = findDirectChild(child, 'Choice');
      candidate =
        findDirectChildren(choice)[0] ??
        findDirectChildren(findDirectChild(child, 'Fallback'))[0] ??
        null;
    }
    if (!candidate) continue;

    const candName = localNameOf(candidate);
    const nv =
      findDirectChild(candidate, 'nvSpPr') ??
      findDirectChild(candidate, 'nvPicPr') ??
      findDirectChild(candidate, 'nvCxnSpPr') ??
      findDirectChild(candidate, 'nvGraphicFramePr') ??
      findDirectChild(candidate, 'nvGrpSpPr') ??
      findDirectChild(candidate, 'nvContentPartPr');
    const cNvPr = findDirectChild(nv, 'cNvPr') ?? findDescendants(candidate, 'cNvPr')[0];
    if (getIntAttr(cNvPr, 'id') === targetCNvPrId) {
      return candidate;
    }
    if (candName === 'grpSp') {
      const nested = findDrawableElementByCNvPrId(candidate, targetCNvPrId);
      if (nested) return nested;
    }
  }
  return null;
}

function replaceTextInParagraphDom(
  pEl: Element,
  findText: string,
  replaceText: string,
  matchCase: boolean,
): number {
  if (findText.length === 0) return 0;

  // Partition direct children into contiguous <a:r>/<a:fld> groups separated by <a:br>/other nodes
  const groups: Element[][] = [];
  let currentGroup: Element[] = [];
  for (const child of findDirectChildren(pEl)) {
    const cname = localNameOf(child);
    if ((cname === 'r' || cname === 'fld') && findDirectChild(child, 't')) {
      currentGroup.push(child);
    } else {
      if (currentGroup.length > 0) {
        groups.push(currentGroup);
        currentGroup = [];
      }
    }
  }
  if (currentGroup.length > 0) {
    groups.push(currentGroup);
  }

  let totalCount = 0;
  const flags = matchCase ? 'g' : 'gi';
  const pattern = new RegExp(escapeRegExp(findText), flags);

  for (const runs of groups) {
    const combined = runs.map((r) => findDirectChild(r, 't')?.textContent ?? '').join('');
    if (combined.length === 0) continue;

    const matches: Array<{ start: number; end: number }> = [];
    pattern.lastIndex = 0;
    let m = pattern.exec(combined);
    while (m !== null) {
      matches.push({ start: m.index, end: m.index + m[0].length });
      if (m[0].length === 0) {
        pattern.lastIndex += 1;
      }
      m = pattern.exec(combined);
    }
    if (matches.length === 0) continue;
    totalCount += matches.length;

    // Apply replacements from right to left so earlier offsets stay intact
    for (let idx = matches.length - 1; idx >= 0; idx -= 1) {
      const { start: mStart, end: mEnd } = matches[idx]!;
      const offsets: Array<{ rStart: number; rEnd: number; text: string }> = [];
      let cur = 0;
      for (const r of runs) {
        const txt = findDirectChild(r, 't')?.textContent ?? '';
        offsets.push({ rStart: cur, rEnd: cur + txt.length, text: txt });
        cur += txt.length;
      }

      let jFirst = -1;
      let jLast = -1;
      for (let j = 0; j < offsets.length; j += 1) {
        const seg = offsets[j]!;
        if (jFirst < 0 && seg.rEnd > mStart) {
          jFirst = j;
        }
        if (seg.rStart < mEnd) {
          jLast = j;
        }
      }
      if (jFirst < 0 || jLast < 0) continue;

      if (jFirst === jLast) {
        const seg = offsets[jFirst]!;
        const tEl = findDirectChild(runs[jFirst]!, 't')!;
        const localS = mStart - seg.rStart;
        const localE = mEnd - seg.rStart;
        tEl.textContent = seg.text.slice(0, localS) + replaceText + seg.text.slice(localE);
      } else {
        const firstSeg = offsets[jFirst]!;
        const lastSeg = offsets[jLast]!;
        const firstTEl = findDirectChild(runs[jFirst]!, 't')!;
        const localS = mStart - firstSeg.rStart;
        firstTEl.textContent = firstSeg.text.slice(0, localS) + replaceText;

        const localE = mEnd - lastSeg.rStart;
        const suffix = lastSeg.text.slice(localE);
        if (suffix.length > 0) {
          const lastTEl = findDirectChild(runs[jLast]!, 't')!;
          lastTEl.textContent = suffix;
        } else {
          pEl.removeChild(runs[jLast]!);
          runs.splice(jLast, 1);
        }

        for (let j = jLast - 1; j > jFirst; j -= 1) {
          pEl.removeChild(runs[j]!);
          runs.splice(j, 1);
        }
      }
    }
  }

  return totalCount;
}

function replaceTextInSlideDomReadFirst(
  pkg: OpcPackage,
  slidePartUri: string,
  findText: string,
  replaceText: string,
  matchCase: boolean,
): number {
  const slideDoc = pkg.readXmlDom(slidePartUri);
  const cSld = findDirectChild(slideDoc.documentElement, 'cSld');
  const spTree = findDirectChild(cSld, 'spTree');
  if (!spTree) return 0;

  let slideCount = 0;
  const visitDrawable = (node: Element): void => {
    const lname = localNameOf(node);
    if (lname === 'sp') {
      const txBody = findDirectChild(node, 'txBody');
      for (const p of findDirectChildren(txBody, 'p')) {
        slideCount += replaceTextInParagraphDom(p, findText, replaceText, matchCase);
      }
    } else if (lname === 'graphicFrame') {
      const graphicData = findDirectChild(findDirectChild(node, 'graphic'), 'graphicData');
      const tbl = findDirectChild(graphicData, 'tbl');
      if (tbl) {
        for (const tr of findDirectChildren(tbl, 'tr')) {
          for (const tc of findDirectChildren(tr, 'tc')) {
            if (getAttr(tc, 'hMerge') === '1' || getAttr(tc, 'vMerge') === '1') continue;
            const txBody = findDirectChild(tc, 'txBody');
            for (const p of findDirectChildren(txBody, 'p')) {
              slideCount += replaceTextInParagraphDom(p, findText, replaceText, matchCase);
            }
          }
        }
      }
    } else if (lname === 'grpSp') {
      for (const child of findDirectChildren(node)) {
        if (DRAWABLE_SPTREE_NAMES.has(localNameOf(child))) {
          visitDrawable(child);
        }
      }
    } else if (lname === 'AlternateContent') {
      const choice = findDirectChild(node, 'Choice');
      for (const child of findDirectChildren(choice)) {
        visitDrawable(child);
      }
    }
  };

  for (const child of findDirectChildren(spTree)) {
    if (DRAWABLE_SPTREE_NAMES.has(localNameOf(child))) {
      visitDrawable(child);
    }
  }

  // CRITICAL LOSSLESS RULE: mark slide dirty ONLY if at least 1 replacement occurred!
  if (slideCount > 0) {
    pkg.markDirty(slidePartUri);
  }
  return slideCount;
}

function setTxBodyPlainTextPreservingStyle(doc: Document, txBody: Element, newText: string): void {
  const existingPs = findDirectChildren(txBody, 'p');
  const firstP = existingPs[0];
  const basePPr = findDirectChild(firstP, 'pPr')?.cloneNode(true) as Element | undefined;
  const firstRun = findDirectChild(firstP, 'r') ?? findDirectChild(firstP, 'fld');
  const baseRPr =
    (findDirectChild(firstRun, 'rPr')?.cloneNode(true) as Element | undefined) ??
    (findDirectChild(firstP, 'endParaRPr')?.cloneNode(true) as Element | undefined);

  for (const oldP of existingPs) {
    txBody.removeChild(oldP);
  }

  const lines = newText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  for (const line of lines) {
    const pEl = createAEl(doc, 'p');
    if (basePPr) {
      pEl.appendChild(basePPr.cloneNode(true));
    }
    if (line.length > 0) {
      const rEl = createAEl(doc, 'r');
      if (baseRPr) {
        const clonedRPr = baseRPr.cloneNode(true) as Element;
        if (localNameOf(clonedRPr) === 'endParaRPr') {
          const rPr = createAEl(doc, 'rPr');
          for (let i = 0; i < clonedRPr.attributes.length; i += 1) {
            const attr = clonedRPr.attributes.item(i);
            if (attr) rPr.setAttribute(attr.name, attr.value);
          }
          for (const ch of findDirectChildren(clonedRPr)) {
            rPr.appendChild(ch.cloneNode(true));
          }
          rEl.appendChild(rPr);
        } else {
          rEl.appendChild(clonedRPr);
        }
      } else {
        const rPr = createAEl(doc, 'rPr');
        rPr.setAttribute('lang', 'en-US');
        rPr.setAttribute('dirty', '0');
        rEl.appendChild(rPr);
      }
      const tEl = createAEl(doc, 't');
      tEl.appendChild(doc.createTextNode(line));
      rEl.appendChild(tEl);
      pEl.appendChild(rEl);
    } else {
      const endRPr = createAEl(doc, 'endParaRPr');
      endRPr.setAttribute('lang', 'en-US');
      endRPr.setAttribute('dirty', '0');
      pEl.appendChild(endRPr);
    }
    txBody.appendChild(pEl);
  }
}

function ensureRunRPr(doc: Document, runEl: Element): Element {
  const existing = findDirectChild(runEl, 'rPr');
  if (existing) return existing;
  const rPr = createAEl(doc, 'rPr');
  rPr.setAttribute('lang', 'en-US');
  rPr.setAttribute('dirty', '0');
  runEl.insertBefore(rPr, runEl.firstChild);
  return rPr;
}

function patchRPrElement(doc: Document, rPr: Element, style: TextStylePatch): void {
  if (style.fontSizePt !== undefined) {
    rPr.setAttribute('sz', String(Math.round(style.fontSizePt * 100)));
  }
  if (style.bold !== undefined) {
    rPr.setAttribute('b', style.bold ? '1' : '0');
  }
  if (style.italic !== undefined) {
    rPr.setAttribute('i', style.italic ? '1' : '0');
  }
  if (style.underline !== undefined) {
    rPr.setAttribute('u', style.underline ? 'sng' : 'none');
  }
  if (style.foregroundHex !== undefined) {
    removeChildrenByLocalNames(rPr, FILL_NODE_NAMES);
    insertChildInOrder(rPr, createSolidFillElement(doc, style.foregroundHex), RPR_CHILD_ORDER);
  } else if (style.themeColor !== undefined) {
    removeChildrenByLocalNames(rPr, FILL_NODE_NAMES);
    const solidFill = createAEl(doc, 'solidFill');
    const schemeClr = createAEl(doc, 'schemeClr');
    schemeClr.setAttribute('val', THEME_COLOR_TO_SCHEME[style.themeColor]);
    solidFill.appendChild(schemeClr);
    insertChildInOrder(rPr, solidFill, RPR_CHILD_ORDER);
  }
  if (style.fontFamily !== undefined) {
    removeChildrenByLocalNames(rPr, ['latin', 'ea']);
    const latin = createAEl(doc, 'latin');
    latin.setAttribute('typeface', style.fontFamily);
    insertChildInOrder(rPr, latin, RPR_CHILD_ORDER);
    const ea = createAEl(doc, 'ea');
    ea.setAttribute('typeface', style.fontFamily);
    insertChildInOrder(rPr, ea, RPR_CHILD_ORDER);
  }
}

function buildClonedTextRun(
  doc: Document,
  origRPr: Element | null,
  textSlice: string,
): Element {
  const rEl = createAEl(doc, 'r');
  if (origRPr) {
    rEl.appendChild(origRPr.cloneNode(true));
  } else {
    const rPr = createAEl(doc, 'rPr');
    rPr.setAttribute('lang', 'en-US');
    rPr.setAttribute('dirty', '0');
    rEl.appendChild(rPr);
  }
  const tEl = createAEl(doc, 't');
  tEl.appendChild(doc.createTextNode(textSlice));
  rEl.appendChild(tEl);
  return rEl;
}

/**
 * UTF-16 `[startOffset, endOffset)` `<a:r>` run splitter across multi-paragraph `<p:txBody>`.
 */
function applyTextStyleByUtf16Range(
  doc: Document,
  txBody: Element,
  startOffset: number,
  endOffset: number,
  style: TextStylePatch,
): void {
  const paragraphs = findDirectChildren(txBody, 'p');
  if (startOffset === endOffset) {
    if (startOffset === 0 && paragraphs[0]) {
      const firstP = paragraphs[0];
      const hasRuns = findDirectChildren(firstP).some((c) => localNameOf(c) === 'r');
      if (!hasRuns) {
        const endParaRPr =
          findDirectChild(firstP, 'endParaRPr') ??
          appendChildEl(firstP, createAEl(doc, 'endParaRPr'));
        patchRPrElement(doc, endParaRPr, style);
      }
    }
    return;
  }

  let paraGlobalStart = 0;
  for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
    const p = paragraphs[pIdx]!;
    const snapshotChildren = findDirectChildren(p);
    let offsetInPara = 0;

    for (const child of snapshotChildren) {
      const cname = localNameOf(child);
      if (cname === 'r' || cname === 'fld') {
        const tEl = findDirectChild(child, 't');
        const text = tEl?.textContent ?? '';
        const runStart = paraGlobalStart + offsetInPara;
        const runEnd = runStart + text.length;
        offsetInPara += text.length;

        const ovStart = Math.max(runStart, startOffset);
        const ovEnd = Math.min(runEnd, endOffset);
        if (ovStart >= ovEnd) {
          continue; // Outside target range — keep sibling run 100% untouched!
        }

        const relStart = ovStart - runStart;
        const relEnd = ovEnd - runStart;
        const origRPr = findDirectChild(child, 'rPr');

        if (relStart > 0) {
          const prefixRun = buildClonedTextRun(doc, origRPr, text.slice(0, relStart));
          p.insertBefore(prefixRun, child);
        }
        if (relEnd < text.length) {
          const suffixRun = buildClonedTextRun(doc, origRPr, text.slice(relEnd));
          p.insertBefore(suffixRun, child.nextSibling);
        }

        const midSlice = text.slice(relStart, relEnd);
        if (cname === 'fld' && (relStart > 0 || relEnd < text.length)) {
          const midRun = buildClonedTextRun(doc, origRPr, midSlice);
          patchRPrElement(doc, ensureRunRPr(doc, midRun), style);
          p.replaceChild(midRun, child);
        } else {
          if (tEl) {
            tEl.textContent = midSlice;
          }
          patchRPrElement(doc, ensureRunRPr(doc, child), style);
        }
      } else if (cname === 'br') {
        offsetInPara += 1;
      } else if (cname === 'm' || cname === 'oMath' || cname === 'oMathPara') {
        const mathLen = findDescendants(child, 't')
          .map((t) => t.textContent ?? '')
          .join('').length;
        offsetInPara += mathLen;
      }
    }

    paraGlobalStart += offsetInPara + (pIdx < paragraphs.length - 1 ? 1 : 0);
  }
}

function getParagraphsOverlappingRange(
  txBody: Element,
  startOffset: number,
  endOffset: number,
): Element[] {
  const paragraphs = findDirectChildren(txBody, 'p');
  const matched: Element[] = [];
  let cursor = 0;

  for (let i = 0; i < paragraphs.length; i += 1) {
    const p = paragraphs[i]!;
    let pLen = 0;
    for (const child of findDirectChildren(p)) {
      const cname = localNameOf(child);
      if (cname === 'r' || cname === 'fld') {
        pLen += (findDirectChild(child, 't')?.textContent ?? '').length;
      } else if (cname === 'br') {
        pLen += 1;
      } else if (cname === 'm' || cname === 'oMath' || cname === 'oMathPara') {
        pLen += findDescendants(child, 't')
          .map((t) => t.textContent ?? '')
          .join('').length;
      }
    }
    const pStart = cursor;
    const pEnd = cursor + pLen;
    if (startOffset === endOffset) {
      if (startOffset >= pStart && startOffset <= pEnd) {
        matched.push(p);
      }
    } else if (Math.max(pStart, startOffset) < Math.min(pEnd + 1, endOffset) || (pLen === 0 && pStart >= startOffset && pStart < endOffset)) {
      // Only include next paragraph if endOffset crosses past the '\n' separator
      if (endOffset > pStart && startOffset <= pEnd) {
        matched.push(p);
      }
    }
    cursor = pEnd + (i < paragraphs.length - 1 ? 1 : 0);
  }

  if (matched.length === 0 && paragraphs[0]) {
    matched.push(paragraphs[0]);
  }
  return matched;
}

function ensureParagraphPPr(doc: Document, pEl: Element): Element {
  const existing = findDirectChild(pEl, 'pPr');
  if (existing) return existing;
  const pPr = createAEl(doc, 'pPr');
  pEl.insertBefore(pPr, pEl.firstChild);
  return pPr;
}

function applyParagraphStylePatch(
  doc: Document,
  txBody: Element,
  startOffset: number,
  endOffset: number,
  style: ParagraphStylePatch,
): void {
  for (const p of getParagraphsOverlappingRange(txBody, startOffset, endOffset)) {
    const pPr = ensureParagraphPPr(doc, p);
    if (style.alignment !== undefined) {
      pPr.setAttribute('algn', PARA_ALIGN_TO_ALGN[style.alignment]);
    }
    if (style.lineSpacing !== undefined) {
      removeChildrenByLocalNames(pPr, ['lnSpc']);
      const lnSpc = createAEl(doc, 'lnSpc');
      const spcPct = createAEl(doc, 'spcPct');
      spcPct.setAttribute('val', String(Math.round(style.lineSpacing * 100_000)));
      lnSpc.appendChild(spcPct);
      insertChildInOrder(pPr, lnSpc, PPR_CHILD_ORDER);
    }
    if (style.spaceAbovePt !== undefined) {
      removeChildrenByLocalNames(pPr, ['spcBef']);
      const spcBef = createAEl(doc, 'spcBef');
      const spcPts = createAEl(doc, 'spcPts');
      spcPts.setAttribute('val', String(Math.round(style.spaceAbovePt * 100)));
      spcBef.appendChild(spcPts);
      insertChildInOrder(pPr, spcBef, PPR_CHILD_ORDER);
    }
    if (style.spaceBelowPt !== undefined) {
      removeChildrenByLocalNames(pPr, ['spcAft']);
      const spcAft = createAEl(doc, 'spcAft');
      const spcPts = createAEl(doc, 'spcPts');
      spcPts.setAttribute('val', String(Math.round(style.spaceBelowPt * 100)));
      spcAft.appendChild(spcPts);
      insertChildInOrder(pPr, spcAft, PPR_CHILD_ORDER);
    }
  }
}

function applyListPresetDom(
  doc: Document,
  txBody: Element,
  preset: ListPresetName,
  startOffset: number,
  endOffset: number,
): void {
  const bulletNames = ['buNone', 'buAutoNum', 'buChar', 'buBlip'];
  for (const p of getParagraphsOverlappingRange(txBody, startOffset, endOffset)) {
    const pPr = ensureParagraphPPr(doc, p);
    removeChildrenByLocalNames(pPr, bulletNames);
    if (preset === 'DIGIT_ALPHA_ROMAN') {
      const buAutoNum = createAEl(doc, 'buAutoNum');
      buAutoNum.setAttribute('type', 'arabicPeriod');
      insertChildInOrder(pPr, buAutoNum, PPR_CHILD_ORDER);
    } else {
      const charMap: Record<Exclude<ListPresetName, 'DIGIT_ALPHA_ROMAN'>, string> = {
        DISC_CIRCLE_SQUARE: '•',
        ARROW_DIAMOND_DISC: '➢',
        CHECKBOX: '☐',
        DIAMONDX_ARROW_HOLLOWSQUARE: '❖',
      };
      const buChar = createAEl(doc, 'buChar');
      buChar.setAttribute('char', charMap[preset]);
      insertChildInOrder(pPr, buChar, PPR_CHILD_ORDER);
    }
  }
}

function removeListDom(
  doc: Document,
  txBody: Element,
  startOffset: number,
  endOffset: number,
): void {
  const bulletNames = ['buNone', 'buAutoNum', 'buChar', 'buBlip'];
  for (const p of getParagraphsOverlappingRange(txBody, startOffset, endOffset)) {
    const pPr = ensureParagraphPPr(doc, p);
    removeChildrenByLocalNames(pPr, bulletNames);
    insertChildInOrder(pPr, createAEl(doc, 'buNone'), PPR_CHILD_ORDER);
  }
}

function patchLnElement(
  doc: Document,
  spPr: Element,
  patch: {
    strokeHex?: string | null;
    weightPt?: number;
    dashStyle?: DashStyleName;
    startArrow?: ArrowStyleName;
    endArrow?: ArrowStyleName;
  },
): void {
  if (patch.strokeHex === null || patch.weightPt === 0) {
    removeChildrenByLocalNames(spPr, ['ln']);
    const ln = createAEl(doc, 'ln');
    ln.setAttribute('w', '0');
    ln.appendChild(createAEl(doc, 'noFill'));
    insertChildInOrder(spPr, ln, SPPR_CHILD_ORDER);
    return;
  }

  let ln = findDirectChild(spPr, 'ln');
  if (!ln) {
    ln = createAEl(doc, 'ln');
    ln.setAttribute('w', String(ptToEmu(patch.weightPt ?? 1)));
    insertChildInOrder(spPr, ln, SPPR_CHILD_ORDER);
  }

  if (patch.weightPt !== undefined) {
    ln.setAttribute('w', String(ptToEmu(patch.weightPt)));
  }
  if (patch.strokeHex !== undefined) {
    removeChildrenByLocalNames(ln, ['noFill', 'solidFill', 'gradFill', 'pattFill']);
    insertChildInOrder(ln, createSolidFillElement(doc, patch.strokeHex), LN_CHILD_ORDER);
  }
  if (patch.dashStyle !== undefined) {
    removeChildrenByLocalNames(ln, ['prstDash', 'custDash']);
    const prstDash = createAEl(doc, 'prstDash');
    prstDash.setAttribute('val', DASH_STYLE_TO_OOXML[patch.dashStyle]);
    insertChildInOrder(ln, prstDash, LN_CHILD_ORDER);
  }
  if (patch.startArrow !== undefined) {
    removeChildrenByLocalNames(ln, ['headEnd']);
    if (patch.startArrow !== 'NONE') {
      const headEnd = createAEl(doc, 'headEnd');
      headEnd.setAttribute('type', ARROW_STYLE_TO_OOXML[patch.startArrow]);
      insertChildInOrder(ln, headEnd, LN_CHILD_ORDER);
    }
  }
  if (patch.endArrow !== undefined) {
    removeChildrenByLocalNames(ln, ['tailEnd']);
    if (patch.endArrow !== 'NONE') {
      const tailEnd = createAEl(doc, 'tailEnd');
      tailEnd.setAttribute('type', ARROW_STYLE_TO_OOXML[patch.endArrow]);
      insertChildInOrder(ln, tailEnd, LN_CHILD_ORDER);
    }
  }
}

function collectReferencedRIdsInSlide(slideRoot: Element | null | undefined): Set<string> {
  const used = new Set<string>();
  if (!slideRoot) return used;
  const walk = (n: Node): void => {
    if (isElementNode(n) && n.attributes) {
      for (let i = 0; i < n.attributes.length; i += 1) {
        const attr = n.attributes.item(i);
        if (!attr) continue;
        if (
          (attr.namespaceURI === NS_R || attr.name.startsWith('r:')) &&
          attr.value.length > 0
        ) {
          used.add(attr.value);
        }
      }
    }
    if (n.childNodes) {
      for (let i = 0; i < n.childNodes.length; i += 1) {
        const ch = n.childNodes.item(i);
        if (ch) walk(ch);
      }
    }
  };
  walk(slideRoot);
  return used;
}

const TABLE_CELL_BORDER_NODE_NAMES = new Set([
  'lnL',
  'lnR',
  'lnT',
  'lnB',
  'lnTlToBr',
  'lnBlToTr',
  'cell3D',
]);

function createStyledEmptyTableCellDom(doc: Document, refTc?: Element): Element {
  const tc = createAEl(doc, 'tc');
  const txBody = createAEl(doc, 'txBody');

  const refTxBody = findDirectChild(refTc, 'txBody');
  const refBodyPr = findDirectChild(refTxBody, 'bodyPr');
  const refLstStyle = findDirectChild(refTxBody, 'lstStyle');
  txBody.appendChild(refBodyPr ? refBodyPr.cloneNode(true) : createAEl(doc, 'bodyPr'));
  txBody.appendChild(refLstStyle ? refLstStyle.cloneNode(true) : createAEl(doc, 'lstStyle'));

  const pEl = createAEl(doc, 'p');
  const refFirstP = findDirectChild(refTxBody, 'p');
  const refPPr = findDirectChild(refFirstP, 'pPr');
  if (refPPr) {
    pEl.appendChild(refPPr.cloneNode(true));
  }
  const endParaRPr = createAEl(doc, 'endParaRPr');
  endParaRPr.setAttribute('lang', 'en-US');
  endParaRPr.setAttribute('dirty', '0');
  pEl.appendChild(endParaRPr);
  txBody.appendChild(pEl);
  tc.appendChild(txBody);

  const tcPr = createAEl(doc, 'tcPr');
  const refTcPr = findDirectChild(refTc, 'tcPr');
  if (refTcPr) {
    for (let i = 0; i < refTcPr.attributes.length; i += 1) {
      const attr = refTcPr.attributes.item(i);
      if (attr) {
        tcPr.setAttribute(attr.name, attr.value);
      }
    }
    for (const child of findDirectChildren(refTcPr)) {
      if (TABLE_CELL_BORDER_NODE_NAMES.has(localNameOf(child))) {
        tcPr.appendChild(child.cloneNode(true));
      }
    }
  }
  tc.appendChild(tcPr);

  return tc;
}

function clearTableSlaveCellTxBody(doc: Document, tc: Element): void {
  let txBody = findDirectChild(tc, 'txBody');
  if (!txBody) {
    txBody = createAEl(doc, 'txBody');
    txBody.appendChild(createAEl(doc, 'bodyPr'));
    txBody.appendChild(createAEl(doc, 'lstStyle'));
    insertChildInOrder(tc, txBody, TC_CHILD_ORDER);
  } else {
    for (const oldP of findDirectChildren(txBody, 'p')) {
      txBody.removeChild(oldP);
    }
  }
  const pEl = createAEl(doc, 'p');
  const endParaRPr = createAEl(doc, 'endParaRPr');
  endParaRPr.setAttribute('lang', 'en-US');
  endParaRPr.setAttribute('dirty', '0');
  pEl.appendChild(endParaRPr);
  txBody.appendChild(pEl);
}

function getTableTotalWidthEmu(gfEl: Element, tblGrid: Element | null): number {
  const xfrm = findDirectChild(gfEl, 'xfrm');
  const ext = findDirectChild(xfrm, 'ext');
  const extCx = getIntAttr(ext, 'cx');
  if (extCx !== undefined && extCx > 0) {
    return extCx;
  }
  let sum = 0;
  for (const gc of findDirectChildren(tblGrid, 'gridCol')) {
    sum += Math.max(0, getIntAttr(gc, 'w') ?? 0);
  }
  return sum > 0 ? sum : ptToEmu(360);
}

function rescaleGridColsToTotalWidth(
  doc: Document,
  gfEl: Element,
  tblGrid: Element,
  totalCx: number,
): void {
  const gridCols = findDirectChildren(tblGrid, 'gridCol');
  if (gridCols.length === 0 || totalCx <= 0) return;

  const rawWidths = gridCols.map((gc) => Math.max(1, getIntAttr(gc, 'w') ?? 1));
  const rawSum = rawWidths.reduce((acc, w) => acc + w, 0);
  let allocated = 0;

  gridCols.forEach((gc, idx) => {
    const w =
      idx === gridCols.length - 1
        ? Math.max(1, totalCx - allocated)
        : Math.max(1, Math.round((rawWidths[idx]! * totalCx) / rawSum));
    allocated += w;
    gc.setAttribute('w', String(w));
  });

  // Sync graphicFrame <p:xfrm><a:ext cx> to exact sum
  let xfrm = findDirectChild(gfEl, 'xfrm');
  if (!xfrm) {
    xfrm = createPEl(doc, 'xfrm');
    gfEl.insertBefore(xfrm, findDirectChild(gfEl, 'graphic'));
  }
  const off =
    findDirectChild(xfrm, 'off') ?? insertBeforeEl(xfrm, createAEl(doc, 'off'), xfrm.firstChild);
  if (!getAttr(off, 'x')) off.setAttribute('x', '0');
  if (!getAttr(off, 'y')) off.setAttribute('y', '0');
  const ext =
    findDirectChild(xfrm, 'ext') ?? insertBeforeEl(xfrm, createAEl(doc, 'ext'), off.nextSibling);
  ext.setAttribute('cx', String(allocated));
}

function syncTableGraphicFrameHeightFromRows(doc: Document, gfEl: Element, tbl: Element): void {
  const trs = findDirectChildren(tbl, 'tr');
  let totalCy = 0;
  for (const tr of trs) {
    totalCy += Math.max(0, getIntAttr(tr, 'h') ?? 0);
  }
  if (totalCy <= 0) return;
  let xfrm = findDirectChild(gfEl, 'xfrm');
  if (!xfrm) {
    xfrm = createPEl(doc, 'xfrm');
    gfEl.insertBefore(xfrm, findDirectChild(gfEl, 'graphic'));
  }
  const off =
    findDirectChild(xfrm, 'off') ?? insertBeforeEl(xfrm, createAEl(doc, 'off'), xfrm.firstChild);
  if (!getAttr(off, 'x')) off.setAttribute('x', '0');
  if (!getAttr(off, 'y')) off.setAttribute('y', '0');
  const ext =
    findDirectChild(xfrm, 'ext') ?? insertBeforeEl(xfrm, createAEl(doc, 'ext'), off.nextSibling);
  ext.setAttribute('cy', String(totalCy));
}

/**
 * Coordinates real OOXML DOM + OPC mutations and keeps the replica's `PresentationInitState`
 * 100% synchronized with canonical deterministic `p<sldId>` and `p<sldId>_s<cNvPrId>` IDs.
 */
export class OoxmlDomMutator {
  private readonly pkg: OpcPackage;
  private readonly state: PresentationInitState;
  private readonly slideIdToPartUri: Map<string, string>;
  private readonly slideAliasMap = new Map<string, string>();
  private readonly elementAliasMap = new Map<string, ElementHandleRecord>();
  private inheritanceResolver: DeckInheritanceResolver;
  private resourceResolver?: OoxmlResourceResolver;

  constructor(
    pkg: OpcPackage,
    state: PresentationInitState,
    slideIdToPartUri: Map<string, string>,
    resourceResolver?: OoxmlResourceResolver,
  ) {
    this.pkg = pkg;
    this.state = state;
    this.slideIdToPartUri = new Map(slideIdToPartUri);
    this.inheritanceResolver = new DeckInheritanceResolver(pkg);
    this.resourceResolver = resourceResolver;
  }

  public getPackage(): OpcPackage {
    return this.pkg;
  }

  public setResourceResolver(fn: OoxmlResourceResolver | undefined): void {
    this.resourceResolver = fn;
  }

  public getResourceResolver(): OoxmlResourceResolver | undefined {
    return this.resourceResolver;
  }

  public getSlideIdToPartUriMap(): ReadonlyMap<string, string> {
    return this.slideIdToPartUri;
  }

  public registerSlideAlias(aliasSlideId: string, canonicalSlideId: string): void {
    if (aliasSlideId !== canonicalSlideId) {
      this.slideAliasMap.set(aliasSlideId, canonicalSlideId);
    }
  }

  public refreshFullStateFromPackage(): {
    relationshipsByPart: Record<string, OoxmlRelationshipEntry[]>;
    preservedOpaqueParts: string[];
  } {
    this.inheritanceResolver = new DeckInheritanceResolver(this.pkg);
    const parsed = parseOpcPackageToSnapshot(this.pkg, new Uint8Array(0), this.state.id);
    this.state.widthPt = parsed.snapshot.presentation.widthPt;
    this.state.heightPt = parsed.snapshot.presentation.heightPt;
    if (parsed.snapshot.presentation.theme !== undefined) {
      this.state.theme = parsed.snapshot.presentation.theme;
    } else {
      delete this.state.theme;
    }
    this.state.slides.splice(0, this.state.slides.length, ...parsed.snapshot.presentation.slides);
    this.slideIdToPartUri.clear();
    for (const [slideId, partUri] of parsed.slideIdToPartUri.entries()) {
      this.slideIdToPartUri.set(slideId, partUri);
    }
    return {
      relationshipsByPart: parsed.snapshot.relationshipsByPart,
      preservedOpaqueParts: parsed.snapshot.preservedOpaqueParts,
    };
  }

  public removeElementByIdIfPresent(slideId: string, elementId: string): boolean {
    try {
      const target = this.resolveElementTarget(slideId, elementId);
      const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
      const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree');
      if (!spTree) return false;
      const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
      if (!elDom || !elDom.parentNode) return false;
      const rIdsBefore = collectReferencedRIdsInSlide(elDom);
      elDom.parentNode.removeChild(elDom);
      this.cleanupUnreferencedSlideRelationships(
        target.slidePartUri,
        slideDoc.documentElement,
        rIdsBefore,
      );
      return true;
    } catch {
      return false;
    }
  }

  public resolveCanonicalSlideId(slideId: string): string {
    return this.slideAliasMap.get(slideId) ?? slideId;
  }

  public resolveSlidePartUri(slideId: string): string {
    const canonical = this.resolveCanonicalSlideId(slideId);
    const uri = this.slideIdToPartUri.get(canonical);
    if (!uri) {
      throw new Error(`OOXML target slide [${slideId}] not found in OPC package`);
    }
    return uri;
  }

  private resolveElementTarget(
    slideId: string,
    elementId: string,
  ): { canonicalSlideId: string; slidePartUri: string; cNvPrId: number; canonicalElementId: string } {
    const alias = this.elementAliasMap.get(elementId);
    if (alias) {
      return {
        canonicalSlideId: alias.canonicalSlideId,
        slidePartUri: this.resolveSlidePartUri(alias.canonicalSlideId),
        cNvPrId: alias.cNvPrId,
        canonicalElementId: alias.canonicalElementId,
      };
    }
    const canonicalSlideId = this.resolveCanonicalSlideId(slideId);
    const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
    const m = /_([sg])(\d+)$/.exec(elementId);
    if (!m) {
      throw new Error(`Unable to resolve OOXML element handle [${elementId}] on slide [${slideId}]`);
    }
    const cNvPrId = Number.parseInt(m[2]!, 10);
    return {
      canonicalSlideId,
      slidePartUri,
      cNvPrId,
      canonicalElementId: `${canonicalSlideId}_${m[1]}${cNvPrId}`,
    };
  }

  private refreshSingleSlideState(canonicalSlideId: string): void {
    const partUri = this.slideIdToPartUri.get(canonicalSlideId);
    if (!partUri) return;
    const updated = parseSlideFromPackage(
      this.pkg,
      this.inheritanceResolver,
      canonicalSlideId,
      partUri,
    );
    const idx = this.state.slides.findIndex((s) => s.id === canonicalSlideId);
    if (idx >= 0) {
      this.state.slides[idx] = updated;
    }
  }

  private refreshSingleElementState(
    canonicalSlideId: string,
    slidePartUri: string,
    elDom: Element,
    canonicalElementId: string,
  ): void {
    const slideState = this.state.slides.find((s) => s.id === canonicalSlideId);
    if (!slideState) return;
    const slideDoc = this.pkg.readXmlDom(slidePartUri);
    const inheritance = this.inheritanceResolver.resolveForSlide(
      slidePartUri,
      slideDoc.documentElement ?? undefined,
    );
    const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree');
    if (!spTree) return;

    const cNvPrIdToHandleId = buildSlideElementIdMap(canonicalSlideId, spTree);
    const env: SlideElementParseEnv = {
      pkg: this.pkg,
      slideId: canonicalSlideId,
      slidePartUri,
      inheritance,
      cNvPrIdToHandleId,
    };
    const parentTransform = computeParentAffineTransformForDomNode(elDom);
    const reparsed = parseDrawableElementDom(elDom, parentTransform, env, canonicalElementId);
    if (!reparsed) return;

    const replaceInList = (items: SlideInitState['elements']): boolean => {
      for (let i = 0; i < items.length; i += 1) {
        const cur = items[i]!;
        if (cur.id === canonicalElementId) {
          items[i] = reparsed;
          return true;
        }
        if (cur.kind === 'GROUP' && replaceInList(cur.children)) {
          return true;
        }
      }
      return false;
    };

    if (!replaceInList(slideState.elements)) {
      slideState.elements.push(reparsed);
    }
  }

  private selectLayoutPartUri(layout?: PredefinedLayoutName): string {
    const allLayouts = this.pkg
      .listPartUris()
      .filter((u) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(u))
      .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));

    if (allLayouts.length === 0) {
      return 'ppt/slideLayouts/slideLayout1.xml';
    }
    if (!layout) {
      return allLayouts[0]!;
    }

    const desiredToken = layout.toLowerCase().replace(/_/g, '');
    for (const uri of allLayouts) {
      const doc = this.pkg.readXmlDom(uri);
      const typeAttr = (getAttr(doc.documentElement, 'type') ?? '').toLowerCase();
      const nameAttr = (getAttr(findDirectChild(doc.documentElement, 'cSld'), 'name') ?? '')
        .toLowerCase()
        .replace(/[^a-z0-9]/g, '');
      if (typeAttr === desiredToken || nameAttr === desiredToken || nameAttr.includes(desiredToken)) {
        return uri;
      }
    }
    return allLayouts[0]!;
  }

  private registerSlideInPresentationDom(
    numericSldId: number,
    slidePartUri: string,
    insertIndex: number,
  ): void {
    const rId = this.pkg.rels.addRelationship('ppt/presentation.xml', REL_TYPE_SLIDE, slidePartUri);
    const presDoc = this.pkg.getMutableXmlDom('ppt/presentation.xml');
    const presRoot = docRoot(presDoc);
    let sldIdLst = findDirectChild(presRoot, 'sldIdLst');
    if (!sldIdLst) {
      sldIdLst = createPEl(presDoc, 'sldIdLst');
      insertChildInOrder(presRoot, sldIdLst, PRESENTATION_CHILD_ORDER);
    }
    const sldIdEl = createPEl(presDoc, 'sldId');
    sldIdEl.setAttribute('id', String(numericSldId));
    setRAttr(presDoc, sldIdEl, 'id', rId);

    const existing = findDirectChildren(sldIdLst, 'sldId');
    if (insertIndex >= 0 && insertIndex < existing.length) {
      sldIdLst.insertBefore(sldIdEl, existing[insertIndex]!);
    } else {
      sldIdLst.appendChild(sldIdEl);
    }
  }

  private countInternalPartReferencesInPackage(targetPartUri: string): number {
    const normTarget = normalizePartUri(targetPartUri);
    let count = 0;
    for (const partUri of this.pkg.listPartUris()) {
      if (!partUri.endsWith('.rels')) continue;
      const owner = ownerPartUriForRels(partUri);
      if (owner === null) continue;
      for (const rel of this.pkg.rels.listRelationships(owner)) {
        if (rel.targetMode !== 'External' && rel.resolvedTarget === normTarget) {
          count += 1;
        }
      }
    }
    return count;
  }

  private cleanupOrphanMediaIfUnreferenced(mediaPartUri: string | undefined): void {
    if (!mediaPartUri) return;
    const norm = normalizePartUri(mediaPartUri);
    if (!norm.startsWith('ppt/media/') || !this.pkg.hasPart(norm)) return;
    if (this.countInternalPartReferencesInPackage(norm) === 0) {
      this.pkg.deletePart(norm);
      this.pkg.removeContentTypeOverride(norm);
    }
  }

  private cleanupUnreferencedSlideRelationships(
    slidePartUri: string,
    slideRoot: Element | null | undefined,
    candidateRIds: Iterable<string>,
  ): void {
    const remaining = collectReferencedRIdsInSlide(slideRoot);
    for (const rId of candidateRIds) {
      if (remaining.has(rId)) continue;
      const rel = this.pkg.rels.getRelationshipById(slidePartUri, rId);
      if (
        rel &&
        rel.typeUri !== REL_TYPE_SLIDE_LAYOUT &&
        rel.typeUri !== REL_TYPE_NOTES_SLIDE
      ) {
        const oldTarget = rel.targetMode !== 'External' ? rel.resolvedTarget : undefined;
        this.pkg.rels.removeRelationship(slidePartUri, rId);
        this.cleanupOrphanMediaIfUnreferenced(oldTarget);
      }
    }
  }

  private resolveMediaPartForImage(sourceUri: string): {
    mediaUri: string;
    mediaBytes: Uint8Array;
    mimeType: string;
  } {
    const trimmed = sourceUri.trim();

    // 1. Inline data:image/(png|jpeg|jpg|gif|webp|svg+xml|bmp);base64,... (or utf8 SVG data URI)
    const base64DataMatch = /^data:image\/([a-zA-Z0-9+.-]+);base64,(.+)$/is.exec(trimmed);
    if (base64DataMatch) {
      const rawSubtype = base64DataMatch[1]!.toLowerCase();
      const ext =
        rawSubtype === 'svg+xml'
          ? 'svg'
          : rawSubtype === 'jpeg'
            ? 'jpeg'
            : rawSubtype === 'jpg'
              ? 'jpg'
              : rawSubtype.replace(/[^a-z0-9]/g, '') || 'png';
      const mimeType = IMAGE_MIME_BY_EXT[ext] ?? `image/${ext}`;
      const cleanBase64 = base64DataMatch[2]!.replace(/\s+/g, '');
      const bytes = Uint8Array.from(Buffer.from(cleanBase64, 'base64'));
      const mediaUri = this.pkg.allocatePartNumberedUri('ppt/media', 'image', ext);
      this.pkg.setBinaryPart(mediaUri, bytes);
      this.pkg.ensureContentTypeDefault(ext, mimeType);
      return { mediaUri, mediaBytes: bytes, mimeType };
    }

    const utf8SvgDataMatch = /^data:image\/svg\+xml(?:;charset=utf-8|;utf8)?,(.+)$/is.exec(trimmed);
    if (utf8SvgDataMatch) {
      const decodedSvg = decodeURIComponent(utf8SvgDataMatch[1]!);
      const bytes = encodeUtf8(decodedSvg);
      const mediaUri = this.pkg.allocatePartNumberedUri('ppt/media', 'image', 'svg');
      this.pkg.setBinaryPart(mediaUri, bytes);
      this.pkg.ensureContentTypeDefault('svg', 'image/svg+xml');
      return { mediaUri, mediaBytes: bytes, mimeType: 'image/svg+xml' };
    }

    // 2. Existing internal part already inside the OPC package (e.g. ppt/media/hero.png)
    const normCandidate = normalizePartUri(trimmed);
    if (normCandidate.length > 0 && this.pkg.hasPart(normCandidate)) {
      const existingBytes = this.pkg.getRawBytes(normCandidate) ?? TRANSPARENT_1X1_PNG_BYTES;
      const detected = detectImageFormatFromBytes(existingBytes);
      const ext =
        extname(normCandidate).replace(/^\./, '').toLowerCase() || detected?.ext || 'png';
      const mimeType = IMAGE_MIME_BY_EXT[ext] ?? detected?.mimeType ?? 'image/png';
      this.pkg.ensureContentTypeDefault(ext, mimeType);
      return { mediaUri: normCandidate, mediaBytes: existingBytes, mimeType };
    }

    // 3. Configured resourceResolver(uri)
    if (this.resourceResolver) {
      const resolvedBytes = this.resourceResolver(trimmed);
      const detected = detectImageFormatFromBytes(resolvedBytes);
      const rawExt = extname(trimmed).replace(/^\./, '').toLowerCase();
      const ext = detected?.ext ?? (rawExt in IMAGE_MIME_BY_EXT ? rawExt : 'png');
      const mimeType = detected?.mimeType ?? IMAGE_MIME_BY_EXT[ext] ?? 'image/png';
      const mediaUri = this.pkg.allocatePartNumberedUri('ppt/media', 'image', ext);
      this.pkg.setBinaryPart(mediaUri, resolvedBytes);
      this.pkg.ensureContentTypeDefault(ext, mimeType);
      return { mediaUri, mediaBytes: resolvedBytes, mimeType };
    }

    // 4. Local filesystem path when called directly without resourceResolver, otherwise 1x1 PNG fallback
    if (!trimmed.startsWith('ppt/media/') && existsSync(trimmed)) {
      const diskBytes = new Uint8Array(readFileSync(trimmed));
      const detected = detectImageFormatFromBytes(diskBytes);
      const rawExt = extname(trimmed).replace(/^\./, '').toLowerCase();
      const ext = detected?.ext ?? (rawExt in IMAGE_MIME_BY_EXT ? rawExt : 'png');
      const mimeType = detected?.mimeType ?? IMAGE_MIME_BY_EXT[ext] ?? 'image/png';
      const mediaUri = this.pkg.allocatePartNumberedUri('ppt/media', 'image', ext);
      this.pkg.setBinaryPart(mediaUri, diskBytes);
      this.pkg.ensureContentTypeDefault(ext, mimeType);
      return { mediaUri, mediaBytes: diskBytes, mimeType };
    }

    let fallbackExt = extname(normCandidate).replace(/^\./, '').toLowerCase();
    if (!normCandidate.startsWith('ppt/media/') || !fallbackExt || !(fallbackExt in IMAGE_MIME_BY_EXT)) {
      fallbackExt = 'png';
    }
    const mediaUri = normCandidate.startsWith('ppt/media/')
      ? normCandidate
      : this.pkg.allocatePartNumberedUri('ppt/media', 'image', fallbackExt);
    this.pkg.setBinaryPart(mediaUri, TRANSPARENT_1X1_PNG_BYTES);
    const actualExt = extname(mediaUri).replace(/^\./, '').toLowerCase() || fallbackExt;
    const mimeType = IMAGE_MIME_BY_EXT[actualExt] ?? 'image/png';
    this.pkg.ensureContentTypeDefault(actualExt, mimeType);
    return { mediaUri, mediaBytes: TRANSPARENT_1X1_PNG_BYTES, mimeType };
  }

  public applyMutation(mutation: ScriptMutation): {
    targetPartUri: string;
    boundsEmu?: OoxmlBoundsEmu;
  } {
    switch (mutation.type) {
      case 'replace_all_text': {
        const matchCase = mutation.matchCase ?? true;
        for (const slide of this.state.slides) {
          const partUri = this.resolveSlidePartUri(slide.id);
          const changed = replaceTextInSlideDomReadFirst(
            this.pkg,
            partUri,
            mutation.findText,
            mutation.replaceText,
            matchCase,
          );
          if (changed > 0) {
            this.refreshSingleSlideState(slide.id);
          }
        }
        return { targetPartUri: 'ppt/presentation.xml' };
      }

      case 'replace_slide_text': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const partUri = this.resolveSlidePartUri(canonicalSlideId);
        const changed = replaceTextInSlideDomReadFirst(
          this.pkg,
          partUri,
          mutation.findText,
          mutation.replaceText,
          mutation.matchCase,
        );
        if (changed > 0) {
          this.refreshSingleSlideState(canonicalSlideId);
        }
        return { targetPartUri: partUri };
      }

      case 'insert_slide': {
        const requestedNum = /^p(\d+)$/.exec(mutation.slideId);
        const sldNum = this.pkg.allocateSlideNumericId(
          requestedNum ? Number.parseInt(requestedNum[1]!, 10) : undefined,
        );
        const canonicalSlideId = `p${sldNum}`;
        if (mutation.slideId !== canonicalSlideId) {
          this.slideAliasMap.set(mutation.slideId, canonicalSlideId);
        }

        const slidePartUri = this.pkg.allocatePartNumberedUri('ppt/slides', 'slide', 'xml');
        this.pkg.setXmlPart(slidePartUri, buildBlankSlideXml());
        this.pkg.ensureContentTypeOverride(slidePartUri, CT_SLIDE);

        const layoutUri = this.selectLayoutPartUri(mutation.layout);
        this.pkg.rels.addRelationship(slidePartUri, REL_TYPE_SLIDE_LAYOUT, layoutUri);
        this.registerSlideInPresentationDom(sldNum, slidePartUri, mutation.index);

        this.slideIdToPartUri.set(canonicalSlideId, slidePartUri);
        const parsedSlide = parseSlideFromPackage(
          this.pkg,
          this.inheritanceResolver,
          canonicalSlideId,
          slidePartUri,
        );
        this.state.slides.splice(mutation.index, 0, parsedSlide);
        return { targetPartUri: slidePartUri };
      }

      case 'duplicate_slide': {
        const srcCanonicalId = this.resolveCanonicalSlideId(mutation.sourceSlideId);
        const srcPartUri = this.resolveSlidePartUri(srcCanonicalId);
        const requestedNum = /^p(\d+)$/.exec(mutation.newSlideId);
        const sldNum = this.pkg.allocateSlideNumericId(
          requestedNum ? Number.parseInt(requestedNum[1]!, 10) : undefined,
        );
        const canonicalSlideId = `p${sldNum}`;
        if (mutation.newSlideId !== canonicalSlideId) {
          this.slideAliasMap.set(mutation.newSlideId, canonicalSlideId);
        }

        const newSlidePartUri = this.pkg.allocatePartNumberedUri('ppt/slides', 'slide', 'xml');
        const srcBytes = this.pkg.getRawBytes(srcPartUri);
        if (!srcBytes) {
          throw new Error(`Missing source slide bytes for ${srcPartUri}`);
        }
        this.pkg.setBinaryPart(newSlidePartUri, new Uint8Array(srcBytes));
        this.pkg.ensureContentTypeOverride(newSlidePartUri, CT_SLIDE);

        // Clone relationships preserving exact rId values so in-slide r:embed / r:id / r:link stay valid!
        for (const rel of this.pkg.rels.listRelationships(srcPartUri)) {
          if (rel.typeUri === REL_TYPE_NOTES_SLIDE && rel.targetMode !== 'External') {
            if (this.pkg.hasPart(rel.resolvedTarget)) {
              const newNotesUri = this.pkg.allocatePartNumberedUri(
                'ppt/notesSlides',
                'notesSlide',
                'xml',
              );
              const notesBytes = this.pkg.getRawBytes(rel.resolvedTarget)!;
              this.pkg.setBinaryPart(newNotesUri, new Uint8Array(notesBytes));
              this.pkg.ensureContentTypeOverride(newNotesUri, CT_NOTES_SLIDE);
              this.pkg.rels.addRelationship(newNotesUri, REL_TYPE_SLIDE, newSlidePartUri);
              for (const nRel of this.pkg.rels.listRelationships(rel.resolvedTarget)) {
                if (nRel.typeUri !== REL_TYPE_SLIDE) {
                  if (nRel.targetMode === 'External') {
                    this.pkg.rels.addRelationship(newNotesUri, nRel.typeUri, nRel.target, {
                      targetMode: 'External',
                      preferredId: nRel.rId,
                    });
                  } else {
                    this.pkg.rels.addRelationship(newNotesUri, nRel.typeUri, nRel.resolvedTarget, {
                      preferredId: nRel.rId,
                    });
                  }
                }
              }
              this.pkg.rels.addRelationship(newSlidePartUri, REL_TYPE_NOTES_SLIDE, newNotesUri, {
                preferredId: rel.rId,
              });
            }
          } else if (rel.targetMode === 'External') {
            this.pkg.rels.addRelationship(newSlidePartUri, rel.typeUri, rel.target, {
              targetMode: 'External',
              preferredId: rel.rId,
            });
          } else {
            this.pkg.rels.addRelationship(newSlidePartUri, rel.typeUri, rel.resolvedTarget, {
              preferredId: rel.rId,
            });
          }
        }

        this.registerSlideInPresentationDom(sldNum, newSlidePartUri, mutation.index);
        this.slideIdToPartUri.set(canonicalSlideId, newSlidePartUri);
        const parsedClone = parseSlideFromPackage(
          this.pkg,
          this.inheritanceResolver,
          canonicalSlideId,
          newSlidePartUri,
        );
        this.state.slides.splice(mutation.index, 0, parsedClone);
        return { targetPartUri: newSlidePartUri };
      }

      case 'move_slide': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const curIdx = this.state.slides.findIndex((s) => s.id === canonicalSlideId);
        if (curIdx < 0) {
          throw new Error(`Cannot move missing slide [${mutation.slideId}]`);
        }

        const presDoc = this.pkg.getMutableXmlDom('ppt/presentation.xml');
        const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
        if (sldIdLst) {
          const sldNumStr = canonicalSlideId.replace(/^p/, '');
          const sldIdEls = findDirectChildren(sldIdLst, 'sldId');
          const targetEl = sldIdEls.find((el) => getAttr(el, 'id') === sldNumStr);
          if (targetEl) {
            sldIdLst.removeChild(targetEl);
            const remaining = findDirectChildren(sldIdLst, 'sldId');
            if (mutation.targetIndex >= 0 && mutation.targetIndex < remaining.length) {
              sldIdLst.insertBefore(targetEl, remaining[mutation.targetIndex]!);
            } else {
              sldIdLst.appendChild(targetEl);
            }
          }
        }

        const [moved] = this.state.slides.splice(curIdx, 1);
        if (moved) {
          this.state.slides.splice(mutation.targetIndex, 0, moved);
        }
        return { targetPartUri: 'ppt/presentation.xml' };
      }

      case 'remove_slide': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);

        // Remove from presentation.xml & presentation.xml.rels
        const presDoc = this.pkg.getMutableXmlDom('ppt/presentation.xml');
        const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
        const sldNumStr = canonicalSlideId.replace(/^p/, '');
        if (sldIdLst) {
          const targetEl = findDirectChildren(sldIdLst, 'sldId').find(
            (el) => getAttr(el, 'id') === sldNumStr,
          );
          if (targetEl) {
            const rId = getAttr(targetEl, 'id', NS_R);
            sldIdLst.removeChild(targetEl);
            if (rId) {
              this.pkg.rels.removeRelationship('ppt/presentation.xml', rId);
            }
          }
          if (findDirectChildren(sldIdLst, 'sldId').length === 0) {
            docRoot(presDoc).removeChild(sldIdLst);
          }
        }

        // Remove dedicated notesSlide if owned by this slide
        for (const rel of this.pkg.rels.findRelationshipsByType(slidePartUri, REL_TYPE_NOTES_SLIDE)) {
          const notesUri = rel.resolvedTarget;
          this.pkg.deletePart(notesUri);
          this.pkg.deletePart(`ppt/notesSlides/_rels/${notesUri.split('/').pop()}.rels`);
          this.pkg.removeContentTypeOverride(notesUri);
        }

        this.pkg.deletePart(slidePartUri);
        this.pkg.deletePart(`ppt/slides/_rels/${slidePartUri.split('/').pop()}.rels`);
        this.pkg.removeContentTypeOverride(slidePartUri);
        this.slideIdToPartUri.delete(canonicalSlideId);

        const idx = this.state.slides.findIndex((s) => s.id === canonicalSlideId);
        if (idx >= 0) {
          this.state.slides.splice(idx, 1);
        }
        return { targetPartUri: slidePartUri };
      }

      case 'set_slide_skipped': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const slideRoot = docRoot(slideDoc);
        if (mutation.skipped) {
          slideRoot.setAttribute('show', '0');
        } else {
          slideRoot.removeAttribute('show');
        }
        const slideState = this.state.slides.find((s) => s.id === canonicalSlideId);
        if (slideState) {
          slideState.isHidden = mutation.skipped ? true : undefined;
        }
        return { targetPartUri: slidePartUri };
      }

      case 'set_slide_notes': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const existingNotesRel = this.pkg.rels.findRelationshipsByType(
          slidePartUri,
          REL_TYPE_NOTES_SLIDE,
        )[0];

        let notesUri: string;
        if (existingNotesRel && this.pkg.hasPart(existingNotesRel.resolvedTarget)) {
          notesUri = existingNotesRel.resolvedTarget;
          const notesDoc = this.pkg.getMutableXmlDom(notesUri);
          const spTree = findDirectChild(findDirectChild(notesDoc.documentElement, 'cSld'), 'spTree');
          let bodySp: Element | undefined;
          for (const sp of findDirectChildren(spTree, 'sp')) {
            const ph = findDirectChild(findDirectChild(findDirectChild(sp, 'nvSpPr'), 'nvPr'), 'ph');
            const phType = getAttr(ph, 'type');
            if (phType === 'body' || !ph) {
              bodySp = sp;
              break;
            }
          }
          if (bodySp) {
            const txBody =
              findDirectChild(bodySp, 'txBody') ?? appendChildEl(bodySp, createPEl(notesDoc, 'txBody'));
            setTxBodyPlainTextPreservingStyle(notesDoc, txBody, mutation.notesText);
          } else {
            this.pkg.setXmlPart(notesUri, buildNotesSlideXml(mutation.notesText));
          }
        } else {
          notesUri = this.pkg.allocatePartNumberedUri('ppt/notesSlides', 'notesSlide', 'xml');
          this.pkg.setXmlPart(notesUri, buildNotesSlideXml(mutation.notesText));
          this.pkg.ensureContentTypeOverride(notesUri, CT_NOTES_SLIDE);
          this.pkg.rels.addRelationship(notesUri, REL_TYPE_SLIDE, slidePartUri);
          if (this.pkg.hasPart('ppt/notesMasters/notesMaster1.xml')) {
            this.pkg.rels.addRelationship(
              notesUri,
              REL_TYPE_NOTES_MASTER,
              'ppt/notesMasters/notesMaster1.xml',
            );
          }
          this.pkg.rels.addRelationship(slidePartUri, REL_TYPE_NOTES_SLIDE, notesUri);
        }

        const slideState = this.state.slides.find((s) => s.id === canonicalSlideId);
        if (slideState) {
          const hasContent = mutation.notesText.trim().length > 0;
          slideState.hasNotes = hasContent ? true : undefined;
          slideState.notesText = hasContent ? mutation.notesText : undefined;
        }
        return { targetPartUri: notesUri };
      }

      case 'set_slide_background': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const cSld = findDirectChild(slideDoc.documentElement, 'cSld')!;
        removeChildrenByLocalNames(cSld, ['bg']);

        const bg = createPEl(slideDoc, 'bg');
        const bgPr = createPEl(slideDoc, 'bgPr');
        bgPr.appendChild(createSolidFillElement(slideDoc, mutation.colorHex, mutation.alpha));
        bgPr.appendChild(createAEl(slideDoc, 'effectLst'));
        bg.appendChild(bgPr);
        insertChildInOrder(cSld, bg, CSLD_CHILD_ORDER);

        const slideState = this.state.slides.find((s) => s.id === canonicalSlideId);
        if (slideState) {
          slideState.backgroundHex = mutation.colorHex;
          slideState.backgroundToken = mutation.colorHex;
        }
        return { targetPartUri: slidePartUri };
      }

      case 'insert_shape': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const cNvPrId = this.pkg.allocateCNvPrId(slidePartUri);
        const canonicalElementId = `${canonicalSlideId}_s${cNvPrId}`;
        this.elementAliasMap.set(mutation.elementId, {
          canonicalSlideId,
          cNvPrId,
          canonicalElementId,
        });

        const boundsEmu = boundsPtToEmu(mutation.bounds);
        const isTextBox = mutation.shapeType === 'TEXT_BOX';
        const prst = SHAPE_TYPE_TO_PRST[mutation.shapeType] ?? 'rect';
        const shapeName = isTextBox ? `TextBox ${cNvPrId}` : `Shape ${cNvPrId}`;
        const rawText = mutation.initialText ?? '';
        const paragraphsXml = rawText
          .replace(/\r\n/g, '\n')
          .replace(/\r/g, '\n')
          .split('\n')
          .map((line) =>
            line.length > 0
              ? `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXmlText(line)}</a:t></a:r></a:p>`
              : '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>',
          )
          .join('');

        const spXml = [
          `<p:sp xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`,
          '  <p:nvSpPr>',
          `    <p:cNvPr id="${cNvPrId}" name="${escapeXmlAttr(shapeName)}"/>`,
          `    <p:cNvSpPr${isTextBox ? ' txBox="1"' : ''}/>`,
          '    <p:nvPr/>',
          '  </p:nvSpPr>',
          '  <p:spPr>',
          `    <a:xfrm><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></a:xfrm>`,
          `    <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`,
          isTextBox ? '    <a:noFill/>' : '',
          '  </p:spPr>',
          `  <p:txBody><a:bodyPr wrap="square"${isTextBox ? ' rtlCol="0"' : ''}/><a:lstStyle/>${paragraphsXml}</p:txBody>`,
          '</p:sp>',
        ].join('\n');

        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const spEl = importFragmentElement(slideDoc, spXml);
        appendDrawableToSpTree(spTree, spEl);
        this.refreshSingleElementState(canonicalSlideId, slidePartUri, spEl, canonicalElementId);
        return { targetPartUri: slidePartUri, boundsEmu };
      }

      case 'insert_image': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const cNvPrId = this.pkg.allocateCNvPrId(slidePartUri);
        const canonicalElementId = `${canonicalSlideId}_s${cNvPrId}`;
        this.elementAliasMap.set(mutation.elementId, {
          canonicalSlideId,
          cNvPrId,
          canonicalElementId,
        });

        const boundsEmu = boundsPtToEmu(mutation.bounds);
        const { mediaUri } = this.resolveMediaPartForImage(mutation.sourceUri);
        const rId = this.pkg.rels.addRelationship(slidePartUri, REL_TYPE_IMAGE, mediaUri);

        const picXml = [
          `<p:pic xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`,
          '  <p:nvPicPr>',
          `    <p:cNvPr id="${cNvPrId}" name="Picture ${cNvPrId}"/>`,
          '    <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>',
          '    <p:nvPr/>',
          '  </p:nvPicPr>',
          '  <p:blipFill>',
          `    <a:blip r:embed="${rId}"/>`,
          '    <a:stretch><a:fillRect/></a:stretch>',
          '  </p:blipFill>',
          '  <p:spPr>',
          `    <a:xfrm><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></a:xfrm>`,
          '    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
          '  </p:spPr>',
          '</p:pic>',
        ].join('\n');

        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const picEl = importFragmentElement(slideDoc, picXml);
        appendDrawableToSpTree(spTree, picEl);
        this.refreshSingleElementState(canonicalSlideId, slidePartUri, picEl, canonicalElementId);
        return { targetPartUri: slidePartUri, boundsEmu };
      }

      case 'replace_image': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const picEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!picEl || localNameOf(picEl) !== 'pic') {
          throw new Error(`Image element [${mutation.elementId}] not found`);
        }

        const { mediaUri, mediaBytes, mimeType } = this.resolveMediaPartForImage(mutation.sourceUri);
        let blipFill = findDirectChild(picEl, 'blipFill');
        if (!blipFill) {
          blipFill = createPEl(slideDoc, 'blipFill');
          const spPrNode = findDirectChild(picEl, 'spPr');
          if (spPrNode) {
            picEl.insertBefore(blipFill, spPrNode);
          } else {
            picEl.appendChild(blipFill);
          }
        }
        let blip = findDirectChild(blipFill, 'blip');
        if (!blip) {
          blip = createAEl(slideDoc, 'blip');
          insertChildInOrder(blipFill, blip, BLIPFILL_CHILD_ORDER);
        }

        const oldEmbedRId = getAttr(blip, 'embed', NS_R);
        const oldLinkRId = getAttr(blip, 'link', NS_R);
        const oldRIds = [oldEmbedRId, oldLinkRId].filter((id): id is string => Boolean(id));

        const newRId = this.pkg.rels.ensureRelationship(
          target.slidePartUri,
          REL_TYPE_IMAGE,
          mediaUri,
        );
        if (oldLinkRId) {
          blip.removeAttributeNS(NS_R, 'link');
          blip.removeAttribute('r:link');
        }
        setRAttr(slideDoc, blip, 'embed', newRId);

        // Compute global frame dimensions in pt (handling both top-level and scaled <p:grpSp> children)
        const spPr = findDirectChild(picEl, 'spPr');
        const xfrm = findDirectChild(spPr, 'xfrm');
        const off = findDirectChild(xfrm, 'off');
        const ext = findDirectChild(xfrm, 'ext');
        const localEmu: OoxmlBoundsEmu = {
          x: getIntAttr(off, 'x') ?? 0,
          y: getIntAttr(off, 'y') ?? 0,
          cx: getIntAttr(ext, 'cx') ?? 0,
          cy: getIntAttr(ext, 'cy') ?? 0,
        };
        const parentTransform = computeParentAffineTransformForDomNode(picEl);
        const globalFramePt = projectLocalEmuToGlobalPt(localEmu, parentTransform);

        removeChildrenByLocalNames(blipFill, ['srcRect', 'tile']);
        if (!findDirectChild(blipFill, 'stretch')) {
          const stretchEl = createAEl(slideDoc, 'stretch');
          stretchEl.appendChild(createAEl(slideDoc, 'fillRect'));
          insertChildInOrder(blipFill, stretchEl, BLIPFILL_CHILD_ORDER);
        }

        if (mutation.cropToFit) {
          const dims = sniffImageDimensions(mediaBytes, mimeType);
          if (dims && dims.width > 0 && dims.height > 0) {
            const srcRect = computeCenterCropSrcRect(
              dims.width,
              dims.height,
              globalFramePt.width,
              globalFramePt.height,
            );
            if (srcRect.l > 0 || srcRect.t > 0 || srcRect.r > 0 || srcRect.b > 0) {
              const srcRectEl = createAEl(slideDoc, 'srcRect');
              if (srcRect.l > 0) srcRectEl.setAttribute('l', String(srcRect.l));
              if (srcRect.t > 0) srcRectEl.setAttribute('t', String(srcRect.t));
              if (srcRect.r > 0) srcRectEl.setAttribute('r', String(srcRect.r));
              if (srcRect.b > 0) srcRectEl.setAttribute('b', String(srcRect.b));
              insertChildInOrder(blipFill, srcRectEl, BLIPFILL_CHILD_ORDER);
            }
          }
        }

        // Clean up old unreferenced relationship(s) and orphan media if ref-count drops to 0
        const retiredRIds = oldRIds.filter((id) => id !== newRId);
        if (retiredRIds.length > 0) {
          this.cleanupUnreferencedSlideRelationships(
            target.slidePartUri,
            slideDoc.documentElement,
            retiredRIds,
          );
        }

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          picEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_image_alt_title': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const picEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!picEl) {
          throw new Error(`Image element [${mutation.elementId}] not found`);
        }
        const cNvPr = findDirectChild(findDirectChild(picEl, 'nvPicPr'), 'cNvPr');
        if (cNvPr) {
          cNvPr.setAttribute('descr', mutation.altTitle);
          cNvPr.setAttribute('title', mutation.altTitle);
        }
        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          picEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'insert_line': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const cNvPrId = this.pkg.allocateCNvPrId(slidePartUri);
        const canonicalElementId = `${canonicalSlideId}_s${cNvPrId}`;
        this.elementAliasMap.set(mutation.elementId, {
          canonicalSlideId,
          cNvPrId,
          canonicalElementId,
        });

        const boundsEmu: OoxmlBoundsEmu = {
          x: ptToEmu(Math.min(mutation.startX, mutation.endX)),
          y: ptToEmu(Math.min(mutation.startY, mutation.endY)),
          cx: ptToEmu(Math.abs(mutation.endX - mutation.startX)),
          cy: ptToEmu(Math.abs(mutation.endY - mutation.startY)),
        };
        const flipH = mutation.endX < mutation.startX;
        const flipV = mutation.endY < mutation.startY;
        const prst = lineCategoryToPrst(mutation.lineCategory);

        const cxnXml = [
          `<p:cxnSp xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`,
          '  <p:nvCxnSpPr>',
          `    <p:cNvPr id="${cNvPrId}" name="Connector ${cNvPrId}"/>`,
          '    <p:cNvCxnSpPr/>',
          '    <p:nvPr/>',
          '  </p:nvCxnSpPr>',
          '  <p:spPr>',
          `    <a:xfrm${flipH ? ' flipH="1"' : ''}${flipV ? ' flipV="1"' : ''}><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></a:xfrm>`,
          `    <a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`,
          '    <a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
          '  </p:spPr>',
          '</p:cxnSp>',
        ].join('\n');

        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const cxnEl = importFragmentElement(slideDoc, cxnXml);
        appendDrawableToSpTree(spTree, cxnEl);
        this.refreshSingleElementState(canonicalSlideId, slidePartUri, cxnEl, canonicalElementId);
        return { targetPartUri: slidePartUri, boundsEmu };
      }

      case 'update_line_endpoints': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const lineEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!lineEl) {
          throw new Error(`Line element [${mutation.elementId}] not found`);
        }

        const globalBox: BoundsPt = {
          left: Math.min(mutation.startX, mutation.endX),
          top: Math.min(mutation.startY, mutation.endY),
          width: Math.abs(mutation.endX - mutation.startX),
          height: Math.abs(mutation.endY - mutation.startY),
        };
        const parentTransform = computeParentAffineTransformForDomNode(lineEl);
        const localEmu = inverseProjectGlobalPtToLocalEmu(globalBox, parentTransform);

        const spPr = findDirectChild(lineEl, 'spPr') ?? appendChildEl(lineEl, createPEl(slideDoc, 'spPr'));
        let xfrm = findDirectChild(spPr, 'xfrm');
        if (!xfrm) {
          xfrm = createAEl(slideDoc, 'xfrm');
          insertChildInOrder(spPr, xfrm, SPPR_CHILD_ORDER);
        }
        if (mutation.endX < mutation.startX) {
          xfrm.setAttribute('flipH', '1');
        } else {
          xfrm.removeAttribute('flipH');
        }
        if (mutation.endY < mutation.startY) {
          xfrm.setAttribute('flipV', '1');
        } else {
          xfrm.removeAttribute('flipV');
        }

        const off = findDirectChild(xfrm, 'off') ?? appendChildEl(xfrm, createAEl(slideDoc, 'off'));
        off.setAttribute('x', String(localEmu.x));
        off.setAttribute('y', String(localEmu.y));
        const ext = findDirectChild(xfrm, 'ext') ?? appendChildEl(xfrm, createAEl(slideDoc, 'ext'));
        ext.setAttribute('cx', String(localEmu.cx));
        ext.setAttribute('cy', String(localEmu.cy));

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          lineEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri, boundsEmu: boundsPtToEmu(globalBox) };
      }

      case 'set_line_connection': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const connTarget = this.resolveElementTarget(mutation.slideId, mutation.targetElementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const lineEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!lineEl) {
          throw new Error(`Connector element [${mutation.elementId}] not found`);
        }

        const nvCxnSpPr = findDirectChild(lineEl, 'nvCxnSpPr');
        const cNvCxnSpPr = findDirectChild(nvCxnSpPr, 'cNvCxnSpPr');
        if (!cNvCxnSpPr) {
          throw new Error(`Element [${mutation.elementId}] is not a connectable <p:cxnSp>`);
        }

        const tagName = mutation.endpoint === 'start' ? 'stCxn' : 'endCxn';
        removeChildrenByLocalNames(cNvCxnSpPr, [tagName]);
        const cxnBind = createAEl(slideDoc, tagName);
        cxnBind.setAttribute('id', String(connTarget.cNvPrId));
        cxnBind.setAttribute('idx', String(mutation.siteIndex));
        insertChildInOrder(cNvCxnSpPr, cxnBind, CNVCXNSPPR_CHILD_ORDER);

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          lineEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_line_style': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const lineEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!lineEl) {
          throw new Error(`Line element [${mutation.elementId}] not found`);
        }
        const spPr = findDirectChild(lineEl, 'spPr') ?? appendChildEl(lineEl, createPEl(slideDoc, 'spPr'));
        patchLnElement(slideDoc, spPr, {
          ...(mutation.strokeHex !== undefined ? { strokeHex: mutation.strokeHex } : {}),
          ...(mutation.weightPt !== undefined ? { weightPt: mutation.weightPt } : {}),
          ...(mutation.dashStyle !== undefined ? { dashStyle: mutation.dashStyle } : {}),
          ...(mutation.startArrow !== undefined ? { startArrow: mutation.startArrow } : {}),
          ...(mutation.endArrow !== undefined ? { endArrow: mutation.endArrow } : {}),
        });

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          lineEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'insert_table': {
        const canonicalSlideId = this.resolveCanonicalSlideId(mutation.slideId);
        const slidePartUri = this.resolveSlidePartUri(canonicalSlideId);
        const cNvPrId = this.pkg.allocateCNvPrId(slidePartUri);
        const canonicalElementId = `${canonicalSlideId}_s${cNvPrId}`;
        this.elementAliasMap.set(mutation.elementId, {
          canonicalSlideId,
          cNvPrId,
          canonicalElementId,
        });

        const boundsEmu = boundsPtToEmu(mutation.bounds);
        const colW = Math.floor(boundsEmu.cx / mutation.columns);
        const lastColW = boundsEmu.cx - colW * (mutation.columns - 1);
        const rowH = Math.floor(boundsEmu.cy / mutation.rows);
        const lastRowH = boundsEmu.cy - rowH * (mutation.rows - 1);

        const gridColsXml = Array.from(
          { length: mutation.columns },
          (_, c) => `<a:gridCol w="${c === mutation.columns - 1 ? lastColW : colW}"/>`,
        ).join('');

        const cellXml =
          '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p></a:txBody><a:tcPr/></a:tc>';
        const rowsXml = Array.from(
          { length: mutation.rows },
          (_, r) =>
            `<a:tr h="${r === mutation.rows - 1 ? lastRowH : rowH}">${cellXml.repeat(mutation.columns)}</a:tr>`,
        ).join('');

        const gfXml = [
          `<p:graphicFrame xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">`,
          '  <p:nvGraphicFramePr>',
          `    <p:cNvPr id="${cNvPrId}" name="Table ${cNvPrId}"/>`,
          '    <p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>',
          '    <p:nvPr/>',
          '  </p:nvGraphicFramePr>',
          `  <p:xfrm><a:off x="${boundsEmu.x}" y="${boundsEmu.y}"/><a:ext cx="${boundsEmu.cx}" cy="${boundsEmu.cy}"/></p:xfrm>`,
          '  <a:graphic>',
          '    <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">',
          '      <a:tbl>',
          '        <a:tblPr firstRow="1" bandRow="1"/>',
          `        <a:tblGrid>${gridColsXml}</a:tblGrid>`,
          `        ${rowsXml}`,
          '      </a:tbl>',
          '    </a:graphicData>',
          '  </a:graphic>',
          '</p:graphicFrame>',
        ].join('\n');

        const slideDoc = this.pkg.getMutableXmlDom(slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const gfEl = importFragmentElement(slideDoc, gfXml);
        appendDrawableToSpTree(spTree, gfEl);
        this.refreshSingleElementState(canonicalSlideId, slidePartUri, gfEl, canonicalElementId);
        return { targetPartUri: slidePartUri, boundsEmu };
      }

      case 'table_insert_row':
      case 'table_remove_row':
      case 'table_insert_column':
      case 'table_remove_column':
      case 'table_merge_cells':
      case 'set_table_cell_fill': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const gfEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        const tbl = findDirectChild(
          findDirectChild(findDirectChild(gfEl, 'graphic'), 'graphicData'),
          'tbl',
        );
        if (!gfEl || !tbl) {
          throw new Error(`Table element [${mutation.elementId}] not found`);
        }

        if (mutation.type === 'table_insert_row') {
          const trs = findDirectChildren(tbl, 'tr');
          const cols =
            findDirectChildren(findDirectChild(tbl, 'tblGrid'), 'gridCol').length ||
            (trs[0] ? findDirectChildren(trs[0], 'tc').length : 1) ||
            1;
          const refTr =
            (mutation.rowIndex > 0 ? trs[mutation.rowIndex - 1] : trs[0]) ?? trs[trs.length - 1];
          const refTcs = findDirectChildren(refTr, 'tc');
          const defaultRowH = getIntAttr(refTr, 'h') ?? ptToEmu(36);

          const trEl = createAEl(slideDoc, 'tr');
          trEl.setAttribute('h', String(defaultRowH));
          for (let c = 0; c < cols; c += 1) {
            trEl.appendChild(createStyledEmptyTableCellDom(slideDoc, refTcs[c]));
          }

          if (mutation.rowIndex >= 0 && mutation.rowIndex < trs.length) {
            tbl.insertBefore(trEl, trs[mutation.rowIndex]!);
          } else {
            tbl.appendChild(trEl);
          }
          syncTableGraphicFrameHeightFromRows(slideDoc, gfEl, tbl);
        } else if (mutation.type === 'table_remove_row') {
          const trs = findDirectChildren(tbl, 'tr');
          const victim = trs[mutation.rowIndex];
          if (victim) {
            tbl.removeChild(victim);
            syncTableGraphicFrameHeightFromRows(slideDoc, gfEl, tbl);
          }
        } else if (mutation.type === 'table_insert_column') {
          let tblGrid = findDirectChild(tbl, 'tblGrid');
          if (!tblGrid) {
            tblGrid = createAEl(slideDoc, 'tblGrid');
            const firstTr = findDirectChild(tbl, 'tr');
            tbl.insertBefore(tblGrid, firstTr);
          }
          const gridCols = findDirectChildren(tblGrid, 'gridCol');
          const totalCx = getTableTotalWidthEmu(gfEl, tblGrid);
          const refGridCol =
            (mutation.colIndex > 0 ? gridCols[mutation.colIndex - 1] : gridCols[0]) ??
            gridCols[gridCols.length - 1];
          const provisionalColW =
            getIntAttr(refGridCol, 'w') ??
            Math.max(1, Math.round(totalCx / Math.max(1, gridCols.length)));

          const newCol = createAEl(slideDoc, 'gridCol');
          newCol.setAttribute('w', String(provisionalColW));
          if (mutation.colIndex >= 0 && mutation.colIndex < gridCols.length) {
            tblGrid.insertBefore(newCol, gridCols[mutation.colIndex]!);
          } else {
            tblGrid.appendChild(newCol);
          }
          rescaleGridColsToTotalWidth(slideDoc, gfEl, tblGrid, totalCx);

          for (const tr of findDirectChildren(tbl, 'tr')) {
            const tcs = findDirectChildren(tr, 'tc');
            const refTc =
              (mutation.colIndex > 0 ? tcs[mutation.colIndex - 1] : tcs[0]) ??
              tcs[tcs.length - 1];
            const tcEl = createStyledEmptyTableCellDom(slideDoc, refTc);
            if (mutation.colIndex >= 0 && mutation.colIndex < tcs.length) {
              tr.insertBefore(tcEl, tcs[mutation.colIndex]!);
            } else {
              tr.appendChild(tcEl);
            }
          }
        } else if (mutation.type === 'table_remove_column') {
          const tblGrid = findDirectChild(tbl, 'tblGrid');
          const gridCols = findDirectChildren(tblGrid, 'gridCol');
          const totalCx = getTableTotalWidthEmu(gfEl, tblGrid);
          if (tblGrid && gridCols[mutation.colIndex]) {
            tblGrid.removeChild(gridCols[mutation.colIndex]!);
            rescaleGridColsToTotalWidth(slideDoc, gfEl, tblGrid, totalCx);
          }
          for (const tr of findDirectChildren(tbl, 'tr')) {
            const tcs = findDirectChildren(tr, 'tc');
            if (tcs[mutation.colIndex]) {
              tr.removeChild(tcs[mutation.colIndex]!);
            }
          }
        } else if (mutation.type === 'table_merge_cells') {
          const trs = findDirectChildren(tbl, 'tr');
          for (let r = mutation.startRow; r < mutation.startRow + mutation.rowSpan; r += 1) {
            const tcs = findDirectChildren(trs[r], 'tc');
            for (let c = mutation.startCol; c < mutation.startCol + mutation.colSpan; c += 1) {
              const tc = tcs[c];
              if (!tc) continue;
              if (r === mutation.startRow && c === mutation.startCol) {
                tc.removeAttribute('hMerge');
                tc.removeAttribute('vMerge');
                if (mutation.rowSpan > 1) {
                  tc.setAttribute('rowSpan', String(mutation.rowSpan));
                } else {
                  tc.removeAttribute('rowSpan');
                }
                if (mutation.colSpan > 1) {
                  tc.setAttribute('gridSpan', String(mutation.colSpan));
                } else {
                  tc.removeAttribute('gridSpan');
                }
              } else {
                tc.removeAttribute('rowSpan');
                tc.removeAttribute('gridSpan');
                if (r === mutation.startRow) {
                  tc.removeAttribute('vMerge');
                  tc.setAttribute('hMerge', '1');
                } else if (c === mutation.startCol) {
                  tc.removeAttribute('hMerge');
                  tc.setAttribute('vMerge', '1');
                } else {
                  tc.setAttribute('vMerge', '1');
                  tc.setAttribute('hMerge', '1');
                }
                clearTableSlaveCellTxBody(slideDoc, tc);
              }
            }
          }
        } else if (mutation.type === 'set_table_cell_fill') {
          const tr = findDirectChildren(tbl, 'tr')[mutation.row];
          const tc = findDirectChildren(tr, 'tc')[mutation.col];
          if (tc) {
            let tcPr = findDirectChild(tc, 'tcPr');
            if (!tcPr) {
              tcPr = createAEl(slideDoc, 'tcPr');
              insertChildInOrder(tc, tcPr, TC_CHILD_ORDER);
            }
            removeChildrenByLocalNames(tcPr, FILL_NODE_NAMES);
            insertChildInOrder(
              tcPr,
              createSolidFillElement(slideDoc, mutation.colorHex),
              TCPR_CHILD_ORDER,
            );
          }
        }

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          gfEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'update_bounds': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom) {
          throw new Error(`Element [${mutation.elementId}] not found for update_bounds`);
        }

        const parentTransform = computeParentAffineTransformForDomNode(elDom);
        const localEmu = inverseProjectGlobalPtToLocalEmu(mutation.bounds, parentTransform);
        const lname = localNameOf(elDom);

        let xfrm: Element;
        if (lname === 'graphicFrame') {
          const foundXfrm = findDirectChild(elDom, 'xfrm');
          if (foundXfrm) {
            xfrm = foundXfrm;
          } else {
            xfrm = createPEl(slideDoc, 'xfrm');
            elDom.insertBefore(xfrm, findDirectChild(elDom, 'graphic'));
          }
        } else if (lname === 'grpSp') {
          const grpSpPr =
            findDirectChild(elDom, 'grpSpPr') ?? appendChildEl(elDom, createPEl(slideDoc, 'grpSpPr'));
          xfrm = findDirectChild(grpSpPr, 'xfrm') ?? appendChildEl(grpSpPr, createAEl(slideDoc, 'xfrm'));
          // Preserve chOff/chExt so group children scale proportionally when group resizes
          if (!findDirectChild(xfrm, 'chOff')) {
            const prevOff = findDirectChild(xfrm, 'off');
            const chOff = createAEl(slideDoc, 'chOff');
            chOff.setAttribute('x', getAttr(prevOff, 'x') ?? String(localEmu.x));
            chOff.setAttribute('y', getAttr(prevOff, 'y') ?? String(localEmu.y));
            xfrm.appendChild(chOff);
          }
          if (!findDirectChild(xfrm, 'chExt')) {
            const prevExt = findDirectChild(xfrm, 'ext');
            const chExt = createAEl(slideDoc, 'chExt');
            chExt.setAttribute('cx', getAttr(prevExt, 'cx') ?? String(localEmu.cx));
            chExt.setAttribute('cy', getAttr(prevExt, 'cy') ?? String(localEmu.cy));
            xfrm.appendChild(chExt);
          }
        } else {
          const spPr = findDirectChild(elDom, 'spPr') ?? appendChildEl(elDom, createPEl(slideDoc, 'spPr'));
          const foundXfrm = findDirectChild(spPr, 'xfrm');
          if (foundXfrm) {
            xfrm = foundXfrm;
          } else {
            xfrm = createAEl(slideDoc, 'xfrm');
            insertChildInOrder(spPr, xfrm, SPPR_CHILD_ORDER);
          }
        }

        const off = findDirectChild(xfrm, 'off') ?? insertBeforeEl(xfrm, createAEl(slideDoc, 'off'), xfrm.firstChild);
        off.setAttribute('x', String(localEmu.x));
        off.setAttribute('y', String(localEmu.y));
        const ext = findDirectChild(xfrm, 'ext') ?? insertBeforeEl(xfrm, createAEl(slideDoc, 'ext'), off.nextSibling);
        ext.setAttribute('cx', String(localEmu.cx));
        ext.setAttribute('cy', String(localEmu.cy));

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          elDom,
          target.canonicalElementId,
        );
        return {
          targetPartUri: target.slidePartUri,
          boundsEmu: boundsPtToEmu(mutation.bounds),
        };
      }

      case 'update_element_meta': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom) {
          throw new Error(`Element [${mutation.elementId}] not found for update_element_meta`);
        }

        if (mutation.rotationDeg !== undefined) {
          const lname = localNameOf(elDom);
          const xfrm =
            lname === 'graphicFrame'
              ? findDirectChild(elDom, 'xfrm')
              : lname === 'grpSp'
                ? findDirectChild(findDirectChild(elDom, 'grpSpPr'), 'xfrm')
                : findDirectChild(findDirectChild(elDom, 'spPr'), 'xfrm');
          if (xfrm) {
            const rotUnits = Math.round(mutation.rotationDeg * 60_000);
            if (rotUnits === 0) {
              xfrm.removeAttribute('rot');
            } else {
              xfrm.setAttribute('rot', String(rotUnits));
            }
          }
        }

        const nv =
          findDirectChild(elDom, 'nvSpPr') ??
          findDirectChild(elDom, 'nvPicPr') ??
          findDirectChild(elDom, 'nvCxnSpPr') ??
          findDirectChild(elDom, 'nvGraphicFramePr') ??
          findDirectChild(elDom, 'nvGrpSpPr');
        const cNvPr = findDirectChild(nv, 'cNvPr');
        if (cNvPr) {
          if (mutation.title !== undefined) {
            cNvPr.setAttribute('title', mutation.title);
          }
          if (mutation.description !== undefined) {
            cNvPr.setAttribute('descr', mutation.description);
          }
        }

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          elDom,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'reorder_element': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom || !isElementNode(elDom.parentNode)) {
          throw new Error(`Element [${mutation.elementId}] not found for reorder_element`);
        }

        const parent = elDom.parentNode;
        const drawables = findDirectChildren(parent).filter((c) =>
          DRAWABLE_SPTREE_NAMES.has(localNameOf(c)),
        );
        const idx = drawables.indexOf(elDom);
        if (idx >= 0 && drawables.length > 1) {
          if (mutation.action === 'FRONT') {
            appendDrawableToSpTree(parent, elDom);
          } else if (mutation.action === 'BACK') {
            const first = drawables[0]!;
            if (first !== elDom) parent.insertBefore(elDom, first);
          } else if (mutation.action === 'FORWARD' && idx < drawables.length - 1) {
            const next = drawables[idx + 1]!;
            parent.insertBefore(elDom, next.nextSibling);
          } else if (mutation.action === 'BACKWARD' && idx > 0) {
            const prev = drawables[idx - 1]!;
            parent.insertBefore(elDom, prev);
          }
        }

        this.refreshSingleSlideState(target.canonicalSlideId);
        return { targetPartUri: target.slidePartUri };
      }

      case 'duplicate_element': {
        const srcTarget = this.resolveElementTarget(mutation.slideId, mutation.sourceElementId);
        const slideDoc = this.pkg.getMutableXmlDom(srcTarget.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const srcDom = findDrawableElementByCNvPrId(spTree, srcTarget.cNvPrId);
        if (!srcDom) {
          throw new Error(`Source element [${mutation.sourceElementId}] not found`);
        }

        const clonedDom = srcDom.cloneNode(true) as Element;
        const rootNewId = this.pkg.allocateCNvPrId(srcTarget.slidePartUri);
        const isGrp = localNameOf(clonedDom) === 'grpSp';
        const canonicalNewId = `${srcTarget.canonicalSlideId}_${isGrp ? 'g' : 's'}${rootNewId}`;

        this.elementAliasMap.set(mutation.newElementId, {
          canonicalSlideId: srcTarget.canonicalSlideId,
          cNvPrId: rootNewId,
          canonicalElementId: canonicalNewId,
        });

        // Reassign unique cNvPr IDs on cloned root and any nested group descendants
        const allCNvPrs = findDescendants(clonedDom, 'cNvPr');
        allCNvPrs.forEach((cNvPr, index) => {
          const assigned =
            index === 0 ? rootNewId : this.pkg.allocateCNvPrId(srcTarget.slidePartUri);
          cNvPr.setAttribute('id', String(assigned));
        });

        const container = isElementNode(srcDom.parentNode) ? srcDom.parentNode : spTree;
        appendDrawableToSpTree(container, clonedDom);
        this.refreshSingleSlideState(srcTarget.canonicalSlideId);
        return { targetPartUri: srcTarget.slidePartUri };
      }

      case 'remove_element': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom || !elDom.parentNode) {
          throw new Error(`Element [${mutation.elementId}] missing in slide [${mutation.slideId}]`);
        }

        const rIdsBefore = collectReferencedRIdsInSlide(elDom);
        elDom.parentNode.removeChild(elDom);

        // Reference-counted orphan relationship & media cleanup
        if (rIdsBefore.size > 0) {
          this.cleanupUnreferencedSlideRelationships(
            target.slidePartUri,
            slideDoc.documentElement,
            rIdsBefore,
          );
        }

        this.refreshSingleSlideState(target.canonicalSlideId);
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_text':
      case 'set_text_style':
      case 'set_paragraph_style':
      case 'apply_list_preset':
      case 'remove_list': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom) {
          throw new Error(`Element [${mutation.elementId}] not found for ${mutation.type}`);
        }

        let txBody: Element | null = null;
        const cellCoord =
          'cell' in mutation && mutation.cell !== undefined ? mutation.cell : undefined;
        if (cellCoord) {
          const tbl = findDirectChild(
            findDirectChild(findDirectChild(elDom, 'graphic'), 'graphicData'),
            'tbl',
          );
          const tr = findDirectChildren(tbl, 'tr')[cellCoord.row];
          const tc = findDirectChildren(tr, 'tc')[cellCoord.col];
          txBody = findDirectChild(tc, 'txBody');
        } else {
          txBody = findDirectChild(elDom, 'txBody');
        }

        if (!txBody) {
          throw new Error(`Target [${mutation.elementId}] has no editable <txBody>`);
        }

        if (mutation.type === 'set_text') {
          setTxBodyPlainTextPreservingStyle(slideDoc, txBody, mutation.text);
        } else if (mutation.type === 'set_text_style') {
          applyTextStyleByUtf16Range(
            slideDoc,
            txBody,
            mutation.startOffset,
            mutation.endOffset,
            mutation.style,
          );
        } else if (mutation.type === 'set_paragraph_style') {
          applyParagraphStylePatch(
            slideDoc,
            txBody,
            mutation.startOffset,
            mutation.endOffset,
            mutation.style,
          );
        } else if (mutation.type === 'apply_list_preset') {
          applyListPresetDom(
            slideDoc,
            txBody,
            mutation.preset,
            mutation.startOffset,
            mutation.endOffset,
          );
        } else if (mutation.type === 'remove_list') {
          removeListDom(slideDoc, txBody, mutation.startOffset, mutation.endOffset);
        }

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          elDom,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_shape_fill': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const spEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!spEl) {
          throw new Error(`Shape [${mutation.elementId}] not found for set_shape_fill`);
        }
        const spPr = findDirectChild(spEl, 'spPr') ?? appendChildEl(spEl, createPEl(slideDoc, 'spPr'));
        removeChildrenByLocalNames(spPr, FILL_NODE_NAMES);
        if (mutation.colorHex === null) {
          insertChildInOrder(spPr, createAEl(slideDoc, 'noFill'), SPPR_CHILD_ORDER);
        } else {
          insertChildInOrder(
            spPr,
            createSolidFillElement(slideDoc, mutation.colorHex, mutation.alpha),
            SPPR_CHILD_ORDER,
          );
        }

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          spEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_shape_border': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const elDom = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        if (!elDom) {
          throw new Error(`Element [${mutation.elementId}] not found for set_shape_border`);
        }
        const spPr = findDirectChild(elDom, 'spPr') ?? appendChildEl(elDom, createPEl(slideDoc, 'spPr'));
        patchLnElement(slideDoc, spPr, {
          ...(mutation.strokeHex !== undefined ? { strokeHex: mutation.strokeHex } : {}),
          ...(mutation.weightPt !== undefined ? { weightPt: mutation.weightPt } : {}),
          ...(mutation.dashStyle !== undefined ? { dashStyle: mutation.dashStyle } : {}),
        });

        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          elDom,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'set_content_alignment': {
        const target = this.resolveElementTarget(mutation.slideId, mutation.elementId);
        const slideDoc = this.pkg.getMutableXmlDom(target.slidePartUri);
        const spTree = findDirectChild(findDirectChild(slideDoc.documentElement, 'cSld'), 'spTree')!;
        const spEl = findDrawableElementByCNvPrId(spTree, target.cNvPrId);
        const txBody = findDirectChild(spEl, 'txBody');
        const bodyPr = findDirectChild(txBody, 'bodyPr');
        if (!spEl || !bodyPr) {
          throw new Error(`Shape [${mutation.elementId}] has no <a:bodyPr>`);
        }
        bodyPr.setAttribute('anchor', CONTENT_ALIGN_TO_ANCHOR[mutation.alignment]);
        this.refreshSingleElementState(
          target.canonicalSlideId,
          target.slidePartUri,
          spEl,
          target.canonicalElementId,
        );
        return { targetPartUri: target.slidePartUri };
      }

      case 'configure_deck_session': {
        const presDoc = this.pkg.getMutableXmlDom('ppt/presentation.xml');
        const presRoot = docRoot(presDoc);
        let sldSz = findDirectChild(presRoot, 'sldSz');
        if (!sldSz) {
          sldSz = createPEl(presDoc, 'sldSz');
          insertChildInOrder(presRoot, sldSz, PRESENTATION_CHILD_ORDER);
        }
        sldSz.setAttribute('cx', String(ptToEmu(mutation.widthPt)));
        sldSz.setAttribute('cy', String(ptToEmu(mutation.heightPt)));
        this.state.widthPt = mutation.widthPt;
        this.state.heightPt = mutation.heightPt;
        return { targetPartUri: 'ppt/presentation.xml' };
      }

      case 'insert_svg_fragment': {
        return this.applyMutation({
          type: 'insert_shape',
          slideId: mutation.slideId,
          elementId: mutation.fragmentId,
          shapeType: 'RECTANGLE',
          bounds: mutation.bounds,
          initialText: '[SVG_DRAWINGML_FRAGMENT]',
        });
      }

      case 'insert_formula': {
        return this.applyMutation({
          type: 'insert_shape',
          slideId: mutation.slideId,
          elementId: mutation.elementId,
          shapeType: 'TEXT_BOX',
          bounds: mutation.bounds,
          initialText: mutation.latex,
        });
      }

      case 'insert_native_chart': {
        return this.applyMutation({
          type: 'insert_shape',
          slideId: mutation.slideId,
          elementId: mutation.elementId,
          shapeType: 'RECTANGLE',
          bounds: mutation.bounds,
          initialText: mutation.spec.title ?? `[CHART:${mutation.spec.chartType}]`,
        });
      }

      case 'add_structured_slide': {
        const res = this.applyMutation({
          type: 'insert_slide',
          slideId: mutation.slideId,
          index: this.state.slides.length,
        });
        let idx = 0;
        for (const [slotKey, slotVal] of Object.entries(mutation.slots)) {
          const text = typeof slotVal === 'string' ? slotVal : (slotVal.text ?? '');
          this.applyMutation({
            type: 'insert_shape',
            slideId: mutation.slideId,
            elementId: `${mutation.slideId}_${slotKey}`,
            shapeType: 'TEXT_BOX',
            bounds: { left: 48, top: 36 + idx * 72, width: 864, height: 56 },
            initialText: text,
          });
          idx += 1;
        }
        if (mutation.options?.backgroundHex) {
          this.applyMutation({
            type: 'set_slide_background',
            slideId: mutation.slideId,
            colorHex: mutation.options.backgroundHex,
          });
        }
        if (mutation.options?.notes) {
          this.applyMutation({
            type: 'set_slide_notes',
            slideId: mutation.slideId,
            notesText: mutation.options.notes,
          });
        }
        if (mutation.options?.skipped) {
          this.applyMutation({
            type: 'set_slide_skipped',
            slideId: mutation.slideId,
            skipped: true,
          });
        }
        return res;
      }

      case 'add_svg_slide': {
        const res = this.applyMutation({
          type: 'insert_slide',
          slideId: mutation.slideId,
          index: this.state.slides.length,
        });
        if (mutation.options?.backgroundHex) {
          this.applyMutation({
            type: 'set_slide_background',
            slideId: mutation.slideId,
            colorHex: mutation.options.backgroundHex,
          });
        }
        if (mutation.options?.notes) {
          this.applyMutation({
            type: 'set_slide_notes',
            slideId: mutation.slideId,
            notesText: mutation.options.notes,
          });
        }
        return res;
      }

      case 'apply_deck_blueprint': {
        for (const planned of mutation.payload.slides) {
          this.applyMutation({
            type: 'insert_slide',
            slideId: planned.slideId,
            index: this.state.slides.length,
          });
          const entries = Object.entries(planned.slots);
          entries.forEach(([slotKey, slotVal], idx) => {
            this.applyMutation({
              type: 'insert_shape',
              slideId: planned.slideId,
              elementId: `${planned.slideId}_${slotKey}`,
              shapeType: 'TEXT_BOX',
              bounds: { left: 48, top: 36 + idx * 72, width: 864, height: 56 },
              initialText: slotVal,
            });
          });
        }
        return { targetPartUri: 'ppt/presentation.xml' };
      }

      case 'set_slide_animations':
      case 'set_slide_transition': {
        const slidePartUri = this.resolveSlidePartUri(mutation.slideId);
        return { targetPartUri: slidePartUri };
      }
    }
  }
}
