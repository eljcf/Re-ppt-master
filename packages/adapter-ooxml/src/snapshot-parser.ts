import type { Element, Node } from '@xmldom/xmldom';
import type {
  ArrowStyleName,
  BoundsPt,
  DashStyleName,
  ElementInitState,
  GroupInitState,
  ImageCropFraction,
  ImageInitState,
  LineCategoryName,
  LineEndpointBinding,
  LineInitState,
  ParagraphAlignmentName,
  PlaceholderRole,
  PresentationInitState,
  ShapeInitState,
  SlideInitState,
  TableCellMeta,
  TableInitState,
  TextRunStyleInit,
  UnsupportedElementInitState,
} from '@re-ppt-master/script-api';
import type { OoxmlPackageSnapshot, OoxmlRelationshipEntry } from './adapter.js';
import { OpcPackage, ownerPartUriForRels } from './opc-package.js';
import {
  type ColorResolutionContext,
  DeckInheritanceResolver,
  extractBackgroundFromCSld,
  extractPPrDefaults,
  extractRPrDefaults,
  extractSpeakerNotesForSlide,
  type InheritedTextDefaults,
  mergeTextDefaults,
  resolveDrawingMlColor,
  type SlideInheritanceContext,
} from './theme-and-inheritance.js';
import { emuToPt, type OoxmlBoundsEmu, ptToEmu } from './units.js';
import {
  algnToParaAlign,
  anchorToContentAlign,
  DRAWABLE_SPTREE_NAMES,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getBoolAttr,
  getIntAttr,
  isElementNode,
  isLinePresetGeometry,
  localNameOf,
  NS_R,
  ooxmlArrowToArrowStyle,
  ooxmlDashToDashStyle,
  ooxmlPhTypeToRole,
  prstGeomToShapeType,
} from './xml-utils.js';

/** Preserves exact non-standard Office preset geometry names (e.g. OCTAGON) for SlideTree projection */
export const customGeometryNameMap = new WeakMap<ShapeInitState, string>();

export interface GroupAffineTransform {
  offsetX: number;
  offsetY: number;
  chOffX: number;
  chOffY: number;
  scaleX: number;
  scaleY: number;
}

export const IDENTITY_AFFINE_TRANSFORM: Readonly<GroupAffineTransform> = {
  offsetX: 0,
  offsetY: 0,
  chOffX: 0,
  chOffY: 0,
  scaleX: 1,
  scaleY: 1,
};

export function projectLocalEmuToGlobalEmu(
  local: OoxmlBoundsEmu,
  transform: GroupAffineTransform,
): OoxmlBoundsEmu {
  return {
    x: transform.offsetX + (local.x - transform.chOffX) * transform.scaleX,
    y: transform.offsetY + (local.y - transform.chOffY) * transform.scaleY,
    cx: local.cx * transform.scaleX,
    cy: local.cy * transform.scaleY,
  };
}

export function projectLocalEmuToGlobalPt(
  local: OoxmlBoundsEmu,
  transform: GroupAffineTransform,
): BoundsPt {
  const globalEmu = projectLocalEmuToGlobalEmu(local, transform);
  return {
    left: emuToPt(globalEmu.x),
    top: emuToPt(globalEmu.y),
    width: emuToPt(globalEmu.cx),
    height: emuToPt(globalEmu.cy),
  };
}

export function inverseProjectGlobalPtToLocalEmu(
  globalBoundsPt: BoundsPt,
  parentTransform: GroupAffineTransform,
): OoxmlBoundsEmu {
  const gx = ptToEmu(globalBoundsPt.left);
  const gy = ptToEmu(globalBoundsPt.top);
  const gw = ptToEmu(globalBoundsPt.width);
  const gh = ptToEmu(globalBoundsPt.height);
  const sx = parentTransform.scaleX !== 0 ? parentTransform.scaleX : 1;
  const sy = parentTransform.scaleY !== 0 ? parentTransform.scaleY : 1;
  return {
    x: Math.round(parentTransform.chOffX + (gx - parentTransform.offsetX) / sx),
    y: Math.round(parentTransform.chOffY + (gy - parentTransform.offsetY) / sy),
    cx: Math.round(gw / sx),
    cy: Math.round(gh / sy),
  };
}

export function composeChildGroupTransform(
  grpSpEl: Element,
  parentTransform: GroupAffineTransform,
): { groupGlobalBoundsPt: BoundsPt; childTransform: GroupAffineTransform; rotationDeg?: number } {
  const grpSpPr = findDirectChild(grpSpEl, 'grpSpPr');
  const xfrm = findDirectChild(grpSpPr, 'xfrm');
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  const chOff = findDirectChild(xfrm, 'chOff');
  const chExt = findDirectChild(xfrm, 'chExt');

  const rawLocal: OoxmlBoundsEmu = {
    x: getIntAttr(off, 'x') ?? 0,
    y: getIntAttr(off, 'y') ?? 0,
    cx: getIntAttr(ext, 'cx') ?? 0,
    cy: getIntAttr(ext, 'cy') ?? 0,
  };
  const globalGroupEmu = projectLocalEmuToGlobalEmu(rawLocal, parentTransform);

  const chOffX = getIntAttr(chOff, 'x') ?? rawLocal.x;
  const chOffY = getIntAttr(chOff, 'y') ?? rawLocal.y;
  const chExtW = getIntAttr(chExt, 'cx') ?? rawLocal.cx;
  const chExtH = getIntAttr(chExt, 'cy') ?? rawLocal.cy;

  const scaleX = chExtW !== 0 ? globalGroupEmu.cx / chExtW : 1;
  const scaleY = chExtH !== 0 ? globalGroupEmu.cy / chExtH : 1;

  const rotRaw = getIntAttr(xfrm, 'rot');
  const rotationDeg = normalizeOoxmlRotToDeg(rotRaw);

  return {
    groupGlobalBoundsPt: {
      left: emuToPt(globalGroupEmu.x),
      top: emuToPt(globalGroupEmu.y),
      width: emuToPt(globalGroupEmu.cx),
      height: emuToPt(globalGroupEmu.cy),
    },
    childTransform: {
      offsetX: globalGroupEmu.x,
      offsetY: globalGroupEmu.y,
      chOffX,
      chOffY,
      scaleX,
      scaleY,
    },
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
  };
}

export function computeParentAffineTransformForDomNode(elDom: Element): GroupAffineTransform {
  const ancestorGroups: Element[] = [];
  let cur: Node | null = elDom.parentNode;
  while (cur && isElementNode(cur)) {
    const lname = localNameOf(cur);
    if (lname === 'spTree') break;
    if (lname === 'grpSp') {
      ancestorGroups.unshift(cur);
    }
    cur = cur.parentNode;
  }
  let transform: GroupAffineTransform = { ...IDENTITY_AFFINE_TRANSFORM };
  for (const grp of ancestorGroups) {
    transform = composeChildGroupTransform(grp, transform).childTransform;
  }
  return transform;
}

function normalizeOoxmlRotToDeg(rotAttr: number | undefined): number | undefined {
  if (rotAttr === undefined || rotAttr === 0) return undefined;
  let deg = (rotAttr / 60_000) % 360;
  if (deg < 0) deg += 360;
  const rounded = Math.round(deg * 100) / 100;
  return rounded === 0 ? undefined : rounded;
}

function readCNvPrMeta(nvContainer: Element | null | undefined): {
  cNvPrId: number;
  name?: string;
  title?: string;
  description?: string;
  hasLink: boolean;
} {
  const cNvPr = findDirectChild(nvContainer, 'cNvPr');
  const cNvPrId = getIntAttr(cNvPr, 'id') ?? 0;
  const name = getAttr(cNvPr, 'name') ?? undefined;
  const title = getAttr(cNvPr, 'title') ?? undefined;
  const description = getAttr(cNvPr, 'descr') ?? undefined;
  const hasLink = Boolean(findDirectChild(cNvPr, 'hlinkClick'));
  return {
    cNvPrId,
    ...(name !== undefined && name.length > 0 ? { name } : {}),
    ...(title !== undefined && title.length > 0 ? { title } : {}),
    ...(description !== undefined && description.length > 0 ? { description } : {}),
    hasLink,
  };
}

function readXfrmFromSpPr(
  spPr: Element | null | undefined,
  fallbackEmu?: OoxmlBoundsEmu,
): {
  localEmu: OoxmlBoundsEmu;
  rotationDeg?: number;
  flipH: boolean;
  flipV: boolean;
} {
  const xfrm = findDirectChild(spPr, 'xfrm');
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  const localEmu: OoxmlBoundsEmu = {
    x: getIntAttr(off, 'x') ?? fallbackEmu?.x ?? 0,
    y: getIntAttr(off, 'y') ?? fallbackEmu?.y ?? 0,
    cx: getIntAttr(ext, 'cx') ?? fallbackEmu?.cx ?? 0,
    cy: getIntAttr(ext, 'cy') ?? fallbackEmu?.cy ?? 0,
  };
  const rotationDeg = normalizeOoxmlRotToDeg(getIntAttr(xfrm, 'rot'));
  const flipH = getBoolAttr(xfrm, 'flipH') === true;
  const flipV = getBoolAttr(xfrm, 'flipV') === true;
  return {
    localEmu,
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    flipH,
    flipV,
  };
}

function readStrokeFromSpPr(
  spPr: Element | null | undefined,
  colorCtx: ColorResolutionContext,
): {
  strokeHex?: string;
  strokeWeightPt?: number;
  strokeDash?: DashStyleName;
  startArrow?: ArrowStyleName;
  endArrow?: ArrowStyleName;
} {
  const ln = findDirectChild(spPr, 'ln');
  if (!ln) return {};
  if (findDirectChild(ln, 'noFill')) {
    return {};
  }
  const wEmu = getIntAttr(ln, 'w');
  const strokeWeightPt = wEmu !== undefined ? emuToPt(wEmu) : undefined;
  const solidFill = findDirectChild(ln, 'solidFill');
  const strokeHex = resolveDrawingMlColor(solidFill, colorCtx)?.hex;
  const prstDash = findDirectChild(ln, 'prstDash');
  const strokeDash = ooxmlDashToDashStyle(getAttr(prstDash, 'val'));
  const headEnd = findDirectChild(ln, 'headEnd');
  const tailEnd = findDirectChild(ln, 'tailEnd');
  const startArrow = headEnd ? ooxmlArrowToArrowStyle(getAttr(headEnd, 'type')) : undefined;
  const endArrow = tailEnd ? ooxmlArrowToArrowStyle(getAttr(tailEnd, 'type')) : undefined;

  return {
    ...(strokeHex !== undefined ? { strokeHex } : {}),
    ...(strokeWeightPt !== undefined ? { strokeWeightPt } : {}),
    ...(strokeDash !== undefined ? { strokeDash } : {}),
    ...(startArrow !== undefined && startArrow !== 'NONE' ? { startArrow } : {}),
    ...(endArrow !== undefined && endArrow !== 'NONE' ? { endArrow } : {}),
  };
}

function unwrapDrawableElement(node: Element): Element | null {
  const lname = localNameOf(node);
  if (lname === 'AlternateContent') {
    const choice = findDirectChild(node, 'Choice');
    const choiceChild = findDirectChildren(choice)[0];
    if (choiceChild) return choiceChild;
    const fallback = findDirectChild(node, 'Fallback');
    return findDirectChildren(fallback)[0] ?? null;
  }
  if (DRAWABLE_SPTREE_NAMES.has(lname) || lname === 'oleObj') {
    return node;
  }
  return null;
}

export function buildSlideElementIdMap(slideId: string, spTree: Element): Map<number, string> {
  const map = new Map<number, string>();
  const visitContainer = (container: Element): void => {
    for (const rawChild of findDirectChildren(container)) {
      const el = unwrapDrawableElement(rawChild);
      if (!el) continue;
      const lname = localNameOf(el);
      if (lname === 'grpSp') {
        const { cNvPrId } = readCNvPrMeta(findDirectChild(el, 'nvGrpSpPr'));
        if (cNvPrId > 0) {
          map.set(cNvPrId, `${slideId}_g${cNvPrId}`);
        }
        visitContainer(el);
      } else {
        const nv =
          findDirectChild(el, 'nvSpPr') ??
          findDirectChild(el, 'nvPicPr') ??
          findDirectChild(el, 'nvCxnSpPr') ??
          findDirectChild(el, 'nvGraphicFramePr') ??
          findDirectChild(el, 'nvContentPartPr');
        let { cNvPrId } = readCNvPrMeta(nv);
        if (cNvPrId === 0) {
          const anyCNvPr = findDescendants(el, 'cNvPr')[0];
          cNvPrId = getIntAttr(anyCNvPr, 'id') ?? 0;
        }
        if (cNvPrId > 0) {
          map.set(cNvPrId, `${slideId}_s${cNvPrId}`);
        }
      }
    }
  };
  visitContainer(spTree);
  return map;
}

export interface SlideElementParseEnv {
  pkg: OpcPackage;
  slideId: string;
  slidePartUri: string;
  inheritance: SlideInheritanceContext;
  cNvPrIdToHandleId: Map<number, string>;
}

function hasFormulaDescendant(root: Element): boolean {
  let found = false;
  const walk = (n: Node): void => {
    if (found || !n.childNodes) return;
    for (let i = 0; i < n.childNodes.length; i += 1) {
      const child = n.childNodes.item(i);
      if (isElementNode(child)) {
        const ln = localNameOf(child);
        if (
          ln === 'oMath' ||
          ln === 'oMathPara' ||
          (ln === 'm' && (child.namespaceURI ?? '').includes('2010/main'))
        ) {
          found = true;
          return;
        }
        walk(child);
      }
    }
  };
  walk(root);
  return found;
}

function extractMathText(mathContainer: Element): string {
  return findDescendants(mathContainer, 't')
    .map((t) => t.textContent ?? '')
    .join('');
}

function parseTextBodyRich(
  txBody: Element | null | undefined,
  baseDefaults: InheritedTextDefaults,
  inheritance: SlideInheritanceContext,
): {
  text: string;
  isList: boolean;
  hasLink: boolean;
  hasFormula: boolean;
  paragraphAlignment?: ParagraphAlignmentName;
  lineSpacing?: number;
  fontFamily?: string;
  fontSizePt?: number;
  textColorHex?: string;
  bold?: boolean;
  italic?: boolean;
  runs?: TextRunStyleInit[];
} {
  if (!txBody) {
    return { text: '', isList: false, hasLink: false, hasFormula: false };
  }

  const lstStyle = findDirectChild(txBody, 'lstStyle');
  const lstLvl1 = extractPPrDefaults(
    findDirectChild(lstStyle, 'lvl1pPr'),
    inheritance.colorCtx,
    inheritance.theme,
  );
  const bodyDefaults = mergeTextDefaults(baseDefaults, lstLvl1);

  const paragraphs = findDirectChildren(txBody, 'p');
  const paraTexts: string[] = [];
  const collectedRuns: TextRunStyleInit[] = [];
  let cursor = 0;
  let isList = false;
  let hasLink = false;
  const hasFormula = hasFormulaDescendant(txBody);
  let dominantParaDefaults: InheritedTextDefaults | undefined;
  let dominantRunStyle: InheritedTextDefaults | undefined;

  for (let pIdx = 0; pIdx < paragraphs.length; pIdx += 1) {
    const p = paragraphs[pIdx]!;
    const pPr = findDirectChild(p, 'pPr');
    const pDefaults = mergeTextDefaults(
      bodyDefaults,
      extractPPrDefaults(pPr, inheritance.colorCtx, inheritance.theme),
    );
    if (!dominantParaDefaults) {
      dominantParaDefaults = pDefaults;
    }
    if (pDefaults.isList === true) {
      isList = true;
    }

    let pStr = '';
    for (const child of findDirectChildren(p)) {
      const cname = localNameOf(child);
      if (cname === 'r' || cname === 'fld') {
        const rPr = findDirectChild(child, 'rPr');
        if (findDirectChild(rPr, 'hlinkClick')) {
          hasLink = true;
        }
        const runExplicit = extractRPrDefaults(rPr, inheritance.colorCtx, inheritance.theme);
        const effectiveRun = mergeTextDefaults(pDefaults, runExplicit);
        const tVal = findDirectChild(child, 't')?.textContent ?? '';
        if (tVal.length > 0) {
          if (!dominantRunStyle) {
            dominantRunStyle = effectiveRun;
          }
          const runStart = cursor + pStr.length;
          const runEnd = runStart + tVal.length;
          const underlineAttr = getAttr(rPr, 'u');
          const underline =
            underlineAttr !== null && underlineAttr !== '' && underlineAttr !== 'none'
              ? true
              : undefined;

          collectedRuns.push({
            start: runStart,
            end: runEnd,
            ...(effectiveRun.fontSizePt !== undefined
              ? { fontSizePt: effectiveRun.fontSizePt }
              : {}),
            ...(effectiveRun.textColorHex !== undefined
              ? { foregroundHex: effectiveRun.textColorHex }
              : {}),
            ...(effectiveRun.fontFamily !== undefined
              ? { fontFamily: effectiveRun.fontFamily }
              : {}),
            ...(effectiveRun.bold !== undefined ? { bold: effectiveRun.bold } : {}),
            ...(effectiveRun.italic !== undefined ? { italic: effectiveRun.italic } : {}),
            ...(underline !== undefined ? { underline } : {}),
          });
          pStr += tVal;
        }
      } else if (cname === 'br') {
        pStr += '\n';
      } else if (cname === 'm' || cname === 'oMath' || cname === 'oMathPara') {
        pStr += extractMathText(child);
      }
    }

    paraTexts.push(pStr);
    cursor += pStr.length + (pIdx < paragraphs.length - 1 ? 1 : 0);
  }

  const fullText = paraTexts.join('\n');
  const lead = dominantRunStyle ?? dominantParaDefaults ?? bodyDefaults;

  return {
    text: fullText,
    isList,
    hasLink,
    hasFormula,
    ...(dominantParaDefaults?.align !== undefined
      ? { paragraphAlignment: dominantParaDefaults.align }
      : {}),
    ...(dominantParaDefaults?.lineSpacing !== undefined
      ? { lineSpacing: dominantParaDefaults.lineSpacing }
      : {}),
    ...(lead.fontFamily !== undefined ? { fontFamily: lead.fontFamily } : {}),
    ...(lead.fontSizePt !== undefined ? { fontSizePt: lead.fontSizePt } : {}),
    ...(lead.textColorHex !== undefined ? { textColorHex: lead.textColorHex } : {}),
    ...(lead.bold !== undefined ? { bold: lead.bold } : {}),
    ...(lead.italic !== undefined ? { italic: lead.italic } : {}),
    ...(collectedRuns.length > 0 ? { runs: collectedRuns } : {}),
  };
}

function parseLineFromElement(
  el: Element,
  elementId: string,
  category: LineCategoryName,
  parentTransform: GroupAffineTransform,
  env: SlideElementParseEnv,
): LineInitState {
  const isCxn = localNameOf(el) === 'cxnSp';
  const nv = isCxn ? findDirectChild(el, 'nvCxnSpPr') : findDirectChild(el, 'nvSpPr');
  const meta = readCNvPrMeta(nv);
  const spPr = findDirectChild(el, 'spPr');
  const { localEmu, rotationDeg, flipH, flipV } = readXfrmFromSpPr(spPr);
  const globalBounds = projectLocalEmuToGlobalPt(localEmu, parentTransform);
  const stroke = readStrokeFromSpPr(spPr, env.inheritance.colorCtx);

  let strokeHex = stroke.strokeHex;
  if (!strokeHex) {
    const styleEl = findDirectChild(el, 'style');
    const lnRef = findDirectChild(styleEl, 'lnRef');
    strokeHex = resolveDrawingMlColor(lnRef, env.inheritance.colorCtx)?.hex;
  }

  const startX = flipH ? globalBounds.left + globalBounds.width : globalBounds.left;
  const endX = flipH ? globalBounds.left : globalBounds.left + globalBounds.width;
  const startY = flipV ? globalBounds.top + globalBounds.height : globalBounds.top;
  const endY = flipV ? globalBounds.top : globalBounds.top + globalBounds.height;

  let startConnection: LineEndpointBinding | undefined;
  let endConnection: LineEndpointBinding | undefined;
  if (isCxn) {
    const cNvCxnSpPr = findDirectChild(nv, 'cNvCxnSpPr');
    const stCxn = findDirectChild(cNvCxnSpPr, 'stCxn');
    const endCxn = findDirectChild(cNvCxnSpPr, 'endCxn');
    if (stCxn) {
      const targetRawId = getIntAttr(stCxn, 'id');
      const siteIndex = getIntAttr(stCxn, 'idx') ?? 0;
      if (targetRawId !== undefined) {
        const targetHandle =
          env.cNvPrIdToHandleId.get(targetRawId) ?? `${env.slideId}_s${targetRawId}`;
        startConnection = { elementId: targetHandle, siteIndex };
      }
    }
    if (endCxn) {
      const targetRawId = getIntAttr(endCxn, 'id');
      const siteIndex = getIntAttr(endCxn, 'idx') ?? 0;
      if (targetRawId !== undefined) {
        const targetHandle =
          env.cNvPrIdToHandleId.get(targetRawId) ?? `${env.slideId}_s${targetRawId}`;
        endConnection = { elementId: targetHandle, siteIndex };
      }
    }
  }

  return {
    kind: 'LINE',
    id: elementId,
    lineCategory: category,
    startX,
    startY,
    endX,
    endY,
    ...(strokeHex !== undefined ? { strokeHex } : {}),
    ...(stroke.strokeWeightPt !== undefined ? { weightPt: stroke.strokeWeightPt } : {}),
    ...(stroke.strokeDash !== undefined ? { dashStyle: stroke.strokeDash } : {}),
    ...(stroke.startArrow !== undefined ? { startArrow: stroke.startArrow } : {}),
    ...(stroke.endArrow !== undefined ? { endArrow: stroke.endArrow } : {}),
    ...(startConnection !== undefined ? { startConnection } : {}),
    ...(endConnection !== undefined ? { endConnection } : {}),
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    ...(meta.title ?? meta.name ? { title: meta.title ?? meta.name } : {}),
    ...(meta.description !== undefined ? { description: meta.description } : {}),
  };
}

function parseShapeElement(
  sp: Element,
  elementId: string,
  parentTransform: GroupAffineTransform,
  env: SlideElementParseEnv,
): ShapeInitState | LineInitState {
  const nvSpPr = findDirectChild(sp, 'nvSpPr');
  const spPr = findDirectChild(sp, 'spPr');
  const txBody = findDirectChild(sp, 'txBody');
  const prstGeom = findDirectChild(spPr, 'prstGeom');
  const prst = getAttr(prstGeom, 'prst');
  const hasCustGeom = Boolean(findDirectChild(spPr, 'custGeom'));

  // Check if <p:sp> is a pure line preset without text
  const lineCat = isLinePresetGeometry(prst);
  if (lineCat) {
    const rawT = findDescendants(txBody, 't')
      .map((t) => t.textContent ?? '')
      .join('');
    if (rawT.length === 0) {
      return parseLineFromElement(sp, elementId, lineCat, parentTransform, env);
    }
  }

  const meta = readCNvPrMeta(nvSpPr);
  const cNvSpPr = findDirectChild(nvSpPr, 'cNvSpPr');
  const isTextBox = getBoolAttr(cNvSpPr, 'txBox') === true;
  const nvPr = findDirectChild(nvSpPr, 'nvPr');
  const ph = findDirectChild(nvPr, 'ph');

  let placeholderRole: PlaceholderRole | undefined;
  let inheritedPh = undefined;
  if (ph) {
    const phIdx = getAttr(ph, 'idx');
    const explicitRole = ooxmlPhTypeToRole(getAttr(ph, 'type'));
    inheritedPh =
      (phIdx !== null ? env.inheritance.placeholdersByIdx.get(phIdx) : undefined) ??
      (explicitRole !== undefined
        ? env.inheritance.placeholdersByRole.get(explicitRole)
        : undefined);
    placeholderRole =
      explicitRole ?? inheritedPh?.role ?? (phIdx !== null ? 'BODY' : undefined);
  }

  const { localEmu, rotationDeg } = readXfrmFromSpPr(spPr, inheritedPh?.boundsEmu);
  const globalBounds = projectLocalEmuToGlobalPt(localEmu, parentTransform);
  const { shapeType, geometryType } = prstGeomToShapeType(prst, isTextBox, hasCustGeom);

  // Fill resolution: explicit spPr -> style fillRef -> inherited placeholder fill
  let fillHex: string | undefined;
  let fillAlpha: number | undefined;
  if (!findDirectChild(spPr, 'noFill')) {
    const solidFill = findDirectChild(spPr, 'solidFill');
    if (solidFill) {
      const resolved = resolveDrawingMlColor(solidFill, env.inheritance.colorCtx);
      fillHex = resolved?.hex;
      fillAlpha = resolved?.alpha;
    } else {
      const styleEl = findDirectChild(sp, 'style');
      const fillRef = findDirectChild(styleEl, 'fillRef');
      const refIdx = getIntAttr(fillRef, 'idx');
      if (fillRef && refIdx !== undefined && refIdx > 0) {
        const resolved = resolveDrawingMlColor(fillRef, env.inheritance.colorCtx);
        fillHex = resolved?.hex;
        fillAlpha = resolved?.alpha;
      } else if (inheritedPh?.fillHex) {
        fillHex = inheritedPh.fillHex;
      }
    }
  }

  const stroke = readStrokeFromSpPr(spPr, env.inheritance.colorCtx);
  const bodyPr = findDirectChild(txBody, 'bodyPr');
  const contentAlignment =
    anchorToContentAlign(getAttr(bodyPr, 'anchor')) ?? inheritedPh?.contentAlignment;

  let roleBaseDefaults = env.inheritance.otherDefaults;
  if (placeholderRole === 'TITLE' || placeholderRole === 'CENTER_TITLE') {
    roleBaseDefaults = env.inheritance.titleDefaults;
  } else if (
    placeholderRole === 'BODY' ||
    placeholderRole === 'SUBTITLE' ||
    placeholderRole === 'OBJECT'
  ) {
    roleBaseDefaults = env.inheritance.bodyDefaults;
  }
  if (inheritedPh) {
    roleBaseDefaults = mergeTextDefaults(roleBaseDefaults, inheritedPh.textDefaults);
  }

  const richText = parseTextBodyRich(txBody, roleBaseDefaults, env.inheritance);

  const shapeState: ShapeInitState = {
    kind: 'SHAPE',
    id: elementId,
    shapeType,
    left: globalBounds.left,
    top: globalBounds.top,
    width: globalBounds.width,
    height: globalBounds.height,
    text: richText.text,
    ...(fillHex !== undefined ? { fillHex } : {}),
    ...(fillAlpha !== undefined ? { fillAlpha } : {}),
    ...(stroke.strokeHex !== undefined ? { strokeHex: stroke.strokeHex } : {}),
    ...(stroke.strokeWeightPt !== undefined ? { strokeWeightPt: stroke.strokeWeightPt } : {}),
    ...(stroke.strokeDash !== undefined ? { strokeDash: stroke.strokeDash } : {}),
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    ...(meta.title !== undefined ? { title: meta.title } : {}),
    ...(meta.description !== undefined ? { description: meta.description } : {}),
    ...(contentAlignment !== undefined ? { contentAlignment } : {}),
    ...(richText.paragraphAlignment !== undefined
      ? { paragraphAlignment: richText.paragraphAlignment }
      : {}),
    ...(richText.lineSpacing !== undefined ? { lineSpacing: richText.lineSpacing } : {}),
    ...(richText.fontFamily !== undefined ? { fontFamily: richText.fontFamily } : {}),
    ...(richText.fontSizePt !== undefined ? { fontSizePt: richText.fontSizePt } : {}),
    ...(richText.textColorHex !== undefined ? { textColorHex: richText.textColorHex } : {}),
    ...(richText.bold !== undefined ? { bold: richText.bold } : {}),
    ...(richText.italic !== undefined ? { italic: richText.italic } : {}),
    ...(richText.runs !== undefined ? { runs: richText.runs } : {}),
    ...(placeholderRole !== undefined ? { placeholderRole } : {}),
    ...(richText.isList ? { isList: true } : {}),
    ...(meta.hasLink || richText.hasLink ? { hasLink: true } : {}),
    ...(richText.hasFormula ? { hasFormula: true } : {}),
  };

  if (geometryType !== undefined) {
    customGeometryNameMap.set(shapeState, geometryType);
  }
  return shapeState;
}

function parsePicElement(
  pic: Element,
  elementId: string,
  parentTransform: GroupAffineTransform,
  env: SlideElementParseEnv,
): ImageInitState | UnsupportedElementInitState {
  const nvPicPr = findDirectChild(pic, 'nvPicPr');
  const nvPr = findDirectChild(nvPicPr, 'nvPr');
  const meta = readCNvPrMeta(nvPicPr);
  const spPr = findDirectChild(pic, 'spPr');
  const { localEmu, rotationDeg } = readXfrmFromSpPr(spPr);
  const globalBounds = projectLocalEmuToGlobalPt(localEmu, parentTransform);

  // Embedded media frames in PowerPoint are serialized as <p:pic> with videoFile / audioFile
  if (
    nvPr &&
    (findDirectChild(nvPr, 'videoFile') || findDirectChild(nvPr, 'quickTimeFile'))
  ) {
    return {
      kind: 'UNSUPPORTED',
      id: elementId,
      nativeType: 'VIDEO',
      ...globalBounds,
      ...(rotationDeg !== undefined ? { rotationDeg } : {}),
      ...(meta.title ?? meta.name ? { title: meta.title ?? meta.name } : {}),
    };
  }
  if (
    nvPr &&
    (findDirectChild(nvPr, 'audioFile') ||
      findDirectChild(nvPr, 'wavAudioFile') ||
      findDirectChild(nvPr, 'audioCd'))
  ) {
    return {
      kind: 'UNSUPPORTED',
      id: elementId,
      nativeType: 'AUDIO',
      ...globalBounds,
      ...(rotationDeg !== undefined ? { rotationDeg } : {}),
      ...(meta.title ?? meta.name ? { title: meta.title ?? meta.name } : {}),
    };
  }

  const blipFill = findDirectChild(pic, 'blipFill');
  const blip = findDirectChild(blipFill, 'blip');
  const embedRId = getAttr(blip, 'embed', NS_R) ?? getAttr(blip, 'link', NS_R);
  let sourceUri = '';
  if (embedRId) {
    const rel = env.pkg.rels.getRelationshipById(env.slidePartUri, embedRId);
    sourceUri = rel ? rel.resolvedTarget : embedRId;
  }

  const srcRect = findDirectChild(blipFill, 'srcRect');
  let isCropped = false;
  let cropRect: ImageCropFraction | undefined;
  if (srcRect) {
    const l = getIntAttr(srcRect, 'l') ?? 0;
    const t = getIntAttr(srcRect, 't') ?? 0;
    const r = getIntAttr(srcRect, 'r') ?? 0;
    const b = getIntAttr(srcRect, 'b') ?? 0;
    if (l !== 0 || t !== 0 || r !== 0 || b !== 0) {
      isCropped = true;
      cropRect = {
        left: l / 100_000,
        top: t / 100_000,
        right: r / 100_000,
        bottom: b / 100_000,
      };
    }
  }

  const stroke = readStrokeFromSpPr(spPr, env.inheritance.colorCtx);
  const altTitle = meta.description ?? meta.title;

  return {
    kind: 'IMAGE',
    id: elementId,
    sourceUri,
    ...globalBounds,
    ...(altTitle !== undefined ? { altTitle } : {}),
    ...(meta.description !== undefined ? { description: meta.description } : {}),
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    ...(isCropped ? { isCropped: true } : {}),
    ...(cropRect !== undefined ? { cropRect } : {}),
    ...(stroke.strokeHex !== undefined ? { strokeHex: stroke.strokeHex } : {}),
    ...(stroke.strokeWeightPt !== undefined ? { strokeWeightPt: stroke.strokeWeightPt } : {}),
    ...(stroke.strokeDash !== undefined ? { strokeDash: stroke.strokeDash } : {}),
    ...(meta.hasLink ? { hasLink: true } : {}),
  };
}

function parseTableGraphicFrame(
  gf: Element,
  tbl: Element,
  elementId: string,
  globalBounds: BoundsPt,
  rotationDeg: number | undefined,
  parentTransform: GroupAffineTransform,
  meta: ReturnType<typeof readCNvPrMeta>,
  env: SlideElementParseEnv,
): TableInitState {
  const tblGrid = findDirectChild(tbl, 'tblGrid');
  const gridCols = findDirectChildren(tblGrid, 'gridCol');
  const trs = findDirectChildren(tbl, 'tr');

  const rows = trs.length;
  const columns =
    gridCols.length > 0
      ? gridCols.length
      : Math.max(0, ...trs.map((tr) => findDirectChildren(tr, 'tc').length));

  const columnWidthsPt = gridCols.map((gc) =>
    emuToPt((getIntAttr(gc, 'w') ?? 0) * parentTransform.scaleX),
  );
  const rowHeightsPt = trs.map((tr) =>
    emuToPt((getIntAttr(tr, 'h') ?? 0) * parentTransform.scaleY),
  );

  const cells: string[][] = Array.from({ length: rows }, () =>
    Array.from({ length: columns }, () => ''),
  );
  const cellMeta: TableCellMeta[][] = Array.from({ length: rows }, () =>
    Array.from({ length: columns }, () => ({})),
  );
  const coveredBy: Array<Array<[number, number] | undefined>> = Array.from({ length: rows }, () =>
    Array.from({ length: columns }, () => undefined),
  );

  let hasMergedCells = false;

  for (let r = 0; r < rows; r += 1) {
    const tcs = findDirectChildren(trs[r], 'tc');
    for (let c = 0; c < columns; c += 1) {
      const tc = tcs[c];
      const explicitCover = coveredBy[r]?.[c];
      const rawRowSpan = Math.max(1, getIntAttr(tc, 'rowSpan') ?? 1);
      const rawColSpan = Math.max(1, getIntAttr(tc, 'gridSpan') ?? 1);
      const isHMerge = getBoolAttr(tc, 'hMerge') === true;
      const isVMerge = getBoolAttr(tc, 'vMerge') === true;

      if (explicitCover) {
        hasMergedCells = true;
        cellMeta[r]![c] = { rowSpan: 1, colSpan: 1, mergedInto: explicitCover };
        cells[r]![c] = '';
        continue;
      }

      if (isVMerge || isHMerge) {
        hasMergedCells = true;
        let head: [number, number] = [r, c];
        if (isVMerge && r > 0) {
          const above = cellMeta[r - 1]?.[c];
          head = above?.mergedInto ? [...above.mergedInto] : [r - 1, c];
          const headMeta = cellMeta[head[0]]?.[head[1]];
          if (headMeta) {
            const neededRowSpan = r - head[0] + 1;
            if ((headMeta.rowSpan ?? 1) < neededRowSpan) {
              headMeta.rowSpan = neededRowSpan;
            }
            const neededColSpan = c - head[1] + 1;
            if ((headMeta.colSpan ?? 1) < neededColSpan) {
              headMeta.colSpan = neededColSpan;
            }
          }
        } else if (isHMerge && c > 0) {
          const leftMeta = cellMeta[r]?.[c - 1];
          head = leftMeta?.mergedInto ? [...leftMeta.mergedInto] : [r, c - 1];
          const headMeta = cellMeta[head[0]]?.[head[1]];
          if (headMeta) {
            const neededColSpan = c - head[1] + 1;
            if ((headMeta.colSpan ?? 1) < neededColSpan) {
              headMeta.colSpan = neededColSpan;
            }
          }
        }
        cellMeta[r]![c] = { rowSpan: 1, colSpan: 1, mergedInto: head };
        cells[r]![c] = '';
        continue;
      }

      if (rawRowSpan > 1 || rawColSpan > 1) {
        hasMergedCells = true;
        for (let dr = 0; dr < rawRowSpan; dr += 1) {
          for (let dc = 0; dc < rawColSpan; dc += 1) {
            if (dr === 0 && dc === 0) continue;
            if (r + dr < rows && c + dc < columns) {
              coveredBy[r + dr]![c + dc] = [r, c];
            }
          }
        }
      }

      const txBody = findDirectChild(tc, 'txBody');
      const rich = parseTextBodyRich(txBody, {}, env.inheritance);
      cells[r]![c] = rich.text;

      const tcPr = findDirectChild(tc, 'tcPr');
      const fillHex = resolveDrawingMlColor(
        findDirectChild(tcPr, 'solidFill'),
        env.inheritance.colorCtx,
      )?.hex;

      cellMeta[r]![c] = {
        ...(rawRowSpan > 1 ? { rowSpan: rawRowSpan } : {}),
        ...(rawColSpan > 1 ? { colSpan: rawColSpan } : {}),
        ...(fillHex !== undefined ? { fillHex } : {}),
        ...(rich.textColorHex !== undefined ? { textColorHex: rich.textColorHex } : {}),
        ...(rich.bold !== undefined ? { bold: rich.bold } : {}),
        ...(rich.fontSizePt !== undefined ? { fontSizePt: rich.fontSizePt } : {}),
        ...(rich.paragraphAlignment !== undefined ? { align: rich.paragraphAlignment } : {}),
      };
    }
  }

  void gf;
  return {
    kind: 'TABLE',
    id: elementId,
    rows,
    columns,
    ...globalBounds,
    cells,
    ...(hasMergedCells ? { hasMergedCells: true } : {}),
    cellMeta,
    ...(columnWidthsPt.length > 0 ? { columnWidthsPt } : {}),
    ...(rowHeightsPt.length > 0 ? { rowHeightsPt } : {}),
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    ...(meta.title !== undefined ? { title: meta.title } : {}),
    ...(meta.description !== undefined ? { description: meta.description } : {}),
  };
}

function classifyUnsupportedGraphicData(uri: string, graphicData: Element | null): string {
  const lower = uri.toLowerCase();
  if (lower.includes('/chartex') || lower.includes('/chart')) return 'CHART';
  if (lower.includes('/diagram')) return 'SMARTART';
  if (lower.includes('model3d')) return 'MODEL_3D';
  if (lower.includes('/ole') || findDescendants(graphicData, 'oleObj').length > 0) {
    return 'OLE_OBJECT';
  }
  if (
    lower.includes('video') ||
    findDescendants(graphicData, 'videoFile').length > 0 ||
    findDescendants(graphicData, 'quickTimeFile').length > 0
  ) {
    return 'VIDEO';
  }
  if (
    lower.includes('audio') ||
    findDescendants(graphicData, 'audioFile').length > 0 ||
    findDescendants(graphicData, 'audioCd').length > 0
  ) {
    return 'AUDIO';
  }
  return 'GRAPHIC_FRAME';
}

function parseGraphicFrameElement(
  gf: Element,
  elementId: string,
  parentTransform: GroupAffineTransform,
  env: SlideElementParseEnv,
): TableInitState | UnsupportedElementInitState {
  const nvGfPr = findDirectChild(gf, 'nvGraphicFramePr');
  const meta = readCNvPrMeta(nvGfPr);
  const xfrm = findDirectChild(gf, 'xfrm');
  const off = findDirectChild(xfrm, 'off');
  const ext = findDirectChild(xfrm, 'ext');
  const localEmu: OoxmlBoundsEmu = {
    x: getIntAttr(off, 'x') ?? 0,
    y: getIntAttr(off, 'y') ?? 0,
    cx: getIntAttr(ext, 'cx') ?? 0,
    cy: getIntAttr(ext, 'cy') ?? 0,
  };
  const rotationDeg = normalizeOoxmlRotToDeg(getIntAttr(xfrm, 'rot'));
  const globalBounds = projectLocalEmuToGlobalPt(localEmu, parentTransform);

  const graphic = findDirectChild(gf, 'graphic');
  const graphicData = findDirectChild(graphic, 'graphicData');
  const uri = getAttr(graphicData, 'uri') ?? '';

  const tbl = findDirectChild(graphicData, 'tbl');
  if (tbl || uri.includes('/drawingml/2006/table')) {
    if (tbl) {
      return parseTableGraphicFrame(
        gf,
        tbl,
        elementId,
        globalBounds,
        rotationDeg,
        parentTransform,
        meta,
        env,
      );
    }
  }

  const nativeType = classifyUnsupportedGraphicData(uri, graphicData);
  return {
    kind: 'UNSUPPORTED',
    id: elementId,
    nativeType,
    ...globalBounds,
    ...(rotationDeg !== undefined ? { rotationDeg } : {}),
    ...(meta.title ?? meta.name ? { title: meta.title ?? meta.name } : {}),
    ...(meta.description !== undefined ? { description: meta.description } : {}),
  };
}

export function parseDrawableElementDom(
  rawNode: Element,
  parentTransform: GroupAffineTransform,
  env: SlideElementParseEnv,
  overrideElementId?: string,
): ElementInitState | null {
  const el = unwrapDrawableElement(rawNode);
  if (!el) return null;
  const lname = localNameOf(el);

  if (lname === 'grpSp') {
    const meta = readCNvPrMeta(findDirectChild(el, 'nvGrpSpPr'));
    const elementId =
      overrideElementId ??
      env.cNvPrIdToHandleId.get(meta.cNvPrId) ??
      `${env.slideId}_g${meta.cNvPrId}`;
    const { groupGlobalBoundsPt, childTransform, rotationDeg } = composeChildGroupTransform(
      el,
      parentTransform,
    );
    const children: ElementInitState[] = [];
    for (const childNode of findDirectChildren(el)) {
      const childLname = localNameOf(childNode);
      if (childLname === 'nvGrpSpPr' || childLname === 'grpSpPr' || childLname === 'extLst') {
        continue;
      }
      const parsedChild = parseDrawableElementDom(childNode, childTransform, env);
      if (parsedChild) {
        children.push(parsedChild);
      }
    }
    const groupState: GroupInitState = {
      kind: 'GROUP',
      id: elementId,
      ...groupGlobalBoundsPt,
      ...(rotationDeg !== undefined ? { rotationDeg } : {}),
      ...(meta.title ?? meta.name ? { title: meta.title ?? meta.name } : {}),
      ...(meta.description !== undefined ? { description: meta.description } : {}),
      children,
    };
    return groupState;
  }

  if (lname === 'sp') {
    const meta = readCNvPrMeta(findDirectChild(el, 'nvSpPr'));
    const elementId =
      overrideElementId ??
      env.cNvPrIdToHandleId.get(meta.cNvPrId) ??
      `${env.slideId}_s${meta.cNvPrId}`;
    return parseShapeElement(el, elementId, parentTransform, env);
  }

  if (lname === 'pic') {
    const meta = readCNvPrMeta(findDirectChild(el, 'nvPicPr'));
    const elementId =
      overrideElementId ??
      env.cNvPrIdToHandleId.get(meta.cNvPrId) ??
      `${env.slideId}_s${meta.cNvPrId}`;
    return parsePicElement(el, elementId, parentTransform, env);
  }

  if (lname === 'cxnSp') {
    const meta = readCNvPrMeta(findDirectChild(el, 'nvCxnSpPr'));
    const elementId =
      overrideElementId ??
      env.cNvPrIdToHandleId.get(meta.cNvPrId) ??
      `${env.slideId}_s${meta.cNvPrId}`;
    const spPr = findDirectChild(el, 'spPr');
    const prst = getAttr(findDirectChild(spPr, 'prstGeom'), 'prst');
    const category = isLinePresetGeometry(prst) ?? 'STRAIGHT';
    return parseLineFromElement(el, elementId, category, parentTransform, env);
  }

  if (lname === 'graphicFrame') {
    const meta = readCNvPrMeta(findDirectChild(el, 'nvGraphicFramePr'));
    const elementId =
      overrideElementId ??
      env.cNvPrIdToHandleId.get(meta.cNvPrId) ??
      `${env.slideId}_s${meta.cNvPrId}`;
    return parseGraphicFrameElement(el, elementId, parentTransform, env);
  }

  if (lname === 'contentPart' || lname === 'oleObj' || lname === 'model3D') {
    const anyCNvPr = findDescendants(el, 'cNvPr')[0];
    const cNvPrId = getIntAttr(anyCNvPr, 'id') ?? 0;
    const elementId =
      overrideElementId ??
      (cNvPrId > 0 ? env.cNvPrIdToHandleId.get(cNvPrId) : undefined) ??
      `${env.slideId}_s${cNvPrId}`;
    const xfrm = findDescendants(el, 'xfrm')[0];
    const localEmu: OoxmlBoundsEmu = {
      x: getIntAttr(findDirectChild(xfrm, 'off'), 'x') ?? 0,
      y: getIntAttr(findDirectChild(xfrm, 'off'), 'y') ?? 0,
      cx: getIntAttr(findDirectChild(xfrm, 'ext'), 'cx') ?? 0,
      cy: getIntAttr(findDirectChild(xfrm, 'ext'), 'cy') ?? 0,
    };
    const globalBounds = projectLocalEmuToGlobalPt(localEmu, parentTransform);
    const nativeType =
      lname === 'contentPart' ? 'INK' : lname === 'model3D' ? 'MODEL_3D' : 'OLE_OBJECT';
    return {
      kind: 'UNSUPPORTED',
      id: elementId,
      nativeType,
      ...globalBounds,
    };
  }

  return null;
}

export function parseSlideFromPackage(
  pkg: OpcPackage,
  inheritanceResolver: DeckInheritanceResolver,
  slideId: string,
  slidePartUri: string,
): SlideInitState {
  const slideDoc = pkg.readXmlDom(slidePartUri);
  const root = slideDoc.documentElement ?? undefined;
  const inheritance = inheritanceResolver.resolveForSlide(slidePartUri, root);
  const cSld = findDirectChild(root, 'cSld');

  const explicitBg = extractBackgroundFromCSld(cSld, inheritance.colorCtx);
  const effectiveBg = explicitBg ?? inheritance.inheritedBackground;

  const showAttr = getAttr(root, 'show');
  const isHidden = showAttr === '0' || showAttr === 'false';
  const notes = extractSpeakerNotesForSlide(pkg, slidePartUri);

  const spTree = findDirectChild(cSld, 'spTree');
  const elements: ElementInitState[] = [];
  if (spTree) {
    const cNvPrIdToHandleId = buildSlideElementIdMap(slideId, spTree);
    const env: SlideElementParseEnv = {
      pkg,
      slideId,
      slidePartUri,
      inheritance,
      cNvPrIdToHandleId,
    };
    for (const child of findDirectChildren(spTree)) {
      const lname = localNameOf(child);
      if (lname === 'nvGrpSpPr' || lname === 'grpSpPr' || lname === 'extLst') {
        continue;
      }
      const parsed = parseDrawableElementDom(child, IDENTITY_AFFINE_TRANSFORM, env);
      if (parsed) {
        elements.push(parsed);
      }
    }
  }

  return {
    id: slideId,
    ...(inheritance.layoutName !== undefined ? { layoutName: inheritance.layoutName } : {}),
    backgroundHex: effectiveBg.backgroundHex,
    backgroundToken: effectiveBg.backgroundToken,
    ...(notes.hasNotes ? { hasNotes: true } : {}),
    ...(notes.notesText !== undefined ? { notesText: notes.notesText } : {}),
    ...(isHidden ? { isHidden: true } : {}),
    elements,
  };
}

export interface ParsedOpcDeckResult {
  snapshot: OoxmlPackageSnapshot;
  slideIdToPartUri: Map<string, string>;
}

export function parseOpcPackageToSnapshot(
  pkg: OpcPackage,
  rawPptxBytes: Uint8Array,
  deckId = 'presentation',
): ParsedOpcDeckResult {
  const inheritanceResolver = new DeckInheritanceResolver(pkg);
  const primaryTheme = inheritanceResolver.getPrimaryTheme();

  let widthPt = 960;
  let heightPt = 540;
  const slides: SlideInitState[] = [];
  const slideIdToPartUri = new Map<string, string>();
  const slidePartSet = new Set<string>();

  if (pkg.hasPart('ppt/presentation.xml')) {
    const presDoc = pkg.readXmlDom('ppt/presentation.xml');
    const sldSz = findDirectChild(presDoc.documentElement, 'sldSz');
    const cx = getIntAttr(sldSz, 'cx');
    const cy = getIntAttr(sldSz, 'cy');
    if (cx !== undefined && cx > 0) widthPt = emuToPt(cx);
    if (cy !== undefined && cy > 0) heightPt = emuToPt(cy);

    const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
    for (const sldIdEl of findDirectChildren(sldIdLst, 'sldId')) {
      const sldNum = getIntAttr(sldIdEl, 'id');
      const rId = getAttr(sldIdEl, 'id', NS_R);
      if (sldNum === undefined || !rId) continue;
      const rel = pkg.rels.getRelationshipById('ppt/presentation.xml', rId);
      if (!rel || !pkg.hasPart(rel.resolvedTarget)) continue;

      const slideId = `p${sldNum}`;
      slideIdToPartUri.set(slideId, rel.resolvedTarget);
      slidePartSet.add(rel.resolvedTarget);
      slides.push(parseSlideFromPackage(pkg, inheritanceResolver, slideId, rel.resolvedTarget));
    }
  }

  const relationshipsByPart: Record<string, OoxmlRelationshipEntry[]> = {};
  const preservedOpaqueParts: string[] = [];

  for (const partUri of pkg.listPartUris()) {
    if (partUri.endsWith('.rels')) {
      const owner = ownerPartUriForRels(partUri);
      if (owner !== null) {
        const entries = pkg.rels.listRelationships(owner).map((r) => ({
          rId: r.rId,
          typeUri: r.typeUri,
          target: r.target,
        }));
        relationshipsByPart[owner || '_root'] = entries;
      }
      continue;
    }

    if (
      partUri !== '[Content_Types].xml' &&
      partUri !== 'ppt/presentation.xml' &&
      !slidePartSet.has(partUri)
    ) {
      preservedOpaqueParts.push(partUri);
    }
  }

  const presentation: PresentationInitState = {
    id: deckId,
    widthPt,
    heightPt,
    theme: primaryTheme,
    slides,
  };

  return {
    snapshot: {
      presentation,
      relationshipsByPart,
      preservedOpaqueParts,
      rawPptxBytes,
    },
    slideIdToPartUri,
  };
}

/**
 * Parses `.pptx` bytes into a complete `OoxmlPackageSnapshot` with theme, Master->Layout->Slide
 * inheritance, speaker notes, deterministic IDs, recursive group global `pt` coordinates,
 * table merge topology, and `UNSUPPORTED(<TYPE>)` annotations.
 */
export function parsePptxToSnapshot(
  bytes: Uint8Array,
  deckId = 'presentation',
): OoxmlPackageSnapshot {
  const pkg = OpcPackage.fromPptxBytes(bytes);
  return parseOpcPackageToSnapshot(pkg, bytes, deckId).snapshot;
}
