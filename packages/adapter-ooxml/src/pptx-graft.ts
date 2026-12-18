import type { Document, Element, Node } from '@xmldom/xmldom';
import { ensureNotesMasterPart } from './blank-pptx.js';
import type { OoxmlDomMutator } from './dom-mutator.js';
import {
  basenamePosix,
  dirnamePosix,
  normalizePartUri,
  OpcPackage,
} from './opc-package.js';
import {
  createPEl,
  CT_NOTES_SLIDE,
  CT_SLIDE,
  CT_THEME,
  docRoot,
  DRAWABLE_SPTREE_NAMES,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getIntAttr,
  insertChildInOrder,
  isElementNode,
  localNameOf,
  NS_R,
  PRESENTATION_CHILD_ORDER,
  REL_TYPE_NOTES_MASTER,
  REL_TYPE_NOTES_SLIDE,
  REL_TYPE_SLIDE,
  REL_TYPE_SLIDE_LAYOUT,
  REL_TYPE_SLIDE_MASTER,
  REL_TYPE_THEME,
  setRAttr,
} from './xml-utils.js';

export interface GraftCompiledSlidesOptions {
  /**
   * Optional existing placeholder slide IDs (e.g. `["p256", "p257"]`) to replace in-place
   * so `Slide` handles created during script execution keep their exact `slideId`.
   */
  targetSlideIds?: string[];
  /**
   * When true and the destination presentation is blank or uses the default `"Office Theme"`,
   * copies `ppt/theme/theme1.xml` (and canvas `<p:sldSz>` if blank) from `compiledPptxBytes`.
   */
  adoptThemeIfBlank?: boolean;
}

export interface GraftCompiledShapesOptions {
  /** 0-based slide index inside `compiledPptxBytes` to extract shapes from (default `0`). */
  sourceSlideIndex?: number;
  /** Optional temporary placeholder element ID on `targetSlideId` to remove after grafting. */
  removePlaceholderElementId?: string;
}

interface SourceContentTypesIndex {
  overrides: Map<string, string>;
  defaults: Map<string, string>;
}

const FALLBACK_CONTENT_TYPE_BY_EXT: Readonly<Record<string, string>> = {
  xml: 'application/xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  webp: 'image/webp',
  bmp: 'image/bmp',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  mp4: 'video/mp4',
  m4v: 'video/mp4',
  mov: 'video/quicktime',
  mp3: 'audio/mpeg',
  wav: 'audio/wav',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  bin: 'application/vnd.openxmlformats-officedocument.oleObject',
};

const SKIPPED_TRANSITIVE_REL_TYPES = new Set([
  REL_TYPE_SLIDE_LAYOUT,
  REL_TYPE_SLIDE_MASTER,
  REL_TYPE_NOTES_MASTER,
]);

function extnameLower(partUri: string): string {
  const base = basenamePosix(partUri);
  const dot = base.lastIndexOf('.');
  return dot >= 0 ? base.slice(dot + 1).toLowerCase() : '';
}

function readSourceContentTypes(srcPkg: OpcPackage): SourceContentTypesIndex {
  const overrides = new Map<string, string>();
  const defaults = new Map<string, string>();
  if (!srcPkg.hasPart('[Content_Types].xml')) {
    return { overrides, defaults };
  }
  const ctDoc = srcPkg.readXmlDom('[Content_Types].xml');
  for (const def of findDirectChildren(ctDoc.documentElement, 'Default')) {
    const ext = (getAttr(def, 'Extension') ?? '').replace(/^\./, '').toLowerCase();
    const ct = getAttr(def, 'ContentType') ?? '';
    if (ext && ct) {
      defaults.set(ext, ct);
    }
  }
  for (const ov of findDirectChildren(ctDoc.documentElement, 'Override')) {
    const partName = normalizePartUri(getAttr(ov, 'PartName') ?? '');
    const ct = getAttr(ov, 'ContentType') ?? '';
    if (partName && ct) {
      overrides.set(partName, ct);
    }
  }
  return { overrides, defaults };
}

function applyContentTypeForGraftedPart(
  dstPkg: OpcPackage,
  srcCt: SourceContentTypesIndex,
  srcPartUri: string,
  dstPartUri: string,
): void {
  const normSrc = normalizePartUri(srcPartUri);
  const explicitOverride = srcCt.overrides.get(normSrc);
  if (explicitOverride) {
    dstPkg.ensureContentTypeOverride(dstPartUri, explicitOverride);
    return;
  }

  // Ensure standard Chart / Diagram / Notes overrides when source omitted them
  if (/^ppt\/charts\/chart[^/]*\.xml$/i.test(normSrc)) {
    dstPkg.ensureContentTypeOverride(
      dstPartUri,
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    return;
  }
  if (/^ppt\/extendedCharts\/chartEx[^/]*\.xml$/i.test(normSrc)) {
    dstPkg.ensureContentTypeOverride(dstPartUri, 'application/vnd.ms-office.chartex+xml');
    return;
  }

  const ext = extnameLower(dstPartUri);
  if (ext) {
    const defaultCt =
      srcCt.defaults.get(ext) ??
      FALLBACK_CONTENT_TYPE_BY_EXT[ext] ??
      'application/octet-stream';
    dstPkg.ensureContentTypeDefault(ext, defaultCt);
  }
}

function allocateGraftedPartUri(dstPkg: OpcPackage, srcPartUri: string): string {
  const normSrc = normalizePartUri(srcPartUri);
  const dir = dirnamePosix(normSrc) || 'ppt/media';
  const base = basenamePosix(normSrc);
  const dot = base.lastIndexOf('.');
  const rawStem = dot > 0 ? base.slice(0, dot) : base;
  const ext = dot >= 0 ? base.slice(dot + 1).toLowerCase() : 'bin';

  if (dir === 'ppt/media') {
    return dstPkg.allocatePartNumberedUri('ppt/media', 'media_g', ext);
  }
  if (dir === 'ppt/charts' && /^chart\d*$/i.test(rawStem)) {
    return dstPkg.allocatePartNumberedUri('ppt/charts', 'chart_g', ext);
  }
  if (dir === 'ppt/embeddings' && ext === 'xlsx') {
    return dstPkg.allocatePartNumberedUri('ppt/embeddings', 'workbook_g', 'xlsx');
  }

  const cleanStem = rawStem.replace(/(?:_g)?\d+$/i, '').replace(/[^a-zA-Z0-9_-]/g, '') || 'part';
  return dstPkg.allocatePartNumberedUri(dir, `${cleanStem}_g`, ext);
}

function collectDomRIdReferences(root: Node | null | undefined): string[] {
  const refs: string[] = [];
  if (!root) return refs;
  const seen = new Set<string>();
  const walk = (n: Node): void => {
    if (isElementNode(n) && n.attributes) {
      for (let i = 0; i < n.attributes.length; i += 1) {
        const attr = n.attributes.item(i);
        if (!attr) continue;
        if (
          (attr.namespaceURI === NS_R || attr.name.startsWith('r:')) &&
          attr.value.length > 0 &&
          !seen.has(attr.value)
        ) {
          seen.add(attr.value);
          refs.push(attr.value);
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
  walk(root);
  return refs;
}

function remapDomRIdAttributes(
  root: Node,
  ownerDoc: Document,
  rIdMap: ReadonlyMap<string, string>,
): void {
  if (rIdMap.size === 0) return;
  const walk = (n: Node): void => {
    if (isElementNode(n) && n.attributes) {
      const toPatch: Array<{
        local: string;
        name: string;
        nsUri: string | null;
        newVal: string;
      }> = [];
      for (let i = 0; i < n.attributes.length; i += 1) {
        const attr = n.attributes.item(i);
        if (!attr) continue;
        if ((attr.namespaceURI === NS_R || attr.name.startsWith('r:')) && attr.value.length > 0) {
          const mapped = rIdMap.get(attr.value);
          if (mapped && mapped !== attr.value) {
            toPatch.push({
              local: localNameOf(attr),
              name: attr.name,
              nsUri: attr.namespaceURI,
              newVal: mapped,
            });
          }
        }
      }
      for (const patch of toPatch) {
        if (patch.name.startsWith('r:') || patch.nsUri === NS_R) {
          setRAttr(ownerDoc, n, patch.local, patch.newVal);
        } else if (patch.nsUri) {
          n.setAttributeNS(patch.nsUri, patch.name, patch.newVal);
        } else {
          n.setAttribute(patch.name, patch.newVal);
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
  walk(root);
}

function copyMissingRootXmlnsDeclarations(srcRoot: Element | null, dstRoot: Element | null): void {
  if (!srcRoot || !dstRoot || !srcRoot.attributes) return;
  for (let i = 0; i < srcRoot.attributes.length; i += 1) {
    const attr = srcRoot.attributes.item(i);
    if (!attr) continue;
    if (attr.name.startsWith('xmlns:') && !dstRoot.hasAttribute(attr.name)) {
      dstRoot.setAttributeNS('http://www.w3.org/2000/xmlns/', attr.name, attr.value);
    }
  }
}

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
  if (ordered.length > 0) {
    return ordered;
  }
  return pkg
    .listPartUris()
    .filter((u) => /^ppt\/slides\/slide\d+\.xml$/i.test(u))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
}

function selectPreferredDestinationLayoutUri(dstPkg: OpcPackage): string {
  const layouts = dstPkg
    .listPartUris()
    .filter((u) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/i.test(u))
    .sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  if (layouts.length === 0) {
    return 'ppt/slideLayouts/slideLayout1.xml';
  }
  for (const uri of layouts) {
    const doc = dstPkg.readXmlDom(uri);
    const typeAttr = (getAttr(doc.documentElement, 'type') ?? '').toLowerCase();
    const nameAttr = (getAttr(findDirectChild(doc.documentElement, 'cSld'), 'name') ?? '').toLowerCase();
    if (typeAttr === 'blank' || nameAttr === 'blank') {
      return uri;
    }
  }
  return layouts[0]!;
}

/**
 * Copies a non-slide internal part and ALL its transitive `.rels` dependencies
 * (e.g. `ppt/charts/chart1.xml` -> `ppt/embeddings/workbook1.xlsx`, chart styles/colors, media)
 * into `dstPkg` under collision-free part URIs.
 */
function copyTransitiveInternalPart(
  srcPkg: OpcPackage,
  dstPkg: OpcPackage,
  srcCt: SourceContentTypesIndex,
  srcPartUri: string,
  copiedPartMap: Map<string, string>,
): string {
  const normSrc = normalizePartUri(srcPartUri);
  const existingDst = copiedPartMap.get(normSrc);
  if (existingDst) {
    return existingDst;
  }

  const rawBytes = srcPkg.getRawBytes(normSrc);
  if (!rawBytes) {
    throw new Error(`Compiled PPTX is missing referenced part "${normSrc}"`);
  }

  const dstPartUri = allocateGraftedPartUri(dstPkg, normSrc);
  copiedPartMap.set(normSrc, dstPartUri);
  applyContentTypeForGraftedPart(dstPkg, srcCt, normSrc, dstPartUri);

  const srcRels = srcPkg.rels.listRelationships(normSrc);
  if (srcRels.length === 0) {
    dstPkg.setBinaryPart(dstPartUri, new Uint8Array(rawBytes));
    return dstPartUri;
  }

  const childRIdMap = new Map<string, string>();
  let anyRIdChanged = false;

  for (const rel of srcRels) {
    if (SKIPPED_TRANSITIVE_REL_TYPES.has(rel.typeUri)) {
      continue;
    }
    if (rel.targetMode === 'External') {
      const newRId = dstPkg.rels.addRelationship(dstPartUri, rel.typeUri, rel.target, {
        targetMode: 'External',
        preferredId: rel.rId,
      });
      childRIdMap.set(rel.rId, newRId);
      if (newRId !== rel.rId) anyRIdChanged = true;
    } else if (srcPkg.hasPart(rel.resolvedTarget)) {
      const dstChildUri = copyTransitiveInternalPart(
        srcPkg,
        dstPkg,
        srcCt,
        rel.resolvedTarget,
        copiedPartMap,
      );
      const newRId = dstPkg.rels.addRelationship(dstPartUri, rel.typeUri, dstChildUri, {
        preferredId: rel.rId,
      });
      childRIdMap.set(rel.rId, newRId);
      if (newRId !== rel.rId) anyRIdChanged = true;
    }
  }

  if (anyRIdChanged && normSrc.endsWith('.xml')) {
    const clonedDoc = srcPkg.readXmlDom(normSrc).cloneNode(true) as Document;
    remapDomRIdAttributes(docRoot(clonedDoc), clonedDoc, childRIdMap);
    dstPkg.setXmlPart(dstPartUri, clonedDoc);
  } else {
    dstPkg.setBinaryPart(dstPartUri, new Uint8Array(rawBytes));
  }

  return dstPartUri;
}

function graftNotesSlideForSlide(
  srcPkg: OpcPackage,
  dstPkg: OpcPackage,
  srcCt: SourceContentTypesIndex,
  srcNotesUri: string,
  dstSlideUri: string,
  copiedPartMap: Map<string, string>,
): string {
  const normNotes = normalizePartUri(srcNotesUri);
  const dstNotesUri = dstPkg.allocatePartNumberedUri('ppt/notesSlides', 'notesSlide', 'xml');
  const rawNotesBytes = srcPkg.getRawBytes(normNotes);
  if (!rawNotesBytes) {
    throw new Error(`Compiled PPTX is missing notesSlide part "${normNotes}"`);
  }

  const notesRIdMap = new Map<string, string>();
  let anyNotesRIdChanged = false;

  for (const nRel of srcPkg.rels.listRelationships(normNotes)) {
    if (nRel.typeUri === REL_TYPE_SLIDE) {
      const newRId = dstPkg.rels.addRelationship(dstNotesUri, REL_TYPE_SLIDE, dstSlideUri, {
        preferredId: nRel.rId,
      });
      notesRIdMap.set(nRel.rId, newRId);
      if (newRId !== nRel.rId) anyNotesRIdChanged = true;
    } else if (nRel.typeUri === REL_TYPE_NOTES_MASTER) {
      const dstNotesMasterUri = ensureNotesMasterPart(dstPkg);
      const newRId = dstPkg.rels.addRelationship(
        dstNotesUri,
        REL_TYPE_NOTES_MASTER,
        dstNotesMasterUri,
        { preferredId: nRel.rId },
      );
      notesRIdMap.set(nRel.rId, newRId);
      if (newRId !== nRel.rId) anyNotesRIdChanged = true;
    } else if (nRel.targetMode === 'External') {
      const newRId = dstPkg.rels.addRelationship(dstNotesUri, nRel.typeUri, nRel.target, {
        targetMode: 'External',
        preferredId: nRel.rId,
      });
      notesRIdMap.set(nRel.rId, newRId);
      if (newRId !== nRel.rId) anyNotesRIdChanged = true;
    } else if (srcPkg.hasPart(nRel.resolvedTarget)) {
      const dstTarget = copyTransitiveInternalPart(
        srcPkg,
        dstPkg,
        srcCt,
        nRel.resolvedTarget,
        copiedPartMap,
      );
      const newRId = dstPkg.rels.addRelationship(dstNotesUri, nRel.typeUri, dstTarget, {
        preferredId: nRel.rId,
      });
      notesRIdMap.set(nRel.rId, newRId);
      if (newRId !== nRel.rId) anyNotesRIdChanged = true;
    }
  }

  // Ensure mandatory back-link to dstSlideUri and notesMaster even if source notesSlide omitted its .rels
  if (dstPkg.rels.findRelationshipsByType(dstNotesUri, REL_TYPE_NOTES_MASTER).length === 0) {
    const dstNotesMasterUri = ensureNotesMasterPart(dstPkg);
    dstPkg.rels.addRelationship(dstNotesUri, REL_TYPE_NOTES_MASTER, dstNotesMasterUri);
  }
  if (dstPkg.rels.findRelationshipsByType(dstNotesUri, REL_TYPE_SLIDE).length === 0) {
    dstPkg.rels.addRelationship(dstNotesUri, REL_TYPE_SLIDE, dstSlideUri);
  }

  if (anyNotesRIdChanged) {
    const clonedNotesDoc = srcPkg.readXmlDom(normNotes).cloneNode(true) as Document;
    remapDomRIdAttributes(docRoot(clonedNotesDoc), clonedNotesDoc, notesRIdMap);
    dstPkg.setXmlPart(dstNotesUri, clonedNotesDoc);
  } else {
    dstPkg.setBinaryPart(dstNotesUri, new Uint8Array(rawNotesBytes));
  }
  dstPkg.ensureContentTypeOverride(dstNotesUri, CT_NOTES_SLIDE);
  return dstNotesUri;
}

function sanitizeSlideCNvPrIdsInPlace(slideDoc: Document): void {
  const root = docRoot(slideDoc);
  const allCNvPrs = findDescendants(root, 'cNvPr');
  let maxId = 0;
  for (const cNvPr of allCNvPrs) {
    const id = getIntAttr(cNvPr, 'id');
    if (id !== undefined && id > maxId) {
      maxId = id;
    }
  }

  const seen = new Set<number>();
  const remappedIds = new Map<string, string>();
  for (const cNvPr of allCNvPrs) {
    const id = getIntAttr(cNvPr, 'id');
    if (id === undefined || id < 1 || seen.has(id)) {
      maxId += 1;
      const oldAttr = getAttr(cNvPr, 'id');
      cNvPr.setAttribute('id', String(maxId));
      seen.add(maxId);
      if (oldAttr && !remappedIds.has(oldAttr)) {
        remappedIds.set(oldAttr, String(maxId));
      }
    } else {
      seen.add(id);
    }
  }

  if (remappedIds.size > 0) {
    for (const cxn of [
      ...findDescendants(root, 'stCxn'),
      ...findDescendants(root, 'endCxn'),
    ]) {
      const oldId = getAttr(cxn, 'id');
      if (oldId && remappedIds.has(oldId)) {
        cxn.setAttribute('id', remappedIds.get(oldId)!);
      }
    }
    for (const spTgt of findDescendants(root, 'spTgt')) {
      const oldSpid = getAttr(spTgt, 'spid');
      if (oldSpid && remappedIds.has(oldSpid)) {
        spTgt.setAttribute('spid', remappedIds.get(oldSpid)!);
      }
    }
  }
}

function registerNewSlideInPresentation(
  dstPkg: OpcPackage,
  numericSldId: number,
  dstSlideUri: string,
): void {
  const presRId = dstPkg.rels.addRelationship('ppt/presentation.xml', REL_TYPE_SLIDE, dstSlideUri);
  const presDoc = dstPkg.getMutableXmlDom('ppt/presentation.xml');
  const presRoot = docRoot(presDoc);
  let sldIdLst = findDirectChild(presRoot, 'sldIdLst');
  if (!sldIdLst) {
    sldIdLst = createPEl(presDoc, 'sldIdLst');
    insertChildInOrder(presRoot, sldIdLst, PRESENTATION_CHILD_ORDER);
  }
  const sldIdEl = createPEl(presDoc, 'sldId');
  sldIdEl.setAttribute('id', String(numericSldId));
  setRAttr(presDoc, sldIdEl, 'id', presRId);
  sldIdLst.appendChild(sldIdEl);
}

function shouldAdoptSourceTheme(
  dstPkg: OpcPackage,
  targetSlideIdSet: ReadonlySet<string>,
  existingCanonicalSlideIds: readonly string[],
): boolean {
  const hasNonPlaceholderSlides = existingCanonicalSlideIds.some(
    (id) => !targetSlideIdSet.has(id),
  );
  if (!hasNonPlaceholderSlides) {
    return true;
  }
  if (!dstPkg.hasPart('ppt/theme/theme1.xml')) {
    return true;
  }
  try {
    const themeDoc = dstPkg.readXmlDom('ppt/theme/theme1.xml');
    const themeName = (getAttr(themeDoc.documentElement, 'name') ?? '').trim();
    return themeName === '' || themeName === 'Office Theme';
  } catch {
    return false;
  }
}

function adoptThemeFromCompiledPackage(
  srcPkg: OpcPackage,
  dstPkg: OpcPackage,
  srcCt: SourceContentTypesIndex,
  copiedPartMap: Map<string, string>,
  syncCanvasSize: boolean,
): void {
  const srcThemeRels = srcPkg.rels.findRelationshipsByType('ppt/presentation.xml', REL_TYPE_THEME);
  const srcThemeUri =
    srcThemeRels[0]?.resolvedTarget && srcPkg.hasPart(srcThemeRels[0].resolvedTarget)
      ? srcThemeRels[0].resolvedTarget
      : srcPkg.hasPart('ppt/theme/theme1.xml')
        ? 'ppt/theme/theme1.xml'
        : null;

  if (srcThemeUri) {
    const rawThemeBytes = srcPkg.getRawBytes(srcThemeUri)!;
    const dstThemeUri = 'ppt/theme/theme1.xml';

    // Clean any previous theme1.xml relationships before adopting new theme relationships
    for (const oldRel of dstPkg.rels.listRelationships(dstThemeUri)) {
      dstPkg.rels.removeRelationship(dstThemeUri, oldRel.rId);
    }

    const themeSubRels = srcPkg.rels.listRelationships(srcThemeUri);
    if (themeSubRels.length > 0) {
      const themeRIdMap = new Map<string, string>();
      let changed = false;
      for (const tRel of themeSubRels) {
        if (tRel.targetMode === 'External') {
          const newRId = dstPkg.rels.addRelationship(dstThemeUri, tRel.typeUri, tRel.target, {
            targetMode: 'External',
            preferredId: tRel.rId,
          });
          themeRIdMap.set(tRel.rId, newRId);
          if (newRId !== tRel.rId) changed = true;
        } else if (srcPkg.hasPart(tRel.resolvedTarget)) {
          const dstTarget = copyTransitiveInternalPart(
            srcPkg,
            dstPkg,
            srcCt,
            tRel.resolvedTarget,
            copiedPartMap,
          );
          const newRId = dstPkg.rels.addRelationship(dstThemeUri, tRel.typeUri, dstTarget, {
            preferredId: tRel.rId,
          });
          themeRIdMap.set(tRel.rId, newRId);
          if (newRId !== tRel.rId) changed = true;
        }
      }
      if (changed) {
        const clonedTheme = srcPkg.readXmlDom(srcThemeUri).cloneNode(true) as Document;
        remapDomRIdAttributes(docRoot(clonedTheme), clonedTheme, themeRIdMap);
        dstPkg.setXmlPart(dstThemeUri, clonedTheme);
      } else {
        dstPkg.setBinaryPart(dstThemeUri, new Uint8Array(rawThemeBytes));
      }
    } else {
      dstPkg.setBinaryPart(dstThemeUri, new Uint8Array(rawThemeBytes));
    }

    dstPkg.ensureContentTypeOverride(dstThemeUri, CT_THEME);
    dstPkg.rels.ensureRelationship('ppt/presentation.xml', REL_TYPE_THEME, dstThemeUri);
  }

  if (syncCanvasSize && srcPkg.hasPart('ppt/presentation.xml') && dstPkg.hasPart('ppt/presentation.xml')) {
    const srcPres = srcPkg.readXmlDom('ppt/presentation.xml');
    const srcSldSz = findDirectChild(srcPres.documentElement, 'sldSz');
    const cx = getAttr(srcSldSz, 'cx');
    const cy = getAttr(srcSldSz, 'cy');
    if (cx && cy) {
      const dstPres = dstPkg.getMutableXmlDom('ppt/presentation.xml');
      let dstSldSz = findDirectChild(dstPres.documentElement, 'sldSz');
      if (!dstSldSz) {
        dstSldSz = createPEl(dstPres, 'sldSz');
        insertChildInOrder(docRoot(dstPres), dstSldSz, PRESENTATION_CHILD_ORDER);
      }
      dstSldSz.setAttribute('cx', cx);
      dstSldSz.setAttribute('cy', cy);
    }
  }
}

/**
 * Grafts all slides (plus transitive charts, embedded `.xlsx` workbooks, media, notes, and `[Content_Types].xml` entries)
 * from `compiledPptxBytes` into `domMutator`'s backing `OpcPackage`, refreshing live `PresentationInitState`.
 */
export function graftCompiledSlidesWithMutator(
  domMutator: OoxmlDomMutator,
  compiledPptxBytes: Uint8Array,
  options?: GraftCompiledSlidesOptions,
): {
  graftedSlideIds: string[];
  relationshipsByPart: ReturnType<OoxmlDomMutator['refreshFullStateFromPackage']>['relationshipsByPart'];
  preservedOpaqueParts: string[];
} {
  const dstPkg = domMutator.getPackage();
  const srcPkg = OpcPackage.fromPptxBytes(compiledPptxBytes);
  const srcCt = readSourceContentTypes(srcPkg);
  const srcSlideUris = listOrderedSlidePartUris(srcPkg);
  const copiedPartMap = new Map<string, string>();

  const existingSlideMap = domMutator.getSlideIdToPartUriMap();
  const existingCanonicalIds = [...existingSlideMap.keys()];
  const resolvedTargetCanonicalIds = (options?.targetSlideIds ?? []).map((id) =>
    domMutator.resolveCanonicalSlideId(id),
  );
  const targetCanonicalSet = new Set(resolvedTargetCanonicalIds);

  if (options?.adoptThemeIfBlank) {
    const canAdopt = shouldAdoptSourceTheme(dstPkg, targetCanonicalSet, existingCanonicalIds);
    const hasNoNonPlaceholderSlides = existingCanonicalIds.every((id) =>
      targetCanonicalSet.has(id),
    );
    if (canAdopt) {
      adoptThemeFromCompiledPackage(
        srcPkg,
        dstPkg,
        srcCt,
        copiedPartMap,
        hasNoNonPlaceholderSlides,
      );
    }
  }

  const defaultLayoutUri = selectPreferredDestinationLayoutUri(dstPkg);
  const graftedSlideIds: string[] = [];

  for (let i = 0; i < srcSlideUris.length; i += 1) {
    const srcSlideUri = srcSlideUris[i]!;
    const rawTargetId = options?.targetSlideIds?.[i];
    const candidateCanonicalId = rawTargetId
      ? domMutator.resolveCanonicalSlideId(rawTargetId)
      : undefined;
    const existingTargetPartUri = candidateCanonicalId
      ? existingSlideMap.get(candidateCanonicalId)
      : undefined;

    let canonicalSlideId: string;
    let dstSlideUri: string;
    let layoutUri = defaultLayoutUri;
    let preserveHiddenFlag = false;
    let preserveExistingNotesUri: string | undefined;

    if (candidateCanonicalId && existingTargetPartUri && dstPkg.hasPart(existingTargetPartUri)) {
      canonicalSlideId = candidateCanonicalId;
      dstSlideUri = existingTargetPartUri;

      const prevSlideDoc = dstPkg.readXmlDom(dstSlideUri);
      const showAttr = getAttr(prevSlideDoc.documentElement, 'show');
      preserveHiddenFlag = showAttr === '0' || showAttr === 'false';

      const prevLayoutRel = dstPkg.rels.findRelationshipsByType(
        dstSlideUri,
        REL_TYPE_SLIDE_LAYOUT,
      )[0];
      if (prevLayoutRel && dstPkg.hasPart(prevLayoutRel.resolvedTarget)) {
        layoutUri = prevLayoutRel.resolvedTarget;
      }

      const srcHasNotes =
        srcPkg.rels.findRelationshipsByType(srcSlideUri, REL_TYPE_NOTES_SLIDE).length > 0;
      for (const oldRel of dstPkg.rels.listRelationships(dstSlideUri)) {
        if (oldRel.typeUri === REL_TYPE_NOTES_SLIDE && oldRel.targetMode !== 'External') {
          if (!srcHasNotes && dstPkg.hasPart(oldRel.resolvedTarget)) {
            preserveExistingNotesUri = oldRel.resolvedTarget;
          } else {
            const orphanNotes = oldRel.resolvedTarget;
            dstPkg.deletePart(orphanNotes);
            dstPkg.deletePart(`ppt/notesSlides/_rels/${basenamePosix(orphanNotes)}.rels`);
            dstPkg.removeContentTypeOverride(orphanNotes);
          }
        }
        dstPkg.rels.removeRelationship(dstSlideUri, oldRel.rId);
      }
    } else {
      const requestedNumericMatch = rawTargetId ? /^p(\d+)$/.exec(rawTargetId) : null;
      const allocatedNum = dstPkg.allocateSlideNumericId(
        requestedNumericMatch ? Number.parseInt(requestedNumericMatch[1]!, 10) : undefined,
      );
      canonicalSlideId = `p${allocatedNum}`;
      if (rawTargetId && rawTargetId !== canonicalSlideId) {
        domMutator.registerSlideAlias(rawTargetId, canonicalSlideId);
      }
      dstSlideUri = dstPkg.allocatePartNumberedUri('ppt/slides', 'slide', 'xml');
      registerNewSlideInPresentation(dstPkg, allocatedNum, dstSlideUri);
    }

    const clonedSlideDoc = srcPkg.readXmlDom(srcSlideUri).cloneNode(true) as Document;
    if (preserveHiddenFlag) {
      docRoot(clonedSlideDoc).setAttribute('show', '0');
    }

    // Bind destination slideLayout first
    dstPkg.rels.addRelationship(dstSlideUri, REL_TYPE_SLIDE_LAYOUT, layoutUri);
    if (preserveExistingNotesUri) {
      dstPkg.rels.addRelationship(dstSlideUri, REL_TYPE_NOTES_SLIDE, preserveExistingNotesUri);
    }

    const slideRIdMap = new Map<string, string>();
    for (const rel of srcPkg.rels.listRelationships(srcSlideUri)) {
      if (rel.typeUri === REL_TYPE_SLIDE_LAYOUT || rel.typeUri === REL_TYPE_SLIDE_MASTER) {
        continue;
      }
      if (rel.typeUri === REL_TYPE_NOTES_SLIDE && rel.targetMode !== 'External') {
        if (srcPkg.hasPart(rel.resolvedTarget)) {
          const dstNotesUri = graftNotesSlideForSlide(
            srcPkg,
            dstPkg,
            srcCt,
            rel.resolvedTarget,
            dstSlideUri,
            copiedPartMap,
          );
          const newRId = dstPkg.rels.addRelationship(
            dstSlideUri,
            REL_TYPE_NOTES_SLIDE,
            dstNotesUri,
          );
          slideRIdMap.set(rel.rId, newRId);
        }
        continue;
      }
      if (rel.targetMode === 'External') {
        const newRId = dstPkg.rels.addRelationship(dstSlideUri, rel.typeUri, rel.target, {
          targetMode: 'External',
        });
        slideRIdMap.set(rel.rId, newRId);
      } else if (srcPkg.hasPart(rel.resolvedTarget)) {
        const dstTargetUri = copyTransitiveInternalPart(
          srcPkg,
          dstPkg,
          srcCt,
          rel.resolvedTarget,
          copiedPartMap,
        );
        const newRId = dstPkg.rels.addRelationship(dstSlideUri, rel.typeUri, dstTargetUri);
        slideRIdMap.set(rel.rId, newRId);
      }
    }

    remapDomRIdAttributes(docRoot(clonedSlideDoc), clonedSlideDoc, slideRIdMap);
    sanitizeSlideCNvPrIdsInPlace(clonedSlideDoc);

    dstPkg.setXmlPart(dstSlideUri, clonedSlideDoc);
    dstPkg.ensureContentTypeOverride(dstSlideUri, CT_SLIDE);
    graftedSlideIds.push(canonicalSlideId);
  }

  const refreshed = domMutator.refreshFullStateFromPackage();
  return {
    graftedSlideIds,
    relationshipsByPart: refreshed.relationshipsByPart,
    preservedOpaqueParts: refreshed.preservedOpaqueParts,
  };
}

function unwrapPrimaryDrawableForHandleKind(node: Element): Element {
  if (localNameOf(node) === 'AlternateContent') {
    const choice = findDirectChild(node, 'Choice');
    const choiceChild = findDirectChildren(choice)[0];
    if (choiceChild) return choiceChild;
    const fallback = findDirectChild(node, 'Fallback');
    const fbChild = findDirectChildren(fallback)[0];
    if (fbChild) return fbChild;
  }
  return node;
}

function appendDrawableBeforeSpTreeExtLst(spTree: Element, drawableEl: Element): void {
  const extLst = findDirectChild(spTree, 'extLst');
  if (extLst) {
    spTree.insertBefore(drawableEl, extLst);
  } else {
    spTree.appendChild(drawableEl);
  }
}

/**
 * Extracts all top-level drawable shapes/charts/tables/formulas/images/groups from `sourceSlideIndex`
 * (default `0`) of `compiledPptxBytes`, copies their transitive OPC relationships into `targetSlideId`,
 * assigns fresh monotonic `<p:cNvPr id>`s, optionally removes `removePlaceholderElementId`,
 * and refreshes live `PresentationInitState`.
 */
export function graftCompiledShapesIntoSlideWithMutator(
  domMutator: OoxmlDomMutator,
  targetSlideId: string,
  compiledPptxBytes: Uint8Array,
  options?: GraftCompiledShapesOptions,
): {
  graftedElementIds: string[];
  relationshipsByPart: ReturnType<OoxmlDomMutator['refreshFullStateFromPackage']>['relationshipsByPart'];
  preservedOpaqueParts: string[];
} {
  const canonicalSlideId = domMutator.resolveCanonicalSlideId(targetSlideId);
  const dstSlideUri = domMutator.resolveSlidePartUri(canonicalSlideId);
  const dstPkg = domMutator.getPackage();

  const srcPkg = OpcPackage.fromPptxBytes(compiledPptxBytes);
  const srcCt = readSourceContentTypes(srcPkg);
  const srcSlideUris = listOrderedSlidePartUris(srcPkg);
  const sourceSlideIndex = options?.sourceSlideIndex ?? 0;

  if (
    !Number.isInteger(sourceSlideIndex) ||
    sourceSlideIndex < 0 ||
    sourceSlideIndex >= srcSlideUris.length
  ) {
    throw new Error(
      `graftCompiledShapesIntoSlide sourceSlideIndex ${String(sourceSlideIndex)} out of range (0..${Math.max(0, srcSlideUris.length - 1)})`,
    );
  }

  const srcSlideUri = srcSlideUris[sourceSlideIndex]!;
  const srcSlideDoc = srcPkg.readXmlDom(srcSlideUri);
  const srcSpTree = findDirectChild(findDirectChild(srcSlideDoc.documentElement, 'cSld'), 'spTree');
  if (!srcSpTree) {
    throw new Error(`Compiled source slide "${srcSlideUri}" has no <p:spTree>`);
  }

  if (options?.removePlaceholderElementId) {
    domMutator.removeElementByIdIfPresent(targetSlideId, options.removePlaceholderElementId);
  }

  const dstSlideDoc = dstPkg.getMutableXmlDom(dstSlideUri);
  copyMissingRootXmlnsDeclarations(srcSlideDoc.documentElement, dstSlideDoc.documentElement);

  const dstSpTree = findDirectChild(findDirectChild(dstSlideDoc.documentElement, 'cSld'), 'spTree');
  if (!dstSpTree) {
    throw new Error(`Destination slide "${dstSlideUri}" has no <p:spTree>`);
  }

  const copiedPartMap = new Map<string, string>();
  const srcRelMap = new Map(
    srcPkg.rels.listRelationships(srcSlideUri).map((r) => [r.rId, r] as const),
  );
  const remappedSlideRIds = new Map<string, string>();
  const batchCNvPrMap = new Map<string, string>();
  const importedElements: Element[] = [];
  const graftedElementIds: string[] = [];

  for (const child of findDirectChildren(srcSpTree)) {
    const lname = localNameOf(child);
    if (!DRAWABLE_SPTREE_NAMES.has(lname)) {
      continue;
    }

    const imported = dstSlideDoc.importNode(child, true) as Element;

    // 1. Copy & remap all OPC relationships referenced inside this drawable subtree
    const referencedRIds = collectDomRIdReferences(imported);
    for (const srcRId of referencedRIds) {
      if (remappedSlideRIds.has(srcRId)) continue;
      const rel = srcRelMap.get(srcRId);
      if (!rel || SKIPPED_TRANSITIVE_REL_TYPES.has(rel.typeUri)) {
        continue;
      }
      if (rel.targetMode === 'External') {
        const dstRId = dstPkg.rels.addRelationship(dstSlideUri, rel.typeUri, rel.target, {
          targetMode: 'External',
        });
        remappedSlideRIds.set(srcRId, dstRId);
      } else if (srcPkg.hasPart(rel.resolvedTarget)) {
        const dstTargetUri = copyTransitiveInternalPart(
          srcPkg,
          dstPkg,
          srcCt,
          rel.resolvedTarget,
          copiedPartMap,
        );
        const dstRId = dstPkg.rels.addRelationship(dstSlideUri, rel.typeUri, dstTargetUri);
        remappedSlideRIds.set(srcRId, dstRId);
      }
    }
    remapDomRIdAttributes(imported, dstSlideDoc, remappedSlideRIds);

    // 2. Assign fresh monotonic <p:cNvPr id> across root drawable and any nested group children
    const unwrapped = unwrapPrimaryDrawableForHandleKind(imported);
    const allCNvPrs = findDescendants(imported, 'cNvPr');
    let rootAssignedId: number | undefined;

    for (const cNvPr of allCNvPrs) {
      const oldId = getAttr(cNvPr, 'id');
      const freshId = dstPkg.allocateCNvPrId(dstSlideUri);
      cNvPr.setAttribute('id', String(freshId));
      if (rootAssignedId === undefined) {
        rootAssignedId = freshId;
      }
      if (oldId && !batchCNvPrMap.has(oldId)) {
        batchCNvPrMap.set(oldId, String(freshId));
      }
    }

    if (rootAssignedId === undefined) {
      rootAssignedId = dstPkg.allocateCNvPrId(dstSlideUri);
    }

    const prefix = localNameOf(unwrapped) === 'grpSp' ? 'g' : 's';
    graftedElementIds.push(`${canonicalSlideId}_${prefix}${rootAssignedId}`);

    appendDrawableBeforeSpTreeExtLst(dstSpTree, imported);
    importedElements.push(imported);
  }

  // 3. Remap intra-batch connector stCxn/endCxn target IDs if connectors and target shapes were grafted together
  if (batchCNvPrMap.size > 0) {
    for (const imported of importedElements) {
      for (const cxnBind of [
        ...findDescendants(imported, 'stCxn'),
        ...findDescendants(imported, 'endCxn'),
      ]) {
        const oldTargetId = getAttr(cxnBind, 'id');
        if (oldTargetId && batchCNvPrMap.has(oldTargetId)) {
          cxnBind.setAttribute('id', batchCNvPrMap.get(oldTargetId)!);
        }
      }
    }
  }

  const refreshed = domMutator.refreshFullStateFromPackage();
  return {
    graftedElementIds,
    relationshipsByPart: refreshed.relationshipsByPart,
    preservedOpaqueParts: refreshed.preservedOpaqueParts,
  };
}
