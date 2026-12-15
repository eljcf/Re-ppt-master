import type { Document, Element, Node } from '@xmldom/xmldom';
import { unzipSync } from 'fflate';
import type { SlideTreePresentationNode } from '@re-ppt-master/slidetree';
import { type OoxmlIntegrityReport, projectToSlideTree } from './adapter.js';
import {
  normalizePartUri,
  ownerPartUriForRels,
  relsPartUriFor,
  resolveOpcTargetUri,
} from './opc-package.js';
import { parsePptxToSnapshot } from './snapshot-parser.js';
import {
  decodeUtf8,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getIntAttr,
  isElementNode,
  NS_R,
  tryParseXmlDom,
} from './xml-utils.js';

export interface OoxmlBytesIntegrityReport extends OoxmlIntegrityReport {
  zipValid: boolean;
  malformedXmlParts: string[];
  missingContentTypeParts: string[];
  duplicateShapeIds: string[];
  slideTree?: SlideTreePresentationNode;
}

function collectPartRIdReferences(root: Element | null | undefined): string[] {
  if (!root) return [];
  const refs: string[] = [];
  const walk = (n: Node): void => {
    if (isElementNode(n) && n.attributes) {
      for (let i = 0; i < n.attributes.length; i += 1) {
        const attr = n.attributes.item(i);
        if (!attr) continue;
        if (
          (attr.namespaceURI === NS_R ||
            attr.name === 'r:id' ||
            attr.name === 'r:embed' ||
            attr.name === 'r:link') &&
          attr.value.length > 0
        ) {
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

/**
 * Re-parses exported `.pptx` bytes from scratch to verify:
 * 1. ZIP container readability & required core OPC parts
 * 2. XML well-formedness of every `.xml` and `.rels` part
 * 3. `[Content_Types].xml` Default/Override coverage for every part
 * 4. Zero dangling `rId` targets across all `_rels/*.rels` and XML `r:id`/`r:embed` refs
 * 5. Zero duplicate `<p:cNvPr id>` within any slide & valid `<p:sldId id >= 256>`
 * 6. Full re-read `SlideTreePresentationNode`
 */
export function verifyPptxBytesIntegrity(bytes: Uint8Array): OoxmlBytesIntegrityReport {
  const danglingRelationshipIds: string[] = [];
  const malformedXmlParts: string[] = [];
  const missingContentTypeParts: string[] = [];
  const duplicateShapeIds: string[] = [];

  let rawEntries: Record<string, Uint8Array>;
  try {
    rawEntries = unzipSync(bytes);
  } catch {
    return {
      valid: false,
      zipValid: false,
      slideCount: 0,
      danglingRelationshipIds,
      preservedOpaquePartCount: 0,
      malformedXmlParts: ['<zip>: failed to unzip archive'],
      missingContentTypeParts,
      duplicateShapeIds,
    };
  }

  const parts = new Map<string, Uint8Array>();
  for (const [k, v] of Object.entries(rawEntries)) {
    if (k.endsWith('/')) continue;
    const norm = normalizePartUri(k);
    if (norm) {
      parts.set(norm, v);
    }
  }

  for (const required of ['[Content_Types].xml', '_rels/.rels', 'ppt/presentation.xml']) {
    if (!parts.has(required)) {
      missingContentTypeParts.push(required);
    }
  }

  // 1. Parse and verify XML well-formedness on every .xml and .rels entry
  const parsedDocs = new Map<string, Document>();
  for (const [partUri, partBytes] of parts.entries()) {
    if (partUri.endsWith('.xml') || partUri.endsWith('.rels')) {
      const { doc, errors } = tryParseXmlDom(decodeUtf8(partBytes), partUri);
      if (!doc || errors.length > 0) {
        malformedXmlParts.push(partUri);
      } else {
        parsedDocs.set(partUri, doc);
      }
    }
  }

  // 2. Verify [Content_Types].xml coverage
  const ctDoc = parsedDocs.get('[Content_Types].xml');
  if (ctDoc) {
    const defaultExts = new Set<string>();
    const overrides = new Set<string>();
    for (const def of findDirectChildren(ctDoc.documentElement, 'Default')) {
      const ext = (getAttr(def, 'Extension') ?? '').toLowerCase();
      if (ext) defaultExts.add(ext);
    }
    for (const ov of findDirectChildren(ctDoc.documentElement, 'Override')) {
      const partName = normalizePartUri(getAttr(ov, 'PartName') ?? '');
      if (partName) overrides.add(partName);
    }

    for (const partUri of parts.keys()) {
      if (partUri === '[Content_Types].xml') continue;
      if (overrides.has(partUri)) continue;
      const dot = partUri.lastIndexOf('.');
      const ext = dot >= 0 ? partUri.slice(dot + 1).toLowerCase() : '';
      if (!ext || !defaultExts.has(ext)) {
        missingContentTypeParts.push(partUri);
      }
    }
  }

  // 3. Verify all _rels/*.rels targets & rId uniqueness
  const relIdsByOwnerPart = new Map<string, Set<string>>();
  for (const [partUri, doc] of parsedDocs.entries()) {
    if (!partUri.endsWith('.rels')) continue;
    const owner = ownerPartUriForRels(partUri);
    if (owner === null) {
      malformedXmlParts.push(partUri);
      continue;
    }
    if (owner !== '' && !parts.has(owner)) {
      danglingRelationshipIds.push(`${partUri}#orphan_owner:${owner}`);
    }

    const rIdSet = new Set<string>();
    for (const rel of findDirectChildren(doc.documentElement, 'Relationship')) {
      const rId = getAttr(rel, 'Id') ?? '';
      const target = getAttr(rel, 'Target') ?? '';
      const targetMode = getAttr(rel, 'TargetMode');
      if (!rId) {
        danglingRelationshipIds.push(`${partUri}#missing_id`);
        continue;
      }
      if (rIdSet.has(rId)) {
        danglingRelationshipIds.push(`${partUri}#duplicate_${rId}`);
      }
      rIdSet.add(rId);

      if (targetMode !== 'External') {
        const resolved = resolveOpcTargetUri(owner, target);
        if (!resolved || !parts.has(resolved)) {
          danglingRelationshipIds.push(`${partUri}#${rId}->${resolved}`);
        }
      }
    }
    relIdsByOwnerPart.set(owner, rIdSet);
  }

  // 4. Verify presentation.xml sldId uniqueness & r:id resolution, and slide cNvPr uniqueness
  let slideCount = 0;
  const slidePartSet = new Set<string>();
  const presDoc = parsedDocs.get('ppt/presentation.xml');
  if (presDoc) {
    const presRels = relIdsByOwnerPart.get('ppt/presentation.xml') ?? new Set<string>();
    for (const rId of collectPartRIdReferences(presDoc.documentElement)) {
      if (!presRels.has(rId)) {
        danglingRelationshipIds.push(`ppt/presentation.xml#${rId}`);
      }
    }

    const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
    const seenSldIds = new Set<number>();
    const presRelsDoc = parsedDocs.get(relsPartUriFor('ppt/presentation.xml'));
    const presTargetByRId = new Map<string, string>();
    if (presRelsDoc) {
      for (const rel of findDirectChildren(presRelsDoc.documentElement, 'Relationship')) {
        const id = getAttr(rel, 'Id');
        const t = getAttr(rel, 'Target');
        if (id && t && getAttr(rel, 'TargetMode') !== 'External') {
          presTargetByRId.set(id, resolveOpcTargetUri('ppt/presentation.xml', t));
        }
      }
    }

    for (const sldIdEl of findDirectChildren(sldIdLst, 'sldId')) {
      slideCount += 1;
      const idNum = getIntAttr(sldIdEl, 'id');
      if (idNum === undefined || idNum < 256 || seenSldIds.has(idNum)) {
        duplicateShapeIds.push(`ppt/presentation.xml#sldId:${String(idNum)}`);
      } else {
        seenSldIds.add(idNum);
      }
      const rId = getAttr(sldIdEl, 'id', NS_R);
      if (rId) {
        const targetSlideUri = presTargetByRId.get(rId);
        if (targetSlideUri) {
          slidePartSet.add(targetSlideUri);
        }
      }
    }
  }

  for (const [partUri, doc] of parsedDocs.entries()) {
    if (!/^ppt\/slides\/slide\d+\.xml$/i.test(partUri)) continue;
    const slideRels = relIdsByOwnerPart.get(partUri) ?? new Set<string>();
    for (const rId of collectPartRIdReferences(doc.documentElement)) {
      if (!slideRels.has(rId)) {
        danglingRelationshipIds.push(`${partUri}#${rId}`);
      }
    }

    const seenCNvPrIds = new Set<number>();
    for (const cNvPr of findDescendants(doc.documentElement, 'cNvPr')) {
      const idNum = getIntAttr(cNvPr, 'id');
      if (idNum === undefined || idNum < 1) {
        duplicateShapeIds.push(`${partUri}#cNvPr:${String(getAttr(cNvPr, 'id'))}`);
      } else if (seenCNvPrIds.has(idNum)) {
        duplicateShapeIds.push(`${partUri}#cNvPr:${idNum}`);
      } else {
        seenCNvPrIds.add(idNum);
      }
    }
  }

  let preservedOpaquePartCount = 0;
  for (const partUri of parts.keys()) {
    if (
      !partUri.endsWith('.rels') &&
      partUri !== '[Content_Types].xml' &&
      partUri !== 'ppt/presentation.xml' &&
      !slidePartSet.has(partUri)
    ) {
      preservedOpaquePartCount += 1;
    }
  }

  const valid =
    malformedXmlParts.length === 0 &&
    missingContentTypeParts.length === 0 &&
    danglingRelationshipIds.length === 0 &&
    duplicateShapeIds.length === 0;

  let slideTree: SlideTreePresentationNode | undefined;
  if (malformedXmlParts.length === 0 && parts.has('ppt/presentation.xml')) {
    try {
      const snapshot = parsePptxToSnapshot(bytes);
      slideTree = projectToSlideTree(snapshot.presentation);
    } catch {
      // If snapshot parsing fails, omit slideTree
    }
  }

  return {
    valid,
    zipValid: true,
    slideCount,
    danglingRelationshipIds,
    preservedOpaquePartCount,
    malformedXmlParts,
    missingContentTypeParts,
    duplicateShapeIds,
    ...(slideTree !== undefined ? { slideTree } : {}),
  };
}
