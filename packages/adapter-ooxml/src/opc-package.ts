import type { Document } from '@xmldom/xmldom';
import { unzipSync, zipSync } from 'fflate';
import {
  decodeUtf8,
  docRoot,
  findDescendants,
  findDirectChild,
  findDirectChildren,
  getAttr,
  getIntAttr,
  NS_CT,
  NS_PKG_REL,
  parseXmlDom,
  serializeXmlDom,
  XML_DECLARATION,
} from './xml-utils.js';

export function normalizePartUri(uri: string): string {
  const forward = uri.replace(/\\/g, '/').replace(/^\/+/, '');
  const segments = forward.split('/');
  const stack: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === '.') continue;
    if (seg === '..') {
      stack.pop();
    } else {
      stack.push(seg);
    }
  }
  return stack.join('/');
}

export function dirnamePosix(partUri: string): string {
  const norm = normalizePartUri(partUri);
  const idx = norm.lastIndexOf('/');
  return idx < 0 ? '' : norm.slice(0, idx);
}

export function basenamePosix(partUri: string): string {
  const norm = normalizePartUri(partUri);
  const idx = norm.lastIndexOf('/');
  return idx < 0 ? norm : norm.slice(idx + 1);
}

export function relsPartUriFor(sourcePartUri: string): string {
  const norm = normalizePartUri(sourcePartUri);
  if (norm === '') {
    return '_rels/.rels';
  }
  const dir = dirnamePosix(norm);
  const base = basenamePosix(norm);
  return dir ? `${dir}/_rels/${base}.rels` : `_rels/${base}.rels`;
}

export function ownerPartUriForRels(relsPartUri: string): string | null {
  const norm = normalizePartUri(relsPartUri);
  if (norm === '_rels/.rels') {
    return '';
  }
  const match = /^(?:(.*)\/)?_rels\/(.+)\.rels$/.exec(norm);
  if (!match) return null;
  const dir = match[1] ?? '';
  const base = match[2]!;
  return dir ? `${dir}/${base}` : base;
}

export function resolveOpcTargetUri(sourcePartUri: string, targetAttr: string): string {
  if (targetAttr.startsWith('/')) {
    return normalizePartUri(targetAttr);
  }
  const baseDir = dirnamePosix(sourcePartUri);
  return normalizePartUri(baseDir ? `${baseDir}/${targetAttr}` : targetAttr);
}

export function makeRelativeOpcTarget(fromSourcePartUri: string, toTargetPartUri: string): string {
  const fromNorm = normalizePartUri(fromSourcePartUri);
  const toNorm = normalizePartUri(toTargetPartUri);
  if (fromNorm === '') {
    return toNorm;
  }
  const fromDir = dirnamePosix(fromNorm);
  const fromSegs = fromDir ? fromDir.split('/') : [];
  const toSegs = toNorm.split('/');
  let common = 0;
  while (
    common < fromSegs.length &&
    common < toSegs.length - 1 &&
    fromSegs[common] === toSegs[common]
  ) {
    common += 1;
  }
  const upCount = fromSegs.length - common;
  const relSegs: string[] = [];
  for (let i = 0; i < upCount; i += 1) {
    relSegs.push('..');
  }
  relSegs.push(...toSegs.slice(common));
  return relSegs.join('/');
}

export interface OpcResolvedRelationship {
  rId: string;
  typeUri: string;
  target: string;
  resolvedTarget: string;
  targetMode?: string;
}

/**
 * Lossless in-memory OPC ZIP container.
 * Any part NOT in `dirtyParts` is written back using its exact original `Uint8Array` bytes.
 */
export class OpcPackage {
  private readonly rawParts = new Map<string, Uint8Array>();
  private readonly domCache = new Map<string, Document>();
  private readonly dirtyParts = new Set<string>();
  public readonly rels: OpcRelationshipManager;
  private maxAllocatedSldId = 255;
  private readonly slideMaxCNvPrId = new Map<string, number>();

  private constructor(entries: Iterable<[string, Uint8Array]>) {
    for (const [rawKey, bytes] of entries) {
      if (rawKey.endsWith('/')) continue;
      const key = normalizePartUri(rawKey);
      if (key) {
        this.rawParts.set(key, bytes);
      }
    }
    this.rels = new OpcRelationshipManager(this);
    this.seedSldIdHighWaterMark();
  }

  public static fromPptxBytes(bytes: Uint8Array): OpcPackage {
    const unzipped = unzipSync(bytes);
    return new OpcPackage(Object.entries(unzipped));
  }

  public clone(): OpcPackage {
    // Materialize any dirty DOM parts into bytes for the clone so no mutable Document is shared
    const entries: Array<[string, Uint8Array]> = [];
    for (const [partUri, rawBytes] of this.rawParts.entries()) {
      if (this.dirtyParts.has(partUri)) {
        const cachedDom = this.domCache.get(partUri);
        entries.push([partUri, cachedDom ? serializeXmlDom(cachedDom) : new Uint8Array(rawBytes)]);
      } else {
        entries.push([partUri, rawBytes]);
      }
    }
    return new OpcPackage(entries);
  }

  private seedSldIdHighWaterMark(): void {
    if (!this.hasPart('ppt/presentation.xml')) return;
    try {
      const presDoc = this.readXmlDom('ppt/presentation.xml');
      const sldIdLst = findDirectChild(presDoc.documentElement, 'sldIdLst');
      for (const sldIdEl of findDirectChildren(sldIdLst, 'sldId')) {
        const idNum = getIntAttr(sldIdEl, 'id');
        if (idNum !== undefined && idNum > this.maxAllocatedSldId && idNum < 2147483648) {
          this.maxAllocatedSldId = idNum;
        }
      }
    } catch {
      // Integrity verifier handles malformed XML explicitly
    }
  }

  public listPartUris(): string[] {
    return [...this.rawParts.keys()];
  }

  public hasPart(partUri: string): boolean {
    return this.rawParts.has(normalizePartUri(partUri));
  }

  public isDirty(partUri: string): boolean {
    return this.dirtyParts.has(normalizePartUri(partUri));
  }

  public getDirtyPartUris(): string[] {
    return [...this.dirtyParts];
  }

  public getRawBytes(partUri: string): Uint8Array | undefined {
    const norm = normalizePartUri(partUri);
    if (this.dirtyParts.has(norm) && this.domCache.has(norm)) {
      return serializeXmlDom(this.domCache.get(norm)!);
    }
    return this.rawParts.get(norm);
  }

  /**
   * Parses an XML part for read-only inspection WITHOUT marking it dirty.
   */
  public readXmlDom(partUri: string): Document {
    const norm = normalizePartUri(partUri);
    const cached = this.domCache.get(norm);
    if (cached) {
      return cached;
    }
    const raw = this.rawParts.get(norm);
    if (!raw) {
      throw new Error(`OPC part "${norm}" does not exist in package`);
    }
    const doc = parseXmlDom(decodeUtf8(raw), norm);
    this.domCache.set(norm, doc);
    return doc;
  }

  /**
   * Returns the live W3C `Document` for `partUri` AND marks `partUri` dirty for serialization.
   */
  public getMutableXmlDom(partUri: string): Document {
    const norm = normalizePartUri(partUri);
    const doc = this.readXmlDom(norm);
    this.dirtyParts.add(norm);
    return doc;
  }

  public markDirty(partUri: string): void {
    const norm = normalizePartUri(partUri);
    if (this.rawParts.has(norm) || this.domCache.has(norm)) {
      this.dirtyParts.add(norm);
    }
  }

  public setXmlPart(partUri: string, xmlContentOrDoc: string | Document): Document {
    const norm = normalizePartUri(partUri);
    const doc =
      typeof xmlContentOrDoc === 'string'
        ? parseXmlDom(xmlContentOrDoc, norm)
        : xmlContentOrDoc;
    this.domCache.set(norm, doc);
    this.rawParts.set(norm, serializeXmlDom(doc));
    this.dirtyParts.add(norm);
    return doc;
  }

  public setBinaryPart(partUri: string, bytes: Uint8Array): void {
    const norm = normalizePartUri(partUri);
    this.domCache.delete(norm);
    this.rawParts.set(norm, bytes);
    this.dirtyParts.add(norm);
  }

  public deletePart(partUri: string): void {
    const norm = normalizePartUri(partUri);
    this.rawParts.delete(norm);
    this.domCache.delete(norm);
    this.dirtyParts.delete(norm);
  }

  public allocateSlideNumericId(requestedId?: number): number {
    if (
      requestedId !== undefined &&
      requestedId >= 256 &&
      requestedId < 2147483648 &&
      requestedId > this.maxAllocatedSldId
    ) {
      this.maxAllocatedSldId = requestedId;
      return requestedId;
    }
    this.maxAllocatedSldId = Math.max(256, this.maxAllocatedSldId + 1);
    return this.maxAllocatedSldId;
  }

  public peekNextSlideNumericId(): number {
    return Math.max(256, this.maxAllocatedSldId + 1);
  }

  public allocatePartNumberedUri(dir: string, prefix: string, ext: string): string {
    const normDir = normalizePartUri(dir);
    const escapedPrefix = prefix.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const escapedExt = ext.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`^${normDir}/${escapedPrefix}(\\d+)\\.${escapedExt}$`, 'i');
    let maxNum = 0;
    for (const uri of this.rawParts.keys()) {
      const m = re.exec(uri);
      if (m) {
        const n = Number.parseInt(m[1]!, 10);
        if (n > maxNum) maxNum = n;
      }
    }
    return `${normDir}/${prefix}${maxNum + 1}.${ext}`;
  }

  public allocateCNvPrId(slidePartUri: string): number {
    const norm = normalizePartUri(slidePartUri);
    let highWater = this.slideMaxCNvPrId.get(norm) ?? 1;
    if (this.hasPart(norm)) {
      const doc = this.readXmlDom(norm);
      for (const cNvPr of findDescendants(doc.documentElement, 'cNvPr')) {
        const idNum = getIntAttr(cNvPr, 'id');
        if (idNum !== undefined && idNum > highWater) {
          highWater = idNum;
        }
      }
    }
    const next = highWater + 1;
    this.slideMaxCNvPrId.set(norm, next);
    return next;
  }

  public ensureContentTypeDefault(extension: string, contentType: string): void {
    const extLower = extension.replace(/^\./, '').toLowerCase();
    const ctDoc = this.readXmlDom('[Content_Types].xml');
    const root = docRoot(ctDoc);
    for (const def of findDirectChildren(root, 'Default')) {
      if ((getAttr(def, 'Extension') ?? '').toLowerCase() === extLower) {
        return; // Already registered — keep [Content_Types].xml untouched!
      }
    }
    this.dirtyParts.add('[Content_Types].xml');
    const el = ctDoc.createElementNS(NS_CT, 'Default');
    el.setAttribute('Extension', extLower);
    el.setAttribute('ContentType', contentType);
    const firstOverride = findDirectChild(root, 'Override');
    if (firstOverride) {
      root.insertBefore(el, firstOverride);
    } else {
      root.appendChild(el);
    }
  }

  public ensureContentTypeOverride(partUri: string, contentType: string): void {
    const partName = `/${normalizePartUri(partUri)}`;
    const ctDoc = this.readXmlDom('[Content_Types].xml');
    const root = docRoot(ctDoc);
    for (const ov of findDirectChildren(root, 'Override')) {
      if (getAttr(ov, 'PartName') === partName) {
        if (getAttr(ov, 'ContentType') === contentType) {
          return; // Already matches — keep [Content_Types].xml untouched!
        }
        this.dirtyParts.add('[Content_Types].xml');
        ov.setAttribute('ContentType', contentType);
        return;
      }
    }
    this.dirtyParts.add('[Content_Types].xml');
    const el = ctDoc.createElementNS(NS_CT, 'Override');
    el.setAttribute('PartName', partName);
    el.setAttribute('ContentType', contentType);
    root.appendChild(el);
  }

  public removeContentTypeOverride(partUri: string): void {
    const partName = `/${normalizePartUri(partUri)}`;
    if (!this.hasPart('[Content_Types].xml')) return;
    const ctDoc = this.readXmlDom('[Content_Types].xml');
    const root = docRoot(ctDoc);
    const matches = findDirectChildren(root, 'Override').filter(
      (ov) => getAttr(ov, 'PartName') === partName,
    );
    if (matches.length === 0) return;
    this.dirtyParts.add('[Content_Types].xml');
    for (const m of matches) {
      root.removeChild(m);
    }
  }

  /**
   * Re-packs the OPC container into a valid `.pptx` `Uint8Array`.
   * Untouched parts are passed directly using their original `Uint8Array` bytes.
   */
  public toPptxBytes(): Uint8Array {
    const zipEntries: Record<string, Uint8Array> = {};
    const orderedKeys = [...this.rawParts.keys()].sort((a, b) => {
      const rank = (k: string): number => {
        if (k === '[Content_Types].xml') return 0;
        if (k === '_rels/.rels') return 1;
        return 2;
      };
      const ra = rank(a);
      const rb = rank(b);
      return ra !== rb ? ra - rb : 0;
    });

    for (const partUri of orderedKeys) {
      if (this.dirtyParts.has(partUri) && this.domCache.has(partUri)) {
        const bytes = serializeXmlDom(this.domCache.get(partUri)!);
        zipEntries[partUri] = bytes;
      } else {
        zipEntries[partUri] = this.rawParts.get(partUri)!;
      }
    }

    return zipSync(zipEntries, { level: 6 });
  }
}

export class OpcRelationshipManager {
  private readonly pkg: OpcPackage;

  constructor(pkg: OpcPackage) {
    this.pkg = pkg;
  }

  public listRelationships(sourcePartUri: string): OpcResolvedRelationship[] {
    const relsUri = relsPartUriFor(sourcePartUri);
    if (!this.pkg.hasPart(relsUri)) {
      return [];
    }
    const doc = this.pkg.readXmlDom(relsUri);
    const out: OpcResolvedRelationship[] = [];
    for (const rel of findDirectChildren(doc.documentElement, 'Relationship')) {
      const rId = getAttr(rel, 'Id') ?? '';
      const typeUri = getAttr(rel, 'Type') ?? '';
      const target = getAttr(rel, 'Target') ?? '';
      const targetMode = getAttr(rel, 'TargetMode') ?? undefined;
      const resolvedTarget =
        targetMode === 'External' ? target : resolveOpcTargetUri(sourcePartUri, target);
      out.push({
        rId,
        typeUri,
        target,
        resolvedTarget,
        ...(targetMode !== undefined ? { targetMode } : {}),
      });
    }
    return out;
  }

  public getRelationshipById(
    sourcePartUri: string,
    rId: string,
  ): OpcResolvedRelationship | undefined {
    return this.listRelationships(sourcePartUri).find((r) => r.rId === rId);
  }

  public findRelationshipsByType(
    sourcePartUri: string,
    typeUri: string,
  ): OpcResolvedRelationship[] {
    return this.listRelationships(sourcePartUri).filter((r) => r.typeUri === typeUri);
  }

  public addRelationship(
    sourcePartUri: string,
    typeUri: string,
    targetPartOrExternalUri: string,
    options?: { targetMode?: 'External'; isRawRelativeTarget?: boolean; preferredId?: string },
  ): string {
    const relsUri = relsPartUriFor(sourcePartUri);
    let doc: Document;
    if (this.pkg.hasPart(relsUri)) {
      doc = this.pkg.getMutableXmlDom(relsUri);
    } else {
      doc = this.pkg.setXmlPart(
        relsUri,
        `${XML_DECLARATION}\n<Relationships xmlns="${NS_PKG_REL}"/>`,
      );
    }

    const usedNums = new Set<number>();
    const usedIds = new Set<string>();
    for (const rel of findDirectChildren(doc.documentElement, 'Relationship')) {
      const id = getAttr(rel, 'Id') ?? '';
      usedIds.add(id);
      const m = /^rId(\d+)$/.exec(id);
      if (m) {
        usedNums.add(Number.parseInt(m[1]!, 10));
      }
    }

    let rId: string;
    if (options?.preferredId && !usedIds.has(options.preferredId)) {
      rId = options.preferredId;
    } else {
      let nextNum = 1;
      while (usedNums.has(nextNum) || usedIds.has(`rId${nextNum}`)) {
        nextNum += 1;
      }
      rId = `rId${nextNum}`;
    }

    const targetAttr =
      options?.targetMode === 'External' || options?.isRawRelativeTarget
        ? targetPartOrExternalUri
        : makeRelativeOpcTarget(sourcePartUri, targetPartOrExternalUri);

    const relEl = doc.createElementNS(NS_PKG_REL, 'Relationship');
    relEl.setAttribute('Id', rId);
    relEl.setAttribute('Type', typeUri);
    relEl.setAttribute('Target', targetAttr);
    if (options?.targetMode) {
      relEl.setAttribute('TargetMode', options.targetMode);
    }
    docRoot(doc).appendChild(relEl);
    return rId;
  }

  public ensureRelationship(
    sourcePartUri: string,
    typeUri: string,
    targetPartUri: string,
  ): string {
    const normTarget = normalizePartUri(targetPartUri);
    const existing = this.listRelationships(sourcePartUri).find(
      (r) => r.typeUri === typeUri && r.targetMode !== 'External' && r.resolvedTarget === normTarget,
    );
    if (existing) {
      return existing.rId;
    }
    return this.addRelationship(sourcePartUri, typeUri, normTarget);
  }

  public removeRelationship(sourcePartUri: string, rId: string): void {
    const relsUri = relsPartUriFor(sourcePartUri);
    if (!this.pkg.hasPart(relsUri)) return;
    const doc = this.pkg.readXmlDom(relsUri);
    const matches = findDirectChildren(doc.documentElement, 'Relationship').filter(
      (r) => getAttr(r, 'Id') === rId,
    );
    if (matches.length === 0) return;
    this.pkg.markDirty(relsUri);
    for (const m of matches) {
      docRoot(doc).removeChild(m);
    }
  }
}
