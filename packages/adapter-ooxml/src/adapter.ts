import { randomBytes } from 'node:crypto';
import { mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { dirname } from 'node:path';
import type {
  ElementInitState,
  HostMutationPort,
  PresentationInitState,
  ScriptMutation,
  SlideInitState,
} from '@re-ppt-master/script-api';
import type {
  SlideTreeConnectorBinding,
  SlideTreeElementNode,
  SlideTreePageNode,
  SlideTreePresentationNode,
  SlideTreeShapeNode,
  SlideTreeTableNode,
} from '@re-ppt-master/slidetree';

type SlideTreeComputedStyle = NonNullable<SlideTreeShapeNode['style']>;
type SlideTreeRunStyleSummary = NonNullable<SlideTreeComputedStyle['runs']>[number];
type SlideTreeTableCellSnapshot = NonNullable<SlideTreeTableNode['cells']>[number];
import { createBlankPptxBytes } from './blank-pptx.js';
import { OoxmlDomMutator, type OoxmlResourceResolver } from './dom-mutator.js';
import { type OoxmlBytesIntegrityReport, verifyPptxBytesIntegrity } from './integrity.js';
import { OpcPackage } from './opc-package.js';
import {
  type GraftCompiledShapesOptions,
  type GraftCompiledSlidesOptions,
  graftCompiledShapesIntoSlideWithMutator,
  graftCompiledSlidesWithMutator,
} from './pptx-graft.js';
import {
  customGeometryNameMap,
  parseOpcPackageToSnapshot,
  parsePptxToSnapshot,
} from './snapshot-parser.js';
import { boundsPtToEmu, type OoxmlBoundsEmu, ptToEmu } from './units.js';

export type { OoxmlResourceResolver };

export interface OoxmlReplicaOptions {
  resourceResolver?: OoxmlResourceResolver;
}

export interface OoxmlRelationshipEntry {
  rId: string;
  typeUri: string;
  target: string;
}

export interface OoxmlIntegrityReport {
  valid: boolean;
  slideCount: number;
  danglingRelationshipIds: string[];
  preservedOpaquePartCount: number;
  malformedXmlParts?: string[];
  missingContentTypeParts?: string[];
  duplicateShapeIds?: string[];
  slideTree?: SlideTreePresentationNode;
}

export interface OoxmlMutationRecord {
  sequence: number;
  targetPartUri: string;
  sourceMutation: ScriptMutation;
  boundsEmu?: OoxmlBoundsEmu;
}

export interface OoxmlPackageSnapshot {
  presentation: PresentationInitState;
  relationshipsByPart: Record<string, OoxmlRelationshipEntry[]>;
  /** Untouched XML / media / SmartArt / chart / master parts preserved byte-for-byte */
  preservedOpaqueParts: string[];
  /** Optional backing `.pptx` bytes enabling lossless OPC ZIP + W3C DOM write-through */
  rawPptxBytes?: Uint8Array;
}

export interface OoxmlDocumentAdapterPort {
  loadSnapshot(filePath: string): Promise<OoxmlPackageSnapshot>;
  createReplica(snapshot: OoxmlPackageSnapshot): OoxmlWorkspaceReplica;
  saveAndVerifyReadback(
    filePath: string,
    replica: OoxmlWorkspaceReplica,
  ): Promise<OoxmlIntegrityReport>;
}

function deepCloneElement(el: ElementInitState): ElementInitState {
  switch (el.kind) {
    case 'SHAPE': {
      const cloned: ElementInitState = {
        ...el,
        ...(el.runs ? { runs: el.runs.map((r) => ({ ...r })) } : {}),
      };
      const customGeom = customGeometryNameMap.get(el);
      if (customGeom) {
        customGeometryNameMap.set(cloned, customGeom);
      }
      return cloned;
    }
    case 'IMAGE':
      return {
        ...el,
        ...(el.cropRect ? { cropRect: { ...el.cropRect } } : {}),
      };
    case 'LINE':
      return {
        ...el,
        ...(el.startConnection ? { startConnection: { ...el.startConnection } } : {}),
        ...(el.endConnection ? { endConnection: { ...el.endConnection } } : {}),
      };
    case 'TABLE':
      return {
        ...el,
        cells: el.cells.map((row) => [...row]),
        ...(el.cellMeta
          ? {
              cellMeta: el.cellMeta.map((row) =>
                row.map((m) => ({
                  ...m,
                  ...(m.mergedInto
                    ? { mergedInto: [...m.mergedInto] as [number, number] }
                    : {}),
                })),
              ),
            }
          : {}),
        ...(el.columnWidthsPt ? { columnWidthsPt: [...el.columnWidthsPt] } : {}),
        ...(el.rowHeightsPt ? { rowHeightsPt: [...el.rowHeightsPt] } : {}),
      };
    case 'GROUP':
      return {
        ...el,
        children: el.children.map(deepCloneElement),
      };
    case 'UNSUPPORTED':
      return { ...el };
  }
}

function deepClonePresentation(state: PresentationInitState): PresentationInitState {
  return {
    id: state.id,
    widthPt: state.widthPt,
    heightPt: state.heightPt,
    ...(state.theme
      ? {
          theme: {
            ...state.theme,
            colors: { ...state.theme.colors },
            ...(state.theme.layouts ? { layouts: [...state.theme.layouts] } : {}),
          },
        }
      : {}),
    slides: state.slides.map((slide) => ({
      id: slide.id,
      ...(slide.layoutName !== undefined ? { layoutName: slide.layoutName } : {}),
      ...(slide.backgroundHex !== undefined ? { backgroundHex: slide.backgroundHex } : {}),
      ...(slide.backgroundToken !== undefined ? { backgroundToken: slide.backgroundToken } : {}),
      ...(slide.hasNotes !== undefined ? { hasNotes: slide.hasNotes } : {}),
      ...(slide.notesText !== undefined ? { notesText: slide.notesText } : {}),
      ...(slide.isHidden !== undefined ? { isHidden: slide.isHidden } : {}),
      elements: slide.elements.map(deepCloneElement),
    })),
  };
}

function buildShapeComputedStyle(
  el: Extract<ElementInitState, { kind: 'SHAPE' }>,
): SlideTreeComputedStyle | undefined {
  const runs: SlideTreeRunStyleSummary[] | undefined =
    el.runs && el.runs.length > 0
      ? el.runs.map((r) => ({
          start: r.start,
          end: r.end,
          ...(r.fontSizePt !== undefined ? { fontSizePt: r.fontSizePt } : {}),
          ...(r.bold !== undefined ? { bold: r.bold } : {}),
          ...(r.italic !== undefined ? { italic: r.italic } : {}),
          ...(r.foregroundHex !== undefined ? { colorHex: r.foregroundHex } : {}),
          ...(r.fontFamily !== undefined ? { fontFamily: r.fontFamily } : {}),
        }))
      : undefined;

  const style: SlideTreeComputedStyle = {
    ...(el.fillHex !== undefined ? { fillHex: el.fillHex } : {}),
    ...(el.strokeHex !== undefined ? { strokeHex: el.strokeHex } : {}),
    ...(el.strokeWeightPt !== undefined ? { strokeWeightPt: el.strokeWeightPt } : {}),
    ...(el.fontFamily !== undefined ? { fontFamily: el.fontFamily } : {}),
    ...(el.fontSizePt !== undefined ? { fontSizePt: el.fontSizePt } : {}),
    ...(el.bold !== undefined ? { bold: el.bold } : {}),
    ...(el.italic !== undefined ? { italic: el.italic } : {}),
    ...(el.lineSpacing !== undefined ? { lineSpacing: el.lineSpacing } : {}),
    ...(el.textColorHex !== undefined ? { colorHex: el.textColorHex } : {}),
    ...(el.paragraphAlignment !== undefined ? { align: el.paragraphAlignment } : {}),
    ...(el.contentAlignment !== undefined ? { valign: el.contentAlignment } : {}),
    ...(runs !== undefined ? { runs } : {}),
  };

  return Object.keys(style).length > 0 ? style : undefined;
}

function toSlideTreeElement(el: ElementInitState): SlideTreeElementNode {
  switch (el.kind) {
    case 'SHAPE': {
      const geometryType =
        customGeometryNameMap.get(el) ??
        (el.shapeType !== 'RECTANGLE' && el.shapeType !== 'TEXT_BOX' ? el.shapeType : undefined);
      const style = buildShapeComputedStyle(el);
      return {
        kind: 'SHAPE',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.placeholderRole !== undefined ? { role: el.placeholderRole } : {}),
        ...(geometryType !== undefined ? { geometryType } : {}),
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(el.text.length > 0 ? { text: el.text } : {}),
        ...(el.isList ? { isList: true } : {}),
        ...(el.hasLink ? { hasLink: true } : {}),
        ...(el.hasFormula ? { hasFormula: true } : {}),
        ...(el.fillHex !== undefined ? { fillHex: el.fillHex } : {}),
        ...(el.fontSizePt !== undefined ? { fontSizePt: el.fontSizePt } : {}),
        ...(style !== undefined ? { style } : {}),
      };
    }
    case 'IMAGE': {
      const hasStroke = el.strokeHex !== undefined || el.strokeWeightPt !== undefined;
      return {
        kind: 'IMAGE',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(el.isCropped ? { isCropped: true } : {}),
        ...(el.altTitle !== undefined && el.altTitle.length > 0 ? { alt: el.altTitle } : {}),
        ...(el.hasLink ? { hasLink: true } : {}),
        ...(hasStroke
          ? {
              style: {
                ...(el.strokeHex !== undefined ? { strokeHex: el.strokeHex } : {}),
                ...(el.strokeWeightPt !== undefined
                  ? { strokeWeightPt: el.strokeWeightPt }
                  : {}),
              },
            }
          : {}),
      };
    }
    case 'LINE': {
      let connector: SlideTreeConnectorBinding | undefined;
      if (el.startConnection || el.endConnection) {
        connector = {
          ...(el.startConnection
            ? {
                fromElementId: el.startConnection.elementId,
                fromSite: el.startConnection.siteIndex,
              }
            : { fromElementId: '?', fromSite: 0 }),
          ...(el.endConnection
            ? {
                toElementId: el.endConnection.elementId,
                toSite: el.endConnection.siteIndex,
              }
            : { toElementId: '?', toSite: 0 }),
        };
      }
      const hasStartArrow = el.startArrow !== undefined && el.startArrow !== 'NONE';
      const hasEndArrow = el.endArrow !== undefined && el.endArrow !== 'NONE';
      const arrow =
        hasStartArrow && hasEndArrow
          ? 'both'
          : hasStartArrow
            ? 'start'
            : hasEndArrow
              ? 'end'
              : undefined;

      return {
        kind: 'LINE',
        id: el.id,
        category: el.lineCategory,
        bounds: {
          x: Math.min(el.startX, el.endX),
          y: Math.min(el.startY, el.endY),
          w: Math.abs(el.endX - el.startX),
          h: Math.abs(el.endY - el.startY),
        },
        ...(connector !== undefined ? { connector } : {}),
        ...(arrow !== undefined ? { arrow } : {}),
        ...(el.strokeHex !== undefined ? { strokeHex: el.strokeHex } : {}),
        ...(el.weightPt !== undefined ? { weightPt: el.weightPt } : {}),
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
      };
    }
    case 'TABLE': {
      const firstNonEmptyRow = el.cells.find((row) => row.some((c) => c.trim().length > 0));
      const preview = firstNonEmptyRow
        ? firstNonEmptyRow
            .map((c) => c.trim())
            .filter((c) => c.length > 0)
            .join('|')
        : '';
      const fullMatrix = el.cells
        .map((row, r) =>
          row
            .filter((_, c) => el.cellMeta?.[r]?.[c]?.mergedInto === undefined)
            .map((c) => c.trim().replace(/\n/g, ' '))
            .join('|'),
        )
        .filter((line) => line.replace(/\|/g, '').length > 0)
        .join('\n');

      const cellSnapshots: SlideTreeTableCellSnapshot[] = [];
      for (let r = 0; r < el.rows; r += 1) {
        for (let c = 0; c < el.columns; c += 1) {
          const meta = el.cellMeta?.[r]?.[c];
          cellSnapshots.push({
            r,
            c,
            ...(meta?.rowSpan !== undefined && meta.rowSpan > 1
              ? { rowSpan: meta.rowSpan }
              : {}),
            ...(meta?.colSpan !== undefined && meta.colSpan > 1
              ? { colSpan: meta.colSpan }
              : {}),
            ...(meta?.mergedInto !== undefined ? { mergedInto: meta.mergedInto } : {}),
            ...(meta?.fillHex !== undefined ? { fillHex: meta.fillHex } : {}),
            ...(meta?.textColorHex !== undefined ? { colorHex: meta.textColorHex } : {}),
            ...(meta?.bold !== undefined ? { bold: meta.bold } : {}),
            text: el.cells[r]?.[c] ?? '',
          });
        }
      }

      return {
        kind: 'TABLE',
        id: el.id,
        rows: el.rows,
        columns: el.columns,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        ...(el.hasMergedCells ? { hasMergedCells: true } : {}),
        ...(preview.length > 0 ? { textSummary: preview } : {}),
        ...(fullMatrix.length > 0 ? { fullTextMatrix: fullMatrix } : {}),
        ...(el.columnWidthsPt !== undefined ? { colWidthsPt: [...el.columnWidthsPt] } : {}),
        ...(el.rowHeightsPt !== undefined ? { rowHeightsPt: [...el.rowHeightsPt] } : {}),
        ...(cellSnapshots.length > 0 ? { cells: cellSnapshots } : {}),
      };
    }
    case 'GROUP':
      return {
        kind: 'GROUP',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.rotationDeg !== undefined && el.rotationDeg !== 0
          ? { rotationDeg: el.rotationDeg }
          : {}),
        children: el.children.map(toSlideTreeElement),
      };
    case 'UNSUPPORTED':
      return {
        kind: 'UNSUPPORTED',
        id: el.id,
        nativeType: el.nativeType,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.title !== undefined && el.title.length > 0 ? { title: el.title } : {}),
      };
  }
}

export function projectToSlideTree(state: PresentationInitState): SlideTreePresentationNode {
  const pages: SlideTreePageNode[] = state.slides.map((slide, index) => {
    const effectiveBg = slide.backgroundToken ?? slide.backgroundHex;
    return {
      pageIndex: index,
      id: slide.id,
      ...(slide.layoutName !== undefined ? { layoutName: slide.layoutName } : {}),
      ...(effectiveBg !== undefined ? { backgroundHex: effectiveBg } : {}),
      ...(slide.hasNotes ? { hasNotes: true } : {}),
      ...(slide.notesText !== undefined ? { notesText: slide.notesText } : {}),
      ...(slide.isHidden ? { isHidden: true } : {}),
      elements: slide.elements.map(toSlideTreeElement),
    };
  });

  return {
    slideCount: pages.length,
    widthPt: state.widthPt,
    heightPt: state.heightPt,
    ...(state.theme !== undefined
      ? {
          theme: {
            ...state.theme,
            colors: { ...state.theme.colors },
            ...(state.theme.layouts ? { layouts: [...state.theme.layouts] } : {}),
          },
        }
      : {}),
    pages,
  };
}

function findElementRecursive(
  elements: ElementInitState[],
  targetId: string,
): { list: ElementInitState[]; index: number; element: ElementInitState } | null {
  for (let i = 0; i < elements.length; i += 1) {
    const el = elements[i]!;
    if (el.id === targetId) {
      return { list: elements, index: i, element: el };
    }
    if (el.kind === 'GROUP') {
      const hit = findElementRecursive(el.children, targetId);
      if (hit) return hit;
    }
  }
  return null;
}

function replaceStringInState(
  input: string,
  findText: string,
  replaceText: string,
  matchCase: boolean,
): string {
  if (!findText) return input;
  if (matchCase) {
    return input.split(findText).join(replaceText);
  }
  const escaped = findText.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return input.replace(new RegExp(escaped, 'gi'), () => replaceText);
}

/**
 * Isolated OOXML replica implementing `HostMutationPort`.
 * Supports BOTH real lossless `.pptx` OPC ZIP + W3C DOM backing (`fromPptxBytes` or
 * `parsePptxToSnapshot`) AND synthetic in-memory `OoxmlPackageSnapshot` backing.
 */
export class OoxmlWorkspaceReplica implements HostMutationPort {
  private readonly state: PresentationInitState;
  private relationshipsByPart: Record<string, OoxmlRelationshipEntry[]>;
  private preservedOpaqueParts: string[];
  private readonly records: OoxmlMutationRecord[] = [];
  private domMutator?: OoxmlDomMutator;
  private resourceResolver?: OoxmlResourceResolver;
  private nextIdCounter = 1;
  private nextSlideNumericReservation = 255;

  constructor(
    snapshot: OoxmlPackageSnapshot,
    preinitializedBacking?: { pkg: OpcPackage; slideIdToPartUri: Map<string, string> },
    options?: OoxmlReplicaOptions,
  ) {
    this.state = deepClonePresentation(snapshot.presentation);
    this.relationshipsByPart = JSON.parse(
      JSON.stringify(snapshot.relationshipsByPart),
    ) as Record<string, OoxmlRelationshipEntry[]>;
    this.preservedOpaqueParts = [...snapshot.preservedOpaqueParts];
    this.resourceResolver = options?.resourceResolver;

    if (preinitializedBacking) {
      const clonedPkg = preinitializedBacking.pkg.clone();
      this.domMutator = new OoxmlDomMutator(
        clonedPkg,
        this.state,
        preinitializedBacking.slideIdToPartUri,
        this.resourceResolver,
      );
      this.nextSlideNumericReservation = clonedPkg.peekNextSlideNumericId() - 1;
    } else if (snapshot.rawPptxBytes) {
      const pkg = OpcPackage.fromPptxBytes(snapshot.rawPptxBytes);
      const parsed = parseOpcPackageToSnapshot(pkg, snapshot.rawPptxBytes, snapshot.presentation.id);
      this.state = deepClonePresentation(parsed.snapshot.presentation);
      this.domMutator = new OoxmlDomMutator(
        pkg,
        this.state,
        parsed.slideIdToPartUri,
        this.resourceResolver,
      );
      this.nextSlideNumericReservation = pkg.peekNextSlideNumericId() - 1;
    }
  }

  /**
   * Creates an isolated lossless OOXML replica directly from `.pptx` bytes.
   */
  public static fromPptxBytes(
    bytes: Uint8Array,
    deckId = 'presentation',
    options?: OoxmlReplicaOptions,
  ): OoxmlWorkspaceReplica {
    const pkg = OpcPackage.fromPptxBytes(bytes);
    const parsed = parseOpcPackageToSnapshot(pkg, bytes, deckId);
    return new OoxmlWorkspaceReplica(
      parsed.snapshot,
      {
        pkg,
        slideIdToPartUri: parsed.slideIdToPartUri,
      },
      options,
    );
  }

  public setResourceResolver(fn: OoxmlResourceResolver | undefined): this {
    this.resourceResolver = fn;
    this.domMutator?.setResourceResolver(fn);
    return this;
  }

  public getResourceResolver(): OoxmlResourceResolver | undefined {
    return this.resourceResolver;
  }

  private ensureDomMutatorBacking(): OoxmlDomMutator {
    if (this.domMutator) {
      return this.domMutator;
    }
    const blankBytes = createBlankPptxBytes({
      widthPt: this.state.widthPt,
      heightPt: this.state.heightPt,
    });
    const pkg = OpcPackage.fromPptxBytes(blankBytes);
    const parsed = parseOpcPackageToSnapshot(pkg, blankBytes, this.state.id);
    const mutator = new OoxmlDomMutator(
      pkg,
      this.state,
      parsed.slideIdToPartUri,
      this.resourceResolver,
    );
    this.state.slides.splice(0, this.state.slides.length, ...parsed.snapshot.presentation.slides);
    for (const rec of this.records) {
      mutator.applyMutation(rec.sourceMutation);
    }
    this.domMutator = mutator;
    this.nextSlideNumericReservation = Math.max(
      this.nextSlideNumericReservation,
      pkg.peekNextSlideNumericId() - 1,
    );
    return mutator;
  }

  /**
   * Track-B hybrid composition: grafts compiled slides (including transitive charts,
   * embedded `.xlsx` workbooks, media, notes, and `[Content_Types].xml` entries)
   * produced by `compiler-svg` (`svg_to_pptx`) into this replica's `OpcPackage`.
   */
  public graftCompiledSlides(
    compiledPptxBytes: Uint8Array,
    options?: GraftCompiledSlidesOptions,
  ): string[] {
    const mutator = this.ensureDomMutatorBacking();
    const res = graftCompiledSlidesWithMutator(mutator, compiledPptxBytes, options);
    this.relationshipsByPart = res.relationshipsByPart;
    this.preservedOpaqueParts = res.preservedOpaqueParts;
    this.nextSlideNumericReservation = Math.max(
      this.nextSlideNumericReservation,
      mutator.getPackage().peekNextSlideNumericId() - 1,
    );
    return res.graftedSlideIds;
  }

  /**
   * Track-B hybrid composition: extracts top-level drawable shapes/charts/tables/formulas/images/groups
   * from `sourceSlideIndex` (default `0`) of `compiledPptxBytes` and appends them into `targetSlideId`
   * with remapped `rId`s and fresh monotonic `<p:cNvPr id>`s.
   */
  public graftCompiledShapesIntoSlide(
    targetSlideId: string,
    compiledPptxBytes: Uint8Array,
    options?: GraftCompiledShapesOptions,
  ): string[] {
    const mutator = this.ensureDomMutatorBacking();
    const res = graftCompiledShapesIntoSlideWithMutator(
      mutator,
      targetSlideId,
      compiledPptxBytes,
      options,
    );
    this.relationshipsByPart = res.relationshipsByPart;
    this.preservedOpaqueParts = res.preservedOpaqueParts;
    return res.graftedElementIds;
  }

  public isBackedByOpcPackage(): boolean {
    return this.domMutator !== undefined;
  }

  public getOpcPackage(): OpcPackage | undefined {
    return this.domMutator?.getPackage();
  }

  public getInitialState(): PresentationInitState {
    return deepClonePresentation(this.state);
  }

  public allocateId(prefix: 's' | 'e' | 'f'): string {
    if (prefix === 's' && this.domMutator) {
      const pkgNext = this.domMutator.getPackage().peekNextSlideNumericId();
      this.nextSlideNumericReservation = Math.max(this.nextSlideNumericReservation + 1, pkgNext);
      return `p${this.nextSlideNumericReservation}`;
    }
    const id = `${prefix}_${String(this.nextIdCounter).padStart(4, '0')}`;
    this.nextIdCounter += 1;
    return id;
  }

  public commitMutation(mutation: ScriptMutation): void {
    const sequence = this.records.length + 1;

    if (this.domMutator) {
      const { targetPartUri, boundsEmu } = this.domMutator.applyMutation(mutation);
      this.records.push({
        sequence,
        targetPartUri,
        sourceMutation: mutation,
        ...(boundsEmu !== undefined ? { boundsEmu } : {}),
      });
      return;
    }

    // Synthetic in-memory snapshot mode (100% backward compatible with synthetic unit tests)
    let targetPartUri = 'ppt/presentation.xml';
    let boundsEmu: OoxmlBoundsEmu | undefined;

    const findSlide = (slideId: string): SlideInitState => {
      const slide = this.state.slides.find((s) => s.id === slideId);
      if (!slide) {
        throw new Error(`OOXML replica target slide [${slideId}] not found`);
      }
      return slide;
    };

    switch (mutation.type) {
      case 'insert_slide': {
        targetPartUri = `ppt/slides/${mutation.slideId}.xml`;
        this.state.slides.splice(mutation.index, 0, {
          id: mutation.slideId,
          backgroundHex: '#FFFFFF',
          elements: [],
        });
        this.relationshipsByPart[targetPartUri] = [];
        break;
      }
      case 'duplicate_slide': {
        const source = findSlide(mutation.sourceSlideId);
        targetPartUri = `ppt/slides/${mutation.newSlideId}.xml`;
        const clonedSlide: SlideInitState = {
          ...source,
          id: mutation.newSlideId,
          elements: source.elements.map(deepCloneElement),
        };
        this.state.slides.splice(mutation.index, 0, clonedSlide);
        this.relationshipsByPart[targetPartUri] = [
          ...(this.relationshipsByPart[`ppt/slides/${mutation.sourceSlideId}.xml`] ?? []),
        ];
        break;
      }
      case 'move_slide': {
        const idx = this.state.slides.findIndex((s) => s.id === mutation.slideId);
        if (idx < 0) {
          throw new Error(`OOXML replica cannot move missing slide [${mutation.slideId}]`);
        }
        const [moved] = this.state.slides.splice(idx, 1);
        if (moved) {
          this.state.slides.splice(mutation.targetIndex, 0, moved);
        }
        break;
      }
      case 'remove_slide': {
        targetPartUri = `ppt/slides/${mutation.slideId}.xml`;
        const idx = this.state.slides.findIndex((s) => s.id === mutation.slideId);
        if (idx < 0) {
          throw new Error(`OOXML replica cannot remove missing slide [${mutation.slideId}]`);
        }
        this.state.slides.splice(idx, 1);
        delete this.relationshipsByPart[targetPartUri];
        break;
      }
      case 'set_slide_skipped': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        slide.isHidden = mutation.skipped ? true : undefined;
        break;
      }
      case 'set_slide_notes': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/notesSlides/notes_${slide.id}.xml`;
        const hasNotes = mutation.notesText.trim().length > 0;
        slide.hasNotes = hasNotes ? true : undefined;
        slide.notesText = hasNotes ? mutation.notesText : undefined;
        break;
      }
      case 'set_slide_background': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        slide.backgroundHex = mutation.colorHex;
        slide.backgroundToken = mutation.colorHex;
        break;
      }
      case 'insert_shape': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = boundsPtToEmu(mutation.bounds);
        slide.elements.push({
          kind: 'SHAPE',
          id: mutation.elementId,
          shapeType: mutation.shapeType,
          left: mutation.bounds.left,
          top: mutation.bounds.top,
          width: mutation.bounds.width,
          height: mutation.bounds.height,
          text: mutation.initialText ?? '',
        });
        break;
      }
      case 'insert_image': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = boundsPtToEmu(mutation.bounds);
        const rels = (this.relationshipsByPart[targetPartUri] ??= []);
        rels.push({
          rId: `rId_${mutation.elementId}`,
          typeUri: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
          target: mutation.sourceUri,
        });
        slide.elements.push({
          kind: 'IMAGE',
          id: mutation.elementId,
          sourceUri: mutation.sourceUri,
          left: mutation.bounds.left,
          top: mutation.bounds.top,
          width: mutation.bounds.width,
          height: mutation.bounds.height,
        });
        break;
      }
      case 'insert_line': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = {
          x: ptToEmu(Math.min(mutation.startX, mutation.endX)),
          y: ptToEmu(Math.min(mutation.startY, mutation.endY)),
          cx: ptToEmu(Math.abs(mutation.endX - mutation.startX)),
          cy: ptToEmu(Math.abs(mutation.endY - mutation.startY)),
        };
        slide.elements.push({
          kind: 'LINE',
          id: mutation.elementId,
          lineCategory: mutation.lineCategory,
          startX: mutation.startX,
          startY: mutation.startY,
          endX: mutation.endX,
          endY: mutation.endY,
        });
        break;
      }
      case 'insert_table': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = boundsPtToEmu(mutation.bounds);
        slide.elements.push({
          kind: 'TABLE',
          id: mutation.elementId,
          rows: mutation.rows,
          columns: mutation.columns,
          left: mutation.bounds.left,
          top: mutation.bounds.top,
          width: mutation.bounds.width,
          height: mutation.bounds.height,
          cells: Array.from({ length: mutation.rows }, () =>
            Array.from({ length: mutation.columns }, () => ''),
          ),
        });
        break;
      }
      case 'insert_svg_fragment': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = boundsPtToEmu(mutation.bounds);
        slide.elements.push({
          kind: 'SHAPE',
          id: mutation.fragmentId,
          shapeType: 'RECTANGLE',
          left: mutation.bounds.left,
          top: mutation.bounds.top,
          width: mutation.bounds.width,
          height: mutation.bounds.height,
          text: '[SVG_DRAWINGML_FRAGMENT]',
        });
        break;
      }
      case 'update_bounds': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        boundsEmu = boundsPtToEmu(mutation.bounds);
        const hit = findElementRecursive(slide.elements, mutation.elementId);
        if (!hit || hit.element.kind === 'LINE') {
          throw new Error(`Cannot update rectangular bounds on [${mutation.elementId}]`);
        }
        hit.element.left = mutation.bounds.left;
        hit.element.top = mutation.bounds.top;
        hit.element.width = mutation.bounds.width;
        hit.element.height = mutation.bounds.height;
        break;
      }
      case 'update_element_meta': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const hit = findElementRecursive(slide.elements, mutation.elementId);
        if (hit) {
          if (mutation.rotationDeg !== undefined) hit.element.rotationDeg = mutation.rotationDeg;
          if (mutation.title !== undefined && 'title' in hit.element) {
            hit.element.title = mutation.title;
          }
          if (mutation.description !== undefined) hit.element.description = mutation.description;
        }
        break;
      }
      case 'reorder_element': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const hit = findElementRecursive(slide.elements, mutation.elementId);
        if (hit) {
          const [removed] = hit.list.splice(hit.index, 1);
          if (removed) {
            if (mutation.action === 'FRONT') hit.list.push(removed);
            else if (mutation.action === 'BACK') hit.list.unshift(removed);
            else if (mutation.action === 'FORWARD') {
              hit.list.splice(Math.min(hit.list.length, hit.index + 1), 0, removed);
            } else {
              hit.list.splice(Math.max(0, hit.index - 1), 0, removed);
            }
          }
        }
        break;
      }
      case 'duplicate_element': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const hit = findElementRecursive(slide.elements, mutation.sourceElementId);
        if (hit) {
          const cloned = deepCloneElement(hit.element);
          cloned.id = mutation.newElementId;
          hit.list.push(cloned);
        }
        break;
      }
      case 'remove_element': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const hit = findElementRecursive(slide.elements, mutation.elementId);
        if (!hit) {
          throw new Error(`Element [${mutation.elementId}] missing in slide [${slide.id}]`);
        }
        hit.list.splice(hit.index, 1);
        break;
      }
      case 'set_text': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'SHAPE') {
          el.text = mutation.text;
        } else if (el?.kind === 'TABLE' && mutation.cell) {
          const row = el.cells[mutation.cell.row];
          if (row) {
            row[mutation.cell.col] = mutation.text;
          }
        } else {
          throw new Error(`Element [${mutation.elementId}] does not support set_text`);
        }
        break;
      }
      case 'set_text_style': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE' && mutation.cell) {
          el.cellMeta ??= Array.from({ length: el.rows }, () =>
            Array.from({ length: el.columns }, () => ({})),
          );
          const rowMeta = el.cellMeta[mutation.cell.row];
          if (rowMeta && rowMeta[mutation.cell.col]) {
            if (mutation.style.foregroundHex !== undefined) {
              rowMeta[mutation.cell.col]!.textColorHex = mutation.style.foregroundHex;
            }
            if (mutation.style.bold !== undefined) {
              rowMeta[mutation.cell.col]!.bold = mutation.style.bold;
            }
            if (mutation.style.fontSizePt !== undefined) {
              rowMeta[mutation.cell.col]!.fontSizePt = mutation.style.fontSizePt;
            }
          }
        }
        break;
      }
      case 'set_paragraph_style':
      case 'set_shape_border':
      case 'set_content_alignment': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        break;
      }
      case 'update_line_endpoints': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'LINE') {
          el.startX = mutation.startX;
          el.startY = mutation.startY;
          el.endX = mutation.endX;
          el.endY = mutation.endY;
        }
        break;
      }
      case 'set_line_connection': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'LINE') {
          const binding = { elementId: mutation.targetElementId, siteIndex: mutation.siteIndex };
          if (mutation.endpoint === 'start') el.startConnection = binding;
          else el.endConnection = binding;
        }
        break;
      }
      case 'set_line_style': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'LINE') {
          if (mutation.strokeHex !== undefined) el.strokeHex = mutation.strokeHex;
          if (mutation.weightPt !== undefined) el.weightPt = mutation.weightPt;
          if (mutation.dashStyle !== undefined) el.dashStyle = mutation.dashStyle;
          if (mutation.startArrow !== undefined) el.startArrow = mutation.startArrow;
          if (mutation.endArrow !== undefined) el.endArrow = mutation.endArrow;
        }
        break;
      }
      case 'apply_list_preset': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'SHAPE') {
          el.isList = true;
        }
        break;
      }
      case 'remove_list': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'SHAPE') {
          el.isList = undefined;
        }
        break;
      }
      case 'set_shape_fill': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'SHAPE') {
          el.fillHex = mutation.colorHex ?? undefined;
        }
        break;
      }
      case 'replace_image': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'IMAGE') {
          el.sourceUri = mutation.sourceUri;
          el.isCropped = mutation.cropToFit ? true : undefined;
          const rels = (this.relationshipsByPart[targetPartUri] ??= []);
          const existing = rels.find((r) => r.rId === `rId_${el.id}`);
          if (existing) {
            existing.target = mutation.sourceUri;
          } else {
            rels.push({
              rId: `rId_${el.id}`,
              typeUri: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
              target: mutation.sourceUri,
            });
          }
        }
        break;
      }
      case 'table_insert_row': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE') {
          el.cells.splice(
            mutation.rowIndex,
            0,
            Array.from({ length: el.columns }, () => ''),
          );
          if (el.cellMeta) {
            el.cellMeta.splice(
              mutation.rowIndex,
              0,
              Array.from({ length: el.columns }, () => ({})),
            );
            for (let r = 0; r < el.cellMeta.length; r += 1) {
              for (let c = 0; c < el.columns; c += 1) {
                const head = el.cellMeta[r]?.[c]?.mergedInto;
                if (head && head[0] >= mutation.rowIndex) {
                  el.cellMeta[r]![c] = {
                    ...el.cellMeta[r]![c],
                    mergedInto: [head[0] + 1, head[1]],
                  };
                }
              }
            }
          }
          el.rows += 1;
        }
        break;
      }
      case 'table_remove_row': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE' && el.rows > 1) {
          el.cells.splice(mutation.rowIndex, 1);
          if (el.cellMeta) {
            el.cellMeta.splice(mutation.rowIndex, 1);
            for (let r = 0; r < el.cellMeta.length; r += 1) {
              for (let c = 0; c < el.columns; c += 1) {
                const head = el.cellMeta[r]?.[c]?.mergedInto;
                if (head && head[0] >= mutation.rowIndex) {
                  el.cellMeta[r]![c] = {
                    ...el.cellMeta[r]![c],
                    mergedInto: [head[0] - 1, head[1]],
                  };
                }
              }
            }
          }
          el.rows -= 1;
        }
        break;
      }
      case 'table_insert_column': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE') {
          for (const row of el.cells) {
            row.splice(mutation.colIndex, 0, '');
          }
          if (el.cellMeta) {
            for (const rowMeta of el.cellMeta) {
              rowMeta.splice(mutation.colIndex, 0, {});
            }
            for (let r = 0; r < el.rows; r += 1) {
              for (let c = 0; c < el.cellMeta[r]!.length; c += 1) {
                const head = el.cellMeta[r]?.[c]?.mergedInto;
                if (head && head[1] >= mutation.colIndex) {
                  el.cellMeta[r]![c] = {
                    ...el.cellMeta[r]![c],
                    mergedInto: [head[0], head[1] + 1],
                  };
                }
              }
            }
          }
          el.columns += 1;
        }
        break;
      }
      case 'table_remove_column': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE' && el.columns > 1) {
          for (const row of el.cells) {
            row.splice(mutation.colIndex, 1);
          }
          if (el.cellMeta) {
            for (const rowMeta of el.cellMeta) {
              rowMeta.splice(mutation.colIndex, 1);
            }
            for (let r = 0; r < el.rows; r += 1) {
              for (let c = 0; c < el.cellMeta[r]!.length; c += 1) {
                const head = el.cellMeta[r]?.[c]?.mergedInto;
                if (head && head[1] >= mutation.colIndex) {
                  el.cellMeta[r]![c] = {
                    ...el.cellMeta[r]![c],
                    mergedInto: [head[0], head[1] - 1],
                  };
                }
              }
            }
          }
          el.columns -= 1;
        }
        break;
      }
      case 'table_merge_cells': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE') {
          el.hasMergedCells = true;
          el.cellMeta ??= Array.from({ length: el.rows }, () =>
            Array.from({ length: el.columns }, () => ({})),
          );
          for (let r = mutation.startRow; r < mutation.startRow + mutation.rowSpan; r += 1) {
            for (let c = mutation.startCol; c < mutation.startCol + mutation.colSpan; c += 1) {
              const rowMeta = el.cellMeta[r];
              if (!rowMeta) continue;
              if (r === mutation.startRow && c === mutation.startCol) {
                rowMeta[c] = {
                  ...rowMeta[c],
                  ...(mutation.rowSpan > 1 ? { rowSpan: mutation.rowSpan } : {}),
                  ...(mutation.colSpan > 1 ? { colSpan: mutation.colSpan } : {}),
                  mergedInto: undefined,
                };
              } else {
                rowMeta[c] = {
                  rowSpan: 1,
                  colSpan: 1,
                  mergedInto: [mutation.startRow, mutation.startCol],
                };
                if (el.cells[r]) {
                  el.cells[r]![c] = '';
                }
              }
            }
          }
        }
        break;
      }
      case 'set_table_cell_fill': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'TABLE') {
          el.cellMeta ??= Array.from({ length: el.rows }, () =>
            Array.from({ length: el.columns }, () => ({})),
          );
          const rowMeta = el.cellMeta[mutation.row];
          if (rowMeta) {
            rowMeta[mutation.col] = {
              ...rowMeta[mutation.col],
              fillHex: mutation.colorHex,
            };
          }
        }
        break;
      }
      case 'set_image_alt_title': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = findElementRecursive(slide.elements, mutation.elementId)?.element;
        if (el?.kind === 'IMAGE') {
          el.altTitle = mutation.altTitle;
        }
        break;
      }
      case 'replace_all_text':
      case 'replace_slide_text': {
        const matchCase = mutation.matchCase ?? true;
        const targets =
          mutation.type === 'replace_slide_text'
            ? [findSlide(mutation.slideId)]
            : this.state.slides;
        const replaceInList = (items: ElementInitState[]): void => {
          for (const el of items) {
            if (el.kind === 'SHAPE') {
              el.text = replaceStringInState(
                el.text,
                mutation.findText,
                mutation.replaceText,
                matchCase,
              );
            } else if (el.kind === 'TABLE') {
              el.cells = el.cells.map((row) =>
                row.map((cell) =>
                  replaceStringInState(cell, mutation.findText, mutation.replaceText, matchCase),
                ),
              );
            } else if (el.kind === 'GROUP') {
              replaceInList(el.children);
            }
          }
        };
        for (const slide of targets) {
          replaceInList(slide.elements);
        }
        break;
      }
      case 'apply_deck_blueprint': {
        for (const planned of mutation.payload.slides) {
          const slotTexts = Object.entries(planned.slots);
          this.state.slides.push({
            id: planned.slideId,
            backgroundHex: '#FFFFFF',
            elements: slotTexts.map(([slotKey, slotVal], idx) => ({
              kind: 'SHAPE',
              id: `${planned.slideId}_${slotKey}`,
              shapeType: 'TEXT_BOX',
              left: 48,
              top: 36 + idx * 72,
              width: 864,
              height: 56,
              text: slotVal,
              ...(idx === 0 ? { placeholderRole: 'TITLE' as const } : {}),
            })),
          });
          this.relationshipsByPart[`ppt/slides/${planned.slideId}.xml`] = [];
        }
        break;
      }
    }

    this.records.push({
      sequence,
      targetPartUri,
      sourceMutation: mutation,
      ...(boundsEmu !== undefined ? { boundsEmu } : {}),
    });
  }

  public getOrderedMutations(): readonly OoxmlMutationRecord[] {
    return this.records;
  }

  public toSlideTree(): SlideTreePresentationNode {
    return projectToSlideTree(this.state);
  }

  /**
   * Serializes the mutated replica into valid `.pptx` bytes.
   * All untouched parts are preserved byte-for-byte via `OpcPackage`.
   */
  public toPptxBytes(): Uint8Array {
    if (this.domMutator) {
      return this.domMutator.getPackage().toPptxBytes();
    }
    // Materialize synthetic empty/in-memory snapshot onto a clean blank PPTX container
    const blankBytes = createBlankPptxBytes({
      widthPt: this.state.widthPt,
      heightPt: this.state.heightPt,
    });
    const tempReplica = OoxmlWorkspaceReplica.fromPptxBytes(
      blankBytes,
      this.state.id,
      this.resourceResolver ? { resourceResolver: this.resourceResolver } : undefined,
    );
    for (const rec of this.records) {
      tempReplica.commitMutation(rec.sourceMutation);
    }
    return tempReplica.toPptxBytes();
  }

  public verifyIntegrity(): OoxmlIntegrityReport {
    if (this.domMutator) {
      return verifyPptxBytesIntegrity(this.toPptxBytes());
    }

    const danglingRelationshipIds: string[] = [];
    for (const slide of this.state.slides) {
      const partUri = `ppt/slides/${slide.id}.xml`;
      const rels = this.relationshipsByPart[partUri] ?? [];
      for (const el of slide.elements) {
        if (el.kind === 'IMAGE') {
          const expectedRel = `rId_${el.id}`;
          const hasRel = rels.some((r) => r.rId === expectedRel && r.target.length > 0);
          if (!hasRel) {
            danglingRelationshipIds.push(`${partUri}#${expectedRel}`);
          }
        }
      }
    }

    return {
      valid: danglingRelationshipIds.length === 0,
      slideCount: this.state.slides.length,
      danglingRelationshipIds,
      preservedOpaquePartCount: this.preservedOpaqueParts.length,
    };
  }

  public exportPackageSnapshot(): OoxmlPackageSnapshot {
    if (this.domMutator) {
      const bytes = this.toPptxBytes();
      return parsePptxToSnapshot(bytes, this.state.id);
    }
    return {
      presentation: deepClonePresentation(this.state),
      relationshipsByPart: JSON.parse(
        JSON.stringify(this.relationshipsByPart),
      ) as Record<string, OoxmlRelationshipEntry[]>,
      preservedOpaqueParts: [...this.preservedOpaqueParts],
    };
  }
}

/**
 * Production Layer 3 native OOXML Document Adapter with POSIX atomic temp-file
 * write, full OPC readback verification, and automatic rollback cleanup on failure.
 */
export class OoxmlDocumentAdapter implements OoxmlDocumentAdapterPort {
  public async loadSnapshot(filePath: string): Promise<OoxmlPackageSnapshot> {
    const buf = await readFile(filePath);
    return parsePptxToSnapshot(new Uint8Array(buf), filePath);
  }

  public createReplica(
    snapshot: OoxmlPackageSnapshot,
    options?: OoxmlReplicaOptions,
  ): OoxmlWorkspaceReplica {
    return new OoxmlWorkspaceReplica(snapshot, undefined, options);
  }

  public async saveAndVerifyReadback(
    filePath: string,
    replica: OoxmlWorkspaceReplica,
  ): Promise<OoxmlBytesIntegrityReport> {
    const outBytes = replica.toPptxBytes();
    const expectedSlideCount = replica.toSlideTree().slideCount;
    const nonce = randomBytes(6).toString('hex');
    const tmpPath = `${filePath}.tmp.${process.pid}-${nonce}.pptx`;

    mkdirSync(dirname(filePath), { recursive: true });
    writeFileSync(tmpPath, outBytes);

    try {
      const readbackBytes = new Uint8Array(readFileSync(tmpPath));
      const report = verifyPptxBytesIntegrity(readbackBytes);
      if (!report.valid) {
        const reasons = [
          ...(report.malformedXmlParts.length > 0
            ? [`malformedXml=[${report.malformedXmlParts.join(', ')}]`]
            : []),
          ...(report.missingContentTypeParts.length > 0
            ? [`missingContentTypes=[${report.missingContentTypeParts.join(', ')}]`]
            : []),
          ...(report.danglingRelationshipIds.length > 0
            ? [`danglingRels=[${report.danglingRelationshipIds.join(', ')}]`]
            : []),
          ...(report.duplicateShapeIds.length > 0
            ? [`duplicateIds=[${report.duplicateShapeIds.join(', ')}]`]
            : []),
        ].join('; ');
        throw new Error(`OPC readback verification failed for "${filePath}": ${reasons}`);
      }
      if (report.slideCount !== expectedSlideCount) {
        throw new Error(
          `OPC readback slide count mismatch for "${filePath}": expected ${expectedSlideCount}, got ${report.slideCount}`,
        );
      }

      renameSync(tmpPath, filePath);
      return report;
    } catch (err) {
      rmSync(tmpPath, { force: true });
      throw err;
    }
  }
}
