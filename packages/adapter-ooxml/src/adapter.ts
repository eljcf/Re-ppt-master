import type {
  ElementInitState,
  HostMutationPort,
  PresentationInitState,
  ScriptMutation,
  SlideInitState,
} from '@re-ppt-master/script-api';
import type {
  SlideTreeElementNode,
  SlideTreePageNode,
  SlideTreePresentationNode,
} from '@re-ppt-master/slidetree';
import { boundsPtToEmu, type OoxmlBoundsEmu, ptToEmu } from './units.js';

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
}

export interface OoxmlDocumentAdapterPort {
  loadSnapshot(filePath: string): Promise<OoxmlPackageSnapshot>;
  createReplica(snapshot: OoxmlPackageSnapshot): OoxmlWorkspaceReplica;
  saveAndVerifyReadback(
    filePath: string,
    replica: OoxmlWorkspaceReplica,
  ): Promise<OoxmlIntegrityReport>;
}

function deepClonePresentation(state: PresentationInitState): PresentationInitState {
  return {
    id: state.id,
    widthPt: state.widthPt,
    heightPt: state.heightPt,
    slides: state.slides.map((slide) => ({
      id: slide.id,
      ...(slide.backgroundHex !== undefined ? { backgroundHex: slide.backgroundHex } : {}),
      ...(slide.hasNotes !== undefined ? { hasNotes: slide.hasNotes } : {}),
      ...(slide.isHidden !== undefined ? { isHidden: slide.isHidden } : {}),
      elements: slide.elements.map((el) => {
        if (el.kind === 'TABLE') {
          return {
            ...el,
            cells: el.cells.map((row) => [...row]),
          };
        }
        return { ...el };
      }),
    })),
  };
}

function toSlideTreeElement(el: ElementInitState): SlideTreeElementNode {
  switch (el.kind) {
    case 'SHAPE':
      return {
        kind: 'SHAPE',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.placeholderRole !== undefined ? { role: el.placeholderRole } : {}),
        ...(el.text.length > 0 ? { text: el.text } : {}),
        ...(el.isList ? { isList: true } : {}),
        ...(el.fillHex !== undefined ? { fillHex: el.fillHex } : {}),
      };
    case 'IMAGE':
      return {
        kind: 'IMAGE',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.altTitle !== undefined && el.altTitle.length > 0 ? { alt: el.altTitle } : {}),
      };
    case 'LINE':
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
        ...(el.strokeHex !== undefined ? { strokeHex: el.strokeHex } : {}),
      };
    case 'TABLE': {
      const flat = el.cells
        .flat()
        .map((c) => c.trim())
        .filter((c) => c.length > 0);
      return {
        kind: 'TABLE',
        id: el.id,
        rows: el.rows,
        columns: el.columns,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        ...(el.hasMergedCells ? { hasMergedCells: true } : {}),
        ...(flat.length > 0 ? { textSummary: flat.join(' | ') } : {}),
      };
    }
    case 'GROUP':
      return {
        kind: 'GROUP',
        id: el.id,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
        children: el.children.map(toSlideTreeElement),
      };
    case 'UNSUPPORTED':
      return {
        kind: 'UNSUPPORTED',
        id: el.id,
        nativeType: el.nativeType,
        bounds: { x: el.left, y: el.top, w: el.width, h: el.height },
      };
  }
}

export function projectToSlideTree(state: PresentationInitState): SlideTreePresentationNode {
  const pages: SlideTreePageNode[] = state.slides.map((slide, index) => ({
    pageIndex: index,
    id: slide.id,
    ...(slide.backgroundHex !== undefined ? { backgroundHex: slide.backgroundHex } : {}),
    ...(slide.hasNotes ? { hasNotes: true } : {}),
    ...(slide.isHidden ? { isHidden: true } : {}),
    elements: slide.elements.map(toSlideTreeElement),
  }));

  return {
    slideCount: pages.length,
    widthPt: state.widthPt,
    heightPt: state.heightPt,
    pages,
  };
}

/**
 * Isolated OOXML replica implementing `HostMutationPort`.
 * Translates Layer 2 `pt` mutations into ordered OOXML EMU mutation records while keeping
 * untouched slides, relationships, notes, and `UNSUPPORTED(...)` parts intact.
 */
export class OoxmlWorkspaceReplica implements HostMutationPort {
  private readonly state: PresentationInitState;
  private readonly relationshipsByPart: Record<string, OoxmlRelationshipEntry[]>;
  private readonly preservedOpaqueParts: string[];
  private readonly records: OoxmlMutationRecord[] = [];
  private nextIdCounter = 1;

  constructor(snapshot: OoxmlPackageSnapshot) {
    this.state = deepClonePresentation(snapshot.presentation);
    this.relationshipsByPart = JSON.parse(
      JSON.stringify(snapshot.relationshipsByPart),
    ) as Record<string, OoxmlRelationshipEntry[]>;
    this.preservedOpaqueParts = [...snapshot.preservedOpaqueParts];
  }

  public getInitialState(): PresentationInitState {
    return deepClonePresentation(this.state);
  }

  public allocateId(prefix: 's' | 'e' | 'f'): string {
    const id = `${prefix}_${String(this.nextIdCounter).padStart(4, '0')}`;
    this.nextIdCounter += 1;
    return id;
  }

  public commitMutation(mutation: ScriptMutation): void {
    const sequence = this.records.length + 1;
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
          elements: source.elements.map((el) =>
            el.kind === 'TABLE'
              ? { ...el, cells: el.cells.map((r) => [...r]) }
              : { ...el },
          ),
        };
        this.state.slides.splice(mutation.index, 0, clonedSlide);
        this.relationshipsByPart[targetPartUri] = [
          ...(this.relationshipsByPart[`ppt/slides/${mutation.sourceSlideId}.xml`] ?? []),
        ];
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
      case 'set_slide_background': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        slide.backgroundHex = mutation.colorHex;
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
        const el = slide.elements.find((item) => item.id === mutation.elementId);
        if (!el || el.kind === 'LINE') {
          throw new Error(`Cannot update rectangular bounds on [${mutation.elementId}]`);
        }
        el.left = mutation.bounds.left;
        el.top = mutation.bounds.top;
        el.width = mutation.bounds.width;
        el.height = mutation.bounds.height;
        break;
      }
      case 'remove_element': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const idx = slide.elements.findIndex((item) => item.id === mutation.elementId);
        if (idx < 0) {
          throw new Error(`Element [${mutation.elementId}] missing in slide [${slide.id}]`);
        }
        slide.elements.splice(idx, 1);
        break;
      }
      case 'set_text': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = slide.elements.find((item) => item.id === mutation.elementId);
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
      case 'set_text_style':
      case 'set_line_style':
      case 'set_content_alignment': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        break;
      }
      case 'apply_list_preset': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = slide.elements.find((item) => item.id === mutation.elementId);
        if (el?.kind === 'SHAPE') {
          el.isList = true;
        }
        break;
      }
      case 'set_shape_fill': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = slide.elements.find((item) => item.id === mutation.elementId);
        if (el?.kind === 'SHAPE') {
          el.fillHex = mutation.colorHex ?? undefined;
        }
        break;
      }
      case 'replace_image': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = slide.elements.find((item) => item.id === mutation.elementId);
        if (el?.kind === 'IMAGE') {
          el.sourceUri = mutation.sourceUri;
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
      case 'set_image_alt_title': {
        const slide = findSlide(mutation.slideId);
        targetPartUri = `ppt/slides/${slide.id}.xml`;
        const el = slide.elements.find((item) => item.id === mutation.elementId);
        if (el?.kind === 'IMAGE') {
          el.altTitle = mutation.altTitle;
        }
        break;
      }
      case 'replace_all_text': {
        for (const slide of this.state.slides) {
          for (const el of slide.elements) {
            if (el.kind === 'SHAPE') {
              el.text = el.text.split(mutation.findText).join(mutation.replaceText);
            } else if (el.kind === 'TABLE') {
              el.cells = el.cells.map((row) =>
                row.map((cell) => cell.split(mutation.findText).join(mutation.replaceText)),
              );
            }
          }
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

  public verifyIntegrity(): OoxmlIntegrityReport {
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
    return {
      presentation: deepClonePresentation(this.state),
      relationshipsByPart: JSON.parse(
        JSON.stringify(this.relationshipsByPart),
      ) as Record<string, OoxmlRelationshipEntry[]>,
      preservedOpaqueParts: [...this.preservedOpaqueParts],
    };
  }
}
