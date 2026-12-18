import { DOMParser, type Document, type Element, type Node, XMLSerializer } from '@xmldom/xmldom';
import type {
  ArrowStyleName,
  ContentAlignmentName,
  DashStyleName,
  LineCategoryName,
  ParagraphAlignmentName,
  PlaceholderRole,
  ShapeTypeName,
  ThemeColorTypeName,
} from '@re-ppt-master/script-api';

export const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const NS_CX = 'http://schemas.microsoft.com/office/drawing/2014/chartex';
export const NS_DGM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
export const NS_M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
export const NS_A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
export const NS_MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

export const REL_TYPE_OFFICE_DOCUMENT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';
export const REL_TYPE_CORE_PROPS =
  'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties';
export const REL_TYPE_EXTENDED_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties';
export const REL_TYPE_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide';
export const REL_TYPE_SLIDE_LAYOUT =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
export const REL_TYPE_SLIDE_MASTER =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster';
export const REL_TYPE_NOTES_SLIDE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide';
export const REL_TYPE_NOTES_MASTER =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster';
export const REL_TYPE_THEME =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
export const REL_TYPE_PRES_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps';
export const REL_TYPE_VIEW_PROPS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps';
export const REL_TYPE_TABLE_STYLES =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles';
export const REL_TYPE_IMAGE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
export const REL_TYPE_HYPERLINK =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

export const CT_PRESENTATION_MAIN =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml';
export const CT_SLIDE =
  'application/vnd.openxmlformats-officedocument.presentationml.slide+xml';
export const CT_SLIDE_LAYOUT =
  'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml';
export const CT_SLIDE_MASTER =
  'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml';
export const CT_NOTES_SLIDE =
  'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml';
export const CT_NOTES_MASTER =
  'application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml';
export const CT_THEME = 'application/vnd.openxmlformats-officedocument.theme+xml';
export const CT_PRES_PROPS =
  'application/vnd.openxmlformats-officedocument.presentationml.presProps+xml';
export const CT_VIEW_PROPS =
  'application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml';
export const CT_TABLE_STYLES =
  'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml';
export const CT_CORE_PROPS =
  'application/vnd.openxmlformats-package.core-properties+xml';
export const CT_EXTENDED_PROPS =
  'application/vnd.openxmlformats-officedocument.extended-properties+xml';
export const CT_RELATIONSHIPS =
  'application/vnd.openxmlformats-package.relationships+xml';

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** ECMA-376 XSD strict child sequences to avoid PowerPoint repair dialogs */
export const PRESENTATION_CHILD_ORDER = [
  'sldMasterIdLst',
  'notesMasterIdLst',
  'handoutMasterIdLst',
  'sldIdLst',
  'sldSz',
  'notesSz',
  'smartTags',
  'embeddedFontLst',
  'custShowLst',
  'photoAlbum',
  'custDataLst',
  'kinsoku',
  'defaultTextStyle',
  'modifyVerifier',
  'extLst',
] as const;

export const CSLD_CHILD_ORDER = [
  'bg',
  'spTree',
  'custDataLst',
  'controls',
  'extLst',
] as const;

export const SPPR_CHILD_ORDER = [
  'xfrm',
  'custGeom',
  'prstGeom',
  'noFill',
  'solidFill',
  'gradFill',
  'blipFill',
  'pattFill',
  'grpFill',
  'ln',
  'effectLst',
  'effectDag',
  'scene3d',
  'sp3d',
  'extLst',
] as const;

export const LN_CHILD_ORDER = [
  'noFill',
  'solidFill',
  'gradFill',
  'pattFill',
  'prstDash',
  'custDash',
  'round',
  'bevel',
  'miter',
  'headEnd',
  'tailEnd',
  'extLst',
] as const;

export const PPR_CHILD_ORDER = [
  'lnSpc',
  'spcBef',
  'spcAft',
  'buClrTx',
  'buClr',
  'buSzTx',
  'buSzPct',
  'buSzPts',
  'buFontTx',
  'buFont',
  'buNone',
  'buAutoNum',
  'buChar',
  'buBlip',
  'tabLst',
  'defRPr',
  'extLst',
] as const;

export const RPR_CHILD_ORDER = [
  'ln',
  'noFill',
  'solidFill',
  'gradFill',
  'blipFill',
  'pattFill',
  'grpFill',
  'effectLst',
  'effectDag',
  'highlight',
  'uLnTx',
  'uLn',
  'uFillTx',
  'uFill',
  'latin',
  'ea',
  'cs',
  'sym',
  'hlinkClick',
  'hlinkMouseOver',
  'rtl',
  'extLst',
] as const;

export const CNVCXNSPPR_CHILD_ORDER = [
  'cxnSpLocks',
  'stCxn',
  'endCxn',
  'extLst',
] as const;

export const BLIPFILL_CHILD_ORDER = [
  'blip',
  'srcRect',
  'tile',
  'stretch',
] as const;

export const TC_CHILD_ORDER = [
  'txBody',
  'tcPr',
  'extLst',
] as const;

export const TCPR_CHILD_ORDER = [
  'lnL',
  'lnR',
  'lnT',
  'lnB',
  'lnTlToBr',
  'lnBlToTr',
  'cell3D',
  'noFill',
  'solidFill',
  'gradFill',
  'blipFill',
  'pattFill',
  'grpFill',
  'headers',
  'extLst',
] as const;

export const FILL_NODE_NAMES = new Set([
  'noFill',
  'solidFill',
  'gradFill',
  'blipFill',
  'pattFill',
  'grpFill',
]);

export const DRAWABLE_SPTREE_NAMES = new Set([
  'sp',
  'grpSp',
  'graphicFrame',
  'cxnSp',
  'pic',
  'contentPart',
  'AlternateContent',
]);

const utf8Decoder = new TextDecoder('utf-8');
const utf8Encoder = new TextEncoder();

export function decodeUtf8(bytes: Uint8Array): string {
  // Strip UTF-8 BOM if present
  const text = utf8Decoder.decode(bytes);
  return text.charCodeAt(0) === 0xfeff ? text.slice(1) : text;
}

export function encodeUtf8(text: string): Uint8Array {
  return utf8Encoder.encode(text);
}

export interface XmlParseResult {
  doc: Document | null;
  errors: string[];
}

export function tryParseXmlDom(xmlText: string, partUri = 'unknown.xml'): XmlParseResult {
  const errors: string[] = [];
  if (xmlText.trim().length === 0) {
    return { doc: null, errors: [`${partUri}: empty XML content`] };
  }
  const parser = new DOMParser({
    onError: (level, msg) => {
      if (level === 'error' || level === 'fatalError') {
        errors.push(`${partUri} [${level}]: ${String(msg)}`);
      }
    },
  });
  try {
    const doc = parser.parseFromString(xmlText, 'application/xml');
    if (!doc || !doc.documentElement) {
      errors.push(`${partUri}: missing root documentElement`);
      return { doc: null, errors };
    }
    if (localNameOf(doc.documentElement) === 'parsererror') {
      errors.push(`${partUri}: parsererror element emitted`);
      return { doc: null, errors };
    }
    return { doc, errors };
  } catch (err) {
    errors.push(`${partUri}: ${err instanceof Error ? err.message : String(err)}`);
    return { doc: null, errors };
  }
}

export function parseXmlDom(xmlText: string, partUri = 'unknown.xml'): Document {
  const { doc, errors } = tryParseXmlDom(xmlText, partUri);
  if (!doc || errors.length > 0) {
    throw new Error(`Invalid OOXML part "${partUri}": ${errors.join('; ')}`);
  }
  return doc;
}

export function serializeXmlDom(doc: Document): Uint8Array {
  const serializer = new XMLSerializer();
  let serialized = serializer.serializeToString(doc);
  if (!serialized.trimStart().startsWith('<?xml')) {
    serialized = `${XML_DECLARATION}\n${serialized}`;
  }
  return encodeUtf8(serialized);
}

export function isElementNode(node: Node | null | undefined): node is Element {
  return Boolean(node && node.nodeType === 1);
}

export function docRoot(doc: Document): Element {
  if (!doc.documentElement) {
    throw new Error('OOXML Document is missing documentElement');
  }
  return doc.documentElement;
}

export function appendChildEl(parent: Node, child: Element): Element {
  parent.appendChild(child);
  return child;
}

export function insertBeforeEl(parent: Node, child: Element, ref: Node | null): Element {
  parent.insertBefore(child, ref);
  return child;
}

export function localNameOf(node: Node): string {
  const ln = 'localName' in node ? (node as Element).localName : null;
  if (typeof ln === 'string' && ln.length > 0) {
    return ln;
  }
  const raw = node.nodeName ?? '';
  const colon = raw.indexOf(':');
  return colon >= 0 ? raw.slice(colon + 1) : raw;
}

export function findDirectChildren(parent: Node | null | undefined, localName?: string): Element[] {
  if (!parent || !parent.childNodes) return [];
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (isElementNode(child)) {
      if (localName === undefined || localNameOf(child) === localName) {
        out.push(child);
      }
    }
  }
  return out;
}

export function findDirectChild(parent: Node | null | undefined, localName: string): Element | null {
  if (!parent || !parent.childNodes) return null;
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes.item(i);
    if (isElementNode(child) && localNameOf(child) === localName) {
      return child;
    }
  }
  return null;
}

export function findDescendants(root: Node | null | undefined, localName: string): Element[] {
  const out: Element[] = [];
  if (!root) return out;
  const visit = (node: Node): void => {
    if (!node.childNodes) return;
    for (let i = 0; i < node.childNodes.length; i += 1) {
      const child = node.childNodes.item(i);
      if (isElementNode(child)) {
        if (localNameOf(child) === localName) {
          out.push(child);
        }
        visit(child);
      }
    }
  };
  visit(root);
  return out;
}

export function getAttr(el: Element | null | undefined, localName: string, nsUri?: string): string | null {
  if (!el) return null;
  if (nsUri) {
    const nsVal = el.getAttributeNS(nsUri, localName);
    if (nsVal !== null && nsVal !== '') return nsVal;
  }
  if (el.hasAttribute(localName)) {
    return el.getAttribute(localName);
  }
  if (nsUri === NS_R && el.hasAttribute(`r:${localName}`)) {
    return el.getAttribute(`r:${localName}`);
  }
  // Fallback scan by localName across attributes
  if (el.attributes) {
    for (let i = 0; i < el.attributes.length; i += 1) {
      const attr = el.attributes.item(i);
      if (attr && localNameOf(attr) === localName) {
        if (!nsUri || attr.namespaceURI === nsUri || attr.name.startsWith('r:')) {
          return attr.value;
        }
      }
    }
  }
  return null;
}

export function getIntAttr(el: Element | null | undefined, localName: string): number | undefined {
  const raw = getAttr(el, localName);
  if (raw === null || raw === '') return undefined;
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

export function getBoolAttr(el: Element | null | undefined, localName: string): boolean | undefined {
  const raw = getAttr(el, localName);
  if (raw === null || raw === '') return undefined;
  return raw === '1' || raw === 'true';
}

export function setRAttr(doc: Document, el: Element, localName: string, value: string): void {
  const root = doc.documentElement;
  if (root && !root.getAttribute('xmlns:r') && !root.lookupNamespaceURI?.('r')) {
    root.setAttributeNS('http://www.w3.org/2000/xmlns/', 'xmlns:r', NS_R);
  }
  el.setAttributeNS(NS_R, `r:${localName}`, value);
}

export function createNsElement(doc: Document, nsUri: string, qualifiedName: string): Element {
  return doc.createElementNS(nsUri, qualifiedName);
}

export function createPEl(doc: Document, local: string): Element {
  const root = doc.documentElement;
  const prefix = root?.prefix === 'p' || root?.getAttribute('xmlns:p') ? 'p:' : '';
  return doc.createElementNS(NS_P, `${prefix}${local}`);
}

export function createAEl(doc: Document, local: string): Element {
  return doc.createElementNS(NS_A, `a:${local}`);
}

/**
 * Inserts `newChild` into `parent` respecting ECMA-376 XSD child sequence order.
 */
export function insertChildInOrder(
  parent: Element,
  newChild: Element,
  orderList: readonly string[],
): Element {
  const targetLocal = localNameOf(newChild);
  const targetOrder = orderList.indexOf(targetLocal);
  if (targetOrder < 0) {
    // Place before extLst if present, otherwise append
    const extLst = findDirectChild(parent, 'extLst');
    if (extLst) {
      parent.insertBefore(newChild, extLst);
    } else {
      parent.appendChild(newChild);
    }
    return newChild;
  }

  const children = findDirectChildren(parent);
  for (const child of children) {
    const childOrder = orderList.indexOf(localNameOf(child));
    if (childOrder > targetOrder) {
      parent.insertBefore(newChild, child);
      return newChild;
    }
  }
  parent.appendChild(newChild);
  return newChild;
}

export function removeChildrenByLocalNames(parent: Element, names: Iterable<string>): void {
  const nameSet = names instanceof Set ? names : new Set(names);
  const toRemove = findDirectChildren(parent).filter((c) => nameSet.has(localNameOf(c)));
  for (const node of toRemove) {
    parent.removeChild(node);
  }
}

export function escapeXmlText(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function escapeXmlAttr(text: string): string {
  return escapeXmlText(text).replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

export const SHAPE_TYPE_TO_PRST: Readonly<Record<ShapeTypeName, string>> = {
  RECTANGLE: 'rect',
  ROUND_RECTANGLE: 'roundRect',
  ELLIPSE: 'ellipse',
  TEXT_BOX: 'rect',
  RIGHT_ARROW: 'rightArrow',
  LEFT_ARROW: 'leftArrow',
  UP_ARROW: 'upArrow',
  DOWN_ARROW: 'downArrow',
  CHEVRON: 'chevron',
  DIAMOND: 'diamond',
  TRIANGLE: 'triangle',
  HEXAGON: 'hexagon',
  PENTAGON: 'pentagon',
  STAR_5: 'star5',
  PARALLELOGRAM: 'parallelogram',
  TRAPEZOID: 'trapezoid',
  CLOUD: 'cloud',
  CALLOUT_RECTANGLE: 'wedgeRectCallout',
  CUSTOM_PATH: 'rect',
};

const PRST_TO_SHAPE_TYPE: Readonly<Record<string, ShapeTypeName>> = {
  rect: 'RECTANGLE',
  roundRect: 'ROUND_RECTANGLE',
  ellipse: 'ELLIPSE',
  rightArrow: 'RIGHT_ARROW',
  leftArrow: 'LEFT_ARROW',
  upArrow: 'UP_ARROW',
  downArrow: 'DOWN_ARROW',
  chevron: 'CHEVRON',
  diamond: 'DIAMOND',
  triangle: 'TRIANGLE',
  rtTriangle: 'TRIANGLE',
  hexagon: 'HEXAGON',
  pentagon: 'PENTAGON',
  star5: 'STAR_5',
  parallelogram: 'PARALLELOGRAM',
  trapezoid: 'TRAPEZOID',
  cloud: 'CLOUD',
  wedgeRectCallout: 'CALLOUT_RECTANGLE',
};

export function prstGeomToShapeType(
  prst: string | null,
  isTextBox: boolean,
  hasCustGeom: boolean,
): { shapeType: ShapeTypeName; geometryType?: string } {
  if (hasCustGeom) {
    return { shapeType: 'CUSTOM_PATH', geometryType: 'CUSTOM_PATH' };
  }
  if (!prst || prst === 'rect') {
    return { shapeType: isTextBox ? 'TEXT_BOX' : 'RECTANGLE' };
  }
  const mapped = PRST_TO_SHAPE_TYPE[prst];
  if (mapped) {
    return {
      shapeType: mapped,
      ...(mapped !== 'RECTANGLE' && mapped !== 'TEXT_BOX' ? { geometryType: mapped } : {}),
    };
  }
  // Convert camelCase OOXML prstGeom name to UPPER_SNAKE_CASE for SlideTree geometryType
  const upperSnake = prst
    .replace(/([a-z0-9])([A-Z])/g, '$1_$2')
    .replace(/([a-zA-Z])([0-9]+)/g, '$1_$2')
    .toUpperCase();
  return { shapeType: 'RECTANGLE', geometryType: upperSnake };
}

export function isLinePresetGeometry(prst: string | null): LineCategoryName | null {
  if (!prst) return null;
  if (prst === 'line' || prst === 'straightConnector1') return 'STRAIGHT';
  if (prst.startsWith('bentConnector')) return 'BENT';
  if (prst.startsWith('curvedConnector')) return 'CURVED';
  return null;
}

export function lineCategoryToPrst(category: LineCategoryName): string {
  switch (category) {
    case 'BENT':
      return 'bentConnector3';
    case 'CURVED':
      return 'curvedConnector3';
    case 'STRAIGHT':
    default:
      return 'line';
  }
}

export function ooxmlPhTypeToRole(phType: string | null): PlaceholderRole | undefined {
  switch (phType) {
    case 'title':
      return 'TITLE';
    case 'ctrTitle':
      return 'CENTER_TITLE';
    case 'subTitle':
      return 'SUBTITLE';
    case 'body':
      return 'BODY';
    case 'obj':
    case 'tbl':
    case 'chart':
    case 'dgm':
    case 'pic':
    case 'media':
    case 'clipArt':
      return 'OBJECT';
    case 'hdr':
      return 'HEADER';
    case 'ftr':
      return 'FOOTER';
    case 'sldNum':
      return 'SLIDE_NUMBER';
    case 'dt':
      return 'DATE_AND_TIME';
    default:
      return undefined;
  }
}

export const DASH_STYLE_TO_OOXML: Readonly<Record<DashStyleName, string>> = {
  SOLID: 'solid',
  DOT: 'dot',
  DASH: 'dash',
  DASH_DOT: 'dashDot',
  LONG_DASH: 'lgDash',
  LONG_DASH_DOT: 'lgDashDot',
};

export function ooxmlDashToDashStyle(val: string | null): DashStyleName | undefined {
  switch (val) {
    case 'solid':
      return 'SOLID';
    case 'dot':
    case 'sysDot':
      return 'DOT';
    case 'dash':
    case 'sysDash':
      return 'DASH';
    case 'dashDot':
    case 'sysDashDot':
      return 'DASH_DOT';
    case 'lgDash':
      return 'LONG_DASH';
    case 'lgDashDot':
    case 'lgDashDotDot':
    case 'sysDashDotDot':
      return 'LONG_DASH_DOT';
    default:
      return undefined;
  }
}

export const ARROW_STYLE_TO_OOXML: Readonly<Record<ArrowStyleName, string>> = {
  NONE: 'none',
  STEALTH_ARROW: 'stealth',
  FILL_ARROW: 'triangle',
  OPEN_ARROW: 'arrow',
  FILL_CIRCLE: 'oval',
  FILL_DIAMOND: 'diamond',
  // ST_LineEndType only allows none|triangle|stealth|diamond|oval|arrow in ECMA-376
  FILL_SQUARE: 'diamond',
};

export function ooxmlArrowToArrowStyle(typeVal: string | null): ArrowStyleName {
  switch (typeVal) {
    case 'stealth':
      return 'STEALTH_ARROW';
    case 'triangle':
      return 'FILL_ARROW';
    case 'arrow':
      return 'OPEN_ARROW';
    case 'oval':
      return 'FILL_CIRCLE';
    case 'diamond':
      return 'FILL_DIAMOND';
    case 'none':
    case null:
    default:
      return 'NONE';
  }
}

export const CONTENT_ALIGN_TO_ANCHOR: Readonly<Record<ContentAlignmentName, string>> = {
  TOP: 't',
  MIDDLE: 'ctr',
  BOTTOM: 'b',
};

export function anchorToContentAlign(anchor: string | null): ContentAlignmentName | undefined {
  switch (anchor) {
    case 't':
      return 'TOP';
    case 'ctr':
      return 'MIDDLE';
    case 'b':
      return 'BOTTOM';
    default:
      return undefined;
  }
}

export const PARA_ALIGN_TO_ALGN: Readonly<Record<ParagraphAlignmentName, string>> = {
  START: 'l',
  LEFT: 'l',
  CENTER: 'ctr',
  RIGHT: 'r',
  END: 'r',
  JUSTIFIED: 'just',
};

export function algnToParaAlign(algn: string | null): ParagraphAlignmentName | undefined {
  switch (algn) {
    case 'l':
      return 'LEFT';
    case 'ctr':
      return 'CENTER';
    case 'r':
      return 'RIGHT';
    case 'just':
    case 'dist':
    case 'thaiDist':
      return 'JUSTIFIED';
    default:
      return undefined;
  }
}

export const THEME_COLOR_TO_SCHEME: Readonly<Record<ThemeColorTypeName, string>> = {
  DARK1: 'dk1',
  LIGHT1: 'lt1',
  DARK2: 'dk2',
  LIGHT2: 'lt2',
  ACCENT1: 'accent1',
  ACCENT2: 'accent2',
  ACCENT3: 'accent3',
  ACCENT4: 'accent4',
  ACCENT5: 'accent5',
  ACCENT6: 'accent6',
  HYPERLINK: 'hlink',
  FOLLOWED_HYPERLINK: 'folHlink',
};
