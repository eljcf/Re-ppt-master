import { zipSync } from 'fflate';
import type { OpcPackage } from './opc-package.js';
import { ptToEmu } from './units.js';
import {
  CT_CORE_PROPS,
  CT_EXTENDED_PROPS,
  CT_NOTES_MASTER,
  CT_PRESENTATION_MAIN,
  CT_PRES_PROPS,
  CT_RELATIONSHIPS,
  CT_SLIDE_LAYOUT,
  CT_SLIDE_MASTER,
  CT_TABLE_STYLES,
  CT_THEME,
  CT_VIEW_PROPS,
  docRoot,
  encodeUtf8,
  escapeXmlAttr,
  escapeXmlText,
  findDirectChild,
  insertChildInOrder,
  NS_A,
  NS_CT,
  NS_P,
  NS_PKG_REL,
  NS_R,
  PRESENTATION_CHILD_ORDER,
  REL_TYPE_CORE_PROPS,
  REL_TYPE_EXTENDED_PROPS,
  REL_TYPE_NOTES_MASTER,
  REL_TYPE_OFFICE_DOCUMENT,
  REL_TYPE_PRES_PROPS,
  REL_TYPE_SLIDE_LAYOUT,
  REL_TYPE_SLIDE_MASTER,
  REL_TYPE_TABLE_STYLES,
  REL_TYPE_THEME,
  REL_TYPE_VIEW_PROPS,
  XML_DECLARATION,
} from './xml-utils.js';

export interface CreateBlankPptxOptions {
  widthPt?: number;
  heightPt?: number;
  title?: string;
}

/** Valid 67-byte 1x1 transparent PNG for synthetic media fallback */
export const TRANSPARENT_1X1_PNG_BYTES = Uint8Array.from(
  Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==',
    'base64',
  ),
);

export function buildBlankSlideXml(): string {
  return [
    XML_DECLARATION,
    `<p:sld xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">`,
    '  <p:cSld>',
    '    <p:spTree>',
    '      <p:nvGrpSpPr>',
    '        <p:cNvPr id="1" name=""/>',
    '        <p:cNvGrpSpPr/>',
    '        <p:nvPr/>',
    '      </p:nvGrpSpPr>',
    '      <p:grpSpPr>',
    '        <a:xfrm>',
    '          <a:off x="0" y="0"/>',
    '          <a:ext cx="0" cy="0"/>',
    '          <a:chOff x="0" y="0"/>',
    '          <a:chExt cx="0" cy="0"/>',
    '        </a:xfrm>',
    '      </p:grpSpPr>',
    '    </p:spTree>',
    '  </p:cSld>',
    '  <p:clrMapOvr>',
    '    <a:masterClrMapping/>',
    '  </p:clrMapOvr>',
    '</p:sld>',
  ].join('\n');
}

export function buildNotesSlideXml(notesText: string): string {
  const lines = notesText.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  const paragraphs = lines
    .map((line) =>
      line.length > 0
        ? `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXmlText(line)}</a:t></a:r></a:p>`
        : '<a:p><a:endParaRPr lang="en-US" dirty="0"/></a:p>',
    )
    .join('');

  return [
    XML_DECLARATION,
    `<p:notes xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">`,
    '  <p:cSld>',
    '    <p:spTree>',
    '      <p:nvGrpSpPr>',
    '        <p:cNvPr id="1" name=""/>',
    '        <p:cNvGrpSpPr/>',
    '        <p:nvPr/>',
    '      </p:nvGrpSpPr>',
    '      <p:grpSpPr>',
    '        <a:xfrm>',
    '          <a:off x="0" y="0"/>',
    '          <a:ext cx="0" cy="0"/>',
    '          <a:chOff x="0" y="0"/>',
    '          <a:chExt cx="0" cy="0"/>',
    '        </a:xfrm>',
    '      </p:grpSpPr>',
    '      <p:sp>',
    '        <p:nvSpPr>',
    '          <p:cNvPr id="2" name="Notes Placeholder 1"/>',
    '          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>',
    '          <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>',
    '        </p:nvSpPr>',
    '        <p:spPr/>',
    `        <p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody>`,
    '      </p:sp>',
    '    </p:spTree>',
    '  </p:cSld>',
    '  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',
    '</p:notes>',
  ].join('\n');
}

/**
 * Generates an ECMA-376 standard `ppt/notesMasters/notesMaster1.xml` part required by
 * Microsoft PowerPoint and Apple Keynote/QuickLook whenever any `notesSlide` is present.
 */
export function buildDefaultNotesMasterXml(): string {
  return [
    XML_DECLARATION,
    `<p:notesMaster xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">`,
    '  <p:cSld>',
    '    <p:spTree>',
    '      <p:nvGrpSpPr>',
    '        <p:cNvPr id="1" name=""/>',
    '        <p:cNvGrpSpPr/>',
    '        <p:nvPr/>',
    '      </p:nvGrpSpPr>',
    '      <p:grpSpPr>',
    '        <a:xfrm>',
    '          <a:off x="0" y="0"/>',
    '          <a:ext cx="0" cy="0"/>',
    '          <a:chOff x="0" y="0"/>',
    '          <a:chExt cx="0" cy="0"/>',
    '        </a:xfrm>',
    '      </p:grpSpPr>',
    '      <p:sp>',
    '        <p:nvSpPr>',
    '          <p:cNvPr id="2" name="Slide Image Placeholder 1"/>',
    '          <p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr>',
    '          <p:nvPr><p:ph type="sldImg" idx="2"/></p:nvPr>',
    '        </p:nvSpPr>',
    '        <p:spPr>',
    '          <a:xfrm><a:off x="1143000" y="685800"/><a:ext cx="4572000" cy="3429000"/></a:xfrm>',
    '          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
    '        </p:spPr>',
    '      </p:sp>',
    '      <p:sp>',
    '        <p:nvSpPr>',
    '          <p:cNvPr id="3" name="Notes Placeholder 2"/>',
    '          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>',
    '          <p:nvPr><p:ph type="body" sz="quarter" idx="3"/></p:nvPr>',
    '        </p:nvSpPr>',
    '        <p:spPr>',
    '          <a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm>',
    '          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>',
    '        </p:spPr>',
    '        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr/><a:endParaRPr lang="en-US"/></a:p></p:txBody>',
    '      </p:sp>',
    '    </p:spTree>',
    '  </p:cSld>',
    '  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>',
    '  <p:hf/>',
    '  <p:notesStyle>',
    '    <a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1200" lang="en-US"/></a:lvl1pPr>',
    '  </p:notesStyle>',
    '</p:notesMaster>',
  ].join('\n');
}

/**
 * Ensures the package contains a valid `ppt/notesMasters/notesMaster1.xml` linked from
 * `ppt/presentation.xml` (`<p:notesMasterIdLst>`) and backed by its own dedicated theme part
 * (`ppt/theme/themeN.xml`, never shared with `slideMaster*` — required by Microsoft PowerPoint
 * to open without triggering a repair dialog). Safe to call idempotently before attaching any `notesSlide`.
 */
export function ensureNotesMasterPart(pkg: OpcPackage): string {
  const existingRel = pkg.rels.findRelationshipsByType(
    'ppt/presentation.xml',
    REL_TYPE_NOTES_MASTER,
  )[0];
  if (existingRel && pkg.hasPart(existingRel.resolvedTarget)) {
    return existingRel.resolvedTarget;
  }

  const notesMasterUri = 'ppt/notesMasters/notesMaster1.xml';
  if (!pkg.hasPart(notesMasterUri)) {
    pkg.setXmlPart(notesMasterUri, buildDefaultNotesMasterXml());
  }
  pkg.ensureContentTypeOverride(notesMasterUri, CT_NOTES_MASTER);

  // Collect theme URIs owned by any slideMaster or handoutMaster so notesMaster gets a dedicated theme part.
  const otherMasterThemes = new Set<string>();
  for (const partUri of pkg.listPartUris()) {
    if (/^ppt\/(slideMasters|handoutMasters)\/[^/]+\.xml$/i.test(partUri)) {
      for (const rel of pkg.rels.findRelationshipsByType(partUri, REL_TYPE_THEME)) {
        otherMasterThemes.add(rel.resolvedTarget);
      }
    }
  }

  const existingThemeRel = pkg.rels.findRelationshipsByType(notesMasterUri, REL_TYPE_THEME)[0];
  const needsDedicatedTheme =
    !existingThemeRel ||
    !pkg.hasPart(existingThemeRel.resolvedTarget) ||
    otherMasterThemes.has(existingThemeRel.resolvedTarget);

  if (needsDedicatedTheme) {
    if (existingThemeRel) {
      pkg.rels.removeRelationship(notesMasterUri, existingThemeRel.rId);
    }
    const notesThemeUri = pkg.allocatePartNumberedUri('ppt/theme', 'theme', 'xml');
    const sourceThemeUri = pkg.hasPart('ppt/theme/theme1.xml')
      ? 'ppt/theme/theme1.xml'
      : pkg.listPartUris().find((u) => /^ppt\/theme\/theme\d+\.xml$/i.test(u));
    const sourceThemeBytes =
      sourceThemeUri && pkg.rels.listRelationships(sourceThemeUri).length === 0
        ? pkg.getRawBytes(sourceThemeUri)
        : undefined;
    if (sourceThemeBytes) {
      pkg.setBinaryPart(notesThemeUri, new Uint8Array(sourceThemeBytes));
    } else {
      pkg.setXmlPart(notesThemeUri, buildDefaultThemeXml());
    }
    pkg.ensureContentTypeOverride(notesThemeUri, CT_THEME);
    pkg.rels.addRelationship(notesMasterUri, REL_TYPE_THEME, notesThemeUri);
  } else {
    pkg.ensureContentTypeOverride(existingThemeRel.resolvedTarget, CT_THEME);
  }

  let nmRId: string;
  if (existingRel && existingRel.resolvedTarget === notesMasterUri) {
    nmRId = existingRel.rId;
  } else {
    if (existingRel) {
      pkg.rels.removeRelationship('ppt/presentation.xml', existingRel.rId);
    }
    nmRId = pkg.rels.addRelationship('ppt/presentation.xml', REL_TYPE_NOTES_MASTER, notesMasterUri);
  }

  const presDoc = pkg.getMutableXmlDom('ppt/presentation.xml');
  const presRoot = docRoot(presDoc);
  let nmIdLst = findDirectChild(presRoot, 'notesMasterIdLst');
  if (!nmIdLst) {
    nmIdLst = presDoc.createElementNS(NS_P, 'p:notesMasterIdLst');
    insertChildInOrder(presRoot, nmIdLst, PRESENTATION_CHILD_ORDER);
  }
  const existingNmId = findDirectChild(nmIdLst, 'notesMasterId');
  if (existingNmId) {
    existingNmId.setAttributeNS(NS_R, 'r:id', nmRId);
  } else {
    const nmIdEl = presDoc.createElementNS(NS_P, 'p:notesMasterId');
    nmIdEl.setAttributeNS(NS_R, 'r:id', nmRId);
    nmIdLst.appendChild(nmIdEl);
  }

  return notesMasterUri;
}

function buildDefaultThemeXml(): string {
  return [
    XML_DECLARATION,
    `<a:theme xmlns:a="${NS_A}" name="Office Theme">`,
    '  <a:themeElements>',
    '    <a:clrScheme name="Office">',
    '      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>',
    '      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>',
    '      <a:dk2><a:srgbClr val="1F497D"/></a:dk2>',
    '      <a:lt2><a:srgbClr val="EEECE1"/></a:lt2>',
    '      <a:accent1><a:srgbClr val="4F81BD"/></a:accent1>',
    '      <a:accent2><a:srgbClr val="C0504D"/></a:accent2>',
    '      <a:accent3><a:srgbClr val="9BBB59"/></a:accent3>',
    '      <a:accent4><a:srgbClr val="8064A2"/></a:accent4>',
    '      <a:accent5><a:srgbClr val="4BACC6"/></a:accent5>',
    '      <a:accent6><a:srgbClr val="F79646"/></a:accent6>',
    '      <a:hlink><a:srgbClr val="0000FF"/></a:hlink>',
    '      <a:folHlink><a:srgbClr val="800080"/></a:folHlink>',
    '    </a:clrScheme>',
    '    <a:fontScheme name="Office">',
    '      <a:majorFont>',
    '        <a:latin typeface="Calibri Light"/>',
    '        <a:ea typeface=""/>',
    '        <a:cs typeface=""/>',
    '      </a:majorFont>',
    '      <a:minorFont>',
    '        <a:latin typeface="Calibri"/>',
    '        <a:ea typeface=""/>',
    '        <a:cs typeface=""/>',
    '      </a:minorFont>',
    '    </a:fontScheme>',
    '    <a:fmtScheme name="Office">',
    '      <a:fillStyleLst>',
    '        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>',
    '        <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>',
    '        <a:solidFill><a:schemeClr val="phClr"><a:shade val="85000"/></a:schemeClr></a:solidFill>',
    '      </a:fillStyleLst>',
    '      <a:lnStyleLst>',
    '        <a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>',
    '        <a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>',
    '        <a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>',
    '      </a:lnStyleLst>',
    '      <a:effectStyleLst>',
    '        <a:effectStyle><a:effectLst/></a:effectStyle>',
    '        <a:effectStyle><a:effectLst/></a:effectStyle>',
    '        <a:effectStyle><a:effectLst/></a:effectStyle>',
    '      </a:effectStyleLst>',
    '      <a:bgFillStyleLst>',
    '        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>',
    '        <a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/></a:schemeClr></a:solidFill>',
    '        <a:solidFill><a:schemeClr val="phClr"><a:shade val="90000"/></a:schemeClr></a:solidFill>',
    '      </a:bgFillStyleLst>',
    '    </a:fmtScheme>',
    '  </a:themeElements>',
    '  <a:objectDefaults/>',
    '  <a:extraClrSchemeLst/>',
    '</a:theme>',
  ].join('\n');
}

function buildDefaultSlideMasterXml(): string {
  return [
    XML_DECLARATION,
    `<p:sldMaster xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}">`,
    '  <p:cSld>',
    '    <p:bg>',
    '      <p:bgRef idx="1001">',
    '        <a:schemeClr val="bg1"/>',
    '      </p:bgRef>',
    '    </p:bg>',
    '    <p:spTree>',
    '      <p:nvGrpSpPr>',
    '        <p:cNvPr id="1" name=""/>',
    '        <p:cNvGrpSpPr/>',
    '        <p:nvPr/>',
    '      </p:nvGrpSpPr>',
    '      <p:grpSpPr>',
    '        <a:xfrm>',
    '          <a:off x="0" y="0"/>',
    '          <a:ext cx="0" cy="0"/>',
    '          <a:chOff x="0" y="0"/>',
    '          <a:chExt cx="0" cy="0"/>',
    '        </a:xfrm>',
    '      </p:grpSpPr>',
    '    </p:spTree>',
    '  </p:cSld>',
    '  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>',
    '  <p:sldLayoutIdLst>',
    '    <p:sldLayoutId id="2147483649" r:id="rId1"/>',
    '  </p:sldLayoutIdLst>',
    '  <p:txStyles>',
    '    <p:titleStyle>',
    '      <a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr>',
    '    </p:titleStyle>',
    '    <p:bodyStyle>',
    '      <a:lvl1pPr marL="228600" indent="-228600" algn="l"><a:defRPr sz="2400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>',
    '    </p:bodyStyle>',
    '    <p:otherStyle>',
    '      <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>',
    '      <a:lvl1pPr algn="l"><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>',
    '    </p:otherStyle>',
    '  </p:txStyles>',
    '</p:sldMaster>',
  ].join('\n');
}

function buildDefaultSlideLayoutXml(): string {
  return [
    XML_DECLARATION,
    `<p:sldLayout xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" type="blank" preserve="1">`,
    '  <p:cSld name="Blank">',
    '    <p:spTree>',
    '      <p:nvGrpSpPr>',
    '        <p:cNvPr id="1" name=""/>',
    '        <p:cNvGrpSpPr/>',
    '        <p:nvPr/>',
    '      </p:nvGrpSpPr>',
    '      <p:grpSpPr>',
    '        <a:xfrm>',
    '          <a:off x="0" y="0"/>',
    '          <a:ext cx="0" cy="0"/>',
    '          <a:chOff x="0" y="0"/>',
    '          <a:chExt cx="0" cy="0"/>',
    '        </a:xfrm>',
    '      </p:grpSpPr>',
    '    </p:spTree>',
    '  </p:cSld>',
    '  <p:clrMapOvr>',
    '    <a:masterClrMapping/>',
    '  </p:clrMapOvr>',
    '</p:sldLayout>',
  ].join('\n');
}

/**
 * Generates a complete, ECMA-376 valid OpenXML PresentationML `.pptx` ZIP archive
 * that opens cleanly in PowerPoint and LibreOffice with zero repair dialogs.
 */
export function createBlankPptxBytes(options: CreateBlankPptxOptions = {}): Uint8Array {
  const widthPt = options.widthPt ?? 960;
  const heightPt = options.heightPt ?? 540;
  if (!Number.isFinite(widthPt) || widthPt <= 0) {
    throw new RangeError(`createBlankPptxBytes widthPt must be > 0, got ${String(widthPt)}`);
  }
  if (!Number.isFinite(heightPt) || heightPt <= 0) {
    throw new RangeError(`createBlankPptxBytes heightPt must be > 0, got ${String(heightPt)}`);
  }
  const title = options.title ?? 'Presentation';
  const cx = ptToEmu(widthPt);
  const cy = ptToEmu(heightPt);
  const nowIso = '2026-01-01T00:00:00Z';

  const contentTypesXml = [
    XML_DECLARATION,
    `<Types xmlns="${NS_CT}">`,
    `  <Default Extension="rels" ContentType="${CT_RELATIONSHIPS}"/>`,
    '  <Default Extension="xml" ContentType="application/xml"/>',
    '  <Default Extension="png" ContentType="image/png"/>',
    '  <Default Extension="jpeg" ContentType="image/jpeg"/>',
    '  <Default Extension="jpg" ContentType="image/jpeg"/>',
    '  <Default Extension="gif" ContentType="image/gif"/>',
    '  <Default Extension="svg" ContentType="image/svg+xml"/>',
    `  <Override PartName="/ppt/presentation.xml" ContentType="${CT_PRESENTATION_MAIN}"/>`,
    `  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="${CT_SLIDE_MASTER}"/>`,
    `  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="${CT_SLIDE_LAYOUT}"/>`,
    `  <Override PartName="/ppt/theme/theme1.xml" ContentType="${CT_THEME}"/>`,
    `  <Override PartName="/ppt/presProps.xml" ContentType="${CT_PRES_PROPS}"/>`,
    `  <Override PartName="/ppt/viewProps.xml" ContentType="${CT_VIEW_PROPS}"/>`,
    `  <Override PartName="/ppt/tableStyles.xml" ContentType="${CT_TABLE_STYLES}"/>`,
    `  <Override PartName="/docProps/core.xml" ContentType="${CT_CORE_PROPS}"/>`,
    `  <Override PartName="/docProps/app.xml" ContentType="${CT_EXTENDED_PROPS}"/>`,
    '</Types>',
  ].join('\n');

  const rootRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_TYPE_OFFICE_DOCUMENT}" Target="ppt/presentation.xml"/>`,
    `  <Relationship Id="rId2" Type="${REL_TYPE_CORE_PROPS}" Target="docProps/core.xml"/>`,
    `  <Relationship Id="rId3" Type="${REL_TYPE_EXTENDED_PROPS}" Target="docProps/app.xml"/>`,
    '</Relationships>',
  ].join('\n');

  const coreXml = [
    XML_DECLARATION,
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
    `  <dc:title>${escapeXmlText(title)}</dc:title>`,
    '  <dc:creator>re-ppt-master</dc:creator>',
    '  <cp:lastModifiedBy>re-ppt-master</cp:lastModifiedBy>',
    '  <cp:revision>1</cp:revision>',
    `  <dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>`,
    `  <dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>`,
    '</cp:coreProperties>',
  ].join('\n');

  const appXml = [
    XML_DECLARATION,
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">',
    '  <TotalTime>0</TotalTime>',
    '  <Words>0</Words>',
    '  <Application>re-ppt-master</Application>',
    '  <PresentationFormat>Custom</PresentationFormat>',
    '  <Paragraphs>0</Paragraphs>',
    '  <Slides>0</Slides>',
    '  <Notes>0</Notes>',
    '  <HiddenSlides>0</HiddenSlides>',
    '  <MMClips>0</MMClips>',
    '  <ScaleCrop>false</ScaleCrop>',
    '  <LinksUpToDate>false</LinksUpToDate>',
    '  <SharedDoc>false</SharedDoc>',
    '  <HyperlinksChanged>false</HyperlinksChanged>',
    '  <AppVersion>16.0000</AppVersion>',
    '</Properties>',
  ].join('\n');

  const presentationXml = [
    XML_DECLARATION,
    `<p:presentation xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" saveSubsetFonts="1">`,
    '  <p:sldMasterIdLst>',
    '    <p:sldMasterId id="2147483648" r:id="rId1"/>',
    '  </p:sldMasterIdLst>',
    `  <p:sldSz cx="${cx}" cy="${cy}"/>`,
    '  <p:notesSz cx="6858000" cy="9144000"/>',
    '  <p:defaultTextStyle>',
    '    <a:defPPr><a:defRPr lang="en-US"/></a:defPPr>',
    '    <a:lvl1pPr marL="0" algn="l"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>',
    '  </p:defaultTextStyle>',
    '</p:presentation>',
  ].join('\n');

  const presentationRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_TYPE_SLIDE_MASTER}" Target="slideMasters/slideMaster1.xml"/>`,
    `  <Relationship Id="rId2" Type="${REL_TYPE_PRES_PROPS}" Target="presProps.xml"/>`,
    `  <Relationship Id="rId3" Type="${REL_TYPE_VIEW_PROPS}" Target="viewProps.xml"/>`,
    `  <Relationship Id="rId4" Type="${REL_TYPE_THEME}" Target="theme/theme1.xml"/>`,
    `  <Relationship Id="rId5" Type="${REL_TYPE_TABLE_STYLES}" Target="tableStyles.xml"/>`,
    '</Relationships>',
  ].join('\n');

  const presPropsXml = [
    XML_DECLARATION,
    `<p:presentationPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}"/>`,
  ].join('\n');

  const viewPropsXml = [
    XML_DECLARATION,
    `<p:viewPr xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:p="${NS_P}" lastView="sldView">`,
    '  <p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>',
    '  <p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>',
    '</p:viewPr>',
  ].join('\n');

  const tableStylesXml = [
    XML_DECLARATION,
    `<a:tblStyleLst xmlns:a="${NS_A}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
  ].join('\n');

  const slideMasterRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_TYPE_SLIDE_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>`,
    `  <Relationship Id="rId2" Type="${REL_TYPE_THEME}" Target="../theme/theme1.xml"/>`,
    '</Relationships>',
  ].join('\n');

  const slideLayoutRelsXml = [
    XML_DECLARATION,
    `<Relationships xmlns="${NS_PKG_REL}">`,
    `  <Relationship Id="rId1" Type="${REL_TYPE_SLIDE_MASTER}" Target="../slideMasters/slideMaster1.xml"/>`,
    '</Relationships>',
  ].join('\n');

  return zipSync(
    {
      '[Content_Types].xml': encodeUtf8(contentTypesXml),
      '_rels/.rels': encodeUtf8(rootRelsXml),
      'docProps/core.xml': encodeUtf8(coreXml),
      'docProps/app.xml': encodeUtf8(appXml),
      'ppt/presentation.xml': encodeUtf8(presentationXml),
      'ppt/_rels/presentation.xml.rels': encodeUtf8(presentationRelsXml),
      'ppt/presProps.xml': encodeUtf8(presPropsXml),
      'ppt/viewProps.xml': encodeUtf8(viewPropsXml),
      'ppt/tableStyles.xml': encodeUtf8(tableStylesXml),
      'ppt/theme/theme1.xml': encodeUtf8(buildDefaultThemeXml()),
      'ppt/slideMasters/slideMaster1.xml': encodeUtf8(buildDefaultSlideMasterXml()),
      'ppt/slideMasters/_rels/slideMaster1.xml.rels': encodeUtf8(slideMasterRelsXml),
      'ppt/slideLayouts/slideLayout1.xml': encodeUtf8(buildDefaultSlideLayoutXml()),
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels': encodeUtf8(slideLayoutRelsXml),
    },
    { level: 6 },
  );
}

export function buildSimpleShapeTitleAttr(name: string): string {
  return escapeXmlAttr(name);
}
