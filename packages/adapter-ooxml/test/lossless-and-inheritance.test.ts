import { unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
  createBlankPptxBytes,
  OoxmlWorkspaceReplica,
  parsePptxToSnapshot,
  ptToEmu,
  TRANSPARENT_1X1_PNG_BYTES,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { createSlidesApp } from '@re-ppt-master/script-api';

const enc = new TextEncoder();

/**
 * Builds a realistic 20-slide enterprise `.pptx` containing:
 * - Custom Theme (`sysClr`, `srgbClr`, East Asian fonts) + Layout gradient bg + Master/Layout placeholders with `lumMod`/`lumOff`
 * - `slide1.xml`: split-run title, 2x-scaled `<p:grpSp>` group with link/formula shape & cropped image,
 *   SmartArt (`ppt/diagrams/data1.xml`), Chart + embedded `.xlsx`, Video frame, OLE object, and speaker notes (with `sldNum` placeholder)
 * - `slide2.xml`: untouched slide with custom comments, extra namespace attributes, and non-matching text
 * - `slide3.xml` .. `slide20.xml`: 18 regional KPI slides for 20-page batch title editing
 */
function buildEnterprise20SlideFixturePptx(): Uint8Array {
  const baseZip = unzipSync(createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Enterprise 20p' }));

  // Custom theme with EA font & brand palette
  baseZip['ppt/theme/theme1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Enterprise Brand">
  <a:themeElements>
    <a:clrScheme name="Enterprise">
      <a:dk1><a:sysClr val="windowText" lastClr="111827"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1E293B"/></a:dk2>
      <a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="D97706"/></a:accent2>
      <a:accent3><a:srgbClr val="059669"/></a:accent3>
      <a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
      <a:accent5><a:srgbClr val="0891B2"/></a:accent5>
      <a:accent6><a:srgbClr val="DC2626"/></a:accent6>
      <a:hlink><a:srgbClr val="1D4ED8"/></a:hlink>
      <a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="EnterpriseFonts">
      <a:majorFont>
        <a:latin typeface="Space Grotesk"/>
        <a:ea typeface="PingFang SC"/>
        <a:cs typeface=""/>
      </a:majorFont>
      <a:minorFont>
        <a:latin typeface="Inter"/>
        <a:ea typeface="PingFang SC"/>
        <a:cs typeface=""/>
      </a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:fillStyleLst>
      <a:lnStyleLst>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
        <a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>
      </a:lnStyleLst>
      <a:effectStyleLst>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
        <a:effectStyle><a:effectLst/></a:effectStyle>
      </a:effectStyleLst>
      <a:bgFillStyleLst>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
        <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
      </a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`);

  // SlideLayout1 with gradient background and inherited title placeholder (bounds + lumMod color)
  baseZip['ppt/slideLayouts/slideLayout1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="titleAndBody" preserve="1">
  <p:cSld name="Executive_Gradient">
    <p:bg>
      <p:bgPr>
        <a:gradFill>
          <a:gsLst>
            <a:gs pos="0"><a:srgbClr val="1E293B"/></a:gs>
            <a:gs pos="100000"><a:srgbClr val="0F172A"/></a:gs>
          </a:gsLst>
        </a:gradFill>
      </p:bgPr>
    </p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title Placeholder"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(52)}"/></a:xfrm>
        </p:spPr>
        <p:txBody>
          <a:bodyPr anchor="ctr"/>
          <a:lstStyle>
            <a:lvl1pPr algn="l">
              <a:defRPr sz="3000" b="1">
                <a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>
                <a:latin typeface="+mj-lt"/>
              </a:defRPr>
            </a:lvl1pPr>
          </a:lstStyle>
          <a:p><a:endParaRPr lang="en-US"/></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`);

  // Opaque parts that MUST remain 100% byte-for-byte identical
  const smartArtDataBytes = enc.encode(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<!-- Custom SmartArt Formatting   -->\n<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dgm:ptLst><dgm:pt modelId="0" type="doc"/></dgm:ptLst></dgm:dataModel>`,
  );
  const chartXmlBytes = enc.encode(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart/></c:chartSpace>`,
  );
  const embeddedWorkbookBytes = new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0xde, 0xad, 0xbe, 0xef, 0x42, 0x99]);

  baseZip['ppt/diagrams/data1.xml'] = smartArtDataBytes;
  baseZip['ppt/charts/chart1.xml'] = chartXmlBytes;
  baseZip['ppt/embeddings/workbook1.xlsx'] = embeddedWorkbookBytes;
  baseZip['ppt/media/image1.png'] = TRANSPARENT_1X1_PNG_BYTES;
  baseZip['ppt/media/video1.mp4'] = new Uint8Array([0x00, 0x00, 0x00, 0x18, 0x66, 0x74, 0x79, 0x70]);

  // NotesSlide1 with BOTH body text and sldNum placeholder ("1" must be excluded from notesText)
  baseZip['ppt/notesSlides/notesSlide1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Key takeaway for board review</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Slide Number"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="10"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:t>1</a:t></a:fld></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`);
  baseZip['ppt/notesSlides/_rels/notesSlide1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/>
</Relationships>`);

  // Slide 1: split-run title (omitting <a:xfrm> to test layout placeholder inheritance!),
  // 2x-scaled <p:grpSp> group (Gw=300pt, chExtW=150pt -> sx=2, sy=2),
  // SmartArt, Chart, Video, OLE, plus target boxes for connector binding
  baseZip['ppt/slides/slide1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" b="1"/><a:t>FY20</a:t></a:r>
            <a:r><a:rPr lang="en-US" b="1"/><a:t>25 Architecture Overview</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Metric Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(280)}" cy="${ptToEmu(48)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1600"/><a:t>P99 Latency: 42ms</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Peer Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(420)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(180)}" cy="${ptToEmu(48)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Edge Cache</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:grpSp>
        <p:nvGrpSpPr><p:cNvPr id="5" name="Scaled Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr>
          <a:xfrm>
            <a:off x="${ptToEmu(100)}" y="${ptToEmu(200)}"/>
            <a:ext cx="${ptToEmu(300)}" cy="${ptToEmu(200)}"/>
            <a:chOff x="${ptToEmu(10)}" y="${ptToEmu(20)}"/>
            <a:chExt cx="${ptToEmu(150)}" cy="${ptToEmu(100)}"/>
          </a:xfrm>
        </p:grpSpPr>
        <p:sp>
          <p:nvSpPr>
            <p:cNvPr id="6" name="Grouped Card"><a:hlinkClick r:id="rId6"/></p:cNvPr>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="${ptToEmu(20)}" y="${ptToEmu(30)}"/><a:ext cx="${ptToEmu(100)}" cy="${ptToEmu(50)}"/></a:xfrm>
            <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
          </p:spPr>
          <p:txBody>
            <a:bodyPr/>
            <a:lstStyle/>
            <a:p>
              <a:r><a:t>SLA </a:t></a:r>
              <a14:m><m:oMath><m:r><m:t>99.99%</m:t></m:r></m:oMath></a14:m>
            </a:p>
          </p:txBody>
        </p:sp>
        <p:pic>
          <p:nvPicPr><p:cNvPr id="7" name="Pic 7" descr="Cropped Badge"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="rId4"/>
            <a:srcRect l="12000" t="0" r="0" b="0"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm><a:off x="${ptToEmu(30)}" y="${ptToEmu(40)}"/><a:ext cx="${ptToEmu(24)}" cy="${ptToEmu(24)}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
        </p:pic>
      </p:grpSp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="8" name="SmartArt Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(440)}" y="${ptToEmu(200)}"/><a:ext cx="${ptToEmu(220)}" cy="${ptToEmu(160)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic>
      </p:graphicFrame>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="9" name="Revenue Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(680)}" y="${ptToEmu(200)}"/><a:ext cx="${ptToEmu(230)}" cy="${ptToEmu(160)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/></a:graphic>
      </p:graphicFrame>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="10" name="Demo Video"/>
          <p:cNvPicPr/>
          <p:nvPr><a:videoFile r:link="rId5"/></p:nvPr>
        </p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId4"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(440)}" y="${ptToEmu(380)}"/><a:ext cx="${ptToEmu(180)}" cy="${ptToEmu(100)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="11" name="Embedded Excel"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(680)}" y="${ptToEmu(380)}"/><a:ext cx="${ptToEmu(180)}" cy="${ptToEmu(100)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj name="Worksheet"/></a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  baseZip['ppt/slides/_rels/slide1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/video" Target="../media/video1.mp4"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/sla" TargetMode="External"/>
  <Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`);

  baseZip['ppt/charts/_rels/chart1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/workbook1.xlsx"/>
</Relationships>`);

  // Slide 2: UNTOUCHED SLIDE with bespoke XML comment, whitespace, & extension block
  const untouchedSlide2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- DO NOT MUTATE THIS UNTOUCHED SLIDE -->
<p:sld   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Immutable Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Immutable Core Tenets</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId val="294817481"/></p:ext></p:extLst>
</p:sld>`;
  baseZip['ppt/slides/slide2.xml'] = enc.encode(untouchedSlide2Xml);
  baseZip['ppt/slides/_rels/slide2.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`);

  // Slides 3..20 for 20-page batch editing
  const sldIdEntries: string[] = [
    '    <p:sldId id="256" r:id="rId101"/>',
    '    <p:sldId id="257" r:id="rId102"/>',
  ];
  const presSlideRels: string[] = [
    '  <Relationship Id="rId101" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>',
    '  <Relationship Id="rId102" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/>',
  ];
  const slideCtOverrides: string[] = [
    '  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>',
    '  <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>',
  ];

  for (let n = 3; n <= 20; n += 1) {
    const sldId = 255 + n;
    const rId = `rId${100 + n}`;
    sldIdEntries.push(`    <p:sldId id="${sldId}" r:id="${rId}"/>`);
    presSlideRels.push(
      `  <Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`,
    );
    slideCtOverrides.push(
      `  <Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    );

    baseZip[`ppt/slides/slide${n}.xml`] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title ${n}"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(36)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Regional Scorecard #${n}</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`);
    baseZip[`ppt/slides/_rels/slide${n}.xml.rels`] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`);
  }

  baseZip['ppt/presentation.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
${sldIdEntries.join('\n')}
  </p:sldIdLst>
  <p:sldSz cx="${ptToEmu(960)}" cy="${ptToEmu(540)}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`);

  baseZip['ppt/_rels/presentation.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
${presSlideRels.join('\n')}
</Relationships>`);

  baseZip['[Content_Types].xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Default Extension="mp4" ContentType="video/mp4"/>
  <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>
  <Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>
  <Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
  <Override PartName="/ppt/diagrams/data1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"/>
  <Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
${slideCtOverrides.join('\n')}
</Types>`);

  return zipSync(baseZip, { level: 6 });
}

describe('Byte-for-byte lossless OPC preservation, inheritance, group affine math & 20-page batch edit', () => {
  it('evaluates Theme + Master/Layout inheritance, group global pt coordinates, speaker notes, and UNSUPPORTED types', () => {
    const inBytes = buildEnterprise20SlideFixturePptx();
    const integrity = verifyPptxBytesIntegrity(inBytes);
    expect(integrity.valid).toBe(true);
    expect(integrity.slideCount).toBe(20);

    const snap = parsePptxToSnapshot(inBytes, 'enterprise_20p');
    expect(snap.presentation.theme?.name).toBe('Enterprise Brand');
    expect(snap.presentation.theme?.colors.dk1).toBe('#111827');
    expect(snap.presentation.theme?.colors.accent1).toBe('#2563EB');
    expect(snap.presentation.theme?.majorFont).toBe('Space Grotesk');
    expect(snap.presentation.theme?.majorEaFont).toBe('PingFang SC');

    const s0 = snap.presentation.slides[0]!;
    expect(s0.id).toBe('p256');
    expect(s0.layoutName).toBe('Executive_Gradient');
    expect(s0.backgroundToken).toBe('gradient(#1E293B->#0F172A)');
    expect(s0.hasNotes).toBe(true);
    // sldNum placeholder "1" MUST be excluded!
    expect(s0.notesText).toBe('Key takeaway for board review');

    // Title placeholder inherited bounds (48,32 864x52) & 30pt Space Grotesk + lumMod/lumOff color from Layout!
    const titleShape = s0.elements[0]!;
    expect(titleShape.kind).toBe('SHAPE');
    if (titleShape.kind === 'SHAPE') {
      expect(titleShape.id).toBe('p256_s2');
      expect(titleShape.placeholderRole).toBe('TITLE');
      expect({ left: titleShape.left, top: titleShape.top, width: titleShape.width, height: titleShape.height }).toEqual({
        left: 48,
        top: 32,
        width: 864,
        height: 52,
      });
      expect(titleShape.fontSizePt).toBe(30);
      expect(titleShape.fontFamily).toBe('Space Grotesk');
      expect(titleShape.contentAlignment).toBe('MIDDLE');
      expect(titleShape.textColorHex).not.toBe('#2563EB'); // lumMod=60%, lumOff=40% lightened tint
    }

    // Group [p256_g5]: G=(100,200 300x200), chOff=(10,20), chExt=(150,100) -> sx=2, sy=2
    // Child [p256_s6]: raw=(20,30 100x50) -> global X = 100 + (20-10)*2 = 120, Y = 200 + (30-20)*2 = 220, W = 200, H = 100
    const grp = s0.elements.find((e) => e.id === 'p256_g5');
    expect(grp?.kind).toBe('GROUP');
    if (grp?.kind === 'GROUP') {
      const card = grp.children[0]!;
      expect(card.kind).toBe('SHAPE');
      if (card.kind === 'SHAPE') {
        expect(card.id).toBe('p256_s6');
        expect({ left: card.left, top: card.top, width: card.width, height: card.height }).toEqual({
          left: 120,
          top: 220,
          width: 200,
          height: 100,
        });
        expect(card.hasLink).toBe(true);
        expect(card.hasFormula).toBe(true);
      }

      const croppedPic = grp.children[1]!;
      expect(croppedPic.kind).toBe('IMAGE');
      if (croppedPic.kind === 'IMAGE') {
        expect(croppedPic.isCropped).toBe(true);
        expect(croppedPic.altTitle).toBe('Cropped Badge');
      }
    }

    // UNSUPPORTED classification
    const unsupportedTypes = s0.elements
      .filter((e) => e.kind === 'UNSUPPORTED')
      .map((e) => (e.kind === 'UNSUPPORTED' ? e.nativeType : ''));
    expect(unsupportedTypes).toEqual(['SMARTART', 'CHART', 'VIDEO', 'OLE_OBJECT']);
  });

  it('preserves untouched slide2.xml, SmartArt data1.xml, Chart, and .xlsx 100% byte-for-byte after 20-page batch & rich Slide 1 edits', () => {
    const inBytes = buildEnterprise20SlideFixturePptx();
    const inUnzipped = unzipSync(inBytes);

    const replica = OoxmlWorkspaceReplica.fromPptxBytes(inBytes, 'lossless_edit');
    const app = createSlidesApp(replica);
    const prs = app.getActivePresentation();

    // 1. Cross-run & 20-page batch text replacement (touches slide1 + slides 3..20, leaves slide2 untouched!)
    const replacedCount = prs.replaceAllText('FY2025', 'FY2026');
    expect(replacedCount).toBe(19); // Slide 1 (split across <a:r> "FY20" + "25") + Slides 3..20 (18 slides)

    // 2. Partial <a:r> getRange rich-text split on slide1 Metric Box [p256_s3] ("P99 Latency: 42ms")
    const s0 = prs.getSlides()[0]!;
    const metricShape = s0.getPageElementById('p256_s3')!.asShape();
    metricShape
      .getText()
      .getRange(13, 17) // "42ms"
      .getTextStyle()
      .setFontSize(28)
      .setBold(true)
      .setForegroundColor('#059669');

    // 3. Resize & reposition child shape INSIDE 2x-scaled <p:grpSp> using global pt coordinates!
    // Global target: left=140, top=240, width=240, height=120
    // Expected local EMU in 2x group (G=100,200 chOff=10,20 sx=2,sy=2): local pt = (10 + (140-100)/2 = 30, 20 + (240-200)/2 = 40, 120x60)
    const groupedCard = prs.getPageElementById('p256_s6')!.asShape();
    groupedCard.setLeft(140).setTop(240).setWidth(240).setHeight(120);

    // 4. Insert connector binding between p256_s3 and p256_s4 on slide1
    const peerBox = s0.getPageElementById('p256_s4')!.asShape();
    const linkLine = s0.insertLine(app.LineCategory.STRAIGHT, 328, 134, 420, 134);
    linkLine
      .setStartConnection(metricShape.getConnectionSites()[3]!)
      .setEndConnection(peerBox.getConnectionSites()[1]!)
      .setEndArrow(app.ArrowStyle.FILL_ARROW);

    // 5. Batch update title font size across slides 3..20 (indices 2..19), never touching slide 2 (index 1)!
    const allSlides = prs.getSlides();
    for (let idx = 2; idx < allSlides.length; idx += 1) {
      const title = allSlides[idx]!.getPlaceholder(app.PlaceholderType.TITLE)!.asShape();
      title.getText().getTextStyle().setFontSize(26);
    }

    const outBytes = replica.toPptxBytes();
    const outUnzipped = unzipSync(outBytes);

    // CRITICAL BYTE-FOR-BYTE LOSSLESS ASSERTIONS:
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/slides/slide2.xml']!),
        Buffer.from(outUnzipped['ppt/slides/slide2.xml']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/slides/_rels/slide2.xml.rels']!),
        Buffer.from(outUnzipped['ppt/slides/_rels/slide2.xml.rels']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/diagrams/data1.xml']!),
        Buffer.from(outUnzipped['ppt/diagrams/data1.xml']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/charts/chart1.xml']!),
        Buffer.from(outUnzipped['ppt/charts/chart1.xml']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/embeddings/workbook1.xlsx']!),
        Buffer.from(outUnzipped['ppt/embeddings/workbook1.xlsx']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/slideMasters/slideMaster1.xml']!),
        Buffer.from(outUnzipped['ppt/slideMasters/slideMaster1.xml']!),
      ),
    ).toBe(0);
    expect(
      Buffer.compare(
        Buffer.from(inUnzipped['ppt/notesSlides/notesSlide1.xml']!),
        Buffer.from(outUnzipped['ppt/notesSlides/notesSlide1.xml']!),
      ),
    ).toBe(0);

    // Full readback OPC integrity & semantic verification
    const report = verifyPptxBytesIntegrity(outBytes);
    expect(report.valid).toBe(true);
    expect(report.slideCount).toBe(20);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.duplicateShapeIds).toEqual([]);

    const reopened = OoxmlWorkspaceReplica.fromPptxBytes(outBytes);
    const tree = reopened.toSlideTree();

    const p0 = tree.pages[0]!;
    const p0Title = p0.elements[0]!;
    expect(p0Title.kind === 'SHAPE' && p0Title.text).toBe('FY2026 Architecture Overview');

    // Verify partial run split on p256_s3 ("P99 Latency: " @ 16pt, "42ms" @ 28pt bold #059669)
    const p0Metric = p0.elements.find((e) => e.id === 'p256_s3');
    expect(p0Metric?.kind).toBe('SHAPE');
    if (p0Metric?.kind === 'SHAPE') {
      expect(p0Metric.text).toBe('P99 Latency: 42ms');
      expect(p0Metric.style?.runs).toEqual([
        { start: 0, end: 13, fontSizePt: 16, colorHex: '#111827', fontFamily: 'Inter' },
        {
          start: 13,
          end: 17,
          fontSizePt: 28,
          bold: true,
          colorHex: '#059669',
          fontFamily: 'Inter',
        },
      ]);
    }

    // Verify inverse-mapped group child p256_s6 projects back to exact global (140,240 240x120) pt!
    const p0Grp = p0.elements.find((e) => e.id === 'p256_g5');
    expect(p0Grp?.kind).toBe('GROUP');
    if (p0Grp?.kind === 'GROUP') {
      const card = p0Grp.children.find((c) => c.id === 'p256_s6');
      expect(card?.bounds).toEqual({ x: 140, y: 240, w: 240, h: 120 });
    }

    // Verify connector binding on p0
    const p0Conn = p0.elements.find((e) => e.kind === 'LINE');
    expect(p0Conn?.kind).toBe('LINE');
    if (p0Conn?.kind === 'LINE') {
      expect(p0Conn.connector).toEqual({
        fromElementId: 'p256_s3',
        fromSite: 3,
        toElementId: 'p256_s4',
        toSite: 1,
      });
      expect(p0Conn.arrow).toBe('end');
    }

    // Verify slide 20 (index 19) batch edit took effect
    const p19Title = tree.pages[19]?.elements[0];
    expect(p19Title?.kind).toBe('SHAPE');
    if (p19Title?.kind === 'SHAPE') {
      expect(p19Title.text).toBe('FY2026 Regional Scorecard #20');
      expect(p19Title.fontSizePt).toBe(26);
    }
  });
});
