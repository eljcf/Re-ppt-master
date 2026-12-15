import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { unzipSync, zipSync, zlibSync } from 'fflate';
import { afterEach, describe, expect, it } from 'vitest';
import {
  computeCenterCropSrcRect,
  createBlankPptxBytes,
  OpcPackage,
  OoxmlDocumentAdapter,
  OoxmlWorkspaceReplica,
  ptToEmu,
  sniffImageDimensions,
  TRANSPARENT_1X1_PNG_BYTES,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { createSlidesApp } from '@re-ppt-master/script-api';
import { formatSlideTree } from '@re-ppt-master/slidetree';

const enc = new TextEncoder();
const dec = new TextDecoder();
const tempDirs: string[] = [];

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 're-ppt-phase2-ooxml-'));
  tempDirs.push(dir);
  return dir;
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true });
  }
});

function crc32(buf: Uint8Array): number {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    crc ^= buf[i]!;
    for (let bit = 0; bit < 8; bit += 1) {
      crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
    }
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function makePngChunk(typeAscii: string, data: Uint8Array): Uint8Array {
  const chunk = new Uint8Array(4 + 4 + data.length + 4);
  const view = new DataView(chunk.buffer);
  view.setUint32(0, data.length, false);
  for (let i = 0; i < 4; i += 1) {
    chunk[4 + i] = typeAscii.charCodeAt(i);
  }
  chunk.set(data, 8);
  const crcVal = crc32(chunk.subarray(4, 8 + data.length));
  view.setUint32(8 + data.length, crcVal, false);
  return chunk;
}

/** Builds a valid, standards-compliant RGBA PNG binary of exact `width x height` pixels. */
function buildRealPngBytes(width: number, height: number): Uint8Array<ArrayBuffer> {
  const signature = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = new Uint8Array(13);
  const ihdrView = new DataView(ihdr.buffer);
  ihdrView.setUint32(0, width, false);
  ihdrView.setUint32(4, height, false);
  ihdr[8] = 8; // 8-bit depth
  ihdr[9] = 6; // RGBA color type
  ihdr[10] = 0;
  ihdr[11] = 0;
  ihdr[12] = 0;

  // Minimal 1-byte filter per scanline + RGBA pixels compressed via zlib
  const rowStride = 1 + width * 4;
  const rawScanlines = new Uint8Array(height * rowStride);
  for (let y = 0; y < height; y += 1) {
    rawScanlines[y * rowStride] = 0; // Filter type 0 (None)
    for (let x = 0; x < width; x += 1) {
      const px = y * rowStride + 1 + x * 4;
      rawScanlines[px] = 0x25;
      rawScanlines[px + 1] = 0x63;
      rawScanlines[px + 2] = 0xeb;
      rawScanlines[px + 3] = 0xff;
    }
  }
  const compressed = zlibSync(rawScanlines, { level: 1 });

  const ihdrChunk = makePngChunk('IHDR', ihdr);
  const idatChunk = makePngChunk('IDAT', compressed);
  const iendChunk = makePngChunk('IEND', new Uint8Array(0));

  const out = new Uint8Array(
    signature.length + ihdrChunk.length + idatChunk.length + iendChunk.length,
  );
  let pos = 0;
  for (const part of [signature, ihdrChunk, idatChunk, iendChunk]) {
    out.set(part, pos);
    pos += part.length;
  }
  return out;
}

/** Builds a valid JPEG header stream with APP0 + SOF0/SOF2 marker encoding `width x height`. */
function buildSyntheticJpegBytes(
  width: number,
  height: number,
  sofMarker = 0xc0,
): Uint8Array {
  return new Uint8Array([
    0xff,
    0xd8, // SOI
    0xff,
    0xe0, // APP0
    0x00,
    0x10, // len = 16
    0x4a,
    0x46,
    0x49,
    0x46,
    0x00,
    0x01,
    0x01,
    0x00,
    0x00,
    0x01,
    0x00,
    0x01,
    0x00,
    0x00,
    0xff,
    0xff, // extra fill 0xFF byte before SOFn
    sofMarker, // SOF0 / SOF1 / SOF2
    0x00,
    0x0b, // len = 11
    0x08, // 8-bit precision
    (height >> 8) & 0xff,
    height & 0xff, // Y = height (BE)
    (width >> 8) & 0xff,
    width & 0xff, // X = width (BE)
    0x01,
    0x01,
    0x11,
    0x00,
    0xff,
    0xd9, // EOI
  ]);
}

function buildSyntheticGifBytes(width: number, height: number): Uint8Array {
  return new Uint8Array([
    0x47,
    0x49,
    0x46,
    0x38,
    0x39,
    0x61, // GIF89a
    width & 0xff,
    (width >> 8) & 0xff,
    height & 0xff,
    (height >> 8) & 0xff,
    0x00,
    0x00,
    0x00,
    0x3b,
  ]);
}

function buildSyntheticWebpVp8Bytes(width: number, height: number): Uint8Array {
  return new Uint8Array([
    0x52,
    0x49,
    0x46,
    0x46, // RIFF
    0x16,
    0x00,
    0x00,
    0x00,
    0x57,
    0x45,
    0x42,
    0x50, // WEBP
    0x56,
    0x50,
    0x38,
    0x20, // 'VP8 '
    0x0a,
    0x00,
    0x00,
    0x00,
    0x90,
    0x01,
    0x00, // 3-byte frame tag
    0x9d,
    0x01,
    0x2a, // VP8 start code
    width & 0xff,
    (width >> 8) & 0x3f,
    height & 0xff,
    (height >> 8) & 0x3f,
  ]);
}

function buildSyntheticWebpVp8LBytes(width: number, height: number): Uint8Array {
  const packed = (((width - 1) & 0x3fff) | (((height - 1) & 0x3fff) << 14)) >>> 0;
  return new Uint8Array([
    0x52,
    0x49,
    0x46,
    0x46,
    0x11,
    0x00,
    0x00,
    0x00,
    0x57,
    0x45,
    0x42,
    0x50,
    0x56,
    0x50,
    0x38,
    0x4c, // 'VP8L'
    0x05,
    0x00,
    0x00,
    0x00,
    0x2f, // VP8L signature
    packed & 0xff,
    (packed >>> 8) & 0xff,
    (packed >>> 16) & 0xff,
    (packed >>> 24) & 0xff,
  ]);
}

function buildSyntheticWebpVp8XBytes(width: number, height: number): Uint8Array {
  const wMinus1 = width - 1;
  const hMinus1 = height - 1;
  return new Uint8Array([
    0x52,
    0x49,
    0x46,
    0x46,
    0x16,
    0x00,
    0x00,
    0x00,
    0x57,
    0x45,
    0x42,
    0x50,
    0x56,
    0x50,
    0x38,
    0x58, // 'VP8X'
    0x0a,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00,
    0x00, // flags + 3 reserved
    wMinus1 & 0xff,
    (wMinus1 >>> 8) & 0xff,
    (wMinus1 >>> 16) & 0xff,
    hMinus1 & 0xff,
    (hMinus1 >>> 8) & 0xff,
    (hMinus1 >>> 16) & 0xff,
  ]);
}

/**
 * Builds a single-slide `.pptx` containing a stylized 200x200pt `<p:pic>` sandwiched between two shapes
 * to test Z-order, `roundRect` geometry, `rot="5400000"` (90 deg), `descr` Alt Text, hyperlink, border, shadow,
 * and `<p:timing>` `<p:spTgt spid="3"/>` animation preservation during `Image.replace`.
 */
function buildHeroImageSlideFixturePptx(): Uint8Array {
  const zip = unzipSync(createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Hero Image Deck' }));

  zip['ppt/media/image1.png'] = TRANSPARENT_1X1_PNG_BYTES;
  zip['ppt/slides/slide1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Backplate"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(80)}" y="${ptToEmu(80)}"/><a:ext cx="${ptToEmu(240)}" cy="${ptToEmu(240)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Back Layer</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="3" name="Hero Picture" descr="Original Hero Alt" title="Hero Hover Title">
            <a:hlinkClick r:id="rId3"/>
          </p:cNvPr>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rId2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm rot="5400000">
            <a:off x="${ptToEmu(100)}" y="${ptToEmu(100)}"/>
            <a:ext cx="${ptToEmu(200)}" cy="${ptToEmu(200)}"/>
          </a:xfrm>
          <a:prstGeom prst="roundRect">
            <a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst>
          </a:prstGeom>
          <a:ln w="19050"><a:solidFill><a:srgbClr val="38BDF8"/></a:solidFill></a:ln>
          <a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="5400000"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw></a:effectLst>
        </p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Overlay Badge"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(240)}" y="${ptToEmu(90)}"/><a:ext cx="${ptToEmu(80)}" cy="${ptToEmu(28)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>LIVE</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:timing>
    <p:tnLst>
      <p:par>
        <p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">
          <p:childTnLst>
            <p:animEffect transition="in" filter="fade">
              <p:cBhvr>
                <p:cTn id="2" dur="500"/>
                <p:tgtEl><p:spTgt spid="3"/></p:tgtEl>
              </p:cBhvr>
            </p:animEffect>
          </p:childTnLst>
        </p:cTn>
      </p:par>
    </p:tnLst>
  </p:timing>
</p:sld>`);

  zip['ppt/slides/_rels/slide1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/hero" TargetMode="External"/>
</Relationships>`);

  zip['ppt/presentation.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId6"/></p:sldIdLst>
  <p:sldSz cx="${ptToEmu(960)}" cy="${ptToEmu(540)}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`);

  zip['ppt/_rels/presentation.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`);

  const ctText = dec.decode(zip['[Content_Types].xml']!);
  zip['[Content_Types].xml'] = enc.encode(
    ctText.replace(
      '</Types>',
      '  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>\n</Types>',
    ),
  );

  return zipSync(zip, { level: 6 });
}

/**
 * Builds a Track-B compiled `.pptx` (matching `compiler-svg` / `svg_to_pptx` output) containing:
 * - Custom brand theme (`ppt/theme/theme1.xml` named `"Anthropic Editorial"`)
 * - Slide 1:
 *   - `<p:graphicFrame>` Chart referencing `ppt/charts/chart1.xml` -> `ppt/embeddings/workbook1.xlsx`
 *   - `<p:sp>` Office Math (OMML) formula shape (`<a14:m><m:oMathPara><m:oMath>...</m:oMath></m:oMathPara></a14:m>`)
 *   - `<p:pic>` referencing `ppt/media/image1.png`
 *   - `<p:graphicFrame>` native `<a:tbl>` 2x2 table
 *   - `ppt/notesSlides/notesSlide1.xml` speaker notes
 */
function buildSyntheticCompiledTrackBPptx(): Uint8Array {
  const zip = unzipSync(createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Compiled Track-B' }));

  zip['ppt/theme/theme1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Anthropic Editorial">
  <a:themeElements>
    <a:clrScheme name="Anthropic">
      <a:dk1><a:srgbClr val="141413"/></a:dk1>
      <a:lt1><a:srgbClr val="FAF9F5"/></a:lt1>
      <a:dk2><a:srgbClr val="3D3D3A"/></a:dk2>
      <a:lt2><a:srgbClr val="F0EEE6"/></a:lt2>
      <a:accent1><a:srgbClr val="D97757"/></a:accent1>
      <a:accent2><a:srgbClr val="6A9BCC"/></a:accent2>
      <a:accent3><a:srgbClr val="788C5D"/></a:accent3>
      <a:accent4><a:srgbClr val="B08D57"/></a:accent4>
      <a:accent5><a:srgbClr val="8C6D8E"/></a:accent5>
      <a:accent6><a:srgbClr val="C45B4B"/></a:accent6>
      <a:hlink><a:srgbClr val="D97757"/></a:hlink>
      <a:folHlink><a:srgbClr val="8C6D8E"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="AnthropicFonts">
      <a:majorFont><a:latin typeface="Copernicus"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Styrene B"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`);

  zip['ppt/charts/chart1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart><c:title><c:tx><c:v>Throughput Trend</c:v></c:tx></c:title></c:chart>
  <c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>
</c:chartSpace>`);

  zip['ppt/charts/_rels/chart1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/workbook1.xlsx"/>
</Relationships>`);

  zip['ppt/embeddings/workbook1.xlsx'] = new Uint8Array([
    0x50, 0x4b, 0x03, 0x04, 0xca, 0xfe, 0xba, 0xbe, 0x20, 0x26,
  ]);
  zip['ppt/media/image1.png'] = buildRealPngBytes(120, 120);

  zip['ppt/notesSlides/notesSlide1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Compiled speaker notes from DeckBuilder</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`);

  zip['ppt/notesSlides/_rels/notesSlide1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/>
</Relationships>`);

  zip['ppt/slides/slide1.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:graphicFrame>
        <p:nvGraphicFramePr>
          <p:cNvPr id="2" name="Q1 Revenue Chart"/>
          <p:cNvGraphicFramePr/>
          <p:nvPr/>
        </p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(120)}"/><a:ext cx="${ptToEmu(420)}" cy="${ptToEmu(280)}"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
            <c:chart r:id="rId2"/>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Attention Formula"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(500)}" y="${ptToEmu(120)}"/><a:ext cx="${ptToEmu(380)}" cy="${ptToEmu(80)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a14:m>
              <m:oMathPara>
                <m:oMath>
                  <m:r><m:t>Attention(Q,K,V)=softmax(QK^T)V</m:t></m:r>
                </m:oMath>
              </m:oMathPara>
            </a14:m>
          </a:p>
        </p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr><p:cNvPr id="4" name="Brand Seal" descr="Anthropic Seal"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId3"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(840)}" y="${ptToEmu(36)}"/><a:ext cx="${ptToEmu(64)}" cy="${ptToEmu(64)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="5" name="Summary Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(500)}" y="${ptToEmu(230)}"/><a:ext cx="${ptToEmu(380)}" cy="${ptToEmu(120)}"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1"/>
              <a:tblGrid><a:gridCol w="${ptToEmu(190)}"/><a:gridCol w="${ptToEmu(190)}"/></a:tblGrid>
              <a:tr h="${ptToEmu(60)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Metric</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Delta</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="${ptToEmu(60)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Tokens</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>-68%</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`);

  zip['ppt/slides/_rels/slide1.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>`);

  zip['ppt/presentation.xml'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst><p:sldId id="256" r:id="rId6"/></p:sldIdLst>
  <p:sldSz cx="${ptToEmu(960)}" cy="${ptToEmu(540)}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`);

  zip['ppt/_rels/presentation.xml.rels'] = enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
  <Relationship Id="rId6" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`);

  const ctText = dec.decode(zip['[Content_Types].xml']!);
  zip['[Content_Types].xml'] = enc.encode(
    ctText.replace(
      '</Types>',
      [
        '  <Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
        '  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>',
        '  <Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
        '  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>',
        '</Types>',
      ].join('\n'),
    ),
  );

  return zipSync(zip, { level: 6 });
}

describe('Phase 2 · Intrinsic Image Sniffing, Lossless Image.replace Center-Crop, Merged Table DOM & PPTX Grafting', () => {
  it('sniffs intrinsic dimensions across PNG, JPEG (SOF0/SOF2), GIF, WebP (VP8/VP8L/VP8X), and SVG, and computes exact <a:srcRect> center-crop', () => {
    expect(sniffImageDimensions(buildRealPngBytes(800, 400))).toEqual({ width: 800, height: 400 });
    expect(sniffImageDimensions(buildSyntheticJpegBytes(600, 1200, 0xc0))).toEqual({
      width: 600,
      height: 1200,
    });
    expect(sniffImageDimensions(buildSyntheticJpegBytes(1440, 900, 0xc2))).toEqual({
      width: 1440,
      height: 900,
    });
    expect(sniffImageDimensions(buildSyntheticGifBytes(320, 240))).toEqual({
      width: 320,
      height: 240,
    });
    expect(sniffImageDimensions(buildSyntheticWebpVp8Bytes(640, 360))).toEqual({
      width: 640,
      height: 360,
    });
    expect(sniffImageDimensions(buildSyntheticWebpVp8LBytes(500, 250))).toEqual({
      width: 500,
      height: 250,
    });
    expect(sniffImageDimensions(buildSyntheticWebpVp8XBytes(1920, 1080))).toEqual({
      width: 1920,
      height: 1080,
    });
    expect(
      sniffImageDimensions(
        enc.encode('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1280 720"><rect width="1280" height="720"/></svg>'),
      ),
    ).toEqual({ width: 1280, height: 720 });

    // Center-crop math: 800x400 (2:1) -> 200x200 (1:1) => 25% left + 25% right
    expect(computeCenterCropSrcRect(800, 400, 200, 200)).toEqual({
      l: 25000,
      t: 0,
      r: 25000,
      b: 0,
    });
    // 400x800 (1:2) -> 200x200 (1:1) => 25% top + 25% bottom
    expect(computeCenterCropSrcRect(400, 800, 200, 200)).toEqual({
      l: 0,
      t: 25000,
      r: 0,
      b: 25000,
    });
    // Matching aspect ratio => 0 crop
    expect(computeCenterCropSrcRect(800, 400, 400, 200)).toEqual({
      l: 0,
      t: 0,
      r: 0,
      b: 0,
    });
  });

  it('replaces 800x400 wide PNG in-place into 200x200 <p:pic> with l="25000" r="25000" center-crop while 100% preserving Z-order, roundRect, rot, descr, hyperlink, and <p:timing> spid', () => {
    const fixtureBytes = buildHeroImageSlideFixturePptx();
    expect(verifyPptxBytesIntegrity(fixtureBytes).valid).toBe(true);

    const widePngBytes = buildRealPngBytes(800, 400);
    const widePngDataUri = `data:image/png;base64,${Buffer.from(widePngBytes).toString('base64')}`;

    const replica = OoxmlWorkspaceReplica.fromPptxBytes(fixtureBytes, 'phase2_hero_replace');
    const app = createSlidesApp(replica);
    const slide = app.getActivePresentation().getSlides()[0]!;

    // Before replacement: [Backplate, Hero Picture, Overlay Badge]
    expect(slide.getPageElements().map((e) => e.getObjectId())).toEqual([
      'p256_s2',
      'p256_s3',
      'p256_s4',
    ]);

    const heroImg = slide.getPageElementById('p256_s3')!.asImage();
    heroImg.replace(widePngDataUri, true);

    const outBytes = replica.toPptxBytes();
    const integrity = verifyPptxBytesIntegrity(outBytes);
    expect(integrity.valid).toBe(true);
    expect(integrity.danglingRelationshipIds).toEqual([]);
    expect(integrity.duplicateShapeIds).toEqual([]);
    expect(integrity.malformedXmlParts).toEqual([]);
    expect(integrity.missingContentTypeParts).toEqual([]);

    // Inspect serialized slide1.xml DOM & package parts
    const outPkg = OpcPackage.fromPptxBytes(outBytes);
    // Orphan initial ppt/media/image1.png had ref-count drop to 0 and was cleaned up; new media is ppt/media/image2.png (or image1.png)
    const mediaParts = outPkg.listPartUris().filter((u) => u.startsWith('ppt/media/'));
    expect(mediaParts).toHaveLength(1);
    expect(Buffer.compare(Buffer.from(outPkg.getRawBytes(mediaParts[0]!)!), Buffer.from(widePngBytes))).toBe(0);

    const slideDoc = outPkg.readXmlDom('ppt/slides/slide1.xml');
    const slideXmlText = dec.decode(outPkg.getRawBytes('ppt/slides/slide1.xml')!);

    // Verify exact <a:srcRect l="25000" r="25000"/> center-crop and ECMA-376 <p:blipFill> child sequence (blip -> srcRect -> stretch)
    expect(slideXmlText).toContain('l="25000"');
    expect(slideXmlText).toContain('r="25000"');
    const blipIdx = slideXmlText.indexOf('<a:blip ');
    const srcRectIdx = slideXmlText.indexOf('<a:srcRect ');
    const stretchIdx = slideXmlText.indexOf('<a:stretch>');
    expect(blipIdx).toBeGreaterThan(0);
    expect(srcRectIdx).toBeGreaterThan(blipIdx);
    expect(stretchIdx).toBeGreaterThan(srcRectIdx);

    // Verify 100% preservation of Z-order (still sandwiched between id="2" and id="4"), cNvPr descr/title/hlinkClick, roundRect, rot, border, shadow, and <p:timing> spid="3"!
    expect(slideXmlText).toContain('descr="Original Hero Alt"');
    expect(slideXmlText).toContain('title="Hero Hover Title"');
    expect(slideXmlText).toContain('hlinkClick');
    expect(slideXmlText).toContain('rot="5400000"');
    expect(slideXmlText).toContain('prst="roundRect"');
    expect(slideXmlText).toContain('fmla="val 16667"');
    expect(slideXmlText).toContain('val="38BDF8"');
    expect(slideXmlText).toContain('outerShdw');
    expect(slideXmlText).toContain('<p:spTgt spid="3"/>');
    void slideDoc;

    // Verify SlideTree projection & formatting includes [crop], [link], rot=90, alt="Original Hero Alt", and exact Z-order
    const reopenedTree = OoxmlWorkspaceReplica.fromPptxBytes(outBytes).toSlideTree();
    expect(reopenedTree.pages[0]?.elements.map((e) => e.id)).toEqual([
      'p256_s2',
      'p256_s3',
      'p256_s4',
    ]);
    const treeText = formatSlideTree(reopenedTree);
    expect(treeText).toContain(
      'IMAGE [p256_s3] (100,100 200x200) rot=90 [crop] [link] alt="Original Hero Alt"',
    );

    // Also verify ref-count > 0 safety: if Slide 1 is duplicated -> Slide 2 shares the media part;
    // replacing Slide 1's image again must NOT delete the media part still used by Slide 2!
    const sharedReplica = OoxmlWorkspaceReplica.fromPptxBytes(outBytes, 'shared_media_check');
    const sharedApp = createSlidesApp(sharedReplica);
    const s0 = sharedApp.getActivePresentation().getSlides()[0]!;
    s0.duplicate();
    const nextPngBytes = buildRealPngBytes(400, 400);
    const nextPngUri = `data:image/png;base64,${Buffer.from(nextPngBytes).toString('base64')}`;
    s0.getPageElementById('p256_s3')!.asImage().replace(nextPngUri, true);
    const sharedOutBytes = sharedReplica.toPptxBytes();
    const sharedIntegrity = verifyPptxBytesIntegrity(sharedOutBytes);
    expect(sharedIntegrity.valid).toBe(true);
    expect(sharedIntegrity.danglingRelationshipIds).toEqual([]);
    const sharedMediaParts = OpcPackage.fromPptxBytes(sharedOutBytes)
      .listPartUris()
      .filter((u) => u.startsWith('ppt/media/'));
    expect(sharedMediaParts).toHaveLength(2);
  });

  it('resolves media in strict priority order: data URI -> internal package URI -> resourceResolver -> local disk path, and clears srcRect when cropToFit=false', () => {
    const dir = makeTempDir();
    const diskWebpPath = join(dir, 'banner.webp');
    writeFileSync(diskWebpPath, buildSyntheticWebpVp8XBytes(900, 300)); // 3:1 wide WebP

    const tallJpegBytes = buildSyntheticJpegBytes(400, 800); // 1:2 tall JPEG
    const fixtureBytes = buildHeroImageSlideFixturePptx();

    // 1. resourceResolver priority test (tall 1:2 JPEG into 200x200 frame -> t="25000" b="25000")
    const resolverCalls: string[] = [];
    const replica = OoxmlWorkspaceReplica.fromPptxBytes(fixtureBytes, 'resolver_test', {
      resourceResolver: (uri) => {
        resolverCalls.push(uri);
        if (uri === 'assets/portrait.jpg') {
          return tallJpegBytes;
        }
        throw new Error(`Disallowed asset: ${uri}`);
      },
    });

    const app = createSlidesApp(replica);
    const slide = app.getActivePresentation().getSlides()[0]!;
    const heroImg = slide.getPageElementById('p256_s3')!.asImage();
    heroImg.replace('assets/portrait.jpg', true);
    expect(resolverCalls).toEqual(['assets/portrait.jpg']);

    const afterTallBytes = replica.toPptxBytes();
    expect(verifyPptxBytesIntegrity(afterTallBytes).valid).toBe(true);
    const tallXml = dec.decode(
      OpcPackage.fromPptxBytes(afterTallBytes).getRawBytes('ppt/slides/slide1.xml')!,
    );
    expect(tallXml).toContain('t="25000"');
    expect(tallXml).toContain('b="25000"');

    // 2. cropToFit=false clears <a:srcRect>
    heroImg.replace('assets/portrait.jpg', false);
    const stretchedBytes = replica.toPptxBytes();
    expect(verifyPptxBytesIntegrity(stretchedBytes).valid).toBe(true);
    const stretchedXml = dec.decode(
      OpcPackage.fromPptxBytes(stretchedBytes).getRawBytes('ppt/slides/slide1.xml')!,
    );
    expect(stretchedXml).not.toContain('srcRect');
    expect(formatSlideTree(OoxmlWorkspaceReplica.fromPptxBytes(stretchedBytes).toSlideTree())).not.toContain(
      '[crop]',
    );

    // 3. Direct OoxmlDocumentAdapter local disk WebP resolution (when no resourceResolver is set)
    replica.setResourceResolver(undefined);
    heroImg.replace(diskWebpPath, true);
    const webpDeckBytes = replica.toPptxBytes();
    const webpReport = verifyPptxBytesIntegrity(webpDeckBytes);
    expect(webpReport.valid).toBe(true);
    const webpSlideXml = dec.decode(
      OpcPackage.fromPptxBytes(webpDeckBytes).getRawBytes('ppt/slides/slide1.xml')!,
    );
    // 900x300 (3:1) into 200x200 (1:1) => ((1 - 1/3) / 2) * 100000 = 33333
    expect(webpSlideXml).toContain('l="33333"');
    expect(webpSlideXml).toContain('r="33333"');
  });

  it('executes Table insertRow/removeRow/insertColumn/removeColumn, horizontal & vertical mergeCells, and setFillColor preserving cell borders and --fields table topology', async () => {
    const dir = makeTempDir();
    const outPath = join(dir, 'phase2-table.pptx');
    const adapter = new OoxmlDocumentAdapter();

    const replica = OoxmlWorkspaceReplica.fromPptxBytes(
      createBlankPptxBytes({ widthPt: 960, heightPt: 540 }),
      'phase2_table',
    );
    const app = createSlidesApp(replica);
    const slide = app.getActivePresentation().appendSlide();

    // Start 3x3 at (640,180 252x144) -> row height 48pt each, col width 84pt each
    const tbl = slide.insertTable(3, 3, 640, 180, 252, 144);

    // Inject explicit cell borders (<a:lnL>, <a:lnB>) on [0,0] via W3C DOM before setFillColor to prove TCPR_CHILD_ORDER keeps borders intact!
    const pkgBefore = replica.getOpcPackage()!;
    const slide1DocBefore = pkgBefore.getMutableXmlDom('ppt/slides/slide1.xml');
    const firstTcPr = slide1DocBefore.getElementsByTagName('a:tcPr').item(0)!;
    const nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    for (const borderTag of ['lnL', 'lnB']) {
      const lnEl = slide1DocBefore.createElementNS(nsA, `a:${borderTag}`);
      lnEl.setAttribute('w', '12700');
      const sfEl = slide1DocBefore.createElementNS(nsA, 'a:solidFill');
      const clrEl = slide1DocBefore.createElementNS(nsA, 'a:srgbClr');
      clrEl.setAttribute('val', 'CBD5E1');
      sfEl.appendChild(clrEl);
      lnEl.appendChild(sfEl);
      firstTcPr.appendChild(lnEl);
    }

    // Exercise structural edits:
    // 1. Insert temp row at index 1 -> 4 rows, then remove temp row at index 1 -> 3 rows, then append row -> 4 rows!
    tbl.insertRow(1);
    tbl.removeRow(1);
    tbl.appendRow(); // Now 4 rows (each 48pt => total height 192pt)

    // 2. Insert temp column at index 1 -> 4 cols (rescaled to sum 252pt), then remove temp column at index 1 -> 3 cols (rescaled back to [84,84,84] = 252pt)!
    tbl.insertColumn(1);
    expect(replica.toSlideTree().pages[0]?.elements[0]?.bounds.w).toBe(252);
    tbl.removeColumn(1);

    // 3. Merge header row [0,0..2] (1x3) + vertical group cell [1..2, 0] (2x1), style & populate text
    const head00 = tbl.mergeCells(0, 0, 1, 3);
    head00.setFillColor('#1E293B');
    head00
      .getText()
      .setText('核心子系统性能基准对比')
      .getTextStyle()
      .setForegroundColor('#FFFFFF')
      .setBold(true);

    const vHead10 = tbl.mergeCells(1, 0, 2, 1);
    vHead10.setFillColor('#F1F5F9');
    vHead10.getText().setText('在线计算集群');

    tbl.getCell(1, 1).getText().setText('120k QPS');
    tbl.getCell(1, 2).getText().setText('99.99%');
    tbl.getCell(2, 1).getText().setText('45k QPS');
    tbl.getCell(2, 2).getText().setText('99.95%');
    tbl.getCell(3, 0).getText().setText('向量检索层');
    tbl.getCell(3, 1).getText().setText('85k QPS');
    tbl.getCell(3, 2).getText().setText('99.98%');

    // Also add a second 2x2 merged table to test interior cell vMerge="1" hMerge="1" ECMA-376 attributes
    const tbl2d = slide.insertTable(2, 2, 48, 180, 200, 96);
    tbl2d.getCell(0, 1).getText().setText('stale slave text');
    tbl2d.getCell(1, 1).getText().setText('stale interior text');
    tbl2d.mergeCells(0, 0, 2, 2).getText().setText('2x2 Block');

    // Save to disk & verify OPC readback
    const report = await adapter.saveAndVerifyReadback(outPath, replica);
    expect(report.valid).toBe(true);
    expect(report.danglingRelationshipIds).toEqual([]);
    expect(report.malformedXmlParts).toEqual([]);

    // Reopen from disk and verify SlideTree & `--fields table` formatting
    const loadedSnap = await adapter.loadSnapshot(outPath);
    const reopenedReplica = adapter.createReplica(loadedSnap);
    const reopenedTree = reopenedReplica.toSlideTree();

    const defaultTreeOut = formatSlideTree(reopenedTree);
    expect(defaultTreeOut).toContain('TABLE [p256_s2] 4x3 (640,180 252x192) [merged]');

    const tableFieldsOut = formatSlideTree(reopenedTree, {
      elementIds: ['p256_s2'],
      fields: ['table'],
    });
    expect(tableFieldsOut).toContain('p256_s2 TABLE 4x3 (640,180 252x192) cols=[84,84,84] rows=[48,48,48,48]');
    expect(tableFieldsOut).toContain(
      '[0,0] span=1x3 fill=#1E293B color=#FFFFFF bold "核心子系统性能基准对比"',
    );
    expect(tableFieldsOut).toContain('[0,1] ->[0,0]');
    expect(tableFieldsOut).toContain('[0,2] ->[0,0]');
    expect(tableFieldsOut).toContain('[1,0] span=2x1 fill=#F1F5F9 "在线计算集群"');
    expect(tableFieldsOut).toContain('[2,0] ->[1,0]');
    expect(tableFieldsOut).toContain('[3,0] "向量检索层" | [3,1] "85k QPS" | [3,2] "99.98%"');

    // Verify raw OOXML ECMA-376 attributes & <a:tcPr> border-before-solidFill sequence
    const reopenedPkg = reopenedReplica.getOpcPackage()!;
    const rawSlideXml = dec.decode(reopenedPkg.getRawBytes('ppt/slides/slide1.xml')!);
    expect(rawSlideXml).toContain('gridSpan="3"');
    expect(rawSlideXml).toContain('rowSpan="2"');
    expect(rawSlideXml).toContain('hMerge="1"');
    expect(rawSlideXml).toContain('vMerge="1"');
    expect(rawSlideXml).not.toContain('stale slave text');
    expect(rawSlideXml).not.toContain('stale interior text');

    // lnL & lnB borders must appear BEFORE <a:solidFill><a:srgbClr val="1E293B"/> inside [0,0]'s <a:tcPr>
    const lnBPos = rawSlideXml.indexOf('<a:lnB ');
    const cellFillPos = rawSlideXml.indexOf('val="1E293B"');
    expect(lnBPos).toBeGreaterThan(0);
    expect(cellFillPos).toBeGreaterThan(lnBPos);
  });

  it('grafts Track-B compiled slides (graftCompiledSlides) and shape fragments (graftCompiledShapesIntoSlide) with transitive Chart + .xlsx + OMML formula + media and 100% OPC integrity', () => {
    const compiledBytes = buildSyntheticCompiledTrackBPptx();
    expect(verifyPptxBytesIntegrity(compiledBytes).valid).toBe(true);

    // Part A: graftCompiledSlides onto a blank deck with placeholder replacement & theme adoption
    const blankReplica = OoxmlWorkspaceReplica.fromPptxBytes(
      createBlankPptxBytes({ widthPt: 960, heightPt: 540 }),
      'hybrid_deck_slides',
    );
    const appA = createSlidesApp(blankReplica);
    const placeholderSlide = appA.getActivePresentation().appendSlide(); // p256
    placeholderSlide.setSkipped(true);

    const graftedSlideIds = blankReplica.graftCompiledSlides(compiledBytes, {
      targetSlideIds: [placeholderSlide.getObjectId()],
      adoptThemeIfBlank: true,
    });
    expect(graftedSlideIds).toEqual(['p256']);

    const graftedDeckBytes = blankReplica.toPptxBytes();
    const deckIntegrity = verifyPptxBytesIntegrity(graftedDeckBytes);
    expect(deckIntegrity.valid).toBe(true);
    expect(deckIntegrity.slideCount).toBe(1);
    expect(deckIntegrity.danglingRelationshipIds).toEqual([]);
    expect(deckIntegrity.duplicateShapeIds).toEqual([]);
    expect(deckIntegrity.malformedXmlParts).toEqual([]);
    expect(deckIntegrity.missingContentTypeParts).toEqual([]);

    const graftedPkg = OpcPackage.fromPptxBytes(graftedDeckBytes);
    expect(graftedPkg.hasPart('ppt/charts/chart_g1.xml')).toBe(true);
    expect(graftedPkg.hasPart('ppt/embeddings/workbook_g1.xlsx')).toBe(true);
    expect(graftedPkg.hasPart('ppt/media/media_g1.png')).toBe(true);

    const liveTreeA = blankReplica.toSlideTree();
    expect(liveTreeA.theme?.name).toBe('Anthropic Editorial');
    expect(liveTreeA.pages[0]?.isHidden).toBe(true);
    expect(liveTreeA.pages[0]?.hasNotes).toBe(true);
    expect(liveTreeA.pages[0]?.notesText).toBe('Compiled speaker notes from DeckBuilder');

    const treeTextA = formatSlideTree(liveTreeA);
    expect(treeTextA).toContain('UNSUPPORTED(CHART) [p256_s2]');
    expect(treeTextA).toContain(
      'SHAPE [p256_s3] (500,120 380x80) [formula] "Attention(Q,K,V)=softmax(QK^T)V"',
    );
    expect(treeTextA).toContain('IMAGE [p256_s4] (840,36 64x64) alt="Anthropic Seal"');
    expect(treeTextA).toContain('TABLE [p256_s5] 2x2 (500,230 380x120) "Metric|Delta"');

    // Second sequential graftCompiledSlides call onto the same replica must allocate collision-free chart_g2.xml & workbook_g2.xlsx!
    const secondGraftedIds = blankReplica.graftCompiledSlides(compiledBytes);
    expect(secondGraftedIds).toEqual(['p257']);
    const twoSlideBytes = blankReplica.toPptxBytes();
    expect(verifyPptxBytesIntegrity(twoSlideBytes).valid).toBe(true);
    const twoSlidePkg = OpcPackage.fromPptxBytes(twoSlideBytes);
    expect(twoSlidePkg.hasPart('ppt/charts/chart_g2.xml')).toBe(true);
    expect(twoSlidePkg.hasPart('ppt/embeddings/workbook_g2.xlsx')).toBe(true);

    // Part B: graftCompiledShapesIntoSlide onto an active Track-A slide with existing shapes & placeholder cleanup
    const hybridReplica = OoxmlWorkspaceReplica.fromPptxBytes(
      createBlankPptxBytes({ widthPt: 960, heightPt: 540 }),
      'hybrid_fragment_graft',
    );
    const appB = createSlidesApp(hybridReplica);
    const trackASlide = appB.getActivePresentation().appendSlide();
    trackASlide.insertTextBox('Track-A Native Header', 48, 36, 600, 48);
    const tempFragPlaceholder = trackASlide.insertShape('RECTANGLE', 48, 120, 832, 280);
    tempFragPlaceholder.getText().setText('[SVG_DRAWINGML_FRAGMENT]');

    const graftedElementIds = hybridReplica.graftCompiledShapesIntoSlide(
      trackASlide.getObjectId(),
      compiledBytes,
      {
        sourceSlideIndex: 0,
        removePlaceholderElementId: tempFragPlaceholder.getObjectId(),
      },
    );
    expect(graftedElementIds).toHaveLength(4);

    const hybridBytes = hybridReplica.toPptxBytes();
    const hybridIntegrity = verifyPptxBytesIntegrity(hybridBytes);
    expect(hybridIntegrity.valid).toBe(true);
    expect(hybridIntegrity.danglingRelationshipIds).toEqual([]);
    expect(hybridIntegrity.duplicateShapeIds).toEqual([]);
    expect(hybridIntegrity.malformedXmlParts).toEqual([]);
    expect(hybridIntegrity.missingContentTypeParts).toEqual([]);

    const hybridTreeText = formatSlideTree(hybridReplica.toSlideTree());
    expect(hybridTreeText).toContain('"Track-A Native Header"');
    expect(hybridTreeText).not.toContain('[SVG_DRAWINGML_FRAGMENT]');
    expect(hybridTreeText).toContain('UNSUPPORTED(CHART)');
    expect(hybridTreeText).toContain('[formula] "Attention(Q,K,V)=softmax(QK^T)V"');
    expect(hybridTreeText).toContain('alt="Anthropic Seal"');
    expect(hybridTreeText).toContain('TABLE');
  });
});
