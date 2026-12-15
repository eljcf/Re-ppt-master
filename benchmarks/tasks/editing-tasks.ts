import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { deflateSync } from 'node:zlib';
import {
  buildChartWorkbookXlsxBytes,
  createBlankPptxBytes,
  OpcPackage,
  OoxmlWorkspaceReplica,
  parsePptxToSnapshot,
  projectToSlideTree,
  ptToEmu,
  readWorksheetFromXlsxBytes,
  verifyPptxBytesIntegrity,
} from '@re-ppt-master/adapter-ooxml';
import { formatSlideTree, type SlideTreePresentationNode } from '@re-ppt-master/slidetree';
import type { BenchmarkTaskDefinition } from './contracts.js';

const enc = new TextEncoder();
const dec = new TextDecoder();

export interface FallbackOpDescriptor {
  readonly kind: 'fallback_op';
  readonly operation:
    | 'update_slide_transition'
    | 'update_chart_data'
    | 'update_smartart_text'
    | 'extract_media'
    | 'export_slide_previews';
  readonly params: Record<string, unknown>;
  /** When true, runner injects a fresh per-task `outputDir` inside `params`. */
  readonly needsOutputDirParam?: boolean;
}

export interface EditingFixtureSnapshot {
  readonly pptxBytes: Uint8Array;
  readonly rawParts: ReadonlyMap<string, Uint8Array>;
  readonly slideCount: number;
  readonly workDir: string;
  readonly swapImagePath: string;
  readonly slideTree: SlideTreePresentationNode;
}

export interface EditingTaskVerifyContext {
  readonly workDir: string;
  readonly outputDir?: string;
  readonly toolResponseText?: string;
}

export interface EditingBenchmarkTask extends BenchmarkTaskDefinition {
  readonly category: 'editing';
  readonly script: string | FallbackOpDescriptor;
  readonly expectedTurns: number;
  readonly expectedTempFiles: 0;
  /** Optional `inspect_deck` args simulating realistic Agent inspection. */
  readonly inspectArgs?: {
    readonly pages?: string;
    readonly fields?: readonly string[];
  };
  /** Optional `search_api` query executed in parallel when looking up long-tail / fallback APIs. */
  readonly lookupQuery?: string;
  /** Real upstream `workflows/edit-native-pptx.md` baseline turn count. */
  readonly baselineTurns: number;
  /** Number of serial Python CLI invocations required by upstream roundtrip workflow. */
  readonly baselinePythonSubprocesses: number;
  /** Number of slide SVGs opened/written in upstream workflow. */
  readonly baselineSlidesEdited: number;
  /** Realistic upstream visual/editability baseline score (accounts for roundtrip lossy cliffs). */
  readonly baselineVisualScore: number;
  /** OPC parts that MUST remain 100% byte-for-byte identical after this task runs. */
  readonly untouchedPartsToVerify: readonly string[];
  readonly verify: (
    pptxBytes: Uint8Array,
    beforeSnapshot: EditingFixtureSnapshot,
    ctx?: EditingTaskVerifyContext,
  ) => void;
}

export interface RichEditingFixtureResult {
  readonly pptxPath: string;
  readonly pptxBytes: Uint8Array;
  readonly swapImagePath: string;
  readonly snapshot: EditingFixtureSnapshot;
}

function assertCondition(condition: boolean, message: string): void {
  if (!condition) {
    throw new Error(`Editing task verification failed: ${message}`);
  }
}

function assertByteExactPart(
  afterPkg: OpcPackage,
  beforeSnapshot: EditingFixtureSnapshot,
  partUri: string,
): void {
  const before = beforeSnapshot.rawParts.get(partUri);
  const after = afterPkg.getRawBytes(partUri);
  assertCondition(before !== undefined, `Before snapshot missing part "${partUri}"`);
  assertCondition(after !== undefined, `After PPTX missing untouched part "${partUri}"`);
  assertCondition(
    Buffer.compare(Buffer.from(before!), Buffer.from(after!)) === 0,
    `Untouched part "${partUri}" was modified (expected 100% byte-exact passthrough)`,
  );
}

function assertOpcHealthy(pptxBytes: Uint8Array, expectedSlideCount?: number): void {
  const report = verifyPptxBytesIntegrity(pptxBytes);
  assertCondition(
    report.valid,
    `OPC integrity failed: malformed=[${report.malformedXmlParts.join(',')}], missingCT=[${report.missingContentTypeParts.join(',')}], danglingRels=[${report.danglingRelationshipIds.join(',')}], dupIds=[${report.duplicateShapeIds.join(',')}]`,
  );
  if (expectedSlideCount !== undefined) {
    assertCondition(
      report.slideCount === expectedSlideCount,
      `Expected ${expectedSlideCount} slides, got ${report.slideCount}`,
    );
  }
}

function crc32(buf: Uint8Array): number {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i += 1) {
    c ^= buf[i]!;
    for (let k = 0; k < 8; k += 1) {
      c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    }
  }
  return (c ^ 0xffffffff) >>> 0;
}

function makeSolidRgbPng(width: number, height: number, rgb: [number, number, number]): Uint8Array {
  const sig = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]);
  const makeChunk = (type: string, data: Buffer): Buffer => {
    const len = Buffer.alloc(4);
    len.writeUInt32BE(data.length, 0);
    const typeBuf = Buffer.from(type, 'ascii');
    const crcBuf = Buffer.alloc(4);
    crcBuf.writeUInt32BE(crc32(Buffer.concat([typeBuf, data])), 0);
    return Buffer.concat([len, typeBuf, data, crcBuf]);
  };
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;
  ihdr[9] = 2;
  const rowLen = 1 + width * 3;
  const raw = Buffer.alloc(rowLen * height);
  for (let y = 0; y < height; y += 1) {
    const start = y * rowLen;
    raw[start] = 0;
    for (let x = 0; x < width; x += 1) {
      const p = start + 1 + x * 3;
      raw[p] = rgb[0];
      raw[p + 1] = rgb[1];
      raw[p + 2] = rgb[2];
    }
  }
  const idat = deflateSync(raw, { level: 1 });
  return new Uint8Array(
    Buffer.concat([sig, makeChunk('IHDR', ihdr), makeChunk('IDAT', idat), makeChunk('IEND', Buffer.alloc(0))]),
  );
}

function buildNativeColumnChartXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <c:chart>
    <c:title>
      <c:tx>
        <c:rich>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:t>FY2025 Quarterly Revenue (M)</a:t></a:r></a:p>
        </c:rich>
      </c:tx>
      <c:overlay val="0"/>
    </c:title>
    <c:plotArea>
      <c:layout/>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx><c:strRef><c:f>Sheet1!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Actual</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Sheet1!$B$2:$B$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt><c:pt idx="2"><c:v>25</c:v></c:pt><c:pt idx="3"><c:v>31</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:ser>
          <c:idx val="1"/>
          <c:order val="1"/>
          <c:tx><c:strRef><c:f>Sheet1!$C$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Plan</c:v></c:pt></c:strCache></c:strRef></c:tx>
          <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Sheet1!$C$2:$C$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>16</c:v></c:pt><c:pt idx="2"><c:v>22</c:v></c:pt><c:pt idx="3"><c:v>28</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
        <c:axId val="1001"/>
        <c:axId val="1002"/>
      </c:barChart>
      <c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx>
      <c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx>
    </c:plotArea>
  </c:chart>
  <c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>
</c:chartSpace>`;
}

/**
 * Deterministically builds a rich 20-slide enterprise `.pptx` fixture inside `workDir`
 * containing:
 * - Custom brand theme + Layout title placeholder
 * - Slide 1: Split-run title, metric & peer shapes, 2x-scaled `<p:grpSp>` group with 2 children, SmartArt diagram, speaker notes
 * - Slide 2: Untouched canary slide with custom XML comment & `<p:extLst>`
 * - Slide 3: Stylized 200x200 `<p:pic>` sandwiched between backplate & overlay with `roundRect`, `rot`, Alt Text, and `<p:timing>` animation
 * - Slide 4: Native 4x3 `<a:tbl>` SLA table
 * - Slide 5: Native `<c:chartSpace>` column chart synced with real embedded `.xlsx` workbook
 * - Slide 6: Multi-paragraph list & layout refactor slide
 * - Slide 7: Pre-hidden (`show="0"`) appendix slide
 * - Slides 8..20: Enterprise regional scorecards (with Slide 10 marked as secondary untouched canary)
 *
 * Also stages `swap_wide_2to1.png` (800x400 RGB PNG) in `workDir` for `Image.replace(..., true)`.
 */
export function createRichEditingFixturePptx(workDir: string): RichEditingFixtureResult {
  mkdirSync(workDir, { recursive: true });
  const swapImagePath = join(workDir, 'swap_wide_2to1.png');
  writeFileSync(swapImagePath, makeSolidRgbPng(800, 400, [217, 119, 87]));

  const pkg = OpcPackage.fromPptxBytes(
    createBlankPptxBytes({ widthPt: 960, heightPt: 540, title: 'Enterprise 20-Slide Benchmark Deck' }),
  );

  // Custom theme
  pkg.setBinaryPart(
    'ppt/theme/theme1.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Enterprise Benchmark">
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
      <a:majorFont><a:latin typeface="Space Grotesk"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Inter"/><a:ea typeface="PingFang SC"/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`),
  );

  // SlideLayout1 with inherited title placeholder
  pkg.setBinaryPart(
    'ppt/slideLayouts/slideLayout1.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="titleAndBody" preserve="1">
  <p:cSld name="Executive_Clean">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(52)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="2400" b="1"><a:solidFill><a:srgbClr val="111827"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`),
  );

  // SmartArt diagram part
  pkg.setBinaryPart(
    'ppt/diagrams/data1.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- SMARTART CANARY COMMENT -->
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="1" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2025 Legacy Ingest</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="2" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2025 Manual Export</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="3" type="node"><dgm:t><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>2025 Static Review</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
</dgm:dataModel>`),
  );

  // Native Chart + embedded real .xlsx workbook
  pkg.setBinaryPart('ppt/charts/chart1.xml', enc.encode(buildNativeColumnChartXml()));
  pkg.setBinaryPart(
    'ppt/charts/_rels/chart1.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/workbook1.xlsx"/>
</Relationships>`),
  );
  pkg.setBinaryPart(
    'ppt/embeddings/workbook1.xlsx',
    buildChartWorkbookXlsxBytes({
      categories: ['Q1', 'Q2', 'Q3', 'Q4'],
      series: [
        { name: 'Actual', values: [12, 18, 25, 31] },
        { name: 'Plan', values: [10, 16, 22, 28] },
      ],
    }),
  );

  // Embedded media asset (100x100 RGB PNG)
  pkg.setBinaryPart('ppt/media/image1.png', makeSolidRgbPng(100, 100, [37, 99, 235]));

  // Speaker Notes for Slide 1
  pkg.setBinaryPart(
    'ppt/notesSlides/notesSlide1.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Original slide 1 presenter notes</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Slide Number"/><p:cNvSpPr/><p:nvPr><p:ph type="sldNum" idx="10"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{11111111-2222-3333-4444-555555555555}" type="slidenum"><a:t>1</a:t></a:fld></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`),
  );
  pkg.setBinaryPart(
    'ppt/notesSlides/_rels/notesSlide1.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide1.xml"/>
</Relationships>`),
  );

  // Slide 1 (p256): Split-run title, metric & peer boxes, 2x-scaled group, SmartArt, notes
  pkg.setBinaryPart(
    'ppt/slides/slide1.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" b="1"/><a:t>FY20</a:t></a:r><a:r><a:rPr lang="en-US" b="1"/><a:t>25 Platform Architecture Review</a:t></a:r></a:p></p:txBody>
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
        <p:nvGrpSpPr><p:cNvPr id="5" name="Scaled Cluster Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr><a:xfrm><a:off x="${ptToEmu(100)}" y="${ptToEmu(200)}"/><a:ext cx="${ptToEmu(300)}" cy="${ptToEmu(200)}"/><a:chOff x="${ptToEmu(10)}" y="${ptToEmu(20)}"/><a:chExt cx="${ptToEmu(150)}" cy="${ptToEmu(100)}"/></a:xfrm></p:grpSpPr>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="6" name="Cluster Alpha"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${ptToEmu(20)}" y="${ptToEmu(30)}"/><a:ext cx="${ptToEmu(80)}" cy="${ptToEmu(40)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cluster Alpha</a:t></a:r></a:p></p:txBody>
        </p:sp>
        <p:sp>
          <p:nvSpPr><p:cNvPr id="7" name="Cluster Beta"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="${ptToEmu(45)}" y="${ptToEmu(55)}"/><a:ext cx="${ptToEmu(80)}" cy="${ptToEmu(35)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></p:spPr>
          <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Cluster Beta</a:t></a:r></a:p></p:txBody>
        </p:sp>
      </p:grpSp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="8" name="SmartArt Diagram"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(460)}" y="${ptToEmu(200)}"/><a:ext cx="${ptToEmu(420)}" cy="${ptToEmu(220)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide1.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData" Target="../diagrams/data1.xml"/>
</Relationships>`),
  );

  // Slide 2 (p257): Untouched canary slide with bespoke XML comment & extLst
  pkg.setBinaryPart(
    'ppt/slides/slide2.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- UNTOUCHED CANARY SLIDE 2 -->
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
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide2.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`),
  );

  // Slide 3 (p258): Stylized Hero Image sandwiched between backplate & overlay with animation
  pkg.setBinaryPart(
    'ppt/slides/slide3.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 3"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Visual Asset Showcase</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Back Layer"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(80)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(240)}" cy="${ptToEmu(240)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Back Layer</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="4" name="Hero Picture" descr="Hero Product Shot" title="Product Hero"/>
          <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr>
          <a:xfrm rot="5400000"><a:off x="${ptToEmu(100)}" y="${ptToEmu(130)}"/><a:ext cx="${ptToEmu(200)}" cy="${ptToEmu(200)}"/></a:xfrm>
          <a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 16667"/></a:avLst></a:prstGeom>
        </p:spPr>
      </p:pic>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="5" name="Overlay Badge"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(240)}" y="${ptToEmu(120)}"/><a:ext cx="${ptToEmu(80)}" cy="${ptToEmu(28)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>LIVE</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
  <p:timing>
    <p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="2" dur="500"/><p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par></p:tnLst>
  </p:timing>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide3.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>`),
  );

  // Slide 4 (p259): Native 4x3 <a:tbl> Table
  pkg.setBinaryPart(
    'ppt/slides/slide4.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 4"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Regional SLA Table</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="3" name="SLA Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(720)}" cy="${ptToEmu(220)}"/></p:xfrm>
        <a:graphic>
          <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblPr firstRow="1"/>
              <a:tblGrid><a:gridCol w="${ptToEmu(240)}"/><a:gridCol w="${ptToEmu(240)}"/><a:gridCol w="${ptToEmu(240)}"/></a:tblGrid>
              <a:tr h="${ptToEmu(55)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Metric</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Target</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Status</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="${ptToEmu(55)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Latency</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>&lt;50ms</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>PASS</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="${ptToEmu(55)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Uptime</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>99.99%</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>PASS</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
              <a:tr h="${ptToEmu(55)}">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Legacy</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>N/A</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>OLD</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData>
        </a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide4.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`),
  );

  // Slide 5 (p260): Native Chart + .xlsx Slide
  pkg.setBinaryPart(
    'ppt/slides/slide5.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<!-- CHART SLIDE 5 CANARY -->
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 5"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Quarterly Revenue Chart</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="3" name="Revenue Chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(60)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(620)}" cy="${ptToEmu(340)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId2"/></a:graphicData></a:graphic>
      </p:graphicFrame>
    </p:spTree>
  </p:cSld>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide5.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
</Relationships>`),
  );

  // Slide 6 (p261): Lists, Layout Refactor & Hybrid SVG Fragment slide
  pkg.setBinaryPart(
    'ppt/slides/slide6.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 6"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(600)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Engineering Priorities</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Bullet Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(400)}" cy="${ptToEmu(220)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Reduce P99 latency below 40ms</a:t></a:r></a:p><a:p><a:r><a:t>Eliminate temp script I/O</a:t></a:r></a:p><a:p><a:r><a:t>Guarantee byte-exact XML passthrough</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="4" name="Numbered Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(480)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(420)}" cy="${ptToEmu(220)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Phase 1: Core Engine</a:t></a:r></a:p><a:p><a:r><a:t>Phase 2: Dual Compiler</a:t></a:r></a:p><a:p><a:r><a:t>Phase 3: MCP and Benchmarks</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide6.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`),
  );

  // Slide 7 (p262): Pre-hidden (show="0") Appendix slide
  pkg.setBinaryPart(
    'ppt/slides/slide7.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" show="0">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 7"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Hidden Appendix</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`),
  );
  pkg.setBinaryPart(
    'ppt/slides/_rels/slide7.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`),
  );

  // Slides 8..20 (p263..p275): Enterprise Regional Scorecards
  for (let n = 8; n <= 20; n += 1) {
    const comment = n === 10 ? '\n<!-- UNTOUCHED CANARY SLIDE 10 -->' : '';
    pkg.setBinaryPart(
      `ppt/slides/slide${n}.xml`,
      enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>${comment}
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title ${n}"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(32)}"/><a:ext cx="${ptToEmu(864)}" cy="${ptToEmu(48)}"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="2400"/><a:t>FY2025 Regional Scorecard #${n}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="3" name="Summary ${n}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="${ptToEmu(48)}" y="${ptToEmu(110)}"/><a:ext cx="${ptToEmu(600)}" cy="${ptToEmu(48)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Q4 Metric Summary for Region #${n}</a:t></a:r></a:p></p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:sld>`),
    );
    pkg.setBinaryPart(
      `ppt/slides/_rels/slide${n}.xml.rels`,
      enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>`),
    );
  }

  // Register slides 1..20 in presentation.xml, presentation.xml.rels, and [Content_Types].xml
  const sldIdEntries: string[] = [];
  const presRels: string[] = [];
  const slideCtOverrides: string[] = [];
  for (let n = 1; n <= 20; n += 1) {
    const sldId = 255 + n;
    const rId = `rId${100 + n}`;
    sldIdEntries.push(`    <p:sldId id="${sldId}" r:id="${rId}"/>`);
    presRels.push(
      `  <Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`,
    );
    slideCtOverrides.push(
      `  <Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    );
  }

  pkg.setBinaryPart(
    'ppt/presentation.xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
${sldIdEntries.join('\n')}
  </p:sldIdLst>
  <p:sldSz cx="${ptToEmu(960)}" cy="${ptToEmu(540)}"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`),
  );

  pkg.setBinaryPart(
    'ppt/_rels/presentation.xml.rels',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
  <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>
${presRels.join('\n')}
</Relationships>`),
  );

  pkg.setBinaryPart(
    '[Content_Types].xml',
    enc.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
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
</Types>`),
  );

  const pptxBytes = pkg.toPptxBytes();
  assertOpcHealthy(pptxBytes, 20);

  const pptxPath = join(workDir, 'rich_editing_fixture_20slides.pptx');
  writeFileSync(pptxPath, pptxBytes);

  const reloadedPkg = OpcPackage.fromPptxBytes(pptxBytes);
  const rawParts = new Map<string, Uint8Array>();
  for (const uri of reloadedPkg.listPartUris()) {
    const bytes = reloadedPkg.getRawBytes(uri);
    if (bytes) {
      rawParts.set(uri, new Uint8Array(bytes));
    }
  }
  const snap = parsePptxToSnapshot(pptxBytes, pptxPath);
  const slideTree = projectToSlideTree(snap.presentation);

  return {
    pptxPath,
    pptxBytes,
    swapImagePath,
    snapshot: {
      pptxBytes,
      rawParts,
      slideCount: 20,
      workDir,
      swapImagePath,
      slideTree,
    },
  };
}

const DEFAULT_UNTOUCHED_CANARY_PARTS: readonly string[] = Object.freeze([
  'ppt/slides/slide2.xml',
  'ppt/diagrams/data1.xml',
  'ppt/charts/chart1.xml',
  'ppt/embeddings/workbook1.xlsx',
  'ppt/slideMasters/slideMaster1.xml',
]);

export const EDITING_BENCHMARK_TASKS: readonly EditingBenchmarkTask[] = Object.freeze([
  {
    id: 'E01',
    title: 'Global text replace across 20 slides',
    category: 'editing',
    prompt:
      'Replace every occurrence of "FY2025" with "FY2026" across the entire 20-slide enterprise deck without altering untouched slides or embedded SmartArt/charts.',
    script: `
      const count = SlidesApp.getActivePresentation().replaceAllText("FY2025", "FY2026");
      console.log("replaced=" + count);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0-2', fields: ['text'] },
    baselineTurns: 24,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 19,
    baselineVisualScore: 86,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const s0Title = tree.pages[0]?.elements[0];
      assertCondition(
        s0Title?.kind === 'SHAPE' && s0Title.text === 'FY2026 Platform Architecture Review',
        `Expected updated Slide 1 split-run title, got ${s0Title?.kind === 'SHAPE' ? s0Title.text : 'non-shape'}`,
      );
      const s19Title = tree.pages[19]?.elements[0];
      assertCondition(
        s19Title?.kind === 'SHAPE' && s19Title.text === 'FY2026 Regional Scorecard #20',
        `Expected updated Slide 20 title, got ${s19Title?.kind === 'SHAPE' ? s19Title.text : 'non-shape'}`,
      );
      for (const page of tree.pages) {
        for (const el of page.elements) {
          if (el.kind === 'SHAPE' && el.text) {
            assertCondition(!el.text.includes('FY2025'), `Residual FY2025 found on page ${page.pageIndex}`);
          }
        }
      }
    },
  },
  {
    id: 'E02',
    title: 'Batch title style update across 18 scorecard slides',
    category: 'editing',
    prompt:
      'Uniformly update all title placeholders on slides 3 through 20 to 28pt bold navy (#1E3A8A) while keeping slide 2 untouched.',
    script: `
      const slides = SlidesApp.getActivePresentation().getSlides();
      for (let i = 2; i < slides.length; i++) {
        const title = slides[i].getPlaceholder(SlidesApp.PlaceholderType.TITLE);
        if (title) {
          title.asShape().getText().getTextStyle().setFontSize(28).setBold(true).setForegroundColor("#1E3A8A");
        }
      }
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '2-4', fields: ['text', 'style'] },
    baselineTurns: 22,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 18,
    baselineVisualScore: 87,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      for (let i = 2; i < 20; i += 1) {
        const titleEl = tree.pages[i]?.elements[0];
        assertCondition(
          titleEl?.kind === 'SHAPE' &&
            titleEl.fontSizePt === 28 &&
            titleEl.style?.bold === true &&
            titleEl.style?.colorHex === '#1E3A8A',
          `Slide ${i + 1} title style mismatch`,
        );
      }
    },
  },
  {
    id: 'E03',
    title: '3-column dynamic KPI card layout refactor',
    category: 'editing',
    prompt:
      'Replace the two text columns on slide 6 with a 3-column dynamic KPI card grid computed in pt coordinates (99.98% Availability, 38ms P99 Latency, 2.8x Token Speedup).',
    script: `
      const s = SlidesApp.getActivePresentation().getSlides()[5];
      s.getPageElementById("p261_s3").remove();
      s.getPageElementById("p261_s4").remove();
      const kpis = [
        { val: "99.98%", label: "Availability", sub: "Global cluster SLA" },
        { val: "38ms", label: "P99 Latency", sub: "End-to-end p99" },
        { val: "2.8x", label: "Token Speedup", sub: "PTC inline scripts" },
      ];
      for (let i = 0; i < kpis.length; i++) {
        const x = 48 + i * 296;
        s.insertShape(SlidesApp.ShapeType.ROUND_RECTANGLE, x, 130, 272, 220)
          .setFillColor("#F8FAFC")
          .setContentAlignment(SlidesApp.ContentAlignment.MIDDLE);
        const box = s.insertTextBox(kpis[i].val + "\\n" + kpis[i].label + "\\n" + kpis[i].sub, x + 20, 156, 232, 168);
        box.getText().getRange(0, kpis[i].val.length).getTextStyle().setFontSize(34).setBold(true).setForegroundColor("#2563EB");
      }
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '5', fields: ['geo', 'text'] },
    baselineTurns: 12,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 88,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const s5 = tree.pages[5]!;
      const cards = s5.elements.filter(
        (e) => e.kind === 'SHAPE' && e.geometryType === 'ROUND_RECTANGLE' && e.bounds.w === 272,
      );
      assertCondition(cards.length === 3, `Expected 3 KPI ROUND_RECTANGLE cards, got ${cards.length}`);
      assertCondition(
        cards.map((c) => c.bounds.x).join(',') === '48,344,640',
        `Unexpected KPI card X positions: ${cards.map((c) => c.bounds.x).join(',')}`,
      );
      const allText = s5.elements.map((e) => (e.kind === 'SHAPE' ? (e.text ?? '') : '')).join(' ');
      assertCondition(
        allText.includes('99.98%') && allText.includes('38ms') && allText.includes('2.8x'),
        'Missing expected KPI metric values on slide 6',
      );
    },
  },
  {
    id: 'E04',
    title: 'Partial rich text getRange run splitting & styling',
    category: 'editing',
    prompt:
      'On slide 1, highlight only the metric value "42ms" inside "P99 Latency: 42ms" at 28pt bold emerald (#059669) while keeping the prefix label intact.',
    script: `
      const s0 = SlidesApp.getActivePresentation().getSlides()[0];
      const box = s0.getPageElementById("p256_s3").asShape();
      box.getText().getRange(13, 17).getTextStyle().setFontSize(28).setBold(true).setForegroundColor("#059669");
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0', fields: ['text', 'style'] },
    baselineTurns: 10,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 86,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const metric = tree.pages[0]?.elements.find((e) => e.id === 'p256_s3');
      assertCondition(metric?.kind === 'SHAPE', 'Metric shape p256_s3 missing');
      if (metric?.kind === 'SHAPE') {
        assertCondition(metric.text === 'P99 Latency: 42ms', `Text altered: ${metric.text}`);
        const runs = metric.style?.runs ?? [];
        const hi = runs.find((r) => r.start === 13 && r.end === 17);
        assertCondition(
          hi !== undefined && hi.fontSizePt === 28 && hi.bold === true && hi.colorHex === '#059669',
          `Expected split run [13,17] styled 28pt bold #059669, got ${JSON.stringify(runs)}`,
        );
      }
    },
  },
  {
    id: 'E05',
    title: 'Native bullet and numbered list presets',
    category: 'editing',
    prompt:
      'On slide 6, format the left priorities text box as a disc bullet list and the right roadmap text box as a numbered list.',
    script: `
      const s5 = SlidesApp.getActivePresentation().getSlides()[5];
      s5.getPageElementById("p261_s3").asShape().getText().getListStyle().applyListPreset(SlidesApp.ListPreset.DISC_CIRCLE_SQUARE);
      s5.getPageElementById("p261_s4").asShape().getText().getListStyle().applyListPreset(SlidesApp.ListPreset.DIGIT_ALPHA_ROMAN);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '5', fields: ['text'] },
    baselineTurns: 10,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 85,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide6Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide6.xml')!);
      assertCondition(slide6Xml.includes('buChar'), 'Missing native <a:buChar> bullet preset');
      assertCondition(slide6Xml.includes('buAutoNum'), 'Missing native <a:buAutoNum> numbered list preset');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const s5 = tree.pages[5]!;
      const b1 = s5.elements.find((e) => e.id === 'p261_s3');
      const b2 = s5.elements.find((e) => e.id === 'p261_s4');
      assertCondition(b1?.kind === 'SHAPE' && b1.isList === true, 'p261_s3 not projected as list');
      assertCondition(b2?.kind === 'SHAPE' && b2.isList === true, 'p261_s4 not projected as list');
    },
  },
  {
    id: 'E06',
    title: 'Connector line with ConnectionSite binding & arrowhead',
    category: 'editing',
    prompt:
      'On slide 1, insert a blue 2pt straight connector line bound from the right edge of Metric Box (p256_s3) to the left edge of Peer Box (p256_s4) with a filled end arrowhead.',
    script: `
      const s0 = SlidesApp.getActivePresentation().getSlides()[0];
      const src = s0.getPageElementById("p256_s3").asShape();
      const dst = s0.getPageElementById("p256_s4").asShape();
      const conn = s0.insertLine(SlidesApp.LineCategory.STRAIGHT, 328, 134, 420, 134);
      conn.setStartConnection(src.getConnectionSites()[3])
          .setEndConnection(dst.getConnectionSites()[1])
          .setStrokeColor("#2563EB")
          .setWeight(2)
          .setEndArrow(SlidesApp.ArrowStyle.FILL_ARROW);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0', fields: ['geo'] },
    baselineTurns: 11,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 84,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide1Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide1.xml')!);
      assertCondition(slide1Xml.includes('stCxn') && slide1Xml.includes('endCxn'), 'Missing <a:stCxn>/<a:endCxn>');
      assertCondition(slide1Xml.includes('tailEnd'), 'Missing <a:tailEnd> arrowhead');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const line = tree.pages[0]?.elements.find((e) => e.kind === 'LINE');
      assertCondition(
        line?.kind === 'LINE' &&
          line.connector?.fromElementId === 'p256_s3' &&
          line.connector?.toElementId === 'p256_s4' &&
          line.arrow === 'end',
        `Connector binding not reflected in SlideTree: ${JSON.stringify(line)}`,
      );
    },
  },
  {
    id: 'E07',
    title: 'In-place Image.replace center-crop preserving Z-order & Alt Text',
    category: 'editing',
    prompt:
      'Replace the hero image (p258_s4) on slide 3 with swap_wide_2to1.png using center-crop so Z-order, rounded corner geometry, rotation, Alt Text, and animation target stay intact.',
    script: `
      const s2 = SlidesApp.getActivePresentation().getSlides()[2];
      s2.getPageElementById("p258_s4").asImage().replace("swap_wide_2to1.png", true);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '2', fields: ['geo'] },
    baselineTurns: 11,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 85,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide3Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide3.xml')!);
      assertCondition(slide3Xml.includes('l="25000"') && slide3Xml.includes('r="25000"'), 'Missing 25% center-crop srcRect');
      assertCondition(slide3Xml.includes('descr="Hero Product Shot"'), 'Alt Text descr lost');
      assertCondition(slide3Xml.includes('prst="roundRect"'), 'Rounded corner clip geometry lost');
      assertCondition(slide3Xml.includes('rot="5400000"'), 'Rotation attribute lost');
      assertCondition(slide3Xml.includes('<p:spTgt spid="4"/>'), 'Animation spid="4" binding lost');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const ids = tree.pages[2]?.elements.map((e) => e.id) ?? [];
      assertCondition(
        ids.join(',') === 'p258_s2,p258_s3,p258_s4,p258_s5',
        `Z-order changed: ${ids.join(',')}`,
      );
    },
  },
  {
    id: 'E08',
    title: 'Native Table appendRow, removeRow & header cell fill',
    category: 'editing',
    prompt:
      'On slide 4 native SLA table, remove the obsolete Legacy row (row 3), append a new Throughput row ("Throughput", "12k RPS", "PASS"), and style header row 0 with #0F172A fill and bold white text.',
    script: `
      const s3 = SlidesApp.getActivePresentation().getSlides()[3];
      const tbl = s3.getTables()[0];
      tbl.removeRow(3);
      const newRow = tbl.appendRow();
      newRow.getCell(0).getText().setText("Throughput");
      newRow.getCell(1).getText().setText("12k RPS");
      newRow.getCell(2).getText().setText("PASS");
      for (let c = 0; c < tbl.getNumColumns(); c++) {
        const cell = tbl.getCell(0, c);
        cell.setFillColor("#0F172A").getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
      }
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '3', fields: ['table'] },
    baselineTurns: 12,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 81, // upstream loses complex tables on rebuilt cliff
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide4Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide4.xml')!);
      assertCondition(slide4Xml.includes('<a:tbl>'), 'Native <a:tbl> lost');
      assertCondition(slide4Xml.includes('0F172A'), 'Header fill #0F172A missing');
      assertCondition(slide4Xml.includes('Throughput') && slide4Xml.includes('12k RPS'), 'Appended row text missing');
      assertCondition(!slide4Xml.includes('>Legacy<'), 'Removed row text still present');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const tbl = tree.pages[3]?.elements.find((e) => e.kind === 'TABLE');
      assertCondition(tbl?.kind === 'TABLE' && tbl.rows === 4 && tbl.columns === 3, 'Table dimensions mismatch');
    },
  },
  {
    id: 'E09',
    title: 'Merged table cell guard (mergeCells + head cell edit)',
    category: 'editing',
    prompt:
      'On slide 4 native SLA table, merge header row 0 across all 3 columns into a consolidated banner ("FY2026 Consolidated SLA Matrix") and iterate cells safely skipping merged slave cells.',
    script: `
      const s3 = SlidesApp.getActivePresentation().getSlides()[3];
      const tbl = s3.getTables()[0];
      const head = tbl.mergeCells(0, 0, 1, 3);
      head.setFillColor("#1E293B").getText().setText("FY2026 Consolidated SLA Matrix");
      head.getText().getTextStyle().setBold(true).setForegroundColor("#FFFFFF");
      let visitedMutable = 0;
      let skippedSlaves = 0;
      for (let r = 0; r < tbl.getNumRows(); r++) {
        for (let c = 0; c < tbl.getNumColumns(); c++) {
          const cell = tbl.getCell(r, c);
          if (cell.isMergedSlave()) {
            skippedSlaves++;
            continue;
          }
          visitedMutable++;
        }
      }
      console.log("mutable=" + visitedMutable + ",slaves=" + skippedSlaves);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '3', fields: ['table'] },
    baselineTurns: 13,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 79,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide4Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide4.xml')!);
      assertCondition(slide4Xml.includes('gridSpan="3"'), 'Missing gridSpan="3" on merged head cell');
      assertCondition(slide4Xml.includes('hMerge="1"'), 'Missing hMerge="1" on merged slave cells');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const tableSlice = formatSlideTree(tree, { pageIndices: [3], fields: ['table'] });
      assertCondition(tableSlice.includes('span=1x3'), 'SlideTree table slice missing span=1x3');
      assertCondition(tableSlice.includes('->[0,0]'), 'SlideTree table slice missing slave pointer ->[0,0]');
      assertCondition(
        tableSlice.includes('FY2026 Consolidated SLA Matrix'),
        'Merged head cell title missing in SlideTree',
      );
    },
  },
  {
    id: 'E10',
    title: 'Slide duplicate, move, and remove',
    category: 'editing',
    prompt:
      'Duplicate slide 8, move the duplicate to position 3 (index 2), rename its title to "Duplicated Priority Scorecard", and remove slide 20.',
    script: `
      const prs = SlidesApp.getActivePresentation();
      const slides = prs.getSlides();
      const dup = slides[7].duplicate();
      dup.move(2);
      dup.replaceAllText("FY2025 Regional Scorecard #8", "Duplicated Priority Scorecard");
      slides[19].remove();
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0-2,7,19', fields: ['text'] },
    baselineTurns: 14,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 3,
    baselineVisualScore: 84, // upstream drops sections/custom shows on page_plan reorder
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const p2Title = tree.pages[2]?.elements[0];
      assertCondition(
        p2Title?.kind === 'SHAPE' && p2Title.text === 'Duplicated Priority Scorecard',
        `Expected moved duplicate at index 2, got ${p2Title?.kind === 'SHAPE' ? p2Title.text : 'non-shape'}`,
      );
      const lastTitle = tree.pages[19]?.elements[0];
      assertCondition(
        lastTitle?.kind === 'SHAPE' && !lastTitle.text?.includes('#20'),
        'Slide 20 was not removed',
      );
    },
  },
  {
    id: 'E11',
    title: 'Hidden and skipped slide toggle',
    category: 'editing',
    prompt: 'Unhide slide 7 (index 6) and mark slide 8 (index 7) as hidden/skipped.',
    script: `
      const slides = SlidesApp.getActivePresentation().getSlides();
      slides[6].setSkipped(false);
      slides[7].setSkipped(true);
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '6-7' },
    baselineTurns: 9,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 2,
    baselineVisualScore: 88,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const s7Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide7.xml')!);
      const s8Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide8.xml')!);
      assertCondition(!s7Xml.includes('show="0"'), 'Slide 7 still has show="0"');
      assertCondition(s8Xml.includes('show="0"'), 'Slide 8 missing show="0"');
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      assertCondition(!tree.pages[6]?.isHidden, 'Slide 7 still marked hidden in SlideTree');
      assertCondition(tree.pages[7]?.isHidden === true, 'Slide 8 not marked hidden in SlideTree');
    },
  },
  {
    id: 'E12',
    title: 'Speaker notes update on existing & newly noted slides',
    category: 'editing',
    prompt:
      'Update speaker notes on slide 1 to "Updated FY2026 executive talking points" and add new speaker notes on slide 4 ("Walk through SLA table rows").',
    script: `
      const slides = SlidesApp.getActivePresentation().getSlides();
      slides[0].getNotesPage().getSpeakerNotesShape().getText().setText("Updated FY2026 executive talking points");
      slides[3].getNotesPage().getSpeakerNotesShape().getText().setText("Walk through SLA table rows");
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0,3', fields: ['notes'] },
    baselineTurns: 10,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 2,
    baselineVisualScore: 88,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      assertCondition(
        tree.pages[0]?.notesText === 'Updated FY2026 executive talking points',
        `Slide 1 notes mismatch: ${tree.pages[0]?.notesText}`,
      );
      assertCondition(
        tree.pages[3]?.notesText === 'Walk through SLA table rows',
        `Slide 4 notes mismatch: ${tree.pages[3]?.notesText}`,
      );
    },
  },
  {
    id: 'E13',
    title: 'Group children inspection & global pt coordinate alignment',
    category: 'editing',
    prompt:
      'Inspect the 2x-scaled group on slide 1 and vertically align its child cluster cards to global x=120pt, width=220pt, height=70pt stacked at y=210pt and y=300pt.',
    script: `
      const s0 = SlidesApp.getActivePresentation().getSlides()[0];
      const grp = s0.getGroups()[0];
      const children = grp.getChildren();
      for (let i = 0; i < children.length; i++) {
        children[i].setLeft(120).setTop(210 + i * 90).setWidth(220).setHeight(70);
      }
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0', fields: ['geo'] },
    baselineTurns: 11,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 84,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const grp = tree.pages[0]?.elements.find((e) => e.id === 'p256_g5');
      assertCondition(grp?.kind === 'GROUP' && grp.children.length === 2, 'Expected 2 children in p256_g5');
      if (grp?.kind === 'GROUP') {
        const c0 = grp.children[0]!.bounds;
        const c1 = grp.children[1]!.bounds;
        assertCondition(
          c0.x === 120 && c0.y === 210 && c0.w === 220 && c0.h === 70,
          `Child 0 misaligned: ${JSON.stringify(c0)}`,
        );
        assertCondition(
          c1.x === 120 && c1.y === 300 && c1.w === 220 && c1.h === 70,
          `Child 1 misaligned: ${JSON.stringify(c1)}`,
        );
      }
    },
  },
  {
    id: 'E14',
    title: 'fallback_op: update_slide_transition (morph)',
    category: 'editing',
    prompt:
      'Apply an Office 365 morph slide transition (0.85s duration) to slides 1 and 3 while preserving slide 2 byte-for-byte.',
    script: {
      kind: 'fallback_op',
      operation: 'update_slide_transition',
      params: { pages: [0, 2], effect: 'morph', durationSec: 0.85 },
    },
    expectedTurns: 3,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0-2' },
    lookupQuery: 'morph transition',
    baselineTurns: 10,
    baselinePythonSubprocesses: 4,
    baselineSlidesEdited: 2,
    baselineVisualScore: 88,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const s1Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide1.xml')!);
      const s3Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide3.xml')!);
      assertCondition(s1Xml.includes('p159:morph') && s1Xml.includes('850'), 'Slide 1 missing morph 850ms');
      assertCondition(s3Xml.includes('p159:morph') && s3Xml.includes('850'), 'Slide 3 missing morph 850ms');
    },
  },
  {
    id: 'E15',
    title: 'fallback_op: update_chart_data (XML + embedded .xlsx sync)',
    category: 'editing',
    prompt:
      'Hot-update the native quarterly revenue chart on slide 5 with FY2026 numbers (Actual 2026: 24, 38, 52, 74; Plan 2026: 20, 34, 48, 66) and sync its embedded Excel workbook.',
    script: {
      kind: 'fallback_op',
      operation: 'update_chart_data',
      params: {
        slideIndex: 4,
        title: 'FY2026 Quarterly Revenue (M)',
        categories: ['Q1-26', 'Q2-26', 'Q3-26', 'Q4-26'],
        series: [
          { name: 'Actual 2026', values: [24, 38, 52, 74] },
          { name: 'Plan 2026', values: [20, 34, 48, 66] },
        ],
      },
    },
    expectedTurns: 3,
    expectedTempFiles: 0,
    inspectArgs: { pages: '4' },
    lookupQuery: 'update_chart_data',
    baselineTurns: 12,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 85,
    untouchedPartsToVerify: [
      'ppt/slides/slide2.xml',
      'ppt/diagrams/data1.xml',
      'ppt/slideMasters/slideMaster1.xml',
    ],
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      assertByteExactPart(pkg, before, 'ppt/slides/slide2.xml');
      assertByteExactPart(pkg, before, 'ppt/diagrams/data1.xml');
      const chartXml = dec.decode(pkg.getRawBytes('ppt/charts/chart1.xml')!);
      assertCondition(chartXml.includes('FY2026 Quarterly Revenue (M)'), 'Chart title not updated');
      assertCondition(chartXml.includes('Actual 2026') && chartXml.includes('<c:v>74</c:v>'), 'Chart cache not updated');
      const rows = readWorksheetFromXlsxBytes(pkg.getRawBytes('ppt/embeddings/workbook1.xlsx')!);
      assertCondition(
        rows[0]?.join('|') === 'Category|Actual 2026|Plan 2026',
        `Embedded xlsx header mismatch: ${JSON.stringify(rows[0])}`,
      );
      assertCondition(
        rows[4]?.join('|') === 'Q4-26|74|66',
        `Embedded xlsx Q4 row mismatch: ${JSON.stringify(rows[4])}`,
      );
    },
  },
  {
    id: 'E16',
    title: 'fallback_op: update_smartart_text lossless diagram node edit',
    category: 'editing',
    prompt:
      'Losslessly replace "2025" with "2026" inside the SmartArt diagram on slide 1 without flattening SmartArt into shapes.',
    script: {
      kind: 'fallback_op',
      operation: 'update_smartart_text',
      params: { slideIndex: 0, replacements: { '2025': '2026' } },
    },
    expectedTurns: 3,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0' },
    lookupQuery: 'SmartArt',
    baselineTurns: 12,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 76, // upstream treats SmartArt as immutable proxy and fails edit
    untouchedPartsToVerify: [
      'ppt/slides/slide2.xml',
      'ppt/charts/chart1.xml',
      'ppt/embeddings/workbook1.xlsx',
      'ppt/slideMasters/slideMaster1.xml',
    ],
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      assertByteExactPart(pkg, before, 'ppt/slides/slide2.xml');
      assertByteExactPart(pkg, before, 'ppt/charts/chart1.xml');
      const diagramXml = dec.decode(pkg.getRawBytes('ppt/diagrams/data1.xml')!);
      assertCondition(diagramXml.includes('2026 Legacy Ingest'), 'SmartArt node 1 not updated');
      assertCondition(diagramXml.includes('2026 Manual Export'), 'SmartArt node 2 not updated');
      assertCondition(diagramXml.includes('2026 Static Review'), 'SmartArt node 3 not updated');
      assertCondition(!diagramXml.includes('2025'), 'Residual 2025 found in SmartArt diagram');
    },
  },
  {
    id: 'E17',
    title: 'fallback_op: extract_media asset dump',
    category: 'editing',
    prompt: 'Extract all embedded media assets from the presentation into an output folder and verify PNG integrity.',
    script: {
      kind: 'fallback_op',
      operation: 'extract_media',
      params: {},
      needsOutputDirParam: true,
    },
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '2' },
    baselineTurns: 8,
    baselinePythonSubprocesses: 3,
    baselineSlidesEdited: 0,
    baselineVisualScore: 90,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before, ctx) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const outDir = ctx?.outputDir ?? join(before.workDir, 'E17_out');
      const extractedImg = join(outDir, 'image1.png');
      assertCondition(existsSync(extractedImg), `Expected extracted media at ${extractedImg}`);
      const imgBytes = readFileSync(extractedImg);
      assertCondition(
        imgBytes.length > 32 && imgBytes[0] === 137 && imgBytes[1] === 80 && imgBytes[2] === 78 && imgBytes[3] === 71,
        'Extracted media image1.png does not have a valid PNG header',
      );
    },
  },
  {
    id: 'E18',
    title: 'fallback_op: export_slide_previews deterministic PNG rendering',
    category: 'editing',
    prompt: 'Export deterministic 320px wide PNG preview renders of slides 1, 2, and 3 for visual inspection.',
    script: {
      kind: 'fallback_op',
      operation: 'export_slide_previews',
      params: { pages: [0, 1, 2], format: 'png', widthPx: 320, renderer: 'builtin' },
      needsOutputDirParam: true,
    },
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0-2' },
    baselineTurns: 9,
    baselinePythonSubprocesses: 3,
    baselineSlidesEdited: 0,
    baselineVisualScore: 90,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before, ctx) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const outDir = ctx?.outputDir ?? join(before.workDir, 'E18_out');
      for (const name of ['slide_01.png', 'slide_02.png', 'slide_03.png']) {
        const p = join(outDir, name);
        assertCondition(existsSync(p), `Missing exported preview ${p}`);
        const buf = readFileSync(p);
        assertCondition(
          buf.length > 64 && buf[0] === 137 && buf[1] === 80 && buf[2] === 78 && buf[3] === 71,
          `Preview ${name} is not a valid PNG`,
        );
        const w = buf.readUInt32BE(16);
        assertCondition(w === 320, `Expected 320px preview width, got ${w}`);
      }
    },
  },
  {
    id: 'E19',
    title: 'Hybrid Track-A SlidesApp edit + insertSvgFragment vector overlay',
    category: 'editing',
    prompt:
      'On slide 6, update the title via SlidesApp and graft a native DrawingML status badge compiled from an inline SVG fragment at (692, 32, 220x44pt).',
    script: `
      const s5 = SlidesApp.getActivePresentation().getSlides()[5];
      s5.getPageElementById("p261_s2").asShape().getText().setText("FY2026 Hybrid Engineering Priorities");
      s5.insertSvgFragment(
        '<svg viewBox="0 0 220 44"><rect x="0" y="0" width="220" height="44" rx="10" fill="#D97757"/><text x="110" y="28" font-size="16" font-weight="bold" fill="#FFFFFF" text-anchor="middle">HYBRID VERIFIED</text></svg>',
        692, 32, 220, 44
      );
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '5', fields: ['geo', 'text'] },
    baselineTurns: 12,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 1,
    baselineVisualScore: 89,
    untouchedPartsToVerify: DEFAULT_UNTOUCHED_CANARY_PARTS,
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      for (const p of DEFAULT_UNTOUCHED_CANARY_PARTS) assertByteExactPart(pkg, before, p);
      const slide6Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide6.xml')!);
      assertCondition(slide6Xml.includes('FY2026 Hybrid Engineering Priorities'), 'Track-A title edit missing');
      assertCondition(slide6Xml.includes('HYBRID VERIFIED'), 'Compiled Track-B SVG fragment missing on slide 6');
    },
  },
  {
    id: 'E20',
    title: 'Multi-slide untouched XML & SmartArt byte-exact lossless preservation',
    category: 'editing',
    prompt:
      'Apply coordinated edits across slides 1, 3, 4, 6, 12, and 19 (title updates, callout card, SLA table update, speaker notes) while guaranteeing 100% byte-exact preservation of untouched slides 2, 5, 10, SmartArt, native chart, workbook, and slide master.',
    script: `
      const slides = SlidesApp.getActivePresentation().getSlides();
      slides[0].getPageElementById("p256_s2").asShape().getText().setText("FY2026 Lossless Architecture Review");
      slides[2].insertTextBox("Verified Asset Pipeline", 400, 140, 320, 44)
               .getText().getTextStyle().setFontSize(18).setBold(true).setForegroundColor("#059669");
      slides[3].getTables()[0].getCell(1, 2).getText().setText("EXCEEDED");
      slides[5].getNotesPage().getSpeakerNotesShape().getText().setText("Slide 6 multi-slide audit note");
      slides[11].replaceAllText("FY2025", "FY2026");
      slides[18].replaceAllText("FY2025", "FY2026");
    `.trim(),
    expectedTurns: 2,
    expectedTempFiles: 0,
    inspectArgs: { pages: '0,2,3,5,11,18', fields: ['text'] },
    baselineTurns: 18,
    baselinePythonSubprocesses: 5,
    baselineSlidesEdited: 6,
    baselineVisualScore: 82,
    untouchedPartsToVerify: [
      'ppt/slides/slide2.xml',
      'ppt/slides/slide5.xml',
      'ppt/slides/slide10.xml',
      'ppt/diagrams/data1.xml',
      'ppt/charts/chart1.xml',
      'ppt/embeddings/workbook1.xlsx',
      'ppt/slideMasters/slideMaster1.xml',
    ],
    verify: (pptxBytes, before) => {
      assertOpcHealthy(pptxBytes, 20);
      const pkg = OpcPackage.fromPptxBytes(pptxBytes);
      const strictlyUntouched = [
        'ppt/slides/slide2.xml',
        'ppt/slides/slide5.xml',
        'ppt/slides/slide10.xml',
        'ppt/diagrams/data1.xml',
        'ppt/charts/chart1.xml',
        'ppt/embeddings/workbook1.xlsx',
        'ppt/slideMasters/slideMaster1.xml',
      ];
      for (const p of strictlyUntouched) {
        assertByteExactPart(pkg, before, p);
      }
      const tree = OoxmlWorkspaceReplica.fromPptxBytes(pptxBytes).toSlideTree();
      const s0Title = tree.pages[0]?.elements[0];
      assertCondition(
        s0Title?.kind === 'SHAPE' && s0Title.text === 'FY2026 Lossless Architecture Review',
        'Slide 1 title not updated',
      );
      const slide4Xml = dec.decode(pkg.getRawBytes('ppt/slides/slide4.xml')!);
      assertCondition(slide4Xml.includes('EXCEEDED'), 'Slide 4 table cell not updated');
      assertCondition(
        tree.pages[5]?.notesText === 'Slide 6 multi-slide audit note',
        'Slide 6 notes not updated',
      );
      const s11Title = tree.pages[11]?.elements[0];
      const s18Title = tree.pages[18]?.elements[0];
      assertCondition(
        s11Title?.kind === 'SHAPE' && s11Title.text === 'FY2026 Regional Scorecard #12',
        'Slide 12 text replace failed',
      );
      assertCondition(
        s18Title?.kind === 'SHAPE' && s18Title.text === 'FY2026 Regional Scorecard #19',
        'Slide 19 text replace failed',
      );
    },
  },
]);
