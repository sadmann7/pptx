/**
 * Regenerates the committed fixture decks under fixtures/ (other files there
 * are left untouched):
 *
 *   pnpm fixtures
 *
 * - basic.pptx          3 slides of colored shapes/text (smoke + navigation)
 * - bom-rels.pptx       rels and [Content_Types] parts prefixed with a UTF-8 BOM
 * - nested-charts.pptx  charts under ppt/slides/charts/ with literal data
 * - tables-groups.pptx  unequal tblGrid widths; nested groups with chOff/chExt
 * - table-borders.pptx  styleless table grid; per-cell tcPr borders that disagree
 * - pictures.pptx       one embedded PNG picture (media blob URL lifecycle)
 * - picture-fills.pptx  a duotone picture cropped to an ellipse; tiled picture fills
 * - text-box.pptx      a link, highlighted text, and each autofit mode
 * - lists.pptx          bullets from a list style, nested numbers, right-to-left bullets
 * - graphic-frames.pptx  a chart, SmartArt and an embedded sheet, SmartArt on slide two
 * - word-art.pptx      text on an arch, and the same text without one
 * - groups.pptx        three loose shapes, a scaled and turned group, a group in a group
 */
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { buildCustomPptx } from "../../core/src/tests/fixtures/fixture-extras";
import { buildGraphicFramesPptx } from "../../core/src/tests/fixtures/graphic-frames-pptx";

const FIXTURES_DIR = join(
  dirname(fileURLToPath(import.meta.url)),
  "..",
  "fixtures",
);

const BOM = "\uFEFF";

const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const REL_TYPE_BASE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DRAWING_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

function rectWithText(
  id: number,
  color: string,
  text: string,
  offY = 914400,
): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="914400" y="${offY}"/><a:ext cx="6096000" cy="1828800"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>
</p:spPr>
<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>
<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="3200" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r></a:p>
</p:txBody>
</p:sp>`;
}

function chartGraphicFrame(id: number, relId: string): string {
  return `<p:graphicFrame>
<p:nvGraphicFramePr><p:cNvPr id="${id}" name="Chart ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="9144000" cy="4572000"/></p:xfrm>
<a:graphic><a:graphicData uri="${CHART_NS}"><c:chart xmlns:c="${CHART_NS}" r:id="${relId}"/></a:graphicData></a:graphic>
</p:graphicFrame>`;
}

const PIXEL_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==",
  "base64",
);

// 8 by 4 pixels, red on the left half and blue on the right.
const TILE_PNG = Buffer.from(
  "iVBORw0KGgoAAAANSUhEUgAAAAgAAAAECAIAAAA8r+mnAAAAFUlEQVR42mO4Y6QPR2rdl+CIgXoSAH6sLAF8VtlkAAAAAElFTkSuQmCC",
  "base64",
);

function picture(id: number, relId: string): string {
  return `<p:pic>
<p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="${relId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
</p:pic>`;
}

// An absolute chart target, as Open XML SDK writes it.
function slideRelsWithChart(chartTarget: string): string {
  return `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="${RELS_NS}"><Relationship Type="${REL_TYPE_BASE}/slideLayout" Target="/ppt/slideLayouts/slideLayout1.xml" Id="rId1" /><Relationship Type="${REL_TYPE_BASE}/chart" Target="${chartTarget}" Id="rId2" /></Relationships>`;
}

function strLit(values: string[]): string {
  const pts = values
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join("");
  return `<c:strLit><c:ptCount val="${values.length}"/>${pts}</c:strLit>`;
}

function numLit(values: number[]): string {
  const pts = values
    .map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)
    .join("");
  return `<c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numLit>`;
}

const NO_FILL_LINE = `<a:ln w="0" xmlns:a="${DRAWING_NS}"><a:noFill/><a:prstDash val="solid"/></a:ln>`;

function doughnutChartXml(): string {
  const dPt = (idx: number, color: string) =>
    `<c:dPt><c:idx val="${idx}"/><c:spPr><a:solidFill xmlns:a="${DRAWING_NS}"><a:srgbClr val="${color}"/></a:solidFill></c:spPr></c:dPt>`;
  return `<?xml version="1.0" encoding="utf-8"?><c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:plotArea><c:doughnutChart><c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Matches</c:v></c:tx>
${dPt(0, "1C1C1C")}${dPt(1, "91832A")}${dPt(2, "F5D200")}
<c:cat>${strLit(["GROUP", "KNOCKOUT", "FINAL"])}</c:cat>
<c:val>${numLit([72, 32, 1])}</c:val>
</c:ser><c:firstSliceAng val="270"/><c:holeSize val="68"/></c:doughnutChart></c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

function barChartXml(): string {
  const axSpPr = `<c:spPr>${NO_FILL_LINE}</c:spPr>`;
  return `<?xml version="1.0" encoding="utf-8"?><c:chartSpace xmlns:c="${CHART_NS}"><c:chart><c:plotArea><c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>
<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Count</c:v></c:tx>
<c:spPr><a:solidFill xmlns:a="${DRAWING_NS}"><a:srgbClr val="F5D200"/></a:solidFill></c:spPr>
<c:cat>${strLit(["GROUP", "R16", "QF", "SF", "FINAL"])}</c:cat>
<c:val>${numLit([72, 8, 4, 2, 1])}</c:val>
</c:ser><c:gapWidth val="42"/><c:axId val="111"/><c:axId val="222"/></c:barChart>
<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorTickMark val="none"/>${axSpPr}<c:crossAx val="222"/></c:catAx>
<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:majorTickMark val="none"/>${axSpPr}<c:crossAx val="111"/></c:valAx>
<c:spPr><a:solidFill xmlns:a="${DRAWING_NS}"><a:srgbClr val="1C1C1C"/></a:solidFill>${NO_FILL_LINE}</c:spPr>
</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}

// Unequal column widths, so a renderer that ignores tblGrid and splits the frame
// evenly produces a visible diff.
function tableFrame(id: number): string {
  const cell = (text: string, fill: string) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1400"/><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></a:tcPr></a:tc>`;
  const header = `<a:tr h="914400">${cell("Stage", "4472C4")}${cell("Matches", "4472C4")}${cell("Days", "4472C4")}</a:tr>`;
  const data = `<a:tr h="914400">${cell("Group", "E7E6E6")}${cell("72", "E7E6E6")}${cell("16", "E7E6E6")}</a:tr>`;
  return `<p:graphicFrame>
<p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="9144000" cy="1828800"/></p:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
<a:tbl>
<a:tblPr firstRow="1"/>
<a:tblGrid><a:gridCol w="4572000"/><a:gridCol w="3048000"/><a:gridCol w="1524000"/></a:tblGrid>
${header}
${data}
</a:tbl>
</a:graphicData></a:graphic>
</p:graphicFrame>`;
}

// Shared by both border slides so a spec can find a grid line by arithmetic. The
// bottom row and right column are textless, so a pixel scan along their centre
// lines crosses grid lines and cell fills only.
const BORDER_TABLE_GEOMETRY = {
  x: 96,
  y: 96,
  colWidth: 320,
  rowHeight: 96,
  cols: 3,
  rows: 3,
};

function borderTableFrame(id: number, rows: string[]): string {
  const { x, y, colWidth, rowHeight, cols } = BORDER_TABLE_GEOMETRY;
  const emu = (px: number) => Math.round((px / 96) * 914400);
  const gridCols = Array.from(
    { length: cols },
    () => `<a:gridCol w="${emu(colWidth)}"/>`,
  ).join("");
  const body = rows
    .map((cells) => `<a:tr h="${emu(rowHeight)}">${cells}</a:tr>`)
    .join("");
  return `<p:graphicFrame>
<p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(colWidth * cols)}" cy="${emu(rowHeight * rows.length)}"/></p:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
<a:tbl>
<a:tblPr/>
<a:tblGrid>${gridCols}</a:tblGrid>
${body}
</a:tbl>
</a:graphicData></a:graphic>
</p:graphicFrame>`;
}

function borderCell(
  text: string,
  fill: string,
  textColor: string,
  tcBdr = "",
): string {
  const run = text
    ? `<a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:srgbClr val="${textColor}"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r>`
    : "<a:endParaRPr/>";
  return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run}</a:p></a:txBody><a:tcPr>${tcBdr}<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></a:tcPr></a:tc>`;
}

// No a:tableStyleId, so the grid comes from the built-in fallback style. Fills
// alternate dark and light, so a grid line composited against the slide instead
// of the cells it separates is visibly wrong.
function styleFallbackGridSlide(): string {
  const dark = (text: string) => borderCell(text, "1C1C1C", "FFFFFF");
  const light = (text: string) => borderCell(text, "F2F2F2", "1C1C1C");
  const blank = () => borderCell("", "FFFFFF", "1C1C1C");
  return borderTableFrame(2, [
    `${dark("Stage")}${dark("Matches")}${dark("")}`,
    `${light("Group")}${light("72")}${light("")}`,
    `${blank()}${blank()}${blank()}`,
  ]);
}

function tcLine(
  side: "lnL" | "lnR" | "lnT" | "lnB",
  widthPt: number,
  color: string,
): string {
  return `<a:${side} w="${Math.round(widthPt * 12700)}" cap="flat"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:prstDash val="solid"/></a:${side}>`;
}

// The cells' top edges disagree, so the outline cannot be painted as one
// rectangle on the table and has to stay on the cells.
function explicitBorderSlide(): string {
  const cell = (text: string, top: string) =>
    borderCell(
      text,
      "FFFFFF",
      "1C1C1C",
      [
        tcLine("lnT", 1, top),
        tcLine("lnB", 1, "0070C0"),
        tcLine("lnL", 1, "0070C0"),
        tcLine("lnR", 1, "0070C0"),
      ].join(""),
    );
  return borderTableFrame(2, [
    `${cell("A1", "C00000")}${cell("B1", "00B050")}${cell("C1", "00B050")}`,
    `${cell("A2", "0070C0")}${cell("B2", "0070C0")}${cell("C2", "0070C0")}`,
    `${cell("", "0070C0")}${cell("", "0070C0")}${cell("", "0070C0")}`,
  ]);
}

function plainRect(
  id: number,
  x: number,
  y: number,
  cx: number,
  cy: number,
  color: string,
): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>
</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>
</p:sp>`;
}

// The child space is half the group's size, so children render at 2x scale.
function groupWithChildren(id: number): string {
  return `<p:grpSp>
<p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr>
<a:xfrm>
<a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/>
<a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="914400"/>
</a:xfrm>
</p:grpSpPr>
${plainRect(id + 1, 0, 0, 914400, 914400, "C00000")}
${plainRect(id + 2, 914400, 0, 914400, 914400, "00B050")}
</p:grpSp>`;
}

function listBox(
  id: number,
  y: number,
  paragraphs: string,
  listStyle = "<a:lstStyle/>",
): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="List ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="914400" y="${y}"/><a:ext cx="6096000" cy="1143000"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
</p:spPr>
<p:txBody><a:bodyPr wrap="square"/>${listStyle}
${paragraphs}
</p:txBody>
</p:sp>`;
}

function listParagraph(text: string, pPr = "", lang = "en-US"): string {
  return `<a:p>${pPr}<a:r><a:rPr lang="${lang}" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;
}

async function buildLists(): Promise<ArrayBuffer> {
  const bulletStyle = `<a:lstStyle>
<a:lvl1pPr marL="285750" indent="-285750"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/></a:lvl1pPr>
<a:lvl2pPr marL="742950" indent="-285750"><a:buFont typeface="Arial"/><a:buChar char="–"/></a:lvl2pPr>
</a:lstStyle>`;
  const number = (level: number, type: string) =>
    `<a:pPr marL="${342900 + 457200 * level}"${level ? ` lvl="${level}"` : ""} indent="-342900"><a:buFont typeface="+mj-lt"/><a:buAutoNum type="${type}"/></a:pPr>`;
  const rtl = `<a:pPr marL="285750" indent="-285750" algn="r" rtl="1"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>`;
  return buildCustomPptx({
    slides: [
      [
        listBox(
          2,
          457200,
          listParagraph("Apples") +
            listParagraph("Green", '<a:pPr lvl="1"/>') +
            listParagraph("Pears"),
          bulletStyle,
        ),
        listBox(
          3,
          1828800,
          listParagraph("First", number(0, "arabicPeriod")) +
            listParagraph("Nested", number(1, "alphaLcPeriod")) +
            listParagraph("Second", number(0, "arabicPeriod")),
        ),
        listBox(
          4,
          3200400,
          listParagraph("תפוחים", rtl, "he-IL") +
            listParagraph("אגסים", rtl, "he-IL"),
        ),
        listBox(
          5,
          4343400,
          listParagraph(
            "One long line that runs past the right edge of its text box because wrapping is off",
          ),
        ).replace('wrap="square"', 'wrap="none"'),
      ].join("\n"),
    ],
  });
}

function textBox(
  id: number,
  offY: number,
  bodyPr: string,
  paragraphs: string,
  height = 457200,
): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Text ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="457200" y="${offY}"/><a:ext cx="3657600" cy="${height}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody>${bodyPr}<a:lstStyle/>${paragraphs}</p:txBody>
</p:sp>`;
}

async function buildTextBox(): Promise<ArrayBuffer> {
  const run = (text: string, properties = "") =>
    `<a:r><a:rPr lang="en-US" sz="1800">${properties}</a:rPr><a:t>${text}</a:t></a:r>`;
  return buildCustomPptx({
    slides: [
      [
        textBox(
          2,
          457200,
          `<a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr>`,
          `<a:p>${run("Read ")}${run("the docs", '<a:hlinkClick r:id="rId2"/>')}${run(" and ")}${run("this", '<a:highlight><a:srgbClr val="00FF00"/></a:highlight>')}</a:p>`,
        ),
        textBox(
          3,
          1828800,
          `<a:bodyPr wrap="square" anchor="ctr"><a:normAutofit/></a:bodyPr>`,
          `<a:p>${run("Shrinks")}</a:p>`,
        ),
        textBox(
          4,
          3200400,
          `<a:bodyPr wrap="square" anchor="b"><a:noAutofit/></a:bodyPr>`,
          `<a:p>${run("Stays")}</a:p>`,
        ),
        textBox(
          5,
          4572000,
          `<a:bodyPr wrap="square"><a:noAutofit/></a:bodyPr>`,
          `<a:p>${run("Plain")}</a:p><a:p><a:pPr><a:lnSpc><a:spcPts val="2400"/></a:lnSpc></a:pPr>${run("one")}<a:br><a:rPr lang="en-US" sz="1800"/></a:br>${run("two", '<a:hlinkClick r:id="rId2"/>')}</a:p>`,
          1143000,
        ),
      ].join("\n"),
    ],
    extraFiles: {
      "ppt/slides/_rels/slide1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${REL_TYPE_BASE}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL_TYPE_BASE}/hyperlink" Target="https://pptx.diceui.com/docs" TargetMode="External"/></Relationships>`,
    },
  });
}

async function buildBasic(): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [
      rectWithText(2, "C00000", "Slide one"),
      rectWithText(2, "0070C0", "Slide two"),
      rectWithText(2, "00B050", "Slide three"),
    ],
  });
}

async function buildBomRels(): Promise<ArrayBuffer> {
  // Prefix every relationship part and [Content_Types].xml with a UTF-8 BOM,
  // as Open XML SDK does. JSZip encodes the leading U+FEFF as EF BB BF.
  const relTypeBase = REL_TYPE_BASE;
  const bomContentTypes =
    BOM +
    `<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`;
  const bomRootRels =
    BOM +
    `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${relTypeBase}/officeDocument" Target="/ppt/presentation.xml"/></Relationships>`;
  const bomPresentationRels =
    BOM +
    `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${relTypeBase}/slideMaster" Target="/ppt/slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="${relTypeBase}/slide" Target="/ppt/slides/slide1.xml"/><Relationship Id="rId3" Type="${relTypeBase}/theme" Target="/ppt/theme/theme1.xml"/></Relationships>`;
  const bomSlideRels =
    BOM +
    `<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${relTypeBase}/slideLayout" Target="/ppt/slideLayouts/slideLayout1.xml"/></Relationships>`;

  return buildCustomPptx({
    slides: [rectWithText(2, "7030A0", "BOM deck renders")],
    extraFiles: {
      "[Content_Types].xml": bomContentTypes,
      "_rels/.rels": bomRootRels,
      "ppt/_rels/presentation.xml.rels": bomPresentationRels,
      "ppt/slides/_rels/slide1.xml.rels": bomSlideRels,
    },
  });
}

async function buildNestedCharts(): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [chartGraphicFrame(3, "rId2"), chartGraphicFrame(3, "rId2")],
    contentTypesXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/ppt/slides/charts/chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`,
    extraFiles: {
      "ppt/slides/charts/chart1.xml": doughnutChartXml(),
      "ppt/slides/charts/chart2.xml": barChartXml(),
      "ppt/slides/_rels/slide1.xml.rels": slideRelsWithChart(
        "/ppt/slides/charts/chart1.xml",
      ),
      "ppt/slides/_rels/slide2.xml.rels": slideRelsWithChart(
        "/ppt/slides/charts/chart2.xml",
      ),
    },
  });
}

async function buildTablesGroups(): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [tableFrame(2), groupWithChildren(2)],
  });
}

async function buildTableBorders(): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [styleFallbackGridSlide(), explicitBorderSlide()],
  });
}

async function buildGroups(): Promise<ArrayBuffer> {
  const px = 9525;
  const rect = (
    id: number,
    x: number,
    y: number,
    w: number,
    h: number,
    color: string,
  ) => `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="${x * px}" y="${y * px}"/><a:ext cx="${w * px}" cy="${h * px}"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>
</p:spPr>
<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>
<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1600"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Shape ${id}</a:t></a:r></a:p>
</p:txBody>
</p:sp>`;
  const group = (
    id: number,
    attrs: string,
    [x, y, w, h]: number[],
    [childX, childY, childW, childH]: number[],
    children: string,
  ) => `<p:grpSp>
<p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr>
<a:xfrm${attrs}><a:off x="${x * px}" y="${y * px}"/><a:ext cx="${w * px}" cy="${h * px}"/><a:chOff x="${childX * px}" y="${childY * px}"/><a:chExt cx="${childW * px}" cy="${childH * px}"/></a:xfrm>
</p:grpSpPr>
${children}
</p:grpSp>`;

  const loose = [2, 3, 4].map((id, index) =>
    rect(id, 80 + 220 * index, 40, 180, 100, "4472C4"),
  );
  const turned = group(
    10,
    ` rot="${30 * 60000}"`,
    [120, 280, 400, 240],
    [0, 0, 200, 120],
    rect(11, 0, 0, 90, 50, "C00000") + rect(12, 110, 70, 90, 50, "00B050"),
  );
  const nested = group(
    20,
    "",
    [700, 280, 400, 240],
    [700, 280, 400, 240],
    rect(21, 700, 280, 160, 100, "7030A0") +
      group(
        22,
        ` flipH="1"`,
        [900, 400, 200, 120],
        [900, 400, 200, 120],
        rect(23, 900, 400, 90, 50, "ED7D31") +
          rect(24, 1010, 470, 90, 50, "264478"),
      ),
  );
  return buildCustomPptx({
    slides: [[...loose, turned, nested].join("\n")],
  });
}

async function buildWordArt(): Promise<ArrayBuffer> {
  const textBox = (id: number, name: string, offY: number, warp: string) =>
    `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="914400" y="${offY}"/><a:ext cx="4572000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr wrap="none">${warp}</a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="4000"/><a:t>${name}</a:t></a:r></a:p></p:txBody>
</p:sp>`;
  return buildCustomPptx({
    slides: [
      textBox(
        2,
        "Arched",
        914400,
        `<a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp>`,
      ) + textBox(3, "Straight", 3657600, ""),
    ],
  });
}

async function buildPictures(): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [picture(2, "rId2")],
    extraFiles: {
      "ppt/media/image1.png": PIXEL_PNG,
      "ppt/slides/_rels/slide1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${REL_TYPE_BASE}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL_TYPE_BASE}/image" Target="../media/image1.png"/></Relationships>`,
    },
  });
}

function pictureFilledRect(id: number, offY: number, fill: string): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Tiled ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="3657600" y="${offY}"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:blipFill>${fill}</a:blipFill>
</p:spPr>
</p:sp>`;
}

async function buildPictureFills(): Promise<ArrayBuffer> {
  const duotone = `<p:pic>
<p:nvPicPr><p:cNvPr id="2" name="Duotone"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="rId2"><a:duotone><a:srgbClr val="000000"/><a:srgbClr val="FFC000"/></a:duotone></a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr>
</p:pic>`;
  return buildCustomPptx({
    slides: [
      [
        duotone,
        pictureFilledRect(
          3,
          914400,
          `<a:blip r:embed="rId2"/><a:tile tx="95250" ty="0" sx="200000" sy="100000" flip="xy" algn="ctr"/>`,
        ),
        pictureFilledRect(
          4,
          2743200,
          `<a:blip r:embed="rId2"/><a:srcRect r="50000"/><a:tile/>`,
        ),
      ].join("\n"),
    ],
    extraFiles: {
      "ppt/media/image1.png": TILE_PNG,
      "ppt/slides/_rels/slide1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"><Relationship Id="rId1" Type="${REL_TYPE_BASE}/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="${REL_TYPE_BASE}/image" Target="../media/image1.png"/></Relationships>`,
    },
  });
}

async function main(): Promise<void> {
  mkdirSync(FIXTURES_DIR, { recursive: true });

  const decks: Array<[string, Promise<ArrayBuffer>]> = [
    ["basic.pptx", buildBasic()],
    ["bom-rels.pptx", buildBomRels()],
    ["nested-charts.pptx", buildNestedCharts()],
    [
      "graphic-frames.pptx",
      buildGraphicFramesPptx(undefined, undefined, PIXEL_PNG),
    ],
    ["tables-groups.pptx", buildTablesGroups()],
    ["table-borders.pptx", buildTableBorders()],
    ["pictures.pptx", buildPictures()],
    ["picture-fills.pptx", buildPictureFills()],
    ["lists.pptx", buildLists()],
    ["text-box.pptx", buildTextBox()],
    ["groups.pptx", buildGroups()],
    ["word-art.pptx", buildWordArt()],
  ];

  for (const [name, bufferPromise] of decks) {
    const buffer = Buffer.from(await bufferPromise);
    writeFileSync(join(FIXTURES_DIR, name), buffer);
    console.log(`wrote fixtures/${name} (${buffer.byteLength} bytes)`);
  }
}

void main();
