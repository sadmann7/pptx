import { axesXml, chartSpaceXml, seriesXml } from "./chart-pptx";
import { buildCustomPptx, fakePngBytes } from "./fixture-extras";

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const OFFICE_REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const MS_REL = "http://schemas.microsoft.com/office/2011/relationships";
const DGM_NS = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
const DSP_NS = "http://schemas.microsoft.com/office/drawing/2008/diagram";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

type Box = [x: number, y: number, w: number, h: number];

const emu = (px: number) => px * 9525;

const xfrm = (tag: "a" | "p", [x, y, w, h]: Box) =>
  `<${tag}:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></${tag}:xfrm>`;

const frame = (id: number, name: string, box: Box, graphicData: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="${name}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm("p", box)}<a:graphic>${graphicData}</a:graphic></p:graphicFrame>`;

export const chartFrame = (id: number, box: Box = [80, 60, 480, 270]) =>
  frame(
    id,
    "Chart",
    box,
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId2"/></a:graphicData>`,
  );

export const smartArtFrame = (id: number, box: Box = [80, 400, 480, 200]) =>
  frame(
    id,
    "SmartArt",
    box,
    `<a:graphicData uri="${DGM_NS}"><dgm:relIds xmlns:dgm="${DGM_NS}" r:dm="rId3" r:lo="rId4" r:qs="rId5" r:cs="rId6"/></a:graphicData>`,
  );

// As PowerPoint saves it: the first branch is drawn by the slide's VML drawing.
export const sheetFrame = (
  id: number,
  box: Box = [720, 60, 360, 200],
  hasPicture = true,
) => {
  const picture = `<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm("a", box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
  const object = (attrs: string, content: string) =>
    `<p:oleObj ${attrs}name="Worksheet" r:id="rId8" imgW="100" imgH="100" progId="Excel.Sheet.12"><p:embed/>${content}</p:oleObj>`;
  return frame(
    id,
    "Sheet",
    box,
    `<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:v="urn:schemas-microsoft-com:vml" Requires="v">${object(`spid="_x0000_s1026" `, "")}</mc:Choice><mc:Fallback>${object("", hasPicture ? picture : "")}</mc:Fallback></mc:AlternateContent></a:graphicData>`,
  );
};

export const rectangle = (id: number, box: Box = [720, 400, 200, 120]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Rectangle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm("a", box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent6"/></a:solidFill></p:spPr></p:sp>`;

// Links to the slide it's on, which can't be copied.
export const slideLink = (id: number, box: Box = [960, 400, 200, 120]) =>
  rectangle(id, box).replace(
    /<p:cNvPr ([^>]*)\/>/,
    `<p:cNvPr $1><a:hlinkClick r:id="rId10" action="ppaction://hlinksldjump"/></p:cNvPr>`,
  );

// Shows what it holds at twice the size.
export const doubledGroup = (id: number, content: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(800)}" cy="${emu(600)}"/><a:chOff x="0" y="0"/><a:chExt cx="${emu(400)}" cy="${emu(300)}"/></a:xfrm></p:grpSpPr>${content}</p:grpSp>`;

const drawing = (steps: string[], width: number) =>
  `${XML_DECL}<dsp:drawing xmlns:dsp="${DSP_NS}" xmlns:a="${A_NS}"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>${steps
    .map(
      (text, index) =>
        `<dsp:sp modelId="{${index + 1}}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>${xfrm("a", [index * (width + 30), 40, width, 120])}<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></dsp:spPr><dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1800"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:rPr><a:t>${text}</a:t></a:r></a:p></dsp:txBody></dsp:sp>`,
    )
    .join("")}</dsp:spTree></dsp:drawing>`;

const diagramData = (drawingRelId: string) =>
  `${XML_DECL}<dgm:dataModel xmlns:dgm="${DGM_NS}" xmlns:a="${A_NS}"><dgm:ptLst/><dgm:cxnLst/><dgm:bg/><dgm:whole/><dgm:extLst><a:ext uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="${DSP_NS}" relId="${drawingRelId}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`;

const chart = `${chartSpaceXml(`<c:autoTitleDeleted val="1"/>
<c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>
${seriesXml(0, "Series A", ["Q1", "Q2", "Q3"], [10, 20, 30])}
<c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>
${axesXml()}</c:plotArea><c:plotVisOnly val="1"/>`).replace(
  "</c:chartSpace>",
  `<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`,
)}`;

const rels = (entries: [type: string, target: string][]) =>
  `${XML_DECL}<Relationships xmlns="${RELS_NS}">${entries
    .map(
      ([type, target], index) =>
        `<Relationship Id="rId${index + 1}" Type="${type.startsWith("http") ? type : `${OFFICE_REL}/${type}`}" Target="${target}"/>`,
    )
    .join("")}</Relationships>`;

const DRAWING_REL =
  "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing";

const slideRels = (slide: number) =>
  rels([
    ["slideLayout", "../slideLayouts/slideLayout1.xml"],
    ["chart", "../charts/chart1.xml"],
    ["diagramData", `../diagrams/data${slide}.xml`],
    ["diagramLayout", "../diagrams/layout1.xml"],
    ["diagramQuickStyle", "../diagrams/quickStyle1.xml"],
    ["diagramColors", "../diagrams/colors1.xml"],
    [DRAWING_REL, `../diagrams/drawing${slide}.xml`],
    ["package", "../embeddings/Microsoft_Excel_Worksheet.xlsx"],
    ["image", "../media/image1.png"],
    ["slide", `slide${slide}.xml`],
  ]);

const DRAWINGML = "application/vnd.openxmlformats-officedocument.drawingml";
const PRESENTATIONML =
  "application/vnd.openxmlformats-officedocument.presentationml";

const OVERRIDES: Record<string, string> = {
  "ppt/presentation.xml": `${PRESENTATIONML}.presentation.main+xml`,
  "ppt/slideMasters/slideMaster1.xml": `${PRESENTATIONML}.slideMaster+xml`,
  "ppt/slideLayouts/slideLayout1.xml": `${PRESENTATIONML}.slideLayout+xml`,
  "ppt/slides/slide1.xml": `${PRESENTATIONML}.slide+xml`,
  "ppt/slides/slide2.xml": `${PRESENTATIONML}.slide+xml`,
  "ppt/theme/theme1.xml":
    "application/vnd.openxmlformats-officedocument.theme+xml",
  "ppt/charts/chart1.xml": `${DRAWINGML}.chart+xml`,
  "ppt/charts/style1.xml": "application/vnd.ms-office.chartstyle+xml",
  "ppt/charts/colors1.xml": "application/vnd.ms-office.chartcolorstyle+xml",
  "ppt/diagrams/data1.xml": `${DRAWINGML}.diagramData+xml`,
  "ppt/diagrams/data2.xml": `${DRAWINGML}.diagramData+xml`,
  "ppt/diagrams/layout1.xml": `${DRAWINGML}.diagramLayout+xml`,
  "ppt/diagrams/quickStyle1.xml": `${DRAWINGML}.diagramStyle+xml`,
  "ppt/diagrams/colors1.xml": `${DRAWINGML}.diagramColors+xml`,
  "ppt/diagrams/drawing1.xml":
    "application/vnd.ms-office.drawingml.diagram+xml",
  "ppt/diagrams/drawing2.xml":
    "application/vnd.ms-office.drawingml.diagram+xml",
};

const contentTypes = `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>${Object.entries(
  OVERRIDES,
)
  .map(
    ([path, type]) => `<Override PartName="/${path}" ContentType="${type}"/>`,
  )
  .join("")}</Types>`;

// Both slides use the same relationship ids, for different diagrams.
export function buildGraphicFramesPptx(
  first: string[] = [
    chartFrame(2),
    smartArtFrame(3),
    sheetFrame(4),
    rectangle(5),
    slideLink(6),
  ],
  second: string[] = [smartArtFrame(2, [720, 400, 480, 200])],
  sheetPicture: Uint8Array = fakePngBytes(),
): Promise<ArrayBuffer> {
  return buildCustomPptx({
    slides: [first.join("\n"), second.join("\n")],
    contentTypesXml: contentTypes,
    extraFiles: {
      "ppt/slides/_rels/slide1.xml.rels": slideRels(1),
      "ppt/slides/_rels/slide2.xml.rels": slideRels(2),
      "ppt/charts/chart1.xml": chart,
      "ppt/charts/_rels/chart1.xml.rels": rels([
        ["package", "../embeddings/Microsoft_Excel_Worksheet.xlsx"],
        [`${MS_REL}/chartStyle`, "style1.xml"],
        [`${MS_REL}/chartColorStyle`, "colors1.xml"],
        ["image", "../media/image1.png"],
      ]),
      "ppt/charts/style1.xml": `${XML_DECL}<cs:chartStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" id="201"/>`,
      "ppt/charts/colors1.xml": `${XML_DECL}<cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="${A_NS}" meth="cycle" id="10"><a:schemeClr val="accent1"/></cs:colorStyle>`,
      "ppt/diagrams/data1.xml": diagramData("rId7"),
      "ppt/diagrams/data2.xml": diagramData("rId7"),
      "ppt/diagrams/layout1.xml": `${XML_DECL}<dgm:layoutDef xmlns:dgm="${DGM_NS}"/>`,
      "ppt/diagrams/quickStyle1.xml": `${XML_DECL}<dgm:styleDef xmlns:dgm="${DGM_NS}"/>`,
      "ppt/diagrams/colors1.xml": `${XML_DECL}<dgm:colorsDef xmlns:dgm="${DGM_NS}"/>`,
      "ppt/diagrams/drawing1.xml": drawing(["Plan", "Build", "Ship"], 140),
      "ppt/diagrams/drawing2.xml": drawing(["Before", "After"], 225),
      "ppt/embeddings/Microsoft_Excel_Worksheet.xlsx": "workbook",
      "ppt/media/image1.png": sheetPicture,
    },
  });
}
