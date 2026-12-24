// @vitest-environment jsdom
import { describe, expect, it } from "vitest";

import type { EditOperation } from "../../edit/operation";
import { applyEdit, copyNodes } from "../../edit/operation";
import type { PresentationData } from "../../model/presentation";
import { buildPresentation } from "../../model/presentation";
import { writePptx } from "../../ooxml/writer";
import { readPptx } from "../../ooxml/zip";
import { renderSlide } from "../../renderer/slide";
import { buildCustomPptx, fakePngBytes } from "../fixtures/fixture-extras";

const REL =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DRAWING = "ppt/diagrams/drawing1.xml";
const LARGE = `cx="3810000" cy="1905000"`;

const frame = (
  id: number,
  graphicData: string,
  extent = `cx="1905000" cy="952500"`,
) => `<p:graphicFrame>
<p:nvGraphicFramePr><p:cNvPr id="${id}" name="Frame ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="952500" y="952500"/><a:ext ${extent}/></p:xfrm>
<a:graphic>${graphicData}</a:graphic></p:graphicFrame>`;

const smartArt = (id: number, data = "rId2", extent?: string) =>
  frame(
    id,
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="${data}" r:lo="rId3" r:qs="rId4" r:cs="rId5"/></a:graphicData>`,
    extent,
  );

const embeddedSheet = (id: number, extent?: string) =>
  frame(
    id,
    `<a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj r:id="rId7" progId="Excel.Sheet.12"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId8"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="952500" y="952500"/><a:ext cx="1905000" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:oleObj></a:graphicData>`,
    extent,
  );

const textShape = `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Text"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;

// Twice as large as the space its shapes are placed in.
const stretchedGroup = (child: string) => `<p:grpSp>
<p:nvGrpSpPr><p:cNvPr id="20" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="952500" y="952500"/><a:ext cx="3810000" cy="1905000"/><a:chOff x="952500" y="952500"/><a:chExt cx="1905000" cy="952500"/></a:xfrm></p:grpSpPr>
${child}</p:grpSp>`;

const drawing = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:spTree><dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/><dsp:sp modelId="{1}"><dsp:nvSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr><a:xfrm><a:off x="952500" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></dsp:spPr></dsp:sp></dsp:spTree></dsp:drawing>`;

const diagramData = (drawingRelId: string) =>
  `<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:ptLst/><dgm:extLst><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uri="http://schemas.microsoft.com/office/drawing/2008/diagram"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="${drawingRelId}" minVer="http://schemas.openxmlformats.org/drawingml/2006/diagram"/></a:ext></dgm:extLst></dgm:dataModel>`;

async function open(...shapes: string[]): Promise<PresentationData> {
  const rels = [
    ["slideLayout", "../slideLayouts/slideLayout1.xml"],
    ["diagramData", "../diagrams/data1.xml"],
    ["diagramLayout", "../diagrams/layout1.xml"],
    ["diagramQuickStyle", "../diagrams/quickStyle1.xml"],
    ["diagramColors", "../diagrams/colors1.xml"],
    ["diagramDrawing", "../diagrams/drawing1.xml"],
    ["package", "../embeddings/sheet1.xlsx"],
    ["image", "../media/image1.png"],
    ["diagramData", "../diagrams/data2.xml"],
    ["diagramData", "../diagrams/data3.xml"],
    ["diagramDrawing", "../diagrams/drawing2.xml"],
  ].map(
    ([type, target], index) =>
      `<Relationship Id="rId${index + 1}" Type="${REL}/${type}" Target="${target}"/>`,
  );
  const buffer = await buildCustomPptx({
    slides: [shapes.join("\n")],
    extraFiles: {
      "ppt/slides/_rels/slide1.xml.rels": `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`,
      [DRAWING]: drawing,
      "ppt/diagrams/drawing2.xml": drawing,
      "ppt/diagrams/data2.xml": diagramData("rId6"),
      "ppt/diagrams/data3.xml": diagramData("rId11"),
      "ppt/embeddings/sheet1.xlsx": "sheet",
      "ppt/media/image1.png": fakePngBytes(),
    },
  });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

async function saveAndReopen(
  pres: PresentationData,
): Promise<PresentationData> {
  const saved = await writePptx(pres);
  return buildPresentation(
    await readPptx(saved.slice().buffer, { keepSourcePackage: true }),
  );
}

const frames = ({ slides: [slide] }: PresentationData) =>
  slide.nodes.map(({ position, size }) =>
    [position.x, position.y, size.w, size.h].map(Math.round),
  );

// Where each shape of a diagram is drawn, relative to the box around it.
function drawnDiagramShapes(pres: PresentationData): number[][] {
  const handle = renderSlide(pres, pres.slides[0]);
  const boxes = [
    ...handle.element.querySelectorAll<HTMLElement>("[data-pptx-node-id]"),
  ].flatMap((node) =>
    [...node.children].flatMap((child) => {
      const { left, top, width, height } = (child as HTMLElement).style;
      return left
        ? [[left, top, width, height].map((v) => Math.round(parseFloat(v)))]
        : [];
    }),
  );
  handle.dispose();
  return boxes;
}

const transform = (
  pres: PresentationData,
  nodeId: string,
  change: Pick<
    Extract<EditOperation, { type: "setNodeTransform" }>,
    "position" | "size"
  >,
) =>
  applyEdit(pres, {
    type: "setNodeTransform",
    slideId: pres.slides[0].id,
    nodeId,
    ...change,
  });

const START = [100, 100, 200, 100];
const MOVED = [300, 40, 400, 300];

describe.each([
  { name: "SmartArt", build: smartArt, nodeType: "group" },
  { name: "an embedded object", build: embeddedSheet, nodeType: "picture" },
])("editing $name", ({ build, nodeType }) => {
  it("moves and resizes it, through save, undo and redo", async () => {
    const pres = await open(build(2));
    expect(pres.slides[0].nodes[0].nodeType).toBe(nodeType);
    const change = { position: { x: 300, y: 40 }, size: { w: 400, h: 300 } };

    const result = await transform(pres, "2", change);
    expect(frames(pres)).toEqual([MOVED]);
    expect(frames(await saveAndReopen(pres))).toEqual([MOVED]);

    result.undo();
    expect(frames(pres)).toEqual([START]);
    expect(frames(await saveAndReopen(pres))).toEqual([START]);

    await transform(pres, "2", change);
    expect(frames(await saveAndReopen(pres))).toEqual([MOVED]);
  });

  it("duplicates it, through save and undo", async () => {
    const pres = await open(build(2));
    const result = await applyEdit(pres, {
      type: "duplicateNode",
      slideId: pres.slides[0].id,
      nodeId: "2",
      offset: { x: 50, y: 60 },
    });
    const both = [START, [150, 160, 200, 100]];
    expect(frames(pres)).toEqual(both);
    expect(frames(await saveAndReopen(pres))).toEqual(both);

    result.undo();
    expect(frames(pres)).toEqual([START]);
    expect(frames(await saveAndReopen(pres))).toEqual([START]);
  });

  it("leaves it out of a copy when its data is missing, without losing the rest", async () => {
    const pres = await open(build(2), textShape);
    const clipboard = await copyNodes(pres, pres.slides[0].id, ["2", "9"]);
    expect(clipboard.omittedNodeIds).toEqual(["2"]);
    expect(clipboard.nodes).toHaveLength(1);
  });
});

describe("a resized diagram", () => {
  it("scales its shapes the same after saving", async () => {
    const pres = await open(smartArt(2));
    expect(drawnDiagramShapes(pres)).toEqual([[100, 0, 100, 100]]);

    const result = await transform(pres, "2", { size: { w: 400, h: 300 } });
    const scaled = [[200, 0, 200, 300]];
    expect(drawnDiagramShapes(pres)).toEqual(scaled);
    const reopened = await saveAndReopen(pres);
    expect(drawnDiagramShapes(reopened)).toEqual(scaled);

    await transform(reopened, "2", { size: { w: 200, h: 100 } });
    expect(drawnDiagramShapes(await saveAndReopen(reopened))).toEqual([
      [100, 0, 100, 100],
    ]);

    result.undo();
    expect(await pres.sourcePackage!.readText(DRAWING)).toBe(drawing);
    expect(drawnDiagramShapes(await saveAndReopen(pres))).toEqual([
      [100, 0, 100, 100],
    ]);
  });

  it("keeps its scale in a duplicate, which can be resized on its own", async () => {
    const pres = await open(smartArt(2));
    const slideId = pres.slides[0].id;
    await transform(pres, "2", { size: { w: 400, h: 300 } });
    await applyEdit(pres, { type: "duplicateNode", slideId, nodeId: "2" });
    await transform(pres, "3", { size: { w: 200, h: 200 } });

    const shapes = [
      [200, 0, 200, 300],
      [100, 0, 100, 200],
    ];
    expect(drawnDiagramShapes(pres)).toEqual(shapes);
    expect(drawnDiagramShapes(await saveAndReopen(pres))).toEqual(shapes);
  });

  it("only touches the drawing when its size changes", async () => {
    const pres = await open(smartArt(2));
    await transform(pres, "2", { position: { x: 0, y: 0 } });
    expect(await pres.sourcePackage!.readText(DRAWING)).toBe(drawing);
  });

  it("keeps its scale when it leaves a stretched group", async () => {
    const pres = await open(stretchedGroup(smartArt(2)));
    const result = await applyEdit(pres, {
      type: "ungroupNode",
      slideId: pres.slides[0].id,
      nodeId: "20",
    });
    const scaled = [[200, 0, 200, 200]];
    expect(frames(pres)).toEqual([[100, 100, 400, 200]]);
    expect(drawnDiagramShapes(pres)).toEqual(scaled);
    expect(drawnDiagramShapes(await saveAndReopen(pres))).toEqual(scaled);

    result.undo();
    expect(await pres.sourcePackage!.readText(DRAWING)).toBe(drawing);
  });

  it("keeps its scale when it's resized inside a group", async () => {
    const pres = await open(stretchedGroup(smartArt(2) + textShape));
    const slideId = pres.slides[0].id;
    await transform(pres, "2", { size: { w: 200, h: 400 } });
    await applyEdit(pres, { type: "ungroupNode", slideId, nodeId: "20" });
    expect(drawnDiagramShapes(pres)).toContainEqual([100, 0, 100, 400]);
    expect(drawnDiagramShapes(await saveAndReopen(pres))).toContainEqual([
      100, 0, 100, 400,
    ]);
  });

  it.each([
    { name: "whose part number is off by one", first: "rId9", second: "rId10" },
    {
      name: "of another size that shares its drawing",
      first: "rId2",
      second: "rId2",
    },
  ])(
    "leaves a diagram $name alone when it's resized",
    async ({ first, second }) => {
      const pres = await open(smartArt(2, first), smartArt(3, second, LARGE));
      await transform(pres, "2", { size: { w: 400, h: 300 } });
      const untouched = [100, 0, 100, 100];
      expect(drawnDiagramShapes(pres)[1]).toEqual(untouched);
      expect(drawnDiagramShapes(await saveAndReopen(pres))[1]).toEqual(
        untouched,
      );
    },
  );

  it("keeps its scale beside an embedded object of another size", async () => {
    const pres = await open(smartArt(2), embeddedSheet(3, LARGE));
    await transform(pres, "2", { size: { w: 400, h: 300 } });
    const scaled = [200, 0, 200, 300];
    expect(drawnDiagramShapes(pres)).toContainEqual(scaled);
    expect(drawnDiagramShapes(await saveAndReopen(pres))).toContainEqual(
      scaled,
    );
  });
});
