// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes like `r:id` on `p:sldId`.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { applyEdit } from "../../edit/operation";
import type { ShapeNodeData } from "../../model/nodes/shape";
import type { TableNodeData } from "../../model/nodes/table";
import { buildPresentation, PresentationData } from "../../model/presentation";
import { writePptx } from "../../ooxml/writer";
import { readPptx } from "../../ooxml/zip";
import { buildCustomPptx } from "../fixtures/fixture-extras";

function textShape(id: number, text: string, extraSpPr = ""): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${extraSpPr}</p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody>
</p:sp>`;
}

// No xfrm, so position and size resolve to 0.
function shapeWithoutXfrm(id: number): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="NoXfrm ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody>
</p:sp>`;
}

// 2x2 table, 480x96px: grid columns 120px + 360px, rows 48px each.
function tableFrame(id: number): string {
  const cell = (text: string) =>
    `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`;
  return `<p:graphicFrame>
<p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></p:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
<a:tbl>
<a:tblPr firstRow="1"/>
<a:tblGrid><a:gridCol w="1143000"/><a:gridCol w="3429000"/></a:tblGrid>
<a:tr h="457200">${cell("A")}${cell("B")}</a:tr>
<a:tr h="457200">${cell("C")}${cell("D")}</a:tr>
</a:tbl>
</a:graphicData></a:graphic>
</p:graphicFrame>`;
}

async function openEditable(slides: string[]): Promise<PresentationData> {
  const buffer = await buildCustomPptx({ slides });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

async function saveAndReopen(
  pres: PresentationData,
): Promise<PresentationData> {
  const saved = await writePptx(pres);
  return buildPresentation(await readPptx(saved.slice().buffer));
}

async function savedPartText(
  pres: PresentationData,
  path: string,
): Promise<string> {
  const zip = await JSZip.loadAsync(await writePptx(pres));
  const file = zip.file(path);
  if (!file) throw new Error(`part not in saved output: ${path}.`);
  return file.async("string");
}

function shapeOn(
  pres: PresentationData,
  slideIndex: number,
  nodeId: string,
): ShapeNodeData {
  const node = pres.slides[slideIndex].nodes.find((n) => n.id === nodeId);
  if (!node || node.nodeType !== "shape")
    throw new Error(`shape ${nodeId} not found.`);
  return node as ShapeNodeData;
}

function tableOn(
  pres: PresentationData,
  slideIndex: number,
  nodeId: string,
): TableNodeData {
  const node = pres.slides[slideIndex].nodes.find((n) => n.id === nodeId);
  if (!node || node.nodeType !== "table")
    throw new Error(`table ${nodeId} not found.`);
  return node;
}

describe("applyEdit guards", () => {
  it("rejects presentations parsed without keepSourcePackage", async () => {
    const buffer = await buildCustomPptx({ slides: [textShape(2, "x")] });
    const pres = buildPresentation(await readPptx(buffer));
    await expect(
      applyEdit(pres, {
        type: "setTextRun",
        slideId: pres.slides[0].id,
        nodeId: "2",
        paragraphIndex: 0,
        runIndex: 0,
        text: "y",
      }),
    ).rejects.toThrow(/keepSourcePackage/);
  });

  it("rejects unknown slide and node ids", async () => {
    const pres = await openEditable([textShape(2, "x")]);
    await expect(
      applyEdit(pres, {
        type: "deleteNode",
        slideId: "ppt/slides/nope.xml",
        nodeId: "2",
      }),
    ).rejects.toThrow(/unknown slide/);
    await expect(
      applyEdit(pres, {
        type: "deleteNode",
        slideId: pres.slides[0].id,
        nodeId: "99",
      }),
    ).rejects.toThrow(/no node/);
  });
});

describe("setTextRun", () => {
  it("updates model, XML, and saved output; undo restores", async () => {
    const pres = await openEditable([textShape(2, "Original")]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "setTextRun",
      slideId,
      nodeId: "2",
      paragraphIndex: 0,
      runIndex: 0,
      text: "Edited",
    });

    expect(result.affectedSlideIds).toEqual([slideId]);
    expect(shapeOn(pres, 0, "2").textBody?.paragraphs[0].runs[0].text).toBe(
      "Edited",
    );

    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").textBody?.paragraphs[0].runs[0].text).toBe(
      "Edited",
    );

    result.undo();
    expect(shapeOn(pres, 0, "2").textBody?.paragraphs[0].runs[0].text).toBe(
      "Original",
    );
    const reopenedAfterUndo = await saveAndReopen(pres);
    expect(
      shapeOn(reopenedAfterUndo, 0, "2").textBody?.paragraphs[0].runs[0].text,
    ).toBe("Original");
  });
});

describe("setNodeTransform", () => {
  it("rewrites an existing xfrm with EMU-converted values", async () => {
    const pres = await openEditable([textShape(2, "Move me")]);
    const slideId = pres.slides[0].id;

    await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      position: { x: 96, y: 192 }, // 1in, 2in.
      size: { w: 288, h: 96 }, // 3in, 1in.
      rotation: 45,
    });

    const node = shapeOn(pres, 0, "2");
    expect(node.position).toEqual({ x: 96, y: 192 });
    expect(node.size).toEqual({ w: 288, h: 96 });
    expect(node.rotation).toBe(45);

    const slideXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(slideXml).toContain('<a:off x="914400" y="1828800"/>');
    expect(slideXml).toContain('<a:ext cx="2743200" cy="914400"/>');
    expect(slideXml).toContain('rot="2700000"');

    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").position).toEqual({ x: 96, y: 192 });
    expect(shapeOn(reopened, 0, "2").rotation).toBe(45);
  });

  it("creates an xfrm for shapes without one, and undo removes it again", async () => {
    const pres = await openEditable([shapeWithoutXfrm(2)]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      position: { x: 48, y: 48 },
      size: { w: 96, h: 96 },
    });

    const slideXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    // xfrm must be the first child of spPr, before prstGeom.
    expect(slideXml).toMatch(
      /<p:spPr><a:xfrm><a:off [^>]+\/><a:ext [^>]+\/><\/a:xfrm><a:prstGeom/,
    );

    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").position).toEqual({ x: 48, y: 48 });
    expect(shapeOn(reopened, 0, "2").size).toEqual({ w: 96, h: 96 });

    result.undo();
    const undoneXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(undoneXml).toContain("<p:spPr><a:prstGeom");
    expect(shapeOn(pres, 0, "2").position).toEqual({ x: 0, y: 0 });
  });

  it("scales a table's grid so the table matches its new frame", async () => {
    // A table's rendered size comes from its grid, not the frame extent.
    const pres = await openEditable([tableFrame(2)]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      size: { w: 240, h: 48 }, // half the original 480x96.
    });

    const table = tableOn(pres, 0, "2");
    expect(table.size).toEqual({ w: 240, h: 48 });
    expect(table.columns).toEqual([60, 180]);
    expect(table.rows.map((row) => row.height)).toEqual([24, 24]);

    const slideXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(slideXml).toContain(
      '<a:gridCol w="571500"/><a:gridCol w="1714500"/>',
    );
    expect(slideXml).toContain('<a:tr h="228600">');

    const reopened = await saveAndReopen(pres);
    expect(tableOn(reopened, 0, "2").columns).toEqual([60, 180]);
    expect(tableOn(reopened, 0, "2").rows.map((row) => row.height)).toEqual([
      24, 24,
    ]);

    result.undo();
    expect(tableOn(pres, 0, "2").columns).toEqual([120, 360]);
    expect(tableOn(pres, 0, "2").rows.map((row) => row.height)).toEqual([
      48, 48,
    ]);
    const undoneXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(undoneXml).toContain(
      '<a:gridCol w="1143000"/><a:gridCol w="3429000"/>',
    );
    expect(undoneXml).toContain('<a:tr h="457200">');
  });

  it("moving a table leaves its grid untouched", async () => {
    const pres = await openEditable([tableFrame(2)]);

    await applyEdit(pres, {
      type: "setNodeTransform",
      slideId: pres.slides[0].id,
      nodeId: "2",
      position: { x: 10, y: 20 },
    });

    const table = tableOn(pres, 0, "2");
    expect(table.position).toEqual({ x: 10, y: 20 });
    expect(table.columns).toEqual([120, 360]);
    expect(table.rows.map((row) => row.height)).toEqual([48, 48]);
  });

  it("sets and clears flips", async () => {
    const pres = await openEditable([textShape(2, "Flip")]);
    const slideId = pres.slides[0].id;

    await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      flipH: true,
    });
    expect(await savedPartText(pres, "ppt/slides/slide1.xml")).toContain(
      'flipH="1"',
    );

    await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      flipH: false,
    });
    expect(await savedPartText(pres, "ppt/slides/slide1.xml")).not.toContain(
      "flipH",
    );
    expect(shapeOn(pres, 0, "2").flipH).toBe(false);
  });
});

describe("setSolidFill", () => {
  it("replaces an existing fill and keeps schema position before a:ln", async () => {
    const pres = await openEditable([
      textShape(
        2,
        "Filled",
        '<a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
      ),
    ]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "setSolidFill",
      slideId,
      nodeId: "2",
      color: "#ff8800",
    });

    const slideXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(slideXml).toContain(
      '<a:solidFill><a:srgbClr val="FF8800"/></a:solidFill><a:ln',
    );
    expect(slideXml).not.toContain('val="112233"');
    expect(shapeOn(pres, 0, "2").fill?.child("srgbClr").attr("val")).toBe(
      "FF8800",
    );

    result.undo();
    const undoneXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(undoneXml).toContain('val="112233"');
    expect(shapeOn(pres, 0, "2").fill?.child("srgbClr").attr("val")).toBe(
      "112233",
    );
  });

  it("adds a fill to shapes without one and validates colors", async () => {
    const pres = await openEditable([textShape(2, "No fill")]);
    const slideId = pres.slides[0].id;

    await expect(
      applyEdit(pres, {
        type: "setSolidFill",
        slideId,
        nodeId: "2",
        color: "red",
      }),
    ).rejects.toThrow(/invalid color/);

    await applyEdit(pres, {
      type: "setSolidFill",
      slideId,
      nodeId: "2",
      color: "00FF00",
    });
    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").fill?.child("srgbClr").attr("val")).toBe(
      "00FF00",
    );
  });
});

describe("deleteNode", () => {
  it("removes the node from model and XML; undo restores order", async () => {
    const pres = await openEditable([
      textShape(2, "First") + textShape(3, "Second"),
    ]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "deleteNode",
      slideId,
      nodeId: "2",
    });

    expect(pres.slides[0].nodes.map((n) => n.id)).toEqual(["3"]);
    const reopened = await saveAndReopen(pres);
    expect(reopened.slides[0].nodes.map((n) => n.id)).toEqual(["3"]);

    result.undo();
    expect(pres.slides[0].nodes.map((n) => n.id)).toEqual(["2", "3"]);
    const reopenedAfterUndo = await saveAndReopen(pres);
    expect(reopenedAfterUndo.slides[0].nodes.map((n) => n.id)).toEqual([
      "2",
      "3",
    ]);
    expect(
      shapeOn(reopenedAfterUndo, 0, "2").textBody?.paragraphs[0].runs[0].text,
    ).toBe("First");
  });
});

describe("moveSlide", () => {
  it("reorders slides in model and saved sldIdLst; undo restores", async () => {
    const pres = await openEditable([
      textShape(2, "A"),
      textShape(2, "B"),
      textShape(2, "C"),
    ]);
    const ids = pres.slides.map((s) => s.id);

    const result = await applyEdit(pres, {
      type: "moveSlide",
      slideId: ids[0],
      toIndex: 2,
    });

    expect(pres.slides.map((s) => s.id)).toEqual([ids[1], ids[2], ids[0]]);
    expect(pres.slides.map((s) => s.index)).toEqual([0, 1, 2]);
    expect(pres.slideToLayout.get(0)).toBe("ppt/slideLayouts/slideLayout1.xml");

    const reopened = await saveAndReopen(pres);
    const texts = reopened.slides.map(
      (s) => (s.nodes[0] as ShapeNodeData).textBody?.paragraphs[0].runs[0].text,
    );
    expect(texts).toEqual(["B", "C", "A"]);

    result.undo();
    expect(pres.slides.map((s) => s.id)).toEqual(ids);
    const reopenedAfterUndo = await saveAndReopen(pres);
    const undoneTexts = reopenedAfterUndo.slides.map(
      (s) => (s.nodes[0] as ShapeNodeData).textBody?.paragraphs[0].runs[0].text,
    );
    expect(undoneTexts).toEqual(["A", "B", "C"]);
  });

  it("is a no-op when the slide is already at the target index", async () => {
    const pres = await openEditable([textShape(2, "A"), textShape(2, "B")]);
    const result = await applyEdit(pres, {
      type: "moveSlide",
      slideId: pres.slides[0].id,
      toIndex: 0,
    });
    expect(result.affectedSlideIds).toEqual([]);
    expect(pres.sourcePackage!.isDirty("ppt/presentation.xml")).toBe(false);
  });
});

describe("duplicateSlide", () => {
  it("inserts an independent copy after the source", async () => {
    const pres = await openEditable([textShape(2, "One"), textShape(2, "Two")]);
    const sourceId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "duplicateSlide",
      slideId: sourceId,
    });

    expect(result.createdSlideId).toBe("ppt/slides/slide3.xml");
    expect(pres.slides).toHaveLength(3);
    expect(pres.slides[1].id).toBe("ppt/slides/slide3.xml");

    await applyEdit(pres, {
      type: "setTextRun",
      slideId: result.createdSlideId!,
      nodeId: "2",
      paragraphIndex: 0,
      runIndex: 0,
      text: "One (copy)",
    });

    const reopened = await saveAndReopen(pres);
    const texts = reopened.slides.map(
      (s) => (s.nodes[0] as ShapeNodeData).textBody?.paragraphs[0].runs[0].text,
    );
    expect(texts).toEqual(["One", "One (copy)", "Two"]);

    const ctXml = await savedPartText(pres, "[Content_Types].xml");
    expect(ctXml).toContain('PartName="/ppt/slides/slide3.xml"');
    const relsXml = await savedPartText(
      pres,
      "ppt/_rels/presentation.xml.rels",
    );
    expect(relsXml).toContain('Target="slides/slide3.xml"');
  });

  it("undo removes the copy and its package entries", async () => {
    const pres = await openEditable([textShape(2, "Solo")]);
    const result = await applyEdit(pres, {
      type: "duplicateSlide",
      slideId: pres.slides[0].id,
    });

    result.undo();

    expect(pres.slides).toHaveLength(1);
    const reopened = await saveAndReopen(pres);
    expect(reopened.slides).toHaveLength(1);
    const zip = await JSZip.loadAsync(await writePptx(pres));
    expect(zip.file("ppt/slides/slide2.xml")).toBeNull();
    expect(await savedPartText(pres, "[Content_Types].xml")).not.toContain(
      "slide2.xml",
    );
  });
});

// Slide 1 links to slide 2 from a shape, a run and a hover, to slide 3 and to a website.
async function openLinkedDeck(): Promise<PresentationData> {
  const jump = 'action="ppaction://hlinksldjump"';
  const linkedShape = (id: number, rId: string) => `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Linked ${id}"><a:hlinkClick r:id="${rId}" ${jump}/><a:hlinkHover r:id="${rId}" ${jump}/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
</p:sp>`;
  const linkedRuns = `<p:sp>
<p:nvSpPr><p:cNvPr id="3" name="Text 3"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId9" ${jump}/><a:hlinkMouseOver r:id="rId9" ${jump}/></a:rPr><a:t>Next</a:t></a:r><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId11"/></a:rPr><a:t>Site</a:t></a:r></a:p></p:txBody>
</p:sp>`;
  const buffer = await buildCustomPptx({
    slides: [
      `${linkedShape(2, "rId9")}\n${linkedRuns}\n${linkedShape(4, "rId10")}`,
      textShape(2, "B"),
      textShape(2, "C"),
    ],
    extraFiles: {
      "ppt/slides/_rels/slide1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide2.xml"/>
<Relationship Id="rId10" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slide3.xml"/>
<Relationship Id="rId11" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>
</Relationships>`,
    },
  });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

describe("deleteSlide", () => {
  it("removes the slide, its parts, rel, and content-type override", async () => {
    const pres = await openEditable([
      textShape(2, "A"),
      textShape(2, "B"),
      textShape(2, "C"),
    ]);
    const deletedId = pres.slides[1].id;

    await applyEdit(pres, { type: "deleteSlide", slideId: deletedId });

    expect(pres.slides.map((s) => s.index)).toEqual([0, 1]);
    const reopened = await saveAndReopen(pres);
    const texts = reopened.slides.map(
      (s) => (s.nodes[0] as ShapeNodeData).textBody?.paragraphs[0].runs[0].text,
    );
    expect(texts).toEqual(["A", "C"]);

    const zip = await JSZip.loadAsync(await writePptx(pres));
    expect(zip.file("ppt/slides/slide2.xml")).toBeNull();
    expect(zip.file("ppt/slides/_rels/slide2.xml.rels")).toBeNull();
    expect(await savedPartText(pres, "[Content_Types].xml")).not.toContain(
      "/ppt/slides/slide2.xml",
    );
    expect(
      await savedPartText(pres, "ppt/_rels/presentation.xml.rels"),
    ).not.toContain('Target="slides/slide2.xml"');
  });

  it("undo fully restores the deck, and the restored slide stays editable", async () => {
    const pres = await openEditable([
      textShape(2, "Keep"),
      textShape(2, "Gone"),
    ]);
    const deletedId = pres.slides[1].id;

    const result = await applyEdit(pres, {
      type: "deleteSlide",
      slideId: deletedId,
    });
    result.undo();

    expect(pres.slides).toHaveLength(2);
    const reopened = await saveAndReopen(pres);
    const texts = reopened.slides.map(
      (s) => (s.nodes[0] as ShapeNodeData).textBody?.paragraphs[0].runs[0].text,
    );
    expect(texts).toEqual(["Keep", "Gone"]);

    await applyEdit(pres, {
      type: "setTextRun",
      slideId: deletedId,
      nodeId: "2",
      paragraphIndex: 0,
      runIndex: 0,
      text: "Back again",
    });
    const reopened2 = await saveAndReopen(pres);
    expect(
      (reopened2.slides[1].nodes[0] as ShapeNodeData).textBody?.paragraphs[0]
        .runs[0].text,
    ).toBe("Back again");
  });

  it("takes the links to the slide off the slides that stay", async () => {
    const pres = await openLinkedDeck();

    await applyEdit(pres, { type: "deleteSlide", slideId: pres.slides[1].id });

    const zip = await JSZip.loadAsync(await writePptx(pres));
    const slideXml = await zip.file("ppt/slides/slide1.xml")!.async("string");
    expect(slideXml).not.toContain('r:id="rId9"');
    expect(slideXml).toContain('<a:hlinkClick r:id="rId10"');
    expect(slideXml).toContain('<a:hlinkClick r:id="rId11"');
    const relsXml = await zip
      .file("ppt/slides/_rels/slide1.xml.rels")!
      .async("string");
    expect(relsXml).not.toContain("slide2.xml");
    expect(relsXml).toContain('Target="slide3.xml"');
    expect(relsXml).toContain('Target="https://example.com/"');
    for (const target of relsXml.matchAll(/Target="(slide\d+\.xml)"/g))
      expect(zip.file(`ppt/slides/${target[1]}`)).not.toBeNull();

    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").hlinkClick).toBeUndefined();
    expect(shapeOn(reopened, 0, "4").hlinkClick?.rId).toBe("rId10");
  });

  it("undo brings the links to the slide back", async () => {
    const pres = await openLinkedDeck();
    const before = await savedPartText(pres, "ppt/slides/slide1.xml");
    const relsBefore = await savedPartText(
      pres,
      "ppt/slides/_rels/slide1.xml.rels",
    );

    const result = await applyEdit(pres, {
      type: "deleteSlide",
      slideId: pres.slides[1].id,
    });
    expect(result.affectedSlideIds).toEqual([
      "ppt/slides/slide2.xml",
      "ppt/slides/slide1.xml",
    ]);
    expect(shapeOn(pres, 0, "2").hlinkClick).toBeUndefined();
    result.undo();

    expect(shapeOn(pres, 0, "2").hlinkClick?.rId).toBe("rId9");
    expect(pres.slides[0].rels.get("rId9")?.target).toBe("slide2.xml");
    expect(await savedPartText(pres, "ppt/slides/slide1.xml")).toBe(before);
    expect(await savedPartText(pres, "ppt/slides/_rels/slide1.xml.rels")).toBe(
      relsBefore,
    );
    const reopened = await saveAndReopen(pres);
    expect(reopened.slides).toHaveLength(3);
    expect(shapeOn(reopened, 0, "2").hlinkClick?.rId).toBe("rId9");
  });

  it("saves each slide as it stands when deletions and edits are undone in turn", async () => {
    const pres = await openLinkedDeck();
    const [linking, target] = pres.slides.map((slide) => slide.id);
    const before = await savedPartText(pres, linking);

    const deleteTarget = await applyEdit(pres, {
      type: "deleteSlide",
      slideId: target,
    });
    const deleteLinking = await applyEdit(pres, {
      type: "deleteSlide",
      slideId: linking,
    });
    deleteLinking.undo();
    expect(await savedPartText(pres, linking)).not.toContain('r:id="rId9"');
    deleteTarget.undo();
    expect(await savedPartText(pres, linking)).toBe(before);

    const move = await applyEdit(pres, {
      type: "setNodeTransform",
      slideId: linking,
      nodeId: "2",
      position: { x: 300, y: 300 },
    });
    const deleteMoved = await applyEdit(pres, {
      type: "deleteSlide",
      slideId: linking,
    });
    deleteMoved.undo();
    const moved = await savedPartText(pres, linking);
    expect(moved).toContain('<a:off x="2857500"');
    expect(moved).toMatch(
      /<a:hlinkClick r:id="rId9"[^>]*\/><a:hlinkMouseOver r:id="rId9"/,
    );
    move.undo();
    expect(await savedPartText(pres, linking)).toBe(before);
  });

  it("refuses to delete the last slide", async () => {
    const pres = await openEditable([textShape(2, "Only")]);
    await expect(
      applyEdit(pres, { type: "deleteSlide", slideId: pres.slides[0].id }),
    ).rejects.toThrow(/last slide/);
  });
});

function multiRunShape(id: number): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/>
  <a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US" sz="2400" b="1"/><a:t>Bold</a:t></a:r><a:r><a:rPr lang="en-US" sz="1800"/><a:t> normal</a:t></a:r><a:endParaRPr lang="en-US"/></a:p>
  <a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US" sz="1400" i="1"/><a:t>Italic second</a:t></a:r></a:p>
</p:txBody>
</p:sp>`;
}

describe("setTextBody", () => {
  it("replaces text while preserving run styles from source references", async () => {
    const pres = await openEditable([multiRunShape(2)]);
    const slideId = pres.slides[0].id;
    const shape = shapeOn(pres, 0, "2");

    expect(shape.textBody?.paragraphs).toHaveLength(2);
    expect(shape.textBody?.paragraphs[0].runs).toHaveLength(2);

    const result = await applyEdit(pres, {
      type: "setTextBody",
      slideId,
      nodeId: "2",
      paragraphs: [
        {
          sourceParagraphIndex: 0,
          runs: [
            { text: "New bold", sourceRun: [0, 0] },
            { text: " still normal", sourceRun: [0, 1] },
          ],
        },
      ],
    });

    expect(result.affectedSlideIds).toEqual([slideId]);
    const updated = shapeOn(pres, 0, "2");
    expect(updated.textBody?.paragraphs).toHaveLength(1);
    expect(updated.textBody?.paragraphs[0].runs[0].text).toBe("New bold");
    expect(updated.textBody?.paragraphs[0].runs[1].text).toBe(" still normal");

    const savedXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(savedXml).toContain('b="1"');
    expect(savedXml).toContain("New bold");

    const reopened = await saveAndReopen(pres);
    const roShape = shapeOn(reopened, 0, "2");
    expect(roShape.textBody?.paragraphs[0].runs[0].text).toBe("New bold");
  });

  it("adds a new paragraph (Enter key simulation)", async () => {
    const pres = await openEditable([textShape(2, "Hello")]);
    const slideId = pres.slides[0].id;

    await applyEdit(pres, {
      type: "setTextBody",
      slideId,
      nodeId: "2",
      paragraphs: [
        { sourceParagraphIndex: 0, runs: [{ text: "Hello" }] },
        { sourceParagraphIndex: 0, runs: [{ text: "World" }] },
      ],
    });

    const shape = shapeOn(pres, 0, "2");
    expect(shape.textBody?.paragraphs).toHaveLength(2);
    expect(shape.textBody?.paragraphs[1].runs[0].text).toBe("World");

    const reopened = await saveAndReopen(pres);
    expect(shapeOn(reopened, 0, "2").textBody?.paragraphs).toHaveLength(2);
  });

  it("undo restores original paragraphs and XML", async () => {
    const pres = await openEditable([multiRunShape(2)]);
    const slideId = pres.slides[0].id;

    const result = await applyEdit(pres, {
      type: "setTextBody",
      slideId,
      nodeId: "2",
      paragraphs: [{ sourceParagraphIndex: 0, runs: [{ text: "Replaced" }] }],
    });

    expect(shapeOn(pres, 0, "2").textBody?.paragraphs).toHaveLength(1);

    result.undo();

    const shape = shapeOn(pres, 0, "2");
    expect(shape.textBody?.paragraphs).toHaveLength(2);
    expect(shape.textBody?.paragraphs[0].runs[0].text).toBe("Bold");
    expect(shape.textBody?.paragraphs[0].runs[1].text).toBe(" normal");
    expect(shape.textBody?.paragraphs[1].runs[0].text).toBe("Italic second");

    const reopened = await saveAndReopen(pres);
    const roShape = shapeOn(reopened, 0, "2");
    expect(roShape.textBody?.paragraphs).toHaveLength(2);
    expect(roShape.textBody?.paragraphs[1].runs[0].text).toBe("Italic second");
  });

  it("clones endParaRPr into new runs when the source paragraph has no runs", async () => {
    // A plain shape with an empty paragraph: PowerPoint stores the formatting
    // for text typed there in a:endParaRPr. Typing into it must produce a run
    // with that formatting, not the theme default.
    const emptyParaShape = `<p:sp>
<p:nvSpPr><p:cNvPr id="2" name="Shape 2"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/>
  <a:p><a:endParaRPr lang="en-US" sz="1800" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:endParaRPr></a:p>
</p:txBody>
</p:sp>`;
    const pres = await openEditable([emptyParaShape]);
    const slideId = pres.slides[0].id;

    await applyEdit(pres, {
      type: "setTextBody",
      slideId,
      nodeId: "2",
      paragraphs: [{ sourceParagraphIndex: 0, runs: [{ text: "typed" }] }],
    });

    const shape = shapeOn(pres, 0, "2");
    const run = shape.textBody?.paragraphs[0].runs[0];
    expect(run?.text).toBe("typed");
    expect(run?.properties?.numAttr("sz")).toBe(1800);
    expect(run?.properties?.attr("b")).toBe("1");

    const savedXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(savedXml).toContain("typed");
    expect(savedXml).toMatch(/<a:r>\s*<a:rPr[^>]*sz="1800"/);

    const reopened = await saveAndReopen(pres);
    const roRun = shapeOn(reopened, 0, "2").textBody?.paragraphs[0].runs[0];
    expect(roRun?.text).toBe("typed");
    expect(roRun?.properties?.numAttr("sz")).toBe(1800);
  });

  it("handles line breaks (a:br) in output", async () => {
    const pres = await openEditable([textShape(2, "Line1")]);
    const slideId = pres.slides[0].id;

    await applyEdit(pres, {
      type: "setTextBody",
      slideId,
      nodeId: "2",
      paragraphs: [
        {
          sourceParagraphIndex: 0,
          runs: [{ text: "Before" }, { text: "\n" }, { text: "After" }],
        },
      ],
    });

    const shape = shapeOn(pres, 0, "2");
    expect(shape.textBody?.paragraphs[0].runs).toHaveLength(3);
    expect(shape.textBody?.paragraphs[0].runs[1].text).toBe("\n");

    const savedXml = await savedPartText(pres, "ppt/slides/slide1.xml");
    expect(savedXml).toContain("<a:br");
  });
});

describe("batch", () => {
  it("applies sub-operations in order and undoes them all at once", async () => {
    const pres = await openEditable([textShape(2, "A") + textShape(3, "B")]);
    const slideId = pres.slides[0].id;
    const before2 = { ...shapeOn(pres, 0, "2").position };
    const before3 = { ...shapeOn(pres, 0, "3").position };

    const result = await applyEdit(pres, {
      type: "batch",
      operations: [
        {
          type: "setNodeTransform",
          slideId,
          nodeId: "2",
          position: { x: 10, y: 20 },
        },
        {
          type: "setNodeTransform",
          slideId,
          nodeId: "3",
          position: { x: 30, y: 40 },
        },
      ],
    });

    expect(result.affectedSlideIds).toEqual([slideId]);
    expect(shapeOn(pres, 0, "2").position).toEqual({ x: 10, y: 20 });
    expect(shapeOn(pres, 0, "3").position).toEqual({ x: 30, y: 40 });

    result.undo();
    expect(shapeOn(pres, 0, "2").position).toEqual(before2);
    expect(shapeOn(pres, 0, "3").position).toEqual(before3);
  });

  it("rolls back already-applied sub-operations when one fails", async () => {
    const pres = await openEditable([textShape(2, "A")]);
    const slideId = pres.slides[0].id;
    const before = { ...shapeOn(pres, 0, "2").position };

    await expect(
      applyEdit(pres, {
        type: "batch",
        operations: [
          {
            type: "setNodeTransform",
            slideId,
            nodeId: "2",
            position: { x: 99, y: 99 },
          },
          { type: "deleteNode", slideId, nodeId: "does-not-exist" },
        ],
      }),
    ).rejects.toThrow(/no node/);

    expect(shapeOn(pres, 0, "2").position).toEqual(before);
  });
});

describe("undo", () => {
  it("saves an undone part byte-for-byte as it was opened", async () => {
    const pres = await openEditable([textShape(2, "Original")]);
    const slideId = pres.slides[0].id;
    const sourcePackage = pres.sourcePackage!;
    const opened = await sourcePackage.readBytes(slideId);

    const first = await applyEdit(pres, {
      type: "setTextRun",
      slideId,
      nodeId: "2",
      paragraphIndex: 0,
      runIndex: 0,
      text: "First",
    });
    const second = await applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId: "2",
      position: { x: 10, y: 20 },
    });

    second.undo();
    expect(sourcePackage.isDirty(slideId)).toBe(true);

    first.undo();
    expect(sourcePackage.isDirty(slideId)).toBe(false);
    const zip = await JSZip.loadAsync(await writePptx(pres));
    expect(await zip.file(slideId)?.async("uint8array")).toEqual(opened);
  });
});
