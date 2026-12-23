// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes (see operation.test.ts).
import { describe, expect, it } from "vitest";

import {
  applyEdit,
  canGroupNodes,
  canUngroupNode,
  copyNodes,
} from "../../edit/operation";
import type { EditOperation } from "../../edit/operation";
import { findSlideNode, getGroupChildren } from "../../model/group-children";
import { buildPresentation, PresentationData } from "../../model/presentation";
import type { SlideNode } from "../../model/slide";
import { writePptx } from "../../ooxml/writer";
import { parseXml } from "../../ooxml/xml";
import { readPptx } from "../../ooxml/zip";
import { buildCustomPptx } from "../fixtures/fixture-extras";

const PX = 9525;

interface Box {
  x: number;
  y: number;
  w: number;
  h: number;
}

function xfrm({ x, y, w, h }: Box, attrs = "", child?: Box): string {
  const rect = (names: [string, string], box: Box) =>
    `<a:${names[0]} x="${box.x * PX}" y="${box.y * PX}"/><a:${names[1]} cx="${box.w * PX}" cy="${box.h * PX}"/>`;
  return `<a:xfrm${attrs}>${rect(["off", "ext"], { x, y, w, h })}${child ? rect(["chOff", "chExt"], child) : ""}</a:xfrm>`;
}

const GREEN = `<a:solidFill><a:srgbClr val="00FF00"/></a:solidFill>`;

function shape(
  id: number,
  box: Box,
  attrs = "",
  fill = GREEN,
  nv = "",
): string {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Shape ${id}"/><p:cNvSpPr/><p:nvPr>${nv}</p:nvPr></p:nvSpPr><p:spPr>${xfrm(box, attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Text ${id}</a:t></a:r></a:p></p:txBody></p:sp>`;
}

function group(
  id: number,
  box: Box,
  child: Box,
  children: string[],
  attrs = "",
  fill = "",
): string {
  return `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm(box, attrs, child)}${fill}</p:grpSpPr>${children.join("")}</p:grpSp>`;
}

const box = (x: number, y: number, w: number, h: number): Box => ({
  x,
  y,
  w,
  h,
});

async function open(...shapes: string[]): Promise<PresentationData> {
  const buffer = await buildCustomPptx({ slides: [shapes.join("")] });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

function readTree(pres: PresentationData): string {
  const root = pres.sourcePackage!.getXmlRoot(pres.slides[0].id)!;
  return root
    .child("cSld")
    .child("spTree")
    .element!.outerHTML.replace(/ xmlns:\w+="[^"]*"/g, "")
    .replace(/>\s+</g, "><");
}

const round = (value: number) => Math.round(value * 100) / 100 + 0;

function frameOf(node: SlideNode) {
  const { position, size, rotation, flipH, flipV } = node;
  return {
    x: round(position.x),
    y: round(position.y),
    w: round(size.w),
    h: round(size.h),
    rotation: round(rotation),
    flips: `${flipH ? "h" : ""}${flipV ? "v" : ""}`,
  };
}

const read = (pres: PresentationData, id: string) =>
  frameOf(findSlideNode(pres, pres.slides[0].id, id)!.node);

function outline(pres: PresentationData): unknown[] {
  const visit = (node: SlideNode): unknown =>
    node.nodeType === "group"
      ? [
          node.id,
          ...getGroupChildren(pres, pres.slides[0].id, node.id).map(visit),
        ]
      : node.id;
  return pres.slides[0].nodes.map(visit);
}

type Edit = EditOperation extends infer Op
  ? Op extends { slideId: string }
    ? Omit<Op, "slideId">
    : never
  : never;

// Applies an edit, runs the checks on the deck and on a saved copy of it, then checks the undo.
async function edit(
  pres: PresentationData,
  op: Edit,
  check: (pres: PresentationData) => void,
) {
  const before = readTree(pres);
  const outlineBefore = outline(pres);
  const result = await applyEdit(pres, {
    ...op,
    slideId: pres.slides[0].id,
  } as EditOperation);
  check(pres);
  const saved = await writePptx(pres);
  check(
    buildPresentation(
      await readPptx(saved.slice().buffer, { keepSourcePackage: true }),
    ),
  );
  result.undo();
  expect(readTree(pres)).toBe(before);
  expect(outline(pres)).toEqual(outlineBefore);
  return result;
}

describe("nodes inside a group", () => {
  // Twice the size of its child space.
  const scaled = group(10, box(100, 100, 400, 200), box(0, 0, 200, 100), [
    shape(11, box(0, 0, 100, 100)),
    shape(12, box(100, 0, 100, 50)),
  ]);

  it("are placed as they appear on the slide", async () => {
    const pres = await open(scaled);
    expect(outline(pres)).toEqual([["10", "11", "12"]]);
    expect(read(pres, "12")).toMatchObject({ x: 300, y: 100, w: 200, h: 100 });
    const { parents } = findSlideNode(pres, pres.slides[0].id, "12")!;
    expect(parents.map((parent) => parent.id)).toEqual(["10"]);
  });

  it("follow the rotation and flips of nested groups", async () => {
    const pres = await open(
      group(
        10,
        box(0, 0, 200, 100),
        box(0, 0, 200, 100),
        [
          group(
            11,
            box(0, 0, 100, 100),
            box(0, 0, 100, 100),
            [shape(12, box(0, 0, 20, 10), ` rot="${30 * 60000}"`)],
            ` flipH="1"`,
          ),
        ],
        ` rot="${90 * 60000}"`,
      ),
    );
    // The mirror takes the shape's center to (90, 5) and its angle to -30; the turn
    // around (100, 50) then takes them to (145, 40) and 60.
    expect(read(pres, "12")).toEqual({
      x: 135,
      y: 35,
      w: 20,
      h: 10,
      rotation: 60,
      flips: "h",
    });
  });

  it("move in slide coordinates while the group's box follows", async () => {
    const pres = await open(scaled);
    await edit(
      pres,
      { type: "setNodeTransform", nodeId: "12", position: { x: 500, y: 300 } },
      (deck) => {
        expect(read(deck, "11")).toMatchObject({ x: 100, y: 100, w: 200 });
        expect(read(deck, "12")).toMatchObject({ x: 500, y: 300, w: 200 });
        expect(read(deck, "10")).toMatchObject({
          x: 100,
          y: 100,
          w: 600,
          h: 300,
        });
      },
    );
  });

  it("keep their places when one moves in a turned and flipped group", async () => {
    const pres = await open(
      group(
        10,
        box(100, 100, 200, 100),
        box(0, 0, 100, 100),
        [shape(11, box(0, 0, 50, 50)), shape(12, box(50, 50, 50, 50))],
        ` rot="${30 * 60000}" flipV="1"`,
      ),
    );
    const other = read(pres, "11");
    await edit(
      pres,
      {
        type: "setNodeTransform",
        nodeId: "12",
        position: { x: 400, y: 320 },
        size: { w: 60, h: 40 },
        rotation: 75,
      },
      (deck) => {
        expect(read(deck, "12")).toMatchObject({
          x: 400,
          y: 320,
          w: 60,
          h: 40,
          rotation: 75,
        });
        expect(read(deck, "11")).toEqual(other);
      },
    );
  });

  it("take text and fill edits", async () => {
    const pres = await open(scaled);
    await edit(
      pres,
      {
        type: "batch",
        operations: [
          {
            type: "setTextBody",
            slideId: pres.slides[0].id,
            nodeId: "11",
            paragraphs: [
              { sourceParagraphIndex: 0, runs: [{ text: "Changed" }] },
            ],
          },
          {
            type: "setSolidFill",
            slideId: pres.slides[0].id,
            nodeId: "12",
            color: "#FF0000",
          },
        ],
      } as unknown as Edit,
      (deck) => {
        expect(readTree(deck)).toContain("<a:t>Changed</a:t>");
        expect(readTree(deck)).toContain(`<a:srgbClr val="FF0000"/>`);
      },
    );
  });

  it("duplicate, reorder and delete inside the group", async () => {
    const pres = await open(scaled);
    await edit(
      pres,
      { type: "duplicateNode", nodeId: "11", offset: { x: 20, y: 0 } },
      (deck) => {
        expect(outline(deck)).toEqual([["10", "11", "13", "12"]]);
        expect(read(deck, "13")).toMatchObject({ x: 120, y: 100, w: 200 });
      },
    );
    await edit(
      pres,
      { type: "reorderNode", nodeId: "11", order: "front" },
      (deck) => expect(outline(deck)).toEqual([["10", "12", "11"]]),
    );
    await edit(pres, { type: "deleteNode", nodeId: "12" }, (deck) => {
      expect(outline(deck)).toEqual([["10", "11"]]);
      expect(read(deck, "10")).toMatchObject({ x: 100, w: 200, h: 200 });
    });
  });

  it("take the group along when the last one is deleted", async () => {
    const pres = await open(
      shape(2, box(0, 0, 10, 10)),
      group(10, box(0, 0, 50, 50), box(0, 0, 50, 50), [
        group(11, box(0, 0, 50, 50), box(0, 0, 50, 50), [
          shape(12, box(0, 0, 50, 50)),
        ]),
      ]),
    );
    await edit(pres, { type: "deleteNode", nodeId: "12" }, (deck) =>
      expect(outline(deck)).toEqual(["2"]),
    );
  });

  it("are copied where they appear, with the group's fill", async () => {
    const pres = await open(
      group(
        10,
        box(100, 100, 400, 200),
        box(0, 0, 200, 100),
        [
          shape(11, box(0, 0, 100, 100), "", "<a:grpFill/>"),
          shape(12, box(100, 0, 100, 50)),
        ],
        "",
        GREEN,
      ),
    );
    const slideId = pres.slides[0].id;
    const clipboard = await copyNodes(pres, slideId, ["12", "11"]);
    const { createdNodeIds } = await applyEdit(pres, {
      type: "pasteNodes",
      slideId,
      clipboard,
    });
    expect(createdNodeIds).toEqual(["13", "14"]);
    expect(read(pres, "13")).toMatchObject({ x: 100, y: 100, w: 200, h: 200 });
    expect(clipboard.nodes[0]).toContain("00FF00");
    expect(clipboard.nodes[0]).not.toContain("grpFill");
  });
});

describe("grouping", () => {
  it("wraps the shapes in place of the topmost one, turned bounds included", async () => {
    const pres = await open(
      shape(2, box(10, 10, 100, 20), ` rot="${90 * 60000}"`),
      shape(3, box(0, 0, 5, 5)),
      shape(4, box(200, 100, 50, 50)),
      shape(5, box(0, 0, 5, 5)),
    );
    const { createdNodeIds } = await edit(
      pres,
      { type: "groupNodes", nodeIds: ["4", "2"] },
      (deck) => {
        expect(outline(deck)).toEqual(["3", ["6", "2", "4"], "5"]);
        expect(read(deck, "6")).toMatchObject({
          x: 50,
          y: -30,
          w: 200,
          h: 180,
        });
        expect(read(deck, "2")).toMatchObject({ x: 10, y: 10, rotation: 90 });
        expect(readTree(deck)).toContain(
          `<p:nvGrpSpPr><p:cNvPr id="6" name="Group 6"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`,
        );
      },
    );
    expect(createdNodeIds).toEqual(["6"]);
  });

  it("nests inside a group, but not across groups", async () => {
    const pres = await open(
      shape(2, box(0, 0, 10, 10)),
      group(10, box(0, 0, 90, 30), box(0, 0, 30, 10), [
        shape(11, box(0, 0, 10, 10)),
        shape(12, box(10, 0, 10, 10)),
        shape(13, box(20, 0, 10, 10)),
      ]),
    );
    await edit(pres, { type: "groupNodes", nodeIds: ["12", "13"] }, (deck) => {
      expect(outline(deck)).toEqual(["2", ["10", "11", ["14", "12", "13"]]]);
      expect(read(deck, "14")).toMatchObject({ x: 30, y: 0, w: 60, h: 30 });
      expect(read(deck, "13")).toMatchObject({ x: 60, y: 0, w: 30, h: 30 });
    });
    const slideId = pres.slides[0].id;
    expect(canGroupNodes(pres, slideId, ["2", "11"])).toBe(false);
    expect(canGroupNodes(pres, slideId, ["2"])).toBe(false);
  });

  it("leaves placeholders out", async () => {
    const pres = await open(
      shape(2, box(0, 0, 10, 10), "", "", `<p:ph type="title"/>`),
      shape(3, box(0, 0, 10, 10)),
    );
    const slideId = pres.slides[0].id;
    expect(canGroupNodes(pres, slideId, ["2", "3"])).toBe(false);
    const before = readTree(pres);
    await expect(
      applyEdit(pres, { type: "groupNodes", slideId, nodeIds: ["2", "3"] }),
    ).rejects.toThrow(/can't be grouped/);
    expect(readTree(pres)).toBe(before);
  });
});

describe("ungrouping", () => {
  it("leaves every shape where it was", async () => {
    const pres = await open(
      shape(2, box(0, 0, 5, 5)),
      group(
        10,
        box(100, 100, 300, 100),
        box(50, 50, 100, 100),
        [
          shape(11, box(50, 50, 20, 40)),
          shape(12, box(100, 100, 40, 20), ` rot="${90 * 60000}"`),
          group(13, box(60, 60, 30, 30), box(0, 0, 10, 10), [
            shape(14, box(5, 5, 5, 5)),
          ]),
        ],
        ` rot="${20 * 60000}" flipH="1"`,
      ),
      shape(3, box(0, 0, 5, 5)),
    );
    const ids = ["11", "12", "13", "14"];
    const before = ids.map((id) => read(pres, id));
    const { createdNodeIds } = await edit(
      pres,
      { type: "ungroupNode", nodeId: "10" },
      (deck) => {
        expect(outline(deck)).toEqual(["2", "11", "12", ["13", "14"], "3"]);
        expect(ids.map((id) => read(deck, id))).toEqual(before);
      },
    );
    expect(createdNodeIds).toEqual(["11", "12", "13"]);
  });

  it("gives shapes the fill they shared with the group", async () => {
    const pres = await open(
      group(
        10,
        box(0, 0, 50, 50),
        box(0, 0, 50, 50),
        [
          shape(11, box(0, 0, 50, 50), "", "<a:grpFill/>"),
          group(12, box(0, 0, 50, 50), box(0, 0, 50, 50), [
            shape(13, box(0, 0, 50, 50), "", "<a:grpFill/>"),
          ]),
        ],
        "",
        GREEN,
      ),
    );
    await edit(pres, { type: "ungroupNode", nodeId: "10" }, (deck) => {
      const tree = readTree(deck);
      expect(tree.match(/00FF00/g)).toHaveLength(2);
      expect(tree.match(/grpFill/g)).toHaveLength(1);
    });
  });

  it("undoes a group followed by an ungroup", async () => {
    const pres = await open(
      shape(2, box(1, 2, 10, 10)),
      shape(3, box(30, 40, 10, 10)),
    );
    const before = readTree(pres);
    const slideId = pres.slides[0].id;
    const grouped = await applyEdit(pres, {
      type: "groupNodes",
      slideId,
      nodeIds: ["2", "3"],
    });
    const nodeId = grouped.createdNodeIds![0];
    expect(canUngroupNode(pres, slideId, nodeId)).toBe(true);
    expect(canUngroupNode(pres, slideId, "2")).toBe(false);
    const ungrouped = await applyEdit(pres, {
      type: "ungroupNode",
      slideId,
      nodeId,
    });
    expect(readTree(pres)).toBe(before);
    ungrouped.undo();
    expect(outline(pres)).toEqual([[nodeId, "2", "3"]]);
    grouped.undo();
    expect(readTree(pres)).toBe(before);
  });
});

describe("a table inside a group", () => {
  const table = (id: number) =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(box(0, 0, 100, 50)).replaceAll("a:xfrm", "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${50 * PX}"/><a:gridCol w="${50 * PX}"/></a:tblGrid><a:tr h="${50 * PX}">${"<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>".repeat(2)}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const rowsOf = (pres: PresentationData) =>
    (
      findSlideNode(pres, pres.slides[0].id, "11")!.node as unknown as {
        rows: unknown[];
      }
    ).rows.length;

  it.each([1, 2])("keeps every edit, %i deep", async (depth) => {
    const inner = group(10, box(0, 0, 100, 50), box(0, 0, 100, 50), [
      table(11),
    ]);
    const pres = await open(
      depth === 1
        ? inner
        : group(20, box(0, 0, 100, 50), box(0, 0, 100, 50), [inner]),
    );
    const slideId = pres.slides[0].id;
    const first = await applyEdit(pres, {
      type: "insertTableRow",
      slideId,
      nodeId: "11",
      index: 1,
    });
    await edit(
      pres,
      { type: "insertTableRow", nodeId: "11", index: 2 },
      (deck) => {
        expect(rowsOf(deck)).toBe(3);
        expect(read(deck, "10").h).toBe(150);
        if (depth === 2) expect(read(deck, "20").h).toBe(150);
      },
    );
    await edit(
      pres,
      {
        type: "setTextBody",
        nodeId: "11",
        cell: { row: 1, column: 0 },
        paragraphs: [{ sourceParagraphIndex: 0, runs: [{ text: "Typed" }] }],
      },
      (deck) => expect(readTree(deck)).toContain("Typed"),
    );
    first.undo();
    expect(rowsOf(pres)).toBe(1);
  });
});

describe("content the renderer leaves out", () => {
  const INK = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:contentPart r:id="rId9"><p14:nvContentPartPr><p14:cNvPr id="30" name="Ink"/></p14:nvContentPartPr><p14:xfrm><a:off x="0" y="0"/><a:ext cx="${50 * PX}" cy="${50 * PX}"/></p14:xfrm></p:contentPart></mc:Choice><mc:Fallback>${shape(30, box(0, 0, 50, 50))}</mc:Fallback></mc:AlternateContent>`;
  const OLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="31" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(box(50, 0, 50, 50)).replaceAll("a:xfrm", "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"/></a:graphic></p:graphicFrame>`;
  const holder = (...children: string[]) =>
    group(10, box(300, 300, 200, 100), box(0, 0, 100, 50), children);
  const at = (x: number, y: number) => `x="${x * PX}" y="${y * PX}"`;

  it("moves out of a group where it was", async () => {
    const pres = await open(holder(shape(11, box(0, 0, 50, 50)), INK, OLE));
    await edit(pres, { type: "ungroupNode", nodeId: "10" }, (deck) => {
      const tree = readTree(deck);
      expect(tree).not.toContain("grpSp>");
      // The shape, and both forms of the ink.
      expect(tree.split(at(300, 300))).toHaveLength(4);
      expect(tree.split(at(400, 300))).toHaveLength(2);
    });
  });

  it("stays when the last shape beside it is deleted", async () => {
    const pres = await open(holder(shape(11, box(0, 0, 50, 50)), INK));
    await edit(pres, { type: "deleteNode", nodeId: "11" }, (deck) => {
      expect(readTree(deck)).toContain("contentPart");
      expect(outline(deck)).toEqual([["10"]]);
    });
  });
});

it("keeps the other shapes of a turned group in a stretched one in place", async () => {
  const pres = await open(
    group(10, box(0, 0, 800, 200), box(0, 0, 400, 200), [
      group(
        11,
        box(100, 50, 100, 100),
        box(0, 0, 100, 100),
        [shape(12, box(0, 0, 40, 40)), shape(13, box(60, 60, 40, 40))],
        ` rot="${45 * 60000}"`,
      ),
    ]),
  );
  const sibling = read(pres, "13");
  const { x, y } = read(pres, "12");
  await edit(
    pres,
    {
      type: "setNodeTransform",
      nodeId: "12",
      position: { x: x + 100, y },
    },
    (deck) => {
      expect(read(deck, "12").x).toBeCloseTo(x + 100, 1);
      expect(read(deck, "12").y).toBeCloseTo(y, 1);
      expect(read(deck, "13")).toEqual(sibling);
    },
  );
});

it("ungroups a turned group in a stretched one without moving its shapes", async () => {
  const pres = await open(
    group(10, box(0, 0, 400, 200), box(0, 0, 200, 200), [
      group(
        11,
        box(20, 20, 100, 60),
        box(0, 0, 100, 60),
        [shape(12, box(0, 0, 40, 40)), shape(13, box(60, 20, 40, 40))],
        ` rot="${45 * 60000}"`,
      ),
    ]),
  );
  const before = ["12", "13"].map((id) => read(pres, id));
  await edit(pres, { type: "ungroupNode", nodeId: "11" }, (deck) => {
    ["12", "13"].forEach((id, index) => {
      const { x, y } = read(deck, id);
      expect(x).toBeCloseTo(before[index].x, 1);
      expect(y).toBeCloseTo(before[index].y, 1);
    });
  });
});

it("undoes a move in a group that leaves out its child space", async () => {
  const pres = await open(
    group(10, box(0, 0, 100, 100), box(0, 0, 100, 100), [
      shape(11, box(0, 0, 40, 40)),
      shape(12, box(60, 60, 40, 40)),
    ]).replace(/<a:chOff[^>]*><a:chExt[^>]*>/, ""),
  );
  // Only the slide's own tree has one.
  expect(readTree(pres).match(/chOff/g)).toHaveLength(1);
  // `edit` compares the XML after the undo.
  await edit(
    pres,
    { type: "setNodeTransform", nodeId: "11", position: { x: 200, y: 0 } },
    (deck) => expect(read(deck, "12").x).toBe(60),
  );
});

it("moves a grouped shape past a sibling that isn't rendered", async () => {
  const hidden = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="Object"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(box(0, 0, 5, 5)).replaceAll("a:xfrm", "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"/></a:graphic></p:graphicFrame>`;
  const pres = await open(
    group(10, box(0, 0, 50, 50), box(0, 0, 50, 50), [
      shape(11, box(0, 0, 50, 50)),
      hidden,
      shape(12, box(0, 0, 50, 50)),
    ]),
  );
  await edit(
    pres,
    { type: "reorderNode", nodeId: "11", order: "forward" },
    (deck) => expect(outline(deck)).toEqual([["10", "12", "11"]]),
  );
});

describe("shape ids", () => {
  it("are made unique, so edits reach the shape that was picked", async () => {
    const slide = [
      group(10, box(0, 0, 90, 30), box(0, 0, 90, 30), [
        shape(5, box(0, 0, 10, 10)),
        shape(6, box(20, 0, 10, 10)),
      ]),
      shape(5, box(200, 0, 10, 10)),
      shape(1, box(300, 0, 10, 10)),
    ];
    const pres = await open(...slide);
    expect(outline(pres)).toEqual([["10", "5", "6"], "11", "1"]);
    await edit(pres, { type: "deleteNode", nodeId: "5" }, (deck) => {
      expect(outline(deck)).toEqual([["10", "6"], "11", "1"]);
      expect(read(deck, "11")).toMatchObject({ x: 200 });
    });
  });

  it("keep a repeated group's connectors on its own shapes", async () => {
    const connector = (id: number) =>
      `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Line"/><p:cNvCxnSpPr><a:stCxn id="5" idx="0"/><a:endCxn id="6" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(box(0, 0, 30, 10))}</p:spPr></p:cxnSp>`;
    const repeated = group(4, box(0, 0, 90, 30), box(0, 0, 90, 30), [
      shape(5, box(0, 0, 10, 10)),
      shape(6, box(20, 0, 10, 10)),
      connector(7),
    ]);
    const pres = await open(repeated, repeated);
    expect(outline(pres)).toEqual([
      ["4", "5", "6", "7"],
      ["8", "9", "10", "11"],
    ]);
    const ends = [...readTree(pres).matchAll(/<a:(?:st|end)Cxn id="(\d+)"/g)];
    expect(ends.map(([, id]) => id)).toEqual(["5", "6", "9", "10"]);
  });

  it("keep connectors on the closest shape that had their id", async () => {
    const line = `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="7" name="Line"/><p:cNvCxnSpPr><a:stCxn id="5" idx="0"/><a:endCxn id="6" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>${xfrm(box(0, 0, 30, 10))}</p:spPr></p:cxnSp>`;
    const area = box(0, 0, 90, 30);
    const [five, six] = [5, 6].map((id) => shape(id, box(id * 5, 0, 10, 10)));
    const readEnds = async (...shapes: string[]) =>
      [
        ...readTree(await open(...shapes)).matchAll(
          /<a:(?:st|end)Cxn id="(\d+)"/g,
        ),
      ].map(([, id]) => id);
    expect(
      await readEnds(group(4, area, area, [five, six, line, five])),
    ).toEqual(["5", "6"]);
    expect(
      await readEnds(
        group(4, area, area, [group(8, area, area, [five, six, line]), five]),
      ),
    ).toEqual(["5", "6"]);
    const nested = group(4, area, area, [
      group(8, area, area, [five]),
      six,
      line,
    ]);
    const pres = await open(nested, nested);
    expect(outline(pres)).toEqual([
      ["4", ["8", "5"], "6", "7"],
      ["9", ["10", "11"], "12", "13"],
    ]);
    expect(await readEnds(nested, nested)).toEqual(["5", "6", "11", "12"]);
  });

  it("stay shared between a choice and its fallback", async () => {
    const versions = (id: number, x: number) =>
      `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p14">${shape(id, box(x, 0, 10, 10))}</mc:Choice><mc:Fallback>${shape(id, box(x, 0, 10, 10))}</mc:Fallback></mc:AlternateContent>`;
    const pres = await open(versions(4, 0), versions(4, 50));
    const ids = [
      ...readTree(pres).matchAll(/<p:cNvPr id="(\d+)" name="Shape/g),
    ];
    expect(ids.map(([, id]) => id)).toEqual(["4", "4", "5", "5"]);
  });
});

describe("animations", () => {
  let timeId = 0;
  const cTn = (attrs: string, children: string) =>
    `<p:cTn id="${++timeId}" ${attrs}>${children}</p:cTn>`;
  const step = (...children: string[]) =>
    `<p:par>${cTn('fill="hold"', `<p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>${children.join("")}</p:childTnLst>`)}</p:par>`;
  const effect = (spid: number, nodeType: string) =>
    `<p:par>${cTn(
      `presetID="10" presetClass="entr" grpId="0" nodeType="${nodeType}"`,
      `<p:childTnLst><p:set><p:cBhvr>${cTn('dur="1"', "")}<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:set><p:animEffect filter="fade"><p:cBhvr>${cTn('dur="500"', "")}<p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst>`,
    )}</p:par>`;
  const mainSequence = (...steps: string[]) =>
    `<p:seq>${cTn('nodeType="mainSeq"', `<p:childTnLst>${steps.join("")}</p:childTnLst>`)}<p:nextCondLst><p:cond evt="onNext"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
  const onClickOf = (spid: number, ...steps: string[]) => {
    const condition = `<p:cond evt="onClick"><p:tgtEl><p:spTgt spid="${spid}"/></p:tgtEl></p:cond>`;
    return `<p:seq>${cTn('nodeType="interactiveSeq"', `<p:stCondLst>${condition}</p:stCondLst><p:childTnLst>${steps.join("")}</p:childTnLst>`)}<p:nextCondLst>${condition}</p:nextCondLst></p:seq>`;
  };
  const build = (spid: number) => `<p:bldP spid="${spid}" grpId="0"/>`;

  async function openAnimated(
    shapes: string[],
    nodes: string,
    builds: string,
  ): Promise<PresentationData> {
    const pres = await open(...shapes);
    const root = pres.sourcePackage!.getXmlRoot(pres.slides[0].id)!.element!;
    const timing = parseXml(
      `<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>${cTn('nodeType="tmRoot"', `<p:childTnLst>${nodes}</p:childTnLst>`)}</p:par></p:tnLst>${builds && `<p:bldLst>${builds}</p:bldLst>`}</p:timing>`,
    ).element!;
    root.append(root.ownerDocument.importNode(timing, true));
    return pres;
  }

  function timingOf(pres: PresentationData): Element | undefined {
    const root = pres.sourcePackage!.getXmlRoot(pres.slides[0].id)!.element!;
    return root.getElementsByTagName("p:timing")[0];
  }

  function readTargets(pres: PresentationData) {
    const root = pres.sourcePackage!.getXmlRoot(pres.slides[0].id)!.element!;
    const read = (name: string) => [
      ...new Set(
        Array.from(root.getElementsByTagName(name), (element) =>
          element.getAttribute("spid"),
        ),
      ),
    ];
    return { targets: read("p:spTgt"), builds: read("p:bldP") };
  }

  function expectNoEmptyLists(pres: PresentationData) {
    for (const name of ["p:tnLst", "p:childTnLst", "p:bldLst"]) {
      for (const list of timingOf(pres)?.getElementsByTagName(name) ?? [])
        expect(list.children.length).toBeGreaterThan(0);
    }
  }

  async function editAnimated(
    pres: PresentationData,
    op: Edit,
    check: (pres: PresentationData) => void,
  ) {
    const before = timingOf(pres)!.outerHTML;
    await edit(pres, op, (deck) => {
      check(deck);
      expectNoEmptyLists(deck);
    });
    expect(timingOf(pres)!.outerHTML).toBe(before);
  }

  const pair = group(10, box(0, 0, 90, 30), box(0, 0, 90, 30), [
    shape(11, box(0, 0, 10, 10)),
    shape(12, box(20, 0, 10, 10)),
  ]);

  it("of a group go when it is ungrouped, and the others stay", async () => {
    const pres = await openAnimated(
      [pair, shape(2, box(100, 0, 10, 10))],
      mainSequence(
        step(effect(10, "clickEffect"), effect(2, "withEffect")),
        step(effect(10, "clickEffect")),
      ),
      build(10) + build(2),
    );
    await editAnimated(pres, { type: "ungroupNode", nodeId: "10" }, (deck) => {
      expect(readTargets(deck)).toEqual({ targets: ["2"], builds: ["2"] });
      const timing = timingOf(deck)!.outerHTML;
      // What played along with the group still waits for the click.
      expect(timing).toContain('nodeType="clickEffect"');
      expect(timing).not.toContain('nodeType="withEffect"');
      expect(timing.match(/delay="indefinite"/g)).toHaveLength(1);
    });
  });

  it("play from the click when the effect before them goes", async () => {
    // As PowerPoint nests a click's effects, the second one after the first.
    const effectGroup = (delay: number, ...effects: string[]) =>
      `<p:par>${cTn('fill="hold"', `<p:stCondLst><p:cond delay="${delay}"/></p:stCondLst><p:childTnLst>${effects.join("")}</p:childTnLst>`)}</p:par>`;
    const pres = await openAnimated(
      [2, 3, 4].map((id) => shape(id, box(id * 20, 0, 10, 10))),
      mainSequence(
        step(
          effectGroup(0, effect(2, "clickEffect")),
          effectGroup(500, effect(3, "afterEffect")),
          effectGroup(1000, effect(4, "afterEffect")),
        ),
      ),
      build(2) + build(3) + build(4),
    );
    const readSteps = (deck: PresentationData) =>
      [
        ...timingOf(deck)!.outerHTML.matchAll(
          /delay="(\d+)"|nodeType="(\w+Effect)"/g,
        ),
      ].map(([, delay, type]) => delay ?? type);
    await editAnimated(pres, { type: "deleteNode", nodeId: "2" }, (deck) =>
      expect(readSteps(deck)).toEqual([
        "0",
        "clickEffect",
        "500",
        "afterEffect",
      ]),
    );
    await editAnimated(pres, { type: "deleteNode", nodeId: "3" }, (deck) =>
      expect(readSteps(deck)).toEqual([
        "0",
        "clickEffect",
        "500",
        "afterEffect",
      ]),
    );
  });

  it("go from both versions of a timing, and with an id the slide's tree repeats", async () => {
    const pres = await openAnimated(
      [shape(1, box(0, 0, 10, 10)), shape(2, box(20, 0, 10, 10))],
      mainSequence(
        step(effect(1, "clickEffect")),
        step(effect(2, "clickEffect")),
      ),
      build(1) + build(2),
    );
    const timing = timingOf(pres)!;
    const doc = timing.ownerDocument;
    const create = (name: string) =>
      doc.createElementNS(
        "http://schemas.openxmlformats.org/markup-compatibility/2006",
        `mc:${name}`,
      );
    const versions = create("AlternateContent");
    timing.replaceWith(versions);
    for (const name of ["Choice", "Fallback"]) {
      const branch = create(name);
      branch.append(timing.cloneNode(true));
      versions.append(branch);
    }
    await edit(pres, { type: "deleteNode", nodeId: "1" }, (deck) =>
      expect(readTargets(deck)).toEqual({ targets: ["2"], builds: ["2"] }),
    );
  });

  it("go with a placeholder a new layout has no room for", async () => {
    const empty = shape(
      5,
      box(0, 0, 10, 10),
      "",
      "",
      '<p:ph type="body" idx="70"/>',
    ).replace("Text 5", "");
    const pres = await openAnimated(
      [empty, shape(2, box(20, 0, 10, 10))],
      mainSequence(
        step(effect(5, "clickEffect")),
        step(effect(2, "clickEffect")),
      ),
      build(5) + build(2),
    );
    const [layoutId] = pres.layouts.keys();
    await editAnimated(pres, { type: "setSlideLayout", layoutId }, (deck) => {
      expect(outline(deck)).not.toContain("5");
      expect(readTargets(deck)).toEqual({ targets: ["2"], builds: ["2"] });
    });
  });

  it("go with the last animated shape", async () => {
    const pres = await openAnimated(
      [pair],
      mainSequence(step(effect(10, "clickEffect"))),
      "",
    );
    await editAnimated(pres, { type: "ungroupNode", nodeId: "10" }, (deck) =>
      expect(timingOf(deck)).toBeUndefined(),
    );
  });

  it("of shapes go when they are grouped, but media still plays", async () => {
    const video = `<p:pic><p:nvPicPr><p:cNvPr id="4" name="Video"/><p:cNvPicPr/><p:nvPr><a:videoFile r:link="rId9"/></p:nvPr></p:nvPicPr><p:blipFill/><p:spPr>${xfrm(box(50, 0, 10, 10))}</p:spPr></p:pic>`;
    const pres = await openAnimated(
      [shape(2, box(0, 0, 10, 10)), shape(3, box(20, 0, 10, 10)), video],
      mainSequence(step(effect(2, "clickEffect"))) +
        `<p:video><p:cMediaNode>${cTn("", "")}<p:tgtEl><p:spTgt spid="4"/></p:tgtEl></p:cMediaNode></p:video>`,
      build(2),
    );
    await editAnimated(
      pres,
      { type: "groupNodes", nodeIds: ["2", "3", "4"] },
      (deck) =>
        expect(readTargets(deck)).toEqual({ targets: ["4"], builds: [] }),
    );
  });

  it("go when their shape or their trigger is deleted", async () => {
    const pres = await openAnimated(
      [pair, shape(2, box(100, 0, 10, 10)), shape(3, box(120, 0, 10, 10))],
      mainSequence(
        step(effect(3, "clickEffect")),
        step(effect(12, "clickEffect")),
      ) + onClickOf(2, step(effect(3, "clickEffect"))),
      build(3),
    );
    await editAnimated(pres, { type: "deleteNode", nodeId: "2" }, (deck) =>
      expect(readTargets(deck)).toEqual({
        targets: ["3", "12"],
        builds: ["3"],
      }),
    );
    timingOf(pres)!
      .getElementsByTagName("p:seq")[0]
      .getElementsByTagName("p:par")[0]
      .remove();
    // The trigger's effect was the last one on the third shape.
    await editAnimated(pres, { type: "deleteNode", nodeId: "2" }, (deck) =>
      expect(readTargets(deck)).toEqual({ targets: ["12"], builds: [] }),
    );
    await editAnimated(pres, { type: "deleteNode", nodeId: "10" }, (deck) =>
      expect(readTargets(deck)).toEqual({ targets: ["2", "3"], builds: ["3"] }),
    );
  });
});

it("keeps a table's own flips when it moves in a flipped group", async () => {
  const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="11" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(box(0, 0, 50, 50)).replaceAll("a:xfrm", "p:xfrm")}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${50 * PX}"/></a:tblGrid></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;
  const pres = await open(
    group(
      10,
      box(0, 0, 100, 50),
      box(0, 0, 100, 50),
      [table, shape(12, box(50, 0, 50, 50))],
      ' flipH="1"',
    ),
  );
  for (const x of [60, 70]) {
    const move = {
      type: "setNodeTransform" as const,
      nodeId: "11",
      position: { x, y: 0 },
    };
    await edit(pres, move, (deck) => {
      expect(readTree(deck).match(/flipH/g)).toHaveLength(1);
      expect(read(deck, "11")).toMatchObject({ x, flips: "" });
    });
  }
});

it("passes a shared fill on to a new group inside the group", async () => {
  const pres = await open(
    group(
      10,
      box(0, 0, 90, 30),
      box(0, 0, 90, 30),
      [
        shape(11, box(0, 0, 10, 10), "", "<a:grpFill/>"),
        shape(12, box(20, 0, 10, 10)),
        shape(13, box(40, 0, 10, 10)),
      ],
      "",
      GREEN,
    ),
  );
  await edit(pres, { type: "groupNodes", nodeIds: ["11", "12"] }, (deck) =>
    expect(readTree(deck)).toMatch(/<\/a:xfrm><a:grpFill\/><\/p:grpSpPr>/),
  );
  await edit(pres, { type: "groupNodes", nodeIds: ["12", "13"] }, (deck) =>
    expect(readTree(deck).match(/grpFill/g)).toHaveLength(1),
  );
});
