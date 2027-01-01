// @vitest-environment jsdom
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import type { EditOperation } from "../../edit/operation";
import { applyEdit, copyNodes } from "../../edit/operation";
import type { ChartNodeData } from "../../model/nodes/chart";
import type { PresentationData } from "../../model/presentation";
import { buildPresentation } from "../../model/presentation";
import { parseRels, resolveRelTarget } from "../../ooxml/rel";
import { writePptx } from "../../ooxml/writer";
import { parseXml } from "../../ooxml/xml";
import { readPptx } from "../../ooxml/zip";
import { renderSlide } from "../../renderer/slide";
import {
  buildGraphicFramesPptx,
  chartFrame,
  doubledGroup,
  rectangle,
  sheetFrame,
  slideLink,
  smartArtFrame,
} from "../fixtures/graphic-frames-pptx";

async function parse(buffer: ArrayBuffer): Promise<PresentationData> {
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

async function open(
  first?: string[],
  second?: string[],
): Promise<PresentationData> {
  return parse(await buildGraphicFramesPptx(first, second));
}

const directory = (path: string) => path.split("/").slice(0, -1).join("/");

// Every relationship, relationship id and content type has to lead somewhere, once.
async function findPackageProblems(zip: JSZip): Promise<string[]> {
  const problems: string[] = [];
  const paths = Object.values(zip.files).flatMap(({ dir, name }) =>
    dir || name === "[Content_Types].xml" ? [] : [name],
  );
  const types = parseXml(
    await zip.file("[Content_Types].xml")!.async("string"),
  );
  const parts = types
    .children("Override")
    .map((entry) => entry.attr("PartName")!.slice(1));
  const extensions = types
    .children("Default")
    .map((entry) => entry.attr("Extension")!);
  for (const entries of [parts, extensions])
    if (new Set(entries).size !== entries.length)
      problems.push("a content type is listed twice");
  for (const part of parts)
    if (!paths.includes(part)) problems.push(`${part} is listed but missing`);
  for (const path of paths)
    if (!parts.includes(path) && !extensions.includes(path.split(".").pop()!))
      problems.push(`${path} has no content type`);

  for (const path of paths) {
    if (!path.endsWith(".rels")) continue;
    const text = await zip.file(path)!.async("string");
    const rels = parseRels(text);
    if (rels.size !== parseXml(text).children("Relationship").length)
      problems.push(`${path} repeats an id`);
    const base = directory(directory(path));
    for (const { target } of rels.values())
      if (!paths.includes(resolveRelTarget(base, target)))
        problems.push(`${path} leads to missing ${target}`);
    const owner = zip.file(path.replace("_rels/", "").replace(/\.rels$/, ""));
    if (!owner) continue;
    const ids = [
      ...(await owner.async("string")).matchAll(/\s(?:r:\w+|relId)="([^"]*)"/g),
    ].map((match) => match[1]);
    if (path.includes("/diagrams/")) continue;
    for (const id of ids)
      if (!rels.has(id)) problems.push(`${owner.name} uses missing ${id}`);
  }
  return problems;
}

async function save(pres: PresentationData) {
  const saved = await writePptx(pres);
  const zip = await JSZip.loadAsync(saved);
  expect(await findPackageProblems(zip)).toEqual([]);
  return { zip, reopened: await parse(saved.slice().buffer) };
}

// What each object on a slide shows: its kind, box and, for a diagram, the
// widths its shapes are drawn at.
function describeSlide(pres: PresentationData, index: number): unknown[] {
  const slide = pres.slides[index];
  const handle = renderSlide(pres, slide);
  const shown = slide.nodes.map((node) => {
    const { position, size } = node;
    const box = [position.x, position.y, size.w, size.h].map(Math.round);
    if (node.nodeType === "chart") {
      const chart = pres.charts.get((node as ChartNodeData).chartPath);
      return [
        "chart",
        box,
        chart?.element?.getElementsByTagName("c:ser").length,
      ];
    }
    const drawn = handle.element.querySelectorAll(
      `[data-pptx-node-id="${node.id}"] > *`,
    );
    const widths =
      node.nodeType === "group"
        ? [...drawn].map((child) =>
            Math.round(parseFloat((child as HTMLElement).style.width)),
          )
        : [];
    return [node.nodeType, box, ...widths];
  });
  handle.dispose();
  return shown;
}

const cut = (
  pres: PresentationData,
  slideId: string,
  nodeIds: string[],
): Promise<unknown> =>
  applyEdit(pres, {
    type: "batch",
    operations: nodeIds.map((nodeId) => ({
      type: "deleteNode",
      slideId,
      nodeId,
    })),
  });

const OBJECTS = [
  { name: "a chart", id: "2", shown: ["chart", [80, 60, 480, 270], 1] },
  {
    name: "SmartArt",
    id: "3",
    shown: ["group", [80, 400, 480, 200], 140, 140, 140],
  },
  {
    name: "an embedded sheet",
    id: "4",
    shown: ["picture", [720, 60, 360, 200]],
  },
];
const RECTANGLE = ["shape", [720, 400, 200, 120]];

describe.each(OBJECTS)("cutting and pasting $name", ({ id, shown }) => {
  it.each([
    { where: "the same slide", to: 0 },
    { where: "another slide", to: 1 },
  ])("works on $where, through save, undo and redo", async ({ to }) => {
    const pres = await open();
    const [source, target] = [pres.slides[0], pres.slides[to]];
    const copied = copyNodes(pres, source.id, [id]);
    await cut(pres, source.id, [id]);
    const clipboard = await copied;
    expect(clipboard.omittedNodeIds).toEqual([]);

    const before = await save(pres);
    const shownBefore = describeSlide(pres, to);
    const paste: EditOperation = {
      type: "pasteNodes",
      slideId: target.id,
      clipboard,
    };
    const result = await applyEdit(pres, paste);
    expect(result.createdNodeIds).toHaveLength(1);
    const after = [...shownBefore, shown];
    expect(describeSlide(pres, to)).toEqual(after);
    expect(describeSlide((await save(pres)).reopened, to)).toEqual(after);

    result.undo();
    expect(describeSlide(pres, to)).toEqual(shownBefore);
    const undone = await save(pres);
    expect(Object.keys(undone.zip.files)).toEqual(
      Object.keys(before.zip.files),
    );

    await applyEdit(pres, paste);
    expect(describeSlide((await save(pres)).reopened, to)).toEqual(after);
  });

  it("works in another deck, pasted twice", async () => {
    const source = await open();
    const clipboard = await copyNodes(source, source.slides[0].id, [id]);
    const target = await open([rectangle(2)], []);
    for (let index = 0; index < 2; index++)
      await applyEdit(target, {
        type: "pasteNodes",
        slideId: target.slides[0].id,
        clipboard,
      });
    const after = [RECTANGLE, shown, shown];
    expect(describeSlide(target, 0)).toEqual(after);
    expect(describeSlide((await save(target)).reopened, 0)).toEqual(after);
  });

  it("works after its slide is deleted", async () => {
    const pres = await open();
    const clipboard = await copyNodes(pres, pres.slides[0].id, [id]);
    await applyEdit(pres, { type: "deleteSlide", slideId: pres.slides[0].id });
    await applyEdit(pres, {
      type: "pasteNodes",
      slideId: pres.slides[0].id,
      clipboard,
    });
    expect(describeSlide((await save(pres)).reopened, 0)).toContainEqual(shown);
  });
});

it("pastes a mixed selection and a group in one step", async () => {
  const group = doubledGroup(
    20,
    [
      chartFrame(21, [0, 0, 100, 100]),
      smartArtFrame(22, [100, 0, 100, 100]),
      sheetFrame(23, [200, 0, 100, 100]),
    ].join(""),
  );
  const pres = await open([rectangle(2), chartFrame(3), group], []);
  const [source, target] = pres.slides;
  const clipboard = await copyNodes(pres, source.id, ["2", "3", "20"]);
  const result = await applyEdit(pres, {
    type: "pasteNodes",
    slideId: target.id,
    clipboard,
  });
  const shown = describeSlide(pres, 0);
  expect(describeSlide(pres, 1)).toEqual(shown);
  expect(describeSlide((await save(pres)).reopened, 1)).toEqual(shown);

  result.undo();
  expect(target.nodes).toEqual([]);
});

it("keeps the scale of SmartArt copied out of a stretched group", async () => {
  const group = doubledGroup(
    20,
    smartArtFrame(21, [0, 0, 200, 200]) + rectangle(22),
  );
  const pres = await open([group], []);
  const [source, target] = pres.slides;
  const clipboard = await copyNodes(pres, source.id, ["21"]);
  await applyEdit(pres, { type: "pasteNodes", slideId: target.id, clipboard });
  const shown = [["group", [0, 0, 400, 400], 280, 280, 280]];
  expect(describeSlide(pres, 1)).toEqual(shown);
  expect(describeSlide((await save(pres)).reopened, 1)).toEqual(shown);
});

it("pastes SmartArt as it was copied when the original changes", async () => {
  const pres = await open();
  const slideId = pres.slides[0].id;
  const resize = (nodeId: string, w: number) =>
    applyEdit(pres, {
      type: "setNodeTransform",
      slideId,
      nodeId,
      size: { w, h: 200 },
    });
  const copied = copyNodes(pres, slideId, ["3"]);
  await resize("3", 960);
  const { createdNodeIds } = await applyEdit(pres, {
    type: "pasteNodes",
    slideId,
    clipboard: await copied,
  });
  expect(describeSlide(pres, 0).at(-1)).toEqual(OBJECTS[1].shown);

  await resize(createdNodeIds![0], 240);
  const { reopened } = await save(pres);
  expect(describeSlide(reopened, 0)[1]).toEqual([
    "group",
    [80, 400, 960, 200],
    280,
    280,
    280,
  ]);
  expect(describeSlide(reopened, 0).at(-1)).toEqual([
    "group",
    [80, 400, 240, 200],
    70,
    70,
    70,
  ]);
});

it("resizes duplicated SmartArt without the original", async () => {
  const pres = await open();
  const slideId = pres.slides[0].id;
  const { createdNodeIds } = await applyEdit(pres, {
    type: "duplicateNode",
    slideId,
    nodeId: "3",
    offset: { x: 0, y: 0 },
  });
  await applyEdit(pres, {
    type: "setNodeTransform",
    slideId,
    nodeId: createdNodeIds![0],
    size: { w: 960, h: 200 },
  });
  const diagrams = describeSlide((await save(pres)).reopened, 0).slice(1, 3);
  expect(diagrams).toEqual([
    OBJECTS[1].shown,
    ["group", [80, 400, 960, 200], 280, 280, 280],
  ]);
});

it("keeps workbooks apart when their names differ only in letters it replaces", async () => {
  const names = ["工作表1", "工作簿1"].map(
    (name) => `ppt/embeddings/${name}.xlsx`,
  );
  const zip = await JSZip.loadAsync(
    await buildGraphicFramesPptx([
      sheetFrame(2),
      sheetFrame(3).replaceAll('r:id="rId8"', 'r:id="rId11"'),
    ]),
  );
  for (const name of names) zip.file(name, name);
  const relsPath = "ppt/slides/_rels/slide1.xml.rels";
  const rels = await zip.file(relsPath)!.async("string");
  const packageRel = /<Relationship Id="rId8"[^>]*>/.exec(rels)![0];
  const relTo = (id: string, name: string) =>
    packageRel
      .replace("rId8", id)
      .replace(/Target="[^"]*"/, `Target="/${name}"`);
  zip.file(
    relsPath,
    rels.replace(
      packageRel,
      relTo("rId8", names[0]) + relTo("rId11", names[1]),
    ),
  );
  const pres = await parse(await zip.generateAsync({ type: "arraybuffer" }));
  const [source, target] = pres.slides;
  await applyEdit(pres, {
    type: "pasteNodes",
    slideId: target.id,
    clipboard: await copyNodes(pres, source.id, ["2", "3"]),
  });
  const saved = await save(pres);
  const pasted = [...target.rels.values()]
    .filter(({ target: path }) => path.startsWith("/ppt/embeddings/"))
    .map(({ target: path }) => saved.zip.file(path.slice(1))!.async("string"));
  expect(await Promise.all(pasted)).toEqual(names);
});

it("declares the prefixes an embedded object's XML relies on", async () => {
  const declaration = ` xmlns:v="urn:schemas-microsoft-com:vml"`;
  const group = doubledGroup(
    20,
    sheetFrame(21).replace(declaration, "") + rectangle(22),
  ).replace("<p:grpSp>", `<p:grpSp${declaration}>`);
  const pres = await open([group]);
  const { nodes } = await copyNodes(pres, pres.slides[0].id, ["21"]);
  expect(nodes[0]).toContain(declaration);
});

it("lists what it can't copy whole", async () => {
  const pres = await open([
    slideLink(2),
    doubledGroup(3, sheetFrame(4, undefined, false)),
    rectangle(5),
  ]);
  const clipboard = await copyNodes(pres, pres.slides[0].id, ["2", "3", "5"]);
  expect(clipboard.omittedNodeIds).toEqual(["2", "3"]);
  expect(clipboard.nodes).toHaveLength(1);
});
