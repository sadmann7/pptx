// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes like `r:id` on `p:sldId`.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import type { EditOperation } from "../../edit/operation";
import { applyEdit, copyNodes } from "../../edit/operation";
import { removeChild } from "../../edit/xml-mutation";
import { buildPresentation } from "../../model/presentation";
import {
  isExternalTargetMode,
  parseRels,
  resolveRelTarget,
} from "../../ooxml/rel";
import { writePptx } from "../../ooxml/writer";
import { parseXml } from "../../ooxml/xml";
import { readPptx } from "../../ooxml/zip";
import { CHART_GRAPHIC_FRAME, BAR_CHART_XML } from "../fixtures/chart-pptx";
import { buildCustomPptx, fakePngBytes } from "../fixtures/fixture-extras";
import {
  chartFrame,
  sheetFrame,
  smartArtFrame,
} from "../fixtures/graphic-frames-pptx";

const REL_BASE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NAMESPACES = `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_BASE}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"`;
const JUMP = 'action="ppaction://hlinksldjump"';

function relsXml(...rels: [id: string, type: string, target: string][]) {
  return `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels
    .map(
      ([id, type, target]) =>
        `<Relationship Id="${id}" Type="${type.includes(":") ? type : `${REL_BASE}/${type}`}" Target="${target}"/>`,
    )
    .join("")}</Relationships>`;
}

function linkedShape(id: number, rId: string): string {
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Link ${id}"><a:hlinkClick r:id="${rId}" ${JUMP}/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>`;
}

function picture(id: number, rId: string, link = ""): string {
  return `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Picture ${id}">${link}</p:cNvPr><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`;
}

const SLIDE_ZOOM = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:pslz="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom" Requires="pslz"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="9" name="Slide Zoom 9"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom"><pslz:sldZm><pslz:sldZmObj sldId="257" cId="1"/></pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback>${picture(9, "rId4", `<a:hlinkClick r:id="rId3" ${JUMP}/>`)}</mc:Fallback></mc:AlternateContent>`;

function notesXml(shape = ""): string {
  return `<p:notes ${NAMESPACES}><p:cSld><p:spTree>${shape}</p:spTree></p:cSld></p:notes>`;
}

async function openReferencedDeck() {
  const slide = (number: number, ...rels: [string, string, string][]) => ({
    [`ppt/slides/_rels/slide${number}.xml.rels`]: relsXml(
      ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
      ["rId2", "notesSlide", `../notesSlides/notesSlide${number}.xml`],
      ...rels,
    ),
  });
  const base = await buildCustomPptx({
    slides: [
      linkedShape(2, "rId3") + SLIDE_ZOOM,
      CHART_GRAPHIC_FRAME.replace(/r:id="[^"]+"/, 'r:id="rId5"') +
        picture(3, "rId4") +
        picture(4, "rId6"),
      "",
    ],
    layoutShapesXml: linkedShape(7, "rId9"),
    masterShapesXml: linkedShape(8, "rId9"),
    extraFiles: {
      ...slide(
        1,
        ["rId3", "slide", "slide2.xml"],
        ["rId4", "image", "../media/shared.png"],
      ),
      ...slide(
        2,
        ["rId4", "image", "../media/shared.png"],
        ["rId5", "chart", "../charts/chart1.xml"],
        ["rId6", "image", "../media/own.png"],
        [
          "rId7",
          "http://schemas.microsoft.com/office/2018/10/relationships/comments",
          "../comments/modernComment_101_0.xml",
        ],
      ),
      ...slide(3),
      "ppt/slideLayouts/_rels/slideLayout1.xml.rels": relsXml(
        ["rId1", "slideMaster", "../slideMasters/slideMaster1.xml"],
        ["rId9", "slide", "../slides/slide2.xml"],
      ),
      "ppt/slideMasters/_rels/slideMaster1.xml.rels": relsXml(
        ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
        ["rId2", "theme", "../theme/theme1.xml"],
        ["rId9", "slide", "../slides/slide2.xml"],
      ),
      "ppt/notesSlides/notesSlide1.xml": notesXml(linkedShape(2, "rId2")),
      "ppt/notesSlides/_rels/notesSlide1.xml.rels": relsXml(
        ["rId1", "slide", "../slides/slide1.xml"],
        ["rId2", "slide", "../slides/slide2.xml"],
      ),
      "ppt/notesSlides/notesSlide2.xml": notesXml(linkedShape(2, "rId1")),
      "ppt/notesSlides/_rels/notesSlide2.xml.rels": relsXml([
        "rId1",
        "slide",
        "../slides/slide2.xml",
      ]),
      "ppt/notesSlides/notesSlide3.xml": notesXml(),
      "ppt/notesSlides/_rels/notesSlide3.xml.rels": relsXml([
        "rId1",
        "slide",
        "../slides/slide3.xml",
      ]),
      "ppt/comments/modernComment_101_0.xml": "<comments/>",
      "ppt/charts/chart1.xml": BAR_CHART_XML,
      "ppt/charts/_rels/chart1.xml.rels": relsXml([
        "rId1",
        "package",
        "../embeddings/book1.xlsx",
      ]),
      "ppt/embeddings/book1.xlsx": fakePngBytes(80),
      "ppt/media/shared.png": fakePngBytes(64),
      "ppt/media/own.png": fakePngBytes(72),
      "ppt/viewProps.xml": `<p:viewPr ${NAMESPACES}><p:outlineViewPr><p:cViewPr/><p:sldLst><p:sld r:id="rId1"/><p:sld r:id="rId2"/></p:sldLst></p:outlineViewPr></p:viewPr>`,
      "ppt/_rels/viewProps.xml.rels": relsXml(
        ["rId1", "slide", "slides/slide1.xml"],
        ["rId2", "slide", "slides/slide2.xml"],
      ),
    },
  });

  const zip = await JSZip.loadAsync(base);
  const rewrite = async (path: string, change: (xml: string) => string) =>
    zip.file(path, change(await zip.file(path)!.async("string")));
  await rewrite("ppt/presentation.xml", (xml) =>
    xml.replace(
      "</p:presentation>",
      `<p:custShowLst><p:custShow name="Short" id="0"><p:sldLst><p:sld r:id="rId2"/><p:sld r:id="rId3"/><p:sld r:id="rId3"/></p:sldLst></p:custShow></p:custShowLst><p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><p14:section name="Start" id="{6D2D1E6B-0000-4000-8000-000000000001}"><p14:sldIdLst><p14:sldId id="256"/></p14:sldIdLst></p14:section><p14:section name="Middle" id="{6D2D1E6B-0000-4000-8000-000000000002}"><p14:sldIdLst><p14:sldId id="257"/></p14:sldIdLst></p14:section><p14:section name="End" id="{6D2D1E6B-0000-4000-8000-000000000003}"><p14:sldIdLst><p14:sldId id="258"/></p14:sldIdLst></p14:section></p14:sectionLst></p:ext></p:extLst></p:presentation>`,
    ),
  );
  await rewrite("ppt/_rels/presentation.xml.rels", (xml) =>
    xml.replace(
      "</Relationships>",
      `<Relationship Id="rId20" Type="${REL_BASE}/viewProps" Target="viewProps.xml"/></Relationships>`,
    ),
  );
  await rewrite("[Content_Types].xml", (xml) =>
    xml.replace(
      "</Types>",
      '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/><Override PartName="/ppt/notesSlides/notesSlide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/><Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
    ),
  );
  const buffer = await zip.generateAsync({ type: "arraybuffer" });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

type Deck = Awaited<ReturnType<typeof openReferencedDeck>>;

async function savedParts(pres: Deck): Promise<Map<string, string>> {
  const zip = await JSZip.loadAsync(await writePptx(pres));
  const parts = new Map<string, string>();
  for (const [path, file] of Object.entries(zip.files))
    if (!file.dir) parts.set(path, await file.async("binarystring"));
  return parts;
}

function findDangling(parts: Map<string, string>): string[] {
  const dangling: string[] = [];
  for (const [path, text] of parts) {
    if (path === "[Content_Types].xml") {
      for (const [, name] of text.matchAll(/PartName="\/([^"]+)"/g))
        if (!parts.has(name)) dangling.push(`${path}: ${name}`);
    } else if (path.endsWith(".rels")) {
      const base = path.replace(/_rels\/[^/]+$/, "");
      for (const { target, targetMode } of parseRels(text).values())
        if (
          !isExternalTargetMode(targetMode) &&
          !parts.has(resolveRelTarget(base, target))
        )
          dangling.push(`${path}: ${target}`);
    } else if (path.endsWith(".xml")) {
      const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
      const rels = parseRels(parts.get(relsPath) ?? "");
      for (const [, id] of text.matchAll(/\sr:\w+="([^"]+)"/g))
        if (!rels.has(id)) dangling.push(`${path}: ${id}`);
    }
  }
  return dangling;
}

function deleteSecond(pres: Deck) {
  return applyEdit(pres, {
    type: "deleteSlide",
    slideId: "ppt/slides/slide2.xml",
  });
}

function duplicateSlide(pres: Deck, number: number) {
  return applyEdit(pres, {
    type: "duplicateSlide",
    slideId: `ppt/slides/slide${number}.xml`,
  });
}

// Decks duplicated by earlier versions have two slides on one notes part.
async function shareNotes(pres: Deck, number: number, owner: number) {
  const path = `ppt/slides/_rels/slide${number}.xml.rels`;
  const target = `../notesSlides/notesSlide${owner}.xml`;
  const text = await pres.sourcePackage!.readText(path);
  pres.sourcePackage!.setEntry(
    path,
    text!.replace(`../notesSlides/notesSlide${number}.xml`, target),
  );
  pres.slides[number - 1].rels.get("rId2")!.target = target;
}

function relTargets(
  parts: Map<string, string>,
  path: string,
  type: string,
): string[] {
  const relsPath = path.replace(/([^/]+)$/, "_rels/$1.rels");
  return [...parseRels(parts.get(relsPath)!).values()].flatMap((rel) =>
    rel.type.endsWith(`/${type}`)
      ? [resolveRelTarget(path.replace(/\/[^/]+$/, ""), rel.target)]
      : [],
  );
}

function normalizeParts(parts: Map<string, string>) {
  return [...parts]
    .map(([path, text]) => [
      path,
      /\.(xml|rels)$/.test(path) ? parseXml(text).element!.outerHTML : text,
    ])
    .sort(([a], [b]) => a.localeCompare(b));
}

describe("duplicateSlide notes", () => {
  it("gives the copy its own notes that name it", async () => {
    const pres = await openReferencedDeck();
    const before = await savedParts(pres);

    const { createdSlideId } = await duplicateSlide(pres, 2);

    const parts = await savedParts(pres);
    expect(findDangling(parts)).toEqual([]);
    const [notes, ...others] = relTargets(parts, createdSlideId!, "notesSlide");
    expect(others).toEqual([]);
    expect(before.has(notes)).toBe(false);
    expect(parts.get(notes)).toBe(
      before.get("ppt/notesSlides/notesSlide2.xml"),
    );
    expect(relTargets(parts, notes, "slide")).toEqual([createdSlideId]);
    expect(parts.get("[Content_Types].xml")).toContain(
      `<Override PartName="/${notes}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`,
    );
    for (const path of [
      "ppt/slides/_rels/slide2.xml.rels",
      "ppt/notesSlides/_rels/notesSlide2.xml.rels",
    ])
      expect(parts.get(path)).toBe(before.get(path));
  });

  it("keeps links in the notes to other slides", async () => {
    const pres = await openReferencedDeck();
    const { createdSlideId } = await duplicateSlide(pres, 1);
    const parts = await savedParts(pres);
    const [notes] = relTargets(parts, createdSlideId!, "notesSlide");
    expect(relTargets(parts, notes, "slide")).toEqual([
      createdSlideId,
      "ppt/slides/slide2.xml",
    ]);
  });

  it("gives a copy of a slide with shared notes its own", async () => {
    const pres = await openReferencedDeck();
    await shareNotes(pres, 2, 3);
    const { createdSlideId } = await duplicateSlide(pres, 2);
    const parts = await savedParts(pres);
    const [notes] = relTargets(parts, createdSlideId!, "notesSlide");
    expect(notes).not.toBe("ppt/notesSlides/notesSlide3.xml");
    expect(relTargets(parts, notes, "slide")).toEqual([createdSlideId]);
  });

  it("takes only the copy's notes out when the copy is deleted", async () => {
    const pres = await openReferencedDeck();
    const before = await savedParts(pres);
    const { createdSlideId } = await duplicateSlide(pres, 2);
    await applyEdit(pres, { type: "deleteSlide", slideId: createdSlideId! });
    expect(normalizeParts(await savedParts(pres))).toEqual(
      normalizeParts(before),
    );
  });

  it("takes only the original's notes out when the original is deleted", async () => {
    const pres = await openReferencedDeck();
    const { createdSlideId } = await duplicateSlide(pres, 2);
    await deleteSecond(pres);
    const parts = await savedParts(pres);
    expect(findDangling(parts)).toEqual([]);
    const [notes] = relTargets(parts, createdSlideId!, "notesSlide");
    expect(parts.has(notes)).toBe(true);
    expect(parts.has("ppt/notesSlides/notesSlide2.xml")).toBe(false);
  });

  it("undo restores the saved deck, and redo adds the same notes", async () => {
    const pres = await openReferencedDeck();
    const before = await savedParts(pres);
    const result = await duplicateSlide(pres, 2);
    const duplicated = await savedParts(pres);
    expect(duplicated.size).toBe(before.size + 8);
    result.undo();
    expect(await savedParts(pres)).toEqual(before);
    await duplicateSlide(pres, 2);
    expect(await savedParts(pres)).toEqual(duplicated);
  });
});

async function savedSections(pres: Deck): Promise<string[][]> {
  const text = (await savedParts(pres)).get("ppt/presentation.xml")!;
  return [...text.matchAll(/<p14:section .*?<\/p14:section>/g)].map(
    ([section]) =>
      [...section.matchAll(/<p14:sldId id="(\d+)"\/>/g)].map(([, id]) => id),
  );
}

describe("sections", () => {
  it("puts a duplicated slide after the original in its section", async () => {
    const pres = await openReferencedDeck();
    const before = await savedParts(pres);

    const first = await duplicateSlide(pres, 2);
    const second = await duplicateSlide(pres, 2);

    expect(await savedSections(pres)).toEqual([
      ["256"],
      ["257", "260", "259"],
      ["258"],
    ]);
    second.undo();
    first.undo();
    expect(await savedParts(pres)).toEqual(before);
  });

  it("puts an added slide in the section of the slide it follows", async () => {
    const pres = await openReferencedDeck();
    await applyEdit(pres, {
      type: "addSlide",
      afterSlideId: "ppt/slides/slide1.xml",
    });
    await applyEdit(pres, { type: "addSlide" });
    expect(await savedSections(pres)).toEqual([
      ["256", "259"],
      ["257"],
      ["258", "260"],
    ]);
  });

  it("uses the nearest section when the slide it follows is in none", async () => {
    const pres = await openReferencedDeck();
    const root = pres.sourcePackage!.getXmlRoot("ppt/presentation.xml")!;
    const [last] = [...root.element!.getElementsByTagName("p14:sldId")].slice(
      -1,
    );
    last.remove();
    await applyEdit(pres, { type: "addSlide" });
    expect(await savedSections(pres)).toEqual([["256"], ["257", "259"], []]);
  });

  // Slides 256 and 257 in the first section, none in the second, 258 and 259 in the third.
  async function openPairedDeck() {
    const pres = await openReferencedDeck();
    const root = pres.sourcePackage!.getXmlRoot("ppt/presentation.xml")!;
    const [first, second] = [
      ...root.element!.getElementsByTagName("p14:sldId"),
    ];
    first.after(second);
    await duplicateSlide(pres, 3);
    return pres;
  }

  function moveSlide(pres: Deck, number: number, toIndex: number) {
    return applyEdit(pres, {
      type: "moveSlide",
      slideId: `ppt/slides/slide${number}.xml`,
      toIndex,
    });
  }

  it.each([
    ["within its section", 1, 1, [["257", "256"], [], ["258", "259"]]],
    ["into the middle of another", 1, 2, [["257"], [], ["258", "256", "259"]]],
    ["to the start of the deck", 4, 0, [["259", "256", "257"], [], ["258"]]],
    ["to the end of the deck", 1, 3, [["257"], [], ["258", "259", "256"]]],
    [
      "to the first place in its own",
      4,
      2,
      [["256", "257"], [], ["259", "258"]],
    ],
    [
      "past the last slide of the one above",
      3,
      1,
      [["256", "258", "257"], [], ["259"]],
    ],
  ])("moves a slide %s", async (_, number, toIndex, expected) => {
    const pres = await openPairedDeck();
    const before = await savedParts(pres);
    const moved = await moveSlide(pres, number, toIndex);
    const after = await savedParts(pres);
    expect(await savedSections(pres)).toEqual(expected);

    const saved = await writePptx(pres);
    const reopened = await readPptx(saved.slice().buffer);
    const slideIds = [
      ...reopened.presentation.matchAll(/<p:sldId [^>]*\bid="(\d+)"/g),
    ].map(([, id]) => id);
    expect(slideIds).toEqual(expected.flat());

    moved.undo();
    expect(await savedParts(pres)).toEqual(before);
    await moveSlide(pres, number, toIndex);
    expect(await savedParts(pres)).toEqual(after);
  });

  it("puts a slide moved between two other sections in the first", async () => {
    const pres = await openReferencedDeck();
    await moveSlide(pres, 3, 1);
    expect(await savedSections(pres)).toEqual([["256", "258"], ["257"], []]);
  });

  it.each([
    [1, 0, [["257", "256"], [], ["258"]]],
    [1, 2, [["256"], [], ["258", "257"]]],
  ])(
    "puts slide %i, which was in no section, in one when it moves to %i",
    async (index, toIndex, expected) => {
      const pres = await openReferencedDeck();
      const root = pres.sourcePackage!.getXmlRoot("ppt/presentation.xml")!;
      root.element!.getElementsByTagName("p14:sldId")[index].remove();
      const before = await savedParts(pres);
      const moved = await moveSlide(pres, index + 1, toIndex);
      expect(await savedSections(pres)).toEqual(expected);
      moved.undo();
      expect(await savedParts(pres)).toEqual(before);
    },
  );

  it("keeps a slide in its section when moving it back matches the list", async () => {
    const pres = await openReferencedDeck();
    const root = pres.sourcePackage!.getXmlRoot("ppt/presentation.xml")!;
    const [first, second] = root.child("sldIdLst").children("sldId");
    second.element!.after(first.element!);
    pres.slides.splice(1, 0, pres.slides.shift()!);
    await moveSlide(pres, 1, 0);
    expect(await savedSections(pres)).toEqual([["256"], ["257"], ["258"]]);
  });

  it("doesn't give a new slide the id of one still listed in a section", async () => {
    const pres = await openReferencedDeck();
    const root = pres.sourcePackage!.getXmlRoot("ppt/presentation.xml")!;
    removeChild(root.child("sldIdLst").children("sldId")[2].element!);
    pres.slides.pop();
    await duplicateSlide(pres, 1);
    expect(await savedSections(pres)).toEqual([
      ["256", "259"],
      ["257"],
      ["258"],
    ]);
  });

  it("leaves a deck without sections without them", async () => {
    const buffer = await buildCustomPptx({ slides: ["", ""] });
    const pres = buildPresentation(
      await readPptx(buffer, { keepSourcePackage: true }),
    );
    await duplicateSlide(pres, 1);
    await applyEdit(pres, { type: "addSlide" });
    expect((await savedParts(pres)).get("ppt/presentation.xml")).not.toContain(
      "section",
    );
  });
});

describe("deleteSlide references", () => {
  it("leaves nothing in the saved deck that refers to the slide", async () => {
    const pres = await openReferencedDeck();
    expect(findDangling(await savedParts(pres))).toEqual([]);

    await deleteSecond(pres);

    const parts = await savedParts(pres);
    expect(findDangling(parts)).toEqual([]);
    for (const [path, text] of parts) {
      if (/\.(xml|rels)$/.test(path))
        expect(text, path).not.toMatch(/slide2\.xml|\b(sldId|id)="257"/i);
    }
    const presentation = parts.get("ppt/presentation.xml")!;
    expect(presentation.match(/<p14:section /g)).toHaveLength(3);
    expect(presentation).toContain('<p:sldLst><p:sld r:id="rId2"/></p:sldLst>');
  });

  it("takes the parts only the slide used out of the file and keeps shared ones", async () => {
    const pres = await openReferencedDeck();
    const before = new Set((await savedParts(pres)).keys());

    await deleteSecond(pres);

    const after = await savedParts(pres);
    expect([...before].filter((path) => !after.has(path)).sort()).toEqual([
      "ppt/charts/_rels/chart1.xml.rels",
      "ppt/charts/chart1.xml",
      "ppt/comments/modernComment_101_0.xml",
      "ppt/embeddings/book1.xlsx",
      "ppt/media/own.png",
      "ppt/notesSlides/_rels/notesSlide2.xml.rels",
      "ppt/notesSlides/notesSlide2.xml",
      "ppt/slides/_rels/slide2.xml.rels",
      "ppt/slides/slide2.xml",
    ]);
  });

  it("turns a zoom to the slide into its picture", async () => {
    const pres = await openReferencedDeck();
    await deleteSecond(pres);

    const saved = await writePptx(pres);
    const reopened = buildPresentation(await readPptx(saved.slice().buffer));
    expect(reopened.slides[0].nodes.map((node) => node.nodeType)).toEqual([
      "shape",
      "picture",
    ]);
    expect(reopened.slides[0].nodes[1].hlinkClick).toBeUndefined();
  });

  it("undo restores every part, and redo removes them again", async () => {
    const pres = await openReferencedDeck();
    const touched = await deleteSecond(pres);
    const deleted = await savedParts(pres);
    touched.undo();

    const restored = await savedParts(pres);
    const original = await savedParts(await openReferencedDeck());
    expect([...restored.keys()].sort()).toEqual([...original.keys()].sort());
    for (const [path, text] of original) {
      const isXml = /\.(xml|rels)$/.test(path);
      const normalize = (value: string) =>
        isXml ? parseXml(value).element!.outerHTML : value;
      expect(normalize(restored.get(path)!), path).toBe(normalize(text));
    }

    await deleteSecond(pres);
    expect(await savedParts(pres)).toEqual(deleted);
  });

  it("keeps notes another slide shares with the deleted one", async () => {
    const pres = await openReferencedDeck();
    await shareNotes(pres, 3, 2);

    const result = await deleteSecond(pres);

    const parts = await savedParts(pres);
    expect(findDangling(parts)).toEqual([]);
    const notesRels = "ppt/notesSlides/_rels/notesSlide2.xml.rels";
    expect(parts.get(notesRels)).toContain('Target="/ppt/slides/slide3.xml"');
    result.undo();
    expect((await savedParts(pres)).get(notesRels)).toContain(
      'Target="../slides/slide2.xml"',
    );
  });

  it("keeps a part another slide names in different case", async () => {
    const buffer = await buildCustomPptx({
      slides: [picture(2, "rId2"), picture(2, "rId2")],
      extraFiles: {
        "ppt/media/my%20image.png": fakePngBytes(),
        "ppt/slides/_rels/slide1.xml.rels": relsXml(
          ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
          ["rId2", "image", "../media/My%20Image.png"],
        ),
        "ppt/slides/_rels/slide2.xml.rels": relsXml(
          ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
          ["rId2", "image", "../media/my%20image.png"],
        ),
      },
    });
    const pres = buildPresentation(
      await readPptx(buffer, { keepSourcePackage: true }),
    );
    await deleteSecond(pres);
    expect((await savedParts(pres)).has("ppt/media/my%20image.png")).toBe(true);
  });

  it("takes links out of a diagram's drawing, and undo puts them back", async () => {
    const path = "ppt/diagrams/drawing1.xml";
    const buffer = await buildCustomPptx({
      slides: ["", ""],
      extraFiles: {
        "ppt/slides/_rels/slide1.xml.rels": relsXml(
          ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
          [
            "rId2",
            "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing",
            "../diagrams/drawing1.xml",
          ],
        ),
        [path]: `<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" ${NAMESPACES}><dsp:spTree>${linkedShape(2, "rId1")}</dsp:spTree><dsp:dataModelExt relId="rId1"/></dsp:drawing>`,
        "ppt/diagrams/_rels/drawing1.xml.rels": relsXml([
          "rId1",
          "slide",
          "../slides/slide2.xml",
        ]),
      },
    });
    const pres = buildPresentation(
      await readPptx(buffer, { keepSourcePackage: true }),
    );
    const result = await deleteSecond(pres);
    expect(findDangling(await savedParts(pres))).toEqual([]);
    expect(pres.diagramDrawings!.get(path)).not.toContain("hlinkClick");
    result.undo();
    expect(pres.diagramDrawings!.get(path)).toContain("hlinkClick");
  });
});

const MS_REL = "http://schemas.microsoft.com/office";
const COMMENT_ID = "{58E48DB1-C255-42C5-833E-26BE17624FE5}";
const REPLY_ID = "{A7499343-5459-44E1-B54D-4071EFDBBD66}";
const CREATION_ID = "109857222";
const AUTHOR_ID = "{720ED06B-9B19-35B8-20A1-29290B871DB7}";

// One slide that uses every kind of part, and an empty one.
async function openFullDeck() {
  const files: Record<string, [content: string | Uint8Array, type?: string]> = {
    "ppt/charts/chart1.xml": [BAR_CHART_XML, "chart"],
    "ppt/charts/style1.xml": ["<style/>", "chartstyle"],
    "ppt/charts/colors1.xml": ["<colors/>", "chartcolorstyle"],
    "ppt/theme/themeOverride1.xml": ["<override/>", "themeOverride"],
    "ppt/drawings/drawing1.xml": ["<shapes/>", "chartshapes"],
    "ppt/charts/chartEx1.xml": ["<chart/>", "chartex"],
    "ppt/embeddings/book1.xlsx": ["workbook of the chart"],
    "ppt/embeddings/book2.xlsx": ["workbook of the newer chart"],
    "ppt/embeddings/book3.xlsx": ["sheet"],
    "ppt/diagrams/data1.xml": [
      '<dataModel><dataModelExt relId="rId7"/></dataModel>',
      "diagramData",
    ],
    "ppt/diagrams/layout1.xml": ["<layout/>", "diagramLayout"],
    "ppt/diagrams/quickStyle1.xml": ["<style/>", "diagramStyle"],
    "ppt/diagrams/colors1.xml": ["<colors/>", "diagramColors"],
    "ppt/diagrams/drawing1.xml": [
      `<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" ${NAMESPACES}><dsp:spTree/></dsp:drawing>`,
      "diagramDrawing",
    ],
    "ppt/comments/comment1.xml": [
      `<p:cmLst ${NAMESPACES}><p:cm authorId="1" idx="1"/><p:cm authorId="2" idx="4"><p:extLst><p:ext><p15:threadingInfo xmlns:p15="urn:p15"><p15:parentCm authorId="1" idx="1"/></p15:threadingInfo></p:ext></p:extLst></p:cm></p:cmLst>`,
      "comments",
    ],
    "ppt/comments/modernComment_100_0.xml": [
      `<p188:cmLst xmlns:p188="urn:p188"><p188:cm id="${COMMENT_ID}" authorId="${AUTHOR_ID}"><pc:sldMk xmlns:pc="urn:pc" cId="${CREATION_ID}" sldId="256"/><p188:replyLst><p188:reply id="${REPLY_ID}" authorId="${AUTHOR_ID}"/></p188:replyLst></p188:cm></p188:cmLst>`,
      "comments",
    ],
    "ppt/commentAuthors.xml": [
      `<p:cmAuthorLst ${NAMESPACES}><p:cmAuthor id="1" lastIdx="3"/><p:cmAuthor id="2" lastIdx="4"/></p:cmAuthorLst>`,
      "commentAuthors",
    ],
    "ppt/authors.xml": [
      `<p188:authorLst xmlns:p188="urn:p188"><p188:author id="${AUTHOR_ID}" name="Reviewer" initials="R" userId="Reviewer" providerId="None"/></p188:authorLst>`,
      "authors",
    ],
    "ppt/drawings/vmlDrawing1.vml": ["<xml/>"],
    "ppt/activeX/activeX1.xml": ["<ocx/>", "activeX"],
    "ppt/activeX/activeX1.bin": ["control"],
    "ppt/ink/ink1.xml": ["<ink/>", "inkml"],
    "customXml/item1.xml": ["<data/>"],
    "customXml/itemProps1.xml": [
      `<ds:datastoreItem xmlns:ds="urn:ds" ds:itemID="${COMMENT_ID}"/>`,
      "customXmlProperties",
    ],
    "ppt/tags/tag1.xml": ["<tags/>", "tags"],
    "ppt/slideUpdateInfo/slideUpdateInfo1.xml": ["<info/>", "slideUpdateInfo"],
    "ppt/webextensions/webextension1.xml": ["<extension/>", "webextension"],
    "ppt/future/future1.xml": ["<future/>", "future"],
    "ppt/notesSlides/notesSlide1.xml": [notesXml(), "notesSlide"],
    "ppt/media/image1.png": [fakePngBytes(64)],
    "ppt/media/movie1.mp4": ["movie"],
  };
  const base = await buildCustomPptx({
    slides: [
      chartFrame(2) + smartArtFrame(3) + sheetFrame(4) + picture(5, "rId9"),
      "",
    ],
    extraFiles: {
      ...Object.fromEntries(
        Object.entries(files).map(([path, [content]]) => [path, content]),
      ),
      "ppt/slides/_rels/slide1.xml.rels": relsXml(
        ["rId1", "slideLayout", "../slideLayouts/slideLayout1.xml"],
        ["rId2", "chart", "../charts/chart1.xml"],
        ["rId3", "diagramData", "../diagrams/data1.xml"],
        ["rId4", "diagramLayout", "../diagrams/layout1.xml"],
        ["rId5", "diagramQuickStyle", "../diagrams/quickStyle1.xml"],
        ["rId6", "diagramColors", "../diagrams/colors1.xml"],
        [
          "rId7",
          `${MS_REL}/2007/relationships/diagramDrawing`,
          "../diagrams/drawing1.xml",
        ],
        ["rId8", "package", "../embeddings/book3.xlsx"],
        ["rId9", "image", "../media/image1.png"],
        ["rId10", "slide", "slide2.xml"],
        ["rId11", "notesSlide", "../notesSlides/notesSlide1.xml"],
        ["rId12", "comments", "../comments/comment1.xml"],
        [
          "rId13",
          `${MS_REL}/2018/10/relationships/comments`,
          "../comments/modernComment_100_0.xml",
        ],
        ["rId14", "vmlDrawing", "../drawings/vmlDrawing1.vml"],
        ["rId15", "control", "../activeX/activeX1.xml"],
        ["rId16", "customXml", "../ink/ink1.xml"],
        ["rId17", "customXml", "../../customXml/item1.xml"],
        ["rId18", "tags", "../tags/tag1.xml"],
        ["rId19", "slideUpdateInfo", "../slideUpdateInfo/slideUpdateInfo1.xml"],
        [
          "rId20",
          `${MS_REL}/2014/relationships/chartEx`,
          "../charts/chartEx1.xml",
        ],
        ["rId21", `${MS_REL}/2007/relationships/media`, "../media/movie1.mp4"],
        ["rId22", "video", "../media/movie1.mp4"],
        [
          "rId23",
          `${MS_REL}/2011/relationships/webextension`,
          "../webextensions/webextension1.xml",
        ],
        ["rId24", "urn:future", "../future/future1.xml"],
        ["rId25", "hyperlink", "slide2.xml"],
      ),
      "ppt/charts/_rels/chart1.xml.rels": relsXml(
        ["rId1", "package", "../embeddings/book1.xlsx"],
        ["rId2", `${MS_REL}/2011/relationships/chartStyle`, "style1.xml"],
        ["rId3", `${MS_REL}/2011/relationships/chartColorStyle`, "colors1.xml"],
        ["rId4", "themeOverride", "../theme/themeOverride1.xml"],
        ["rId5", "chartUserShapes", "../drawings/drawing1.xml"],
      ),
      "ppt/drawings/_rels/drawing1.xml.rels": relsXml([
        "rId1",
        "image",
        "../media/image1.png",
      ]),
      "ppt/charts/_rels/chartEx1.xml.rels": relsXml([
        "rId1",
        "package",
        "../embeddings/book2.xlsx",
      ]),
      "ppt/drawings/_rels/vmlDrawing1.vml.rels": relsXml([
        "rId1",
        "image",
        "../media/image1.png",
      ]),
      "ppt/activeX/_rels/activeX1.xml.rels": relsXml([
        "rId1",
        `${MS_REL}/2006/relationships/activeXControlBinary`,
        "activeX1.bin",
      ]),
      "customXml/_rels/item1.xml.rels": relsXml([
        "rId1",
        "customXmlProps",
        "itemProps1.xml",
      ]),
      "ppt/notesSlides/_rels/notesSlide1.xml.rels": relsXml([
        "rId1",
        "slide",
        "../slides/slide1.xml",
      ]),
    },
  });
  const zip = await JSZip.loadAsync(base);
  const slideFile = await zip.file(FULL_SLIDE)!.async("string");
  zip.file(
    FULL_SLIDE,
    slideFile.replace(
      "</p:cSld>",
      `<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="${CREATION_ID}"/></p:ext></p:extLst></p:cSld>`,
    ),
  );
  const append = async (path: string, end: string, xml: string) =>
    zip.file(
      path,
      (await zip.file(path)!.async("string")).replace(end, xml + end),
    );
  await append(
    "ppt/_rels/presentation.xml.rels",
    "</Relationships>",
    `<Relationship Id="rId20" Type="${REL_BASE}/commentAuthors" Target="commentAuthors.xml"/><Relationship Id="rId21" Type="${MS_REL}/2018/10/relationships/authors" Target="authors.xml"/>`,
  );
  await append(
    "[Content_Types].xml",
    "</Types>",
    ["xlsx", "vml", "bin", "mp4"]
      .map(
        (extension) =>
          `<Default Extension="${extension}" ContentType="application/${extension}"/>`,
      )
      .join("") +
      Object.entries(files)
        .flatMap(([path, [, type]]) =>
          type
            ? `<Override PartName="/${path}" ContentType="application/vnd.test.${type}+xml"/>`
            : [],
        )
        .join(""),
  );
  const buffer = await zip.generateAsync({ type: "arraybuffer" });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

// A part may be used twice only when PowerPoint itself shares it between slides.
function findSharedParts(parts: Map<string, string>): string[] {
  const seen = new Set<string>();
  const shared: string[] = [];
  for (const [path, text] of parts) {
    if (!path.endsWith(".rels")) continue;
    const base = path.replace(/_rels\/[^/]+$/, "");
    for (const { target, targetMode } of parseRels(text).values()) {
      const part = resolveRelTarget(base, target);
      if (
        isExternalTargetMode(targetMode) ||
        /^ppt\/(media|slides|slideLayouts|slideMasters|theme\/theme\d)/.test(
          part,
        )
      )
        continue;
      if (seen.has(part)) shared.push(part);
      seen.add(part);
    }
  }
  return shared;
}

const FULL_SLIDE = "ppt/slides/slide1.xml";
const EMPTY_SLIDE = "ppt/slides/slide2.xml";

const readCreationId = (slide: string) =>
  /<p14:creationId [^>]*val="(\d+)"/.exec(slide)![1];

describe("copied parts", () => {
  const paste =
    (slideId: string, isCut = false) =>
    async (pres: Deck): Promise<EditOperation> => {
      const nodeIds = ["2", "3", "4", "5"];
      const clipboard = await copyNodes(pres, FULL_SLIDE, nodeIds);
      expect(clipboard.omittedNodeIds).toEqual([]);
      const pasted: EditOperation = { type: "pasteNodes", slideId, clipboard };
      if (!isCut) return pasted;
      return {
        type: "batch",
        operations: [
          ...nodeIds.map((nodeId) => ({
            type: "deleteNode" as const,
            slideId: FULL_SLIDE,
            nodeId,
          })),
          pasted,
        ],
      };
    };
  const duplicateNode = (nodeId: string) => (): EditOperation => ({
    type: "duplicateNode",
    slideId: FULL_SLIDE,
    nodeId,
  });

  it.each<
    [string, number, (pres: Deck) => EditOperation | Promise<EditOperation>]
  >([
    [
      "duplicating a slide",
      36,
      () => ({ type: "duplicateSlide", slideId: FULL_SLIDE }),
    ],
    ["duplicating a chart", 8, duplicateNode("2")],
    ["duplicating SmartArt", 5, duplicateNode("3")],
    ["duplicating a sheet", 1, duplicateNode("4")],
    ["duplicating a picture", 0, duplicateNode("5")],
    ["pasting on the same slide", 14, paste(FULL_SLIDE)],
    ["pasting on another slide", 14, paste(EMPTY_SLIDE)],
    ["cutting and pasting", 14, paste(EMPTY_SLIDE, true)],
  ])("aren't shared after %s", async (_, addedCount, createOperation) => {
    const pres = await openFullDeck();
    const before = await savedParts(pres);
    expect(findSharedParts(before)).toEqual([]);
    const operation = await createOperation(pres);

    const result = await applyEdit(pres, operation);
    const after = await savedParts(pres);
    expect(findSharedParts(after)).toEqual([]);
    expect(findDangling(after)).toEqual([]);
    expect(after.size - before.size).toBe(addedCount);

    result.undo();
    expect(normalizeParts(await savedParts(pres))).toEqual(
      normalizeParts(before),
    );
    await applyEdit(pres, operation);
    expect([...(await savedParts(pres)).keys()]).toEqual([...after.keys()]);
  });

  it("stay whole when the original or the copy is deleted", async () => {
    for (const isCopyDeleted of [true, false]) {
      const pres = await openFullDeck();
      const before = await savedParts(pres);
      const { createdSlideId } = await duplicateSlide(pres, 1);
      await applyEdit(pres, {
        type: "deleteSlide",
        slideId: isCopyDeleted ? createdSlideId! : FULL_SLIDE,
      });
      const parts = await savedParts(pres);
      expect(findDangling(parts)).toEqual([]);
      expect(parts.size).toBe(before.size);
    }
  });

  it("come with new comment ids, and replies that still follow their comment", async () => {
    const pres = await openFullDeck();
    const { createdSlideId } = await duplicateSlide(pres, 1);
    const parts = await savedParts(pres);
    const [legacy, modern] = relTargets(parts, createdSlideId!, "comments").map(
      (path) => parts.get(path)!,
    );

    expect(legacy.match(/authorId="\d" idx="\d"/g)).toEqual([
      'authorId="1" idx="4"',
      'authorId="2" idx="5"',
      'authorId="1" idx="4"',
    ]);
    expect(parts.get("ppt/commentAuthors.xml")!.match(/lastIdx="\d"/g)).toEqual(
      ['lastIdx="4"', 'lastIdx="5"'],
    );

    const ids = [...modern.matchAll(/\sid="([^"]+)"/g)].map(([, id]) => id);
    expect(new Set([COMMENT_ID, REPLY_ID, ...ids]).size).toBe(4);
    for (const id of ids)
      expect(id).toMatch(/^\{[\dA-F]{8}(-[\dA-F]{4}){3}-[\dA-F]{12}\}$/);
    expect(modern.split(`authorId="${AUTHOR_ID}"`)).toHaveLength(3);
    const creationId = readCreationId(parts.get(createdSlideId!)!);
    expect(modern).toContain(`cId="${creationId}" sldId="258"`);
  });

  it("go on a slide with a creation id of its own, which the original keeps", async () => {
    const pres = await openFullDeck();
    const before = await savedParts(pres);
    const ids = new Set([CREATION_ID]);
    for (let i = 1; i <= 2; i++) {
      const { createdSlideId } = await duplicateSlide(pres, 1);
      const parts = await savedParts(pres);
      const id = readCreationId(parts.get(createdSlideId!)!);
      expect(Number(id)).toBeLessThan(2 ** 32);
      ids.add(id);
      const copy = parts
        .get(createdSlideId!)!
        .replace(`val="${id}"`, `val="${CREATION_ID}"`);
      expect(normalizeParts(new Map([[FULL_SLIDE, copy]]))).toEqual(
        normalizeParts(new Map([[FULL_SLIDE, before.get(FULL_SLIDE)!]])),
      );
      for (const path of [FULL_SLIDE, "ppt/comments/modernComment_100_0.xml"])
        expect(parts.get(path)).toBe(before.get(path));
    }
    expect(ids.size).toBe(3);
  });

  it("give each copied chart data of its own", async () => {
    const pres = await openFullDeck();
    const { createdSlideId } = await duplicateSlide(pres, 1);
    const [chart] = relTargets(
      await savedParts(pres),
      createdSlideId!,
      "chart",
    );
    expect(pres.charts.get(chart)).toBeDefined();
    expect(pres.charts.get(chart)).not.toBe(
      pres.charts.get("ppt/charts/chart1.xml"),
    );
  });
});
