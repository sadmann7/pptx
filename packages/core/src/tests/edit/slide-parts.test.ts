// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes like `r:id` on `p:sldId`.
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { applyEdit } from "../../edit/operation";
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
      '<Override PartName="/ppt/notesSlides/notesSlide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/><Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>',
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
    expect(duplicated.size).toBe(before.size + 4);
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
