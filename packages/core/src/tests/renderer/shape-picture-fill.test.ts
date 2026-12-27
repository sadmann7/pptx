import { describe, expect, it } from "vitest";

import { buildPresentation } from "../../model/presentation";
import { parseXml } from "../../ooxml/xml";
import { readPptx } from "../../ooxml/zip";
import { getShapeTileLayout } from "../../renderer/shape";
import { renderSlide } from "../../renderer/slide";
import { buildRichPptx, tinyPngBytes } from "../fixtures/rich-pptx";

const IMAGE_REL = `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>`;

// The shape is 192px wide and 96px tall.
async function renderPictureFill(blipFillInner: string): Promise<HTMLElement> {
  const buffer = await buildRichPptx({
    shapesXml: `<p:sp>
<p:nvSpPr><p:cNvPr id="20" name="Shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr>
<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
<a:blipFill>${blipFillInner}</a:blipFill>
</p:spPr>
</p:sp>`,
    extraSlideRelsXml: IMAGE_REL,
    binaryParts: { "ppt/media/image1.png": tinyPngBytes() },
  });
  const presentation = buildPresentation(await readPptx(buffer));
  const { element, ready } = renderSlide(presentation, presentation.slides[0]);
  await ready;
  return element;
}

function attrs(element: Element | null, names: string[]): (string | null)[] {
  return names.map((name) => element?.getAttribute(name) ?? null);
}

describe("picture fill in a shape", () => {
  it("stretches only the part a:srcRect keeps", async () => {
    const element = await renderPictureFill(
      `<a:blip r:embed="rId9"/><a:srcRect l="25000" r="25000" t="50000"/><a:stretch><a:fillRect/></a:stretch>`,
    );

    const viewport = element.querySelector("svg svg");
    expect(attrs(viewport, ["width", "height", "viewBox"])).toEqual([
      "192",
      "96",
      "96 96 192 96",
    ]);
    expect(
      attrs(viewport?.querySelector("image") ?? null, ["width", "height"]),
    ).toEqual(["384", "192"]);
  });

  it("leaves an uncropped fill as one image", async () => {
    const element = await renderPictureFill(
      `<a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch>`,
    );

    expect(element.querySelector("svg svg")).toBeNull();
    expect(
      attrs(element.querySelector("svg image"), ["width", "height"]),
    ).toEqual(["192", "96"]);
    expect(element.querySelector("svg [opacity]")).toBeNull();
  });

  it.each([
    [`<a:alphaModFix amt="40000"/>`, "0.4"],
    [`<a:alphaMod val="50000"/><a:alphaOff val="10000"/>`, "0.6"],
  ])("fades the picture by %s", async (alpha, opacity) => {
    const element = await renderPictureFill(
      `<a:blip r:embed="rId9">${alpha}</a:blip><a:stretch><a:fillRect/></a:stretch>`,
    );

    expect(
      element
        .querySelector("svg image")
        ?.closest("[clip-path]")
        ?.getAttribute("opacity"),
    ).toBe(opacity);
  });

  it("fills a tiled shape from a pattern", async () => {
    const element = await renderPictureFill(
      `<a:blip r:embed="rId9"/><a:tile/>`,
    );

    const pattern = element.querySelector("svg pattern");
    expect(pattern?.getAttribute("patternUnits")).toBe("userSpaceOnUse");
    expect(
      element.querySelector("svg [clip-path] rect")?.getAttribute("fill"),
    ).toBe(`url(#${pattern?.id})`);
  });
});

describe("tile layout", () => {
  const BOUNDS = { w: 192, h: 96 };
  const IMAGE = { w: 32, h: 16 };

  function layout(attributes: string) {
    return getShapeTileLayout(parseXml(`<tile ${attributes}/>`), BOUNDS, IMAGE);
  }

  it("repeats the picture at its own size from the top left", () => {
    expect(layout("")).toEqual({ x: 0, y: 0, w: 32, h: 16, flip: "none" });
  });

  it("scales the tile by sx and sy", () => {
    expect(layout('sx="50000" sy="200000"')).toMatchObject({ w: 16, h: 32 });
  });

  it.each([
    ["tl", 0, 0],
    ["t", 80, 0],
    ["tr", 160, 0],
    ["l", 0, 40],
    ["ctr", 80, 40],
    ["r", 160, 40],
    ["bl", 0, 80],
    ["b", 80, 80],
    ["br", 160, 80],
  ])("anchors the first tile at %s", (algn, x, y) => {
    expect(layout(`algn="${algn}"`)).toMatchObject({ x, y });
  });

  it("moves the tiles by tx and ty after aligning them", () => {
    expect(layout('algn="br" tx="95250" ty="-190500"')).toMatchObject({
      x: 170,
      y: 60,
    });
  });

  it("reads the mirror direction", () => {
    expect(layout('flip="xy"')?.flip).toBe("xy");
  });
});
