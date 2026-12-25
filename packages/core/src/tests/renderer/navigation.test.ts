import { describe, expect, it, vi } from "vitest";

import { buildPresentation } from "../../model/presentation";
import { readPptx } from "../../ooxml/zip";
import type { RenderContext } from "../../renderer/context";
import {
  resolveSlideJumpIndex,
  resolveSlideNavigationIndex,
  slideJumpTitle,
} from "../../renderer/navigation";
import { renderSlide } from "../../renderer/slide";
import { buildCustomPptx } from "../fixtures/fixture-extras";

// Navigation only reads the slide and presentation.slides.
function ctxAt(currentIndex: number, slideCount = 4): RenderContext {
  const slides = Array.from({ length: slideCount }, (_, i) => ({
    id: `ppt/slides/slide${i + 1}.xml`,
    index: i,
  }));
  return {
    slide: slides[currentIndex],
    presentation: { slides },
  } as unknown as RenderContext;
}

describe("resolveSlideJumpIndex", () => {
  it("maps a slide relationship target to its presentation index", () => {
    const rel = { type: "slide", target: "slide3.xml" };
    expect(resolveSlideJumpIndex(ctxAt(0), rel)).toBe(2);
  });

  it("resolves relative targets against the current slide's folder", () => {
    const rel = { type: "slide", target: "../slides/slide2.xml" };
    expect(resolveSlideJumpIndex(ctxAt(3), rel)).toBe(1);
  });

  it("returns undefined for external targets", () => {
    const rel = {
      type: "hyperlink",
      target: "https://example.com",
      targetMode: "External",
    };
    expect(resolveSlideJumpIndex(ctxAt(0), rel)).toBeUndefined();
  });

  it("returns undefined for a slide that isn't in the deck", () => {
    expect(
      resolveSlideJumpIndex(ctxAt(0), { type: "slide", target: "slide9.xml" }),
    ).toBeUndefined();
    // With slide2.xml gone, its number would lead to slide3.xml.
    const ctx = ctxAt(0);
    ctx.presentation.slides.splice(1, 1);
    expect(
      resolveSlideJumpIndex(ctx, { type: "slide", target: "slide2.xml" }),
    ).toBeUndefined();
  });
});

describe("a link to a missing slide", () => {
  const jump = 'action="ppaction://hlinksldjump"';
  const linkedShape = `<p:sp>
<p:nvSpPr><p:cNvPr id="2" name="Linked"><a:hlinkClick r:id="rId9" ${jump}/></p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"><a:hlinkClick r:id="rId9" ${jump}/></a:rPr><a:t>Gone</a:t></a:r></a:p></p:txBody>
</p:sp>`;

  async function renderLinkTo(target: string, onNavigate: () => void) {
    const buffer = await buildCustomPptx({
      slides: [linkedShape, "", ""],
      extraFiles: {
        "ppt/slides/_rels/slide1.xml.rels": `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="${target}"/>
</Relationships>`,
      },
    });
    const presentation = buildPresentation(await readPptx(buffer));
    const { element } = renderSlide(presentation, presentation.slides[0], {
      onNavigate,
    });
    return element.querySelector<HTMLElement>('[data-pptx-node-id="2"]')!;
  }

  it("does nothing when clicked", async () => {
    const onNavigate = vi.fn();
    const shape = await renderLinkTo("slide9.xml", onNavigate);

    shape.click();
    for (const run of shape.querySelectorAll<HTMLElement>("span")) run.click();

    expect(onNavigate).not.toHaveBeenCalled();
    expect(shape.style.cursor).not.toBe("pointer");
    expect(shape.querySelector('[role="link"]')).toBeNull();
  });

  it("still opens a slide that is in the deck", async () => {
    const onNavigate = vi.fn();
    const shape = await renderLinkTo("slide3.xml", onNavigate);

    shape.click();

    expect(onNavigate).toHaveBeenCalledWith({ slideIndex: 2 });
  });
});

describe("resolveSlideNavigationIndex", () => {
  it("handles hlinksldjump with a relationship", () => {
    const rel = { type: "slide", target: "slide4.xml" };
    expect(
      resolveSlideNavigationIndex(ctxAt(0), "ppaction://hlinksldjump", rel),
    ).toBe(3);
  });

  it.each([
    ["ppaction://hlinkshowjump?jump=firstslide", 1, 0],
    ["ppaction://hlinkshowjump?jump=lastslide", 1, 3],
    ["ppaction://hlinkshowjump?jump=nextslide", 1, 2],
    ["ppaction://hlinkshowjump?jump=previousslide", 1, 0],
  ] as const)("handles %s", (action, from, expected) => {
    expect(resolveSlideNavigationIndex(ctxAt(from), action)).toBe(expected);
  });

  it("returns undefined at deck boundaries", () => {
    expect(
      resolveSlideNavigationIndex(
        ctxAt(3),
        "ppaction://hlinkshowjump?jump=nextslide",
      ),
    ).toBeUndefined();
    expect(
      resolveSlideNavigationIndex(
        ctxAt(0),
        "ppaction://hlinkshowjump?jump=previousslide",
      ),
    ).toBeUndefined();
  });

  it("returns undefined for unknown actions or missing input", () => {
    expect(
      resolveSlideNavigationIndex(ctxAt(0), "ppaction://customshow"),
    ).toBeUndefined();
    expect(resolveSlideNavigationIndex(ctxAt(0), undefined)).toBeUndefined();
  });
});

describe("slideJumpTitle", () => {
  it("formats a 1-based label", () => {
    expect(slideJumpTitle(0)).toBe("Go to slide 1");
    expect(slideJumpTitle(11)).toBe("Go to slide 12");
  });
});
