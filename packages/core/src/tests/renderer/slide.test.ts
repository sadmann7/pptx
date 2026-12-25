import { describe, expect, it } from "vitest";

import { buildPresentation } from "../../model/presentation";
import { readPptx } from "../../ooxml/zip";
import type { SlideRendererOptions } from "../../renderer/slide";
import { renderSlide } from "../../renderer/slide";
import type { RichPptxOptions } from "../fixtures/rich-pptx";
import { buildRichPptx, tinyPngBytes } from "../fixtures/rich-pptx";

async function renderContainer(
  options?: SlideRendererOptions,
): Promise<HTMLElement> {
  const buffer = await buildRichPptx({});
  const files = await readPptx(buffer);
  const presentation = buildPresentation(files);
  return renderSlide(presentation, presentation.slides[0], options).element;
}

describe("slide container clipping", () => {
  it("clips content by default", async () => {
    const element = await renderContainer();
    expect(element.style.overflow).toBe("hidden");
  });

  it("clips content when clipContent is true", async () => {
    const element = await renderContainer({ clipContent: true });
    expect(element.style.overflow).toBe("hidden");
  });

  it("leaves content visible when clipContent is false", async () => {
    const element = await renderContainer({ clipContent: false });
    expect(element.style.overflow).toBe("visible");
  });
});

it("keeps the page's text alignment out of the slide", async () => {
  const button = document.createElement("button");
  button.style.textAlign = "center";
  const slide = await renderContainer();
  button.append(slide);
  document.body.append(button);
  expect(getComputedStyle(slide).textAlign).toBe("start");
  button.remove();
});

const PICTURE_FILL = `<a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`;

describe("disposing while a picture loads", () => {
  it.each<[string, RichPptxOptions]>([
    [
      "picture",
      {
        shapesXml: `<p:pic><p:nvPicPr><p:cNvPr id="20" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`,
      },
    ],
    [
      "picture fill",
      {
        shapesXml: `<p:sp><p:nvSpPr><p:cNvPr id="20" name="Filled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${PICTURE_FILL}</p:spPr></p:sp>`,
      },
    ],
    [
      "background picture",
      {
        slideBg: `<p:bg><p:bgPr>${PICTURE_FILL}<a:effectLst/></p:bgPr></p:bg>`,
      },
    ],
  ])("makes no URL for a %s that loads afterwards", async (_, deck) => {
    const buffer = await buildRichPptx({
      ...deck,
      extraSlideRelsXml: `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>`,
      binaryParts: { "ppt/media/image1.png": tinyPngBytes() },
    });
    const presentation = buildPresentation(
      await readPptx(buffer, { lazyMedia: true }),
    );
    const mediaUrlCache = new Map<string, string>();
    const handle = renderSlide(presentation, presentation.slides[0], {
      mediaUrlCache,
    });

    handle.dispose();
    await handle.ready;

    expect(presentation.media.size).toBe(1);
    expect(mediaUrlCache.size).toBe(0);
  });
});
