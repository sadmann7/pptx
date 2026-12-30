import { expect, it, vi } from "vitest";

import type { ShapeNodeData } from "../../model/nodes/shape";
import { buildPresentation } from "../../model/presentation";
import { readPptx } from "../../ooxml/zip";
import { measureShapeText } from "../../renderer/measure-text";
import { buildRichPptx, tinyPngBytes } from "../fixtures/rich-pptx";

it("makes no URL for a picture fill that loads after measuring", async () => {
  const buffer = await buildRichPptx({
    shapesXml: `<p:sp><p:nvSpPr><p:cNvPr id="20" name="Filled"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>
<p:txBody><a:bodyPr/><a:p><a:r><a:t>Text</a:t></a:r></a:p></p:txBody></p:sp>`,
    extraSlideRelsXml: `<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>`,
    binaryParts: { "ppt/media/image1.png": tinyPngBytes() },
  });
  const presentation = buildPresentation(
    await readPptx(buffer, { lazyMedia: true }),
  );
  const [slide] = presentation.slides;
  const shape = slide.nodes.find(({ id }) => id === "20") as ShapeNodeData;
  const createObjectURL = vi.spyOn(URL, "createObjectURL");

  measureShapeText(presentation, slide, shape, shape.textBody!, true);
  await vi.waitFor(() => expect(presentation.media.size).toBe(1));
  await new Promise((resolve) => setTimeout(resolve));

  expect(createObjectURL).not.toHaveBeenCalled();
  createObjectURL.mockRestore();
});
