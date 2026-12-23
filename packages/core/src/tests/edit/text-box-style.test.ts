// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes (see operation.test.ts).
import { describe, expect, it } from "vitest";

import { applyEdit, getTextBoxStyle } from "../../edit/operation";
import type { EditOperation } from "../../edit/operation";
import type { ShapeNodeData } from "../../model/nodes/shape";
import { buildPresentation, PresentationData } from "../../model/presentation";
import { writePptx } from "../../ooxml/writer";
import { readPptx } from "../../ooxml/zip";
import { buildCustomPptx } from "../fixtures/fixture-extras";

const RUN = `<a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/><a:cs typeface="Arial"/><a:extLst/></a:rPr><a:t>Read the docs</a:t></a:r>`;

function shape(bodyPr = "<a:bodyPr/>", run = RUN): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="2" name="Text 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr>
<p:txBody>${bodyPr}<a:lstStyle/><a:p>${run}</a:p></p:txBody>
</p:sp>`;
}

async function open(slide: string): Promise<PresentationData> {
  const buffer = await buildCustomPptx({ slides: [slide] });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

function readText(pres: PresentationData): string {
  const { source } = pres.slides[0].nodes[0] as ShapeNodeData;
  return source
    .child("txBody")
    .element!.outerHTML.replace(/ xmlns:\w+="[^"]*"/g, "");
}

const readLinks = (pres: PresentationData) =>
  [...pres.slides[0].rels.values()]
    .filter((rel) => rel.type.endsWith("/hyperlink"))
    .map((rel) => [rel.target, rel.targetMode]);

type Edit = EditOperation extends infer Op
  ? Op extends { slideId: string; nodeId: string }
    ? Omit<Op, "slideId" | "nodeId">
    : never
  : never;

// Applies the edits, checks they survive saving and undo, and returns the text XML and links.
async function edit(slide: string, edits: Edit[]) {
  const pres = await open(slide);
  const before = readText(pres);
  const undos: (() => void)[] = [];
  for (const op of edits) {
    const { undo } = await applyEdit(pres, {
      ...op,
      slideId: pres.slides[0].id,
      nodeId: "2",
    } as EditOperation);
    undos.push(undo);
  }
  const text = readText(pres);
  const links = readLinks(pres);

  const saved = await writePptx(pres);
  const reopened = buildPresentation(
    await readPptx(saved.slice().buffer, { keepSourcePackage: true }),
  );
  expect(readText(reopened)).toBe(text);
  expect(readLinks(reopened)).toEqual(links);

  for (const undo of undos.reverse()) undo();
  expect(readText(pres)).toBe(before);
  expect(readLinks(pres)).toEqual([]);
  return { text, links };
}

const range = (start: number, end: number) => ({
  start: { paragraphIndex: 0, offset: start },
  end: { paragraphIndex: 0, offset: end },
});

describe("links and highlight", () => {
  it("links part of a run, in the order PowerPoint expects", async () => {
    const { text, links } = await edit(shape(), [
      {
        type: "setTextStyle",
        style: { link: "https://example.com/a?b=1&c=2", highlight: "#ffff00" },
        range: range(9, 13),
      },
    ]);
    expect(links).toEqual([["https://example.com/a?b=1&c=2", "External"]]);
    expect(text).toMatch(
      /<a:t>Read the <\/a:t><\/a:r><a:r><a:rPr lang="en-US" sz="1800"><a:highlight><a:srgbClr val="FFFF00"\/><\/a:highlight><a:latin typeface="Arial"\/><a:cs typeface="Arial"\/><a:hlinkClick \w+:id="rId\d+"\/><a:extLst\/><\/a:rPr><a:t>docs<\/a:t>/,
    );
  });

  it("shares one relationship between equal links, and removes a link", async () => {
    const link = "mailto:hi@example.com";
    const { text, links } = await edit(shape(), [
      { type: "setTextStyle", style: { link }, range: range(0, 4) },
      { type: "setTextStyle", style: { link }, range: range(9, 13) },
      { type: "setTextStyle", style: { link: null }, range: range(0, 4) },
    ]);
    expect(links).toEqual([[link, "External"]]);
    expect(text.match(/hlinkClick/g)).toHaveLength(1);
  });

  it("keeps the link when the text is typed over", async () => {
    const { text } = await edit(shape(), [
      { type: "setTextStyle", style: { link: "https://example.com" } },
      {
        type: "setTextBody",
        paragraphs: [
          {
            sourceParagraphIndex: 0,
            runs: [{ text: "Read more", sourceRun: [0, 0] }],
          },
        ],
      },
    ]);
    expect(text).toMatch(/hlinkClick \w+:id="rId\d+".*Read more/);
  });

  it("drops a link's tooltip and action when its address changes", async () => {
    const linked = RUN.replace(
      "<a:extLst/>",
      `<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide" tooltip="Tip"><a:extLst/></a:hlinkClick>`,
    );
    const { text, links } = await edit(shape(undefined, linked), [
      { type: "setTextStyle", style: { link: " https://example.com " } },
    ]);
    expect(links).toEqual([["https://example.com", "External"]]);
    expect(text).toMatch(
      /<a:hlinkClick \w+:id="rId\d+"><a:extLst\/><\/a:hlinkClick>/,
    );
  });

  it("keeps a link's tooltip when its address stays the same", async () => {
    const pres = await open(shape());
    const slide = pres.slides[0];
    const link = "https://example.com";
    const setLink = () =>
      applyEdit(pres, {
        type: "setTextStyle",
        slideId: slide.id,
        nodeId: "2",
        style: { link },
      });
    await setLink();
    const element = (slide.nodes[0] as ShapeNodeData).source
      .child("txBody")
      .element!.getElementsByTagName("a:hlinkClick")[0];
    element.setAttribute("tooltip", "Tip");
    // PowerPoint can write a relationship for each link, even to one address.
    const [id, rel] = [...slide.rels].find(
      ([, { target }]) => target === link,
    )!;
    slide.rels.delete(id);
    slide.rels.set("rId90", rel);
    slide.rels.set(id, rel);
    await setLink();
    expect(readText(pres)).toMatch(/hlinkClick [^>]*tooltip="Tip"/);
  });

  it("drops the old address once nothing links to it", async () => {
    const [first, second] = ["https://one.example", "https://two.example"];
    const relink = await edit(shape(), [
      { type: "setTextStyle", style: { link: first } },
      { type: "setTextStyle", style: { link: second }, range: range(0, 4) },
    ]);
    expect(relink.links.map(([target]) => target)).toEqual([first, second]);

    const replaced = await edit(shape(), [
      { type: "setTextStyle", style: { link: first } },
      { type: "setTextStyle", style: { link: second } },
    ]);
    expect(replaced.links.map(([target]) => target)).toEqual([second]);

    const removed = await edit(shape(), [
      { type: "setTextStyle", style: { link: first } },
      { type: "setTextStyle", style: { link: null } },
    ]);
    expect(removed.links).toEqual([]);

    const retyped = await edit(shape(), [
      { type: "setTextStyle", style: { link: first } },
      {
        type: "setTextBody",
        paragraphs: [
          { sourceParagraphIndex: 0, runs: [{ text: "Plain", link: null }] },
        ],
      },
    ]);
    expect(retyped.links).toEqual([]);
  });

  it("brings a dropped address back with undo", async () => {
    const pres = await open(shape());
    const slideId = pres.slides[0].id;
    const setLink = (link: string | null) =>
      applyEdit(pres, {
        type: "setTextStyle",
        slideId,
        nodeId: "2",
        style: { link },
      });
    const first = [["https://one.example", "External"]];
    await setLink("https://one.example");
    for (const link of ["https://two.example", null]) {
      const { undo } = await setLink(link);
      expect(readLinks(pres)).not.toEqual(first);
      undo();
      expect(readLinks(pres)).toEqual(first);
      const saved = await writePptx(pres);
      const reopened = buildPresentation(
        await readPptx(saved.slice().buffer, { keepSourcePackage: true }),
      );
      expect(readLinks(reopened)).toEqual(first);
      expect(readText(reopened)).toBe(readText(pres));
    }
  });

  it("takes the link off the end of the paragraph too", async () => {
    const { text } = await edit(
      shape(
        undefined,
        `${RUN}<a:endParaRPr lang="en-US"><a:hlinkClick r:id=""/></a:endParaRPr>`,
      ),
      [{ type: "setTextStyle", style: { link: null } }],
    );
    expect(text).not.toContain("hlinkClick");
  });

  it("keeps an address the shape itself links to", async () => {
    const pres = await open(shape());
    const slide = pres.slides[0];
    const setLink = (link: string | null) =>
      applyEdit(pres, {
        type: "setTextStyle",
        slideId: slide.id,
        nodeId: "2",
        style: { link },
      });
    await setLink("https://example.com");
    const { source } = slide.nodes[0] as ShapeNodeData;
    const link = source.element!.getElementsByTagName("a:hlinkClick")[0];
    source
      .element!.getElementsByTagName("p:cNvPr")[0]
      .append(link.cloneNode(true));
    await setLink(null);
    expect(readText(pres)).not.toContain("hlinkClick");
    expect(readLinks(pres)).toEqual([["https://example.com", "External"]]);
  });

  it("leaves the end of the paragraph unlinked", async () => {
    const { text } = await edit(
      shape(undefined, `${RUN}<a:endParaRPr lang="en-US"/>`),
      [{ type: "setTextStyle", style: { link: "https://example.com" } }],
    );
    expect(text).toContain(`<a:endParaRPr lang="en-US"/>`);
  });

  it.each([
    "javascript:alert(1)",
    "example.com",
    "file:///etc/passwd",
    "https://example.com/a b",
  ])("rejects %s", async (link) => {
    const pres = await open(shape());
    await expect(
      applyEdit(pres, {
        type: "setTextStyle",
        slideId: pres.slides[0].id,
        nodeId: "2",
        style: { link },
      }),
    ).rejects.toThrow("invalid link");
    expect(readLinks(pres)).toEqual([]);
  });
});

describe("text box", () => {
  it("sets the vertical alignment and autofit, keeping the rest", async () => {
    const { text } = await edit(
      shape(
        `<a:bodyPr lIns="0" rtlCol="0"><a:prstTxWarp prst="textNoShape"/><a:spAutoFit/><a:extLst/></a:bodyPr>`,
      ),
      [
        {
          type: "setTextBoxStyle",
          style: { verticalAlign: "middle", autofit: "none" },
        },
      ],
    );
    expect(text).toContain(
      `<a:bodyPr lIns="0" rtlCol="0" anchor="ctr"><a:prstTxWarp prst="textNoShape"/><a:noAutofit/><a:extLst/></a:bodyPr>`,
    );
  });

  it("drops the scale of a shrunk text along with the mode", async () => {
    const shrunk = shape(
      `<a:bodyPr anchor="b"><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>`,
    );
    const resized = await edit(shrunk, [
      { type: "setTextBoxStyle", style: { autofit: "resize" } },
    ]);
    expect(resized.text).toContain(
      `<a:bodyPr anchor="b"><a:spAutoFit/></a:bodyPr>`,
    );
    const inherited = await edit(shrunk, [
      {
        type: "setTextBoxStyle",
        style: { autofit: null, verticalAlign: null },
      },
    ]);
    expect(inherited.text).toContain(`<a:bodyPr/>`);
  });

  it("keeps the saved scale when the text already shrinks", async () => {
    const bodyPr = `<a:bodyPr><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr>`;
    const { text } = await edit(shape(bodyPr), [
      { type: "setTextBoxStyle", style: { autofit: "shrink" } },
    ]);
    expect(text).toContain(bodyPr);
  });

  it("reads the style, with PowerPoint's defaults", async () => {
    const read = async (bodyPr?: string) => {
      const pres = await open(shape(bodyPr));
      return getTextBoxStyle(pres, pres.slides[0].id, "2");
    };
    expect(await read()).toEqual({ verticalAlign: "top", autofit: "none" });
    expect(
      await read(`<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>`),
    ).toEqual({ verticalAlign: "bottom", autofit: "shrink" });
  });

  it("inherits from the layout, then the master", async () => {
    const placeholder = (id: number, bodyPr: string) => `<p:sp>
<p:nvSpPr><p:cNvPr id="${id}" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr>
<p:txBody>${bodyPr}<a:lstStyle/><a:p>${RUN}</a:p></p:txBody>
</p:sp>`;
    const read = async (layout: string, own = "<a:bodyPr/>") => {
      const buffer = await buildCustomPptx({
        slides: [placeholder(2, own)],
        layoutShapesXml: placeholder(2, layout),
        masterShapesXml: placeholder(
          2,
          `<a:bodyPr anchor="ctr"><a:normAutofit/></a:bodyPr>`,
        ),
      });
      const pres = buildPresentation(
        await readPptx(buffer, { keepSourcePackage: true }),
      );
      return getTextBoxStyle(pres, pres.slides[0].id, "2");
    };
    expect(await read("<a:bodyPr/>")).toEqual({
      verticalAlign: "middle",
      autofit: "shrink",
    });
    expect(await read(`<a:bodyPr anchor="b"/>`)).toEqual({
      verticalAlign: "bottom",
      autofit: "shrink",
    });
    expect(
      await read("<a:bodyPr/>", "<a:bodyPr><a:noAutofit/></a:bodyPr>"),
    ).toEqual({ verticalAlign: "middle", autofit: "none" });
  });

  it("skips a master's date box that shares an untyped placeholder's idx", async () => {
    const placeholder = (ph: string, bodyPr: string) => `<p:sp>
<p:nvSpPr><p:cNvPr id="2" name="Content"/><p:cNvSpPr/><p:nvPr><p:ph ${ph}/></p:nvPr></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="0" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr>
<p:txBody>${bodyPr}<a:lstStyle/><a:p>${RUN}</a:p></p:txBody>
</p:sp>`;
    const buffer = await buildCustomPptx({
      slides: [placeholder(`sz="half" idx="2"`, "<a:bodyPr/>")],
      layoutShapesXml: placeholder(`sz="half" idx="2"`, "<a:bodyPr/>"),
      masterShapesXml:
        placeholder(
          `type="body" idx="1"`,
          `<a:bodyPr><a:normAutofit/></a:bodyPr>`,
        ) +
        placeholder(`type="dt" sz="half" idx="2"`, `<a:bodyPr anchor="ctr"/>`),
    });
    const pres = buildPresentation(
      await readPptx(buffer, { keepSourcePackage: true }),
    );
    expect(getTextBoxStyle(pres, pres.slides[0].id, "2")).toEqual({
      verticalAlign: "top",
      autofit: "shrink",
    });
  });
});
