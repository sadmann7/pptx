// @vitest-environment jsdom
// jsdom, since happy-dom's XML parser drops namespaced attributes (see operation.test.ts).
import { describe, expect, it } from "vitest";

import { applyEdit, getParagraphStyles } from "../../edit/operation";
import type { ParagraphStyle } from "../../edit/paragraph-style";
import type { ShapeNodeData } from "../../model/nodes/shape";
import { buildPresentation, PresentationData } from "../../model/presentation";
import { writePptx } from "../../ooxml/writer";
import { readPptx } from "../../ooxml/zip";
import { buildCustomPptx } from "../fixtures/fixture-extras";

const LIST_STYLE = `<a:lstStyle>
<a:lvl1pPr marL="228600" indent="-228600"><a:lnSpc><a:spcPct val="90000"/></a:lnSpc><a:spcBef><a:spcPts val="1000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2800"/></a:lvl1pPr>
<a:lvl2pPr marL="685800" indent="-228600"><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2400"/></a:lvl2pPr>
</a:lstStyle>`;

function shape(paragraphs: string, listStyle = "<a:lstStyle/>"): string {
  return `<p:sp>
<p:nvSpPr><p:cNvPr id="2" name="Text 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
<p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4572000" cy="914400"/></a:xfrm></p:spPr>
<p:txBody><a:bodyPr/>${listStyle}${paragraphs}</p:txBody>
</p:sp>`;
}

const p = (pPr = "", text = "Text") =>
  `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p>`;

async function open(slide: string): Promise<PresentationData> {
  const buffer = await buildCustomPptx({ slides: [slide] });
  return buildPresentation(await readPptx(buffer, { keepSourcePackage: true }));
}

function readProperties(pres: PresentationData): string[] {
  const { textBody } = pres.slides[0].nodes[0] as ShapeNodeData;
  return textBody!.paragraphs.map((paragraph) =>
    (paragraph.properties?.element?.outerHTML ?? "").replace(
      / xmlns:\w+="[^"]*"/g,
      "",
    ),
  );
}

async function reopen(pres: PresentationData): Promise<PresentationData> {
  const saved = await writePptx(pres);
  return buildPresentation(
    await readPptx(saved.slice().buffer, { keepSourcePackage: true }),
  );
}

// Applies each style in turn and returns the saved `a:pPr` of every paragraph.
async function format(
  slide: string,
  styles: ParagraphStyle[],
  paragraphIndex?: number,
): Promise<string[]> {
  const pres = await open(slide);
  const before = readProperties(pres);
  const position = { paragraphIndex: paragraphIndex ?? 0, offset: 0 };
  const undos: (() => void)[] = [];
  for (const style of styles) {
    const result = await applyEdit(pres, {
      type: "setParagraphStyle",
      slideId: pres.slides[0].id,
      nodeId: "2",
      style,
      range:
        paragraphIndex === undefined
          ? undefined
          : { start: position, end: position },
    });
    undos.push(result.undo);
  }
  const after = readProperties(pres);
  expect(readProperties(await reopen(pres))).toEqual(after);

  for (const undo of undos.reverse()) undo();
  expect(readProperties(pres)).toEqual(before);
  return after;
}

const ARIAL = `<a:buFont typeface="Arial" panose="020B0604020202020204" pitchFamily="34" charset="0"/>`;
const NUMBER = `<a:buFont typeface="+mj-lt"/><a:buAutoNum type="arabicPeriod"/>`;

describe("lists", () => {
  it("writes the markers and gutters PowerPoint does in a text box", async () => {
    expect(await format(shape(p()), [{ list: "bullet" }])).toEqual([
      `<a:pPr marL="285750" indent="-285750">${ARIAL}<a:buChar char="•"/></a:pPr>`,
    ]);
    expect(await format(shape(p()), [{ list: "number" }])).toEqual([
      `<a:pPr marL="342900" indent="-342900">${NUMBER}</a:pPr>`,
    ]);
  });

  it("switches markers and turns them off without leaving a gutter", async () => {
    expect(
      await format(shape(p()), [{ list: "bullet" }, { list: "number" }]),
    ).toEqual([`<a:pPr marL="342900" indent="-342900">${NUMBER}</a:pPr>`]);
    expect(
      await format(shape(p(`<a:pPr algn="ctr"/>`)), [
        { list: "bullet" },
        { list: "none" },
      ]),
    ).toEqual([`<a:pPr algn="ctr"/>`]);
  });

  it("overrides and restores a marker inherited from the list style", async () => {
    const slide = shape(p() + p(`<a:pPr lvl="1"/>`), LIST_STYLE);
    expect(await format(slide, [{ list: "none" }])).toEqual([
      `<a:pPr marL="0" indent="0"><a:buNone/></a:pPr>`,
      `<a:pPr lvl="1" marL="457200" indent="0"><a:buNone/></a:pPr>`,
    ]);
    expect(await format(slide, [{ list: "none" }, { list: "bullet" }])).toEqual(
      [`<a:pPr/>`, `<a:pPr lvl="1"/>`],
    );
    expect(await format(slide, [{ list: "number" }, { list: null }])).toEqual([
      `<a:pPr/>`,
      `<a:pPr lvl="1"/>`,
    ]);
  });

  it("keeps the look of paragraphs that already have the marker", async () => {
    const custom = `<a:pPr marL="400050" indent="-400050"><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buFont typeface="Wingdings"/><a:buChar char="§"/></a:pPr>`;
    const [first, second] = await format(shape(p(custom) + p()), [
      { list: "bullet" },
    ]);
    expect(first).toBe(custom);
    expect(second).toContain(`<a:buChar char="•"/>`);
  });

  it("puts new children where the schema wants them", async () => {
    const [pPr] = await format(
      shape(
        p(
          `<a:pPr><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:tabLst/><a:defRPr/></a:pPr>`,
        ),
      ),
      [{ list: "number", lineSpacing: 1.5, spaceBefore: 6, spaceAfter: 12 }],
    );
    expect(pPr).toBe(
      `<a:pPr marL="342900" indent="-342900"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="600"/></a:spcBef><a:spcAft><a:spcPts val="1200"/></a:spcAft><a:buClr><a:srgbClr val="FF0000"/></a:buClr>${NUMBER}<a:tabLst/><a:defRPr/></a:pPr>`,
    );
  });
});

describe("indent levels", () => {
  it("shifts a paragraph's own margin with its level, and back", async () => {
    const list = `<a:pPr marL="285750" indent="-285750"><a:buChar char="•"/></a:pPr>`;
    expect(await format(shape(p(list) + p()), [{ level: 1 }])).toEqual([
      `<a:pPr marL="742950" indent="-285750" lvl="1"><a:buChar char="•"/></a:pPr>`,
      `<a:pPr lvl="1"/>`,
    ]);
    expect(await format(shape(p(list)), [{ level: 2 }, { level: 0 }])).toEqual([
      list,
    ]);
  });

  it("changes only the paragraphs in range", async () => {
    expect(await format(shape(p() + p()), [{ level: 3 }], 1)).toEqual([
      "",
      `<a:pPr lvl="3"/>`,
    ]);
  });
});

describe("getParagraphStyles", () => {
  it("reports inherited and own values", async () => {
    const pres = await open(
      shape(
        p() +
          p(
            `<a:pPr lvl="1"><a:lnSpc><a:spcPts val="2000"/></a:lnSpc><a:spcAft><a:spcPct val="50000"/></a:spcAft><a:buAutoNum type="alphaLcPeriod"/></a:pPr>`,
          ),
        LIST_STYLE,
      ),
    );
    expect(getParagraphStyles(pres, pres.slides[0].id, "2")).toEqual([
      {
        list: "bullet",
        level: 0,
        lineSpacing: 0.9,
        spaceBefore: 10,
        spaceAfter: 0,
      },
      {
        list: "number",
        level: 1,
        lineSpacing: null,
        spaceBefore: 0,
        spaceAfter: 9,
      },
    ]);
  });
});

it.each<ParagraphStyle>([
  { level: 9 },
  { level: 1.5 },
  { lineSpacing: 0 },
  { spaceBefore: -1 },
  { spaceAfter: Number.NaN },
])("rejects %o without touching the slide", async (style) => {
  const pres = await open(shape(p()));
  await expect(
    applyEdit(pres, {
      type: "setParagraphStyle",
      slideId: pres.slides[0].id,
      nodeId: "2",
      style,
    }),
  ).rejects.toThrow("invalid");
  expect(pres.sourcePackage!.getDirtyPaths().size).toBe(0);
});

it("saves line feeds in typed text as line breaks", async () => {
  const pres = await open(shape(p()));
  await applyEdit(pres, {
    type: "setTextBody",
    slideId: pres.slides[0].id,
    nodeId: "2",
    paragraphs: [
      {
        sourceParagraphIndex: 0,
        runs: [{ text: "One\nTwo\vThr\u0001ee", sourceRun: [0, 0] }],
      },
    ],
  });
  const reopened = await reopen(pres);
  const { textBody } = reopened.slides[0].nodes[0] as ShapeNodeData;
  expect(textBody!.paragraphs[0].runs.map((run) => run.text)).toEqual([
    "One",
    "\n",
    "Two",
    "\n",
    "Three",
  ]);
});
