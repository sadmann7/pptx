import { describe, expect, it } from "vitest";

import {
  expandToWord,
  expandToLink,
  getActiveTextStyle,
  getDomPoint,
  getParagraphText,
  getRangeRuns,
  getTextPosition,
  getTextRange,
  readBackTextBody,
  replaceTextRange,
} from "../selection/text-range";

function textContainer(html: string): HTMLElement {
  const container = document.createElement("div");
  container.innerHTML = html;
  document.body.appendChild(container);
  return container;
}

const BULLETED = `<div data-pptx-p="0"><span data-pptx-bullet="">•</span><span data-pptx-r="0">Hello </span><span data-pptx-r="1">world</span></div><div data-pptx-p="1"><span data-pptx-r="0">Two</span><br><span data-pptx-r="2">lines</span></div>`;

describe("getTextPosition", () => {
  it("counts characters across runs and skips bullets", () => {
    const container = textContainer(BULLETED);
    const world = container.querySelector('[data-pptx-r="1"]')!.firstChild!;

    expect(getTextPosition(container, world, 2)).toEqual({
      paragraphIndex: 0,
      offset: 8,
    });
    container.remove();
  });

  it("counts a rendered line break as one character", () => {
    const container = textContainer(BULLETED);
    const lines = container.querySelector('[data-pptx-r="2"]')!.firstChild!;

    expect(getTextPosition(container, lines, 1)).toEqual({
      paragraphIndex: 1,
      offset: 5,
    });
    expect(getParagraphText(container.children[1] as HTMLElement)).toBe(
      "Two\nlines",
    );
    container.remove();
  });

  it("maps element-level points and points between paragraphs", () => {
    const container = textContainer(BULLETED);
    const firstParagraph = container.children[0];

    // After the bullet and the first run.
    expect(getTextPosition(container, firstParagraph, 2)).toEqual({
      paragraphIndex: 0,
      offset: 6,
    });
    expect(getTextPosition(container, container, 1)).toEqual({
      paragraphIndex: 1,
      offset: 0,
    });
    expect(getTextPosition(container, container, 2)).toEqual({
      paragraphIndex: 1,
      offset: 9,
    });
    expect(getTextPosition(container, document.body, 0)).toBeNull();
    container.remove();
  });

  it("maps a DOM range spanning paragraphs", () => {
    const container = textContainer(BULLETED);
    const range = document.createRange();
    range.setStart(
      container.querySelector('[data-pptx-r="1"]')!.firstChild!,
      1,
    );
    range.setEnd(
      container.children[1].querySelector('[data-pptx-r="0"]')!.firstChild!,
      2,
    );

    expect(getTextRange(container, range)).toEqual({
      start: { paragraphIndex: 0, offset: 7 },
      end: { paragraphIndex: 1, offset: 2 },
    });
    container.remove();
  });
});

describe("getDomPoint", () => {
  it("is the inverse of getTextPosition", () => {
    const container = textContainer(BULLETED);
    for (const position of [
      { paragraphIndex: 0, offset: 0 },
      { paragraphIndex: 0, offset: 8 },
      { paragraphIndex: 0, offset: 11 },
      { paragraphIndex: 1, offset: 2 },
      { paragraphIndex: 1, offset: 6 },
    ]) {
      const point = getDomPoint(container, position)!;
      expect(getTextPosition(container, point[0], point[1])).toEqual(position);
    }
    expect(getDomPoint(container, { paragraphIndex: 5, offset: 0 })).toBeNull();
    container.remove();
  });
});

describe("expandToWord", () => {
  it("expands a caret to the word around it", () => {
    expect(expandToWord("Hello world", 2)).toEqual([0, 5]);
    expect(expandToWord("Hello world", 5)).toEqual([0, 5]);
    expect(expandToWord("Hello world", 11)).toEqual([6, 11]);
    expect(expandToWord("don't stop", 1)).toEqual([0, 5]);
    expect(expandToWord("Café olé", 2)).toEqual([0, 4]);
  });

  it("returns null between words", () => {
    expect(expandToWord("a  b", 2)).toBeNull();
    expect(expandToWord("", 0)).toBeNull();
  });
});

describe("expandToLink", () => {
  it("counts the line breaks before the link", () => {
    const container = textContainer(
      `<div data-pptx-p="0"><span data-pptx-r="0">One</span><br><span data-pptx-r="1">see </span>` +
        `<a data-pptx-r="2" href="https://a.com">my docs</a><span data-pptx-r="3"> end</span></div>`,
    );
    const paragraph = container.firstElementChild as HTMLElement;
    expect(expandToLink(paragraph, 10)).toEqual([8, 15]);
    expect(expandToLink(paragraph, 15)).toEqual([8, 15]);
    expect(expandToLink(paragraph, 2)).toBeNull();
    container.remove();
  });
});

describe("getActiveTextStyle", () => {
  it("turns toggles on only when every run has them, and nulls mixed values", () => {
    const container = textContainer(
      `<div data-pptx-p="0" style="text-align: center">` +
        `<span data-pptx-r="0" style="font-weight: bold; font-size: 24pt; color: rgb(255, 0, 0); font-family: Arial; text-decoration: underline">A</span>` +
        `<span data-pptx-r="1" style="font-weight: bold; font-size: 18pt; color: rgb(255, 0, 0); font-family: Arial">B</span>` +
        `</div>`,
    );
    const runs = Array.from(
      container.querySelectorAll<HTMLElement>("[data-pptx-r]"),
    );
    const paragraphs = [container.firstElementChild as HTMLElement];

    expect(getActiveTextStyle(runs, paragraphs)).toEqual({
      bold: true,
      italic: false,
      underline: false,
      strikethrough: false,
      color: "#FF0000",
      fontFamily: "Arial",
      fontSize: null,
      align: "center",
      list: null,
      level: null,
      lineSpacing: null,
      spaceBefore: null,
      spaceAfter: null,
      highlight: null,
      link: null,
    });
    expect(getActiveTextStyle(runs.slice(0, 1), paragraphs)).toMatchObject({
      underline: true,
      fontSize: 24,
    });
    expect(getActiveTextStyle([], paragraphs)).toBeNull();
    container.remove();
  });

  it("nulls the paragraph values that differ and keeps the ones shared", () => {
    const container = textContainer(
      `<div data-pptx-p="0"><span data-pptx-r="0">A</span></div>`,
    );
    const runs = [container.querySelector<HTMLElement>("[data-pptx-r]")!];
    const shared = { level: 1, lineSpacing: 1.5, spaceBefore: 6 };

    expect(
      getActiveTextStyle(
        runs,
        [],
        [
          { ...shared, list: "bullet", spaceAfter: 0 },
          { ...shared, list: "number", spaceAfter: 12 },
        ],
      ),
    ).toMatchObject({ ...shared, list: null, spaceAfter: null });
    container.remove();
  });
});

describe("getActiveTextStyle font size", () => {
  it("reports the size the file stores, before autofit shrinks it", () => {
    const container = textContainer(
      `<div data-pptx-p="0"><span data-pptx-r="0" style="font-size: 15pt">A</span></div>`,
    );
    container.setAttribute("data-pptx-font-scale", "0.625");
    const runs = Array.from(
      container.querySelectorAll<HTMLElement>("[data-pptx-r]"),
    );

    expect(getActiveTextStyle(runs, [])?.fontSize).toBe(24);
    container.remove();
  });
});

describe("getRangeRuns", () => {
  it("skips a run the range only touches at its edge", () => {
    const container = textContainer(BULLETED);
    const [hello, world] = Array.from(
      container.querySelectorAll<HTMLElement>("[data-pptx-r]"),
    );
    const range = document.createRange();
    range.setStart(hello.firstChild!, 0);
    range.setEnd(world.firstChild!, 0);

    expect(getRangeRuns(container, range).runs).toEqual([hello]);
    container.remove();
  });
});

describe("readBackTextBody", () => {
  it("keeps rendered line breaks and drops the trailing one", () => {
    const container = textContainer(
      `${BULLETED}<div data-pptx-p="2"><span data-pptx-r="0">End</span><br></div>`,
    );

    expect(readBackTextBody(container)).toEqual([
      {
        sourceParagraphIndex: 0,
        runs: [
          { text: "Hello ", sourceRun: [0, 0] },
          { text: "world", sourceRun: [0, 1] },
        ],
      },
      {
        sourceParagraphIndex: 1,
        runs: [
          { text: "Two", sourceRun: [1, 0] },
          { text: "\n", sourceRun: [1, 0] },
          { text: "lines", sourceRun: [1, 2] },
        ],
      },
      { sourceParagraphIndex: 2, runs: [{ text: "End", sourceRun: [2, 0] }] },
    ]);
    container.remove();
  });
});

describe("replaceTextRange", () => {
  const paragraphs = [
    {
      sourceParagraphIndex: 0,
      runs: [
        { text: "Red ", sourceRun: [0, 0] as [number, number] },
        { text: "apples", sourceRun: [0, 1] as [number, number] },
      ],
    },
    {
      sourceParagraphIndex: 1,
      runs: [{ text: "Pears", sourceRun: [1, 0] as [number, number] }],
    },
  ];

  it("joins what is left around the range and splits it at each line", () => {
    const range = {
      start: { paragraphIndex: 0, offset: 6 },
      end: { paragraphIndex: 1, offset: 2 },
    };
    expect(replaceTextRange(paragraphs, range, ["", ""])).toEqual({
      paragraphs: [
        {
          sourceParagraphIndex: 0,
          runs: [
            { text: "Red ", sourceRun: [0, 0] },
            { text: "ap", sourceRun: [0, 1] },
          ],
        },
        {
          sourceParagraphIndex: 0,
          runs: [{ text: "ars", sourceRun: [1, 0] }],
        },
      ],
      caret: { paragraphIndex: 1, offset: 0 },
    });
  });

  it("keeps a run to type into in the empty paragraphs it leaves", () => {
    const range = {
      start: { paragraphIndex: 0, offset: 0 },
      end: { paragraphIndex: 1, offset: 5 },
    };
    const result = replaceTextRange(paragraphs, range, ["", "x"]);
    expect(result.paragraphs.map((paragraph) => paragraph.runs)).toEqual([
      [{ text: "", sourceRun: [0, 0] }],
      [{ text: "x", sourceRun: [0, 0] }],
    ]);
    expect(result.caret).toEqual({ paragraphIndex: 1, offset: 1 });
  });
});

describe("text typed after a link", () => {
  const TYPED = `<div data-pptx-p="0"><a href="https://a.com" data-pptx-r="0">Site</a><span data-pptx-r="0" data-presentation-unlinked=""> and</span><br>more</div>`;

  it("keeps the break after it out of the link", () => {
    const container = textContainer(TYPED);
    expect(
      readBackTextBody(container)[0].runs.map(({ text, link }) => [text, link]),
    ).toEqual([
      ["Site", undefined],
      [" and", null],
      ["\n", null],
      ["more", null],
    ]);
    container.remove();
  });

  it("keeps lines pasted into it out of the link", () => {
    const container = textContainer(TYPED);
    const { paragraphs } = replaceTextRange(
      readBackTextBody(container),
      {
        start: { paragraphIndex: 0, offset: 7 },
        end: { paragraphIndex: 0, offset: 8 },
      },
      ["x", "y"],
    );
    expect(paragraphs.map(({ runs }) => runs.map(({ link }) => link))).toEqual([
      [undefined, null, null],
      [null, null, null],
    ]);
    container.remove();
  });
});

describe("lines of an exact height", () => {
  it("reads the breaks between them", () => {
    const container = textContainer(
      `<div data-pptx-p="0"><div><span data-pptx-r="0">one</span><br></div><div><br></div><div><span data-pptx-r="3">two</span></div></div>`,
    );
    expect(
      readBackTextBody(container)[0].runs.map(({ text, sourceRun }) => [
        text,
        sourceRun?.[1],
      ]),
    ).toEqual([
      ["one", 0],
      ["\n", 0],
      ["\n", 0],
      ["two", 3],
    ]);
    expect(getParagraphText(container.children[0] as HTMLElement)).toBe(
      "one\n\ntwo",
    );
    container.remove();
  });
});
