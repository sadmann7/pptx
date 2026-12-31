import type { NodeClipboard, PresentationData } from "@diceui/pptx-core";
import { describe, expect, it } from "vitest";

import {
  type Cut,
  readClipboardToken,
  stashNodes,
  takeStash,
  writeClipboardToken,
} from "../selection/clipboard";

function fakeDataTransfer(keep?: Set<string>) {
  const data = new Map<string, string>();
  return {
    setData: (type: string, value: string) => {
      if (!keep || keep.has(type)) data.set(type, value);
    },
    getData: (type: string) => data.get(type) ?? "",
  } as DataTransfer;
}

describe("clipboard token", () => {
  it("round-trips through the custom type", () => {
    const data = fakeDataTransfer();
    writeClipboardToken(data, "abc-123", "One\nTwo <3");

    expect(readClipboardToken(data)).toBe("abc-123");
    expect(data.getData("text/plain")).toBe("One\nTwo <3");
    expect(data.getData("text/html")).toContain("<p>One</p><p>Two &#60;3</p>");
  });

  it("falls back to the HTML when the clipboard drops custom types", () => {
    const data = fakeDataTransfer(new Set(["text/plain", "text/html"]));
    writeClipboardToken(data, "abc-123", "");

    expect(readClipboardToken(data)).toBe("abc-123");
  });

  it("reads nothing from foreign clipboard content", () => {
    const data = fakeDataTransfer();
    data.setData("text/html", "<p>Hello</p>");

    expect(readClipboardToken(data)).toBeNull();
  });
});

describe("paste offset", () => {
  const deck = {
    slides: [
      {
        id: "slide1",
        nodes: [{ id: "2", position: { x: 5, y: 5 } }],
        nodesMaterialized: true,
      },
    ],
  } as PresentationData;
  const otherDeck = {} as PresentationData;
  const copy = (cut?: Cut) =>
    stashNodes(deck, "slide1", Promise.resolve({} as NodeClipboard), cut);
  const offsets = (token: string, target: PresentationData, slideId: string) =>
    [1, 2, 3].map(() => takeStash(token, target, slideId)?.offset);

  it("shifts every paste on the copied slide, where the original is in the way", () => {
    expect(offsets(copy(), deck, "slide1")).toEqual([10, 20, 30]);
  });

  it.each([
    ["is still running", true, { id: "2", position: { x: 5, y: 5 } }],
    ["has landed", false, { id: "3", position: { x: 5, y: 5 } }],
    ["had its id reused", false, { id: "2", position: { x: 9, y: 5 } }],
  ])(
    "shifts every paste after the first when the cut %s",
    (_, isPending, node) => {
      const token = copy({ isPending, nodes: [node] });
      expect(offsets(token, deck, "slide1")).toEqual([0, 10, 20]);
    },
  );

  it("shifts every paste once a cut has failed or been undone", () => {
    const nodes = [{ id: "2", position: { x: 5, y: 5 } }];
    const token = copy({ isPending: false, nodes });
    expect(offsets(token, deck, "slide1")).toEqual([10, 20, 30]);
  });

  it("shifts every paste after the first on another slide", () => {
    const token = copy();
    expect(offsets(token, deck, "slide2")).toEqual([0, 10, 20]);
    expect(takeStash(token, deck, "slide3")?.offset).toBe(0);
    expect(takeStash(token, deck, "slide2")?.offset).toBe(30);
  });

  it("counts another deck's slides apart, and starts over on a new copy", () => {
    const token = copy();
    takeStash(token, deck, "slide1");
    expect(offsets(token, otherDeck, "slide1")).toEqual([0, 10, 20]);
    expect(takeStash(copy(), deck, "slide1")?.offset).toBe(10);
    expect(takeStash(token, deck, "slide1")).toBeNull();
  });
});
