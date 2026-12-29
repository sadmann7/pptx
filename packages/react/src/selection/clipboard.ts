import type { NodeClipboard, SlideData } from "@diceui/pptx-core";

// Carries only a token: packaging images is async, and a copy event sets its data synchronously.
const CLIPBOARD_TYPE = "application/x-diceui-pptx";

// Each paste that would land on the original or on an earlier copy shifts by this, as in PowerPoint.
export const PASTE_OFFSET = 10;

interface Stash {
  token: string;
  clipboard: Promise<NodeClipboard>;
  slide: SlideData;
  // By slide rather than by id, since a new slide can take a deleted one's id.
  pastesBySlide: WeakMap<SlideData, number>;
}

let stash: Stash | null = null;

const TOKEN_ATTRIBUTE = "data-diceui-pptx";

function escapeHtml(text: string): string {
  return text.replace(/[&<>"]/g, (char) => `&#${char.charCodeAt(0)};`);
}

// The token also rides in the HTML, since some clipboards (headless Firefox) keep only text and HTML.
export function writeClipboardToken(
  data: DataTransfer,
  token: string,
  text: string,
): void {
  data.setData(CLIPBOARD_TYPE, token);
  const paragraphs = text
    ? text.split("\n").map((line) => `<p>${escapeHtml(line)}</p>`)
    : [];
  data.setData(
    "text/html",
    `<span ${TOKEN_ATTRIBUTE}="${token}"></span>${paragraphs.join("")}`,
  );
  if (text) data.setData("text/plain", text);
}

export function readClipboardToken(data: DataTransfer): string | null {
  const token = data.getData(CLIPBOARD_TYPE);
  if (token) return token;
  return (
    new RegExp(`${TOKEN_ATTRIBUTE}="([\\w-]+)"`).exec(
      data.getData("text/html"),
    )?.[1] ?? null
  );
}

export function stashNodes(
  slide: SlideData,
  clipboard: Promise<NodeClipboard>,
): string {
  const token = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
  stash = {
    token,
    clipboard,
    slide,
    pastesBySlide: new WeakMap(),
  };
  return token;
}

export function takeStash(
  token: string,
  slide: SlideData,
): { clipboard: Promise<NodeClipboard>; offset: number } | null {
  if (!stash || stash.token !== token) return null;
  const steps =
    stash.pastesBySlide.get(slide) ?? (stash.slide === slide ? 1 : 0);
  stash.pastesBySlide.set(slide, steps + 1);
  return { clipboard: stash.clipboard, offset: steps * PASTE_OFFSET };
}
