import {
  findSlideNode,
  type NodeClipboard,
  type PresentationData,
} from "@diceui/pptx-core";

// Carries only a token: packaging images is async, and a copy event sets its data synchronously.
const CLIPBOARD_TYPE = "application/x-diceui-pptx";

// Each paste that would land on the original or on an earlier copy shifts by this, as in PowerPoint.
export const PASTE_OFFSET = 10;

interface Stash {
  token: string;
  clipboard: Promise<NodeClipboard>;
  presentation: PresentationData;
  slideId: string;
  pastesBySlide: WeakMap<PresentationData, Map<string, number>>;
  cut?: Cut;
}

export interface Cut {
  isPending: boolean;
  nodes: { id: string; position: { x: number; y: number } }[];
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
  presentation: PresentationData,
  slideId: string,
  clipboard: Promise<NodeClipboard>,
  cut?: Cut,
): string {
  const token = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`;
  stash = {
    token,
    clipboard,
    presentation,
    slideId,
    pastesBySlide: new WeakMap(),
    cut,
  };
  return token;
}

export function takeStash(
  token: string,
  presentation: PresentationData,
  slideId: string,
): { clipboard: Promise<NodeClipboard>; offset: number } | null {
  if (!stash || stash.token !== token) return null;
  let pastes = stash.pastesBySlide.get(presentation);
  if (!pastes) {
    pastes = new Map();
    stash.pastesBySlide.set(presentation, pastes);
  }
  const isSourceSlide =
    stash.presentation === presentation && stash.slideId === slideId;
  const { cut } = stash;
  // A new shape can take a cut shape's id, but only undo and redo put it back in place.
  const isCutAway =
    isSourceSlide &&
    cut !== undefined &&
    (cut.isPending ||
      !cut.nodes.some(({ id, position }) => {
        const match = findSlideNode(presentation, slideId, id);
        return (
          match?.node.position.x === position.x &&
          match.node.position.y === position.y
        );
      }));
  const steps = pastes.get(slideId) ?? (isSourceSlide && !isCutAway ? 1 : 0);
  pastes.set(slideId, steps + 1);
  return { clipboard: stash.clipboard, offset: steps * PASTE_OFFSET };
}
