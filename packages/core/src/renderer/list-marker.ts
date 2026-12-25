import { PPTX_DATASET } from "./dom-attributes";

const AUTO_NUMBER = /^(arabic|alphaLc|alphaUc|romanLc|romanUc)(\w*)$/;
const MAX_START_AT = 32767;

function formatAutoNumber(type: string, value: number): string {
  const [, scheme = "arabic", punctuation = "Period"] =
    AUTO_NUMBER.exec(type) ?? [];
  const letter = String.fromCharCode(65 + ((value - 1) % 26)).repeat(
    Math.max(1, Math.ceil(Math.min(value, MAX_START_AT) / 26)),
  );
  const number = {
    arabic: String(value),
    alphaLc: letter.toLowerCase(),
    alphaUc: letter,
    romanLc: toRoman(value).toLowerCase(),
    romanUc: toRoman(value),
  }[scheme];
  if (punctuation === "ParenR") return `${number})`;
  if (punctuation === "ParenBoth") return `(${number})`;
  if (punctuation === "Plain") return `${number}`;
  return `${number}.`;
}

const ROMAN: [value: number, symbol: string][] = [
  [1000, "M"],
  [900, "CM"],
  [500, "D"],
  [400, "CD"],
  [100, "C"],
  [90, "XC"],
  [50, "L"],
  [40, "XL"],
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
];

function toRoman(value: number): string {
  let result = "";
  let remaining = value;
  for (const [amount, symbol] of ROMAN) {
    while (remaining >= amount) {
      result += symbol;
      remaining -= amount;
    }
  }
  return result;
}

function getIsEmpty(paragraph: Element, marker: Element | undefined): boolean {
  for (const child of paragraph.childNodes) {
    if (child === marker) continue;
    // Zero-width spaces hold a caret or a line open.
    if (child.textContent?.replace(/\u200B/g, "")) return false;
  }
  return true;
}

interface ListCounter {
  type: string;
  startAt: number;
  value: number;
}

/**
 * Writes the bullet or number of every paragraph in a rendered text container. Empty
 * paragraphs show none, except `activeParagraph`, whose marker is dimmed.
 */
export function updateListMarkers(
  container: Element,
  activeParagraph?: Element | null,
): void {
  // One counter per level. Text at a level restarts the numbering of deeper ones.
  const counters: (ListCounter | undefined)[] = [];

  for (const paragraph of container.children) {
    const level = Number(
      (paragraph as HTMLElement).dataset[PPTX_DATASET.level] ?? 0,
    );
    const marker = Array.from(paragraph.children).find(
      (child): child is HTMLElement =>
        (child as HTMLElement).dataset[PPTX_DATASET.bullet] !== undefined,
    );
    const isEmpty = getIsEmpty(paragraph, marker);
    if (!isEmpty) counters.length = Math.min(counters.length, level + 1);
    if (!marker) {
      counters[level] = undefined;
      continue;
    }

    let text = marker.dataset[PPTX_DATASET.bullet] ?? "";
    const type = marker.dataset[PPTX_DATASET.autoNumber];
    if (type) {
      const startAt = Number(marker.dataset[PPTX_DATASET.startAt] ?? 1);
      const previous = counters[level];
      const isContinued =
        previous?.type === type &&
        (startAt === 1 || startAt === previous.startAt);
      const value = isContinued ? previous.value + 1 : startAt;
      text = formatAutoNumber(type, value);
      if (!isEmpty) {
        counters[level] = {
          type,
          startAt: isContinued ? previous.startAt : startAt,
          value,
        };
      }
    } else if (!isEmpty) {
      counters[level] = undefined;
    }

    const isShown = !isEmpty || paragraph === activeParagraph;
    const content = isShown ? `${text} ` : "";
    if (marker.textContent !== content) marker.textContent = content;
    marker.style.opacity = isEmpty && isShown ? "0.4" : "";
  }
}
