import type { ShapeNodeData, TextBody } from "../model/nodes/shape";
import type { PresentationData } from "../model/presentation";
import type { SlideData } from "../model/slide";
import { createRenderContext } from "./context";
import { PPTX_ATTRS } from "./dom-attributes";
import { renderShape } from "./shape";
import { mountForMeasurement, resetTypography } from "./slide";

export interface TextMeasurement {
  // The text with its insets, at the size it would take on its own.
  content: { w: number; h: number };
  // The shape's text area.
  box: { w: number; h: number };
  // Where the first line sits: 0 for left, 0.5 for center, 1 for right.
  alignment: number;
}

function getAlignment(paragraph: HTMLElement): number {
  const { textAlign, direction } = getComputedStyle(paragraph);
  if (textAlign === "center") return 0.5;
  if (textAlign === "right") return 1;
  if (textAlign === "left") return 0;
  return (textAlign === "end") !== (direction === "rtl") ? 1 : 0;
}

// Returns null where there is no layout, or no text area that could be fitted.
export function measureShapeText(
  presentation: PresentationData,
  slide: SlideData,
  shape: ShapeNodeData,
  textBody: TextBody,
  isWrapped: boolean,
): TextMeasurement | null {
  if (typeof document === "undefined" || !document.body) return null;
  const ctx = createRenderContext(presentation, slide);
  ctx.thumbnail = true;
  ctx.isMeasuring = true;
  const disposal = new AbortController();
  ctx.signal = disposal.signal;
  const root = document.createElement("div");
  resetTypography(root);
  const element = renderShape({ ...shape, textBody }, ctx);
  element.style.transform = "none";
  root.append(element);
  const unmount = mountForMeasurement(root);
  try {
    const paragraph = element.querySelector<HTMLElement>(
      `[${PPTX_ATTRS.paragraph}]`,
    );
    const container = paragraph?.parentElement;
    if (!container || container.style.writingMode) return null;
    container.style.transform = "none";
    const box = { w: container.clientWidth, h: container.clientHeight };
    if (box.w === 0 || box.h === 0) return null;
    container.style.height = "auto";
    if (!isWrapped) container.style.width = "max-content";
    const { width, height } = container.getBoundingClientRect();
    if (height === 0) return null;
    return {
      content: { w: width, h: height },
      box,
      alignment: getAlignment(paragraph),
    };
  } finally {
    unmount();
    disposal.abort();
    for (const url of ctx.mediaUrlCache.values()) URL.revokeObjectURL(url);
  }
}
