import type { ShapeNodeData, TextBody } from "../model/nodes/shape";
import type { PresentationData } from "../model/presentation";
import type { SlideData } from "../model/slide";
import { SafeXmlNode } from "../ooxml/xml";
import type { TextMeasurement } from "../renderer/measure-text";
import { measureShapeText } from "../renderer/measure-text";
import { getEffectiveBodyPrChild } from "../renderer/text-body-props";
import {
  A_NS,
  childNamed,
  firstChildIn,
  insertChild,
  removeChild,
  setOrRemoveAttr,
} from "./xml-mutation";

export type TextVerticalAlign = "top" | "middle" | "bottom";

/**
 * How a shape and its text adapt to each other: `"shrink"` scales the text down to fit,
 * `"resize"` fits the shape to the text, and `"none"` lets the text overflow.
 */
export type TextAutofit = "none" | "shrink" | "resize";

/**
 * How text sits in its shape. Omitted fields are left as they are; `null`
 * removes the shape's own value so it inherits from the layout or master.
 */
export interface TextBoxStyle {
  verticalAlign?: TextVerticalAlign | null;
  autofit?: TextAutofit | null;
}

/** How text sits in its shape, with inherited values filled in. */
export interface ResolvedTextBoxStyle {
  verticalAlign: TextVerticalAlign;
  autofit: TextAutofit;
}

export const VERTICAL_ALIGN_TO_OOXML: Record<TextVerticalAlign, string> = {
  top: "t",
  middle: "ctr",
  bottom: "b",
};

const AUTOFIT_TO_OOXML: Record<TextAutofit, string> = {
  none: "noAutofit",
  shrink: "normAutofit",
  resize: "spAutoFit",
};
const AUTOFIT_NAMES = new Set(Object.values(AUTOFIT_TO_OOXML));
const AFTER_AUTOFIT_NAMES = new Set(["scene3d", "sp3d", "flatTx", "extLst"]);

// The font scale and line spacing reduction pairs PowerPoint steps through, in percent.
const SHRINK_STEPS = [
  [100, 0],
  [100, 10],
  [92.5, 10],
  [92.5, 20],
  [85, 20],
  [77.5, 20],
  [70, 20],
  [62.5, 20],
  [55, 20],
  [47.5, 20],
  [40, 20],
  [32.5, 20],
  [25, 20],
];

function getBodyAttribute(
  { bodyProperties, layoutBodyProperties }: TextBody,
  name: string,
): string | undefined {
  return bodyProperties?.attr(name) ?? layoutBodyProperties?.attr(name);
}

export function resolveTextBoxStyle(textBody: TextBody): ResolvedTextBoxStyle {
  const anchor = getBodyAttribute(textBody, "anchor");
  const autofit = (["shrink", "resize"] as const).find((kind) =>
    getEffectiveBodyPrChild(textBody, AUTOFIT_TO_OOXML[kind]),
  );
  return {
    verticalAlign:
      anchor === "ctr" ? "middle" : anchor === "b" ? "bottom" : "top",
    autofit: autofit ?? "none",
  };
}

function setAutofit(
  bodyPr: Element,
  autofit: TextAutofit | null,
  [fontScale, spacingReduction] = SHRINK_STEPS[0],
): void {
  for (const child of Array.from(bodyPr.children)) {
    if (AUTOFIT_NAMES.has(child.localName)) child.remove();
  }
  if (autofit === null) return;
  const element = bodyPr.ownerDocument.createElementNS(
    A_NS,
    `a:${AUTOFIT_TO_OOXML[autofit]}`,
  );
  if (fontScale !== 100)
    element.setAttribute("fontScale", String(fontScale * 1000));
  if (spacingReduction !== 0)
    element.setAttribute("lnSpcReduction", String(spacingReduction * 1000));
  bodyPr.insertBefore(element, firstChildIn(bodyPr, AFTER_AUTOFIT_NAMES));
}

export function applyTextBoxStyle(bodyPr: Element, style: TextBoxStyle): void {
  if (style.verticalAlign !== undefined) {
    setOrRemoveAttr(
      bodyPr,
      "anchor",
      style.verticalAlign === null
        ? undefined
        : VERTICAL_ALIGN_TO_OOXML[style.verticalAlign],
    );
  }
  if (
    style.autofit !== undefined &&
    // Setting the mode it already has keeps the saved scale.
    !(style.autofit && childNamed(bodyPr, AUTOFIT_TO_OOXML[style.autofit]))
  )
    setAutofit(bodyPr, style.autofit);
}

// Swaps in a changed clone of `a:bodyPr` and returns how to swap it back.
export function rewriteBodyProperties(
  textBody: TextBody,
  txBody: Element,
  mutate: (bodyPr: Element) => void,
): () => void {
  const original = childNamed(txBody, "bodyPr");
  const clone = original
    ? (original.cloneNode(true) as Element)
    : txBody.ownerDocument.createElementNS(A_NS, "a:bodyPr");
  mutate(clone);
  insertChild(txBody, clone, original ?? txBody.firstElementChild);
  if (original) removeChild(original);
  const previous = textBody.bodyProperties;
  textBody.bodyProperties = new SafeXmlNode(clone);
  return () => {
    if (original) insertChild(txBody, original, clone);
    removeChild(clone);
    textBody.bodyProperties = previous;
  };
}

export interface TextFit extends TextMeasurement {
  autofit: "shrink" | "resize";
  isWrapped: boolean;
}

export function measureTextFit(
  pres: PresentationData,
  slide: SlideData,
  shape: ShapeNodeData,
): TextFit | null {
  const { textBody } = shape;
  if (!textBody) return null;
  const { autofit } = resolveTextBoxStyle(textBody);
  if (autofit === "none") return null;
  const isWrapped = getBodyAttribute(textBody, "wrap") !== "none";
  const measurement = measureShapeText(pres, slide, shape, textBody, isWrapped);
  return measurement && { ...measurement, autofit, isWrapped };
}

const FIT_TOLERANCE = 0.5;

function isClose(a: number, b: number): boolean {
  return Math.abs(a - b) <= FIT_TOLERANCE;
}

// Fonts here differ from the ones the deck was fitted with, so a saved fit only
// changes along with what it was made for.
export function getIsFitStale(before: TextFit | null, after: TextFit): boolean {
  if (!before || before.autofit !== after.autofit) return true;
  if (!isClose(before.content.h, after.content.h)) return true;
  return after.autofit === "shrink"
    ? !isClose(before.box.h, after.box.h)
    : !after.isWrapped && !isClose(before.content.w, after.content.w);
}

export function getResizedTransform(
  shape: ShapeNodeData,
  { content, box, alignment, isWrapped }: TextFit,
): Pick<ShapeNodeData, "position" | "size"> | null {
  const { position, size, rotation, flipV, textBody } = shape;
  const w = isWrapped ? size.w : (content.w * size.w) / box.w;
  const h = (content.h * size.h) / box.h;
  if (isClose(w, size.w) && isClose(h, size.h)) return null;

  // The edge the text is anchored to stays where it is on the slide.
  const { verticalAlign } = resolveTextBoxStyle(textBody!);
  const anchor = { top: 0, middle: 0.5, bottom: 1 }[verticalAlign];
  const side = flipV ? -1 : 1;
  const shiftX = side * (w - size.w) * (0.5 - alignment);
  const shiftY = side * (h - size.h) * (0.5 - anchor);
  const angle = (rotation * Math.PI) / 180;
  const centerX =
    position.x +
    size.w / 2 +
    shiftX * Math.cos(angle) -
    shiftY * Math.sin(angle);
  const centerY =
    position.y +
    size.h / 2 +
    shiftX * Math.sin(angle) +
    shiftY * Math.cos(angle);
  return {
    position: { x: centerX - w / 2, y: centerY - h / 2 },
    size: { w, h },
  };
}

// Returns null when the text already has the scale that fits it.
export function getShrunkBodyProperties(
  pres: PresentationData,
  slide: SlideData,
  shape: ShapeNodeData,
  { box, isWrapped }: TextFit,
): ((bodyPr: Element) => void) | null {
  const textBody = shape.textBody!;
  const source = textBody.bodyProperties?.element;
  const fitted = SHRINK_STEPS.find((step) => {
    const bodyPr = (source?.cloneNode(true) ??
      shape.source.element!.ownerDocument.createElementNS(
        A_NS,
        "a:bodyPr",
      )) as Element;
    setAutofit(bodyPr, "shrink", step);
    const measured = measureShapeText(
      pres,
      slide,
      shape,
      { ...textBody, bodyProperties: new SafeXmlNode(bodyPr) },
      isWrapped,
    );
    return !measured || measured.content.h <= box.h + FIT_TOLERANCE;
  });
  const [fontScale, spacingReduction] = fitted ?? SHRINK_STEPS.at(-1)!;
  const current = getEffectiveBodyPrChild(textBody, "normAutofit");
  if (
    (current?.numAttr("fontScale") ?? 100000) === fontScale * 1000 &&
    (current?.numAttr("lnSpcReduction") ?? 0) === spacingReduction * 1000
  )
    return null;
  return (bodyPr) =>
    setAutofit(bodyPr, "shrink", [fontScale, spacingReduction]);
}
