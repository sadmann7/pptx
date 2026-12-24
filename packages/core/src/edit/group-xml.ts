import type { NodeFrame } from "../model/group-children";
import {
  getIsUpright,
  rotationSwapsAxes,
  toParentSpace,
} from "../model/group-children";
import { parseBaseProps } from "../model/nodes/base";
import { parseGroupNode } from "../model/nodes/group";
import { degToAngle, emuToPx, pxToEmu } from "../ooxml/unit";
import { SafeXmlNode } from "../ooxml/xml";
import {
  A_NS,
  childNamed,
  insertChild,
  P_NS,
  removeChild,
  setOrRemoveAttr,
} from "./xml-mutation";

export const SHAPE_NAMES: ReadonlySet<string> = new Set([
  "sp",
  "pic",
  "grpSp",
  "graphicFrame",
  "cxnSp",
]);

const FILL_NAMES: ReadonlySet<string> = new Set([
  "solidFill",
  "gradFill",
  "blipFill",
  "pattFill",
  "noFill",
  "grpFill",
]);

// Under this, a difference is rounding.
const EMU_TOLERANCE = 1;

export function shapesIn(parent: Element): Element[] {
  return Array.from(parent.children).filter((child) =>
    SHAPE_NAMES.has(child.localName),
  );
}

const GROUP_PARTS: ReadonlySet<string> = new Set([
  "nvGrpSpPr",
  "grpSpPr",
  "extLst",
]);

// Everything a group holds, with content that isn't rendered, such as ink and equations.
export function contentsOf(group: Element): Element[] {
  return Array.from(group.children).filter(
    (child) => !GROUP_PARTS.has(child.localName),
  );
}

// The elements that carry the position of a group's content. Newer kinds of content come
// as a choice and a fallback, placed on their own.
export function framesIn(content: Element): Element[] {
  if (content.localName === "AlternateContent")
    return Array.from(content.children).flatMap((branch) =>
      Array.from(branch.children).flatMap(framesIn),
    );
  return xfrmOf(content) ? [content] : [];
}

export function undoAll(undos: (() => void)[]): () => void {
  return () => {
    for (const undo of [...undos].reverse()) undo();
  };
}

export function propertiesOf(shape: Element): Element | null {
  return shape.localName === "graphicFrame" || shape.localName === "contentPart"
    ? shape
    : childNamed(shape, shape.localName === "grpSp" ? "grpSpPr" : "spPr");
}

function xfrmOf(shape: Element): Element | null {
  const properties = propertiesOf(shape);
  return properties && childNamed(properties, "xfrm");
}

function setAttrs(
  element: Element,
  attrs: Record<string, string | undefined>,
): () => void {
  const previous = Object.keys(attrs).map(
    (name) => [name, element.getAttribute(name) ?? undefined] as const,
  );
  for (const [name, value] of Object.entries(attrs))
    setOrRemoveAttr(element, name, value);
  return () => {
    for (const [name, value] of previous) setOrRemoveAttr(element, name, value);
  };
}

// Writes only what moved, so a shape that stays put keeps its exact numbers.
function setPair(
  element: Element,
  names: [string, string],
  values: [number, number],
): () => void {
  const isSame = names.every(
    (name, index) =>
      element.hasAttribute(name) &&
      Math.abs(Number(element.getAttribute(name)) - values[index]) <=
        EMU_TOLERANCE,
  );
  if (isSame) return () => {};
  return setAttrs(element, {
    [names[0]]: String(values[0]),
    [names[1]]: String(values[1]),
  });
}

function setChildPair(
  xfrm: Element,
  child: string,
  names: [string, string],
  values: [number, number],
): () => void {
  const existing = childNamed(xfrm, child);
  if (existing) return setPair(existing, names, values);
  const element = xfrm.ownerDocument.createElementNS(A_NS, `a:${child}`);
  setPair(element, names, values);
  insertChild(xfrm, element, null);
  return () => removeChild(element);
}

export function writeFrame(shape: Element, frame: NodeFrame): () => void {
  const properties = propertiesOf(shape);
  if (!properties)
    throw new Error(`applyEdit: <${shape.localName}> has no shape properties.`);
  let xfrm = xfrmOf(shape);
  const isCreated = xfrm === null;
  if (!xfrm) {
    const doc = shape.ownerDocument;
    const isFrame = shape.localName === "graphicFrame";
    xfrm = isFrame
      ? doc.createElementNS(P_NS, "p:xfrm")
      : doc.createElementNS(A_NS, "a:xfrm");
    insertChild(
      properties,
      xfrm,
      isFrame ? childNamed(shape, "graphic") : properties.firstElementChild,
    );
  }
  const element = xfrm;
  const undos = [
    setChildPair(
      element,
      "off",
      ["x", "y"],
      [pxToEmu(frame.position.x), pxToEmu(frame.position.y)],
    ),
    setChildPair(
      element,
      "ext",
      ["cx", "cy"],
      [pxToEmu(frame.size.w), pxToEmu(frame.size.h)],
    ),
  ];
  const { rotation, flipH, flipV } = parseBaseProps(new SafeXmlNode(shape));
  if (Math.abs(rotation - frame.rotation) > 1e-4)
    undos.push(
      setAttrs(element, {
        rot: frame.rotation ? String(degToAngle(frame.rotation)) : undefined,
      }),
    );
  if (flipH !== frame.flipH)
    undos.push(setAttrs(element, { flipH: frame.flipH ? "1" : undefined }));
  if (flipV !== frame.flipV)
    undos.push(setAttrs(element, { flipV: frame.flipV ? "1" : undefined }));
  return () => {
    undoAll(undos)();
    if (isCreated) removeChild(element);
  };
}

interface EmuRect {
  x: number;
  y: number;
  cx: number;
  cy: number;
}

export function getUnionBounds(frames: NodeFrame[]): EmuRect {
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const { position, size, rotation } of frames) {
    const radians = (rotation * Math.PI) / 180;
    const isSwapped = rotationSwapsAxes(rotation);
    const cos = isSwapped ? 0 : Math.abs(Math.cos(radians));
    const sin = isSwapped ? 1 : Math.abs(Math.sin(radians));
    const w = size.w * cos + size.h * sin;
    const h = size.w * sin + size.h * cos;
    const x = position.x + (size.w - w) / 2;
    const y = position.y + (size.h - h) / 2;
    left = Math.min(left, x);
    top = Math.min(top, y);
    right = Math.max(right, x + w);
    bottom = Math.max(bottom, y + h);
  }
  const x = pxToEmu(left);
  const y = pxToEmu(top);
  return { x, y, cx: pxToEmu(right) - x, cy: pxToEmu(bottom) - y };
}

// Moving the center of a turned group moves its shapes when a group around it stretches
// one axis more than the other, so its box stays as it is.
function getCanFit(group: Element): boolean {
  if (getIsUpright(parseBaseProps(new SafeXmlNode(group)).rotation))
    return true;
  for (
    let outer = group.parentElement;
    outer?.localName === "grpSp";
    outer = outer.parentElement
  ) {
    const { size, childExtent } = parseGroupNode(new SafeXmlNode(outer));
    const skew = size.w * childExtent.h - size.h * childExtent.w;
    if (Math.abs(skew) > 1e-3 * Math.max(1, size.w * childExtent.h))
      return false;
  }
  return true;
}

// PowerPoint keeps a group's box tight around its shapes. The shapes stay where they are.
export function fitGroup(group: Element): () => void {
  const xfrm = xfrmOf(group);
  const shapes = shapesIn(group);
  if (
    !xfrm ||
    shapes.length === 0 ||
    shapes.some((shape) => !xfrmOf(shape)) ||
    !getCanFit(group)
  )
    return () => {};

  const bounds = getUnionBounds(
    shapes.map((shape) => parseBaseProps(new SafeXmlNode(shape))),
  );
  const frame = toParentSpace(parseGroupNode(new SafeXmlNode(group)), {
    position: { x: emuToPx(bounds.x), y: emuToPx(bounds.y) },
    size: { w: emuToPx(bounds.cx), h: emuToPx(bounds.cy) },
    rotation: 0,
    flipH: false,
    flipV: false,
  });
  return undoAll([
    setChildPair(
      xfrm,
      "off",
      ["x", "y"],
      [pxToEmu(frame.position.x), pxToEmu(frame.position.y)],
    ),
    setChildPair(
      xfrm,
      "ext",
      ["cx", "cy"],
      [pxToEmu(frame.size.w), pxToEmu(frame.size.h)],
    ),
    setChildPair(xfrm, "chOff", ["x", "y"], [bounds.x, bounds.y]),
    setChildPair(xfrm, "chExt", ["cx", "cy"], [bounds.cx, bounds.cy]),
  ]);
}

export function createGroup(
  parent: Element,
  id: number,
  bounds: EmuRect,
  shapes: Element[],
): Element {
  const doc = parent.ownerDocument;
  const create = (
    name: string,
    attrs: Record<string, string | number> = {},
    ...children: Element[]
  ): Element => {
    const element = doc.createElementNS(
      name.startsWith("p:") ? P_NS : A_NS,
      name,
    );
    for (const [key, value] of Object.entries(attrs))
      element.setAttribute(key, String(value));
    element.append(...children);
    return element;
  };
  const { x, y, cx, cy } = bounds;
  return create(
    "p:grpSp",
    {},
    create(
      "p:nvGrpSpPr",
      {},
      create("p:cNvPr", { id, name: `Group ${id}` }),
      create("p:cNvGrpSpPr"),
      create("p:nvPr"),
    ),
    create(
      "p:grpSpPr",
      {},
      create(
        "a:xfrm",
        {},
        create("a:off", { x, y }),
        create("a:ext", { cx, cy }),
        create("a:chOff", { x, y }),
        create("a:chExt", { cx, cy }),
      ),
      // Passes on the fill the shapes share with the group around this one.
      ...(shapes.some(getUsesGroupFill) ? [create("a:grpFill")] : []),
    ),
  );
}

// The fill `a:grpFill` stands for inside a group, from the nearest group that sets one.
export function getGroupFill(group: Element): Element | null {
  for (
    let current: Element | null = group;
    current?.localName === "grpSp";
    current = current.parentElement
  ) {
    const properties = childNamed(current, "grpSpPr");
    const fill =
      properties &&
      Array.from(properties.children).find((child) =>
        FILL_NAMES.has(child.localName),
      );
    if (fill && fill.localName !== "grpFill") return fill;
  }
  return null;
}

function getUsesGroupFill(shape: Element): boolean {
  const properties = propertiesOf(shape);
  if (!properties || shape.localName === "graphicFrame") return false;
  if (childNamed(properties, "grpFill")) return true;
  return (
    shape.localName === "grpSp" &&
    !Array.from(properties.children).some((child) =>
      FILL_NAMES.has(child.localName),
    ) &&
    shapesIn(shape).some(getUsesGroupFill)
  );
}

// A shape that leaves its group takes along the fill it shared with it.
export function bakeGroupFill(
  shape: Element,
  fill: Element | null,
): () => void {
  const properties = propertiesOf(shape);
  if (!fill || !properties || !getUsesGroupFill(shape)) return () => {};
  const placeholder = childNamed(properties, "grpFill");
  const copy = fill.cloneNode(true) as Element;
  insertChild(
    properties,
    copy,
    placeholder ?? childNamed(properties, "xfrm")?.nextElementSibling ?? null,
  );
  placeholder?.remove();
  return () => {
    if (placeholder) insertChild(properties, placeholder, copy);
    removeChild(copy);
  };
}

export function getIsLocked(
  shape: Element,
  lock: "noGrp" | "noUngrp",
): boolean {
  const nonVisual = Array.from(shape.children).find((child) =>
    child.localName.startsWith("nv"),
  );
  if (!nonVisual) return false;
  for (const wrapper of nonVisual.children) {
    for (const locks of wrapper.children) {
      if (!locks.localName.endsWith("Locks")) continue;
      const value = locks.getAttribute(lock);
      if (value === "1" || value === "true") return true;
    }
  }
  return false;
}
