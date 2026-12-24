import { SafeXmlNode } from "../ooxml/xml";
import type { NodePosition, NodeSize } from "./nodes/base";
import type { GroupNodeData } from "./nodes/group";
import { parseRenderableChild } from "./nodes/parser";
import type { ShapeNodeData } from "./nodes/shape";
import {
  getSlideTemplates,
  materializeSlide,
  resolveNodePlaceholderInheritance,
} from "./presentation";
import type { PresentationData } from "./presentation";
import type { SlideData, SlideNode } from "./slide";

export interface NodeFrame {
  position: NodePosition;
  size: NodeSize;
  rotation: number;
  flipH: boolean;
  flipV: boolean;
}

type GroupSpace = NodeFrame &
  Pick<GroupNodeData, "childOffset" | "childExtent">;

function normalizeRotation(degrees: number): number {
  const wrapped = ((degrees % 360) + 360) % 360;
  return wrapped > 360 - 1e-6 ? 0 : wrapped;
}

export function rotationSwapsAxes(rotation: number): boolean {
  const normalized = normalizeRotation(rotation) % 180;
  return Math.abs(normalized - 90) < 0.0001;
}

export function getIsUpright(rotation: number): boolean {
  const normalized = normalizeRotation(rotation) % 90;
  return Math.min(normalized, 90 - normalized) < 0.0001;
}

function getScale({ size, childExtent }: GroupSpace): NodePosition {
  return {
    x: childExtent.w > 0 ? size.w / childExtent.w : 1,
    y: childExtent.h > 0 ? size.h / childExtent.h : 1,
  };
}

function getCenter({ position, size }: NodeFrame): NodePosition {
  return { x: position.x + size.w / 2, y: position.y + size.h / 2 };
}

function placeAt(
  frame: NodeFrame,
  center: NodePosition,
  size: NodeSize,
): NodeFrame {
  return {
    ...frame,
    position: { x: center.x - size.w / 2, y: center.y - size.h / 2 },
    size,
  };
}

function flipWith(group: GroupSpace, frame: NodeFrame): NodeFrame {
  if (!group.flipH && !group.flipV) return frame;
  return {
    ...frame,
    // One mirror turns a rotation the other way; two cancel out.
    rotation:
      group.flipH === group.flipV
        ? frame.rotation
        : normalizeRotation(-frame.rotation),
    flipH: frame.flipH !== group.flipH,
    flipV: frame.flipV !== group.flipV,
  };
}

function rotateAround(
  point: NodePosition,
  center: NodePosition,
  degrees: number,
): NodePosition {
  if (degrees === 0) return point;
  const radians = (degrees * Math.PI) / 180;
  const cos = Math.cos(radians);
  const sin = Math.sin(radians);
  const x = point.x - center.x;
  const y = point.y - center.y;
  return {
    x: center.x + x * cos - y * sin,
    y: center.y + x * sin + y * cos,
  };
}

// From the group's child space to its box, before the group's own rotation.
export function placeInGroup(group: GroupSpace, child: NodeFrame): NodeFrame {
  const scale = getScale(group);
  const isSwapped = rotationSwapsAxes(child.rotation);
  const size = {
    w: child.size.w * (isSwapped ? scale.y : scale.x),
    h: child.size.h * (isSwapped ? scale.x : scale.y),
  };
  const center = getCenter(child);
  const x = (center.x - group.childOffset.x) * scale.x;
  const y = (center.y - group.childOffset.y) * scale.y;
  return placeAt(
    flipWith(group, child),
    {
      x: group.flipH ? group.size.w - x : x,
      y: group.flipV ? group.size.h - y : y,
    },
    size,
  );
}

// From a group's child space to the space the group itself is in.
export function toParentSpace(group: GroupSpace, child: NodeFrame): NodeFrame {
  const placed = placeInGroup(group, child);
  const center = getCenter(placed);
  return placeAt(
    {
      ...placed,
      rotation: normalizeRotation(placed.rotation + group.rotation),
    },
    rotateAround(
      { x: center.x + group.position.x, y: center.y + group.position.y },
      getCenter(group),
      group.rotation,
    ),
    placed.size,
  );
}

export function toChildSpace(group: GroupSpace, frame: NodeFrame): NodeFrame {
  const scale = getScale(group);
  const center = rotateAround(
    getCenter(frame),
    getCenter(group),
    -group.rotation,
  );
  const x = center.x - group.position.x;
  const y = center.y - group.position.y;
  const child = flipWith(group, {
    ...frame,
    rotation: normalizeRotation(frame.rotation - group.rotation),
  });
  const isSwapped = rotationSwapsAxes(child.rotation);
  // A group squeezed to nothing has no way back.
  const scaleX = scale.x || 1;
  const scaleY = scale.y || 1;
  return placeAt(
    child,
    {
      x: (group.flipH ? group.size.w - x : x) / scaleX + group.childOffset.x,
      y: (group.flipV ? group.size.h - y : y) / scaleY + group.childOffset.y,
    },
    {
      w: frame.size.w / (isSwapped ? scaleY : scaleX),
      h: frame.size.h / (isSwapped ? scaleX : scaleY),
    },
  );
}

// A SmartArt diagram also renders as a group, but its shapes live in another part.
export function getIsShapeGroup(
  node: Pick<SlideNode, "nodeType" | "source">,
): node is GroupNodeData {
  return node.nodeType === "group" && node.source.localName === "grpSp";
}

export function getIsDiagram(node: SlideNode): node is GroupNodeData {
  return node.nodeType === "group" && node.source.localName === "graphicFrame";
}

export function parseGroupChildAt(
  pres: PresentationData,
  slide: SlideData,
  group: GroupNodeData,
  source: SafeXmlNode,
): SlideNode | undefined {
  const child = parseRenderableChild(source, {
    rels: slide.rels,
    partPath: slide.id,
    diagramDrawings: pres.diagramDrawings,
  });
  if (!child) return undefined;
  const { layout, master } = getSlideTemplates(pres, slide);
  resolveNodePlaceholderInheritance(child, layout, master, {
    parentGroup: group,
  });
  return child;
}

export function placeNode(node: SlideNode, frame: NodeFrame): void {
  const { size: from, flipH, flipV } = node;
  Object.assign(node, frame);
  // Tables and charts don't mirror.
  if (node.nodeType === "table" || node.nodeType === "chart")
    Object.assign(node, { flipH, flipV });

  const shape = node as ShapeNodeData;
  if (node.nodeType !== "shape" || !shape.textBoxBounds) return;
  const scaleX = from.w > 0 ? node.size.w / from.w : 1;
  const scaleY = from.h > 0 ? node.size.h / from.h : 1;
  const { x, y, w, h, ...rest } = shape.textBoxBounds;
  shape.textBoxBounds = {
    ...rest,
    x: x * scaleX,
    y: y * scaleY,
    w: w * scaleX,
    h: h * scaleY,
  };
}

const childrenBySlide = new WeakMap<
  SlideData,
  WeakMap<GroupNodeData, SlideNode[]>
>();

export function forgetGroupChildren(slide: SlideData): void {
  childrenBySlide.delete(slide);
}

// `group` is in slide space, and so are the children this returns.
export function getShapeGroupChildren(
  pres: PresentationData,
  slide: SlideData,
  group: GroupNodeData,
): SlideNode[] {
  let groups = childrenBySlide.get(slide);
  if (!groups) {
    groups = new WeakMap();
    childrenBySlide.set(slide, groups);
  }
  let children = groups.get(group);
  if (!children) {
    children = group.children.flatMap((source) => {
      const child = parseGroupChildAt(pres, slide, group, source);
      if (!child) return [];
      placeNode(child, toParentSpace(group, child));
      return [child];
    });
    groups.set(group, children);
  }
  return children;
}

export interface SlideNodeMatch {
  /** The node, with its position, size, rotation and flips as they appear on the slide. */
  node: SlideNode;
  /** The groups around the node, outermost first; empty for a node that isn't grouped. */
  parents: GroupNodeData[];
}

export function findNodeOnSlide(
  pres: PresentationData,
  slide: SlideData,
  nodeId: string,
): SlideNodeMatch | null {
  materializeSlide(pres, slide);
  const node = slide.nodes.find((candidate) => candidate.id === nodeId);
  if (node) return { node, parents: [] };

  const visit = (
    nodes: SlideNode[],
    parents: GroupNodeData[],
  ): SlideNodeMatch | null => {
    for (const candidate of nodes) {
      if (parents.length > 0 && candidate.id === nodeId)
        return { node: candidate, parents };
      if (!getIsShapeGroup(candidate)) continue;
      const match = visit(getShapeGroupChildren(pres, slide, candidate), [
        ...parents,
        candidate,
      ]);
      if (match) return match;
    }
    return null;
  };
  return visit(slide.nodes, []);
}

/**
 * Finds a node on a slide by id, looking inside groups too.
 *
 * ```ts
 * const match = findSlideNode(presentation, slide.id, "7");
 * const isGrouped = match !== null && match.parents.length > 0;
 * ```
 */
export function findSlideNode(
  presentation: PresentationData,
  slideId: string,
  nodeId: string,
): SlideNodeMatch | null {
  const slide = presentation.slides.find(({ id }) => id === slideId);
  return slide ? findNodeOnSlide(presentation, slide, nodeId) : null;
}

/**
 * Returns the nodes directly inside a group, bottom to top, placed as they appear on the
 * slide. Empty for a node that isn't a group, or a SmartArt diagram.
 */
export function getGroupChildren(
  presentation: PresentationData,
  slideId: string,
  nodeId: string,
): SlideNode[] {
  const slide = presentation.slides.find(({ id }) => id === slideId);
  const node = slide && findNodeOnSlide(presentation, slide, nodeId)?.node;
  return slide && node && getIsShapeGroup(node)
    ? getShapeGroupChildren(presentation, slide, node)
    : [];
}
