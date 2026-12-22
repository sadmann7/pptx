import { childNamed, insertChild, removeChild } from "./xml-mutation";

const TIME_NODE_NAMES: ReadonlySet<string> = new Set([
  "par",
  "seq",
  "excl",
  "anim",
  "animClr",
  "animEffect",
  "animMotion",
  "animRot",
  "animScale",
  "audio",
  "cmd",
  "set",
  "video",
]);

const TARGET_NAMES: ReadonlySet<string> = new Set(["spTgt", "subSp", "inkTgt"]);

function descendantsIn(root: Element, names: ReadonlySet<string>): Element[] {
  return Array.from(root.children).flatMap((child) => [
    ...(names.has(child.localName) ? [child] : []),
    ...descendantsIn(child, names),
  ]);
}

function timeNodeAround(element: Element): Element | null {
  let current = element.parentElement;
  while (current && !TIME_NODE_NAMES.has(current.localName))
    current = current.parentElement;
  return current;
}

// PowerPoint rejects an empty list, so whatever only held this node goes with it.
function removeTimeNode(node: Element): void {
  const list = node.parentElement!;
  removeChild(node);
  if (list.children.length > 0) return;
  const owner = list.localName === "childTnLst" ? timeNodeAround(list) : null;
  if (owner) removeTimeNode(owner);
  else removeChild(list);
}

function firstEffectIn(step: Element): Element | undefined {
  return descendantsIn(step, new Set(["cTn"])).find((node) =>
    node.getAttribute("nodeType")?.endsWith("Effect"),
  );
}

function getHasTarget(
  element: Element,
  shapeIds: ReadonlySet<string>,
): boolean {
  return shapeIds.has(element.getAttribute("spid") ?? "");
}

function pruneTiming(timing: Element, shapeIds: ReadonlySet<string>): void {
  const clickSteps = descendantsIn(timing, new Set(["par"])).filter(
    (step) =>
      timeNodeAround(step)?.localName === "seq" &&
      firstEffectIn(step)?.getAttribute("nodeType") === "clickEffect",
  );
  for (const target of descendantsIn(timing, TARGET_NAMES)) {
    if (!getHasTarget(target, shapeIds) || !timing.contains(target)) continue;
    // A trigger's condition belongs to the sequence it starts.
    const node = timeNodeAround(target);
    if (node) removeTimeNode(node);
  }
  // What played along with a removed effect still waits for its click.
  for (const step of clickSteps) {
    if (timing.contains(step))
      firstEffectIn(step)?.setAttribute("nodeType", "clickEffect");
  }

  const builds = childNamed(timing, "bldLst");
  if (!builds) return;
  for (const build of Array.from(builds.children)) {
    if (getHasTarget(build, shapeIds)) removeChild(build);
  }
  if (builds.children.length === 0) removeChild(builds);
}

// PowerPoint offers to repair a deck whose animations name a shape the slide doesn't have.
export function removeAnimations(
  slide: Element,
  shapeIds: ReadonlySet<string>,
): () => void {
  const undos: (() => void)[] = [];
  // Newer effects come as a choice and a fallback, each with its own timing.
  for (const timing of descendantsIn(slide, new Set(["timing"]))) {
    const isTargeted = descendantsIn(
      timing,
      new Set([...TARGET_NAMES, "bldP", "bldDgm", "bldOleChart", "bldGraphic"]),
    ).some((element) => getHasTarget(element, shapeIds));
    if (!isTargeted) continue;

    const parent = timing.parentElement!;
    const next = timing.nextElementSibling;
    const pruned = timing.cloneNode(true) as Element;
    pruneTiming(pruned, shapeIds);
    removeChild(timing);
    if (childNamed(pruned, "tnLst")) insertChild(parent, pruned, next);
    undos.push(() => {
      if (pruned.parentElement) removeChild(pruned);
      insertChild(parent, timing, next);
    });
  }
  return () => {
    for (const undo of undos.reverse()) undo();
  };
}

const MEDIA_NAMES: ReadonlySet<string> = new Set([
  "audioCd",
  "wavAudioFile",
  "audioFile",
  "videoFile",
  "quickTimeFile",
]);

export function getIsMedia(shape: Element): boolean {
  const nonVisual = childNamed(shape, "nvPicPr");
  const properties = nonVisual && childNamed(nonVisual, "nvPr");
  return Array.from(properties?.children ?? []).some((child) =>
    MEDIA_NAMES.has(child.localName),
  );
}
