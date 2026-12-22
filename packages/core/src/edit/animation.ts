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

const TARGET_NAMES: ReadonlySet<string> = new Set([
  "spTgt",
  "subSp",
  "inkTgt",
  "bmkTgt",
]);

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

// The groups of effects a step plays one after another. Each waits for those before it.
function effectGroupsIn(step: Element) {
  return descendantsIn(step, new Set(["par"])).flatMap((group) => {
    const condition =
      timeNodeAround(group) === step
        ? descendantsIn(group, new Set(["cond"]))[0]
        : undefined;
    const delay = Number(condition?.getAttribute("delay"));
    return condition && Number.isFinite(delay)
      ? [{ group, condition, delay }]
      : [];
  });
}

function closeGaps(
  timing: Element,
  effectGroups: ReturnType<typeof effectGroupsIn>,
): void {
  let gap = 0;
  for (const [index, { group, condition, delay }] of effectGroups.entries()) {
    if (!timing.contains(group))
      gap += (effectGroups[index + 1]?.delay ?? delay) - delay;
    else if (gap > 0) condition.setAttribute("delay", String(delay - gap));
  }
}

function getHasEffect(timing: Element, build: Element): boolean {
  const spid = new Set([build.getAttribute("spid") ?? ""]);
  return descendantsIn(timing, new Set(["cTn"])).some(
    (node) =>
      node.getAttribute("grpId") === build.getAttribute("grpId") &&
      descendantsIn(node, TARGET_NAMES).some((target) =>
        getHasTarget(target, spid),
      ),
  );
}

function pruneTiming(timing: Element, shapeIds: ReadonlySet<string>): void {
  const steps = descendantsIn(timing, new Set(["par"])).flatMap((step) =>
    timeNodeAround(step)?.localName === "seq"
      ? [
          {
            step,
            isClick:
              firstEffectIn(step)?.getAttribute("nodeType") === "clickEffect",
            effectGroups: effectGroupsIn(step),
          },
        ]
      : [],
  );
  const list = childNamed(timing, "bldLst");
  const builds = Array.from(list?.children ?? []).filter((build) =>
    getHasEffect(timing, build),
  );

  for (const target of descendantsIn(timing, TARGET_NAMES)) {
    if (!getHasTarget(target, shapeIds) || !timing.contains(target)) continue;
    // A trigger's condition belongs to the sequence it starts.
    const node = timeNodeAround(target);
    if (node) removeTimeNode(node);
  }
  for (const { step, isClick, effectGroups } of steps) {
    if (!timing.contains(step)) continue;
    // What played after or along with a removed effect still waits for its click.
    if (isClick) firstEffectIn(step)?.setAttribute("nodeType", "clickEffect");
    closeGaps(timing, effectGroups);
  }

  if (!list) return;
  for (const build of Array.from(list.children)) {
    const hasLostEffect =
      builds.includes(build) && !getHasEffect(timing, build);
    if (hasLostEffect || getHasTarget(build, shapeIds)) removeChild(build);
  }
  if (list.children.length === 0) removeChild(list);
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
