import type { SafeXmlNode } from "../ooxml/xml";

const SHAPE_NAMES: ReadonlySet<string> = new Set([
  "sp",
  "pic",
  "grpSp",
  "graphicFrame",
  "cxnSp",
]);

function idElementOf(shape: Element): Element | undefined {
  const nonVisual = Array.from(shape.children).find((child) =>
    child.localName.startsWith("nv"),
  );
  return Array.from(nonVisual?.children ?? []).find(
    (child) => child.localName === "cNvPr",
  );
}

// Edits find shapes by id, and some exporters repeat one, often inside a group. The first
// shape keeps it. The tree's own id is left out, since shapes repeat it in many decks.
export function makeShapeIdsUnique(slide: SafeXmlNode): void {
  const spTree = slide.child("cSld").child("spTree").element;
  if (!spTree) return;
  const taken = new Set<string>();
  let nextId = 0;

  const createId = (): string => {
    if (nextId === 0) {
      const ids = Array.from(spTree.getElementsByTagNameNS("*", "cNvPr"));
      nextId =
        Math.max(
          0,
          ...ids.map((element) => Number(element.getAttribute("id")) || 0),
        ) + 1;
    }
    return String(nextId++);
  };

  const visit = (
    parent: Element,
    ids: Set<string>,
    renamed: Map<string, string>,
  ) => {
    for (const child of parent.children) {
      if (child.localName === "AlternateContent") {
        // The branches are versions of the same shapes, so they share ids.
        const before = new Set(ids);
        const shared = new Map<string, string>();
        for (const branch of child.children) {
          const own = new Set(before);
          visit(branch, own, shared);
          for (const id of own) ids.add(id);
        }
        continue;
      }
      if (!SHAPE_NAMES.has(child.localName)) continue;
      const element = idElementOf(child);
      const id = element?.getAttribute("id");
      if (element && id) {
        if (ids.has(id)) {
          const existing = renamed.get(id);
          const unique = existing && !ids.has(existing) ? existing : createId();
          renamed.set(id, unique);
          element.setAttribute("id", unique);
          ids.add(unique);
        } else {
          ids.add(id);
        }
      }
      if (child.localName === "grpSp") visit(child, ids, renamed);
    }
  };
  visit(spTree, taken, new Map());
}
