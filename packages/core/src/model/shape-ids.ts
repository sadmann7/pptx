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

// A repeated group's connectors join its own shapes, not the ones it repeats.
function repointConnectors(
  group: Element,
  renames: ReadonlyMap<string, string>,
): void {
  if (renames.size === 0) return;
  for (const name of ["stCxn", "endCxn"]) {
    for (const end of Array.from(group.getElementsByTagNameNS("*", name))) {
      const id = renames.get(end.getAttribute("id") ?? "");
      if (id) end.setAttribute("id", id);
    }
  }
}

// Edits find shapes by id, and some exporters repeat one, often inside a group. The first
// shape keeps it. The tree's own id is left out, since shapes repeat it in many decks.
export function makeShapeIdsUnique(slide: SafeXmlNode): void {
  const spTree = slide.child("cSld").child("spTree").element;
  if (!spTree) return;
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

  // `shared` carries new ids between versions of the same shapes. `renames` collects those
  // given out inside the closest group.
  const visit = (
    parent: Element,
    ids: Set<string>,
    renames: Map<string, string>,
    shared?: Map<string, string>,
  ) => {
    for (const child of parent.children) {
      if (child.localName === "AlternateContent") {
        const before = new Set(ids);
        const branchIds = new Map(shared);
        for (const branch of child.children) {
          const own = new Set(before);
          visit(branch, own, renames, branchIds);
          for (const id of own) ids.add(id);
        }
        continue;
      }
      if (!SHAPE_NAMES.has(child.localName)) continue;
      const element = idElementOf(child);
      const id = element?.getAttribute("id");
      if (element && id && ids.has(id)) {
        const known = shared?.get(id);
        const unique = known && !ids.has(known) ? known : createId();
        shared?.set(id, unique);
        renames.set(id, unique);
        element.setAttribute("id", unique);
        ids.add(unique);
      } else if (id) {
        ids.add(id);
      }
      if (child.localName === "grpSp") {
        const inner = new Map<string, string>();
        visit(child, ids, inner, shared);
        repointConnectors(child, inner);
      }
    }
  };
  visit(spTree, new Set(), new Map());
}
