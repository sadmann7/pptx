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

// A connector joins the shapes of the closest group that has them, not ones that repeat them.
function repointConnectors(
  group: Element,
  newIds: ReadonlyMap<string, string>,
  settled: Set<Element>,
): void {
  for (const name of ["stCxn", "endCxn"]) {
    for (const end of Array.from(group.getElementsByTagNameNS("*", name))) {
      const id = newIds.get(end.getAttribute("id") ?? "");
      if (!id || settled.has(end)) continue;
      end.setAttribute("id", id);
      settled.add(end);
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

  const settledEnds = new Set<Element>();

  // `shared` carries new ids between versions of the same shapes. Returns the id each shape
  // ends up with, by the one it had.
  const visit = (
    parent: Element,
    ids: Set<string>,
    shared?: Map<string, string>,
  ): Map<string, string> => {
    const newIds = new Map<string, string>();
    const addNewId = (id: string, newId: string) => {
      if (!newIds.has(id)) newIds.set(id, newId);
    };
    for (const child of parent.children) {
      if (child.localName === "AlternateContent") {
        const before = new Set(ids);
        const branchIds = new Map(shared);
        for (const branch of child.children) {
          const own = new Set(before);
          for (const [id, newId] of visit(branch, own, branchIds))
            addNewId(id, newId);
          for (const id of own) ids.add(id);
        }
        continue;
      }
      if (!SHAPE_NAMES.has(child.localName)) continue;
      const element = idElementOf(child);
      const id = element?.getAttribute("id");
      if (element && id) {
        let newId = id;
        if (ids.has(id)) {
          const known = shared?.get(id);
          newId = known && !ids.has(known) ? known : createId();
          shared?.set(id, newId);
          element.setAttribute("id", newId);
        }
        ids.add(newId);
        addNewId(id, newId);
      }
      if (child.localName === "grpSp") {
        const inner = visit(child, ids, shared);
        repointConnectors(child, inner, settledEnds);
        for (const [innerId, newId] of inner) addNewId(innerId, newId);
      }
    }
    return newIds;
  };
  visit(spTree, new Set());
}
