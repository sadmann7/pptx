import { invalidateChildIndex } from "../ooxml/xml";

export const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
export const P_NS =
  "http://schemas.openxmlformats.org/presentationml/2006/main";
export const R_NS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const RELS_NS =
  "http://schemas.openxmlformats.org/package/2006/relationships";
export const CT_NS =
  "http://schemas.openxmlformats.org/package/2006/content-types";
export const XMLNS_NS = "http://www.w3.org/2000/xmlns/";

export function insertChild(
  parent: Element,
  element: Element,
  ref: Element | null,
): void {
  parent.insertBefore(element, ref);
  invalidateChildIndex(parent);
}

export function removeChild(element: Element): Element | null {
  const parent = element.parentElement;
  element.remove();
  if (parent) invalidateChildIndex(parent);
  return parent;
}

export function firstChildIn(
  parent: Element,
  localNames: ReadonlySet<string>,
): Element | null {
  for (const child of parent.children) {
    if (localNames.has(child.localName)) return child;
  }
  return null;
}

export function childNamed(parent: Element, localName: string): Element | null {
  for (const child of parent.children) {
    if (child.localName === localName) return child;
  }
  return null;
}

export function setOrRemoveAttr(
  element: Element,
  name: string,
  value: string | undefined,
): void {
  if (value === undefined) {
    element.removeAttribute(name);
  } else {
    element.setAttribute(name, value);
  }
}

export type ElementBuilder = (
  qualifiedName: string,
  attrs?: Record<string, string | number>,
  ...children: Node[]
) => Element;

export function elementBuilder(doc: Document): ElementBuilder {
  return (qualifiedName, attrs = {}, ...children) => {
    const element = doc.createElementNS(
      qualifiedName.startsWith("a:") ? A_NS : P_NS,
      qualifiedName,
    );
    for (const [name, value] of Object.entries(attrs))
      element.setAttribute(name, String(value));
    element.append(...children);
    return element;
  };
}
