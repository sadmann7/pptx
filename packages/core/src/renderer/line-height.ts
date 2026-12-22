import { PPTX_ATTRS } from "./dom-attributes";

// About what common Latin fonts take, for environments without layout.
const DEFAULT_LINE_HEIGHT = 1.2;

const lineHeights = new Map<string, number>();
let hasFontListener = false;

const LINE_SPACING_ATTR = "data-pptx-line-spacing";
const spacedContainers = new Set<WeakRef<HTMLElement>>();

function applyLineSpacing(element: HTMLElement, spacing: number): void {
  const run = element.querySelector<HTMLElement>(`[${PPTX_ATTRS.run}]`);
  const fontFamily = run?.style.fontFamily || element.style.fontFamily;
  // Unitless, since a percentage resolves once and larger runs inside would overlap.
  element.style.lineHeight = (spacing * getFontLineHeight(fontFamily)).toFixed(
    3,
  );
}

export function setLineSpacing(element: HTMLElement, spacing: number): void {
  element.setAttribute(LINE_SPACING_ATTR, String(spacing));
  applyLineSpacing(element, spacing);
}

// Keeps the lines in a rendered slide up to date as fonts load, on the page or off it.
export function trackLineSpacing(container: HTMLElement): void {
  for (const ref of spacedContainers) {
    if (!ref.deref()) spacedContainers.delete(ref);
  }
  if (container.querySelector(`[${LINE_SPACING_ATTR}]`))
    spacedContainers.add(new WeakRef(container));
}

// Adding or deleting a loaded face fires no `loadingdone`, so the font loader calls this.
export function refreshLineHeights(): void {
  lineHeights.clear();
  for (const ref of spacedContainers) {
    for (const element of ref
      .deref()
      ?.querySelectorAll<HTMLElement>(`[${LINE_SPACING_ATTR}]`) ?? [])
      applyLineSpacing(
        element,
        Number(element.getAttribute(LINE_SPACING_ATTR)),
      );
  }
}

// The height of a single-spaced line, as a multiple of the font size.
export function getFontLineHeight(fontFamily: string): number {
  const known = lineHeights.get(fontFamily);
  if (known !== undefined) return known;
  if (typeof document === "undefined" || !document.body)
    return DEFAULT_LINE_HEIGHT;

  if (!hasFontListener) {
    hasFontListener = true;
    // Until a font loads, its fallback is what gets measured.
    document.fonts?.addEventListener?.("loadingdone", refreshLineHeights);
  }

  const probe = document.createElement("div");
  probe.style.cssText =
    "all: initial; position: fixed; visibility: hidden; font-size: 100px; line-height: normal;";
  probe.style.fontFamily = fontFamily;
  probe.textContent = "x";
  document.body.append(probe);
  const lineHeight = probe.offsetHeight / 100 || DEFAULT_LINE_HEIGHT;
  probe.remove();
  lineHeights.set(fontFamily, lineHeight);
  return lineHeight;
}
