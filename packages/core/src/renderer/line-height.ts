import type { AutofitJob } from "./autofit";
import { scheduleAutofitJob } from "./autofit";
import { PPTX_ATTRS } from "./dom-attributes";

// About what common Latin fonts take, for environments without layout.
const DEFAULT_LINE_HEIGHT = 1.2;

const lineHeights = new Map<string, number>();
const probes = new Map<string, HTMLElement>();
let probeObserver: ResizeObserver | undefined;

const LINE_SPACING_ATTR = "data-pptx-line-spacing";

const spacedSlides = new Set<WeakRef<HTMLElement>>();
const autofitJobsBySlide = new WeakMap<HTMLElement, AutofitJob[]>();

function applyLineSpacing(element: HTMLElement): void {
  const runs = [
    ...element.querySelectorAll<HTMLElement>(`[${PPTX_ATTRS.run}]`),
  ];
  const heights = (runs.length > 0 ? runs : [element]).map((text) =>
    getFontLineHeight(text.style.fontFamily || element.style.fontFamily),
  );
  const spacing = Number(element.getAttribute(LINE_SPACING_ATTR));
  // Unitless, since a percentage resolves once and larger runs inside would overlap.
  const toLineHeight = (height: number) => (spacing * height).toFixed(3);
  // The element's own height is the least a line takes, so taller fonts set theirs on a run.
  element.style.lineHeight = toLineHeight(Math.min(...heights));
  const marker = element.querySelector<HTMLElement>(`[${PPTX_ATTRS.bullet}]`);
  // A hanging marker sits beside the first line, not on it.
  if (marker) marker.style.lineHeight = toLineHeight(heights[0]);
}

export function setLineSpacing(element: HTMLElement, spacing: number): void {
  element.setAttribute(LINE_SPACING_ATTR, String(spacing));
  applyLineSpacing(element);
}

// Keeps a rendered slide's lines up to date as fonts load, on the page or off it.
export function trackLineSpacing(
  slide: HTMLElement,
  autofitJobs: AutofitJob[] = [],
): () => void {
  for (const ref of spacedSlides) {
    if (!ref.deref()) spacedSlides.delete(ref);
  }
  if (!slide.querySelector(`[${LINE_SPACING_ATTR}]`)) return () => {};
  const ref = new WeakRef(slide);
  spacedSlides.add(ref);
  autofitJobsBySlide.set(slide, autofitJobs);
  return () => {
    spacedSlides.delete(ref);
  };
}

// The font loader calls this too, so a deck's fonts count before the next frame.
export function refreshLineHeights(): void {
  lineHeights.clear();
  for (const ref of spacedSlides) {
    const slide = ref.deref();
    if (!slide) continue;
    let hasChanged = false;
    for (const element of slide.querySelectorAll<HTMLElement>(
      `[${LINE_SPACING_ATTR}]`,
    )) {
      const previous = element.style.lineHeight;
      applyLineSpacing(element);
      hasChanged ||= element.style.lineHeight !== previous;
    }
    if (hasChanged) autofitJobsBySlide.get(slide)?.forEach(scheduleAutofitJob);
  }
}

const readLineHeight = (probe: HTMLElement): number =>
  probe.offsetHeight / 100 || DEFAULT_LINE_HEIGHT;

// Until a font loads, its fallback is what gets measured, so probes stay on the page and
// change size once it does. Safari fires no `loadingdone`.
function createProbe(fontFamily: string): HTMLElement {
  const probe = document.createElement("div");
  probe.style.cssText =
    "all: initial; position: fixed; top: 0; left: 0; visibility: hidden; font-size: 100px; line-height: normal;";
  probe.style.fontFamily = fontFamily;
  probe.textContent = "x";
  probes.set(fontFamily, probe);
  if (typeof ResizeObserver !== "undefined") {
    probeObserver ??= new ResizeObserver(() => {
      const hasChanged = [...lineHeights].some(([family, lineHeight]) => {
        const measured = probes.get(family);
        return (
          measured?.offsetHeight && readLineHeight(measured) !== lineHeight
        );
      });
      // Resizing text here would make observers report a loop.
      if (hasChanged) requestAnimationFrame(refreshLineHeights);
    });
    probeObserver.observe(probe);
  }
  return probe;
}

// The height of a single-spaced line, as a multiple of the font size.
export function getFontLineHeight(fontFamily: string): number {
  if (typeof document === "undefined") return DEFAULT_LINE_HEIGHT;
  const probe = probes.get(fontFamily) ?? createProbe(fontFamily);
  const known = lineHeights.get(fontFamily);
  if (known !== undefined && probe.isConnected) return known;

  // Apps can replace the body, which would end the watch for late fonts.
  if (!probe.isConnected) document.documentElement.append(probe);
  const lineHeight = readLineHeight(probe);
  lineHeights.set(fontFamily, lineHeight);
  return lineHeight;
}
