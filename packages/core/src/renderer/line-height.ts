// About what common Latin fonts take, for environments without layout.
const DEFAULT_LINE_HEIGHT = 1.2;

const lineHeights = new Map<string, number>();
let hasFontListener = false;

// Adding or deleting a loaded face fires no `loadingdone`, so the font loader calls this.
export function clearFontLineHeights(): void {
  lineHeights.clear();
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
    document.fonts?.addEventListener?.("loadingdone", clearFontLineHeights);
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
