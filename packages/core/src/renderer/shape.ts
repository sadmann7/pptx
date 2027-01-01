import { renderCustomGeometry } from "../geometry/custom";
import {
  getActionButtonIconPath,
  getMultiPathPreset,
  getPresetShapePath,
  PresetSubPath,
} from "../geometry/preset";
import {
  findMediaByTarget,
  findMediaByTargetAsync,
  getOrCreateBlobUrl,
} from "../media/resolve";
import {
  findFill,
  LineEndInfo,
  parseTextBody,
  ShapeNodeData,
  TextBody,
} from "../model/nodes/shape";
import {
  findPlaceholderTemplateNode,
  findPlaceholderTemplates,
} from "../model/presentation";
import { parseOoxmlBool } from "../ooxml/boolean";
import { isExternalTargetMode, type RelEntry } from "../ooxml/rel";
import { emuToPx } from "../ooxml/unit";
import { SafeXmlNode } from "../ooxml/xml";
import { applyTint, hexToRgb, rgbToHex } from "../utils/color";
import { isAllowedExternalMediaUrl, isAllowedExternalUrl } from "../utils/url";
import { AutofitJob, runAutofitJobs, scheduleAutofitJob } from "./autofit";
import { RenderContext } from "./context";
import { PPTX_ATTRS } from "./dom-attributes";
import { cssFontFamilyStack, resolveThemeFontStack } from "./font";
import { resolveBlipOpacity } from "./image";
import {
  followSlideLink,
  resolveSlideNavigationIndex,
  slideJumpTitle,
} from "./navigation";
import {
  faceShades,
  getFocusedGradientStops,
  resolveColor,
  resolveColorToCss,
  resolveFill,
  resolveGradientFill,
  resolveGradientStroke,
  resolveLineStyle,
  resolveThemeFillReference,
} from "./style";
import { renderTextBody } from "./text";
import { getEffectiveBodyPrChild } from "./text-body-props";

function hasVisibleText(textBody: TextBody): boolean {
  for (const p of textBody.paragraphs) {
    for (const r of p.runs) {
      if (r.text != null && r.text.trim().length > 0) return true;
    }
  }
  return false;
}

function isSingleLineTextBody(textBody: TextBody): boolean {
  let visibleParagraphCount = 0;
  for (const p of textBody.paragraphs) {
    const hasVisibleRun = p.runs.some(
      (r) => r.text != null && r.text.length > 0,
    );
    if (!hasVisibleRun) continue;
    visibleParagraphCount++;
    if (visibleParagraphCount > 1 || p.runs.some((r) => r.text === "\n"))
      return false;
  }
  return visibleParagraphCount === 1;
}

function hasExplicitCenteredParagraph(textBody: TextBody): boolean {
  const visibleParagraphs = textBody.paragraphs.filter((p) =>
    p.runs.some((r) => r.text != null && r.text.length > 0),
  );
  if (visibleParagraphs.length === 0) return false;
  return visibleParagraphs.every((p) => p.properties?.attr("algn") === "ctr");
}

const IMPLICIT_SINGLE_LINE_LABEL_MAX_CHARS = 36;

function visibleTextLength(textBody: TextBody): number {
  const text = textBody.paragraphs
    .flatMap((p) => p.runs.map((r) => r.text ?? ""))
    .join("")
    .replace(/\s+/g, "");
  return Array.from(text).length;
}

function isShortImplicitSingleLineLabel(textBody: TextBody): boolean {
  const length = visibleTextLength(textBody);
  return length > 0 && length <= IMPLICIT_SINGLE_LINE_LABEL_MAX_CHARS;
}

function paragraphHasBullet(
  textBody: TextBody,
  paragraph: TextBody["paragraphs"][number],
): boolean {
  const candidates = [
    paragraph.properties,
    textBody.listStyle?.child(`lvl${paragraph.level + 1}pPr`),
    textBody.listStyle?.child("defPPr"),
  ];

  for (const pPr of candidates) {
    if (!pPr?.exists()) continue;
    if (pPr.child("buNone").exists()) return false;
    if (
      pPr.child("buChar").exists() ||
      pPr.child("buAutoNum").exists() ||
      pPr.child("buBlip").exists()
    ) {
      return true;
    }
  }
  return false;
}

function hasBulletParagraph(textBody: TextBody): boolean {
  return textBody.paragraphs.some(
    (p) =>
      p.runs.some((r) => r.text != null && r.text.length > 0) &&
      paragraphHasBullet(textBody, p),
  );
}

function isTitlePlaceholder(
  placeholder: ShapeNodeData["placeholder"],
): boolean {
  return placeholder?.type === "title" || placeholder?.type === "ctrTitle";
}

const PROMPTLESS_PLACEHOLDER_TYPES = new Set(["sldNum", "dt", "ftr"]);

function renderPlaceholderPrompt(
  node: ShapeNodeData,
  ctx: RenderContext,
  wrapper: HTMLElement,
): void {
  wrapper.setAttribute(PPTX_ATTRS.placeholderEmpty, "true");
  wrapper.style.outline = "1px dashed rgba(148, 163, 184, 0.9)";
  wrapper.style.outlineOffset = "-1px";

  if (!node.placeholder) return;

  const templateNode = findPlaceholderTemplateNode(
    node.placeholder,
    ctx.layout,
    ctx.master,
  );
  if (!templateNode) return;

  const promptBody = parseTextBody(templateNode.child("txBody"));
  if (!promptBody) return;

  // Layouts often carry empty per-level paragraphs that would render as blank lines.
  const paragraphs = promptBody.paragraphs.filter((p) =>
    p.runs.some((r) => r.text != null && r.text.trim().length > 0),
  );
  if (paragraphs.length === 0) return;

  const container = document.createElement("div");
  container.setAttribute(PPTX_ATTRS.placeholderPrompt, "true");
  container.style.position = "absolute";
  if (node.textBoxBounds) {
    container.style.left = `${node.textBoxBounds.x}px`;
    container.style.top = `${node.textBoxBounds.y}px`;
    container.style.width = `${node.textBoxBounds.w}px`;
    container.style.height = `${node.textBoxBounds.h}px`;
  } else {
    container.style.inset = "0";
  }
  container.style.display = "flex";
  container.style.flexDirection = "column";
  container.style.boxSizing = "border-box";
  container.style.overflow = "hidden";
  container.style.pointerEvents = "none";

  renderTextBody(
    { ...promptBody, paragraphs },
    node.placeholder,
    ctx,
    container,
  );
  wrapper.appendChild(container);
}

function appendTransform(element: HTMLElement, transform: string): void {
  element.style.transform =
    `${element.style.transform || ""} ${transform}`.trim();
}

function appendCssFilter(element: HTMLElement, filter: string): void {
  const current = element.style.filter.trim();
  element.style.filter = current ? `${current} ${filter}` : filter;
}

function flipPoint(
  x: number,
  y: number,
  w: number,
  h: number,
  flipH: boolean,
  flipV: boolean,
): [number, number] {
  return [flipH ? w - x : x, flipV ? h - y : y];
}

function formatPathNumber(value: number): string {
  return Number.isInteger(value)
    ? String(value)
    : String(Number(value.toFixed(6)));
}

function flipAbsolutePath(
  pathD: string,
  w: number,
  h: number,
  flipH: boolean,
  flipV: boolean,
): string {
  if (!pathD || (!flipH && !flipV)) return pathD;

  const tokens = pathD.match(/[A-Za-z]|-?\d*\.?\d+(?:e[-+]?\d+)?/gi) ?? [];
  const out: string[] = [];
  let i = 0;
  const read = (): number => Number(tokens[i++]);
  const pointString = (x: number, y: number): string => {
    const [nextX, nextY] = flipPoint(x, y, w, h, flipH, flipV);
    return `${formatPathNumber(nextX)},${formatPathNumber(nextY)}`;
  };

  while (i < tokens.length) {
    const cmd = tokens[i++];

    switch (cmd) {
      case "M":
      case "L": {
        out.push(`${cmd}${pointString(read(), read())}`);
        break;
      }
      case "C": {
        out.push(
          `C${pointString(read(), read())} ${pointString(read(), read())} ${pointString(read(), read())}`,
        );
        break;
      }
      case "Q": {
        out.push(
          `Q${pointString(read(), read())} ${pointString(read(), read())}`,
        );
        break;
      }
      case "A": {
        const rx = read();
        const ry = read();
        const axisRotation = read();
        const largeArc = read();
        let sweep = read();
        const x = read();
        const y = read();
        if (flipH !== flipV) sweep = sweep ? 0 : 1;
        const [nextX, nextY] = flipPoint(x, y, w, h, flipH, flipV);
        out.push(
          `A${formatPathNumber(rx)},${formatPathNumber(ry)} ${formatPathNumber(
            flipH !== flipV ? -axisRotation : axisRotation,
          )} ${largeArc},${sweep} ${formatPathNumber(nextX)},${formatPathNumber(nextY)}`,
        );
        break;
      }
      case "Z":
      case "z":
        out.push("Z");
        break;
      default:
        return pathD;
    }
  }

  return out.join(" ");
}

function resolveGlowFilter(
  glow: SafeXmlNode,
  ctx: RenderContext,
): string | undefined {
  const radiusPx = emuToPx(glow.numAttr("rad") ?? 0);
  if (!(radiusPx > 0)) return undefined;

  const { color, alpha } = resolveColor(glow, ctx);
  if (!color || alpha <= 0) return undefined;

  const hex = color.startsWith("#") ? color : `#${color}`;
  const { r, g, b } = hexToRgb(hex);
  return `drop-shadow(0px 0px ${radiusPx.toFixed(1)}px rgba(${r},${g},${b},${alpha.toFixed(3)}))`;
}

function applyGlowFilter(
  element: HTMLElement,
  glow: SafeXmlNode,
  ctx: RenderContext,
): void {
  const filter = resolveGlowFilter(glow, ctx);
  if (!filter) return;
  appendCssFilter(element, filter);
}

function expandCssLengthForScale(length: string, scale: number): string {
  if (!(scale > 0)) return length;

  const trimmed = length.trim();
  if (!trimmed) return `${100 / scale}%`;

  const match = trimmed.match(/^(-?\d*\.?\d+(?:e[-+]?\d+)?)([a-z%]*)$/i);
  if (!match) return length;

  const value = Number(match[1]);
  if (!Number.isFinite(value)) return length;

  const unit = match[2] || "%";
  return `${value / scale}${unit}`;
}

function applyVerticalTextFlow(
  element: HTMLElement,
  anchor: string | null | undefined,
  upright = false,
  writingMode: "vertical-rl" | "vertical-lr" = "vertical-rl",
): void {
  element.style.writingMode = writingMode;
  element.style.justifyContent = "center";
  element.style.alignItems =
    anchor === "b" ? "flex-end" : anchor === "ctr" ? "center" : "flex-start";
  if (upright) {
    element.style.textOrientation = "upright";
    element.style.whiteSpace = "normal";
  }
}

const WRAPPED_AUTOFIT_HEIGHT_TOLERANCE = 1.1;
// Single-paragraph CJK spAutoFit boxes are especially sensitive to browser font
// metric overhang; allow a larger margin without applying one-line shrink.
const SINGLE_PARAGRAPH_WRAPPED_AUTOFIT_HEIGHT_TOLERANCE = 1.25;
// The saved scale is PowerPoint's own fit, so only a clear overflow means the fonts differ.
const NORM_AUTOFIT_HEIGHT_TOLERANCE = 1.2;
const WRAPPED_AUTOFIT_WIDTH_TOLERANCE_PX = 1;
const NO_AUTOFIT_TITLE_METRIC_SCALE_FLOOR = 0.9;
const SP_AUTOFIT_UNWRAPPED_WIDTH_SCALE_FLOOR = 0.9;
// Browser fonts measure about 10% wider than Office fonts. Beyond that, a
// wrapping shape without autofit wraps and overflows in PowerPoint rather than shrinking.
const IMPLICIT_SINGLE_LINE_METRIC_SCALE_FLOOR = 0.85;

function getSupportedTextWarpPreset(
  textBody: TextBody,
): "textArchDown" | "textArchUp" | null {
  const prstTxWarp = textBody.bodyProperties?.child("prstTxWarp");
  const preset = prstTxWarp?.attr("prst");
  return preset === "textArchDown" || preset === "textArchUp" ? preset : null;
}

function getSingleLineWarpText(textBody: TextBody): string | null {
  let text = "";
  let visibleParagraphCount = 0;
  for (const paragraph of textBody.paragraphs) {
    const visibleRuns = paragraph.runs.filter(
      (run) => run.text != null && run.text.length > 0,
    );
    if (visibleRuns.length === 0) continue;
    visibleParagraphCount++;
    if (
      visibleParagraphCount > 1 ||
      visibleRuns.some((run) => run.text === "\n")
    )
      return null;
    text += visibleRuns.map((run) => run.text).join("");
  }
  return text.length > 0 ? text : null;
}

function getFirstVisibleRunProperties(
  textBody: TextBody,
): SafeXmlNode | undefined {
  for (const paragraph of textBody.paragraphs) {
    for (const run of paragraph.runs) {
      if (run.text != null && run.text.length > 0) return run.properties;
    }
  }
  return undefined;
}

function buildTextArchPath(
  preset: "textArchDown" | "textArchUp",
  w: number,
  h: number,
): string {
  const padX = Math.min(Math.max(w * 0.04, 4), 18);
  const startX = padX;
  const endX = Math.max(startX, w - padX);
  if (preset === "textArchDown") {
    const y = h * 0.36;
    return `M${startX},${y} Q${w / 2},${h * 0.9} ${endX},${y}`;
  }
  const y = h * 0.66;
  return `M${startX},${y} Q${w / 2},${h * 0.08} ${endX},${y}`;
}

function renderWarpedTextBody(
  node: ShapeNodeData,
  ctx: RenderContext,
): SVGSVGElement | null {
  if (!node.textBody) return null;
  const preset = getSupportedTextWarpPreset(node.textBody);
  if (!preset) return null;
  const text = getSingleLineWarpText(node.textBody);
  if (!text) return null;

  const rPr = getFirstVisibleRunProperties(node.textBody);
  const fontSize =
    rPr?.numAttr("sz") !== undefined ? rPr.numAttr("sz")! / 100 : 12;
  const fontStack = resolveThemeFontStack(
    [
      rPr?.child("latin").attr("typeface"),
      rPr?.child("ea").attr("typeface"),
      rPr?.child("cs").attr("typeface"),
    ],
    ctx,
    [rPr?.attr("lang"), rPr?.attr("altLang")],
  );
  const fontWeight = parseOoxmlBool(rPr?.attr("b")) ? "bold" : undefined;
  const solidFill = rPr?.child("solidFill");
  const fill = solidFill?.exists()
    ? resolveColorToCss(solidFill, ctx)
    : "#000000";

  const svgNs = "http://www.w3.org/2000/svg";
  const svg = document.createElementNS(svgNs, "svg");
  svg.setAttribute("viewBox", `0 0 ${node.size.w} ${node.size.h}`);
  svg.setAttribute("width", String(node.size.w));
  svg.setAttribute("height", String(node.size.h));
  svg.style.position = "absolute";
  svg.style.left = "0";
  svg.style.top = "0";
  svg.style.overflow = "visible";

  const defs = document.createElementNS(svgNs, "defs");
  const path = document.createElementNS(svgNs, "path");
  const pathId = `text-warp-${++gradientIdCounter}`;
  path.setAttribute("id", pathId);
  path.setAttribute("d", buildTextArchPath(preset, node.size.w, node.size.h));
  path.setAttribute("fill", "none");
  defs.appendChild(path);
  svg.appendChild(defs);

  const textEl = document.createElementNS(svgNs, "text");
  textEl.setAttribute("font-size", `${fontSize}pt`);
  if (fontStack.length > 0)
    textEl.setAttribute("font-family", cssFontFamilyStack(fontStack));
  if (fontWeight) textEl.setAttribute("font-weight", fontWeight);
  textEl.setAttribute("fill", fill);
  textEl.setAttribute("dominant-baseline", "middle");

  const textPath = document.createElementNS(svgNs, "textPath");
  textPath.setAttribute("href", `#${pathId}`);
  textPath.setAttribute("startOffset", "50%");
  textPath.setAttribute("text-anchor", "middle");
  textPath.setAttribute("xml:space", "preserve");
  textPath.textContent = text;
  textEl.appendChild(textPath);
  svg.appendChild(textEl);

  return svg;
}

function resolveShapeBlipUrl(
  blipFill: SafeXmlNode,
  ctx: RenderContext,
): string | null {
  const blip = blipFill.child("blip");
  const embedId = blip.attr("embed") ?? blip.attr("r:embed");
  const linkId = blip.attr("link") ?? blip.attr("r:link");
  const relId = embedId ?? linkId;
  if (!relId) return null;
  const rel = ctx.slide.rels.get(relId);
  if (!rel) return null;
  if (isExternalTargetMode(rel.targetMode)) {
    return isAllowedExternalMediaUrl(rel.target) ? rel.target : null;
  }
  const resolved = findMediaByTarget(rel.target, ctx.presentation.media);
  if (!resolved) return null;
  const { mediaPath, data } = resolved;
  return getOrCreateBlobUrl(mediaPath, data, ctx.mediaUrlCache);
}

async function resolveShapeBlipUrlAsync(
  blipFill: SafeXmlNode,
  ctx: RenderContext,
): Promise<string | null> {
  const blip = blipFill.child("blip");
  const embedId = blip.attr("embed") ?? blip.attr("r:embed");
  const linkId = blip.attr("link") ?? blip.attr("r:link");
  const relId = embedId ?? linkId;
  if (!relId) return null;
  const rel = ctx.slide.rels.get(relId);
  if (!rel) return null;
  if (isExternalTargetMode(rel.targetMode)) {
    return isAllowedExternalMediaUrl(rel.target) ? rel.target : null;
  }
  const resolved = await findMediaByTargetAsync(
    rel.target,
    ctx.presentation.media,
    ctx.presentation.mediaResolver,
  );
  if (!resolved || ctx.signal?.aborted) return null;
  const { mediaPath, data } = resolved;
  return getOrCreateBlobUrl(mediaPath, data, ctx.mediaUrlCache);
}

function pctAttr(node: SafeXmlNode, name: string): number {
  return (node.numAttr(name) ?? 0) / 1000;
}

function getShapeBlipImagePlacement(
  blipFill: SafeXmlNode,
  bounds: { w: number; h: number },
): { x: number; y: number; w: number; h: number; preserveAspectRatio: string } {
  const stretch = blipFill.child("stretch");
  if (!stretch.exists()) {
    return {
      x: 0,
      y: 0,
      w: bounds.w,
      h: bounds.h,
      preserveAspectRatio: "xMidYMid slice",
    };
  }

  const fillRect = stretch.child("fillRect");
  const left = fillRect.exists() ? pctAttr(fillRect, "l") : 0;
  const top = fillRect.exists() ? pctAttr(fillRect, "t") : 0;
  const right = fillRect.exists() ? pctAttr(fillRect, "r") : 0;
  const bottom = fillRect.exists() ? pctAttr(fillRect, "b") : 0;

  return {
    x: bounds.w * (left / 100),
    y: bounds.h * (top / 100),
    w: bounds.w * ((100 - left - right) / 100),
    h: bounds.h * ((100 - top - bottom) / 100),
    preserveAspectRatio: "none",
  };
}

interface BlipCrop {
  left: number;
  top: number;
  width: number;
  height: number;
}

function getShapeBlipCrop(blipFill: SafeXmlNode): BlipCrop | undefined {
  const srcRect = blipFill.child("srcRect");
  const left = pctAttr(srcRect, "l") / 100;
  const top = pctAttr(srcRect, "t") / 100;
  const width = 1 - left - pctAttr(srcRect, "r") / 100;
  const height = 1 - top - pctAttr(srcRect, "b") / 100;
  if (left === 0 && top === 0 && width === 1 && height === 1) return undefined;
  return width > 0.001 && height > 0.001
    ? { left, top, width, height }
    : undefined;
}

function createShapeBlipImage(
  svgNs: string,
  blipUrl: string,
  w: number,
  h: number,
  crop: BlipCrop | undefined,
): SVGElement {
  const image = document.createElementNS(svgNs, "image") as SVGElement;
  image.setAttributeNS("http://www.w3.org/1999/xlink", "href", blipUrl);
  image.setAttribute("preserveAspectRatio", "none");
  if (!crop) {
    image.setAttribute("width", String(w));
    image.setAttribute("height", String(h));
    return image;
  }

  const fullW = w / crop.width;
  const fullH = h / crop.height;
  image.setAttribute("width", String(fullW));
  image.setAttribute("height", String(fullH));
  const viewport = document.createElementNS(svgNs, "svg") as SVGElement;
  viewport.setAttribute("width", String(w));
  viewport.setAttribute("height", String(h));
  viewport.setAttribute(
    "viewBox",
    `${crop.left * fullW} ${crop.top * fullH} ${w} ${h}`,
  );
  viewport.setAttribute("preserveAspectRatio", "none");
  viewport.appendChild(image);
  return viewport;
}

function getTileAlignmentOffset(
  alignment: string,
  start: string,
  end: string,
  free: number,
): number {
  if (alignment !== "ctr") {
    if (alignment.includes(start)) return 0;
    if (alignment.includes(end)) return free;
  }
  return free / 2;
}

export function getShapeTileLayout(
  tile: SafeXmlNode,
  bounds: { w: number; h: number },
  image: { w: number; h: number },
): { x: number; y: number; w: number; h: number; flip: string } | undefined {
  const w = image.w * ((tile.numAttr("sx") ?? 100000) / 100000);
  const h = image.h * ((tile.numAttr("sy") ?? 100000) / 100000);
  if (!(w > 0 && h > 0)) return undefined;
  const alignment = tile.attr("algn") ?? "tl";
  return {
    x:
      getTileAlignmentOffset(alignment, "l", "r", bounds.w - w) +
      emuToPx(tile.numAttr("tx") ?? 0),
    y:
      getTileAlignmentOffset(alignment, "t", "b", bounds.h - h) +
      emuToPx(tile.numAttr("ty") ?? 0),
    w,
    h,
    flip: tile.attr("flip") ?? "none",
  };
}

// Tiles repeat at the image's pixel size, which is only known once it loads.
function appendShapeBlipTiles(
  svgNs: string,
  defs: SVGDefsElement,
  tile: SafeXmlNode,
  bounds: { w: number; h: number },
  blipUrl: string,
  crop: BlipCrop | undefined,
): { fill: SVGElement; ready: Promise<void> } {
  const patternId = `shape-tile-${++gradientIdCounter}`;
  const pattern = document.createElementNS(svgNs, "pattern");
  pattern.setAttribute("id", patternId);
  pattern.setAttribute("patternUnits", "userSpaceOnUse");
  defs.appendChild(pattern);

  const fill = document.createElementNS(svgNs, "rect") as SVGElement;
  fill.setAttribute("width", String(bounds.w));
  fill.setAttribute("height", String(bounds.h));
  fill.setAttribute("fill", `url(#${patternId})`);

  const probe = new Image();
  function layOutTiles(): void {
    const layout = getShapeTileLayout(tile, bounds, {
      w: probe.naturalWidth * (crop?.width ?? 1),
      h: probe.naturalHeight * (crop?.height ?? 1),
    });
    if (!layout) return;
    const columns = layout.flip === "x" || layout.flip === "xy" ? 2 : 1;
    const rows = layout.flip === "y" || layout.flip === "xy" ? 2 : 1;
    pattern.setAttribute("x", String(layout.x));
    pattern.setAttribute("y", String(layout.y));
    pattern.setAttribute("width", String(layout.w * columns));
    pattern.setAttribute("height", String(layout.h * rows));
    for (let column = 0; column < columns; column++) {
      for (let row = 0; row < rows; row++) {
        const cell = document.createElementNS(svgNs, "g");
        cell.setAttribute(
          "transform",
          `translate(${column * 2 * layout.w} ${row * 2 * layout.h}) scale(${column ? -1 : 1} ${row ? -1 : 1})`,
        );
        cell.appendChild(
          createShapeBlipImage(svgNs, blipUrl, layout.w, layout.h, crop),
        );
        pattern.appendChild(cell);
      }
    }
  }

  probe.src = blipUrl;
  const ready = probe.complete
    ? Promise.resolve(layOutTiles())
    : new Promise<void>((resolve) => {
        probe.addEventListener("error", () => resolve(), { once: true });
        probe.addEventListener(
          "load",
          () => {
            layOutTiles();
            resolve();
          },
          { once: true },
        );
      });

  return { fill, ready };
}

function appendShapeBlipImage(
  svgNs: string,
  svg: SVGSVGElement,
  defs: SVGDefsElement,
  blipFill: SafeXmlNode,
  pathD: string,
  bounds: { w: number; h: number },
  blipUrl: string,
  beforeNode?: ChildNode | null,
): Promise<void> | undefined {
  const clipId = `shape-clip-${++gradientIdCounter}`;
  const clipPath = document.createElementNS(svgNs, "clipPath");
  clipPath.setAttribute("id", clipId);
  const clipPathPath = document.createElementNS(svgNs, "path");
  clipPathPath.setAttribute("d", pathD);
  clipPath.appendChild(clipPathPath);
  defs.appendChild(clipPath);

  const crop = getShapeBlipCrop(blipFill);
  const tile = blipFill.child("tile");
  let image: SVGElement;
  let ready: Promise<void> | undefined;
  if (tile.exists()) {
    ({ fill: image, ready } = appendShapeBlipTiles(
      svgNs,
      defs,
      tile,
      bounds,
      blipUrl,
      crop,
    ));
  } else {
    const placement = getShapeBlipImagePlacement(blipFill, bounds);
    const isStretched = placement.preserveAspectRatio === "none";
    image = createShapeBlipImage(
      svgNs,
      blipUrl,
      placement.w,
      placement.h,
      isStretched ? crop : undefined,
    );
    image.setAttribute("x", String(placement.x));
    image.setAttribute("y", String(placement.y));
    image.setAttribute("preserveAspectRatio", placement.preserveAspectRatio);
  }

  const clipped = document.createElementNS(svgNs, "g");
  clipped.setAttribute("clip-path", `url(#${clipId})`);
  const opacity = resolveBlipOpacity(blipFill.child("blip"));
  if (opacity < 1) clipped.setAttribute("opacity", String(opacity));
  clipped.appendChild(image);

  if (!defs.parentNode) {
    svg.appendChild(defs);
  }
  if (beforeNode?.parentNode === svg) {
    svg.insertBefore(clipped, beforeNode);
  } else {
    svg.appendChild(clipped);
  }
  return ready;
}

let markerIdCounter = 0;
let gradientIdCounter = 0;

function applySvgDropShadowFilter(
  svgNs: string,
  defs: SVGDefsElement,
  target: SVGElement,
  bounds: { w: number; h: number },
  shadow: {
    dx: number;
    dy: number;
    blur: number;
    color: { r: number; g: number; b: number };
    opacity: number;
  },
): void {
  const filterId = `shape-shadow-${++gradientIdCounter}`;
  const filter = document.createElementNS(svgNs, "filter");
  const margin =
    Math.max(Math.abs(shadow.dx), Math.abs(shadow.dy)) + shadow.blur * 4 + 4;
  filter.setAttribute("id", filterId);
  filter.setAttribute("filterUnits", "userSpaceOnUse");
  filter.setAttribute("x", String(-margin));
  filter.setAttribute("y", String(-margin));
  filter.setAttribute("width", String(bounds.w + margin * 2));
  filter.setAttribute("height", String(bounds.h + margin * 2));

  const dropShadow = document.createElementNS(svgNs, "feDropShadow");
  dropShadow.setAttribute("dx", shadow.dx.toFixed(1));
  dropShadow.setAttribute("dy", shadow.dy.toFixed(1));
  dropShadow.setAttribute(
    "stdDeviation",
    Math.max(0, shadow.blur / 2).toFixed(2),
  );
  dropShadow.setAttribute(
    "flood-color",
    `rgb(${shadow.color.r},${shadow.color.g},${shadow.color.b})`,
  );
  dropShadow.setAttribute("flood-opacity", shadow.opacity.toFixed(4));
  filter.appendChild(dropShadow);
  defs.appendChild(filter);
  if (!defs.parentNode && target.ownerSVGElement) {
    target.ownerSVGElement.insertBefore(
      defs,
      target.ownerSVGElement.firstChild,
    );
  }
  target.setAttribute("filter", `url(#${filterId})`);
}

function applySvgInnerShadowFilter(
  svgNs: string,
  defs: SVGDefsElement,
  target: SVGElement,
  bounds: { w: number; h: number },
  shadow: {
    dx: number;
    dy: number;
    blur: number;
    color: { r: number; g: number; b: number };
    opacity: number;
  },
): void {
  const filterId = `shape-inner-shadow-${++gradientIdCounter}`;
  const filter = document.createElementNS(svgNs, "filter");
  const margin =
    Math.max(Math.abs(shadow.dx), Math.abs(shadow.dy)) + shadow.blur * 4 + 4;
  filter.setAttribute("id", filterId);
  filter.setAttribute("filterUnits", "userSpaceOnUse");
  filter.setAttribute("x", String(-margin));
  filter.setAttribute("y", String(-margin));
  filter.setAttribute("width", String(bounds.w + margin * 2));
  filter.setAttribute("height", String(bounds.h + margin * 2));

  const offset = document.createElementNS(svgNs, "feOffset");
  offset.setAttribute("in", "SourceAlpha");
  offset.setAttribute("dx", shadow.dx.toFixed(1));
  offset.setAttribute("dy", shadow.dy.toFixed(1));
  offset.setAttribute("result", "innerOffset");
  filter.appendChild(offset);

  const blur = document.createElementNS(svgNs, "feGaussianBlur");
  blur.setAttribute("in", "innerOffset");
  blur.setAttribute("stdDeviation", Math.max(0, shadow.blur / 2).toFixed(2));
  blur.setAttribute("result", "innerBlur");
  filter.appendChild(blur);

  const mask = document.createElementNS(svgNs, "feComposite");
  mask.setAttribute("in", "innerBlur");
  mask.setAttribute("in2", "SourceAlpha");
  mask.setAttribute("operator", "in");
  mask.setAttribute("result", "innerMask");
  filter.appendChild(mask);

  const flood = document.createElementNS(svgNs, "feFlood");
  flood.setAttribute(
    "flood-color",
    `rgb(${shadow.color.r},${shadow.color.g},${shadow.color.b})`,
  );
  flood.setAttribute("flood-opacity", shadow.opacity.toFixed(4));
  flood.setAttribute("result", "innerColor");
  filter.appendChild(flood);

  const coloredShadow = document.createElementNS(svgNs, "feComposite");
  coloredShadow.setAttribute("in", "innerColor");
  coloredShadow.setAttribute("in2", "innerMask");
  coloredShadow.setAttribute("operator", "in");
  coloredShadow.setAttribute("result", "innerShadow");
  filter.appendChild(coloredShadow);

  const merge = document.createElementNS(svgNs, "feMerge");
  const sourceNode = document.createElementNS(svgNs, "feMergeNode");
  sourceNode.setAttribute("in", "SourceGraphic");
  const shadowNode = document.createElementNS(svgNs, "feMergeNode");
  shadowNode.setAttribute("in", "innerShadow");
  merge.appendChild(sourceNode);
  merge.appendChild(shadowNode);
  filter.appendChild(merge);

  defs.appendChild(filter);
  if (!defs.parentNode && target.ownerSVGElement) {
    target.ownerSVGElement.insertBefore(
      defs,
      target.ownerSVGElement.firstChild,
    );
  }
  target.setAttribute("filter", `url(#${filterId})`);
}

function applySvgSoftEdgeFilter(
  svgNs: string,
  defs: SVGDefsElement,
  target: SVGElement,
  bounds: { w: number; h: number },
  radius: number,
): void {
  const filterId = `shape-soft-edge-${++gradientIdCounter}`;
  const filter = document.createElementNS(svgNs, "filter");
  const margin = Math.max(radius * 4 + 4, bounds.w, bounds.h);
  filter.setAttribute("id", filterId);
  filter.setAttribute("filterUnits", "userSpaceOnUse");
  filter.setAttribute("x", String(-margin));
  filter.setAttribute("y", String(-margin));
  filter.setAttribute("width", String(bounds.w + margin * 2));
  filter.setAttribute("height", String(bounds.h + margin * 2));

  const blur = document.createElementNS(svgNs, "feGaussianBlur");
  blur.setAttribute("in", "SourceGraphic");
  blur.setAttribute("stdDeviation", Math.max(0, radius / 2).toFixed(2));
  filter.appendChild(blur);

  defs.appendChild(filter);
  if (!defs.parentNode && target.ownerSVGElement) {
    target.ownerSVGElement.insertBefore(
      defs,
      target.ownerSVGElement.firstChild,
    );
  }

  const parent = target.parentNode;
  if (!parent) return;
  const group = document.createElementNS(svgNs, "g");
  group.setAttribute("filter", `url(#${filterId})`);
  parent.insertBefore(group, target);
  group.appendChild(target);
}

function svgDashArrayForKind(
  dashKind: string,
  strokeWidth: number,
): string | null {
  const w = Math.max(strokeWidth, 1);
  switch (dashKind) {
    case "dot":
    case "sysDot":
      return `${w},${w * 2}`;
    case "dash":
    case "sysDash":
      return `${w * 4},${w * 2}`;
    case "lgDash":
      return `${w * 8},${w * 3}`;
    case "dashDot":
    case "sysDashDot":
      return `${w * 4},${w * 2},${w},${w * 2}`;
    case "lgDashDot":
      return `${w * 8},${w * 3},${w},${w * 3}`;
    case "lgDashDotDot":
    case "sysDashDotDot":
      return `${w * 8},${w * 3},${w},${w * 2},${w},${w * 2}`;
    default:
      return null;
  }
}

function appendSvgPatternFill(
  svgNs: string,
  defs: SVGDefsElement,
  pattFill: SafeXmlNode,
  ctx: RenderContext,
): string | null {
  if (!pattFill.exists()) return null;

  const preset = pattFill.attr("prst") ?? "solid";
  if (preset === "solid" || preset === "solidDmnd") return null;

  const tile = 8;
  const strokeWidth = 1;
  const fgClr = pattFill.child("fgClr");
  const bgClr = pattFill.child("bgClr");
  const fg = fgClr.exists() ? resolveColorToCss(fgClr, ctx) : "#000000";
  const bg = bgClr.exists() ? resolveColorToCss(bgClr, ctx) : "#ffffff";

  const patternId = `shape-pattern-${++gradientIdCounter}`;
  const pattern = document.createElementNS(svgNs, "pattern");
  pattern.setAttribute("id", patternId);
  pattern.setAttribute("patternUnits", "userSpaceOnUse");
  pattern.setAttribute("width", String(tile));
  pattern.setAttribute("height", String(tile));

  const rect = document.createElementNS(svgNs, "rect");
  rect.setAttribute("width", String(tile));
  rect.setAttribute("height", String(tile));
  rect.setAttribute("fill", bg);
  pattern.appendChild(rect);

  let hasForeground = false;
  const addLine = (
    x1: number,
    y1: number,
    x2: number,
    y2: number,
    dashArray?: string,
  ) => {
    const line = document.createElementNS(svgNs, "line");
    line.setAttribute("x1", String(x1));
    line.setAttribute("y1", String(y1));
    line.setAttribute("x2", String(x2));
    line.setAttribute("y2", String(y2));
    line.setAttribute("stroke", fg);
    line.setAttribute("stroke-width", String(strokeWidth));
    if (dashArray) line.setAttribute("stroke-dasharray", dashArray);
    pattern.appendChild(line);
    hasForeground = true;
  };
  const addDot = (cx: number, cy: number, radius: number) => {
    const dot = document.createElementNS(svgNs, "circle");
    dot.setAttribute("cx", String(cx));
    dot.setAttribute("cy", String(cy));
    dot.setAttribute("r", String(radius));
    dot.setAttribute("fill", fg);
    pattern.appendChild(dot);
    hasForeground = true;
  };

  const lineOffset = strokeWidth / 2;
  const dotRadius = strokeWidth;
  const dashArray = `${strokeWidth * 3},${strokeWidth * 2}`;
  let patternYOffset = 0;

  switch (preset) {
    case "pct5":
    case "pct10":
    case "pct20":
    case "pct25":
      addDot(tile / 2, tile / 2, dotRadius * 0.75);
      break;
    case "pct30":
    case "pct40":
    case "pct50":
    case "dotGrid":
    case "dotDmnd":
      addDot(tile / 2, tile / 2, dotRadius);
      break;
    case "pct60":
    case "pct70":
    case "pct75":
    case "pct80":
    case "pct90":
    case "sphere":
    case "shingle":
    case "plaid":
    case "divot":
    case "zigZag":
      addDot(tile / 2, tile / 2, dotRadius * 1.5);
      break;
    case "horz":
    case "ltHorz":
    case "narHorz":
    case "dkHorz":
      addLine(0, lineOffset, tile, lineOffset);
      break;
    case "vert":
    case "ltVert":
    case "narVert":
    case "dkVert":
      addLine(lineOffset, 0, lineOffset, tile);
      break;
    case "dnDiag":
    case "ltDnDiag":
    case "narDnDiag":
    case "dkDnDiag":
    case "wdDnDiag":
      addLine(0, tile, tile, 0);
      break;
    case "upDiag":
    case "ltUpDiag":
    case "narUpDiag":
    case "dkUpDiag":
    case "wdUpDiag":
      addLine(0, 0, tile, tile);
      break;
    case "smGrid":
    case "lgGrid":
    case "cross":
      patternYOffset = -3;
      addLine(0, lineOffset, tile, lineOffset);
      addLine(lineOffset, 0, lineOffset, tile);
      break;
    case "smCheck":
    case "lgCheck":
    case "diagCross":
    case "openDmnd":
    case "trellis":
    case "weave":
      addLine(0, tile, tile, 0);
      addLine(0, 0, tile, tile);
      break;
    case "dashHorz":
      addLine(0, lineOffset, tile, lineOffset, dashArray);
      break;
    case "dashVert":
      addLine(lineOffset, 0, lineOffset, tile, dashArray);
      break;
    case "dashDnDiag":
      addLine(0, tile, tile, 0, dashArray);
      break;
    case "dashUpDiag":
      addLine(0, 0, tile, tile, dashArray);
      break;
    default:
      return null;
  }

  if (!hasForeground) return null;
  if (patternYOffset !== 0) pattern.setAttribute("y", String(patternYOffset));
  defs.appendChild(pattern);
  return patternId;
}

function parseCssColorToRgb(
  color: string,
): { r: number; g: number; b: number } | null {
  if (!color) return null;
  const hex = color.trim();
  if (hex.startsWith("#")) {
    return hexToRgb(hex);
  }
  const m = hex.match(/rgba?\(([^)]+)\)/i);
  if (!m) return null;
  const parts = m[1].split(",").map((s) => Number.parseFloat(s.trim()));
  if (parts.length < 3 || parts.some((v) => Number.isNaN(v))) return null;
  return {
    r: Math.max(0, Math.min(255, parts[0])),
    g: Math.max(0, Math.min(255, parts[1])),
    b: Math.max(0, Math.min(255, parts[2])),
  };
}

function mixRgb(
  base: { r: number; g: number; b: number },
  target: { r: number; g: number; b: number },
  t: number,
): string {
  const k = Math.max(0, Math.min(1, t));
  return rgbToHex(
    base.r + (target.r - base.r) * k,
    base.g + (target.g - base.g) * k,
    base.b + (target.b - base.b) * k,
  );
}

function angleToSvgGradientCoords(angleDeg: number): {
  x1: string;
  y1: string;
  x2: string;
  y2: string;
} {
  // OOXML angles run clockwise from left-to-right.
  const rad = (angleDeg * Math.PI) / 180;
  const x2 = Math.round(50 + 50 * Math.cos(rad));
  const y2 = Math.round(50 + 50 * Math.sin(rad));
  const x1 = Math.round(50 - 50 * Math.cos(rad));
  const y1 = Math.round(50 - 50 * Math.sin(rad));
  return {
    x1: `${x1}%`,
    y1: `${y1}%`,
    x2: `${x2}%`,
    y2: `${y2}%`,
  };
}

function getMarkerSize(size: string | undefined): number {
  switch (size) {
    case "sm":
      return 0.5;
    case "lg":
      return 1.5;
    default:
      return 1.0;
  }
}

function getMarkerDimensions(
  info: LineEndInfo,
  strokeWidth: number,
): { markerW: number; markerH: number } {
  const wMul = getMarkerSize(info.w);
  const lenMul = getMarkerSize(info.len);
  const baseLen = Math.max(strokeWidth * 3, 6.5);
  const baseW = Math.max(strokeWidth * 2.5, 5);
  return {
    markerW: baseLen * lenMul,
    markerH: baseW * wMul,
  };
}

function getHeadEndStartInset(info: LineEndInfo, strokeWidth: number): number {
  if (
    info.type !== "triangle" &&
    info.type !== "arrow" &&
    info.type !== "stealth"
  )
    return 0;
  return getMarkerDimensions(info, strokeWidth).markerW;
}

function getTailEndEndInset(info: LineEndInfo, strokeWidth: number): number {
  if (
    info.type !== "triangle" &&
    info.type !== "arrow" &&
    info.type !== "stealth"
  )
    return 0;
  return getMarkerDimensions(info, strokeWidth).markerW;
}

function isFullyTransparentCssColor(color: string | undefined): boolean {
  if (!color) return true;
  const normalized = color.trim().toLowerCase();
  if (normalized === "transparent") return true;
  const rgbaMatch = normalized.match(
    /^rgba\([^,]+,[^,]+,[^,]+,\s*([0-9.]+)\)$/,
  );
  return rgbaMatch ? Number(rgbaMatch[1]) <= 0.001 : false;
}

function getGradientMarkerColor(
  stops: Array<{ color: string }>,
  end: "start" | "end",
  fallback: string,
): string {
  if (stops.length === 0) return fallback;

  const firstIndex = end === "start" ? 0 : stops.length - 1;
  const step = end === "start" ? 1 : -1;
  const preferred = stops[firstIndex]?.color;
  if (preferred && !isFullyTransparentCssColor(preferred)) return preferred;

  for (let i = firstIndex; i >= 0 && i < stops.length; i += step) {
    const color = stops[i]?.color;
    if (color && !isFullyTransparentCssColor(color)) return color;
  }

  return preferred || fallback;
}

type Point = { x: number; y: number };

function lerpPoint(a: Point, b: Point, t: number): Point {
  return {
    x: a.x + (b.x - a.x) * t,
    y: a.y + (b.y - a.y) * t,
  };
}

function cubicPoint(
  p0: Point,
  p1: Point,
  p2: Point,
  p3: Point,
  t: number,
): Point {
  const a = lerpPoint(p0, p1, t);
  const b = lerpPoint(p1, p2, t);
  const c = lerpPoint(p2, p3, t);
  const d = lerpPoint(a, b, t);
  const e = lerpPoint(b, c, t);
  return lerpPoint(d, e, t);
}

function approximateCubicLength(
  p0: Point,
  p1: Point,
  p2: Point,
  p3: Point,
  tEnd: number,
): number {
  const steps = 24;
  let length = 0;
  let prev = p0;
  for (let i = 1; i <= steps; i++) {
    const point = cubicPoint(p0, p1, p2, p3, (tEnd * i) / steps);
    length += Math.hypot(point.x - prev.x, point.y - prev.y);
    prev = point;
  }
  return length;
}

function insetCubicPathStart(pathD: string, inset: number): string {
  const n = "-?\\d*\\.?\\d+(?:e[-+]?\\d+)?";
  const match = pathD.match(
    new RegExp(
      `^M(${n}),(${n}) C(${n}),(${n}) (${n}),(${n}) (${n}),(${n})(?: (.*))?$`,
      "i",
    ),
  );
  if (!match) return pathD;

  const p0 = { x: Number(match[1]), y: Number(match[2]) };
  const p1 = { x: Number(match[3]), y: Number(match[4]) };
  const p2 = { x: Number(match[5]), y: Number(match[6]) };
  const p3 = { x: Number(match[7]), y: Number(match[8]) };
  const rest = match[9];
  const totalLength = approximateCubicLength(p0, p1, p2, p3, 1);
  if (!(totalLength > 0)) return pathD;

  const target = Math.min(inset, totalLength * 0.95);
  let lo = 0;
  let hi = 1;
  for (let i = 0; i < 24; i++) {
    const mid = (lo + hi) / 2;
    if (approximateCubicLength(p0, p1, p2, p3, mid) < target) lo = mid;
    else hi = mid;
  }

  const t = hi;
  const a = lerpPoint(p0, p1, t);
  const b = lerpPoint(p1, p2, t);
  const c = lerpPoint(p2, p3, t);
  const d = lerpPoint(a, b, t);
  const e = lerpPoint(b, c, t);
  const start = lerpPoint(d, e, t);
  const trimmed = `M${start.x},${start.y} C${e.x},${e.y} ${c.x},${c.y} ${p3.x},${p3.y}`;
  return rest ? `${trimmed} ${rest}` : trimmed;
}

function insetPathStart(pathD: string, inset: number): string {
  if (!(inset > 0)) return pathD;

  const match = pathD.match(
    /^M(-?\d*\.?\d+(?:e[-+]?\d+)?),(-?\d*\.?\d+(?:e[-+]?\d+)?) L(-?\d*\.?\d+(?:e[-+]?\d+)?),(-?\d*\.?\d+(?:e[-+]?\d+)?)$/i,
  );
  if (!match) return insetCubicPathStart(pathD, inset);

  const x1 = Number(match[1]);
  const y1 = Number(match[2]);
  const x2 = Number(match[3]);
  const y2 = Number(match[4]);
  const dx = x2 - x1;
  const dy = y2 - y1;
  const length = Math.hypot(dx, dy);
  if (!(length > 0)) return pathD;

  const clampedInset = Math.min(inset, length * 0.95);
  const nextX = x1 + (dx / length) * clampedInset;
  const nextY = y1 + (dy / length) * clampedInset;
  return `M${nextX},${nextY} L${x2},${y2}`;
}

function insetPathEnd(pathD: string, inset: number): string {
  if (!(inset > 0)) return pathD;

  const match = pathD.match(
    /^M(-?\d*\.?\d+(?:e[-+]?\d+)?),(-?\d*\.?\d+(?:e[-+]?\d+)?) L(-?\d*\.?\d+(?:e[-+]?\d+)?),(-?\d*\.?\d+(?:e[-+]?\d+)?)$/i,
  );
  if (!match) return pathD;

  const x1 = Number(match[1]);
  const y1 = Number(match[2]);
  const x2 = Number(match[3]);
  const y2 = Number(match[4]);
  const dx = x2 - x1;
  const dy = y2 - y1;
  const length = Math.hypot(dx, dy);
  if (!(length > 0)) return pathD;

  const clampedInset = Math.min(inset, length * 0.95);
  const nextX = x2 - (dx / length) * clampedInset;
  const nextY = y2 - (dy / length) * clampedInset;
  return `M${x1},${y1} L${nextX},${nextY}`;
}

function createArrowMarker(
  svgNs: string,
  info: LineEndInfo,
  strokeColor: string,
  strokeWidth: number,
  isHead: boolean,
): SVGMarkerElement | null {
  const marker = document.createElementNS(svgNs, "marker") as SVGMarkerElement;
  const id = `arrow-marker-${++markerIdCounter}`;
  marker.setAttribute("id", id);
  // markerUnits="strokeWidth" would blow up quadratically, since the base size
  // already factors in stroke width.
  marker.setAttribute("markerUnits", "userSpaceOnUse");
  marker.setAttribute("orient", "auto");

  const { markerW, markerH } = getMarkerDimensions(info, strokeWidth);

  switch (info.type) {
    case "triangle":
    case "arrow": {
      marker.setAttribute("viewBox", "0 0 10 10");
      marker.setAttribute("refX", isHead ? "10" : "0");
      marker.setAttribute("refY", "5");
      marker.setAttribute("markerWidth", String(markerW));
      marker.setAttribute("markerHeight", String(markerH));

      const polygon = document.createElementNS(svgNs, "polygon");
      if (isHead) {
        polygon.setAttribute("points", "0,5 10,0 10,10");
      } else {
        polygon.setAttribute("points", "10,5 0,0 0,10");
      }
      polygon.setAttribute("fill", strokeColor);
      marker.appendChild(polygon);
      break;
    }
    case "stealth": {
      marker.setAttribute("viewBox", "0 0 10 10");
      marker.setAttribute("refX", isHead ? "10" : "0");
      marker.setAttribute("refY", "5");
      marker.setAttribute("markerWidth", String(markerW));
      marker.setAttribute("markerHeight", String(markerH));

      const path = document.createElementNS(svgNs, "path");
      if (isHead) {
        path.setAttribute("d", "M0,5 L10,0 L7,5 L10,10 Z");
      } else {
        path.setAttribute("d", "M10,5 L0,0 L3,5 L0,10 Z");
      }
      path.setAttribute("fill", strokeColor);
      marker.appendChild(path);
      break;
    }
    case "diamond": {
      marker.setAttribute("viewBox", "0 0 10 10");
      marker.setAttribute("refX", "5");
      marker.setAttribute("refY", "5");
      marker.setAttribute("markerWidth", String(markerW));
      marker.setAttribute("markerHeight", String(markerH));

      const diamond = document.createElementNS(svgNs, "polygon");
      diamond.setAttribute("points", "5,0 10,5 5,10 0,5");
      diamond.setAttribute("fill", strokeColor);
      marker.appendChild(diamond);
      break;
    }
    case "oval": {
      marker.setAttribute("viewBox", "0 0 10 10");
      marker.setAttribute("refX", "5");
      marker.setAttribute("refY", "5");
      marker.setAttribute("markerWidth", String(markerW));
      marker.setAttribute("markerHeight", String(markerH));

      const circle = document.createElementNS(svgNs, "circle");
      circle.setAttribute("cx", "5");
      circle.setAttribute("cy", "5");
      circle.setAttribute("r", "4");
      circle.setAttribute("fill", strokeColor);
      marker.appendChild(circle);
      break;
    }
    default:
      return null;
  }

  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  (marker as any)._markerId = id;
  return marker;
}

function getLineEndsFromLn(ln: SafeXmlNode): {
  headEnd?: LineEndInfo;
  tailEnd?: LineEndInfo;
} {
  const out: { headEnd?: LineEndInfo; tailEnd?: LineEndInfo } = {};
  const he = ln.child("headEnd");
  if (he.exists()) {
    const t = he.attr("type");
    if (t && t !== "none")
      out.headEnd = { type: t, w: he.attr("w"), len: he.attr("len") };
  }
  const te = ln.child("tailEnd");
  if (te.exists()) {
    const t = te.attr("type");
    if (t && t !== "none")
      out.tailEnd = { type: t, w: te.attr("w"), len: te.attr("len") };
  }
  return out;
}

interface PresetGeometryCacheEntry {
  effectivePreset: string;
  w: number;
  h: number;
  adjustmentKey: string;
  pathD: string;
  multiPaths: PresetSubPath[] | null;
}

const presetGeometryCache = new WeakMap<
  ShapeNodeData,
  PresetGeometryCacheEntry
>();

function buildAdjustmentKey(adjustments?: Map<string, number>): string {
  if (!adjustments || adjustments.size === 0) return "";

  return Array.from(adjustments.entries())
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([key, value]) => `${key}:${value}`)
    .join("|");
}

function resolvePresetGeometry(
  node: ShapeNodeData,
  effectivePreset: string,
  w: number,
  h: number,
): { pathD: string; multiPaths: PresetSubPath[] | null } {
  const adjustmentKey = buildAdjustmentKey(node.adjustments);
  const cached = presetGeometryCache.get(node);
  if (
    cached &&
    cached.effectivePreset === effectivePreset &&
    cached.w === w &&
    cached.h === h &&
    cached.adjustmentKey === adjustmentKey
  ) {
    return {
      pathD: cached.pathD,
      multiPaths: cached.multiPaths,
    };
  }

  const multiPaths = getMultiPathPreset(
    effectivePreset,
    w,
    h,
    node.adjustments,
  );
  const pathD = multiPaths
    ? (multiPaths[0]?.d ?? "")
    : getPresetShapePath(effectivePreset, w, h, node.adjustments);
  presetGeometryCache.set(node, {
    effectivePreset,
    w,
    h,
    adjustmentKey,
    pathD,
    multiPaths,
  });
  return { pathD, multiPaths };
}

interface InheritedPlaceholderStyle {
  presetGeometry?: string;
  fill?: SafeXmlNode;
  line?: SafeXmlNode;
  // The template's spPr with a context for its part, so a blipFill resolves against that part's rels.
  fillSpPr?: SafeXmlNode;
  fillCtx?: RenderContext;
}

// Like PowerPoint, a placeholder without its own fill, outline or geometry shows its layout or master placeholder's.
function resolveInheritedPlaceholderStyle(
  node: ShapeNodeData,
  ctx: RenderContext,
): InheritedPlaceholderStyle | undefined {
  if (!node.placeholder) return undefined;
  const templates = findPlaceholderTemplates(
    node.placeholder,
    ctx.layout,
    ctx.master,
  );
  const sources: { spPr: SafeXmlNode; rels: Map<string, RelEntry> }[] = [];
  if (templates.layout)
    sources.push({
      spPr: templates.layout.child("spPr"),
      rels: ctx.layout.rels,
    });
  if (templates.master)
    sources.push({
      spPr: templates.master.child("spPr"),
      rels: ctx.master.rels,
    });
  if (sources.length === 0) return undefined;

  const fillSource = node.fill
    ? undefined
    : sources.find((source) => findFill(source.spPr));
  const fill = fillSource ? findFill(fillSource.spPr) : undefined;
  const line = node.line
    ? undefined
    : sources
        .map((source) => source.spPr.child("ln"))
        .find((ln) => ln.exists());

  const hasGeometry = node.presetGeometry || node.customGeometry;
  const paints = node.fill || node.line || fill || line;
  const presetGeometry =
    hasGeometry || !paints
      ? undefined
      : (sources
          .map((source) => source.spPr.child("prstGeom").attr("prst"))
          .find(Boolean) ?? "rect");

  return {
    presetGeometry,
    fill,
    line,
    fillSpPr: fillSource?.spPr,
    fillCtx: fillSource && {
      ...ctx,
      slide: { ...ctx.slide, rels: fillSource.rels },
    },
  };
}

export function renderShape(
  node: ShapeNodeData,
  ctx: RenderContext,
): HTMLElement {
  const wrapper = document.createElement("div");
  wrapper.style.position = "absolute";
  wrapper.style.left = `${node.position.x}px`;
  wrapper.style.top = `${node.position.y}px`;
  wrapper.style.width = `${node.size.w}px`;
  const inherited = resolveInheritedPlaceholderStyle(node, ctx);
  const presetGeometry = node.presetGeometry ?? inherited?.presetGeometry;
  const fill = node.fill ?? inherited?.fill;
  const line = node.line ?? inherited?.line;
  const fillCtx = inherited?.fillCtx ?? ctx;

  const presetKey = presetGeometry?.toLowerCase() ?? "";
  const outlineOnlyPresets = new Set(["arc"]);
  const presetIsLine =
    !!presetKey &&
    (presetKey === "line" ||
      presetKey === "lineinv" ||
      presetKey.startsWith("straightconnector") ||
      presetKey.startsWith("bentconnector") ||
      presetKey.startsWith("curvedconnector") ||
      outlineOnlyPresets.has(presetKey));
  const isConnectorShape = node.source.localName === "cxnSp";
  const flatExtent =
    (node.size.w > 0 && node.size.h < 1) ||
    (node.size.w < 1 && node.size.h > 0);
  const isLineLike = presetIsLine || isConnectorShape || flatExtent;
  const minH = isLineLike && node.size.h < 1 ? 1 : node.size.h;
  const minW = isLineLike && node.size.w < 1 ? 1 : node.size.w;
  wrapper.style.height = `${minH}px`;
  if (node.size.w === 0) wrapper.style.width = `${minW}px`;
  wrapper.style.overflow = "visible";
  const transforms: string[] = [];
  if (node.rotation !== 0) {
    transforms.push(`rotate(${node.rotation}deg)`);
  }
  if (node.flipH && !isLineLike) {
    transforms.push("scaleX(-1)");
  }
  if (node.flipV && !isLineLike) {
    transforms.push("scaleY(-1)");
  }
  if (transforms.length > 0) {
    wrapper.style.transform = transforms.join(" ");
  }

  const w = node.size.w;
  const h = node.size.h;
  // Presets read a zero extent as a direction, e.g. `line` draws vertical when w=0.
  const pathW = w;
  const pathH = h;

  const styleNode = node.source.child("style");
  const lnRef = styleNode.exists() ? styleNode.child("lnRef") : undefined;
  const fillRef = styleNode.exists() ? styleNode.child("fillRef") : undefined;

  let pathD = "";
  let multiPaths: PresetSubPath[] | null = null;
  if (presetGeometry) {
    // A connector's `line` runs corner to corner, not along the horizontal midline.
    let effectivePreset = presetGeometry;
    if (isConnectorShape && effectivePreset === "line") {
      effectivePreset = "straightConnector1";
    }
    const geometry = resolvePresetGeometry(node, effectivePreset, pathW, pathH);
    pathD = geometry.pathD;
    multiPaths = geometry.multiPaths;
  } else if (node.customGeometry) {
    const extNode = node.source.child("spPr").child("xfrm").child("ext");
    const sourceExtentEmu = {
      w: extNode.numAttr("cx") ?? 0,
      h: extNode.numAttr("cy") ?? 0,
    };
    pathD = renderCustomGeometry(
      node.customGeometry,
      pathW,
      pathH,
      sourceExtentEmu,
    );
  }
  if (
    !pathD &&
    isLineLike &&
    (line?.exists() ||
      (lnRef?.exists() &&
        (lnRef.numAttr("idx") ?? 0) > 0 &&
        (ctx.theme.lineStyles?.length ?? 0) >= (lnRef.numAttr("idx") ?? 0)))
  ) {
    pathD = getPresetShapePath(
      isConnectorShape ? "straightConnector1" : "line",
      pathW,
      pathH,
      undefined,
    );
  }
  if (pathD && isLineLike && (node.flipH || node.flipV)) {
    pathD = flipAbsolutePath(pathD, pathW, pathH, node.flipH, node.flipV);
  }

  const spPr = node.source.child("spPr");
  const fillSpPr = inherited?.fillSpPr ?? spPr;
  let fillCss = "";
  let gradientFillData = fill ? resolveGradientFill(fillSpPr, ctx) : null;
  if (fill && fill.exists()) {
    if (fill.localName === "solidFill") {
      const colorChild = fill.child("srgbClr").exists()
        ? fill.child("srgbClr")
        : fill.child("schemeClr").exists()
          ? fill.child("schemeClr")
          : fill.child("scrgbClr").exists()
            ? fill.child("scrgbClr")
            : fill.child("sysClr").exists()
              ? fill.child("sysClr")
              : undefined;
      if (colorChild?.exists()) fillCss = resolveColorToCss(colorChild, ctx);
    }
    if (!fillCss) fillCss = resolveFill(fillSpPr, ctx);
  }
  if (!fillCss) {
    const solidFill = fillSpPr.child("solidFill");
    if (solidFill.exists()) {
      const colorChild = solidFill.child("srgbClr").exists()
        ? solidFill.child("srgbClr")
        : solidFill.child("schemeClr").exists()
          ? solidFill.child("schemeClr")
          : solidFill.child("scrgbClr").exists()
            ? solidFill.child("scrgbClr")
            : solidFill.child("sysClr").exists()
              ? solidFill.child("sysClr")
              : undefined;
      if (colorChild?.exists()) fillCss = resolveColorToCss(colorChild, ctx);
    }
  }
  if (
    !fillCss &&
    fillRef &&
    fillRef.exists() &&
    (fillRef.numAttr("idx") ?? 0) > 0
  ) {
    const resolvedThemeFill = resolveThemeFillReference(fillRef, ctx);
    fillCss = resolvedThemeFill.fillCss;
    if (!gradientFillData)
      gradientFillData = resolvedThemeFill.gradientFillData;
  }
  // Line-like presets are stroke-only even when they carry a style fillRef.
  if (isLineLike) {
    fillCss = "";
    gradientFillData = null;
  }

  let strokeColor = "none";
  let strokeWidth = 0;
  let strokeDash = "";
  let strokeDashKind = "solid";
  let strokeLinecap = "";
  let strokeLinejoin = "";
  let gradientStroke: ReturnType<typeof resolveGradientStroke> = null;

  // An explicit <a:ln>, including <a:noFill/>, wins over the theme line from lnRef.
  const lineIsNoFill = line && line.child("noFill").exists();
  const hasExplicitLine = line && !lineIsNoFill;
  const themeLineFromLnRef =
    !hasExplicitLine &&
    !lineIsNoFill &&
    lnRef?.exists() &&
    (lnRef.numAttr("idx") ?? 0) > 0 &&
    (ctx.theme.lineStyles?.length ?? 0) >= (lnRef.numAttr("idx") ?? 0)
      ? ctx.theme.lineStyles![(lnRef.numAttr("idx") ?? 1) - 1]
      : undefined;
  let effectiveLine = hasExplicitLine ? line : themeLineFromLnRef;
  if (lineIsNoFill) effectiveLine = undefined;

  if (effectiveLine?.exists()) {
    gradientStroke = resolveGradientStroke(effectiveLine, ctx);
    if (!gradientStroke) {
      const lineStyle = resolveLineStyle(effectiveLine, ctx, lnRef);
      strokeColor = lineStyle.color;
      strokeWidth = lineStyle.width;
      strokeDash = lineStyle.dash;
      strokeDashKind = lineStyle.dashKind;
    }

    const capAttr = effectiveLine.attr("cap");
    if (capAttr === "rnd") strokeLinecap = "round";
    else if (capAttr === "sq") strokeLinecap = "square";
    else if (capAttr === "flat") strokeLinecap = "butt";

    if (effectiveLine.child("round").exists()) strokeLinejoin = "round";
    else if (effectiveLine.child("bevel").exists()) strokeLinejoin = "bevel";
    else if (effectiveLine.child("miter").exists()) strokeLinejoin = "miter";
  }
  if (lineIsNoFill) {
    strokeColor = "none";
    strokeWidth = 0;
    gradientStroke = null;
  }
  // SmartArt circularArrow is fill-only, whatever the diagram XML says.
  const isCircularArrow = presetGeometry?.toLowerCase() === "circulararrow";
  if (isCircularArrow) {
    strokeColor = "none";
    strokeWidth = 0;
    gradientStroke = null;
    if (!fillCss) {
      const solid = spPr.child("solidFill");
      if (solid.exists()) {
        const color = solid.child("srgbClr").exists()
          ? solid.child("srgbClr")
          : solid.child("schemeClr").exists()
            ? solid.child("schemeClr")
            : solid.child("scrgbClr").exists()
              ? solid.child("scrgbClr")
              : solid.child("sysClr").exists()
                ? solid.child("sysClr")
                : undefined;
        if (color?.exists()) fillCss = resolveColorToCss(color, ctx);
      }
    }
  }

  let mainSvgNs: string | null = null;
  let mainDefs: SVGDefsElement | null = null;
  let mainPath: SVGPathElement | null = null;
  let mainSvgBounds: { w: number; h: number } | null = null;
  if (pathD) {
    const svgNs = "http://www.w3.org/2000/svg";
    const svg = document.createElementNS(svgNs, "svg");
    const svgW = isLineLike ? minW : w;
    const svgH = isLineLike ? minH : h;
    svg.setAttribute("viewBox", `0 0 ${svgW} ${svgH}`);
    svg.setAttribute("width", String(svgW));
    svg.setAttribute("height", String(svgH));
    svg.style.position = "absolute";
    svg.style.left = "0";
    svg.style.top = "0";
    svg.style.overflow = "visible";

    const blipFill = fillSpPr.child("blipFill");
    const blipUrl = blipFill.exists()
      ? resolveShapeBlipUrl(blipFill, fillCtx)
      : null;

    if (blipUrl) {
      const defs = document.createElementNS(svgNs, "defs");
      const tiled = appendShapeBlipImage(
        svgNs,
        svg,
        defs,
        blipFill,
        pathD,
        { w: svgW, h: svgH },
        blipUrl,
      );
      if (tiled) ctx.asyncTasks?.push(tiled);

      const mainPathStrokeSuppressed =
        multiPaths && multiPaths[0]?.stroke === false;
      if (
        !isCircularArrow &&
        !mainPathStrokeSuppressed &&
        !gradientStroke &&
        strokeWidth > 0 &&
        strokeColor !== "none" &&
        strokeColor !== "transparent"
      ) {
        const outlinePath = document.createElementNS(svgNs, "path");
        outlinePath.setAttribute("d", pathD);
        outlinePath.setAttribute("fill", "none");
        outlinePath.setAttribute("stroke", strokeColor);
        outlinePath.setAttribute("stroke-width", String(strokeWidth));
        if (strokeLinecap)
          outlinePath.setAttribute("stroke-linecap", strokeLinecap);
        if (strokeLinejoin)
          outlinePath.setAttribute("stroke-linejoin", strokeLinejoin);
        const svgDashArray = svgDashArrayForKind(strokeDashKind, strokeWidth);
        if (svgDashArray) {
          outlinePath.setAttribute("stroke-dasharray", svgDashArray);
        } else if (strokeDash === "dashed") {
          outlinePath.setAttribute(
            "stroke-dasharray",
            `${strokeWidth * 4},${strokeWidth * 2}`,
          );
        } else if (strokeDash === "dotted") {
          outlinePath.setAttribute(
            "stroke-dasharray",
            `${strokeWidth},${strokeWidth * 2}`,
          );
        }
        svg.appendChild(outlinePath);
      }

      wrapper.appendChild(svg);
    } else {
      const defs = document.createElementNS(svgNs, "defs");

      const path = document.createElementNS(svgNs, "path");
      path.setAttribute("d", pathD);
      mainSvgNs = svgNs;
      mainDefs = defs;
      mainPath = path;
      mainSvgBounds = { w: svgW, h: svgH };
      const presetLower = presetGeometry?.toLowerCase();
      if (
        presetLower === "curveduparrow" ||
        presetLower === "curveddownarrow"
      ) {
        // Curved arrows can contain overlapping sub-contours near arrowhead roots.
        // evenodd avoids tiny anti-alias seams that appear with nonzero winding.
        path.setAttribute("fill-rule", "evenodd");
        path.setAttribute("stroke-linejoin", "round");
      } else if (presetLower === "funnel") {
        // Funnel's inset ellipse sub-path is a hole.
        path.setAttribute("fill-rule", "evenodd");
      }

      if (fillCss) {
        const pattFill = fillSpPr.child("pattFill");
        const patternFillId = pattFill.exists()
          ? appendSvgPatternFill(svgNs, defs, pattFill, ctx)
          : null;

        if (patternFillId) {
          path.setAttribute("fill", `url(#${patternFillId})`);
        } else if (gradientFillData && gradientFillData.stops.length > 0) {
          const fillGradId = `grad-fill-${++gradientIdCounter}`;

          if (
            gradientFillData.type === "radial" &&
            gradientFillData.pathType === "rect"
          ) {
            // OOXML path="rect" gradients use Chebyshev distance, giving rectangular contours,
            // but SVG radial gradients are only elliptical. Two linear gradients (H and V)
            // blended with "lighten" take the per-channel max, which gives the same contours.
            const gcx = gradientFillData.cx ?? 0.5;
            const gcy = gradientFillData.cy ?? 0.5;

            // Center-out gradients mirror each stop: N% becomes two stops at
            // (center - N%*distToEdge) and (center + N%*distToEdge) in gradient coords.
            const mirrorStops = (centerFrac: number, axis: "x" | "y") => {
              const focusedStops = getFocusedGradientStops(gradientFillData, {
                axis,
              });
              const mirrored: Array<{ offset: number; color: string }> = [];
              for (const s of focusedStops) {
                const t = s.position / 100;
                const below = centerFrac - t * centerFrac;
                const above = centerFrac + t * (1 - centerFrac);
                mirrored.push({ offset: below, color: s.color });
                mirrored.push({ offset: above, color: s.color });
              }
              mirrored.sort((a, b) => a.offset - b.offset);
              return mirrored;
            };

            const hGradId = `${fillGradId}-h`;
            const hGrad = document.createElementNS(svgNs, "linearGradient");
            hGrad.setAttribute("id", hGradId);
            hGrad.setAttribute(
              "color-interpolation",
              gradientFillData.colorInterpolation ?? "linearRGB",
            );
            hGrad.setAttribute("x1", "0%");
            hGrad.setAttribute("y1", "0%");
            hGrad.setAttribute("x2", "100%");
            hGrad.setAttribute("y2", "0%");
            for (const ms of mirrorStops(gcx, "x")) {
              const svgStop = document.createElementNS(svgNs, "stop");
              svgStop.setAttribute(
                "offset",
                `${(ms.offset * 100).toFixed(2)}%`,
              );
              svgStop.setAttribute("stop-color", ms.color);
              hGrad.appendChild(svgStop);
            }
            defs.appendChild(hGrad);

            const vGradId = `${fillGradId}-v`;
            const vGrad = document.createElementNS(svgNs, "linearGradient");
            vGrad.setAttribute("id", vGradId);
            vGrad.setAttribute(
              "color-interpolation",
              gradientFillData.colorInterpolation ?? "linearRGB",
            );
            vGrad.setAttribute("x1", "0%");
            vGrad.setAttribute("y1", "0%");
            vGrad.setAttribute("x2", "0%");
            vGrad.setAttribute("y2", "100%");
            for (const ms of mirrorStops(gcy, "y")) {
              const svgStop = document.createElementNS(svgNs, "stop");
              svgStop.setAttribute(
                "offset",
                `${(ms.offset * 100).toFixed(2)}%`,
              );
              svgStop.setAttribute("stop-color", ms.color);
              vGrad.appendChild(svgStop);
            }
            defs.appendChild(vGrad);

            const clipId = `${fillGradId}-clip`;
            const clipPath = document.createElementNS(svgNs, "clipPath");
            clipPath.setAttribute("id", clipId);
            const clipUsePath = document.createElementNS(svgNs, "path");
            clipUsePath.setAttribute("d", pathD);
            clipPath.appendChild(clipUsePath);
            defs.appendChild(clipPath);

            // Over a black backdrop, the lighten blend leaves max(H, V) per channel.
            const blendGroup = document.createElementNS(svgNs, "g");
            blendGroup.setAttribute("clip-path", `url(#${clipId})`);
            blendGroup.setAttribute("style", "isolation: isolate");

            const bgRect = document.createElementNS(svgNs, "rect");
            bgRect.setAttribute("width", "100%");
            bgRect.setAttribute("height", "100%");
            bgRect.setAttribute("fill", "black");
            blendGroup.appendChild(bgRect);

            const hPath = document.createElementNS(svgNs, "path");
            hPath.setAttribute("d", pathD);
            hPath.setAttribute("fill", `url(#${hGradId})`);
            hPath.setAttribute("style", "mix-blend-mode: lighten");
            blendGroup.appendChild(hPath);

            const vPath = document.createElementNS(svgNs, "path");
            vPath.setAttribute("d", pathD);
            vPath.setAttribute("fill", `url(#${vGradId})`);
            vPath.setAttribute("style", "mix-blend-mode: lighten");
            blendGroup.appendChild(vPath);

            // The blend group paints the fill and is inserted before this path later.
            path.setAttribute("fill", "none");
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            (path as any).__rectBlendGroup = blendGroup;
          } else if (gradientFillData.type === "radial") {
            const radialGrad = document.createElementNS(
              svgNs,
              "radialGradient",
            );
            radialGrad.setAttribute("id", fillGradId);
            radialGrad.setAttribute(
              "color-interpolation",
              gradientFillData.colorInterpolation ?? "linearRGB",
            );
            radialGrad.setAttribute("gradientUnits", "userSpaceOnUse");
            const gcx = gradientFillData.cx ?? 0.5;
            const gcy = gradientFillData.cy ?? 0.5;
            radialGrad.setAttribute("cx", String(gcx * svgW));
            radialGrad.setAttribute("cy", String(gcy * svgH));
            // path="circle" and "shape" gradients reach the farthest corner.
            const maxDx = Math.max(gcx, 1 - gcx);
            const maxDy = Math.max(gcy, 1 - gcy);
            radialGrad.setAttribute(
              "r",
              String(Math.hypot(maxDx * svgW, maxDy * svgH)),
            );
            for (const stop of getFocusedGradientStops(gradientFillData, {
              width: svgW,
              height: svgH,
            })) {
              const svgStop = document.createElementNS(svgNs, "stop");
              svgStop.setAttribute("offset", `${stop.position}%`);
              svgStop.setAttribute("stop-color", stop.color);
              radialGrad.appendChild(svgStop);
            }
            defs.appendChild(radialGrad);
          } else {
            const linearGrad = document.createElementNS(
              svgNs,
              "linearGradient",
            );
            linearGrad.setAttribute("id", fillGradId);
            linearGrad.setAttribute(
              "color-interpolation",
              gradientFillData.colorInterpolation ?? "linearRGB",
            );
            linearGrad.setAttribute("gradientUnits", "userSpaceOnUse");
            const coords = angleToSvgGradientCoords(gradientFillData.angle);
            linearGrad.setAttribute(
              "x1",
              String((parseFloat(coords.x1) / 100) * svgW),
            );
            linearGrad.setAttribute(
              "y1",
              String((parseFloat(coords.y1) / 100) * svgH),
            );
            linearGrad.setAttribute(
              "x2",
              String((parseFloat(coords.x2) / 100) * svgW),
            );
            linearGrad.setAttribute(
              "y2",
              String((parseFloat(coords.y2) / 100) * svgH),
            );
            for (const stop of gradientFillData.stops) {
              const svgStop = document.createElementNS(svgNs, "stop");
              svgStop.setAttribute("offset", `${stop.position}%`);
              svgStop.setAttribute("stop-color", stop.color);
              linearGrad.appendChild(svgStop);
            }
            defs.appendChild(linearGrad);
          }

          if (
            !(
              gradientFillData.type === "radial" &&
              gradientFillData.pathType === "rect"
            )
          ) {
            path.setAttribute("fill", `url(#${fillGradId})`);
          }
        } else if (fillCss === "transparent") {
          path.setAttribute("fill", "none");
        } else if (fillCss.includes("gradient")) {
          wrapper.style.background = fillCss;
          path.setAttribute("fill", "transparent");
        } else {
          path.setAttribute("fill", fillCss);
        }
      } else {
        path.setAttribute("fill", "none");
      }
      if (isCircularArrow) {
        if (!fillCss || fillCss === "none" || fillCss === "transparent") {
          const colorTags = [
            "srgbClr",
            "schemeClr",
            "scrgbClr",
            "sysClr",
            "hslClr",
            "prstClr",
          ];
          let fallbackFill = "";
          const solid = spPr.child("solidFill");
          if (solid.exists()) {
            for (const child of solid.allChildren()) {
              if (colorTags.includes(child.localName)) {
                fallbackFill = resolveColorToCss(child, ctx);
                break;
              }
            }
          }
          if (!fallbackFill && fill?.exists()) {
            for (const child of fill.allChildren()) {
              if (colorTags.includes(child.localName)) {
                fallbackFill = resolveColorToCss(child, ctx);
                break;
              }
            }
          }
          if (fallbackFill) path.setAttribute("fill", fallbackFill);
        }
        path.setAttribute("stroke", "none");
      }

      // Resolved before the stroke so connectors can get a minimum width.
      let effectiveHeadEnd = node.headEnd;
      let effectiveTailEnd = node.tailEnd;
      if ((!effectiveHeadEnd || !effectiveTailEnd) && effectiveLine?.exists()) {
        const fromLn = getLineEndsFromLn(effectiveLine);
        if (!effectiveHeadEnd && fromLn.headEnd)
          effectiveHeadEnd = fromLn.headEnd;
        if (!effectiveTailEnd && fromLn.tailEnd)
          effectiveTailEnd = fromLn.tailEnd;
      }
      // Each arrowhead takes the color of the gradient end it sits on.
      const gradStartColor = gradientStroke
        ? getGradientMarkerColor(gradientStroke.stops, "start", "black")
        : strokeColor;
      const gradEndColor = gradientStroke
        ? getGradientMarkerColor(gradientStroke.stops, "end", gradStartColor)
        : strokeColor;
      let effectiveStrokeWidth = gradientStroke
        ? gradientStroke.width
        : strokeWidth;
      if (
        isLineLike &&
        (effectiveHeadEnd || effectiveTailEnd) &&
        effectiveStrokeWidth <= 0
      ) {
        effectiveStrokeWidth = 1;
      }
      const effectiveStrokeLinecap =
        isLineLike && (effectiveHeadEnd || effectiveTailEnd)
          ? "butt"
          : strokeLinecap;
      if (isLineLike && effectiveHeadEnd && effectiveStrokeWidth > 0) {
        const headInset = getHeadEndStartInset(
          effectiveHeadEnd,
          effectiveStrokeWidth,
        );
        if (headInset > 0) {
          pathD = insetPathStart(pathD, headInset);
          path.setAttribute("d", pathD);
        }
      }
      if (isLineLike && effectiveTailEnd && effectiveStrokeWidth > 0) {
        const tailInset = getTailEndEndInset(
          effectiveTailEnd,
          effectiveStrokeWidth,
        );
        if (tailInset > 0) {
          pathD = insetPathEnd(pathD, tailInset);
          path.setAttribute("d", pathD);
        }
      }

      // Callout presets stroke their leader line and accent bar as separate sub-paths, not the main path.
      const mainPathStrokeSuppressed =
        multiPaths && multiPaths[0]?.stroke === false;
      if (
        !isCircularArrow &&
        !mainPathStrokeSuppressed &&
        gradientStroke &&
        gradientStroke.stops.length > 0
      ) {
        // userSpaceOnUse, not objectBoundingBox: a straight line has a zero-width or
        // zero-height bounding box, which makes objectBoundingBox gradients invisible.
        const gradId = `grad-stroke-${++gradientIdCounter}`;
        const linearGrad = document.createElementNS(svgNs, "linearGradient");
        linearGrad.setAttribute("id", gradId);
        linearGrad.setAttribute(
          "color-interpolation",
          gradientStroke.colorInterpolation ?? "linearRGB",
        );
        linearGrad.setAttribute("gradientUnits", "userSpaceOnUse");

        if (isLineLike || svgW <= 1 || svgH <= 1) {
          // Straight connectors may have a zero-size bbox on one axis, so the
          // long axis avoids degenerate gradient coordinates in user space.
          const rad = (gradientStroke.angle * Math.PI) / 180;
          const cos = Math.cos(rad);
          const sin = Math.sin(rad);
          const cx = svgW / 2;
          const cy = svgH / 2;
          const halfLen = Math.max(svgW, svgH) / 2;
          linearGrad.setAttribute("x1", String(cx - halfLen * cos));
          linearGrad.setAttribute("y1", String(cy - halfLen * sin));
          linearGrad.setAttribute("x2", String(cx + halfLen * cos));
          linearGrad.setAttribute("y2", String(cy + halfLen * sin));
        } else {
          const coords = angleToSvgGradientCoords(gradientStroke.angle);
          linearGrad.setAttribute(
            "x1",
            String((parseFloat(coords.x1) / 100) * svgW),
          );
          linearGrad.setAttribute(
            "y1",
            String((parseFloat(coords.y1) / 100) * svgH),
          );
          linearGrad.setAttribute(
            "x2",
            String((parseFloat(coords.x2) / 100) * svgW),
          );
          linearGrad.setAttribute(
            "y2",
            String((parseFloat(coords.y2) / 100) * svgH),
          );
        }

        for (const stop of gradientStroke.stops) {
          const svgStop = document.createElementNS(svgNs, "stop");
          svgStop.setAttribute("offset", `${stop.position}%`);
          svgStop.setAttribute("stop-color", stop.color);
          linearGrad.appendChild(svgStop);
        }

        defs.appendChild(linearGrad);

        const strokeW =
          isLineLike || svgW <= 1 || svgH <= 1
            ? Math.max(gradientStroke.width, 1)
            : gradientStroke.width;
        path.setAttribute("stroke", `url(#${gradId})`);
        path.setAttribute("stroke-width", String(strokeW));
        if (effectiveStrokeLinecap)
          path.setAttribute("stroke-linecap", effectiveStrokeLinecap);
        if (strokeLinejoin)
          path.setAttribute("stroke-linejoin", strokeLinejoin);
      } else if (
        !isCircularArrow &&
        !mainPathStrokeSuppressed &&
        effectiveStrokeWidth > 0 &&
        strokeColor !== "transparent"
      ) {
        path.setAttribute("stroke", strokeColor);
        path.setAttribute("stroke-width", String(effectiveStrokeWidth));
        if (effectiveStrokeLinecap)
          path.setAttribute("stroke-linecap", effectiveStrokeLinecap);
        if (strokeLinejoin)
          path.setAttribute("stroke-linejoin", strokeLinejoin);
        const svgDashArray = svgDashArrayForKind(
          strokeDashKind,
          effectiveStrokeWidth,
        );
        if (svgDashArray) {
          path.setAttribute("stroke-dasharray", svgDashArray);
        } else if (strokeDash === "dashed") {
          path.setAttribute(
            "stroke-dasharray",
            `${effectiveStrokeWidth * 4},${effectiveStrokeWidth * 2}`,
          );
        } else if (strokeDash === "dotted") {
          path.setAttribute(
            "stroke-dasharray",
            `${effectiveStrokeWidth},${effectiveStrokeWidth * 2}`,
          );
        }
      } else {
        path.setAttribute("stroke", "none");
      }

      if (effectiveStrokeWidth > 0 && (effectiveHeadEnd || effectiveTailEnd)) {
        if (effectiveHeadEnd) {
          const marker = createArrowMarker(
            svgNs,
            effectiveHeadEnd,
            gradStartColor,
            effectiveStrokeWidth,
            true,
          );
          if (marker) {
            defs.appendChild(marker);
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            path.setAttribute(
              "marker-start",
              `url(#${(marker as any)._markerId})`,
            );
          }
        }

        if (effectiveTailEnd) {
          const marker = createArrowMarker(
            svgNs,
            effectiveTailEnd,
            gradEndColor,
            effectiveStrokeWidth,
            false,
          );
          if (marker) {
            defs.appendChild(marker);
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            path.setAttribute(
              "marker-end",
              `url(#${(marker as any)._markerId})`,
            );
          }
        }
      }

      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      if ((path as any).__rectBlendGroup) {
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        svg.appendChild((path as any).__rectBlendGroup);
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        delete (path as any).__rectBlendGroup;
      }

      svg.appendChild(path);

      if (blipFill.exists() && ctx.presentation.mediaResolver) {
        const task = resolveShapeBlipUrlAsync(blipFill, fillCtx)
          .then((lazyBlipUrl) => {
            if (!lazyBlipUrl) return;
            return appendShapeBlipImage(
              svgNs,
              svg,
              defs,
              blipFill,
              pathD,
              { w: svgW, h: svgH },
              lazyBlipUrl,
              path,
            );
          })
          .catch(() => {
            // The fallback fill/stroke stays when lazy media cannot be decoded.
          });
        ctx.asyncTasks?.push(task);
        if (!ctx.asyncTasks) void task;
      }

      if (multiPaths && multiPaths.length > 1) {
        const mainPathFill = path.getAttribute("fill") ?? "";
        const presetLower = presetGeometry?.toLowerCase() ?? "";
        const shadingBaseFill =
          mainPathFill && !mainPathFill.startsWith("url(")
            ? mainPathFill
            : fillRef?.exists()
              ? resolveColorToCss(fillRef, ctx)
              : (gradientFillData?.stops[0]?.color ?? fillCss);
        const baseRgb = parseCssColorToRgb(shadingBaseFill);
        const appendTintedGradientFill = (
          amount: number,
          target: { r: number; g: number; b: number },
        ): string | undefined => {
          if (
            gradientFillData?.type !== "linear" ||
            gradientFillData.stops.length === 0
          )
            return undefined;
          const gradId = `grad-fill-detail-${++gradientIdCounter}`;
          const linearGrad = document.createElementNS(svgNs, "linearGradient");
          linearGrad.setAttribute("id", gradId);
          linearGrad.setAttribute("gradientUnits", "userSpaceOnUse");
          linearGrad.setAttribute(
            "color-interpolation",
            gradientFillData.colorInterpolation ?? "sRGB",
          );
          const coords = angleToSvgGradientCoords(gradientFillData.angle);
          linearGrad.setAttribute(
            "x1",
            String((parseFloat(coords.x1) / 100) * svgW),
          );
          linearGrad.setAttribute(
            "y1",
            String((parseFloat(coords.y1) / 100) * svgH),
          );
          linearGrad.setAttribute(
            "x2",
            String((parseFloat(coords.x2) / 100) * svgW),
          );
          linearGrad.setAttribute(
            "y2",
            String((parseFloat(coords.y2) / 100) * svgH),
          );
          for (const stop of gradientFillData.stops) {
            const svgStop = document.createElementNS(svgNs, "stop");
            svgStop.setAttribute("offset", `${stop.position}%`);
            const stopRgb = parseCssColorToRgb(stop.color);
            svgStop.setAttribute(
              "stop-color",
              stopRgb ? mixRgb(stopRgb, target, amount) : stop.color,
            );
            linearGrad.appendChild(svgStop);
          }
          defs.appendChild(linearGrad);
          return `url(#${gradId})`;
        };
        // The first sub-path is the main path.
        for (let pi = 1; pi < multiPaths.length; pi++) {
          const sp = multiPaths[pi];
          const extraPath = document.createElementNS(svgNs, "path");
          extraPath.setAttribute("d", sp.d);
          if (sp.fill === "none") {
            extraPath.setAttribute("fill", "none");
          } else if (sp.fill === "darkenLess") {
            extraPath.setAttribute(
              "fill",
              appendTintedGradientFill(0.15, { r: 0, g: 0, b: 0 }) ||
                (baseRgb
                  ? mixRgb(baseRgb, { r: 0, g: 0, b: 0 }, 0.15)
                  : faceShades.darkenLess),
            );
          } else if (sp.fill === "darken") {
            extraPath.setAttribute(
              "fill",
              appendTintedGradientFill(0.3, { r: 0, g: 0, b: 0 }) ||
                (baseRgb
                  ? mixRgb(baseRgb, { r: 0, g: 0, b: 0 }, 0.3)
                  : faceShades.darken),
            );
          } else if (sp.fill === "lightenLess") {
            extraPath.setAttribute(
              "fill",
              appendTintedGradientFill(0.18, { r: 255, g: 255, b: 255 }) ||
                (baseRgb
                  ? mixRgb(baseRgb, { r: 255, g: 255, b: 255 }, 0.18)
                  : faceShades.lightenLess),
            );
          } else if (sp.fill === "lighten") {
            let canHighlight: string | undefined;
            if (
              presetLower === "can" &&
              gradientFillData?.type === "linear" &&
              gradientFillData.stops.length > 0
            ) {
              const faceGradId = `grad-fill-face-${++gradientIdCounter}`;
              const faceGrad = document.createElementNS(
                svgNs,
                "linearGradient",
              );
              faceGrad.setAttribute("id", faceGradId);
              faceGrad.setAttribute("gradientUnits", "userSpaceOnUse");
              faceGrad.setAttribute("color-interpolation", "sRGB");
              const coords = angleToSvgGradientCoords(gradientFillData.angle);
              faceGrad.setAttribute(
                "x1",
                String((parseFloat(coords.x1) / 100) * svgW),
              );
              faceGrad.setAttribute(
                "y1",
                String((parseFloat(coords.y1) / 100) * svgH),
              );
              faceGrad.setAttribute(
                "x2",
                String((parseFloat(coords.x2) / 100) * svgW),
              );
              faceGrad.setAttribute(
                "y2",
                String((parseFloat(coords.y2) / 100) * svgH),
              );
              for (const stop of gradientFillData.stops) {
                const svgStop = document.createElementNS(svgNs, "stop");
                svgStop.setAttribute("offset", `${stop.position}%`);
                svgStop.setAttribute(
                  "stop-color",
                  applyTint(stop.color, 65000),
                );
                faceGrad.appendChild(svgStop);
              }
              defs.appendChild(faceGrad);
              canHighlight = `url(#${faceGradId})`;
            } else if (
              presetLower === "can" &&
              mainPathFill.startsWith("url(")
            ) {
              canHighlight = mainPathFill;
            }
            const gradientHighlight =
              presetLower === "can"
                ? undefined
                : appendTintedGradientFill(0.3, { r: 255, g: 255, b: 255 });
            extraPath.setAttribute(
              "fill",
              canHighlight ||
                gradientHighlight ||
                (baseRgb
                  ? mixRgb(baseRgb, { r: 255, g: 255, b: 255 }, 0.3)
                  : faceShades.lighten),
            );
          } else {
            extraPath.setAttribute("fill", mainPathFill || "none");
          }
          if (
            sp.stroke &&
            effectiveStrokeWidth > 0 &&
            strokeColor !== "transparent"
          ) {
            extraPath.setAttribute("stroke", strokeColor);
            const isBorderCalloutLeader =
              presetGeometry?.toLowerCase() === "bordercallout1" &&
              sp.fill === "none";
            const scaledStrokeWidth =
              sp.strokeWidthScale &&
              Number.isFinite(sp.strokeWidthScale) &&
              sp.strokeWidthScale > 0
                ? effectiveStrokeWidth * sp.strokeWidthScale
                : effectiveStrokeWidth;
            const extraStrokeWidth = isBorderCalloutLeader
              ? Math.max(scaledStrokeWidth, 2.4)
              : scaledStrokeWidth;
            extraPath.setAttribute("stroke-width", String(extraStrokeWidth));
            if (isBorderCalloutLeader)
              extraPath.setAttribute("stroke-linecap", "round");
            if (
              sp.maskToMainOutlineBandScale &&
              sp.maskToMainOutlineBandScale > 0 &&
              sp.maskToMainOutlineBandScale < 1
            ) {
              const maskId = `shape-detail-band-mask-${++gradientIdCounter}`;
              const mask = document.createElementNS(svgNs, "mask");
              mask.setAttribute("id", maskId);
              mask.setAttribute("maskUnits", "userSpaceOnUse");
              mask.setAttribute("maskContentUnits", "userSpaceOnUse");
              const maskBg = document.createElementNS(svgNs, "rect");
              maskBg.setAttribute("x", "0");
              maskBg.setAttribute("y", "0");
              maskBg.setAttribute("width", String(svgW));
              maskBg.setAttribute("height", String(svgH));
              maskBg.setAttribute("fill", "black");
              mask.appendChild(maskBg);

              const outerPath = document.createElementNS(svgNs, "path");
              outerPath.setAttribute("d", pathD);
              outerPath.setAttribute("fill", "white");
              outerPath.setAttribute("stroke", "none");
              mask.appendChild(outerPath);

              const insetScale = sp.maskToMainOutlineBandScale;
              const insetPath = document.createElementNS(svgNs, "path");
              insetPath.setAttribute("d", pathD);
              insetPath.setAttribute("fill", "black");
              insetPath.setAttribute("stroke", "none");
              const tx = (svgW * (1 - insetScale)) / 2;
              const ty = (svgH * (1 - insetScale)) / 2;
              insetPath.setAttribute(
                "transform",
                `translate(${tx} ${ty}) scale(${insetScale})`,
              );
              mask.appendChild(insetPath);

              defs.appendChild(mask);
              extraPath.setAttribute("mask", `url(#${maskId})`);
            } else if (sp.maskToMainOutline) {
              const maskId = `shape-detail-mask-${++gradientIdCounter}`;
              const mask = document.createElementNS(svgNs, "mask");
              mask.setAttribute("id", maskId);
              mask.setAttribute("maskUnits", "userSpaceOnUse");
              mask.setAttribute("maskContentUnits", "userSpaceOnUse");
              const maskBg = document.createElementNS(svgNs, "rect");
              maskBg.setAttribute("x", "0");
              maskBg.setAttribute("y", "0");
              maskBg.setAttribute("width", String(svgW));
              maskBg.setAttribute("height", String(svgH));
              maskBg.setAttribute("fill", "black");
              mask.appendChild(maskBg);
              const maskPath = document.createElementNS(svgNs, "path");
              maskPath.setAttribute("d", pathD);
              maskPath.setAttribute("fill", "none");
              maskPath.setAttribute("stroke", "white");
              const maskStrokeWidth = Math.max(
                extraStrokeWidth *
                  (sp.maskStrokeScale && sp.maskStrokeScale > 0
                    ? sp.maskStrokeScale
                    : 3),
                extraStrokeWidth,
              );
              maskPath.setAttribute("stroke-width", String(maskStrokeWidth));
              maskPath.setAttribute("stroke-linecap", "round");
              maskPath.setAttribute("stroke-linejoin", "round");
              mask.appendChild(maskPath);
              defs.appendChild(mask);
              extraPath.setAttribute("mask", `url(#${maskId})`);
            }
          } else if (sp.stroke && !lineIsNoFill) {
            // A detail line in the fill color would vanish.
            const detailStroke = baseRgb
              ? mixRgb(baseRgb, { r: 0, g: 0, b: 0 }, 0.55)
              : "#666666";
            extraPath.setAttribute("stroke", detailStroke);
            extraPath.setAttribute("stroke-width", "1");
          } else {
            extraPath.setAttribute("stroke", "none");
          }
          svg.appendChild(extraPath);
        }
      }

      // Some multi-path detail rendering adds masks/gradients after the initial defs population.
      if (defs.children.length > 0 && !defs.parentNode) {
        svg.insertBefore(defs, svg.firstChild);
      }

      if (isCircularArrow) {
        path.setAttribute("stroke", "none");
        path.removeAttribute("stroke-width");
        path.removeAttribute("marker-start");
        path.removeAttribute("marker-end");
      }

      // Multi-path action buttons already draw the icon in their darken sub-paths.
      if (presetGeometry && !multiPaths) {
        const iconD = getActionButtonIconPath(presetGeometry, pathW, pathH);
        if (iconD) {
          const iconPath = document.createElementNS(svgNs, "path");
          iconPath.setAttribute("d", iconD);
          // PowerPoint draws action button icons in a 50% shade of the fill.
          let iconFill = "#333333";
          if (fillCss && fillCss !== "transparent" && fillCss !== "none") {
            const m = fillCss.match(
              /^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i,
            );
            if (m) {
              const r = parseInt(m[1], 16);
              const g = parseInt(m[2], 16);
              const b = parseInt(m[3], 16);
              iconFill = rgbToHex(
                Math.round(r * 0.5),
                Math.round(g * 0.5),
                Math.round(b * 0.5),
              );
            }
          }
          iconPath.setAttribute("fill", iconFill);
          iconPath.setAttribute("stroke", "none");
          svg.appendChild(iconPath);
        }
      }

      wrapper.appendChild(svg);
    }
  } else if (fillCss && fillCss !== "transparent") {
    if (fillCss.includes("gradient")) {
      wrapper.style.background = fillCss;
    } else {
      wrapper.style.backgroundColor = fillCss;
    }
  }

  // Decorative shapes with an empty txBody get no text overlay, except in editable
  // decks (retained package), where inline editing needs the container: a cleared
  // text box, or a plain shape you can click and type into like PowerPoint.
  if (
    node.textBody &&
    node.textBody.paragraphs.length > 0 &&
    (hasVisibleText(node.textBody) ||
      ctx.presentation.sourcePackage !== undefined)
  ) {
    const warpedText = renderWarpedTextBody(node, ctx);
    if (warpedText) {
      wrapper.appendChild(warpedText);
    } else {
      const textContainer = document.createElement("div");
      textContainer.style.position = "absolute";
      if (node.textBoxBounds) {
        textContainer.style.left = `${node.textBoxBounds.x}px`;
        textContainer.style.top = `${node.textBoxBounds.y}px`;
        textContainer.style.width = `${node.textBoxBounds.w}px`;
        textContainer.style.height = `${node.textBoxBounds.h}px`;
      } else {
        textContainer.style.left = "0";
        textContainer.style.top = "0";
        textContainer.style.width = "100%";
        textContainer.style.height = "100%";
      }
      textContainer.style.display = "flex";
      textContainer.style.flexDirection = "column";
      textContainer.style.boxSizing = "border-box";
      const spAutoFit = getEffectiveBodyPrChild(node.textBody, "spAutoFit");
      const hasSpAutoFit = spAutoFit?.exists();
      const normAutofit = getEffectiveBodyPrChild(node.textBody, "normAutofit");
      const hasNormAutofit = normAutofit?.exists();
      const noAutofit = getEffectiveBodyPrChild(node.textBody, "noAutofit");
      const hasNoAutofit = noAutofit?.exists();
      const bodyPr = node.textBody.bodyProperties;
      const fallbackBp = node.textBody.layoutBodyProperties;
      const textWrap =
        (bodyPr ? bodyPr.attr("wrap") : undefined) ??
        (fallbackBp ? fallbackBp.attr("wrap") : undefined);
      const horzOverflow =
        (bodyPr ? bodyPr.attr("horzOverflow") : undefined) ??
        (fallbackBp ? fallbackBp.attr("horzOverflow") : undefined);
      const vertOverflow =
        (bodyPr ? bodyPr.attr("vertOverflow") : undefined) ??
        (fallbackBp ? fallbackBp.attr("vertOverflow") : undefined);
      const spAutoFitAllowsHorizontalOverflow =
        hasSpAutoFit && !hasNormAutofit && horzOverflow === "overflow";
      const spAutoFitAllowsVerticalOverflow =
        hasSpAutoFit && !hasNormAutofit && vertOverflow === "overflow";
      const usesImplicitSingleLineFit =
        !hasSpAutoFit &&
        !hasNormAutofit &&
        !hasNoAutofit &&
        isSingleLineTextBody(node.textBody) &&
        !hasBulletParagraph(node.textBody) &&
        (textWrap === "none" ||
          (textWrap === undefined &&
            isShortImplicitSingleLineLabel(node.textBody)));
      const usesNoAutofitSingleLineTitleFit =
        hasNoAutofit &&
        isTitlePlaceholder(node.placeholder) &&
        isSingleLineTextBody(node.textBody);
      textContainer.style.overflowX = "visible";
      // PowerPoint lets text overflow the shape; noAutofit doesn't clip.
      textContainer.style.overflowY = "visible";

      let needsDynamicAutofit = false;
      if (hasNormAutofit && normAutofit) {
        // renderTextBody already applies normAutofit@fontScale to font sizes; the
        // container transform is reserved for additional browser-measured shrink.
        needsDynamicAutofit = true;
      }
      // spAutoFit asks PowerPoint to grow the shape, but the absolutely positioned
      // shape cannot resize here, so bounded scaling keeps text from bleeding
      // into neighboring nodes.
      if (hasSpAutoFit && !hasNormAutofit) {
        if (!spAutoFitAllowsVerticalOverflow) {
          textContainer.style.overflowY = "hidden";
        }
        needsDynamicAutofit =
          !spAutoFitAllowsHorizontalOverflow ||
          !spAutoFitAllowsVerticalOverflow;
      }
      // Without a serialized autofit mode, PowerPoint still keeps single-line labels within the shape.
      if (usesImplicitSingleLineFit) {
        textContainer.style.overflowY = "hidden";
        needsDynamicAutofit = true;
      }
      // Office titles often inherit noAutofit yet are one line tall; browser font
      // fallback can wrap them, so they shrink only when wrapping would overflow.
      if (usesNoAutofitSingleLineTitleFit) {
        needsDynamicAutofit = true;
      }

      let isVerticalText = false;
      let textAnchor: string | null | undefined;
      const isSingleLineSpAutoFit =
        !!hasSpAutoFit &&
        !hasNormAutofit &&
        isSingleLineTextBody(node.textBody);
      const hasCenteredParagraphs = hasExplicitCenteredParagraph(node.textBody);

      {
        if (bodyPr) {
          if (textWrap === "none") {
            textContainer.style.whiteSpace = "nowrap";
          }
        }

        const ownAnchor = bodyPr ? bodyPr.attr("anchor") : undefined;
        const fallbackAnchor = fallbackBp
          ? fallbackBp.attr("anchor")
          : undefined;
        const anchor = ownAnchor || fallbackAnchor;
        const hasExplicitTextAnchor =
          ownAnchor !== undefined || fallbackAnchor !== undefined;
        textAnchor = anchor;
        const vert =
          (bodyPr ? bodyPr.attr("vert") : null) ||
          (fallbackBp ? fallbackBp.attr("vert") : null);
        if (anchor === "t") {
          textContainer.style.justifyContent = "flex-start";
        } else if (anchor === "ctr") {
          textContainer.style.justifyContent = "center";
        } else if (anchor === "b") {
          textContainer.style.justifyContent = "flex-end";
        } else {
          textContainer.style.justifyContent = "flex-start";
        }

        const lIns =
          (bodyPr ? bodyPr.numAttr("lIns") : undefined) ??
          (fallbackBp ? fallbackBp.numAttr("lIns") : undefined);
        const tIns =
          (bodyPr ? bodyPr.numAttr("tIns") : undefined) ??
          (fallbackBp ? fallbackBp.numAttr("tIns") : undefined);
        const rIns =
          (bodyPr ? bodyPr.numAttr("rIns") : undefined) ??
          (fallbackBp ? fallbackBp.numAttr("rIns") : undefined);
        const bIns =
          (bodyPr ? bodyPr.numAttr("bIns") : undefined) ??
          (fallbackBp ? fallbackBp.numAttr("bIns") : undefined);

        // OOXML default insets: 0.1 inch left and right, 0.05 inch top and bottom.
        const leftPad = lIns !== undefined ? emuToPx(lIns) : emuToPx(91440);
        const topPad = tIns !== undefined ? emuToPx(tIns) : emuToPx(45720);
        const rightPad = rIns !== undefined ? emuToPx(rIns) : emuToPx(91440);
        const bottomPad = bIns !== undefined ? emuToPx(bIns) : emuToPx(45720);
        const textBoxHeight = node.textBoxBounds?.h ?? node.size.h;
        const collapseVerticalInsets =
          usesImplicitSingleLineFit &&
          !vert &&
          anchor === "ctr" &&
          textBoxHeight > 0 &&
          topPad + bottomPad >= textBoxHeight;
        const effectiveTopPad = collapseVerticalInsets ? 0 : topPad;
        const effectiveBottomPad = collapseVerticalInsets ? 0 : bottomPad;

        textContainer.style.paddingLeft = `${leftPad}px`;
        textContainer.style.paddingTop = `${effectiveTopPad}px`;
        textContainer.style.paddingRight = `${rightPad}px`;
        textContainer.style.paddingBottom = `${effectiveBottomPad}px`;

        if (vert === "eaVert") {
          applyVerticalTextFlow(textContainer, textAnchor);
          isVerticalText = true;
        } else if (vert === "wordArtVert") {
          applyVerticalTextFlow(textContainer, textAnchor, true, "vertical-lr");
          isVerticalText = true;
        } else if (vert === "vert") {
          applyVerticalTextFlow(textContainer, textAnchor);
          isVerticalText = true;
        } else if (vert === "vert270") {
          applyVerticalTextFlow(textContainer, textAnchor);
          appendTransform(textContainer, "rotate(180deg)");
          isVerticalText = true;
        }

        if (
          isSingleLineSpAutoFit &&
          !hasExplicitTextAnchor &&
          !isVerticalText &&
          hasCenteredParagraphs
        ) {
          textContainer.style.justifyContent = "center";
        }
      }

      // Diagram text can carry its own txXfrm rotation.
      if (node.textBoxBounds?.rotation && node.textBoxBounds.rotation !== 0) {
        appendTransform(
          textContainer,
          `rotate(${node.textBoxBounds.rotation}deg)`,
        );
        textContainer.style.transformOrigin = "center center";
      }

      // PowerPoint counters the text's horizontal axis for flipped shapes. With flipH this
      // keeps text readable; with flipV it produces the 180-degree upside-down text Office shows.
      if (node.flipH || node.flipV) {
        const existing = textContainer.style.transform || "";
        textContainer.style.transform = `${existing} scaleX(-1)`.trim();
      }

      // SmartArt diagram shapes set text color through the style's fontRef
      // (dsp:style > a:fontRef > a:schemeClr).
      let fontRefColor: string | undefined;
      const shapeStyle = node.source.child("style");
      if (shapeStyle.exists()) {
        const fontRef = shapeStyle.child("fontRef");
        if (fontRef.exists() && fontRef.allChildren().length > 0) {
          fontRefColor = resolveColorToCss(fontRef, ctx);
        }
      }

      const textOptions =
        fontRefColor || isVerticalText || (hasSpAutoFit && !hasNormAutofit)
          ? {
              ...(fontRefColor ? { fontRefColor } : {}),
              ...(isVerticalText ? { isVerticalText } : {}),
              ...(hasSpAutoFit && !hasNormAutofit
                ? {
                    trimOuterParagraphSpacing: true,
                    ...(isSingleLineSpAutoFit &&
                    !ctx.isMeasuring &&
                    !isVerticalText &&
                    (textWrap === "none" || hasCenteredParagraphs)
                      ? {
                          compactSingleLineSpacing: true,
                          defaultLineHeight: "1",
                        }
                      : {}),
                  }
                : {}),
            }
          : undefined;

      renderTextBody(
        node.textBody,
        node.placeholder,
        ctx,
        textContainer,
        textOptions,
      );
      wrapper.appendChild(textContainer);

      if (needsDynamicAutofit && !ctx.thumbnail) {
        const baseTransform = textContainer.style.transform;
        const baseTransformOrigin = textContainer.style.transformOrigin;
        const baseWidth = textContainer.style.width;
        const baseHeight = textContainer.style.height;
        const baseWhiteSpace = textContainer.style.whiteSpace;
        const baseOverflowY = textContainer.style.overflowY;

        let waitForReattach = (): void => undefined;

        let wasConnected = false;
        let savedWrapperVisibility = "";
        let measurementRoot: HTMLElement = document.body;
        let savedJC = "";
        let savedWhiteSpace = "";
        let containerW = 0;
        let containerH = 0;
        let wrappedContentH = 0;
        let contentW = 0;
        let contentH = 0;
        let wrappedWidthFits = false;
        let wrappedHeightFits = false;
        let hasToleratedVerticalMetricOverhang: boolean | undefined = false;
        let hasIgnoredImplicitSingleLineVerticalOverflow = false;
        let shouldMeasureUnwrappedWidth: boolean | undefined = false;
        let measuredUnwrappedWidth = false;

        const autofit: AutofitJob = {
          prepare: () => {
            // Measuring relocates the wrapper, which is only safe while it has no parent.
            // A deferred pass may find its slide detached or hidden for minutes (an off-screen
            // thumbnail keeps its DOM), where relocating would delete the shape for good
            // and measuring in place reads zero, so it waits for the slide to come back.
            if (wrapper.parentNode && !isMeasurable()) {
              waitForReattach();
              return false;
            }

            textContainer.style.transform = baseTransform;
            textContainer.style.transformOrigin = baseTransformOrigin;
            textContainer.style.width = baseWidth;
            textContainer.style.height = baseHeight;
            textContainer.style.whiteSpace = baseWhiteSpace;
            textContainer.style.overflowY = baseOverflowY;

            wasConnected = wrapper.isConnected;
            savedWrapperVisibility = wrapper.style.visibility;
            measurementRoot = ctx.measurementRoot?.isConnected
              ? ctx.measurementRoot
              : document.body;
            if (!wasConnected) {
              wrapper.style.visibility = "hidden";
              measurementRoot.appendChild(wrapper);
            }

            // flex-end would push overflow upward and hide it from scrollHeight.
            savedJC = textContainer.style.justifyContent;
            savedWhiteSpace = textContainer.style.whiteSpace;
            textContainer.style.justifyContent = "flex-start";
            return true;
          },
          measureWrapped: () => {
            containerW = textContainer.clientWidth;
            containerH = textContainer.clientHeight;
            wrappedContentH = textContainer.scrollHeight;
            const wrappedContentW = textContainer.scrollWidth;
            contentW = wrappedContentW;
            contentH = wrappedContentH;
            wrappedWidthFits =
              containerW > 0 &&
              wrappedContentW <=
                containerW + WRAPPED_AUTOFIT_WIDTH_TOLERANCE_PX;
            const wrappedHeightTolerance = isSingleLineSpAutoFit
              ? SINGLE_PARAGRAPH_WRAPPED_AUTOFIT_HEIGHT_TOLERANCE
              : hasNormAutofit
                ? NORM_AUTOFIT_HEIGHT_TOLERANCE
                : WRAPPED_AUTOFIT_HEIGHT_TOLERANCE;
            wrappedHeightFits =
              containerH > 0 &&
              (wrappedContentH <= containerH ||
                (!spAutoFitAllowsVerticalOverflow &&
                  wrappedWidthFits &&
                  wrappedContentH <= containerH * wrappedHeightTolerance));
            const wrappedFits =
              containerW > 0 &&
              containerH > 0 &&
              wrappedWidthFits &&
              wrappedHeightFits;
            hasToleratedVerticalMetricOverhang =
              hasSpAutoFit &&
              !hasNormAutofit &&
              !spAutoFitAllowsVerticalOverflow &&
              wrappedWidthFits &&
              wrappedHeightFits &&
              wrappedContentH > containerH &&
              containerH > 0;
            hasIgnoredImplicitSingleLineVerticalOverflow =
              usesImplicitSingleLineFit &&
              wrappedWidthFits &&
              wrappedContentH > containerH &&
              containerH > 0;
            shouldMeasureUnwrappedWidth =
              !isVerticalText &&
              !spAutoFitAllowsHorizontalOverflow &&
              !wrappedFits &&
              // Fitting the text on one line would shrink a wrapped paragraph to nothing.
              !(hasNormAutofit && wrappedWidthFits && textWrap !== "none") &&
              (!wrappedWidthFits ||
                !wrappedHeightFits ||
                isSingleLineSpAutoFit ||
                usesImplicitSingleLineFit ||
                usesNoAutofitSingleLineTitleFit);
            measuredUnwrappedWidth = false;
          },
          prepareUnwrapped: () => {
            if (!shouldMeasureUnwrappedWidth) return false;
            textContainer.style.whiteSpace = "nowrap";
            return true;
          },
          measureUnwrapped: () => {
            contentW = textContainer.scrollWidth;
            contentH = textContainer.scrollHeight;
            measuredUnwrappedWidth = true;
          },
          apply: () => {
            if (measuredUnwrappedWidth) {
              textContainer.style.whiteSpace = savedWhiteSpace;
            }
            textContainer.style.justifyContent = savedJC;
            if (!wasConnected) {
              if (wrapper.parentNode === measurementRoot) {
                measurementRoot.removeChild(wrapper);
              }
              wrapper.style.visibility = savedWrapperVisibility;
            }
            let scale = 1;
            const fitWidthOnly =
              usesNoAutofitSingleLineTitleFit || usesImplicitSingleLineFit;
            const usesUnwrappedNoScaleFit =
              hasSpAutoFit &&
              !hasNormAutofit &&
              textWrap !== "none" &&
              measuredUnwrappedWidth &&
              !wrappedHeightFits &&
              contentW <= containerW + WRAPPED_AUTOFIT_WIDTH_TOLERANCE_PX &&
              contentH <= containerH;
            if (usesUnwrappedNoScaleFit) {
              textContainer.style.whiteSpace = "nowrap";
            }
            if (
              !spAutoFitAllowsHorizontalOverflow &&
              contentW > containerW + WRAPPED_AUTOFIT_WIDTH_TOLERANCE_PX &&
              containerW > 0
            ) {
              const widthScale = containerW / contentW;
              const canFitWrappedLinesByWidth =
                hasSpAutoFit &&
                !hasNormAutofit &&
                !wrappedHeightFits &&
                contentH <= containerH &&
                widthScale >= SP_AUTOFIT_UNWRAPPED_WIDTH_SCALE_FLOOR;
              const usesSingleLineSpAutoFitWidthFit =
                hasSpAutoFit &&
                !hasNormAutofit &&
                isSingleLineSpAutoFit &&
                (textWrap === undefined ||
                  textWrap === "none" ||
                  hasCenteredParagraphs);
              const canUseUnwrappedWidthScale =
                !hasSpAutoFit ||
                hasNormAutofit ||
                canFitWrappedLinesByWidth ||
                usesSingleLineSpAutoFitWidthFit ||
                usesImplicitSingleLineFit ||
                usesNoAutofitSingleLineTitleFit;
              const implicitFitScaleTooAggressive =
                usesImplicitSingleLineFit &&
                textWrap !== "none" &&
                widthScale < IMPLICIT_SINGLE_LINE_METRIC_SCALE_FLOOR;
              if (
                canUseUnwrappedWidthScale &&
                !implicitFitScaleTooAggressive &&
                (!usesNoAutofitSingleLineTitleFit ||
                  widthScale >= NO_AUTOFIT_TITLE_METRIC_SCALE_FLOOR)
              ) {
                scale = Math.min(scale, widthScale);
              }
            }
            const usesUnwrappedWidthFit =
              hasSpAutoFit &&
              !hasNormAutofit &&
              scale < 1 &&
              contentH <= containerH &&
              !wrappedHeightFits;
            if (usesUnwrappedWidthFit) {
              textContainer.style.whiteSpace = "nowrap";
            }
            if (
              !fitWidthOnly &&
              !usesUnwrappedNoScaleFit &&
              !usesUnwrappedWidthFit &&
              !spAutoFitAllowsVerticalOverflow &&
              !wrappedHeightFits &&
              contentH > containerH &&
              containerH > 0
            ) {
              scale = Math.min(scale, containerH / contentH);
            }
            if (
              !fitWidthOnly &&
              !usesUnwrappedNoScaleFit &&
              !usesUnwrappedWidthFit &&
              !spAutoFitAllowsVerticalOverflow &&
              scale === 1 &&
              !wrappedHeightFits &&
              wrappedContentH > containerH &&
              containerH > 0
            ) {
              scale = containerH / wrappedContentH;
            }
            if (scale < 1) {
              if (!textContainer.style.transform) {
                textContainer.style.transformOrigin = "top left";
              }
              appendTransform(textContainer, `scale(${scale})`);
              textContainer.style.width = expandCssLengthForScale(
                baseWidth,
                scale,
              );
              textContainer.style.height = expandCssLengthForScale(
                baseHeight,
                scale,
              );
            } else if (
              hasToleratedVerticalMetricOverhang ||
              hasIgnoredImplicitSingleLineVerticalOverflow
            ) {
              textContainer.style.overflowY = "visible";
            }
          },
        };

        // A detached wrapper reports a 0x0 box, so a non-zero one means it is
        // laid out again. Same signal the chart renderer waits on.
        const isMeasurable = (): boolean =>
          wrapper.isConnected && wrapper.offsetWidth > 0;

        let reattachObserver: ResizeObserver | null = null;
        const stopWaitingForReattach = () => {
          reattachObserver?.disconnect();
          reattachObserver = null;
        };

        waitForReattach = () => {
          if (reattachObserver || typeof ResizeObserver === "undefined") return;
          reattachObserver = new ResizeObserver(() => {
            if (!isMeasurable()) return;
            // Disconnect first: the pass writes styles, so re-entering through
            // the observer would loop.
            stopWaitingForReattach();
            runAutofitJobs([autofit]);
          });
          reattachObserver.observe(wrapper);
          ctx.cleanups?.push(stopWaitingForReattach);
        };

        if (ctx.autofitJobs) {
          ctx.autofitJobs.push(autofit);
        } else {
          runAutofitJobs([autofit]);
        }
        scheduleAutofitJob(autofit);
        if (document.fonts?.status === "loading" && document.fonts.ready) {
          void document.fonts.ready
            .then(() => scheduleAutofitJob(autofit))
            .catch(() => {
              // Autofit already ran with the fallback fonts, so there is nothing to redo.
            });
        }
      }
    }
  }

  let effectiveEffectLst = spPr.child("effectLst");
  if (!effectiveEffectLst.exists()) {
    const effectRef = node.source.child("style").child("effectRef");
    const idx = effectRef.numAttr("idx") ?? 0;
    if (idx > 0 && (ctx.theme.effectStyles?.length ?? 0) >= idx) {
      const themeEffect = ctx.theme.effectStyles[idx - 1];
      if (themeEffect.exists()) {
        const lst = themeEffect.child("effectLst");
        if (lst.exists()) effectiveEffectLst = lst;
      }
    }
  }

  if (effectiveEffectLst.exists()) {
    const outerShdw = effectiveEffectLst.child("outerShdw");
    if (outerShdw.exists()) {
      const dir = outerShdw.numAttr("dir") ?? 0;
      const dist = outerShdw.numAttr("dist") ?? 0;
      const blurRad = outerShdw.numAttr("blurRad") ?? 0;
      const sx = outerShdw.numAttr("sx");
      const sy = outerShdw.numAttr("sy");
      const algn = outerShdw.attr("algn");

      const dirDeg = dir / 60000;
      const distPx = emuToPx(dist);
      const blurPx = emuToPx(blurRad);
      const offsetX = distPx * Math.cos((dirDeg * Math.PI) / 180);
      const offsetY = distPx * Math.sin((dirDeg * Math.PI) / 180);

      let shadowColor = "rgba(0,0,0,0.4)";
      let shadowRgb = { r: 0, g: 0, b: 0 };
      const { color: shdColor, alpha: shdAlpha } = resolveColor(outerShdw, ctx);
      if (shdColor) {
        const hex = shdColor.startsWith("#") ? shdColor : `#${shdColor}`;
        const { r: sr, g: sg, b: sb } = hexToRgb(hex);
        shadowRgb = { r: sr, g: sg, b: sb };
        shadowColor = `rgba(${sr},${sg},${sb},${shdAlpha.toFixed(3)})`;
      }

      // PowerPoint draws the shape over a scaled shadow copy, so at dist=0 and
      // scale near 100% only a thin overhang shows, subtler than a full-blur drop-shadow.
      if (sx != null && sy != null && sx > 0 && sy > 0) {
        const scaleX = sx / 100000;
        const scaleY = sy / 100000;
        const shapeW = node.size?.w ?? 100;
        const shapeH = node.size?.h ?? 100;

        // On line-like shapes sx/sy scale the thickness, not the length.
        let spreadBasisW = shapeW;
        let spreadBasisH = shapeH;
        if (isLineLike || shapeW <= 1 || shapeH <= 1) {
          const lineWEmu = line?.numAttr("w") ?? 12700;
          const lineThickness = Math.max(1, emuToPx(lineWEmu));
          spreadBasisW = lineThickness;
          spreadBasisH = lineThickness;
        }

        const spreadX = (spreadBasisW * (scaleX - 1)) / 2;
        const spreadY = (spreadBasisH * (scaleY - 1)) / 2;
        const spread = Math.max(0, (spreadX + spreadY) / 2);

        let alignOffX = 0;
        let alignOffY = 0;
        if (algn) {
          const a = algn.toLowerCase();
          if (a === "t" || a === "tl" || a === "tr")
            alignOffY = (spreadBasisH * (scaleY - 1)) / 2;
          if (a === "b" || a === "bl" || a === "br")
            alignOffY = (-spreadBasisH * (scaleY - 1)) / 2;
          if (a === "l" || a === "tl" || a === "bl")
            alignOffX = (spreadBasisW * (scaleX - 1)) / 2;
          if (a === "r" || a === "tr" || a === "br")
            alignOffX = (-spreadBasisW * (scaleX - 1)) / 2;
        }

        // PowerPoint's blur spreads a scaled-up shadow's tiny overhang across the whole
        // blur area, leaving the edge a fraction of the alpha. Scaled-down shadows stay
        // visible through their offset and blur, so having no spread doesn't fade them.
        const effectiveBlur =
          spread > 0 ? Math.min(blurPx, spread * 3) : blurPx;
        let effectiveAlpha = shdAlpha;
        if (spread > 0 && blurPx > 0 && spread < blurPx) {
          effectiveAlpha = shdAlpha * (spread / blurPx);
        }

        if (effectiveAlpha >= 0.01) {
          const bsX = offsetX + alignOffX;
          const bsY = offsetY + alignOffY;
          let attenuatedColor = shadowColor;
          if (shdColor) {
            const hex2 = shdColor.startsWith("#") ? shdColor : `#${shdColor}`;
            const { r: sr2, g: sg2, b: sb2 } = hexToRgb(hex2);
            shadowRgb = { r: sr2, g: sg2, b: sb2 };
            attenuatedColor = `rgba(${sr2},${sg2},${sb2},${effectiveAlpha.toFixed(4)})`;
          }
          if (
            !isLineLike &&
            mainSvgNs &&
            mainDefs &&
            mainPath &&
            mainSvgBounds
          ) {
            applySvgDropShadowFilter(
              mainSvgNs,
              mainDefs,
              mainPath,
              mainSvgBounds,
              {
                dx: bsX,
                dy: bsY,
                blur: effectiveBlur,
                color: shadowRgb,
                opacity: effectiveAlpha,
              },
            );
          } else {
            wrapper.style.boxShadow = `${bsX.toFixed(1)}px ${bsY.toFixed(1)}px ${effectiveBlur.toFixed(1)}px ${spread.toFixed(1)}px ${attenuatedColor}`;
          }
        }
      } else {
        if (!isLineLike && mainSvgNs && mainDefs && mainPath && mainSvgBounds) {
          applySvgDropShadowFilter(
            mainSvgNs,
            mainDefs,
            mainPath,
            mainSvgBounds,
            {
              dx: offsetX,
              dy: offsetY,
              blur: blurPx,
              color: shadowRgb,
              opacity: shdAlpha,
            },
          );
        } else {
          appendCssFilter(
            wrapper,
            `drop-shadow(${offsetX.toFixed(1)}px ${offsetY.toFixed(1)}px ${blurPx.toFixed(1)}px ${shadowColor})`,
          );
        }
      }
    }

    const glow = effectiveEffectLst.child("glow");
    if (glow.exists()) {
      applyGlowFilter(wrapper, glow, ctx);
    }

    const softEdge = effectiveEffectLst.child("softEdge");
    if (
      softEdge.exists() &&
      !isLineLike &&
      mainSvgNs &&
      mainDefs &&
      mainPath &&
      mainSvgBounds
    ) {
      const radiusPx = emuToPx(softEdge.numAttr("rad") ?? 0);
      if (radiusPx > 0) {
        applySvgSoftEdgeFilter(
          mainSvgNs,
          mainDefs,
          mainPath,
          mainSvgBounds,
          radiusPx,
        );
      }
    }

    const innerShdw = effectiveEffectLst.child("innerShdw");
    if (
      innerShdw.exists() &&
      !isLineLike &&
      mainSvgNs &&
      mainDefs &&
      mainPath &&
      mainSvgBounds
    ) {
      const dir = innerShdw.numAttr("dir") ?? 0;
      const distPx = emuToPx(innerShdw.numAttr("dist") ?? 0);
      const blurPx = emuToPx(innerShdw.numAttr("blurRad") ?? 0);
      const dirDeg = dir / 60000;
      const offsetX = distPx * Math.cos((dirDeg * Math.PI) / 180);
      const offsetY = distPx * Math.sin((dirDeg * Math.PI) / 180);
      const { color, alpha } = resolveColor(innerShdw, ctx);
      if (color && alpha > 0) {
        const hex = color.startsWith("#") ? color : `#${color}`;
        applySvgInnerShadowFilter(
          mainSvgNs,
          mainDefs,
          mainPath,
          mainSvgBounds,
          {
            dx: offsetX,
            dy: offsetY,
            blur: blurPx,
            color: hexToRgb(hex),
            opacity: alpha,
          },
        );
      }
    }

    // Only -webkit-box-reflect approximates a reflection.
    const reflection = effectiveEffectLst.child("reflection");
    if (reflection.exists()) {
      const dist = emuToPx(reflection.numAttr("dist") ?? 0);
      const stA = (reflection.numAttr("stA") ?? 50000) / 100000;
      const endA = (reflection.numAttr("endA") ?? 0) / 100000;
      const stPos = Math.max(
        0,
        Math.min(100, (reflection.numAttr("stPos") ?? 0) / 1000),
      );
      const endPos = Math.max(
        0,
        Math.min(100, (reflection.numAttr("endPos") ?? 100000) / 1000),
      );
      const mask = `linear-gradient(to bottom, rgba(255,255,255,${stA.toFixed(3)}) ${stPos.toFixed(1)}%, rgba(255,255,255,${endA.toFixed(3)}) ${endPos.toFixed(1)}%)`;
      const reflectValue = `below ${dist.toFixed(1)}px ${mask}`;
      wrapper.style.setProperty("-webkit-box-reflect", reflectValue);
      // eslint-disable-next-line @typescript-eslint/no-explicit-any
      (wrapper.style as any).webkitBoxReflect = reflectValue;
    }
  }

  if (
    ctx.placeholderPrompts &&
    node.placeholder &&
    !PROMPTLESS_PLACEHOLDER_TYPES.has(node.placeholder.type ?? "") &&
    !(node.textBody && hasVisibleText(node.textBody))
  ) {
    renderPlaceholderPrompt(node, ctx, wrapper);
  }

  if (node.hlinkClick && ctx.onNavigate) {
    const { action, rId } = node.hlinkClick;
    const rel = rId ? ctx.slide.rels.get(rId) : undefined;
    const slideIndex = resolveSlideNavigationIndex(ctx, action, rel);
    if (slideIndex !== undefined) {
      wrapper.style.cursor = "pointer";
      wrapper.title = node.hlinkClick.tooltip || slideJumpTitle(slideIndex);
      wrapper.addEventListener("click", (e) => {
        e.stopPropagation();
        followSlideLink(ctx, action, rel);
      });
    } else if (rId) {
      if (
        rel &&
        isExternalTargetMode(rel.targetMode) &&
        isAllowedExternalUrl(rel.target)
      ) {
        wrapper.style.cursor = "pointer";
        wrapper.title = node.hlinkClick.tooltip || rel.target;
        wrapper.addEventListener("click", (e) => {
          e.stopPropagation();
          ctx.onNavigate!({ url: rel.target });
        });
      }
    }
  }

  return wrapper;
}
