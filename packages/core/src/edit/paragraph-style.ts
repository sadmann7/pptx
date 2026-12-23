import type { TextParagraph } from "../model/nodes/shape";
import { pxToEmu } from "../ooxml/unit";
import { SafeXmlNode } from "../ooxml/xml";
import type { MergedParagraphStyle } from "../renderer/paragraph-style";
import {
  getParagraphFontSize,
  mergeParagraphProps,
} from "../renderer/paragraph-style";
import {
  A_NS,
  childNamed,
  firstChildIn,
  insertChild,
  removeChild,
  setOrRemoveAttr,
} from "./xml-mutation";

export type ParagraphAlign = "left" | "center" | "right" | "justify";

export type ParagraphList = "none" | "bullet" | "number";

/**
 * Paragraph formatting. Omitted fields are left as they are; `null` removes the
 * paragraph's own value so it inherits from the shape, layout, or master.
 */
export interface ParagraphStyle {
  align?: ParagraphAlign;
  /** Marker in front of the paragraph. A list that already has the marker keeps its own look. */
  list?: ParagraphList | null;
  /** Indent level, 0 to 8. */
  level?: number;
  /** Line spacing as a multiple of single spacing, such as 1.5. */
  lineSpacing?: number | null;
  /** Space above the paragraph, in points. */
  spaceBefore?: number | null;
  /** Space below the paragraph, in points. */
  spaceAfter?: number | null;
}

export interface ResolvedParagraphStyle {
  list: ParagraphList;
  level: number;
  /** `null` for a line height set in points. */
  lineSpacing: number | null;
  spaceBefore: number;
  spaceAfter: number;
}

export const MAX_PARAGRAPH_LEVEL = 8;
// The largest values `a:spcPct` and `a:spcPts` allow.
const MAX_LINE_SPACING = 132;
const MAX_PARAGRAPH_SPACING = 1584;
const LEVEL_INDENT = 457200;
const MAX_MARGIN = 51206400;

const ALIGN_TO_OOXML: Record<ParagraphAlign, string> = {
  left: "l",
  center: "ctr",
  right: "r",
  justify: "just",
};

const MARKER_NAMES = new Set([
  "buFontTx",
  "buFont",
  "buNone",
  "buAutoNum",
  "buChar",
  "buBlip",
]);

// CT_TextParagraphProperties is a sequence, so PowerPoint rejects children out of order.
const PPR_CHILD_ORDER = [
  "lnSpc",
  "spcBef",
  "spcAft",
  "buClrTx",
  "buClr",
  "buSzTx",
  "buSzPct",
  "buSzPts",
  "buFontTx",
  "buFont",
  "buNone",
  "buAutoNum",
  "buChar",
  "buBlip",
  "tabLst",
  "defRPr",
  "extLst",
];

export function validateParagraphStyle(style: ParagraphStyle): void {
  const { level, lineSpacing } = style;
  if (
    level !== undefined &&
    !(Number.isInteger(level) && level >= 0 && level <= MAX_PARAGRAPH_LEVEL)
  ) {
    throw new Error(`applyEdit: invalid indent level "${level}".`);
  }
  if (
    typeof lineSpacing === "number" &&
    !(lineSpacing > 0 && lineSpacing <= MAX_LINE_SPACING)
  ) {
    throw new Error(`applyEdit: invalid line spacing "${lineSpacing}".`);
  }
  for (const spacing of [style.spaceBefore, style.spaceAfter]) {
    if (
      typeof spacing === "number" &&
      !(spacing >= 0 && spacing <= MAX_PARAGRAPH_SPACING)
    ) {
      throw new Error(`applyEdit: invalid paragraph spacing "${spacing}".`);
    }
  }
}

function getList(merged: MergedParagraphStyle): ParagraphList {
  if (merged.bulletNone) return "none";
  if (merged.bulletAutoNum) return "number";
  return merged.bulletChar ? "bullet" : "none";
}

function insertInOrder(pPr: Element, child: Element): void {
  const later = PPR_CHILD_ORDER.slice(
    PPR_CHILD_ORDER.indexOf(child.localName) + 1,
  );
  insertChild(pPr, child, firstChildIn(pPr, new Set(later)));
}

function addProperty(
  pPr: Element,
  name: string,
  attributes: Record<string, string> = {},
): Element {
  const child = pPr.ownerDocument.createElementNS(A_NS, `a:${name}`);
  for (const [key, value] of Object.entries(attributes))
    child.setAttribute(key, value);
  insertInOrder(pPr, child);
  return child;
}

function setSpacing(
  pPr: Element,
  name: "lnSpc" | "spcBef" | "spcAft",
  value: ["spcPct" | "spcPts", number] | null,
): void {
  const existing = childNamed(pPr, name);
  if (existing) removeChild(existing);
  if (!value) return;
  const [unit, amount] = value;
  const spacing = addProperty(pPr, name);
  const size = pPr.ownerDocument.createElementNS(A_NS, `a:${unit}`);
  size.setAttribute("val", String(Math.round(amount)));
  insertChild(spacing, size, null);
}

function setLevel(
  pPr: Element,
  level: number,
  merged: MergedParagraphStyle,
): void {
  const previous = Number(pPr.getAttribute("lvl") ?? 0);
  if (previous === level) return;
  setOrRemoveAttr(pPr, "lvl", level === 0 ? undefined : String(level));

  // A paragraph with its own margin doesn't pick up the new level's, so
  // PowerPoint shifts it by the default step.
  const marginLeft = pPr.getAttribute("marL");
  if (marginLeft === null) return;
  const hang = Math.max(0, -pxToEmu(merged.textIndent ?? 0));
  const shifted = Number(marginLeft) + (level - previous) * LEVEL_INDENT;
  pPr.setAttribute(
    "marL",
    String(Math.min(MAX_MARGIN, Math.max(hang, shifted))),
  );
}

// The gutters PowerPoint leaves for a marker, which grow with the text.
function getMarkerWidth(list: "bullet" | "number", fontSize: number): number {
  if (list === "bullet") {
    if (fontSize >= 28) return 457200;
    return fontSize >= 24 ? 342900 : 285750;
  }
  if (fontSize > 24) return 514350;
  return fontSize > 20 ? 457200 : 342900;
}

function setList(
  pPr: Element,
  list: ParagraphList | null,
  paragraph: TextParagraph,
  merged: MergedParagraphStyle,
  inherited: MergedParagraphStyle,
): void {
  const inheritedList = getList(inherited);
  if (list !== null && getList(merged) === list) return;
  for (const child of Array.from(pPr.children)) {
    if (MARKER_NAMES.has(child.localName)) removeChild(child);
  }
  if (list === null || (list !== "none" && list === inheritedList)) {
    pPr.removeAttribute("marL");
    pPr.removeAttribute("indent");
    return;
  }

  let hang = 0;
  if (list === "none") {
    if (inheritedList !== "none") addProperty(pPr, "buNone");
  } else {
    hang = getMarkerWidth(list, getParagraphFontSize(merged, paragraph));
    if (list === "number") {
      addProperty(pPr, "buFont", { typeface: "+mj-lt" });
      addProperty(pPr, "buAutoNum", { type: "arabicPeriod" });
    } else {
      addProperty(pPr, "buFont", {
        typeface: "Arial",
        panose: "020B0604020202020204",
        pitchFamily: "34",
        charset: "0",
      });
      addProperty(pPr, "buChar", { char: "•" });
    }
  }

  const start = Math.max(
    0,
    pxToEmu(merged.marginLeft ?? 0) +
      Math.min(0, pxToEmu(merged.textIndent ?? 0)),
  );
  const setOwn = (name: string, value: number, inheritedPx = 0) =>
    setOrRemoveAttr(
      pPr,
      name,
      value === pxToEmu(inheritedPx) ? undefined : String(value),
    );
  setOwn("marL", start + hang, inherited.marginLeft);
  setOwn("indent", hang === 0 ? 0 : -hang, inherited.textIndent);
}

export function applyParagraphStyle(
  element: Element,
  style: ParagraphStyle,
  paragraph: TextParagraph,
  getInherited: (level: number) => MergedParagraphStyle,
): void {
  const existing = childNamed(element, "pPr");
  const pPr = existing ?? element.ownerDocument.createElementNS(A_NS, "a:pPr");
  const getMerged = (inherited: MergedParagraphStyle) => {
    const merged = {
      ...inherited,
      defRPrs: inherited.defRPrs && [...inherited.defRPrs],
    };
    mergeParagraphProps(merged, new SafeXmlNode(pPr));
    return merged;
  };

  if (style.align) pPr.setAttribute("algn", ALIGN_TO_OOXML[style.align]);
  if (style.level !== undefined)
    setLevel(pPr, style.level, getMerged(getInherited(paragraph.level)));
  if (style.list !== undefined) {
    const inherited = getInherited(style.level ?? paragraph.level);
    setList(pPr, style.list, paragraph, getMerged(inherited), inherited);
  }

  if (style.lineSpacing !== undefined) {
    setSpacing(
      pPr,
      "lnSpc",
      style.lineSpacing === null
        ? null
        : ["spcPct", style.lineSpacing * 100000],
    );
  }
  for (const [name, points] of [
    ["spcBef", style.spaceBefore],
    ["spcAft", style.spaceAfter],
  ] as const) {
    if (points !== undefined)
      setSpacing(pPr, name, points === null ? null : ["spcPts", points * 100]);
  }

  // pPr is the first child of a:p.
  if (!existing && (pPr.attributes.length > 0 || pPr.firstElementChild))
    insertChild(element, pPr, element.firstElementChild);
}

export function resolveParagraphStyle(
  merged: MergedParagraphStyle,
  paragraph: TextParagraph,
): ResolvedParagraphStyle {
  const fontSize = getParagraphFontSize(merged, paragraph);
  return {
    list: getList(merged),
    level: paragraph.level,
    lineSpacing: merged.lineHeightAbsolute
      ? null
      : Number.parseFloat(merged.lineHeight ?? "1"),
    spaceBefore: merged.spaceBefore ?? (merged.spaceBeforePct ?? 0) * fontSize,
    spaceAfter: merged.spaceAfter ?? (merged.spaceAfterPct ?? 0) * fontSize,
  };
}
