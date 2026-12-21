import type { LayoutData } from "../model/layout";
import type { MasterData } from "../model/master";
import type { PlaceholderInfo } from "../model/nodes/base";
import type { TextBody, TextParagraph } from "../model/nodes/shape";
import type { PresentationData } from "../model/presentation";
import { normalizePlaceholderType } from "../model/presentation";
import { parseOoxmlBool } from "../ooxml/boolean";
import { emuToPx } from "../ooxml/unit";
import { SafeXmlNode } from "../ooxml/xml";

export interface ParagraphStyleScope {
  presentation: PresentationData;
  master: MasterData | undefined;
  layout: LayoutData | undefined;
}

export function findStyleAtLevel(
  styleNode: SafeXmlNode | undefined,
  level: number,
): SafeXmlNode {
  if (!styleNode || !styleNode.exists()) {
    return new SafeXmlNode(null);
  }
  const lvlNode = styleNode.child(`lvl${level + 1}pPr`);
  if (lvlNode.exists()) return lvlNode;
  return styleNode.child("defPPr");
}

function getPlaceholderCategory(
  placeholder: PlaceholderInfo | undefined,
): "title" | "body" | "other" {
  if (!placeholder || !placeholder.type) return "other";
  const t = placeholder.type;
  if (t === "title" || t === "ctrTitle") return "title";
  if (
    t === "body" ||
    t === "subTitle" ||
    t === "obj" ||
    t === "dt" ||
    t === "ftr" ||
    t === "sldNum"
  ) {
    return "body";
  }
  return "other";
}

function findPlaceholderNode(
  placeholders: SafeXmlNode[],
  info: PlaceholderInfo,
): SafeXmlNode | undefined {
  for (const ph of placeholders) {
    let phEl: SafeXmlNode | undefined;
    const nvSpPr = ph.child("nvSpPr");
    if (nvSpPr.exists()) {
      phEl = nvSpPr.child("nvPr").child("ph");
    }
    if (!phEl || !phEl.exists()) {
      const nvPicPr = ph.child("nvPicPr");
      if (nvPicPr.exists()) {
        phEl = nvPicPr.child("nvPr").child("ph");
      }
    }
    if (!phEl || !phEl.exists()) continue;

    const phType = phEl.attr("type");
    const phIdx = phEl.numAttr("idx");

    // Matches by idx, then exact type, then equivalent type (title≡ctrTitle, body≡subTitle≡obj).
    if (info.idx !== undefined && phIdx === info.idx) return ph;
    if (info.type && phType === info.type) return ph;
    if (
      info.type &&
      normalizePlaceholderType(phType) === normalizePlaceholderType(info.type)
    ) {
      return ph;
    }
  }
  return undefined;
}

function getPlaceholderLstStyle(phNode: SafeXmlNode): SafeXmlNode | undefined {
  const txBody = phNode.child("txBody");
  if (!txBody.exists()) return undefined;
  const lstStyle = txBody.child("lstStyle");
  return lstStyle.exists() ? lstStyle : undefined;
}

const UNBULLETED_PLACEHOLDERS = new Set([
  "sldNum",
  "dt",
  "ftr",
  "title",
  "ctrTitle",
  "subTitle",
]);

// PowerPoint spaces single lines at about 1.2 times the font size. CSS gets a unitless
// number, since a percentage resolves once and larger runs inside would overlap.
export const SINGLE_LINE_HEIGHT = 1.2;

export interface MergedParagraphStyle {
  align?: string;
  rtl?: boolean;
  marginLeft?: number;
  textIndent?: number;
  defaultTabSize?: number;
  // A multiple of single spacing, or points when absolute.
  lineHeight?: string;
  // Set for spcPts line spacing, which needs per-line wrappers for CJK fonts.
  lineHeightAbsolute?: boolean;
  spaceBefore?: number;
  spaceBeforePct?: number; // Fraction of the font size.
  spaceAfter?: number;
  spaceAfterPct?: number; // Fraction of the font size.
  bulletChar?: string;
  bulletFont?: string;
  bulletAutoNum?: string;
  bulletAutoNumStartAt?: number;
  bulletSizePct?: number;
  bulletSizePt?: number;
  bulletColorFollowsText?: boolean;
  bulletNone?: boolean;
  bulletColorNode?: SafeXmlNode;
  defRPr?: SafeXmlNode;
  defRPrs?: SafeXmlNode[];
}

export function mergeParagraphProps(
  target: MergedParagraphStyle,
  pPr: SafeXmlNode,
): void {
  if (!pPr.exists()) return;

  const algn = pPr.attr("algn");
  if (algn) target.align = algn;

  const rtl = pPr.attr("rtl");
  if (rtl !== undefined) target.rtl = parseOoxmlBool(rtl);

  const marL = pPr.numAttr("marL");
  if (marL !== undefined) target.marginLeft = emuToPx(marL);

  const indent = pPr.numAttr("indent");
  if (indent !== undefined) target.textIndent = emuToPx(indent);

  const defTabSz = pPr.numAttr("defTabSz");
  if (defTabSz !== undefined) target.defaultTabSize = emuToPx(defTabSz);

  const lnSpc = pPr.child("lnSpc");
  if (lnSpc.exists()) {
    const spcPct = lnSpc.child("spcPct");
    if (spcPct.exists()) {
      const val = spcPct.numAttr("val");
      if (val !== undefined) {
        target.lineHeight = `${(val / 100000).toFixed(3)}`;
        target.lineHeightAbsolute = false;
      }
    }
    const spcPts = lnSpc.child("spcPts");
    if (spcPts.exists()) {
      const val = spcPts.numAttr("val");
      if (val !== undefined) {
        target.lineHeight = `${val / 100}pt`;
        target.lineHeightAbsolute = true;
      }
    }
  }

  const spcBef = pPr.child("spcBef");
  if (spcBef.exists()) {
    const spcPts = spcBef.child("spcPts");
    if (spcPts.exists()) {
      const val = spcPts.numAttr("val");
      if (val !== undefined) {
        target.spaceBefore = val / 100;
        target.spaceBeforePct = undefined;
      }
    }
    const spcPct = spcBef.child("spcPct");
    if (spcPct.exists()) {
      const val = spcPct.numAttr("val");
      if (val !== undefined) {
        target.spaceBeforePct = val / 100000;
        target.spaceBefore = undefined;
      }
    }
  }

  const spcAft = pPr.child("spcAft");
  if (spcAft.exists()) {
    const spcPts = spcAft.child("spcPts");
    if (spcPts.exists()) {
      const val = spcPts.numAttr("val");
      if (val !== undefined) {
        target.spaceAfter = val / 100;
        target.spaceAfterPct = undefined;
      }
    }
    const spcPct = spcAft.child("spcPct");
    if (spcPct.exists()) {
      const val = spcPct.numAttr("val");
      if (val !== undefined) {
        target.spaceAfterPct = val / 100000;
        target.spaceAfter = undefined;
      }
    }
  }

  const buChar = pPr.child("buChar");
  if (buChar.exists()) {
    target.bulletChar = buChar.attr("char") || "";
    target.bulletAutoNum = undefined;
    target.bulletNone = false;
  }
  // A picture bullet falls back to PowerPoint's default character.
  if (pPr.child("buBlip").exists()) {
    target.bulletChar = "•";
    target.bulletAutoNum = undefined;
    target.bulletNone = false;
  }
  const buAutoNum = pPr.child("buAutoNum");
  if (buAutoNum.exists()) {
    target.bulletAutoNum = buAutoNum.attr("type") || "arabicPeriod";
    target.bulletAutoNumStartAt = buAutoNum.numAttr("startAt");
    target.bulletChar = undefined;
    target.bulletNone = false;
  }
  const buNone = pPr.child("buNone");
  if (buNone.exists()) {
    target.bulletNone = true;
    target.bulletChar = undefined;
    target.bulletAutoNum = undefined;
  }
  const buFont = pPr.child("buFont");
  if (buFont.exists()) {
    target.bulletFont = buFont.attr("typeface");
  }
  const buSzPct = pPr.child("buSzPct");
  if (buSzPct.exists()) {
    const val = buSzPct.numAttr("val");
    if (val !== undefined) {
      target.bulletSizePct = val / 100000;
      target.bulletSizePt = undefined;
    }
  }
  const buSzPts = pPr.child("buSzPts");
  if (buSzPts.exists()) {
    const val = buSzPts.numAttr("val");
    if (val !== undefined) {
      target.bulletSizePt = val / 100;
      target.bulletSizePct = undefined;
    }
  }
  const buSzTx = pPr.child("buSzTx");
  if (buSzTx.exists()) {
    target.bulletSizePct = undefined;
    target.bulletSizePt = undefined;
  }
  // `a:buClrTx` must override inherited bullet colors.
  const buClrTx = pPr.child("buClrTx");
  if (buClrTx.exists()) {
    target.bulletColorFollowsText = true;
    target.bulletColorNode = undefined;
  }
  const buClr = pPr.child("buClr");
  if (buClr.exists()) {
    target.bulletColorNode = buClr;
    target.bulletColorFollowsText = false;
  }

  const defRPr = pPr.child("defRPr");
  if (defRPr.exists()) {
    target.defRPr = defRPr;
    target.defRPrs ??= [];
    target.defRPrs.push(defRPr);
  }
}

// Styles merge from presentation defaults through master, layout, and shape lstStyle.
export function mergeInheritedParagraphStyle(
  { presentation, master, layout }: ParagraphStyleScope,
  textBody: TextBody,
  level: number,
  placeholder: PlaceholderInfo | undefined,
): MergedParagraphStyle {
  const category = getPlaceholderCategory(placeholder);
  const masterTextStyle =
    category === "title"
      ? master?.textStyles.titleStyle
      : category === "body"
        ? master?.textStyles.bodyStyle
        : master?.textStyles.otherStyle;
  const masterPlaceholder =
    placeholder && findPlaceholderNode(master?.placeholders ?? [], placeholder);
  const layoutPlaceholder =
    placeholder &&
    findPlaceholderNode(
      layout?.placeholders.map((entry) => entry.node) ?? [],
      placeholder,
    );

  const merged: MergedParagraphStyle = {};
  for (const listStyle of [
    presentation.defaultTextStyle,
    master?.defaultTextStyle,
    masterTextStyle,
    masterPlaceholder && getPlaceholderLstStyle(masterPlaceholder),
    layoutPlaceholder && getPlaceholderLstStyle(layoutPlaceholder),
    textBody.listStyle,
  ]) {
    mergeParagraphProps(merged, findStyleAtLevel(listStyle, level));
  }

  // PowerPoint shows no inherited bullets on metadata and title placeholders.
  if (placeholder?.type && UNBULLETED_PLACEHOLDERS.has(placeholder.type)) {
    merged.bulletChar = undefined;
    merged.bulletAutoNum = undefined;
    merged.bulletNone = true;
  }
  return merged;
}

export function mergeParagraphStyle(
  scope: ParagraphStyleScope,
  textBody: TextBody,
  paragraph: TextParagraph,
  placeholder: PlaceholderInfo | undefined,
): MergedParagraphStyle {
  const merged = mergeInheritedParagraphStyle(
    scope,
    textBody,
    paragraph.level,
    placeholder,
  );
  if (paragraph.properties) mergeParagraphProps(merged, paragraph.properties);
  return merged;
}

// The size in points that percentage-based spacing and list markers are relative to.
export function getParagraphFontSize(
  merged: MergedParagraphStyle,
  paragraph: TextParagraph,
): number {
  const isEmpty = !paragraph.runs.some((run) => run.text);
  // Empty paragraphs (no runs, or only empty-text runs; common in Google
  // Slides exports) take their line height from endParaRPr, like PowerPoint.
  const own =
    paragraph.runs[0]?.properties?.numAttr("sz") ??
    (isEmpty ? paragraph.endParaRPr?.numAttr("sz") : undefined);
  if (own !== undefined) return own / 100;

  let inherited = 1200;
  for (const defRPr of merged.defRPrs ?? [])
    inherited = defRPr.numAttr("sz") ?? inherited;
  return inherited / 100;
}
