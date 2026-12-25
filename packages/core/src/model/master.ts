import { SafeXmlNode } from "../ooxml/xml";
import type { PlaceholderEntry } from "./layout";
import { extractPlaceholders, parseAllAttributes } from "./layout";

export interface MasterData {
  colorMap: Map<string, string>;
  background?: SafeXmlNode;
  textStyles: {
    titleStyle?: SafeXmlNode;
    bodyStyle?: SafeXmlNode;
    otherStyle?: SafeXmlNode;
  };
  defaultTextStyle?: SafeXmlNode;
  placeholders: SafeXmlNode[];
  placeholderEntries?: PlaceholderEntry[];
  spTree: SafeXmlNode;
  rels: Map<string, import("../ooxml/rel").RelEntry>;
  // Layout part paths in `p:sldLayoutIdLst` order, the order PowerPoint lists them in.
  layoutIds?: string[];
}

export function parseMaster(root: SafeXmlNode): MasterData {
  const cSld = root.child("cSld");

  const bg = cSld.child("bg");
  const background = bg.exists() ? bg : undefined;

  const spTree = cSld.child("spTree");

  const clrMap = root.child("clrMap");
  const colorMap = parseAllAttributes(clrMap);

  const txStyles = root.child("txStyles");
  const titleStyle = txStyles.child("titleStyle");
  const bodyStyle = txStyles.child("bodyStyle");
  const otherStyle = txStyles.child("otherStyle");

  const defaultTextStyle = root.child("defaultTextStyle");

  const placeholderEntries = extractPlaceholders(spTree, null);
  const placeholders = placeholderEntries.map((entry) => entry.node);

  return {
    colorMap,
    background,
    textStyles: {
      titleStyle: titleStyle.exists() ? titleStyle : undefined,
      bodyStyle: bodyStyle.exists() ? bodyStyle : undefined,
      otherStyle: otherStyle.exists() ? otherStyle : undefined,
    },
    defaultTextStyle: defaultTextStyle.exists() ? defaultTextStyle : undefined,
    placeholders,
    placeholderEntries,
    spTree,
    rels: new Map(), // Populated by buildPresentation.
  };
}
