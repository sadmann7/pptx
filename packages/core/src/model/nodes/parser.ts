import { RelEntry, resolveRelTarget } from "../../ooxml/rel";
import { parseXml, SafeXmlNode } from "../../ooxml/xml";
import { parseBaseProps } from "./base";
import { ChartNodeData, parseChartNode } from "./chart";
import { GroupNodeData, parseGroupNode } from "./group";
import { parsePicNode, PictureNodeData } from "./picture";
import { parseShapeNode, ShapeNodeData } from "./shape";
import { parseTableNode, TableNodeData } from "./table";

export type RenderableNode =
  | ShapeNodeData
  | PictureNodeData
  | TableNodeData
  | GroupNodeData
  | ChartNodeData;

interface RenderableChildParseContext {
  rels: Map<string, RelEntry>;
  partPath?: string;
  diagramDrawings?: Map<string, string>;
  skipPlaceholders?: boolean;
}

const CHILD_TAGS = new Set(["sp", "pic", "grpSp", "graphicFrame", "cxnSp"]);
const PLACEHOLDER_WRAPPERS = [
  "nvSpPr",
  "nvPicPr",
  "nvGrpSpPr",
  "nvGraphicFramePr",
  "nvCxnSpPr",
];

export function isPlaceholderNode(node: SafeXmlNode): boolean {
  for (const wrapper of PLACEHOLDER_WRAPPERS) {
    const nv = node.child(wrapper);
    if (nv.exists() && nv.child("nvPr").child("ph").exists()) return true;
  }
  return false;
}

function isTableFrame(node: SafeXmlNode): boolean {
  return node.child("graphic").child("graphicData").child("tbl").exists();
}

function isChartFrame(node: SafeXmlNode): boolean {
  const uri = node.child("graphic").child("graphicData").attr("uri") || "";
  return uri.includes("chart");
}

export function isDiagramFrame(node: SafeXmlNode): boolean {
  const uri = node.child("graphic").child("graphicData").attr("uri") || "";
  return uri.includes("diagram");
}

function containingDir(partPath: string | undefined): string {
  if (!partPath) return "";
  const idx = partPath.lastIndexOf("/");
  return idx >= 0 ? partPath.substring(0, idx) : "";
}

function findOleFallbackPic(graphicFrame: SafeXmlNode): SafeXmlNode | null {
  const graphicData = graphicFrame.child("graphic").child("graphicData");
  const uri = graphicData.attr("uri") || "";
  if (!uri.includes("ole")) return null;

  const hasResolvableBlip = (pic: SafeXmlNode): boolean => {
    const blip = pic.child("blipFill").child("blip");
    return Boolean(
      blip.attr("embed") ??
      blip.attr("r:embed") ??
      blip.attr("link") ??
      blip.attr("r:link"),
    );
  };

  const directOleObj = graphicData.child("oleObj");
  if (directOleObj.exists()) {
    const pic = directOleObj.child("pic");
    if (pic.exists() && hasResolvableBlip(pic)) return pic;
  }

  const altContent = graphicData.child("AlternateContent");
  if (!altContent.exists()) return null;

  for (const branch of ["Fallback", "Choice"] as const) {
    const oleObj = altContent.child(branch).child("oleObj");
    if (!oleObj.exists()) continue;
    const pic = oleObj.child("pic");
    if (!pic.exists()) continue;
    if (hasResolvableBlip(pic)) return pic;
  }
  return null;
}

export function parseOleFrameAsPicture(
  graphicFrame: SafeXmlNode,
): PictureNodeData | undefined {
  const pic = findOleFallbackPic(graphicFrame);
  if (!pic) return undefined;

  const base = parseBaseProps(graphicFrame);
  const fallbackPic = parsePicNode(pic);
  if (!fallbackPic.blipEmbed && !fallbackPic.blipLink) return undefined;

  return {
    ...fallbackPic,
    ...base,
    nodeType: "picture",
    source: pic,
  };
}

function buildDiagramGroup(
  base: ReturnType<typeof parseBaseProps>,
  drawingXml: string,
): GroupNodeData {
  const drawingRoot = parseXml(drawingXml);
  const spTree = drawingRoot.child("spTree");
  const { childOffset, childExtent } = parseGroupNode(spTree);
  const children: SafeXmlNode[] = [];

  if (spTree.exists()) {
    for (const child of spTree.allChildren()) {
      if (CHILD_TAGS.has(child.localName)) children.push(child);
    }
  }

  return {
    ...base,
    nodeType: "group",
    childOffset,
    // PowerPoint leaves this out and draws the shapes at the frame's own size.
    childExtent: {
      w: Math.max(1, childExtent.w || base.size.w),
      h: Math.max(1, childExtent.h || base.size.h),
    },
    children,
  };
}

export function findDiagramDrawing(
  graphicFrame: SafeXmlNode,
  ctx: RenderableChildParseContext,
): { path: string; xml: string } | undefined {
  if (!ctx.diagramDrawings) return undefined;

  const partDir = containingDir(ctx.partPath);
  const drawingCandidates = Array.from(ctx.rels.values())
    .filter(
      (entry) =>
        entry.type.includes("diagramDrawing") ||
        entry.target.includes("diagrams/drawing"),
    )
    .map((entry) => {
      const match = entry.target.match(/drawing(\d+)/);
      return {
        target: entry.target,
        num: match ? Number.parseInt(match[1], 10) : undefined,
      };
    });

  const relIds = graphicFrame
    .child("graphic")
    .child("graphicData")
    .child("relIds");
  if (relIds.exists()) {
    const dmRId = relIds.attr("r:dm") ?? relIds.attr("dm");
    const dmRel = dmRId ? ctx.rels.get(dmRId) : undefined;
    const data =
      dmRel && ctx.diagramDrawings.get(resolveRelTarget(partDir, dmRel.target));
    const drawingRId = data?.match(
      /<(?:\w+:)?dataModelExt\b[^>]*\srelId="([^"]+)"/,
    )?.[1];
    const drawingRel = drawingRId ? ctx.rels.get(drawingRId) : undefined;
    if (drawingRel?.type.includes("diagramDrawing")) {
      const path = resolveRelTarget(partDir, drawingRel.target);
      const xml = ctx.diagramDrawings.get(path);
      if (xml) return { path, xml };
    }
    // Part numbers usually match, for data that doesn't name its drawing.
    const dataNum = dmRel?.target.match(/data(\d+)/)?.[1];
    if (dataNum) {
      const drawingNum = Number.parseInt(dataNum, 10);
      drawingCandidates.sort((a, b) => {
        const da =
          a.num === undefined
            ? Number.POSITIVE_INFINITY
            : Math.abs(a.num - drawingNum);
        const db =
          b.num === undefined
            ? Number.POSITIVE_INFINITY
            : Math.abs(b.num - drawingNum);
        return da - db;
      });
    }
  }

  for (const candidate of drawingCandidates) {
    const path = resolveRelTarget(partDir, candidate.target);
    const xml = ctx.diagramDrawings.get(path);
    if (xml) return { path, xml };
  }

  return undefined;
}

function parseDiagramFrame(
  graphicFrame: SafeXmlNode,
  ctx: RenderableChildParseContext,
): GroupNodeData | undefined {
  const drawing = findDiagramDrawing(graphicFrame, ctx);
  return (
    drawing && buildDiagramGroup(parseBaseProps(graphicFrame), drawing.xml)
  );
}

export function parseRenderableChild(
  childXml: SafeXmlNode,
  ctx: RenderableChildParseContext,
): RenderableNode | undefined {
  if (ctx.skipPlaceholders && isPlaceholderNode(childXml)) return undefined;

  switch (childXml.localName) {
    case "sp":
    case "cxnSp":
      return parseShapeNode(childXml);
    case "pic":
      return parsePicNode(childXml);
    case "grpSp":
      return parseGroupNode(childXml);
    case "graphicFrame":
      if (isTableFrame(childXml)) return parseTableNode(childXml);
      if (isChartFrame(childXml))
        return parseChartNode(childXml, ctx.rels, ctx.partPath ?? "");
      if (isDiagramFrame(childXml)) return parseDiagramFrame(childXml, ctx);
      return parseOleFrameAsPicture(childXml);
    default:
      return undefined;
  }
}
