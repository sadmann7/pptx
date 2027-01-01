import type { NodeFrame, SlideNodeMatch } from "../model/group-children";
import {
  findNodeOnSlide,
  forgetGroupChildren,
  getIsDiagram,
  getIsShapeGroup,
  getShapeGroupChildren,
  parseGroupChildAt,
  placeNode,
  toChildSpace,
  toParentSpace,
} from "../model/group-children";
import type { LayoutData } from "../model/layout";
import {
  buildSlideFromLayout,
  createPlaceholderFromLayout,
  SKIPPED_PLACEHOLDER_TYPES,
} from "../model/layout-slide";
import type { MasterData } from "../model/master";
import type { BaseNodeData, NodePosition, NodeSize } from "../model/nodes/base";
import { parseBaseProps, SHAPE_NAMES } from "../model/nodes/base";
import type { GroupNodeData } from "../model/nodes/group";
import { parseGroupNode } from "../model/nodes/group";
import {
  findDiagramDrawing,
  isDiagramFrame,
  parseRenderableChild,
} from "../model/nodes/parser";
import type { PictureNodeData } from "../model/nodes/picture";
import type {
  ShapeNodeData,
  TextBody,
  TextParagraph,
  TextRun,
} from "../model/nodes/shape";
import { parseParagraph } from "../model/nodes/shape";
import type { TableNodeData } from "../model/nodes/table";
import {
  getSlideTemplates,
  materializeSlide,
  normalizePlaceholderType,
  PresentationData,
  registerChart,
  resolveNodePlaceholderInheritance,
  resolveSlideNodePlaceholders,
} from "../model/presentation";
import { parseSlide, SlideData, SlideNode } from "../model/slide";
import { parseOoxmlBool } from "../ooxml/boolean";
import type { PptxPackage } from "../ooxml/package";
import {
  containingDir,
  decodeZipPath,
  isExternalTargetMode,
  parseRels,
  RelEntry,
  relsPathFor,
  resolveRelTarget,
} from "../ooxml/rel";
import { degToAngle, emuToPx, pxToEmu } from "../ooxml/unit";
import {
  parseXml,
  SafeXmlNode,
  serializePartText,
  XML_DECLARATION,
} from "../ooxml/xml";
import type { ParagraphStyleScope } from "../renderer/paragraph-style";
import {
  mergeInheritedParagraphStyle,
  mergeParagraphStyle,
} from "../renderer/paragraph-style";
import { isAllowedExternalUrl } from "../utils/url";
import { getIsMedia, removeAnimations } from "./animation";
import {
  bakeGroupFill,
  contentsOf,
  createGroup,
  FILL_NAMES,
  fitGroup,
  framesIn,
  getGroupFill,
  getIsLocked,
  getUnionBounds,
  propertiesOf,
  shapesIn,
  undoAll,
  writeFrame,
} from "./group-xml";
import type { ParagraphStyle, ResolvedParagraphStyle } from "./paragraph-style";
import {
  applyParagraphStyle,
  resolveParagraphStyle,
  validateParagraphStyle,
} from "./paragraph-style";
import type {
  ResolvedTextBoxStyle,
  TextBoxStyle,
  TextFit,
  TextVerticalAlign,
} from "./text-box-style";
import {
  applyTextBoxStyle,
  getIsFitStale,
  getResizedTransform,
  getShrunkBodyProperties,
  measureTextFit,
  resolveTextBoxStyle,
  rewriteBodyProperties,
  VERTICAL_ALIGN_TO_OOXML,
} from "./text-box-style";
import type { ElementBuilder } from "./xml-mutation";
import {
  A_NS,
  childNamed,
  CT_NS,
  elementBuilder,
  firstChildIn,
  insertChild,
  P_NS,
  R_NS,
  RELS_NS,
  removeChild,
  setOrRemoveAttr,
  XMLNS_NS,
} from "./xml-mutation";

/** A cell of a table, by row and grid column (both zero-based). */
export interface TableCellAddress {
  row: number;
  column: number;
}

/** Replace the text of one run inside a shape's text body. */
export interface SetTextRunOperation {
  type: "setTextRun";
  slideId: string;
  nodeId: string;
  /** The table cell holding the text, when the node is a table. */
  cell?: TableCellAddress;
  paragraphIndex: number;
  runIndex: number;
  text: string;
}

/** Move, resize, rotate, or flip a top-level slide node. */
export interface SetNodeTransformOperation {
  type: "setNodeTransform";
  slideId: string;
  nodeId: string;
  /** New position in px (96 DPI slide space). */
  position?: NodePosition;
  /** New size in px. */
  size?: NodeSize;
  /** New rotation in degrees. */
  rotation?: number;
  flipH?: boolean;
  flipV?: boolean;
}

/** Replace a shape's fill with a solid color. */
export interface SetSolidFillOperation {
  type: "setSolidFill";
  slideId: string;
  nodeId: string;
  /** Hex color, with or without leading `#` (e.g. "FF0000"). */
  color: string;
}

/** Remove a node from a slide. A group goes along with its last node. */
export interface DeleteNodeOperation {
  type: "deleteNode";
  slideId: string;
  nodeId: string;
}

/** Move a slide to a new position in the deck. */
export interface MoveSlideOperation {
  type: "moveSlide";
  slideId: string;
  toIndex: number;
}

/** Duplicate a slide; the copy is inserted directly after the source. */
export interface DuplicateSlideOperation {
  type: "duplicateSlide";
  slideId: string;
}

/** Remove a slide from the deck. */
export interface DeleteSlideOperation {
  type: "deleteSlide";
  slideId: string;
}

/** Replace the entire text body of a shape or table cell. */
export interface SetTextBodyOperation {
  type: "setTextBody";
  slideId: string;
  nodeId: string;
  /** The table cell holding the text, when the node is a table. */
  cell?: TableCellAddress;
  paragraphs: SetTextBodyParagraph[];
}

export interface SetTextBodyParagraph {
  /** The paragraph whose `a:pPr` and `a:endParaRPr` are cloned, or -1 for a bare paragraph. */
  sourceParagraphIndex: number;
  runs: SetTextBodyRun[];
}

export interface SetTextBodyRun {
  text: string;
  /**
   * The `[paragraphIndex, runIndex]` to copy `a:rPr` from, defaulting to the source
   * paragraph's first run.
   */
  sourceRun?: [number, number];
  /** Set to `null` to leave out the link copied from the source run. */
  link?: null;
}

/** A caret position inside a text body: a paragraph and a character offset in it. */
export interface TextPosition {
  paragraphIndex: number;
  /** Character offset into the paragraph's text (the joined text of its runs). */
  offset: number;
}

/** A span of text inside one shape's text body. `end` is exclusive. */
export interface TextRange {
  start: TextPosition;
  end: TextPosition;
}

/**
 * Character formatting. Omitted fields are left as they are; `null` removes
 * the run's own value so it inherits from the paragraph, layout, or master.
 */
export interface TextStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  /** Hex color, with or without leading `#` (e.g. "FF0000"). */
  color?: string | null;
  /** Latin typeface (e.g. "Arial"). */
  fontFamily?: string | null;
  /** Font size in points. */
  fontSize?: number | null;
  /** Hex color behind the text, with or without leading `#`. */
  highlight?: string | null;
  /** Web or email address the text opens, starting with `https:`, `http:` or `mailto:`. `null` removes any link. */
  link?: string | null;
}

/**
 * Apply character formatting to a shape's text. Without `range` the whole
 * text body is formatted, including the end-of-paragraph marks so new text
 * typed into an empty paragraph picks the formatting up.
 */
export interface SetTextStyleOperation {
  type: "setTextStyle";
  slideId: string;
  nodeId: string;
  /** The table cell holding the text, when the node is a table. */
  cell?: TableCellAddress;
  style: TextStyle;
  range?: TextRange;
}

/**
 * Apply paragraph formatting to a shape's text. Without `range` every
 * paragraph is formatted; with it, every paragraph the range touches.
 */
export interface SetParagraphStyleOperation {
  type: "setParagraphStyle";
  slideId: string;
  nodeId: string;
  /** The table cell holding the text, when the node is a table. */
  cell?: TableCellAddress;
  style: ParagraphStyle;
  range?: TextRange;
}

/** Set how text sits in its shape: vertical alignment and autofit. */
export interface SetTextBoxStyleOperation {
  type: "setTextBoxStyle";
  slideId: string;
  nodeId: string;
  style: TextBoxStyle;
}

/**
 * Add a slide built from a layout, with the layout's content placeholders
 * (empty), the way PowerPoint's New Slide does.
 */
export interface AddSlideOperation {
  type: "addSlide";
  /**
   * The layout's part path, a key of `presentation.layouts`, defaulting to the
   * layout of `afterSlideId` or of the last slide.
   */
  layoutId?: string;
  /** Insert after this slide. Defaults to the end of the deck. */
  afterSlideId?: string;
}

/**
 * Switch a slide to another layout the way PowerPoint's Layout menu does, moving each
 * placeholder's content into the matching placeholder of the new layout.
 */
export interface SetSlideLayoutOperation {
  type: "setSlideLayout";
  slideId: string;
  /** The layout's part path, a key of `presentation.layouts`. */
  layoutId: string;
}

/** Set a slide's own background, or clear it to inherit the layout's. */
export interface SetSlideBackgroundOperation {
  type: "setSlideBackground";
  slideId: string;
  /** Hex color, with or without leading `#`. `null` removes the slide's own background. */
  color: string | null;
}

/**
 * Copy a node onto the same slide, or into the same group, just above the original in the
 * stacking order.
 */
export interface DuplicateNodeOperation {
  type: "duplicateNode";
  slideId: string;
  nodeId: string;
  /**
   * How far the copy sits from the original, in px.
   *
   * @default { x: 10, y: 10 }
   */
  offset?: NodePosition;
}

/**
 * Group nodes that share a parent, in place of the topmost one. Resolves with the group's id
 * in `createdNodeIds`. Placeholders, tables and shapes locked against it can't be grouped.
 */
export interface GroupNodesOperation {
  type: "groupNodes";
  slideId: string;
  nodeIds: string[];
}

/**
 * Replace a group with the nodes inside it, which keep their ids and stay where they are.
 * Resolves with those ids in `createdNodeIds`.
 */
export interface UngroupNodeOperation {
  type: "ungroupNode";
  slideId: string;
  nodeId: string;
}

export type NodeOrder = "front" | "back" | "forward" | "backward";

/** Move a node in the stacking order of the slide, or of the group it is in. */
export interface ReorderNodeOperation {
  type: "reorderNode";
  slideId: string;
  nodeId: string;
  /** To the top or bottom of the stack, or one step up or down. */
  order: NodeOrder;
}

/** Insert a text box on top of a slide. */
export interface AddTextBoxOperation {
  type: "addTextBox";
  slideId: string;
  /** Size in px. Defaults to a third of the slide's width, one line tall. */
  size?: NodeSize;
  /** Position in px. Defaults to centered on the slide. */
  position?: NodePosition;
  /** Initial text. Defaults to empty. */
  text?: string;
}

/**
 * Insert a preset shape, styled from the theme like PowerPoint's: accent fill,
 * a darker outline, and light centered text.
 */
export interface AddShapeOperation {
  type: "addShape";
  slideId: string;
  /** Preset geometry (`a:prstGeom@prst`), e.g. "rect", "ellipse", "rightArrow". */
  geometry: string;
  /** Size in px. Defaults to a quarter of the slide's width, square. */
  size?: NodeSize;
  /** Position in px. Defaults to centered on the slide. */
  position?: NodePosition;
}

/** Set a shape's or picture's outline. Omitted fields are left as they are. */
export interface SetOutlineOperation {
  type: "setOutline";
  slideId: string;
  nodeId: string;
  /** Hex color, with or without leading `#`. `null` removes the outline. */
  color?: string | null;
  /** Width in points. */
  width?: number;
}

/** Insert a table on top of a slide, styled with the deck's default table style. */
export interface AddTableOperation {
  type: "addTable";
  slideId: string;
  rows: number;
  columns: number;
  /** Size in px. Defaults to two thirds of the slide's width, with 40px rows. */
  size?: NodeSize;
  /** Position in px. Defaults to centered on the slide. */
  position?: NodePosition;
}

/** Set a table's column widths and row heights. */
export interface SetTableGridOperation {
  type: "setTableGrid";
  slideId: string;
  nodeId: string;
  /** Width of every column in px, in order. */
  columnWidths?: number[];
  /** Height of every row in px, in order. Rows still grow to fit their text. */
  rowHeights?: number[];
}

export type TableCellVerticalAlign = TextVerticalAlign;

/** Cell formatting. Omitted fields are left as they are. */
export interface TableCellStyle {
  /** Hex fill color, or `null` for no fill. */
  fill?: string | null;
  /** Every border of the cells: a hex color and width in points, or `null` for none. */
  borders?: { color: string; width?: number } | null;
  verticalAlign?: TableCellVerticalAlign;
}

/** Format table cells: a rectangle between two cells, or every cell. */
export interface SetTableCellStyleOperation {
  type: "setTableCellStyle";
  slideId: string;
  nodeId: string;
  style: TableCellStyle;
  /** Opposite corners of the cells to format. Defaults to the whole table. */
  from?: TableCellAddress;
  to?: TableCellAddress;
}

/** Which parts of its table style a table shows. Omitted fields are left as they are. */
export interface TableOptions {
  headerRow?: boolean;
  totalRow?: boolean;
  bandedRows?: boolean;
  firstColumn?: boolean;
  lastColumn?: boolean;
  bandedColumns?: boolean;
}

export interface SetTableOptionsOperation {
  type: "setTableOptions";
  slideId: string;
  nodeId: string;
  options: TableOptions;
}

/** Merge a rectangle of table cells into one, keeping all their text. */
export interface MergeTableCellsOperation {
  type: "mergeTableCells";
  slideId: string;
  nodeId: string;
  /** Opposite corners of the cells to merge; the range grows to cover any merge it cuts. */
  from: TableCellAddress;
  to: TableCellAddress;
}

/** Split a merged table cell back into its cells. */
export interface SplitTableCellOperation {
  type: "splitTableCell";
  slideId: string;
  nodeId: string;
  cell: TableCellAddress;
}

/** Insert an empty row into a table, formatted like its neighbor. */
export interface InsertTableRowOperation {
  type: "insertTableRow";
  slideId: string;
  nodeId: string;
  /** Index the new row takes; the row count appends it. */
  index: number;
}

/** Remove a row from a table. A table keeps at least one row. */
export interface DeleteTableRowOperation {
  type: "deleteTableRow";
  slideId: string;
  nodeId: string;
  index: number;
}

/** Insert an empty column into a table, as wide as its neighbor. */
export interface InsertTableColumnOperation {
  type: "insertTableColumn";
  slideId: string;
  nodeId: string;
  /** Index the new column takes; the column count appends it. */
  index: number;
}

/** Remove a column from a table. A table keeps at least one column. */
export interface DeleteTableColumnOperation {
  type: "deleteTableColumn";
  slideId: string;
  nodeId: string;
  index: number;
}

/** Insert a picture on top of a slide. */
export interface AddImageOperation {
  type: "addImage";
  slideId: string;
  /** The image file's bytes. */
  data: Uint8Array;
  /** `"image/png"`, `"image/jpeg"`, or `"image/gif"`. */
  contentType: string;
  /** Size in px. Defaults to the image's own size, scaled down to fit the slide. */
  size?: NodeSize;
  /** Position in px. Defaults to centered on the slide. */
  position?: NodePosition;
  /** Shape name, also used as the picture's alt text. */
  name?: string;
}

/**
 * Apply several operations as one atomic edit with a single undo, rolling back
 * the applied ones when one fails.
 */
export interface BatchOperation {
  type: "batch";
  operations: EditOperation[];
}

export type EditOperation =
  | SetTextRunOperation
  | SetNodeTransformOperation
  | SetSolidFillOperation
  | DeleteNodeOperation
  | MoveSlideOperation
  | DuplicateSlideOperation
  | DeleteSlideOperation
  | SetTextBodyOperation
  | SetTextStyleOperation
  | SetParagraphStyleOperation
  | SetTextBoxStyleOperation
  | AddSlideOperation
  | SetSlideLayoutOperation
  | SetSlideBackgroundOperation
  | DuplicateNodeOperation
  | ReorderNodeOperation
  | GroupNodesOperation
  | UngroupNodeOperation
  | AddImageOperation
  | PasteNodesOperation
  | AddTextBoxOperation
  | AddShapeOperation
  | SetOutlineOperation
  | AddTableOperation
  | SetTableGridOperation
  | MergeTableCellsOperation
  | SplitTableCellOperation
  | SetTableCellStyleOperation
  | SetTableOptionsOperation
  | InsertTableRowOperation
  | DeleteTableRowOperation
  | InsertTableColumnOperation
  | DeleteTableColumnOperation
  | BatchOperation;

export interface EditResult {
  /** Slide ids whose rendered output may have changed. */
  affectedSlideIds: string[];
  /** Restores XML, model, and dirty state. Apply undos in reverse order. */
  undo: () => void;
  /** Id of the slide created by `duplicateSlide` or `addSlide`. */
  createdSlideId?: string;
  /**
   * Ids of the nodes created by `duplicateNode`, `addTextBox`, `addShape`,
   * `addTable`, `addImage`, `pasteNodes`, or `groupNodes`, or let out by `ungroupNode`.
   */
  createdNodeIds?: string[];
}

/**
 * Applies an operation to a presentation opened with `keepSourcePackage: true`,
 * editing both the model and the part XML `writePptx()` saves. Undos capture
 * element references, so apply them in reverse order.
 */
export async function applyEdit(
  presentation: PresentationData,
  op: EditOperation,
): Promise<EditResult> {
  const { sourcePackage } = presentation;
  const dirtyPaths = sourcePackage?.getDirtyPaths();
  const target = findFitTarget(presentation, op);
  const fit = target && measureTextFit(presentation, ...target);
  const result = await applyOperation(presentation, op);
  if (!sourcePackage || !dirtyPaths) return result;
  const undoRefit = target && refitText(presentation, target, fit);
  // Nodes inside groups are parsed from the XML on demand.
  const forgetChildren = () => {
    for (const slide of presentation.slides) {
      if (result.affectedSlideIds.includes(slide.id))
        forgetGroupChildren(slide);
    }
  };
  forgetChildren();

  return {
    ...result,
    undo: () => {
      undoRefit?.();
      result.undo();
      sourcePackage.restoreDirtyPaths(dirtyPaths);
      forgetChildren();
    },
  };
}

type FitTarget = [slide: SlideData, shape: ShapeNodeData];

// The shape whose autofit an operation can change.
function findFitTarget(
  pres: PresentationData,
  op: EditOperation,
): FitTarget | null {
  switch (op.type) {
    case "setTextRun":
    case "setTextBody":
    case "setTextStyle":
    case "setParagraphStyle":
    case "setTextBoxStyle":
    case "setNodeTransform":
      break;
    default:
      return null;
  }
  if (op.type === "setNodeTransform" && !op.size) return null;
  const slide = findSlide(pres, op.slideId);
  const node = findNode(pres, slide, op.nodeId);
  return node.nodeType === "shape" ? [slide, node as ShapeNodeData] : null;
}

// PowerPoint fits the text again after each edit and saves the result, since
// opening a file doesn't.
function refitText(
  pres: PresentationData,
  [slide, shape]: FitTarget,
  before: TextFit | null,
): (() => void) | null {
  const after = measureTextFit(pres, slide, shape);
  if (!after) return null;
  if (!getIsFitStale(before, after)) return null;

  if (after.autofit === "resize") {
    const transform = getResizedTransform(shape, after);
    if (!transform) return null;
    const { undo } = applySetNodeTransform(pres, {
      type: "setNodeTransform",
      slideId: slide.id,
      nodeId: shape.id,
      ...transform,
    });
    return undo;
  }
  const mutate = getShrunkBodyProperties(pres, slide, shape, after);
  if (!mutate) return null;
  return rewriteBodyProperties(
    shape.textBody!,
    requireElement(shape.source.child("txBody"), "txBody"),
    mutate,
  );
}

async function applyOperation(
  presentation: PresentationData,
  op: EditOperation,
): Promise<EditResult> {
  switch (op.type) {
    case "setTextRun":
      return applySetTextRun(presentation, op);
    case "setTextBody":
      return dropUnusedLinks(presentation, op, () =>
        applySetTextBody(presentation, op),
      );
    case "setNodeTransform":
      return applySetNodeTransform(presentation, op);
    case "setSolidFill":
      return applySetSolidFill(presentation, op);
    case "deleteNode":
      return applyDeleteNode(presentation, op);
    case "moveSlide":
      return applyMoveSlide(presentation, op);
    case "duplicateSlide":
      return applyDuplicateSlide(presentation, op);
    case "deleteSlide":
      return applyDeleteSlide(presentation, op);
    case "setTextStyle":
      return dropUnusedLinks(presentation, op, () =>
        applySetTextStyle(presentation, op),
      );
    case "setParagraphStyle":
      return applySetParagraphStyle(presentation, op);
    case "setTextBoxStyle":
      return applySetTextBoxStyle(presentation, op);
    case "addSlide":
      return applyAddSlide(presentation, op);
    case "setSlideLayout":
      return applySetSlideLayout(presentation, op);
    case "setSlideBackground":
      return applySetSlideBackground(presentation, op);
    case "duplicateNode":
      return applyDuplicateNode(presentation, op);
    case "reorderNode":
      return applyReorderNode(presentation, op);
    case "groupNodes":
      return applyGroupNodes(presentation, op);
    case "ungroupNode":
      return applyUngroupNode(presentation, op);
    case "addImage":
      return applyAddImage(presentation, op);
    case "pasteNodes":
      return applyPasteNodes(presentation, op);
    case "addTextBox":
      return applyAddTextBox(presentation, op);
    case "addShape":
      return applyAddShape(presentation, op);
    case "setOutline":
      return applySetOutline(presentation, op);
    case "addTable":
      return applyAddTable(presentation, op);
    case "setTableGrid":
      return applySetTableGrid(presentation, op);
    case "setTableCellStyle":
      return applySetTableCellStyle(presentation, op);
    case "setTableOptions":
      return applySetTableOptions(presentation, op);
    case "mergeTableCells":
      return applyMergeTableCells(presentation, op);
    case "splitTableCell":
      return applySplitTableCell(presentation, op);
    case "insertTableRow":
      return applyInsertTableRow(presentation, op);
    case "deleteTableRow":
      return applyDeleteTableRow(presentation, op);
    case "insertTableColumn":
      return applyInsertTableColumn(presentation, op);
    case "deleteTableColumn":
      return applyDeleteTableColumn(presentation, op);
    case "batch":
      return applyBatch(presentation, op);
  }
}

async function applyBatch(
  presentation: PresentationData,
  op: BatchOperation,
): Promise<EditResult> {
  const results: EditResult[] = [];
  try {
    for (const subOp of op.operations) {
      results.push(await applyEdit(presentation, subOp));
    }
  } catch (error) {
    for (const result of results.reverse()) result.undo();
    throw error;
  }

  const affected = new Set<string>();
  for (const result of results) {
    for (const slideId of result.affectedSlideIds) affected.add(slideId);
  }

  return {
    affectedSlideIds: [...affected],
    undo: () => {
      for (let i = results.length - 1; i >= 0; i--) results[i].undo();
    },
    createdSlideId: results.reduce<string | undefined>(
      (id, result) => result.createdSlideId ?? id,
      undefined,
    ),
    createdNodeIds: results.some((result) => result.createdNodeIds)
      ? results.flatMap((result) => result.createdNodeIds ?? [])
      : undefined,
  };
}

const PRESENTATION_PATH = "ppt/presentation.xml";
const PRESENTATION_RELS_PATH = "ppt/_rels/presentation.xml.rels";
const CONTENT_TYPES_PATH = "[Content_Types].xml";
const EMPTY_RELS = `${XML_DECLARATION}<Relationships xmlns="${RELS_NS}"/>`;
const SLIDE_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide";
const SLIDE_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.presentationml.slide+xml";

function requirePkg(pres: PresentationData): PptxPackage {
  if (!pres.sourcePackage) {
    throw new Error(
      "applyEdit: presentation was parsed without package retention. " +
        "Parse the zip with { keepSourcePackage: true } to enable editing.",
    );
  }
  return pres.sourcePackage;
}

function findSlide(pres: PresentationData, slideId: string): SlideData {
  const slide = pres.slides.find((s) => s.id === slideId);
  if (!slide) throw new Error(`applyEdit: unknown slide "${slideId}".`);
  return slide;
}

function findMatch(
  pres: PresentationData,
  slide: SlideData,
  nodeId: string,
): SlideNodeMatch {
  const match = findNodeOnSlide(pres, slide, nodeId);
  if (!match)
    throw new Error(`applyEdit: no node "${nodeId}" on slide "${slide.id}".`);
  return match;
}

function findNode(
  pres: PresentationData,
  slide: SlideData,
  nodeId: string,
): SlideNode {
  return findMatch(pres, slide, nodeId).node;
}

// A node's source can sit deeper than its shape tree element, such as the
// fallback picture inside an OLE object's frame.
function shapeElementOf(node: SlideNode): Element {
  let element = requireElement(node.source, "node element");
  while (
    element.parentElement &&
    element.parentElement.localName !== "spTree" &&
    element.parentElement.localName !== "grpSp"
  ) {
    element = element.parentElement;
  }
  return element;
}

// Brings the outermost group's model up to date after its XML changed.
function syncGroups(
  slide: SlideData,
  [outermost]: GroupNodeData[],
): () => void {
  const read = ({
    position,
    size,
    childOffset,
    childExtent,
    children,
  }: GroupNodeData) => ({
    position,
    size,
    childOffset,
    childExtent,
    children,
  });
  const previous = read(outermost);
  Object.assign(outermost, read(parseGroupNode(outermost.source)));
  forgetGroupChildren(slide);
  return () => {
    Object.assign(outermost, previous);
    forgetGroupChildren(slide);
  };
}

function fitGroups(slide: SlideData, parents: GroupNodeData[]): () => void {
  const undos = [...parents]
    .reverse()
    .map((group) => fitGroup(shapeElementOf(group)));
  undos.push(syncGroups(slide, parents));
  return undoAll(undos);
}

function requireElement(node: SafeXmlNode, what: string): Element {
  const element = node.element;
  if (!element) throw new Error(`applyEdit: ${what} is missing.`);
  return element;
}

function reindexSlides(pres: PresentationData): void {
  pres.slideToLayout.clear();
  for (let i = 0; i < pres.slides.length; i++) {
    const slide = pres.slides[i];
    slide.index = i;
    if (slide.layoutIndex) {
      pres.slideToLayout.set(i, slide.layoutIndex);
    }
  }
}

interface TextTarget {
  textBody: TextBody;
  txBody: SafeXmlNode;
}

function findTextTarget(
  pres: PresentationData,
  slide: SlideData,
  nodeId: string,
  cell: TableCellAddress | undefined,
): TextTarget {
  const node = findNode(pres, slide, nodeId);
  if (node.nodeType === "table" && cell) {
    const table = node as TableNodeData;
    const modelCell = table.rows[cell.row]?.cells[cell.column];
    const tc = node.source
      .child("graphic")
      .child("graphicData")
      .child("tbl")
      .children("tr")
      [cell.row]?.children("tc")[cell.column];
    const txBody = tc?.child("txBody");
    if (
      !modelCell ||
      modelCell.hMerge ||
      modelCell.vMerge ||
      !modelCell.textBody ||
      !txBody?.exists()
    ) {
      throw new Error(
        `applyEdit: no editable cell at row ${cell.row}, column ${cell.column} in table "${nodeId}".`,
      );
    }
    return { textBody: modelCell.textBody, txBody };
  }
  if (node.nodeType !== "shape" || !node.textBody || cell) {
    throw new Error(`applyEdit: node "${nodeId}" has no editable text body.`);
  }
  return {
    textBody: (node as ShapeNodeData).textBody!,
    txBody: node.source.child("txBody"),
  };
}

const RUN_LOCAL_NAMES = new Set(["r", "br", "tab", "fld"]);

function applySetTextRun(
  pres: PresentationData,
  op: SetTextRunOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { textBody, txBody } = findTextTarget(pres, slide, op.nodeId, op.cell);

  const paragraph = textBody.paragraphs[op.paragraphIndex];
  const run = paragraph?.runs[op.runIndex];
  if (!paragraph || !run) {
    throw new Error(
      `applyEdit: no run at paragraph ${op.paragraphIndex}, run ${op.runIndex} in node "${op.nodeId}".`,
    );
  }

  // The model's runs array is built from an in-order scan of r/br/tab/fld
  // children, so runIndex maps onto the same scan of the XML.
  const pNode = txBody.children("p")[op.paragraphIndex];
  const runNodes = (pNode?.allChildren() ?? []).filter((c) =>
    RUN_LOCAL_NAMES.has(c.localName),
  );
  const runNode = runNodes[op.runIndex];
  if (!runNode) {
    throw new Error(
      `applyEdit: run XML not found for paragraph ${op.paragraphIndex}.`,
    );
  }
  if (runNode.localName !== "r" && runNode.localName !== "fld") {
    throw new Error(
      `applyEdit: cannot set text on a <a:${runNode.localName}> (break/tab) run.`,
    );
  }

  const runElement = requireElement(runNode, "run element");
  let tElement = runNode.child("t").element;
  if (!tElement) {
    tElement = runElement.ownerDocument.createElementNS(A_NS, "a:t");
    insertChild(runElement, tElement, null);
  }

  const prevText = run.text;
  tElement.textContent = op.text;
  run.text = op.text;
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      tElement.textContent = prevText;
      run.text = prevText;
      sourcePackage.markDirty(slide.id);
    },
  };
}

function copyRunProperties(
  source: Element,
  name: "a:rPr" | "a:endParaRPr",
): Element {
  const copy = source.ownerDocument.createElementNS(A_NS, name);
  for (const attr of source.attributes) {
    if (!attr.name.startsWith("xmlns"))
      copy.setAttribute(attr.name, attr.value);
  }
  for (const child of source.childNodes)
    copy.appendChild(child.cloneNode(true));
  return copy;
}

// `getElementsByTagNameNS` namespace matching is unreliable in some DOM
// implementations; happy-dom misses the paragraphs entirely.
function childParagraphs(txBodyElement: Element): Element[] {
  return Array.from(txBodyElement.children).filter(
    (child) => child.localName === "p",
  );
}

function applySetTextBody(
  pres: PresentationData,
  op: SetTextBodyOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { textBody, txBody } = findTextTarget(pres, slide, op.nodeId, op.cell);

  const prevParagraphs = textBody.paragraphs;

  const txBodyElement = requireElement(txBody, "txBody");
  const doc = txBodyElement.ownerDocument;

  const origParagraphElements = childParagraphs(txBodyElement);
  const origParagraphs = prevParagraphs;

  const origRunElements: Element[][] = [];
  for (const paragraphElement of origParagraphElements) {
    const runElements: Element[] = [];
    for (const child of Array.from(paragraphElement.children)) {
      if (RUN_LOCAL_NAMES.has(child.localName)) {
        runElements.push(child);
      }
    }
    origRunElements.push(runElements);
  }

  for (const paragraphElement of origParagraphElements) {
    removeChild(paragraphElement);
  }

  const newParagraphs: TextParagraph[] = [];

  for (const opPara of op.paragraphs) {
    const paragraphElement = doc.createElementNS(A_NS, "a:p");

    let level = 0;
    let pPrNode: SafeXmlNode | undefined;
    let endParaRPrNode: SafeXmlNode | undefined;
    if (
      opPara.sourceParagraphIndex >= 0 &&
      opPara.sourceParagraphIndex < origParagraphs.length
    ) {
      const srcPara = origParagraphs[opPara.sourceParagraphIndex];
      level = srcPara.level;
      if (srcPara.properties?.element) {
        paragraphElement.appendChild(
          srcPara.properties.element.cloneNode(true),
        );
        pPrNode = new SafeXmlNode(
          paragraphElement.getElementsByTagNameNS(A_NS, "pPr")[0],
        );
      }
      if (srcPara.endParaRPr?.element) {
        endParaRPrNode = new SafeXmlNode(
          srcPara.endParaRPr.element.cloneNode(true) as Element,
        );
      }
    }

    const runs: TextRun[] = [];

    function resolveDefaultRPr(srcParaIdx: number): Element | null {
      if (srcParaIdx < 0 || srcParaIdx >= origParagraphs.length) return null;
      const srcRuns = origRunElements[srcParaIdx];
      if (!srcRuns || srcRuns.length === 0) return null;
      const firstRunElement = srcRuns[0];
      const rPr = firstRunElement.getElementsByTagNameNS(A_NS, "rPr")[0];
      return rPr ?? null;
    }

    // When the source paragraph has no runs at all, PowerPoint takes the
    // formatting for newly typed text from a:endParaRPr. Convert it into an
    // a:rPr (same attributes and children, different element name) so new
    // runs keep the paragraph's pending-text size/color/font.
    function endParaRPrAsRPr(srcParaIdx: number): Element | null {
      if (srcParaIdx < 0 || srcParaIdx >= origParagraphs.length) return null;
      const src = origParagraphs[srcParaIdx].endParaRPr?.element;
      return src ? copyRunProperties(src, "a:rPr") : null;
    }

    // A line feed inside `a:t` shows as a space, and Office copies soft breaks as
    // vertical tabs, so each becomes an `a:br`. XML can't hold other control characters.
    const opRuns = opPara.runs.flatMap((run) =>
      run.text
        .replace(/\v/g, "\n")
        .replace(/(?![\t\n])\p{Cc}/gu, "")
        .split(/(\n)/)
        .filter((text, _, parts) => text || parts.length === 1)
        .map((text) => ({ ...run, text })),
    );
    for (const opRun of opRuns) {
      let rPrElement: Element | null = null;
      if (opRun.sourceRun) {
        const [srcPI, srcRI] = opRun.sourceRun;
        const srcRunElement = origRunElements[srcPI]?.[srcRI];
        if (srcRunElement) {
          rPrElement =
            srcRunElement.getElementsByTagNameNS(A_NS, "rPr")[0] ?? null;
        }
      } else {
        rPrElement =
          resolveDefaultRPr(opPara.sourceParagraphIndex) ??
          endParaRPrAsRPr(opPara.sourceParagraphIndex);
      }
      if (rPrElement && opRun.link === null) {
        rPrElement = rPrElement.cloneNode(true) as Element;
        childNamed(rPrElement, "hlinkClick")?.remove();
      }

      const isBreak = opRun.text === "\n";
      const runElement = doc.createElementNS(A_NS, isBreak ? "a:br" : "a:r");
      if (rPrElement) runElement.appendChild(rPrElement.cloneNode(true));
      if (!isBreak) {
        const tElement = doc.createElementNS(A_NS, "a:t");
        tElement.textContent = opRun.text;
        runElement.appendChild(tElement);
      }
      paragraphElement.appendChild(runElement);
      runs.push({
        text: opRun.text,
        properties: rPrElement
          ? new SafeXmlNode(runElement.getElementsByTagNameNS(A_NS, "rPr")[0])
          : undefined,
      });
    }

    if (endParaRPrNode?.element) {
      paragraphElement.appendChild(endParaRPrNode.element);
    }

    insertChild(txBodyElement, paragraphElement, null);

    newParagraphs.push({
      properties: pPrNode,
      runs,
      level,
      endParaRPr: endParaRPrNode,
    });
  }

  textBody.paragraphs = newParagraphs;
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      const currentParagraphElements = childParagraphs(txBodyElement);
      for (const paragraphElement of currentParagraphElements) {
        removeChild(paragraphElement);
      }
      for (const paragraphElement of origParagraphElements) {
        insertChild(txBodyElement, paragraphElement, null);
      }
      textBody.paragraphs = prevParagraphs;
      sourcePackage.markDirty(slide.id);
    },
  };
}

interface XfrmHandle {
  xfrmElement: Element;
  offElement: Element;
  extElement: Element;
  created: boolean;
}

// A node that inherits its transform, like a placeholder, has no xfrm of its
// own, so moving it writes a new one into the slide part.
function getOrCreateXfrm(shape: Element, label: string): XfrmHandle {
  const doc = shape.ownerDocument;
  const container = propertiesOf(shape);
  if (!container)
    throw new Error(`applyEdit: node "${label}" has no shape properties.`);
  const isFrame = shape.localName === "graphicFrame";
  const xfrmQualified = isFrame ? "p:xfrm" : "a:xfrm";
  const xfrmNs = isFrame ? P_NS : A_NS;
  const insertRef = isFrame
    ? childNamed(shape, "graphic")
    : container.firstElementChild;

  let xfrmElement = childNamed(container, "xfrm");
  const created = xfrmElement === null;
  if (!xfrmElement) {
    xfrmElement = doc.createElementNS(xfrmNs, xfrmQualified);
    insertChild(container, xfrmElement, insertRef);
  }

  let offElement = childNamed(xfrmElement, "off");
  let extElement = childNamed(xfrmElement, "ext");
  if (!offElement) {
    offElement = doc.createElementNS(A_NS, "a:off");
    insertChild(xfrmElement, offElement, xfrmElement.firstElementChild);
  }
  if (!extElement) {
    extElement = doc.createElementNS(A_NS, "a:ext");
    insertChild(xfrmElement, extElement, offElement.nextElementSibling);
  }

  return { xfrmElement, offElement, extElement, created };
}

// Tables lay out from `a:gridCol/@w` and `a:tr/@h`, not the graphicFrame
// extent, so writing the extent alone would only shrink the selection box.
function scaleTableGrid(
  table: TableNodeData,
  size: NodeSize,
): (() => void) | null {
  const tbl = table.source.child("graphic").child("graphicData").child("tbl");
  const columnElements = tbl.child("tblGrid").children("gridCol");
  const rowElements = tbl.children("tr");

  const gridW = columnElements.reduce(
    (sum, col) => sum + (col.numAttr("w") ?? 0),
    0,
  );
  const gridH = rowElements.reduce(
    (sum, row) => sum + (row.numAttr("h") ?? 0),
    0,
  );
  const scaleX = gridW > 0 ? pxToEmu(size.w) / gridW : 0;
  const scaleY = gridH > 0 ? pxToEmu(size.h) / gridH : 0;
  if (scaleX === 0 && scaleY === 0) return null;

  const prevColumns = [...table.columns];
  const prevHeights = table.rows.map((row) => row.height);
  const restore: (() => void)[] = [];

  const scaleAttr = (
    node: SafeXmlNode,
    name: string,
    scale: number,
  ): number | null => {
    const element = node.element;
    const current = node.numAttr(name);
    if (!element || current === undefined || scale === 0) return null;
    const next = Math.round(current * scale);
    const prev = element.getAttribute(name) ?? undefined;
    restore.push(() => setOrRemoveAttr(element, name, prev));
    element.setAttribute(name, String(next));
    return next;
  };

  columnElements.forEach((col, index) => {
    const next = scaleAttr(col, "w", scaleX);
    if (next !== null && index < table.columns.length)
      table.columns[index] = emuToPx(next);
  });
  rowElements.forEach((row, index) => {
    const next = scaleAttr(row, "h", scaleY);
    if (next !== null && index < table.rows.length)
      table.rows[index].height = emuToPx(next);
  });

  return () => {
    for (const undo of restore.reverse()) undo();
    table.columns = prevColumns;
    table.rows.forEach((row, index) => {
      row.height = prevHeights[index];
    });
  };
}

function getIsDrawingSharedAtOtherSize(
  pres: PresentationData,
  path: string,
  { w, h }: NodeSize,
): boolean {
  return pres.slides.some((slide) => {
    const partDir = containingDir(slide.id);
    const isLinked = [...slide.rels.values()].some(
      ({ target }) => resolveRelTarget(partDir, target) === path,
    );
    if (!isLinked) return false;
    const root = slide.nodesMaterialized
      ? slide.nodes[0]?.source.element?.ownerDocument.documentElement
      : slide.sourceXml && parseXml(slide.sourceXml).element;
    if (!root) return false;
    return descendantsNamed(root, "graphicFrame").some((element) => {
      const frame = new SafeXmlNode(element);
      if (!isDiagramFrame(frame)) return false;
      const drawing = findDiagramDrawing(frame, {
        rels: slide.rels,
        partPath: slide.id,
        diagramDrawings: pres.diagramDrawings,
      });
      if (drawing?.path !== path) return false;
      const { size } = parseBaseProps(frame);
      return Math.abs(size.w - w) >= 0.01 || Math.abs(size.h - h) >= 0.01;
    });
  });
}

// A diagram's shapes are placed in the frame's original size, which only the frame records.
// Every frame that shares the drawing scales from it, so it's only written when they agree.
function getSizedDrawing(
  pres: PresentationData,
  slide: SlideData,
  node: SlideNode,
  size: NodeSize,
): { path: string; xml: string; previousXml: string } | null {
  if (!getIsDiagram(node)) return null;
  const { w, h } = node.childExtent;
  if (Math.abs(size.w - w) < 0.01 && Math.abs(size.h - h) < 0.01) return null;
  const drawing = findDiagramDrawing(node.source, {
    rels: slide.rels,
    partPath: slide.id,
    diagramDrawings: pres.diagramDrawings,
  });
  if (!drawing) return null;
  const root = requireElement(parseXml(drawing.xml), "diagram drawing root");
  const spTree = childNamed(root, "spTree");
  const properties = spTree && childNamed(spTree, "grpSpPr");
  if (!properties) return null;
  const { childExtent } = parseGroupNode(new SafeXmlNode(spTree));
  if (childExtent.w > 0 && childExtent.h > 0) return null;
  if (getIsDrawingSharedAtOtherSize(pres, drawing.path, node.childExtent))
    return null;

  const create = elementBuilder(root.ownerDocument);
  const extent = { cx: pxToEmu(w), cy: pxToEmu(h) };
  const xfrm = create(
    "a:xfrm",
    {},
    create("a:off", { x: 0, y: 0 }),
    create("a:ext", extent),
    create("a:chOff", { x: 0, y: 0 }),
    create("a:chExt", extent),
  );
  childNamed(properties, "xfrm")?.remove();
  properties.insertBefore(xfrm, properties.firstElementChild);

  return {
    path: drawing.path,
    xml: serializePartText(root, drawing.xml),
    previousXml: drawing.xml,
  };
}

function keepDiagramSpace(
  pres: PresentationData,
  slide: SlideData,
  node: SlideNode,
  size: NodeSize,
): (() => void) | null {
  const drawing = getSizedDrawing(pres, slide, node, size);
  if (!drawing) return null;
  const write = (xml: string) => {
    pres.diagramDrawings?.set(drawing.path, xml);
    requirePkg(pres).setEntry(drawing.path, xml);
  };
  write(drawing.xml);
  return () => write(drawing.previousXml);
}

// Takes slide coordinates, like a node outside a group.
function transformGroupedNode(
  pres: PresentationData,
  slide: SlideData,
  node: SlideNode,
  parents: GroupNodeData[],
  op: SetNodeTransformOperation,
): () => void {
  const { position, size, rotation, flipH, flipV } = node;
  const frame: NodeFrame = {
    position: op.position ?? position,
    size: op.size ?? size,
    rotation: op.rotation ?? rotation,
    flipH: op.flipH ?? flipH,
    flipV: op.flipV ?? flipV,
  };
  const own = toChildSpace(parents[parents.length - 1], frame);
  // Tables and charts don't mirror with their group, so their own flips stay.
  if (node.nodeType === "table" || node.nodeType === "chart")
    Object.assign(own, { flipH: frame.flipH, flipV: frame.flipV });
  const undoSpace = keepDiagramSpace(pres, slide, node, own.size);
  const undos = [writeFrame(shapeElementOf(node), own)];
  if (undoSpace) undos.push(undoSpace);
  if (op.size && node.nodeType === "table") {
    const undoGrid = scaleTableGrid(node as TableNodeData, own.size);
    if (undoGrid) undos.push(undoGrid);
  }
  placeNode(node, frame);
  undos.push(fitGroups(slide, parents));
  return undoAll(undos);
}

function applySetNodeTransform(
  pres: PresentationData,
  op: SetNodeTransformOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { node, parents } = findMatch(pres, slide, op.nodeId);
  if (parents.length > 0) {
    const undo = transformGroupedNode(pres, slide, node, parents, op);
    sourcePackage.markDirty(slide.id);
    return {
      affectedSlideIds: [slide.id],
      undo: () => {
        undo();
        sourcePackage.markDirty(slide.id);
      },
    };
  }

  const prevModel = {
    position: { ...node.position },
    size: { ...node.size },
    rotation: node.rotation,
    flipH: node.flipH,
    flipV: node.flipV,
  };

  const { xfrmElement, offElement, extElement, created } = getOrCreateXfrm(
    shapeElementOf(node),
    node.id,
  );

  const prevAttrs = {
    x: offElement.getAttribute("x") ?? undefined,
    y: offElement.getAttribute("y") ?? undefined,
    cx: extElement.getAttribute("cx") ?? undefined,
    cy: extElement.getAttribute("cy") ?? undefined,
    rot: xfrmElement.getAttribute("rot") ?? undefined,
    flipH: xfrmElement.getAttribute("flipH") ?? undefined,
    flipV: xfrmElement.getAttribute("flipV") ?? undefined,
  };

  // A freshly created xfrm must carry the full resolved transform, not just
  // the fields being changed: the resolved model values are the source.
  const position = op.position ?? (created ? node.position : undefined);
  const size = op.size ?? (created ? node.size : undefined);

  if (position) {
    offElement.setAttribute("x", String(pxToEmu(position.x)));
    offElement.setAttribute("y", String(pxToEmu(position.y)));
    node.position = { ...position };
  }
  let undoTableGrid: (() => void) | null = null;
  let undoDiagramSpace: (() => void) | null = null;
  if (size) {
    undoDiagramSpace = keepDiagramSpace(pres, slide, node, size);
    extElement.setAttribute("cx", String(pxToEmu(size.w)));
    extElement.setAttribute("cy", String(pxToEmu(size.h)));
    if (node.nodeType === "table")
      undoTableGrid = scaleTableGrid(node as TableNodeData, size);
    node.size = { ...size };
  }
  if (op.rotation !== undefined) {
    setOrRemoveAttr(
      xfrmElement,
      "rot",
      op.rotation === 0 ? undefined : String(degToAngle(op.rotation)),
    );
    node.rotation = op.rotation;
  }
  if (op.flipH !== undefined) {
    setOrRemoveAttr(xfrmElement, "flipH", op.flipH ? "1" : undefined);
    node.flipH = op.flipH;
  }
  if (op.flipV !== undefined) {
    setOrRemoveAttr(xfrmElement, "flipV", op.flipV ? "1" : undefined);
    node.flipV = op.flipV;
  }

  // Groups created without an xfrm need a child space matching the resolved
  // extent so children keep rendering 1:1.
  if (created && getIsShapeGroup(node)) {
    const group = node;
    const doc = xfrmElement.ownerDocument;
    const chOff = doc.createElementNS(A_NS, "a:chOff");
    chOff.setAttribute("x", offElement.getAttribute("x") ?? "0");
    chOff.setAttribute("y", offElement.getAttribute("y") ?? "0");
    const chExt = doc.createElementNS(A_NS, "a:chExt");
    chExt.setAttribute("cx", extElement.getAttribute("cx") ?? "0");
    chExt.setAttribute("cy", extElement.getAttribute("cy") ?? "0");
    insertChild(xfrmElement, chOff, extElement.nextElementSibling);
    insertChild(xfrmElement, chExt, chOff.nextElementSibling);
    group.childOffset = { ...node.position };
    group.childExtent = { ...node.size };
  }

  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undoTableGrid?.();
      undoDiagramSpace?.();
      if (created) {
        removeChild(xfrmElement);
      } else {
        setOrRemoveAttr(offElement, "x", prevAttrs.x);
        setOrRemoveAttr(offElement, "y", prevAttrs.y);
        setOrRemoveAttr(extElement, "cx", prevAttrs.cx);
        setOrRemoveAttr(extElement, "cy", prevAttrs.cy);
        setOrRemoveAttr(xfrmElement, "rot", prevAttrs.rot);
        setOrRemoveAttr(xfrmElement, "flipH", prevAttrs.flipH);
        setOrRemoveAttr(xfrmElement, "flipV", prevAttrs.flipV);
      }
      node.position = prevModel.position;
      node.size = prevModel.size;
      node.rotation = prevModel.rotation;
      node.flipH = prevModel.flipH;
      node.flipV = prevModel.flipV;
      sourcePackage.markDirty(slide.id);
    },
  };
}

// spPr children that come after `a:ln` in the schema sequence.
const AFTER_LINE_LOCAL_NAMES = new Set([
  "effectLst",
  "effectDag",
  "scene3d",
  "sp3d",
  "extLst",
]);
// spPr children that come after the fill in the schema sequence.
const AFTER_FILL_LOCAL_NAMES = new Set(["ln", ...AFTER_LINE_LOCAL_NAMES]);

function applySetSolidFill(
  pres: PresentationData,
  op: SetSolidFillOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const node = findNode(pres, slide, op.nodeId);

  if (node.nodeType !== "shape") {
    throw new Error(
      `applyEdit: setSolidFill only supports shape nodes, got "${node.nodeType}".`,
    );
  }
  const shape = node as ShapeNodeData;

  const color = parseHexColor(op.color);

  const spPrElement = requireElement(
    node.source.child("spPr"),
    `spPr of node "${node.id}"`,
  );
  const oldFill = firstChildIn(spPrElement, FILL_NAMES);
  const insertRef = oldFill
    ? oldFill.nextElementSibling
    : firstChildIn(spPrElement, AFTER_FILL_LOCAL_NAMES);
  if (oldFill) removeChild(oldFill);

  const newFill = solidFillElement(spPrElement.ownerDocument, color);
  insertChild(spPrElement, newFill, insertRef);

  const prevFill = shape.fill;
  shape.fill = new SafeXmlNode(newFill);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      const ref = newFill.nextElementSibling;
      removeChild(newFill);
      if (oldFill) insertChild(spPrElement, oldFill, ref);
      shape.fill = prevFill;
      sourcePackage.markDirty(slide.id);
    },
  };
}

// rPr children that come after `a:hlinkClick` in the schema sequence.
const RPR_AFTER_LINK_LOCAL_NAMES = new Set(["hlinkMouseOver", "rtl", "extLst"]);
// rPr children that come after `a:latin` in the schema sequence.
const RPR_AFTER_LATIN_LOCAL_NAMES = new Set([
  "ea",
  "cs",
  "sym",
  "hlinkClick",
  ...RPR_AFTER_LINK_LOCAL_NAMES,
]);
// rPr children that come after `a:highlight` in the schema sequence.
const RPR_AFTER_HIGHLIGHT_LOCAL_NAMES = new Set([
  "uLnTx",
  "uLn",
  "uFillTx",
  "uFill",
  "latin",
  ...RPR_AFTER_LATIN_LOCAL_NAMES,
]);
// rPr children that come after the fill in the schema sequence.
const RPR_AFTER_FILL_LOCAL_NAMES = new Set([
  "effectLst",
  "effectDag",
  "highlight",
  ...RPR_AFTER_HIGHLIGHT_LOCAL_NAMES,
]);

// Character formatting with its link already added to the slide's relationships.
type RunStyle = Omit<TextStyle, "link"> & { link?: LinkRel | null };

function parseHexColor(value: string): string {
  const match = /^#?([0-9a-fA-F]{6})$/.exec(value);
  if (!match) {
    throw new Error(
      `applyEdit: invalid color "${value}"; expected 6-digit hex.`,
    );
  }
  return match[1].toUpperCase();
}

function solidFillElement(doc: Document, color: string): Element {
  const solidFill = doc.createElementNS(A_NS, "a:solidFill");
  const srgb = doc.createElementNS(A_NS, "a:srgbClr");
  srgb.setAttribute("val", parseHexColor(color));
  solidFill.appendChild(srgb);
  return solidFill;
}

function runText(run: Element): string {
  return childNamed(run, "t")?.textContent ?? "";
}

// Matches the run's text length in `TextParagraph.runs`.
function runLength(run: Element): number {
  return run.localName === "br" || run.localName === "tab"
    ? 1
    : runText(run).length;
}

function splitRun(run: Element, at: number): Element {
  const text = runText(run);
  const right = run.cloneNode(true) as Element;
  childNamed(run, "t")!.textContent = text.slice(0, at);
  childNamed(right, "t")!.textContent = text.slice(at);
  run.parentNode!.insertBefore(right, run.nextSibling);
  return right;
}

function ensureRunProperties(run: Element): Element {
  const existing = childNamed(run, "rPr");
  if (existing) return existing;
  const rPr = run.ownerDocument.createElementNS(A_NS, "a:rPr");
  // rPr is the first child of a:r, a:br and a:fld.
  run.insertBefore(rPr, run.firstElementChild);
  return rPr;
}

function setBoolAttr(
  element: Element,
  name: string,
  value: boolean | undefined,
): void {
  if (value !== undefined) element.setAttribute(name, value ? "1" : "0");
}

function applyCharacterStyle(rPr: Element, style: RunStyle): void {
  const doc = rPr.ownerDocument;

  setBoolAttr(rPr, "b", style.bold);
  setBoolAttr(rPr, "i", style.italic);
  if (style.underline !== undefined)
    rPr.setAttribute("u", style.underline ? "sng" : "none");
  if (style.strikethrough !== undefined) {
    rPr.setAttribute("strike", style.strikethrough ? "sngStrike" : "noStrike");
  }
  if (style.fontSize !== undefined) {
    // OOXML allows 1–4000pt (`a:rPr@sz` 100–400000); PowerPoint rejects the rest.
    if (
      style.fontSize !== null &&
      !(style.fontSize >= 1 && style.fontSize <= 4000)
    ) {
      throw new Error(`applyEdit: invalid font size "${style.fontSize}".`);
    }
    setOrRemoveAttr(
      rPr,
      "sz",
      style.fontSize === null
        ? undefined
        : String(Math.round(style.fontSize * 100)),
    );
  }

  if (style.color !== undefined) {
    for (const child of Array.from(rPr.children)) {
      if (FILL_NAMES.has(child.localName)) child.remove();
    }
    if (style.color !== null) {
      rPr.insertBefore(
        solidFillElement(doc, style.color),
        firstChildIn(rPr, RPR_AFTER_FILL_LOCAL_NAMES),
      );
    }
  }

  if (style.fontFamily !== undefined) {
    let latin = childNamed(rPr, "latin");
    if (style.fontFamily === null) {
      latin?.remove();
    } else {
      if (!latin) {
        latin = doc.createElementNS(A_NS, "a:latin");
        rPr.insertBefore(latin, firstChildIn(rPr, RPR_AFTER_LATIN_LOCAL_NAMES));
      }
      latin.setAttribute("typeface", style.fontFamily);
    }
  }

  if (style.highlight !== undefined) {
    childNamed(rPr, "highlight")?.remove();
    if (style.highlight !== null) {
      const highlight = doc.createElementNS(A_NS, "a:highlight");
      const srgb = doc.createElementNS(A_NS, "a:srgbClr");
      srgb.setAttribute("val", parseHexColor(style.highlight));
      highlight.appendChild(srgb);
      rPr.insertBefore(
        highlight,
        firstChildIn(rPr, RPR_AFTER_HIGHLIGHT_LOCAL_NAMES),
      );
    }
  }

  if (style.link !== undefined) {
    let link = childNamed(rPr, "hlinkClick");
    if (style.link === null) {
      link?.remove();
    } else {
      if (!link) {
        link = doc.createElementNS(A_NS, "a:hlinkClick");
        rPr.insertBefore(link, firstChildIn(rPr, RPR_AFTER_LINK_LOCAL_NAMES));
      }
      if (style.link.ids.has(link.getAttributeNS(R_NS, "id") ?? "")) return;
      link.setAttributeNS(R_NS, "r:id", style.link.id);
      // These describe the old address, and an action would still jump to its slide.
      for (const name of ["action", "tooltip", "invalidUrl"])
        link.removeAttribute(name);
    }
  }
}

function styleParagraph(
  paragraph: Element,
  from: number,
  to: number,
  style: RunStyle,
  whole: boolean,
): void {
  // The paragraph mark can't become a link, but some decks give it one.
  const { link, ...rest } = style;
  const markStyle: RunStyle =
    link === undefined ? rest : { ...rest, link: null };
  let position = 0;
  let hasRuns = false;

  for (const child of Array.from(paragraph.children)) {
    if (!RUN_LOCAL_NAMES.has(child.localName)) continue;
    hasRuns = true;
    const runStart = position;
    const runEnd = position + runLength(child);
    position = runEnd;
    if (child.localName === "tab") continue;

    if (whole) {
      applyCharacterStyle(ensureRunProperties(child), style);
      continue;
    }

    const lo = Math.max(from, runStart);
    const hi = Math.min(to, runEnd);
    if (lo >= hi) continue;

    // Fields and breaks can't be split: format them whole when touched.
    if (child.localName !== "r") {
      applyCharacterStyle(ensureRunProperties(child), style);
      continue;
    }

    let target = child;
    let targetStart = runStart;
    if (lo > targetStart) {
      target = splitRun(target, lo - targetStart);
      targetStart = lo;
    }
    if (hi < runEnd) splitRun(target, hi - targetStart);
    applyCharacterStyle(ensureRunProperties(target), style);
  }

  // The paragraph mark carries the formatting for text typed at the end of
  // the paragraph, and for an empty paragraph's first keystroke.
  let endParaRPr = childNamed(paragraph, "endParaRPr");
  if (!endParaRPr && !hasRuns) {
    endParaRPr = paragraph.ownerDocument.createElementNS(A_NS, "a:endParaRPr");
    paragraph.appendChild(endParaRPr);
  }
  if (endParaRPr && (whole || to >= position))
    applyCharacterStyle(endParaRPr, markStyle);
}

function paragraphSpans(
  paragraphCount: number,
  range: TextRange | undefined,
): [index: number, from: number, to: number][] {
  if (!range) {
    return Array.from({ length: paragraphCount }, (_, index) => [
      index,
      0,
      Infinity,
    ]);
  }
  let { start, end } = range;
  if (
    start.paragraphIndex > end.paragraphIndex ||
    (start.paragraphIndex === end.paragraphIndex && start.offset > end.offset)
  ) {
    [start, end] = [end, start];
  }
  if (start.paragraphIndex < 0 || end.paragraphIndex >= paragraphCount) {
    throw new Error(
      `applyEdit: text range paragraphs ${start.paragraphIndex}-${end.paragraphIndex} are out of bounds.`,
    );
  }
  const spans: [number, number, number][] = [];
  for (let index = start.paragraphIndex; index <= end.paragraphIndex; index++) {
    spans.push([
      index,
      index === start.paragraphIndex ? start.offset : 0,
      index === end.paragraphIndex ? end.offset : Infinity,
    ]);
  }
  return spans;
}

// Each `a:p` is cloned, mutated detached, and swapped in, so undo is a swap
// back and the model paragraph is re-parsed from the clone.
function rewriteParagraphs(
  pres: PresentationData,
  slideId: string,
  nodeId: string,
  cell: TableCellAddress | undefined,
  rewrite: (
    paragraphCount: number,
  ) => [index: number, mutate: (paragraph: Element) => void][],
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, slideId);
  const { textBody, txBody } = findTextTarget(pres, slide, nodeId, cell);
  const txBodyElement = requireElement(txBody, "txBody");
  const paragraphElements = childParagraphs(txBodyElement);

  const prevParagraphs = textBody.paragraphs;
  const nextParagraphs = [...prevParagraphs];
  const swaps: [original: Element, clone: Element][] = [];

  for (const [index, mutate] of rewrite(paragraphElements.length)) {
    const original = paragraphElements[index];
    if (!original) continue;
    const clone = original.cloneNode(true) as Element;
    mutate(clone);
    insertChild(txBodyElement, clone, original);
    removeChild(original);
    nextParagraphs[index] = parseParagraph(new SafeXmlNode(clone));
    swaps.push([original, clone]);
  }

  textBody.paragraphs = nextParagraphs;
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      for (const [original, clone] of swaps.reverse()) {
        insertChild(txBodyElement, original, clone);
        removeChild(clone);
      }
      textBody.paragraphs = prevParagraphs;
      sourcePackage.markDirty(slide.id);
    },
  };
}

async function applySetTextStyle(
  pres: PresentationData,
  op: SetTextStyleOperation,
): Promise<EditResult> {
  // Fails on a bad value before any paragraph is touched.
  const { link: rawLink, ...style } = op.style;
  const link = rawLink?.trim() ?? rawLink;
  if (style.color) parseHexColor(style.color);
  if (style.highlight) parseHexColor(style.highlight);
  if (
    typeof link === "string" &&
    (/\s/.test(link) || !isAllowedExternalUrl(link))
  )
    throw new Error(`applyEdit: invalid link "${link}".`);

  const slide = findSlide(pres, op.slideId);
  findTextTarget(pres, slide, op.nodeId, op.cell);
  const added = link ? await addLinkRel(pres, slide, link) : null;
  try {
    const result = rewriteParagraphs(
      pres,
      op.slideId,
      op.nodeId,
      op.cell,
      (count) =>
        paragraphSpans(count, op.range).map(([index, from, to]) => [
          index,
          (paragraph) =>
            styleParagraph(
              paragraph,
              from,
              to,
              { ...style, link: added ?? (link === null ? null : undefined) },
              !op.range,
            ),
        ]),
    );
    return {
      ...result,
      undo: () => {
        result.undo();
        added?.undo();
      },
    };
  } catch (error) {
    added?.undo();
    throw error;
  }
}

function applySetTextBoxStyle(
  pres: PresentationData,
  op: SetTextBoxStyleOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { textBody, txBody } = findTextTarget(
    pres,
    slide,
    op.nodeId,
    undefined,
  );
  const undo = rewriteBodyProperties(
    textBody,
    requireElement(txBody, "txBody"),
    (bodyPr) => applyTextBoxStyle(bodyPr, op.style),
  );
  sourcePackage.markDirty(slide.id);
  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undo();
      sourcePackage.markDirty(slide.id);
    },
  };
}

/** Returns a shape's vertical alignment and autofit, inherited values included. */
export function getTextBoxStyle(
  pres: PresentationData,
  slideId: string,
  nodeId: string,
): ResolvedTextBoxStyle {
  const slide = findSlide(pres, slideId);
  return resolveTextBoxStyle(
    findTextTarget(pres, slide, nodeId, undefined).textBody,
  );
}

function getParagraphStyleScope(
  pres: PresentationData,
  slide: SlideData,
): ParagraphStyleScope {
  const { layout, master } = getSlideTemplates(pres, slide);
  return { presentation: pres, layout, master };
}

function applySetParagraphStyle(
  pres: PresentationData,
  op: SetParagraphStyleOperation,
): EditResult {
  // Fails on a bad value before any paragraph is touched.
  validateParagraphStyle(op.style);
  const slide = findSlide(pres, op.slideId);
  const { textBody } = findTextTarget(pres, slide, op.nodeId, op.cell);
  const { placeholder } = findNode(pres, slide, op.nodeId);
  const scope = getParagraphStyleScope(pres, slide);
  const { paragraphs } = textBody;
  return rewriteParagraphs(pres, op.slideId, op.nodeId, op.cell, (count) =>
    paragraphSpans(count, op.range).map(([index]) => [
      index,
      (element) =>
        applyParagraphStyle(element, op.style, paragraphs[index], (level) =>
          mergeInheritedParagraphStyle(scope, textBody, level, placeholder),
        ),
    ]),
  );
}

/** Returns the list, indent, and spacing each paragraph of a shape or table cell shows, inherited values included. */
export function getParagraphStyles(
  pres: PresentationData,
  slideId: string,
  nodeId: string,
  cell?: TableCellAddress,
): ResolvedParagraphStyle[] {
  const slide = findSlide(pres, slideId);
  const { textBody } = findTextTarget(pres, slide, nodeId, cell);
  const { placeholder } = findNode(pres, slide, nodeId);
  const scope = getParagraphStyleScope(pres, slide);
  return textBody.paragraphs.map((paragraph) =>
    resolveParagraphStyle(
      mergeParagraphStyle(scope, textBody, paragraph, placeholder),
      paragraph,
    ),
  );
}

function shapeIdsIn(element: Element): string[] {
  return descendantsNamed(element, "cNvPr").flatMap(
    (properties) => properties.getAttribute("id") || [],
  );
}

// Takes an element that has left the slide.
function removeAnimationsOf(
  pres: PresentationData,
  slide: SlideData,
  removed: Element,
): () => void {
  const spTree = requireSpTree(pres, slide);
  // Embedded objects can repeat the id of a shape that stays.
  const remaining = new Set(contentsOf(spTree).flatMap(shapeIdsIn));
  return removeAnimations(
    spTree.ownerDocument.documentElement,
    new Set(shapeIdsIn(removed).filter((id) => !remaining.has(id))),
  );
}

function applyDeleteNode(
  pres: PresentationData,
  op: DeleteNodeOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const match = findMatch(pres, slide, op.nodeId);
  const parents = [...match.parents];
  let { node } = match;
  // A group goes along with the last thing in it.
  while (
    parents.length > 0 &&
    contentsOf(shapeElementOf(parents[parents.length - 1])).length === 1
  ) {
    node = parents.pop()!;
  }

  const element = shapeElementOf(node);
  const parentElement = element.parentElement;
  if (!parentElement)
    throw new Error(
      `applyEdit: node "${op.nodeId}" is not attached to the slide.`,
    );

  const domRef = element.nextElementSibling;
  removeChild(element);
  const undoAnimations = removeAnimationsOf(pres, slide, element);

  const modelIndex = slide.nodes.indexOf(node);
  const undoModel =
    parents.length > 0
      ? fitGroups(slide, parents)
      : () => slide.nodes.splice(modelIndex, 0, node);
  if (parents.length === 0) slide.nodes.splice(modelIndex, 1);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undoModel();
      undoAnimations();
      insertChild(parentElement, element, domRef);
      sourcePackage.markDirty(slide.id);
    },
  };
}

const DEFAULT_DUPLICATE_OFFSET: NodePosition = { x: 10, y: 10 };

function descendantsNamed(root: Element, localName: string): Element[] {
  const found: Element[] = [];
  const visit = (element: Element) => {
    if (element.localName === localName) found.push(element);
    for (const child of element.children) visit(child);
  };
  visit(root);
  return found;
}

function requireSpTree(pres: PresentationData, slide: SlideData): Element {
  const root = requirePkg(pres).getXmlRoot(slide.id);
  const spTree = root?.child("cSld").child("spTree");
  if (!spTree)
    throw new Error(`applyEdit: slide part "${slide.id}" is not loaded.`);
  return requireElement(spTree, "spTree");
}

// Shape ids must be unique across the whole part.
function nextShapeId(spTree: Element): number {
  let max = 0;
  for (const cNvPr of descendantsNamed(spTree, "cNvPr")) {
    const id = Number(cNvPr.getAttribute("id"));
    if (Number.isFinite(id)) max = Math.max(max, id);
  }
  return max + 1;
}

// Connectors inside the copy are pointed at the copies, while connections to
// shapes outside it are left alone.
function renumberShapes(copy: Element, nextId: number): number {
  const ids = new Map<string, string>();
  for (const cNvPr of descendantsNamed(copy, "cNvPr")) {
    const id = String(nextId++);
    const previous = cNvPr.getAttribute("id");
    if (previous) ids.set(previous, id);
    cNvPr.setAttribute("id", id);
  }
  for (const connection of [
    ...descendantsNamed(copy, "stCxn"),
    ...descendantsNamed(copy, "endCxn"),
  ]) {
    const id = ids.get(connection.getAttribute("id") ?? "");
    if (id) connection.setAttribute("id", id);
  }
  return nextId;
}

function parseSlideShape(
  pres: PresentationData,
  slide: SlideData,
  element: Element,
): SlideNode | undefined {
  const node = parseRenderableChild(new SafeXmlNode(element), {
    rels: slide.rels,
    partPath: slide.id,
    diagramDrawings: pres.diagramDrawings,
  });
  if (node) resolveSlideNodePlaceholders(pres, slide, [node]);
  return node;
}

function parseAddedNode(
  pres: PresentationData,
  slide: SlideData,
  element: Element,
): SlideNode {
  const node = parseSlideShape(pres, slide, element);
  if (!node)
    throw new Error(
      `applyEdit: <${element.localName}> is not a renderable node.`,
    );
  return node;
}

async function applyDuplicateNode(
  pres: PresentationData,
  op: DuplicateNodeOperation,
): Promise<EditResult> {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { node, parents } = findMatch(pres, slide, op.nodeId);
  const element = shapeElementOf(node);
  const parentElement = element.parentElement;
  if (!parentElement) {
    throw new Error(
      `applyEdit: node "${op.nodeId}" is not attached to the slide.`,
    );
  }

  const copy = element.cloneNode(true) as Element;
  if (!descendantsNamed(copy, "graphicFrame").some(getIsDrawnBySlide))
    for (const object of descendantsNamed(copy, "oleObj"))
      object.removeAttribute("spid");
  const partChanges: PartChange[] = [];
  const relIds = new Set([
    ...relationshipIdsIn(copy),
    ...diagramDrawingIdsIn(pres, slide, copy),
  ]);
  const owned = await copyOwnedParts(
    pres,
    slide.id,
    new Map([...slide.rels].filter(([id]) => relIds.has(id))),
  );
  if (Object.keys(owned.relationships).length > 0)
    replaceRelIds(
      copy,
      await addClipboardRels(pres, slide, owned, partChanges),
    );
  renumberShapes(copy, nextShapeId(requireSpTree(pres, slide)));
  insertChild(parentElement, copy, element.nextElementSibling);

  const copyNode = parseAddedNode(pres, slide, copy);
  let undoModel = () => {
    slide.nodes.splice(slide.nodes.indexOf(copyNode), 1);
  };
  if (parents.length > 0) undoModel = syncGroups(slide, parents);
  else slide.nodes.splice(slide.nodes.indexOf(node) + 1, 0, copyNode);

  // The copy gets its full transform: an inherited placeholder position has to
  // become its own before it can be offset.
  const offset = op.offset ?? DEFAULT_DUPLICATE_OFFSET;
  const transform = applySetNodeTransform(pres, {
    type: "setNodeTransform",
    slideId: slide.id,
    nodeId: copyNode.id,
    position: { x: node.position.x + offset.x, y: node.position.y + offset.y },
    size: { ...node.size },
  });
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    createdNodeIds: [copyNode.id],
    undo: () => {
      transform.undo();
      undoModel();
      removeChild(copy);
      for (const change of partChanges.reverse()) change.undo();
      sourcePackage.markDirty(slide.id);
    },
  };
}

function applyReorderNode(
  pres: PresentationData,
  op: ReorderNodeOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { node, parents } = findMatch(pres, slide, op.nodeId);
  const element = shapeElementOf(node);
  const parentElement = element.parentElement;
  if (!parentElement) {
    throw new Error(
      `applyEdit: node "${op.nodeId}" is not attached to the slide.`,
    );
  }

  const isGrouped = parents.length > 0;
  const siblings = isGrouped
    ? getShapeGroupChildren(pres, slide, parents[parents.length - 1]).map(
        shapeElementOf,
      )
    : slide.nodes.map(shapeElementOf);
  const fromIndex = siblings.indexOf(element);
  const last = siblings.length - 1;
  const toIndex = {
    front: last,
    back: 0,
    forward: Math.min(fromIndex + 1, last),
    backward: Math.max(fromIndex - 1, 0),
  }[op.order];
  if (toIndex === fromIndex) return { affectedSlideIds: [], undo: () => {} };

  // Place the element next to the node it swaps with, so XML children the
  // model doesn't render keep their places.
  const neighbor = siblings[toIndex];
  const originalNext = element.nextElementSibling;
  removeChild(element);
  insertChild(
    parentElement,
    element,
    toIndex > fromIndex ? neighbor.nextElementSibling : neighbor,
  );
  let undoModel = () => {
    slide.nodes.splice(slide.nodes.indexOf(node), 1);
    slide.nodes.splice(fromIndex, 0, node);
  };
  if (isGrouped) {
    undoModel = syncGroups(slide, parents);
  } else {
    slide.nodes.splice(fromIndex, 1);
    slide.nodes.splice(toIndex, 0, node);
  }
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undoModel();
      removeChild(element);
      insertChild(parentElement, element, originalNext);
      sourcePackage.markDirty(slide.id);
    },
  };
}

interface GroupMembers {
  nodes: SlideNode[];
  parents: GroupNodeData[];
}

function findGroupMembers(
  pres: PresentationData,
  slide: SlideData,
  nodeIds: string[],
): GroupMembers | null {
  const matches = [...new Set(nodeIds)].map((id) =>
    findNodeOnSlide(pres, slide, id),
  );
  const parents = matches[0]?.parents ?? [];
  const parent = parents[parents.length - 1];
  const nodes: SlideNode[] = [];
  for (const match of matches) {
    if (
      !match ||
      match.parents[match.parents.length - 1] !== parent ||
      match.node.placeholder ||
      match.node.nodeType === "table" ||
      getIsLocked(shapeElementOf(match.node), "noGrp")
    )
      return null;
    nodes.push(match.node);
  }
  return nodes.length > 1 ? { nodes, parents } : null;
}

/** Whether `groupNodes` accepts these nodes. */
export function canGroupNodes(
  presentation: PresentationData,
  slideId: string,
  nodeIds: string[],
): boolean {
  const slide = findSlide(presentation, slideId);
  return findGroupMembers(presentation, slide, nodeIds) !== null;
}

/** Whether `ungroupNode` accepts this node. */
export function canUngroupNode(
  presentation: PresentationData,
  slideId: string,
  nodeId: string,
): boolean {
  const slide = findSlide(presentation, slideId);
  const node = findNodeOnSlide(presentation, slide, nodeId)?.node;
  return (
    node !== undefined &&
    getIsShapeGroup(node) &&
    !getIsLocked(shapeElementOf(node), "noUngrp")
  );
}

function applyGroupNodes(
  pres: PresentationData,
  op: GroupNodesOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const members = findGroupMembers(pres, slide, op.nodeIds);
  if (!members)
    throw new Error(
      `applyEdit: nodes "${op.nodeIds.join('", "')}" can't be grouped.`,
    );

  const { parents } = members;
  const chosen = new Set(members.nodes.map(shapeElementOf));
  const parentElement = [...chosen][0].parentElement!;
  const elements = shapesIn(parentElement).filter((shape) => chosen.has(shape));
  const originalNext = elements.map((element) => element.nextElementSibling);

  const group = createGroup(
    parentElement,
    nextShapeId(requireSpTree(pres, slide)),
    getUnionBounds(
      elements.map((element) => parseBaseProps(new SafeXmlNode(element))),
    ),
    elements,
  );
  insertChild(
    parentElement,
    group,
    elements[elements.length - 1].nextElementSibling,
  );
  for (const element of elements) {
    removeChild(element);
    insertChild(group, element, null);
  }

  // As in PowerPoint, only the group can be animated. Media needs its timing to play.
  const undoAnimations = removeAnimations(
    group.ownerDocument.documentElement,
    new Set(
      elements
        .filter((element) => !getIsMedia(element))
        .map((element) => shapeIdsIn(element)[0]),
    ),
  );

  const node = parseAddedNode(pres, slide, group);
  const previousNodes = [...slide.nodes];
  let undoModel = () => {
    slide.nodes.splice(0, slide.nodes.length, ...previousNodes);
  };
  if (parents.length > 0) {
    undoModel = syncGroups(slide, parents);
  } else {
    const grouped = new Set(members.nodes);
    const top = Math.max(
      ...members.nodes.map((member) => slide.nodes.indexOf(member)),
    );
    slide.nodes.splice(
      0,
      slide.nodes.length,
      ...previousNodes.flatMap((sibling, index) =>
        index === top ? [node] : grouped.has(sibling) ? [] : [sibling],
      ),
    );
  }
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    createdNodeIds: [node.id],
    undo: () => {
      undoModel();
      undoAnimations();
      removeChild(group);
      for (let index = elements.length - 1; index >= 0; index--) {
        removeChild(elements[index]);
        insertChild(parentElement, elements[index], originalNext[index]);
      }
      sourcePackage.markDirty(slide.id);
    },
  };
}

function applyUngroupNode(
  pres: PresentationData,
  op: UngroupNodeOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const { node, parents } = findMatch(pres, slide, op.nodeId);
  if (!getIsShapeGroup(node))
    throw new Error(`applyEdit: node "${op.nodeId}" is not a group.`);
  const group = shapeElementOf(node);
  if (getIsLocked(group, "noUngrp"))
    throw new Error(`applyEdit: group "${op.nodeId}" can't be ungrouped.`);

  const parentElement = group.parentElement!;
  const space = parseGroupNode(new SafeXmlNode(group));
  const fill = getGroupFill(group);
  const elements = contentsOf(group);
  const undos: (() => void)[] = [];
  for (const element of elements.flatMap((content) =>
    SHAPE_NAMES.has(content.localName) ? [content] : framesIn(content),
  )) {
    const child = parseGroupChildAt(
      pres,
      slide,
      space,
      new SafeXmlNode(element),
    );
    if (!child && framesIn(element).length === 0) continue;
    const placed = child ?? parseBaseProps(new SafeXmlNode(element));
    const { flipH, flipV } = placed;
    // Going through the slide is exact where a group further out is stretched unevenly.
    const frame =
      parents.length > 0
        ? toChildSpace(parents[parents.length - 1], toParentSpace(node, placed))
        : toParentSpace(space, placed);
    const isMirrored = child
      ? child.nodeType !== "table" && child.nodeType !== "chart"
      : element.localName !== "graphicFrame";
    const undoSpace = child && keepDiagramSpace(pres, slide, child, frame.size);
    if (undoSpace) undos.push(undoSpace);
    undos.push(
      writeFrame(element, isMirrored ? frame : { ...frame, flipH, flipV }),
    );
    undos.push(bakeGroupFill(element, fill));
  }

  const originalNext = elements.map((element) => element.nextElementSibling);
  const groupNext = group.nextElementSibling;
  for (const element of elements) {
    removeChild(element);
    insertChild(parentElement, element, group);
  }
  removeChild(group);
  const undoAnimations = removeAnimationsOf(pres, slide, group);

  const previousNodes = [...slide.nodes];
  let undoModel = () => {
    slide.nodes.splice(0, slide.nodes.length, ...previousNodes);
  };
  const added = elements.flatMap(
    (element) => parseSlideShape(pres, slide, element) ?? [],
  );
  if (parents.length > 0) undoModel = syncGroups(slide, parents);
  else slide.nodes.splice(slide.nodes.indexOf(node), 1, ...added);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    createdNodeIds: added.map((child) => child.id),
    undo: () => {
      undoModel();
      undoAnimations();
      insertChild(parentElement, group, groupNext);
      for (let index = elements.length - 1; index >= 0; index--) {
        removeChild(elements[index]);
        insertChild(group, elements[index], originalNext[index]);
      }
      undoAll(undos)();
      sourcePackage.markDirty(slide.id);
    },
  };
}

const IMAGE_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const IMAGE_EXTENSIONS: Record<string, string> = {
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/gif": "gif",
};

export function readImageSize(data: Uint8Array): NodeSize | undefined {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  if (data.length >= 24 && view.getUint32(0) === 0x89504e47) {
    return { w: view.getUint32(16), h: view.getUint32(20) };
  }
  if (
    data.length >= 10 &&
    data[0] === 0x47 &&
    data[1] === 0x49 &&
    data[2] === 0x46
  ) {
    return { w: view.getUint16(6, true), h: view.getUint16(8, true) };
  }
  if (data.length >= 4 && data[0] === 0xff && data[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < data.length) {
      if (data[offset] !== 0xff) return undefined;
      const marker = data[offset + 1];
      const length = view.getUint16(offset + 2);
      // SOF0-SOF15 carry the frame size; C4, C8, and CC are other segments.
      if (
        marker >= 0xc0 &&
        marker <= 0xcf &&
        marker !== 0xc4 &&
        marker !== 0xc8 &&
        marker !== 0xcc
      ) {
        return { w: view.getUint16(offset + 7), h: view.getUint16(offset + 5) };
      }
      offset += 2 + length;
    }
  }
  return undefined;
}

// An undone image or a deleted slide frees media paths in the package, but a renderer may
// still cache a blob URL under it, so a new image must not take it over.
const issuedMediaPaths = new WeakMap<PresentationData, Set<string>>();

function getIssuedMediaPaths(pres: PresentationData): Set<string> {
  let issued = issuedMediaPaths.get(pres);
  if (!issued) {
    issued = new Set();
    issuedMediaPaths.set(pres, issued);
  }
  return issued;
}

function nextMediaPath(pres: PresentationData, extension: string): string {
  const issued = getIssuedMediaPaths(pres);
  const taken = new Set([
    ...requirePkg(pres).paths(),
    ...pres.media.keys(),
    ...issued,
  ]);
  let index = 1;
  while (taken.has(`ppt/media/image${index}.${extension}`)) index++;
  const path = `ppt/media/image${index}.${extension}`;
  issued.add(path);
  return path;
}

interface PartChange {
  undo: () => void;
}

async function addMediaPart(
  pres: PresentationData,
  extension: string,
  contentType: string,
  data: Uint8Array,
): Promise<PartChange & { path: string; target: string }> {
  const sourcePackage = requirePkg(pres);
  const path = nextMediaPath(pres, extension);
  sourcePackage.setEntry(path, data);
  pres.media.set(path, data);

  const ctText = (await sourcePackage.readText(CONTENT_TYPES_PATH)) ?? "";
  const ctRoot = parseXml(ctText);
  const ctRootElement = requireElement(ctRoot, "[Content_Types].xml root");
  const hasDefault = ctRoot
    .children("Default")
    .some((entry) => entry.attr("Extension")?.toLowerCase() === extension);
  if (!hasDefault) {
    const defaultElement = ctRootElement.ownerDocument.createElementNS(
      CT_NS,
      "Default",
    );
    defaultElement.setAttribute("Extension", extension);
    defaultElement.setAttribute("ContentType", contentType);
    insertChild(ctRootElement, defaultElement, ctRootElement.firstElementChild);
    sourcePackage.setEntry(
      CONTENT_TYPES_PATH,
      serializePartText(ctRootElement, ctText),
    );
  }

  return {
    path,
    // Slides live in ppt/slides/, so media is one level up.
    target: `../media/${path.slice("ppt/media/".length)}`,
    undo: () => {
      sourcePackage.deleteEntry(path);
      pres.media.delete(path);
      if (!hasDefault) sourcePackage.setEntry(CONTENT_TYPES_PATH, ctText);
    },
  };
}

function appendRel(root: Element, id: string, entry: RelEntry): void {
  const element = root.ownerDocument.createElementNS(RELS_NS, "Relationship");
  element.setAttribute("Id", id);
  element.setAttribute("Type", entry.type);
  element.setAttribute("Target", entry.target);
  if (entry.targetMode) element.setAttribute("TargetMode", entry.targetMode);
  insertChild(root, element, null);
}

type RelsOwner = Pick<SlideData, "id" | "rels">;

async function addSlideRels(
  pres: PresentationData,
  slide: RelsOwner,
  entries: RelEntry[],
): Promise<PartChange & { ids: string[] }> {
  const sourcePackage = requirePkg(pres);
  const relsPath = relsPathFor(slide.id);
  const existingText = await sourcePackage.readText(relsPath);
  const relsText = existingText ?? EMPTY_RELS;
  const relsRootElement = requireElement(parseXml(relsText), "slide rels root");
  const taken = new Map([...slide.rels, ...parseRels(relsText)]);

  const ids = entries.map((entry) => {
    const id = nextRelId(taken);
    taken.set(id, entry);
    appendRel(relsRootElement, id, entry);
    slide.rels.set(id, entry);
    return id;
  });
  sourcePackage.setEntry(
    relsPath,
    serializePartText(relsRootElement, relsText),
  );

  return {
    ids,
    undo: () => {
      for (const id of ids) slide.rels.delete(id);
      if (existingText === undefined) sourcePackage.deleteEntry(relsPath);
      else sourcePackage.setEntry(relsPath, existingText);
    },
  };
}

const HYPERLINK_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

interface LinkRel {
  id: string;
  // Every relationship to the same address.
  ids: ReadonlySet<string>;
}

async function addLinkRel(
  pres: PresentationData,
  slide: SlideData,
  target: string,
): Promise<PartChange & LinkRel> {
  const existing = [...slide.rels].flatMap(([id, rel]) =>
    rel.type === HYPERLINK_REL_TYPE &&
    rel.target === target &&
    isExternalTargetMode(rel.targetMode)
      ? [id]
      : [],
  );
  if (existing.length > 0)
    return { id: existing[0], ids: new Set(existing), undo: () => {} };
  const { ids, undo } = await addSlideRels(pres, slide, [
    { type: HYPERLINK_REL_TYPE, target, targetMode: "External" },
  ]);
  return { id: ids[0], ids: new Set(ids), undo };
}

function linkIdsIn(txBody: SafeXmlNode): Set<string> {
  return new Set(
    descendantsNamed(requireElement(txBody, "txBody"), "hlinkClick").flatMap(
      (link) => link.getAttributeNS(R_NS, "id") || [],
    ),
  );
}

function getHasAttributeValue(element: Element, value: string): boolean {
  return (
    Array.from(element.attributes).some((attr) => attr.value === value) ||
    Array.from(element.children).some((child) =>
      getHasAttributeValue(child, value),
    )
  );
}

async function removeSlideRels(
  pres: PresentationData,
  slide: RelsOwner,
  ids: string[],
): Promise<PartChange> {
  const sourcePackage = requirePkg(pres);
  const relsPath = relsPathFor(slide.id);
  const relsText = await sourcePackage.readText(relsPath);
  if (relsText === undefined) return { undo: () => {} };
  const root = parseXml(relsText);
  for (const rel of root.children("Relationship")) {
    if (ids.includes(rel.attr("Id") ?? "")) removeChild(rel.element!);
  }
  sourcePackage.setEntry(
    relsPath,
    serializePartText(requireElement(root, "slide rels root"), relsText),
  );
  const removed = ids.map((id) => [id, slide.rels.get(id)!] as const);
  for (const id of ids) slide.rels.delete(id);
  return {
    undo: () => {
      sourcePackage.setEntry(relsPath, relsText);
      for (const [id, rel] of removed) slide.rels.set(id, rel);
    },
  };
}

// An address nothing on the slide links to anymore would stay readable in the saved file.
async function dropUnusedLinks(
  pres: PresentationData,
  { slideId, nodeId, cell }: SetTextBodyOperation | SetTextStyleOperation,
  edit: () => EditResult | Promise<EditResult>,
): Promise<EditResult> {
  const slide = findSlide(pres, slideId);
  const { txBody } = findTextTarget(pres, slide, nodeId, cell);
  const before = linkIdsIn(txBody);
  const result = await edit();
  const after = linkIdsIn(txBody);
  const spTree = requireSpTree(pres, slide);
  const unused = [...before].filter((id) => {
    const type = slide.rels.get(id)?.type;
    return (
      !after.has(id) &&
      (type === HYPERLINK_REL_TYPE || type === SLIDE_REL_TYPE) &&
      !getHasAttributeValue(spTree.ownerDocument.documentElement, id)
    );
  });
  if (unused.length === 0) return result;
  const rels = await removeSlideRels(pres, slide, unused);
  return {
    ...result,
    undo: () => {
      rels.undo();
      result.undo();
    },
  };
}

/** A relationship copied nodes refer to, with what it leads to when that's in the deck. */
export interface ClipboardRelationship {
  type: string;
  target: string;
  targetMode?: string;
  /** The image it leads to. */
  media?: { data: Uint8Array; contentType: string; extension: string };
  /** Key in `NodeClipboard.parts` of any other part it leads to. */
  part?: string;
}

/** A part copied nodes need, such as a chart, a diagram's data or an embedded workbook. */
export interface ClipboardPart {
  data: Uint8Array;
  contentType: string;
  /** The part's own relationships, keyed by id. */
  relationships: Record<string, ClipboardRelationship>;
}

/** Nodes copied off a slide, self-contained so they paste into any deck. */
export interface NodeClipboard {
  /** Each copied node's XML, in stacking order. */
  nodes: string[];
  /** Relationships the XML refers to, keyed by the ids it uses. */
  relationships: Record<string, ClipboardRelationship>;
  /** Parts other than images the nodes need, keyed by their path in the source deck. */
  parts?: Record<string, ClipboardPart>;
  /** Nodes left out because they refer to something that can't be copied (video, links to slides). */
  omittedNodeIds: string[];
}

function relationshipIdsIn(element: Element): string[] {
  const ids: string[] = [];
  const visit = (current: Element) => {
    for (const attr of Array.from(current.attributes)) {
      if (attr.namespaceURI === R_NS && attr.value) ids.push(attr.value);
    }
    for (const child of current.children) visit(child);
  };
  visit(element);
  return ids;
}

function findContentTypeOverride(
  ctRoot: SafeXmlNode,
  partPath: string,
): SafeXmlNode | undefined {
  return ctRoot
    .children("Override")
    .find((o) => resolveRelTarget("", o.attr("PartName") ?? "") === partPath);
}

function contentTypeOf(
  ctRoot: SafeXmlNode,
  partPath: string,
): string | undefined {
  const override = findContentTypeOverride(ctRoot, partPath);
  if (override) return override.attr("ContentType");
  const extension = partPath.slice(partPath.lastIndexOf(".") + 1).toLowerCase();
  return ctRoot
    .children("Default")
    .find((entry) => entry.attr("Extension")?.toLowerCase() === extension)
    ?.attr("ContentType");
}

const COPIED_PART_REL_TYPE =
  /\/(?:chart|chartEx|diagram[A-Z]\w*|package|oleObject|tags)$/;

const SHARED_PART_REL_TYPE =
  /\/(?:hyperlink|image|video|audio|media|hdphoto|model3d|font|theme|slide|slideLayout|(?:slide|notes|handout)Master)$/;

async function copyRelationship(
  source: {
    files: PptxPackage;
    media: Map<string, Uint8Array>;
    isSameDeck?: boolean;
  },
  ctRoot: SafeXmlNode,
  rel: RelEntry,
  dir: string,
  parts: Record<string, ClipboardPart>,
): Promise<ClipboardRelationship | undefined> {
  const { type, target, targetMode } = rel;
  if (isExternalTargetMode(targetMode)) return { type, target, targetMode };
  const path = resolveRelTarget(dir, target);
  const shared = source.isSameDeck
    ? { type, target: encodeURI(`/${path}`) }
    : undefined;
  if (shared && SHARED_PART_REL_TYPE.test(type)) return shared;
  if (type.endsWith("/slide")) return undefined;

  if (parts[path]) return { type, target, part: path };
  const data = source.media.get(path) ?? (await source.files.readBytes(path));
  const contentType = contentTypeOf(ctRoot, path);
  if (!data || !contentType) return shared;
  if (type === IMAGE_REL_TYPE) {
    const extension = path.slice(path.lastIndexOf(".") + 1).toLowerCase();
    return { type, target, media: { data, contentType, extension } };
  }

  const part: ClipboardPart = { data, contentType, relationships: {} };
  parts[path] = part;
  const rels = parseRels(
    (await source.files.readText(relsPathFor(path))) ?? "",
  );
  for (const [id, nested] of rels) {
    const copied = await copyRelationship(
      source,
      ctRoot,
      nested,
      containingDir(path),
      parts,
    );
    if (!copied) return undefined;
    part.relationships[id] = copied;
  }
  return { type, target, part: path };
}

type ClipboardParts = Pick<NodeClipboard, "parts" | "relationships">;
type CopiedParts = Required<ClipboardParts>;

async function copyOwnedParts(
  pres: PresentationData,
  slideId: string,
  rels: Map<string, RelEntry>,
): Promise<CopiedParts> {
  const files = requirePkg(pres);
  const ctRoot = parseXml((await files.readText(CONTENT_TYPES_PATH)) ?? "");
  const source = { files, media: pres.media, isSameDeck: true };
  const copied: CopiedParts = { parts: {}, relationships: {} };
  for (const [id, rel] of rels) {
    const relationship = await copyRelationship(
      source,
      ctRoot,
      rel,
      containingDir(slideId),
      copied.parts,
    );
    if (relationship?.part) copied.relationships[id] = relationship;
  }
  return copied;
}

// An old embedded object has no picture of its own, only a shape in the slide's VML drawing.
function getIsDrawnBySlide(frame: Element): boolean {
  return (
    descendantsNamed(frame, "oleObj").some((object) =>
      Boolean(object.getAttribute("spid")),
    ) && descendantsNamed(frame, "pic").length === 0
  );
}

// `Requires` lists prefixes in plain text, so serializing drops ones declared further up.
function declareRequiredPrefixes(copy: Element, original: Element): void {
  for (const choice of descendantsNamed(copy, "Choice")) {
    const prefixes = choice.getAttribute("Requires")?.trim().split(/\s+/) ?? [];
    for (const prefix of prefixes) {
      const uri = original.lookupNamespaceURI(prefix);
      if (uri && !choice.lookupNamespaceURI(prefix))
        choice.setAttributeNS(XMLNS_NS, `xmlns:${prefix}`, uri);
    }
  }
}

// A diagram's drawing is named by its data part, not by the frame.
function diagramDrawingIdsIn(
  pres: PresentationData,
  slide: SlideData,
  element: Element,
): string[] {
  return descendantsNamed(element, "graphicFrame").flatMap((child) => {
    const frame = new SafeXmlNode(child);
    if (!isDiagramFrame(frame)) return [];
    const drawing = findDiagramDrawing(frame, {
      rels: slide.rels,
      partPath: slide.id,
      diagramDrawings: pres.diagramDrawings,
    });
    return [...slide.rels].flatMap(([id, rel]) =>
      resolveRelTarget("ppt/slides", rel.target) === drawing?.path ? [id] : [],
    );
  });
}

/**
 * Copies nodes for `pasteNodes` in stacking order, writing out inherited or
 * grouped positions and carrying the parts they use, such as images and charts.
 */
export async function copyNodes(
  pres: PresentationData,
  slideId: string,
  nodeIds: string[],
): Promise<NodeClipboard> {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, slideId);
  materializeSlide(pres, slide);
  const serializer = new XMLSerializer();
  const files = sourcePackage.snapshot();

  // Everything is captured before the first await, since a cut deletes the
  // nodes right after copying them.
  const captured = nodeIds
    .flatMap((id) => {
      const match = findNodeOnSlide(pres, slide, id);
      return match ? [{ ...match, element: shapeElementOf(match.node) }] : [];
    })
    .sort((a, b) =>
      a.element.compareDocumentPosition(b.element) &
      a.element.DOCUMENT_POSITION_FOLLOWING
        ? -1
        : 1,
    )
    .map(({ node, parents, element }) => {
      const copy = element.cloneNode(true) as Element;
      if (parents.length > 0) {
        writeFrame(copy, node);
        const drawing = getSizedDrawing(pres, slide, node, node.size);
        if (drawing) files.setEntry(drawing.path, drawing.xml);
        bakeGroupFill(copy, getGroupFill(element.parentElement!));
      } else {
        const xfrm = getOrCreateXfrm(copy, node.id);
        if (xfrm.created) {
          xfrm.offElement.setAttribute("x", String(pxToEmu(node.position.x)));
          xfrm.offElement.setAttribute("y", String(pxToEmu(node.position.y)));
          xfrm.extElement.setAttribute("cx", String(pxToEmu(node.size.w)));
          xfrm.extElement.setAttribute("cy", String(pxToEmu(node.size.h)));
        }
      }
      declareRequiredPrefixes(copy, element);
      const isDrawnBySlide = descendantsNamed(copy, "graphicFrame").some(
        getIsDrawnBySlide,
      );
      for (const object of descendantsNamed(copy, "oleObj"))
        object.removeAttribute("spid");
      const rels = [
        ...relationshipIdsIn(copy),
        ...diagramDrawingIdsIn(pres, slide, copy),
      ].flatMap((id) => {
        const rel = slide.rels.get(id);
        return rel ? [[id, rel] as const] : [];
      });
      return {
        id: node.id,
        xml: serializer.serializeToString(copy),
        rels,
        isDrawnBySlide,
      };
    });

  const ctRoot = parseXml((await files.readText(CONTENT_TYPES_PATH)) ?? "");
  const source = { files, media: pres.media };
  const clipboard: Required<NodeClipboard> = {
    nodes: [],
    relationships: {},
    parts: {},
    omittedNodeIds: [],
  };

  for (const node of captured) {
    const relationships: Record<string, ClipboardRelationship> = {};
    const parts = { ...clipboard.parts };
    let supported = !node.isDrawnBySlide;

    for (const [id, rel] of node.rels) {
      const isCopied =
        isExternalTargetMode(rel.targetMode) ||
        rel.type === IMAGE_REL_TYPE ||
        COPIED_PART_REL_TYPE.test(rel.type);
      const copied =
        isCopied &&
        (await copyRelationship(source, ctRoot, rel, "ppt/slides", parts));
      if (!copied) {
        supported = false;
        break;
      }
      relationships[id] = copied;
    }
    if (!supported) {
      clipboard.omittedNodeIds.push(node.id);
      continue;
    }

    clipboard.nodes.push(node.xml);
    Object.assign(clipboard.relationships, relationships);
    clipboard.parts = parts;
  }
  return clipboard;
}

/** Paste nodes from `copyNodes`, from this deck or another, on top of a slide. */
export interface PasteNodesOperation {
  type: "pasteNodes";
  slideId: string;
  clipboard: NodeClipboard;
  /**
   * How far the pasted nodes sit from where they were copied, in px.
   *
   * @default { x: 0, y: 0 }
   */
  offset?: NodePosition;
}

async function findMediaPart(
  pres: PresentationData,
  data: Uint8Array,
): Promise<string | undefined> {
  const sourcePackage = requirePkg(pres);
  for (const path of sourcePackage.paths()) {
    if (!path.startsWith("ppt/media/")) continue;
    const existing =
      pres.media.get(path) ?? (await sourcePackage.readBytes(path));
    if (
      existing?.length === data.length &&
      existing.every((byte, i) => byte === data[i])
    ) {
      return path;
    }
  }
  return undefined;
}

// Numbers are kept in step, since a diagram's drawing can be found by its data's number.
function nextPartPaths(
  pres: PresentationData,
  sourcePaths: string[],
): Map<string, string> {
  const split = (path: string) => /^(.*?)(\d{0,6})(\.[^./]*)?$/.exec(path)!;
  let next = 1;
  // A deleted slide's charts and diagrams stay in the model for undo.
  for (const path of [
    ...requirePkg(pres).paths(),
    ...pres.charts.keys(),
    ...(pres.diagramDrawings?.keys() ?? []),
  ])
    next = Math.max(next, Number(split(path)[2]) + 1);
  const numbers = new Map<string, number>();
  const taken = new Set<string>();
  return new Map(
    sourcePaths.map((sourcePath) => {
      const [, stem, number, extension = ""] = split(sourcePath);
      if (!numbers.has(number)) numbers.set(number, next++);
      const pathWith = (value: number) =>
        `${stem}${value}${extension}`.replace(/[^\w./-]/g, "_");
      let path = pathWith(numbers.get(number)!);
      // Part names that differ only in case are the same part.
      if (taken.has(path.toLowerCase())) path = pathWith(next++);
      taken.add(path.toLowerCase());
      return [sourcePath, path];
    }),
  );
}

async function pasteRelationship(
  pres: PresentationData,
  rel: ClipboardRelationship,
  partPaths: Map<string, string>,
  changes: PartChange[],
): Promise<RelEntry> {
  const { type, target, targetMode, media, part } = rel;
  if (part) return { type, target: `/${partPaths.get(part)}` };
  if (!media) return { type, target, targetMode };
  const existing = await findMediaPart(pres, media.data);
  if (existing)
    return {
      type,
      target: `../media/${existing.slice("ppt/media/".length)}`,
    };
  const added = await addMediaPart(
    pres,
    media.extension,
    media.contentType,
    media.data,
  );
  changes.push(added);
  return { type, target: added.target };
}

async function addParts(
  pres: PresentationData,
  { parts = {}, relationships }: ClipboardParts,
  partPaths: Map<string, string>,
  slideRelIds: Map<string, string>,
  changes: PartChange[],
): Promise<void> {
  const sourcePackage = requirePkg(pres);
  const decoder = new TextDecoder();
  const diagramData = new Set(
    Object.values(relationships).flatMap(({ type, part }) =>
      part && type.endsWith("/diagramData") ? [part] : [],
    ),
  );
  const added: string[] = [];
  const texts = new Map<string, string>();

  for (const [sourcePath, path] of partPaths) {
    const part = parts[sourcePath];
    const relEntries = Object.entries(part.relationships);
    if (relEntries.length > 0) {
      const root = requireElement(parseXml(EMPTY_RELS), "part rels root");
      for (const [id, rel] of relEntries) {
        const entry = await pasteRelationship(pres, rel, partPaths, changes);
        if (!entry.targetMode)
          entry.target = encodeURI(
            `/${resolveRelTarget("ppt/slides", entry.target)}`,
          );
        appendRel(root, id, entry);
      }
      const relsPath = relsPathFor(path);
      texts.set(relsPath, serializePartText(root, EMPTY_RELS));
      sourcePackage.setEntry(relsPath, texts.get(relsPath)!);
      added.push(relsPath);
    }

    if (path.endsWith(".xml")) {
      let text = decoder.decode(part.data);
      if (diagramData.has(sourcePath))
        text = text.replace(
          /(<(?:\w+:)?dataModelExt\b[^>]*\srelId=")([^"]+)/,
          (match, start, id) =>
            slideRelIds.has(id) ? start + slideRelIds.get(id) : match,
        );
      texts.set(path, text);
      if (path.startsWith("ppt/diagrams/"))
        pres.diagramDrawings?.set(path, text);
    }
    const isRewritten = diagramData.has(sourcePath);
    sourcePackage.setEntry(path, isRewritten ? texts.get(path)! : part.data);
    added.push(path);
  }

  const ctText = (await sourcePackage.readText(CONTENT_TYPES_PATH)) ?? "";
  const ctRoot = parseXml(ctText);
  const ctRootElement = requireElement(ctRoot, "[Content_Types].xml root");
  for (const [sourcePath, path] of partPaths) {
    const { contentType } = parts[sourcePath];
    if (contentTypeOf(ctRoot, path) === contentType) continue;
    // A part another tool removed can leave its entry behind.
    const leftover = findContentTypeOverride(ctRoot, path)?.element;
    if (leftover) removeChild(leftover);
    const override = ctRootElement.ownerDocument.createElementNS(
      CT_NS,
      "Override",
    );
    override.setAttribute("PartName", `/${path}`);
    override.setAttribute("ContentType", contentType);
    insertChild(ctRootElement, override, null);
  }
  sourcePackage.setEntry(
    CONTENT_TYPES_PATH,
    serializePartText(ctRootElement, ctText),
  );

  for (const { type, part } of Object.values(relationships)) {
    if (!part || !type.endsWith("/chart")) continue;
    const path = partPaths.get(part)!;
    registerChart(
      pres,
      path,
      texts.get(path) ?? "",
      texts.get(relsPathFor(path)),
      (related) => texts.get(related),
    );
  }

  changes.push({
    undo: () => {
      for (const path of added) {
        sourcePackage.deleteEntry(path);
        pres.diagramDrawings?.delete(path);
        pres.charts.delete(path);
        pres.chartStyles?.delete(path);
        pres.chartColorStyles?.delete(path);
        pres.chartThemes?.delete(path);
      }
      sourcePackage.setEntry(CONTENT_TYPES_PATH, ctText);
    },
  });
}

async function addClipboardRels(
  pres: PresentationData,
  slide: SlideData,
  clipboard: ClipboardParts,
  changes: PartChange[],
): Promise<Map<string, string>> {
  const oldIds = Object.keys(clipboard.relationships);
  const partPaths = nextPartPaths(pres, Object.keys(clipboard.parts ?? {}));
  const entries: RelEntry[] = [];
  for (const id of oldIds) {
    entries.push(
      await pasteRelationship(
        pres,
        clipboard.relationships[id],
        partPaths,
        changes,
      ),
    );
  }
  const rels = await addSlideRels(pres, slide, entries);
  changes.push(rels);
  const newIds = new Map(oldIds.map((id, index) => [id, rels.ids[index]]));
  if (partPaths.size > 0)
    await addParts(pres, clipboard, partPaths, newIds, changes);
  return newIds;
}

function replaceRelIds(element: Element, newIds: Map<string, string>): void {
  for (const attr of Array.from(element.attributes)) {
    if (attr.namespaceURI === R_NS)
      attr.value = newIds.get(attr.value) ?? attr.value;
  }
  for (const child of element.children) replaceRelIds(child, newIds);
}

async function applyPasteNodes(
  pres: PresentationData,
  op: PasteNodesOperation,
): Promise<EditResult> {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  materializeSlide(pres, slide);
  const spTree = requireSpTree(pres, slide);
  const partChanges: PartChange[] = [];
  const transformChanges: PartChange[] = [];

  const newIds = await addClipboardRels(pres, slide, op.clipboard, partChanges);

  const extLst = childNamed(spTree, "extLst");
  let nextId = nextShapeId(spTree);
  const pasted: { element: Element; node: SlideNode }[] = [];
  for (const xml of op.clipboard.nodes) {
    const element = spTree.ownerDocument.importNode(
      requireElement(parseXml(xml), "node"),
      true,
    ) as Element;
    replaceRelIds(element, newIds);
    nextId = renumberShapes(element, nextId);
    insertChild(spTree, element, extLst);
    const node = parseAddedNode(pres, slide, element);
    slide.nodes.push(node);
    pasted.push({ element, node });

    if (op.offset && (op.offset.x !== 0 || op.offset.y !== 0)) {
      transformChanges.push(
        applySetNodeTransform(pres, {
          type: "setNodeTransform",
          slideId: slide.id,
          nodeId: node.id,
          position: {
            x: node.position.x + op.offset.x,
            y: node.position.y + op.offset.y,
          },
        }),
      );
    }
  }
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    createdNodeIds: pasted.map(({ node }) => node.id),
    undo: () => {
      for (const change of transformChanges.reverse()) change.undo();
      for (const { element, node } of pasted) {
        removeChild(element);
        slide.nodes.splice(slide.nodes.indexOf(node), 1);
      }
      for (const change of partChanges.reverse()) change.undo();
      sourcePackage.markDirty(slide.id);
    },
  };
}

// One line of 18pt text, plus the default insets.
const TEXT_BOX_HEIGHT = 40;

function xfrm(
  element: ElementBuilder,
  name: "a:xfrm" | "p:xfrm",
  position: NodePosition,
  size: NodeSize,
): Element {
  return element(
    name,
    {},
    element("a:off", { x: pxToEmu(position.x), y: pxToEmu(position.y) }),
    element("a:ext", { cx: pxToEmu(size.w), cy: pxToEmu(size.h) }),
  );
}

function insertNewShape(
  pres: PresentationData,
  slideId: string,
  build: (element: ElementBuilder, id: number) => Element,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, slideId);
  materializeSlide(pres, slide);
  const spTree = requireSpTree(pres, slide);

  const sp = build(elementBuilder(spTree.ownerDocument), nextShapeId(spTree));
  // extLst, when present, has to stay the last child of spTree.
  insertChild(spTree, sp, childNamed(spTree, "extLst"));
  const node = parseAddedNode(pres, slide, sp);
  slide.nodes.push(node);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    createdNodeIds: [node.id],
    undo: () => {
      removeChild(sp);
      slide.nodes.splice(slide.nodes.indexOf(node), 1);
      sourcePackage.markDirty(slide.id);
    },
  };
}

function centered(pres: PresentationData, size: NodeSize): NodePosition {
  return { x: (pres.width - size.w) / 2, y: (pres.height - size.h) / 2 };
}

function applyAddTextBox(
  pres: PresentationData,
  op: AddTextBoxOperation,
): EditResult {
  const size = op.size ?? { w: pres.width / 3, h: TEXT_BOX_HEIGHT };
  const position = op.position ?? centered(pres, size);
  return insertNewShape(pres, op.slideId, (element, id) => {
    const paragraph = op.text
      ? element(
          "a:p",
          {},
          element(
            "a:r",
            {},
            element("a:rPr", { lang: "en-US" }),
            element("a:t"),
          ),
          element("a:endParaRPr", { lang: "en-US" }),
        )
      : element("a:p", {}, element("a:endParaRPr", { lang: "en-US" }));
    const text = paragraph.getElementsByTagNameNS(A_NS, "t")[0];
    if (text) text.textContent = op.text ?? "";
    return element(
      "p:sp",
      {},
      element(
        "p:nvSpPr",
        {},
        element("p:cNvPr", { id, name: `TextBox ${id - 1}` }),
        element("p:cNvSpPr", { txBox: "1" }),
        element("p:nvPr"),
      ),
      element(
        "p:spPr",
        {},
        xfrm(element, "a:xfrm", position, size),
        element("a:prstGeom", { prst: "rect" }, element("a:avLst")),
        element("a:noFill"),
      ),
      element(
        "p:txBody",
        {},
        element(
          "a:bodyPr",
          { wrap: "square", rtlCol: "0" },
          element("a:spAutoFit"),
        ),
        element("a:lstStyle"),
        paragraph,
      ),
    );
  });
}

const PRESET_NAME = /^[a-zA-Z0-9]+$/;

function applyAddShape(
  pres: PresentationData,
  op: AddShapeOperation,
): EditResult {
  if (!PRESET_NAME.test(op.geometry)) {
    throw new Error(
      `applyEdit: "${op.geometry}" is not a preset geometry name.`,
    );
  }
  const side = pres.width / 4;
  const size = op.size ?? { w: side, h: side };
  const position = op.position ?? centered(pres, size);
  const name = op.geometry.charAt(0).toUpperCase() + op.geometry.slice(1);
  return insertNewShape(pres, op.slideId, (element, id) =>
    element(
      "p:sp",
      {},
      element(
        "p:nvSpPr",
        {},
        element("p:cNvPr", { id, name: `${name} ${id - 1}` }),
        element("p:cNvSpPr"),
        element("p:nvPr"),
      ),
      element(
        "p:spPr",
        {},
        xfrm(element, "a:xfrm", position, size),
        element("a:prstGeom", { prst: op.geometry }, element("a:avLst")),
      ),
      element(
        "p:style",
        {},
        element(
          "a:lnRef",
          { idx: "2" },
          element(
            "a:schemeClr",
            { val: "accent1" },
            element("a:shade", { val: "50000" }),
          ),
        ),
        element(
          "a:fillRef",
          { idx: "1" },
          element("a:schemeClr", { val: "accent1" }),
        ),
        element(
          "a:effectRef",
          { idx: "0" },
          element("a:schemeClr", { val: "accent1" }),
        ),
        element(
          "a:fontRef",
          { idx: "minor" },
          element("a:schemeClr", { val: "lt1" }),
        ),
      ),
      element(
        "p:txBody",
        {},
        element("a:bodyPr", { rtlCol: "0", anchor: "ctr" }),
        element("a:lstStyle"),
        element(
          "a:p",
          {},
          element("a:pPr", { algn: "ctr" }),
          element("a:endParaRPr", { lang: "en-US" }),
        ),
      ),
    ),
  );
}

const TABLE_URI = "http://schemas.openxmlformats.org/drawingml/2006/table";
const DEFAULT_TABLE_STYLE_ID = "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}";
const TABLE_ROW_HEIGHT = 40;
const MAX_TABLE_TRACKS = 75;

function applyAddTable(
  pres: PresentationData,
  op: AddTableOperation,
): EditResult {
  for (const count of [op.rows, op.columns]) {
    if (!Number.isInteger(count) || count < 1 || count > MAX_TABLE_TRACKS) {
      throw new Error(
        `applyEdit: invalid table size ${op.rows}x${op.columns}.`,
      );
    }
  }
  const size = op.size ?? {
    w: (pres.width * 2) / 3,
    h: op.rows * TABLE_ROW_HEIGHT,
  };
  const position = op.position ?? centered(pres, size);
  const styleId = pres.tableStyles?.attr("def") || DEFAULT_TABLE_STYLE_ID;
  const columnWidth = String(pxToEmu(size.w / op.columns));
  const rowHeight = String(pxToEmu(size.h / op.rows));

  return insertNewShape(pres, op.slideId, (element, id) => {
    const cell = () =>
      element(
        "a:tc",
        {},
        element(
          "a:txBody",
          {},
          element("a:bodyPr"),
          element("a:lstStyle"),
          element("a:p", {}, element("a:endParaRPr", { lang: "en-US" })),
        ),
        element("a:tcPr"),
      );
    const tableStyleId = element("a:tableStyleId");
    tableStyleId.textContent = styleId;
    return element(
      "p:graphicFrame",
      {},
      element(
        "p:nvGraphicFramePr",
        {},
        element("p:cNvPr", { id, name: `Table ${id - 1}` }),
        element(
          "p:cNvGraphicFramePr",
          {},
          element("a:graphicFrameLocks", { noGrp: "1" }),
        ),
        element("p:nvPr"),
      ),
      xfrm(element, "p:xfrm", position, size),
      element(
        "a:graphic",
        {},
        element(
          "a:graphicData",
          { uri: TABLE_URI },
          element(
            "a:tbl",
            {},
            element("a:tblPr", { firstRow: "1", bandRow: "1" }, tableStyleId),
            element(
              "a:tblGrid",
              {},
              ...Array.from({ length: op.columns }, () =>
                element("a:gridCol", { w: columnWidth }),
              ),
            ),
            ...Array.from({ length: op.rows }, () =>
              element(
                "a:tr",
                { h: rowHeight },
                ...Array.from({ length: op.columns }, cell),
              ),
            ),
          ),
        ),
      ),
    );
  });
}

function rewriteTable(
  pres: PresentationData,
  slideId: string,
  nodeId: string,
  mutate: (tbl: Element) => void,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, slideId);
  const { node, parents } = findMatch(pres, slide, nodeId);
  const original = requireElement(node.source, "table frame");
  if (node.nodeType !== "table" || original.localName !== "graphicFrame") {
    throw new Error(`applyEdit: node "${nodeId}" is not a table.`);
  }
  const parent = original.parentElement;
  if (!parent)
    throw new Error(
      `applyEdit: node "${nodeId}" is not attached to the slide.`,
    );

  const clone = original.cloneNode(true) as Element;
  const tbl = descendantsNamed(clone, "tbl")[0];
  if (!tbl) throw new Error(`applyEdit: table "${nodeId}" has no a:tbl.`);
  mutate(tbl);

  const ext = childNamed(childNamed(clone, "xfrm") ?? clone, "ext");
  if (ext) {
    const sum = (elements: Element[], name: string) =>
      elements.reduce(
        (total, element) => total + Number(element.getAttribute(name) ?? 0),
        0,
      );
    ext.setAttribute("cx", String(sum(gridColumns(tbl), "w")));
    ext.setAttribute("cy", String(sum(tableRows(tbl), "h")));
  }

  insertChild(parent, clone, original);
  removeChild(original);
  const next = parseAddedNode(pres, slide, clone);
  const index = slide.nodes.indexOf(node);
  const undoFit = parents.length > 0 ? fitGroups(slide, parents) : null;
  if (!undoFit) slide.nodes[index] = next;
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undoFit?.();
      insertChild(parent, original, clone);
      removeChild(clone);
      if (!undoFit) slide.nodes[index] = node;
      sourcePackage.markDirty(slide.id);
    },
  };
}

function gridColumns(tbl: Element): Element[] {
  const grid = childNamed(tbl, "tblGrid");
  return grid
    ? Array.from(grid.children).filter((child) => child.localName === "gridCol")
    : [];
}

function tableRows(tbl: Element): Element[] {
  return Array.from(tbl.children).filter((child) => child.localName === "tr");
}

function rowCells(tr: Element): Element[] {
  return Array.from(tr.children).filter((child) => child.localName === "tc");
}

function spanOf(tc: Element, name: "gridSpan" | "rowSpan"): number {
  return Number(tc.getAttribute(name) ?? 1);
}

function setSpan(
  tc: Element,
  name: "gridSpan" | "rowSpan",
  span: number,
): void {
  setOrRemoveAttr(tc, name, span > 1 ? String(span) : undefined);
}

function clearCellText(tc: Element): void {
  const doc = tc.ownerDocument;
  let txBody = childNamed(tc, "txBody");
  if (!txBody) {
    txBody = doc.createElementNS(A_NS, "a:txBody");
    txBody.append(
      doc.createElementNS(A_NS, "a:bodyPr"),
      doc.createElementNS(A_NS, "a:lstStyle"),
    );
    tc.insertBefore(txBody, tc.firstElementChild);
  }
  const paragraphs = childParagraphs(txBody);
  const first = paragraphs[0];
  const paragraph = doc.createElementNS(A_NS, "a:p");
  const pPr = first ? childNamed(first, "pPr") : null;
  if (pPr) paragraph.appendChild(pPr.cloneNode(true));
  const firstRun = first ? firstChildIn(first, RUN_LOCAL_NAMES) : null;
  const marks = first ? childNamed(first, "endParaRPr") : null;
  const source = marks ?? (firstRun ? childNamed(firstRun, "rPr") : null);
  paragraph.appendChild(
    source
      ? copyRunProperties(source, "a:endParaRPr")
      : doc.createElementNS(A_NS, "a:endParaRPr"),
  );
  for (const old of paragraphs) old.remove();
  txBody.appendChild(paragraph);
}

const MERGE_ATTRS = ["gridSpan", "rowSpan", "hMerge", "vMerge"] as const;

function getIsMergeFlag(tc: Element, name: "hMerge" | "vMerge"): boolean {
  return parseOoxmlBool(tc.getAttribute(name) ?? undefined);
}

function blankCellFrom(source: Element): Element {
  const tc = source.cloneNode(true) as Element;
  for (const name of MERGE_ATTRS) tc.removeAttribute(name);
  clearCellText(tc);
  return tc;
}

function joinMerge(tc: Element, continuation: Element): void {
  for (const name of ["gridSpan", "hMerge", "vMerge"] as const) {
    const value = continuation.getAttribute(name);
    if (value !== null) tc.setAttribute(name, value);
  }
}

// When a merged block loses its first row or column, the next one takes its place. That
// goes for the block's hidden cells too, or they stay merged with cells that are gone.
function passMergeOn(
  tc: Element,
  next: Element | undefined,
  flag: "hMerge" | "vMerge",
): void {
  if (!next || !getIsMergeFlag(next, flag)) return;
  next.removeAttribute(flag);
  const [along, across] =
    flag === "vMerge"
      ? (["rowSpan", "gridSpan"] as const)
      : (["gridSpan", "rowSpan"] as const);
  const span = spanOf(tc, along);
  if (span > 1) {
    next.replaceChildren(...tc.children);
    setSpan(next, along, span - 1);
  }
  const acrossSpan = tc.getAttribute(across);
  if (acrossSpan !== null) next.setAttribute(across, acrossSpan);
}

function resizeMerge(
  cellsBefore: (Element | undefined)[],
  flag: "hMerge" | "vMerge",
  change: number,
): void {
  const origin = [...cellsBefore]
    .reverse()
    .find((cell) => cell && !getIsMergeFlag(cell, flag));
  const span = flag === "vMerge" ? "rowSpan" : "gridSpan";
  if (origin?.hasAttribute(span))
    setSpan(origin, span, spanOf(origin, span) + change);
}

function checkIndex(index: number, max: number, what: string): void {
  if (!Number.isInteger(index) || index < 0 || index > max) {
    throw new Error(`applyEdit: ${what} index ${index} is out of bounds.`);
  }
}

function applySetTableGrid(
  pres: PresentationData,
  op: SetTableGridOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const tracks: [Element[], number[] | undefined, string][] = [
      [gridColumns(tbl), op.columnWidths, "w"],
      [tableRows(tbl), op.rowHeights, "h"],
    ];
    for (const [elements, sizes, attr] of tracks) {
      if (!sizes) continue;
      if (
        sizes.length !== elements.length ||
        sizes.some((size) => !(size > 0))
      ) {
        throw new Error(`applyEdit: table grid sizes don't match the table.`);
      }
      elements.forEach((element, index) =>
        element.setAttribute(attr, String(pxToEmu(sizes[index]))),
      );
    }
  });
}

/** The cell whose text and spans cover `cell`: itself, unless a merge hides it. */
export function getTableCellOrigin(
  table: TableNodeData,
  cell: TableCellAddress,
): TableCellAddress {
  let { row, column } = cell;
  while (column > 0 && table.rows[row]?.cells[column]?.hMerge) column--;
  while (row > 0 && table.rows[row]?.cells[column]?.vMerge) row--;
  return { row, column };
}

export interface TableCellRange {
  start: TableCellAddress;
  end: TableCellAddress;
}

/**
 * The rectangle between two cells, as top-left and bottom-right corners,
 * grown until it cuts through no merged cell.
 */
export function getTableCellRange(
  table: TableNodeData,
  from: TableCellAddress,
  to: TableCellAddress,
): TableCellRange {
  let top = Math.min(from.row, to.row);
  let bottom = Math.max(from.row, to.row);
  let left = Math.min(from.column, to.column);
  let right = Math.max(from.column, to.column);
  let grown = true;
  while (grown) {
    grown = false;
    for (let row = top; row <= bottom; row++) {
      for (let column = left; column <= right; column++) {
        const origin = getTableCellOrigin(table, { row, column });
        const cell = table.rows[origin.row]?.cells[origin.column];
        if (!cell) continue;
        const next = {
          top: Math.min(top, origin.row),
          left: Math.min(left, origin.column),
          bottom: Math.max(bottom, origin.row + cell.rowSpan - 1),
          right: Math.max(right, origin.column + cell.gridSpan - 1),
        };
        if (
          next.top < top ||
          next.left < left ||
          next.bottom > bottom ||
          next.right > right
        ) {
          ({ top, left, bottom, right } = next);
          grown = true;
        }
      }
    }
  }
  return {
    start: { row: top, column: left },
    end: { row: bottom, column: right },
  };
}

function findTable(
  pres: PresentationData,
  slideId: string,
  nodeId: string,
): TableNodeData {
  const node = findNode(pres, findSlide(pres, slideId), nodeId);
  if (node.nodeType !== "table")
    throw new Error(`applyEdit: node "${nodeId}" is not a table.`);
  return node as TableNodeData;
}

const TCPR_LINES = ["lnL", "lnR", "lnT", "lnB"] as const;
const TCPR_AFTER_FILL = new Set(["headers", "extLst"]);
const OPPOSITE_LINE = {
  lnL: "lnR",
  lnR: "lnL",
  lnT: "lnB",
  lnB: "lnT",
} as const;

function ensureCellProperties(tc: Element): Element {
  const existing = childNamed(tc, "tcPr");
  if (existing) return existing;
  const tcPr = tc.ownerDocument.createElementNS(A_NS, "a:tcPr");
  tc.insertBefore(tcPr, firstChildIn(tc, new Set(["extLst"])));
  return tcPr;
}

function setCellLine(
  tc: Element,
  name: (typeof TCPR_LINES)[number],
  borders: TableCellStyle["borders"],
): void {
  const tcPr = ensureCellProperties(tc);
  const doc = tc.ownerDocument;
  childNamed(tcPr, name)?.remove();
  const line = doc.createElementNS(A_NS, `a:${name}`);
  line.setAttribute("w", String(Math.round((borders?.width ?? 1) * 12700)));
  line.appendChild(
    borders
      ? solidFillElement(doc, borders.color)
      : doc.createElementNS(A_NS, "a:noFill"),
  );
  const later = TCPR_LINES.slice(TCPR_LINES.indexOf(name) + 1) as string[];
  const before = Array.from(tcPr.children).find(
    (child) =>
      later.includes(child.localName) ||
      !TCPR_LINES.includes(child.localName as never),
  );
  tcPr.insertBefore(line, before ?? null);
}

function applySetTableCellStyle(
  pres: PresentationData,
  op: SetTableCellStyleOperation,
): EditResult {
  const table = findTable(pres, op.slideId, op.nodeId);
  const { fill, borders, verticalAlign } = op.style;
  if (fill) parseHexColor(fill);
  if (borders) {
    parseHexColor(borders.color);
    if (borders.width !== undefined && !(borders.width > 0)) {
      throw new Error(`applyEdit: invalid border width "${borders.width}".`);
    }
  }
  const lastRow = table.rows.length - 1;
  const lastColumn = table.columns.length - 1;
  const { start, end } =
    op.from && op.to
      ? getTableCellRange(table, op.from, op.to)
      : {
          start: { row: 0, column: 0 },
          end: { row: lastRow, column: lastColumn },
        };

  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const cells = tableRows(tbl).map(rowCells);
    const doc = tbl.ownerDocument;
    for (let row = start.row; row <= end.row; row++) {
      for (let column = start.column; column <= end.column; column++) {
        const tc = cells[row]?.[column];
        if (!tc) continue;
        const tcPr = ensureCellProperties(tc);
        if (fill !== undefined) {
          for (const child of Array.from(tcPr.children)) {
            if (FILL_NAMES.has(child.localName)) child.remove();
          }
          tcPr.insertBefore(
            fill === null
              ? doc.createElementNS(A_NS, "a:noFill")
              : solidFillElement(doc, fill),
            firstChildIn(tcPr, TCPR_AFTER_FILL),
          );
        }
        if (verticalAlign)
          tcPr.setAttribute("anchor", VERTICAL_ALIGN_TO_OOXML[verticalAlign]);
        if (borders === undefined) continue;
        for (const name of TCPR_LINES) setCellLine(tc, name, borders);
        // A shared edge is drawn by one of its two cells, so the neighbor gets it too.
        const neighbors = {
          lnL: column === start.column ? cells[row]?.[column - 1] : undefined,
          lnR: column === end.column ? cells[row]?.[column + 1] : undefined,
          lnT: row === start.row ? cells[row - 1]?.[column] : undefined,
          lnB: row === end.row ? cells[row + 1]?.[column] : undefined,
        };
        for (const name of TCPR_LINES) {
          const neighbor = neighbors[name];
          if (neighbor) setCellLine(neighbor, OPPOSITE_LINE[name], borders);
        }
      }
    }
  });
}

const TABLE_OPTION_ATTRS: Record<keyof TableOptions, string> = {
  headerRow: "firstRow",
  totalRow: "lastRow",
  bandedRows: "bandRow",
  firstColumn: "firstCol",
  lastColumn: "lastCol",
  bandedColumns: "bandCol",
};

function applySetTableOptions(
  pres: PresentationData,
  op: SetTableOptionsOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    let tblPr = childNamed(tbl, "tblPr");
    if (!tblPr) {
      tblPr = tbl.ownerDocument.createElementNS(A_NS, "a:tblPr");
      tbl.insertBefore(tblPr, tbl.firstElementChild);
    }
    for (const [key, attr] of Object.entries(TABLE_OPTION_ATTRS)) {
      const value = op.options[key as keyof TableOptions];
      if (value !== undefined)
        setOrRemoveAttr(tblPr, attr, value ? "1" : undefined);
    }
  });
}

function applyMergeTableCells(
  pres: PresentationData,
  op: MergeTableCellsOperation,
): EditResult {
  const table = findTable(pres, op.slideId, op.nodeId);
  for (const cell of [op.from, op.to]) {
    if (!table.rows[cell.row]?.cells[cell.column]) {
      throw new Error(
        `applyEdit: no cell at row ${cell.row}, column ${cell.column}.`,
      );
    }
  }
  const { start, end } = getTableCellRange(table, op.from, op.to);
  if (start.row === end.row && start.column === end.column) {
    throw new Error("applyEdit: merging needs more than one cell.");
  }
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const rows = tableRows(tbl);
    const origin = rowCells(rows[start.row])[start.column];
    if (!childNamed(origin, "txBody")) clearCellText(origin);
    const originText = childNamed(origin, "txBody")!;
    for (let row = start.row; row <= end.row; row++) {
      const cells = rowCells(rows[row]);
      for (let column = start.column; column <= end.column; column++) {
        const tc = cells[column];
        const isOrigin = row === start.row && column === start.column;
        const isHidden =
          getIsMergeFlag(tc, "hMerge") || getIsMergeFlag(tc, "vMerge");
        if (!isOrigin && !isHidden) {
          const text = childNamed(tc, "txBody");
          const paragraphs = text ? childParagraphs(text) : [];
          if (
            paragraphs.some(
              (paragraph) => (paragraph.textContent ?? "").length > 0,
            )
          ) {
            for (const paragraph of paragraphs)
              originText.appendChild(paragraph);
          }
        }
        for (const name of MERGE_ATTRS) tc.removeAttribute(name);
        if (!isOrigin) {
          clearCellText(tc);
          if (column > start.column) tc.setAttribute("hMerge", "1");
          if (row > start.row) tc.setAttribute("vMerge", "1");
        }
      }
    }
    setSpan(origin, "gridSpan", end.column - start.column + 1);
    setSpan(origin, "rowSpan", end.row - start.row + 1);
    // An empty origin keeps one paragraph ahead of the text that joined it.
    const paragraphs = childParagraphs(originText);
    if (
      paragraphs.length > 1 &&
      (paragraphs[0].textContent ?? "").length === 0
    ) {
      paragraphs[0].remove();
    }
  });
}

function applySplitTableCell(
  pres: PresentationData,
  op: SplitTableCellOperation,
): EditResult {
  const table = findTable(pres, op.slideId, op.nodeId);
  const origin = getTableCellOrigin(table, op.cell);
  const cell = table.rows[origin.row]?.cells[origin.column];
  if (!cell || (cell.gridSpan === 1 && cell.rowSpan === 1)) {
    throw new Error(
      `applyEdit: no merged cell at row ${op.cell.row}, column ${op.cell.column}.`,
    );
  }
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const rows = tableRows(tbl);
    for (let row = origin.row; row < origin.row + cell.rowSpan; row++) {
      const cells = rowCells(rows[row]);
      for (
        let column = origin.column;
        column < origin.column + cell.gridSpan;
        column++
      ) {
        const tc = cells[column];
        for (const name of MERGE_ATTRS) tc.removeAttribute(name);
        if (row !== origin.row || column !== origin.column) clearCellText(tc);
      }
    }
  });
}

function applyInsertTableRow(
  pres: PresentationData,
  op: InsertTableRowOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const rows = tableRows(tbl);
    checkIndex(op.index, rows.length, "row");
    const source = rows[op.index - 1] ?? rows[0];
    const below = rows[op.index];
    const tr = source.cloneNode(true) as Element;
    rowCells(tr).forEach((tc, column, cells) => {
      const blank = blankCellFrom(tc);
      const displaced = below ? rowCells(below)[column] : undefined;
      if (displaced !== undefined && getIsMergeFlag(displaced, "vMerge")) {
        joinMerge(blank, displaced);
        const above = rows
          .slice(0, op.index)
          .map((row) => rowCells(row)[column]);
        resizeMerge(above, "vMerge", 1);
      } else if (getIsMergeFlag(tc, "hMerge")) {
        blank.setAttribute("hMerge", "1");
      } else {
        // Hidden cells written by `mergeTableCells` don't repeat the block's width.
        const hidden = cells
          .slice(column + 1)
          .findIndex((cell) => !getIsMergeFlag(cell, "hMerge"));
        setSpan(
          blank,
          "gridSpan",
          hidden < 0 ? cells.length - column : hidden + 1,
        );
      }
      tr.replaceChild(blank, tc);
    });
    tbl.insertBefore(tr, below ?? null);
  });
}

function applyDeleteTableRow(
  pres: PresentationData,
  op: DeleteTableRowOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const rows = tableRows(tbl);
    checkIndex(op.index, rows.length - 1, "row");
    if (rows.length === 1)
      throw new Error("applyEdit: cannot delete a table's last row.");
    const tr = rows[op.index];
    rowCells(tr).forEach((tc, column) => {
      if (!getIsMergeFlag(tc, "vMerge")) {
        const below = rows[op.index + 1];
        passMergeOn(tc, below && rowCells(below)[column], "vMerge");
      } else {
        const above = rows
          .slice(0, op.index)
          .map((row) => rowCells(row)[column]);
        resizeMerge(above, "vMerge", -1);
      }
    });
    tr.remove();
  });
}

function applyInsertTableColumn(
  pres: PresentationData,
  op: InsertTableColumnOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const columns = gridColumns(tbl);
    checkIndex(op.index, columns.length, "column");
    const sourceColumn = columns[op.index - 1] ?? columns[0];
    sourceColumn.parentElement!.insertBefore(
      sourceColumn.cloneNode(true),
      columns[op.index] ?? null,
    );
    for (const tr of tableRows(tbl)) {
      const cells = rowCells(tr);
      const blank = blankCellFrom(cells[op.index - 1] ?? cells[0]);
      const displaced = cells[op.index];
      if (displaced !== undefined && getIsMergeFlag(displaced, "hMerge")) {
        joinMerge(blank, displaced);
        blank.removeAttribute("gridSpan");
        resizeMerge(cells.slice(0, op.index), "hMerge", 1);
      }
      tr.insertBefore(
        blank,
        displaced ?? firstChildIn(tr, new Set(["extLst"])),
      );
    }
  });
}

function applyDeleteTableColumn(
  pres: PresentationData,
  op: DeleteTableColumnOperation,
): EditResult {
  return rewriteTable(pres, op.slideId, op.nodeId, (tbl) => {
    const columns = gridColumns(tbl);
    checkIndex(op.index, columns.length - 1, "column");
    if (columns.length === 1)
      throw new Error("applyEdit: cannot delete a table's last column.");
    for (const tr of tableRows(tbl)) {
      const cells = rowCells(tr);
      const tc = cells[op.index];
      if (!tc) continue;
      if (!getIsMergeFlag(tc, "hMerge")) {
        passMergeOn(tc, cells[op.index + 1], "hMerge");
      } else {
        resizeMerge(cells.slice(0, op.index), "hMerge", -1);
      }
      tc.remove();
    }
    columns[op.index].remove();
  });
}

function applySetOutline(
  pres: PresentationData,
  op: SetOutlineOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const node = findNode(pres, slide, op.nodeId);
  if (node.nodeType !== "shape" && node.nodeType !== "picture") {
    throw new Error(
      `applyEdit: setOutline only supports shapes and pictures, got "${node.nodeType}".`,
    );
  }
  if (op.width !== undefined && !(op.width >= 0)) {
    throw new Error(`applyEdit: invalid outline width "${op.width}".`);
  }
  const color = op.color ? parseHexColor(op.color) : op.color;

  const spPr = requireElement(
    node.source.child("spPr"),
    `spPr of node "${node.id}"`,
  );
  const original = childNamed(spPr, "ln");
  const ref =
    original?.nextElementSibling ?? firstChildIn(spPr, AFTER_LINE_LOCAL_NAMES);
  const line = original
    ? (original.cloneNode(true) as Element)
    : spPr.ownerDocument.createElementNS(A_NS, "a:ln");

  if (op.width !== undefined)
    line.setAttribute("w", String(Math.round(op.width * 12700)));
  if (color !== undefined) {
    // The fill is the first child of a:ln.
    for (const child of Array.from(line.children)) {
      if (FILL_NAMES.has(child.localName)) child.remove();
    }
    const doc = spPr.ownerDocument;
    const fill =
      color === null
        ? doc.createElementNS(A_NS, "a:noFill")
        : solidFillElement(doc, color);
    line.insertBefore(fill, line.firstElementChild);
  }

  if (original) removeChild(original);
  insertChild(spPr, line, ref);
  const lined = node as ShapeNodeData | PictureNodeData;
  const previousLine = lined.line;
  lined.line = new SafeXmlNode(line);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      const restoreRef = line.nextElementSibling;
      removeChild(line);
      if (original) insertChild(spPr, original, restoreRef);
      lined.line = previousLine;
      sourcePackage.markDirty(slide.id);
    },
  };
}

async function applyAddImage(
  pres: PresentationData,
  op: AddImageOperation,
): Promise<EditResult> {
  requirePkg(pres);
  const extension = IMAGE_EXTENSIONS[op.contentType];
  if (!extension) {
    throw new Error(`applyEdit: unsupported image type "${op.contentType}".`);
  }
  const slide = findSlide(pres, op.slideId);
  materializeSlide(pres, slide);
  // Fails before any part is added.
  requireSpTree(pres, slide);

  let size = op.size;
  if (!size) {
    const natural = readImageSize(op.data) ?? {
      w: pres.width / 2,
      h: pres.height / 2,
    };
    const scale = Math.min(
      1,
      (pres.width * 0.8) / natural.w,
      (pres.height * 0.8) / natural.h,
    );
    size = { w: natural.w * scale, h: natural.h * scale };
  }
  const position = op.position ?? centered(pres, size);

  const media = await addMediaPart(pres, extension, op.contentType, op.data);
  const rels = await addSlideRels(pres, slide, [
    { type: IMAGE_REL_TYPE, target: media.target },
  ]);
  const result = insertNewShape(pres, op.slideId, (element, id) => {
    const name = op.name ?? `Picture ${id - 1}`;
    const blip = element("a:blip");
    blip.setAttributeNS(R_NS, "r:embed", rels.ids[0]);
    return element(
      "p:pic",
      {},
      element(
        "p:nvPicPr",
        {},
        element("p:cNvPr", { id, name, descr: name }),
        element(
          "p:cNvPicPr",
          {},
          element("a:picLocks", { noChangeAspect: "1" }),
        ),
        element("p:nvPr"),
      ),
      element(
        "p:blipFill",
        {},
        blip,
        element("a:stretch", {}, element("a:fillRect")),
      ),
      element(
        "p:spPr",
        {},
        xfrm(element, "a:xfrm", position, size),
        element("a:prstGeom", { prst: "rect" }, element("a:avLst")),
      ),
    );
  });

  return {
    ...result,
    undo: () => {
      result.undo();
      rels.undo();
      media.undo();
    },
  };
}

interface SlideListContext {
  sourcePackage: PptxPackage;
  lstNode: SafeXmlNode;
  lstElement: Element;
  relsText: string;
  rels: Map<string, RelEntry>;
}

async function loadSlideListContext(
  pres: PresentationData,
): Promise<SlideListContext> {
  const sourcePackage = requirePkg(pres);
  const presRoot = sourcePackage.getXmlRoot(PRESENTATION_PATH);
  if (!presRoot?.exists()) {
    throw new Error(
      "applyEdit: presentation.xml is not registered on the package.",
    );
  }
  const lstNode = presRoot.child("sldIdLst");
  const lstElement = lstNode.element;
  if (!lstElement) {
    throw new Error(
      "applyEdit: unsupported package: presentation.xml has no sldIdLst.",
    );
  }
  const relsText = (await sourcePackage.readText(PRESENTATION_RELS_PATH)) ?? "";
  return {
    sourcePackage,
    lstNode,
    lstElement,
    relsText,
    rels: parseRels(relsText),
  };
}

function findSldIdEntry(
  ctx: SlideListContext,
  slideId: string,
): { element: Element; rId: string } {
  for (const sldId of ctx.lstNode.children("sldId")) {
    const rId = sldId.attr("r:id");
    if (!rId) continue;
    const rel = ctx.rels.get(rId);
    if (rel && resolveRelTarget("ppt", rel.target) === slideId) {
      return { element: requireElement(sldId, "sldId element"), rId };
    }
  }
  throw new Error(
    `applyEdit: slide "${slideId}" not found in presentation.xml sldIdLst.`,
  );
}

function sldIdElements(ctx: SlideListContext): Element[] {
  return ctx.lstNode
    .children("sldId")
    .map((n) => requireElement(n, "sldId element"));
}

function getSectionEntries(ctx: SlideListContext): Element[] {
  return descendantsNamed(
    ctx.lstElement.ownerDocument.documentElement,
    "sldId",
  ).filter((el) => el.parentElement?.parentElement?.localName === "section");
}

function findNearestSectionEntry(
  sectionEntries: Element[],
  sldId: Element | null,
  direction: "previousElementSibling" | "nextElementSibling",
): Element | undefined {
  // Slides added by earlier versions can be in no section.
  for (let el = sldId; el; el = el[direction]) {
    const id = el.getAttribute("id");
    const entry = sectionEntries.find((e) => e.getAttribute("id") === id);
    if (entry) return entry;
  }
  return undefined;
}

async function applyMoveSlide(
  pres: PresentationData,
  op: MoveSlideOperation,
): Promise<EditResult> {
  const ctx = await loadSlideListContext(pres);
  const slide = findSlide(pres, op.slideId);
  const fromIndex = pres.slides.indexOf(slide);
  const toIndex = Math.max(0, Math.min(op.toIndex, pres.slides.length - 1));

  if (fromIndex === toIndex) {
    return { affectedSlideIds: [], undo: () => {} };
  }

  const { element } = findSldIdEntry(ctx, op.slideId);

  const moveTo = (targetIndex: number) => {
    element.remove();
    const remaining = sldIdElements(ctx).filter((e) => e !== element);
    insertChild(ctx.lstElement, element, remaining[targetIndex] ?? null);
    ctx.sourcePackage.markDirty(PRESENTATION_PATH);
  };

  moveTo(toIndex);

  const sectionEntries = getSectionEntries(ctx);
  const id = element.getAttribute("id")!;
  const currentEntry = sectionEntries.find((e) => e.getAttribute("id") === id);
  const previousEntry = findNearestSectionEntry(
    sectionEntries,
    element.previousElementSibling,
    "previousElementSibling",
  );
  const nextEntry = findNearestSectionEntry(
    sectionEntries,
    element.nextElementSibling,
    "nextElementSibling",
  );
  const section = currentEntry?.parentElement;
  const isFirstInSection =
    !previousEntry ||
    (section !== undefined &&
      section !== previousEntry.parentElement &&
      section === nextEntry?.parentElement);
  const neighborEntry = isFirstInSection ? nextEntry : previousEntry;
  const entryOrder = [previousEntry, currentEntry, nextEntry].flatMap((entry) =>
    entry ? [sectionEntries.indexOf(entry)] : [],
  );
  const isInPlace =
    currentEntry &&
    entryOrder.every((value, i) => i === 0 || value > entryOrder[i - 1]);
  const sectionUndos: (() => void)[] = [];
  if (neighborEntry && !isInPlace) {
    if (currentEntry) sectionUndos.push(detachElement(currentEntry));
    const entry = currentEntry ?? (neighborEntry.cloneNode() as Element);
    entry.setAttribute("id", id);
    insertChild(
      neighborEntry.parentElement!,
      entry,
      isFirstInSection ? neighborEntry : neighborEntry.nextElementSibling,
    );
    sectionUndos.push(() => removeChild(entry));
  }

  pres.slides.splice(fromIndex, 1);
  pres.slides.splice(toIndex, 0, slide);
  reindexSlides(pres);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      undoAll(sectionUndos)();
      moveTo(fromIndex);
      pres.slides.splice(toIndex, 1);
      pres.slides.splice(fromIndex, 0, slide);
      reindexSlides(pres);
    },
  };
}

function nextSlidePartPath(sourcePackage: PptxPackage): string {
  let max = 0;
  for (const path of sourcePackage.paths()) {
    const match = /^ppt\/slides\/slide(\d+)\.xml$/.exec(path);
    if (match) max = Math.max(max, Number(match[1]));
  }
  return `ppt/slides/slide${max + 1}.xml`;
}

function nextRelId(rels: Map<string, RelEntry>): string {
  let next = 1;
  for (const rId of rels.keys()) {
    // Ids can hold a GUID or timestamp, too long to be an exact number.
    const num = Number(/^rId(\d{1,9})$/.exec(rId)?.[1]);
    if (num >= next) next = num + 1;
  }
  while (rels.has(`rId${next}`)) next++;
  return `rId${next}`;
}

function nextSldIdNumber(ctx: SlideListContext): number {
  // Slide ids must be >= 256 per the spec.
  let max = 255;
  // Sections can still list slides another tool removed.
  for (const sldId of descendantsNamed(
    ctx.lstElement.ownerDocument.documentElement,
    "sldId",
  )) {
    const num = Number(sldId.getAttribute("id"));
    if (Number.isFinite(num)) max = Math.max(max, num);
  }
  return max + 1;
}

async function applyDuplicateSlide(
  pres: PresentationData,
  op: DuplicateSlideOperation,
): Promise<EditResult> {
  const ctx = await loadSlideListContext(pres);
  const { sourcePackage } = ctx;
  const source = findSlide(pres, op.slideId);
  const sourceIndex = pres.slides.indexOf(source);
  const { element: sourceSldIdElement } = findSldIdEntry(ctx, op.slideId);

  let slideText = await sourcePackage.readText(source.id);
  if (slideText === undefined) {
    throw new Error(
      `applyEdit: slide part "${source.id}" is missing from the package.`,
    );
  }
  const slideRoot = parseXml(slideText);
  const creationIdElement = slideRoot
    .child("cSld")
    .child("extLst")
    .children("ext")
    .map((ext) => ext.child("creationId").element)
    .find(Boolean);
  const creationId = creationIdElement
    ? String(crypto.getRandomValues(new Uint32Array(1))[0])
    : undefined;
  if (creationIdElement && creationId) {
    creationIdElement.setAttribute("val", creationId);
    slideText = serializePartText(slideRoot.element!, slideText);
  }
  let slideRelsText = await sourcePackage.readText(relsPathFor(source.id));

  const changes: PartChange[] = [];
  const copied = await copyOwnedParts(
    pres,
    source.id,
    parseRels(slideRelsText ?? ""),
  );
  if (slideRelsText && Object.keys(copied.relationships).length > 0) {
    renameNotesOwner(copied, source.id, nextSlidePartPath(sourcePackage));
    await renewPartIds(ctx, copied, creationId, changes);
    const partPaths = nextPartPaths(pres, Object.keys(copied.parts));
    await addParts(pres, copied, partPaths, new Map(), changes);

    const slideRels = parseXml(slideRelsText);
    for (const rel of slideRels.children("Relationship")) {
      const part = copied.relationships[rel.attr("Id") ?? ""]?.part;
      if (part) rel.element!.setAttribute("Target", `/${partPaths.get(part)}`);
    }
    slideRelsText = serializePartText(slideRels.element!, slideRelsText);
  }

  const result = await insertSlidePart(pres, ctx, {
    slideText,
    slideRelsText,
    contentTypeFrom: source.id,
    afterSldIdElement: sourceSldIdElement,
    index: sourceIndex + 1,
  });
  return {
    ...result,
    undo: undoAll([...changes.map(({ undo }) => undo), result.undo]),
  };
}

function renameNotesOwner(
  { parts, relationships }: CopiedParts,
  sourceId: string,
  copyId: string,
): void {
  for (const { type, part } of Object.values(relationships)) {
    if (!part || !type.endsWith("/notesSlide")) continue;
    const { data, relationships: rels } = parts[part];
    const root = parseXml(new TextDecoder().decode(data)).element;
    const linkIds = root ? relationshipIdsIn(root) : [];
    for (const [id, rel] of Object.entries(rels)) {
      // Notes shared by several slides name only one of them.
      if (
        rel.type.endsWith("/slide") &&
        (resolveRelTarget("", rel.target) === sourceId || !linkIds.includes(id))
      )
        rel.target = `/${copyId}`;
    }
  }
}

const GUID = /^\{[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}$/i;

// `crypto.randomUUID` is missing on pages served over plain HTTP.
function createGuid(): string {
  const hex = Array.from(crypto.getRandomValues(new Uint8Array(16)), (byte) =>
    byte.toString(16).padStart(2, "0"),
  ).join("");
  return hex
    .replace(/^(.{8})(.{4})(.{4})(.{4})(.*)$/, "{$1-$2-$3-$4-$5}")
    .toUpperCase();
}

async function renewPartIds(
  ctx: SlideListContext,
  { parts }: CopiedParts,
  creationId: string | undefined,
  changes: PartChange[],
): Promise<void> {
  const { sourcePackage } = ctx;
  const authorsRel = [...ctx.rels.values()].find(({ type }) =>
    type.endsWith("/commentAuthors"),
  );
  const authorsPath = resolveRelTarget("ppt", authorsRel?.target ?? "");
  const authorsText = await sourcePackage.readText(authorsPath);
  const authors = authorsText ? parseXml(authorsText) : undefined;
  const indexes = new Map<string, string>();
  const guids = new Map<string, string>();

  for (const part of Object.values(parts)) {
    if (!/\.(?:comments|customXmlProperties)\+xml$/.test(part.contentType))
      continue;
    const text = new TextDecoder().decode(part.data);
    const root = parseXml(text).element;
    if (!root) continue;

    for (const comment of descendantsNamed(root, "cm")) {
      const authorId = comment.getAttribute("authorId");
      const author = authors
        ?.children("cmAuthor")
        .find((entry) => entry.attr("id") === authorId)?.element;
      if (!author) continue;
      const index = String(Number(author.getAttribute("lastIdx")) + 1);
      author.setAttribute("lastIdx", index);
      indexes.set(`${authorId}:${comment.getAttribute("idx")}`, index);
      comment.setAttribute("idx", index);
    }
    for (const parent of descendantsNamed(root, "parentCm")) {
      const index = indexes.get(
        `${parent.getAttribute("authorId")}:${parent.getAttribute("idx")}`,
      );
      if (index) parent.setAttribute("idx", index);
    }
    for (const moniker of descendantsNamed(root, "sldMk")) {
      moniker.setAttribute("sldId", String(nextSldIdNumber(ctx)));
      if (creationId) moniker.setAttribute("cId", creationId);
    }
    for (const element of [root, ...root.getElementsByTagName("*")]) {
      for (const attr of Array.from(element.attributes)) {
        if (!/^(?:id|itemID)$/.test(attr.localName) || !GUID.test(attr.value))
          continue;
        const guid = guids.get(attr.value) ?? createGuid();
        guids.set(attr.value, guid);
        attr.value = guid;
      }
    }
    part.data = new TextEncoder().encode(serializePartText(root, text));
  }

  if (!authors?.element || !authorsText || indexes.size === 0) return;
  sourcePackage.setEntry(
    authorsPath,
    serializePartText(authors.element, authorsText),
  );
  changes.push({
    undo: () => sourcePackage.setEntry(authorsPath, authorsText),
  });
}

interface InsertSlidePartOptions {
  slideText: string;
  slideRelsText: string | undefined;
  contentTypeFrom?: string;
  afterSldIdElement: Element | null; // `null` appends.
  index: number;
}

async function insertSlidePart(
  pres: PresentationData,
  ctx: SlideListContext,
  options: InsertSlidePartOptions,
): Promise<EditResult> {
  const { sourcePackage } = ctx;
  const {
    slideText,
    slideRelsText,
    contentTypeFrom,
    afterSldIdElement,
    index,
  } = options;

  const newPath = nextSlidePartPath(sourcePackage);
  const newRelsPath = relsPathFor(newPath);
  const ctText = (await sourcePackage.readText(CONTENT_TYPES_PATH)) ?? "";

  sourcePackage.setEntry(newPath, slideText);
  if (slideRelsText !== undefined) {
    sourcePackage.setEntry(newRelsPath, slideRelsText);
  }

  const ctRoot = parseXml(ctText);
  const ctRootElement = requireElement(ctRoot, "[Content_Types].xml root");
  const sourceOverride = contentTypeFrom
    ? ctRoot
        .children("Override")
        .find((o) => o.attr("PartName") === `/${contentTypeFrom}`)
    : undefined;
  const overrideElement = ctRootElement.ownerDocument.createElementNS(
    CT_NS,
    "Override",
  );
  overrideElement.setAttribute("PartName", `/${newPath}`);
  overrideElement.setAttribute(
    "ContentType",
    sourceOverride?.attr("ContentType") ?? SLIDE_CONTENT_TYPE,
  );
  insertChild(ctRootElement, overrideElement, null);
  sourcePackage.setEntry(
    CONTENT_TYPES_PATH,
    serializePartText(ctRootElement, ctText),
  );

  const newRId = nextRelId(ctx.rels);
  const relsRoot = parseXml(ctx.relsText);
  const relsRootElement = requireElement(relsRoot, "presentation rels root");
  const relElement = relsRootElement.ownerDocument.createElementNS(
    RELS_NS,
    "Relationship",
  );
  relElement.setAttribute("Id", newRId);
  relElement.setAttribute("Type", SLIDE_REL_TYPE);
  relElement.setAttribute("Target", newPath.replace(/^ppt\//, ""));
  insertChild(relsRootElement, relElement, null);
  sourcePackage.setEntry(
    PRESENTATION_RELS_PATH,
    serializePartText(relsRootElement, ctx.relsText),
  );

  const sldIdElement = ctx.lstElement.ownerDocument.createElementNS(
    P_NS,
    "p:sldId",
  );
  sldIdElement.setAttribute("id", String(nextSldIdNumber(ctx)));
  sldIdElement.setAttributeNS(R_NS, "r:id", newRId);
  insertChild(
    ctx.lstElement,
    sldIdElement,
    afterSldIdElement?.nextElementSibling ?? null,
  );

  const previousEntry = findNearestSectionEntry(
    getSectionEntries(ctx),
    afterSldIdElement,
    "previousElementSibling",
  );
  const sectionEntry = previousEntry?.cloneNode() as Element | undefined;
  if (previousEntry && sectionEntry) {
    sectionEntry.setAttribute("id", sldIdElement.getAttribute("id")!);
    insertChild(
      previousEntry.parentElement!,
      sectionEntry,
      previousEntry.nextElementSibling,
    );
  }
  sourcePackage.markDirty(PRESENTATION_PATH);

  const newRoot = parseXml(slideText);
  sourcePackage.registerXmlRoot(newPath, newRoot);
  const newRels = parseRels(slideRelsText ?? "");
  const newSlide = parseSlide(
    newRoot,
    index,
    newRels,
    newPath,
    pres.diagramDrawings,
  );
  if (newSlide.layoutIndex) {
    newSlide.layoutIndex = resolveRelTarget("ppt/slides", newSlide.layoutIndex);
  }
  pres.slides.splice(index, 0, newSlide);
  reindexSlides(pres);
  materializeSlide(pres, newSlide);

  return {
    affectedSlideIds: [newPath],
    createdSlideId: newPath,
    undo: () => {
      sourcePackage.deleteEntry(newPath);
      if (slideRelsText !== undefined) sourcePackage.deleteEntry(newRelsPath);
      sourcePackage.setEntry(CONTENT_TYPES_PATH, ctText);
      sourcePackage.setEntry(PRESENTATION_RELS_PATH, ctx.relsText);
      removeChild(sldIdElement);
      if (sectionEntry) removeChild(sectionEntry);
      sourcePackage.markDirty(PRESENTATION_PATH);
      pres.slides.splice(pres.slides.indexOf(newSlide), 1);
      reindexSlides(pres);
    },
  };
}

const SLIDE_LAYOUT_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout";

async function applyAddSlide(
  pres: PresentationData,
  op: AddSlideOperation,
): Promise<EditResult> {
  const ctx = await loadSlideListContext(pres);
  const anchor = op.afterSlideId
    ? findSlide(pres, op.afterSlideId)
    : pres.slides[pres.slides.length - 1];

  const layoutId =
    op.layoutId ?? anchor?.layoutIndex ?? pres.layouts.keys().next().value;
  const layout = layoutId ? pres.layouts.get(layoutId) : undefined;
  if (!layoutId || !layout) {
    throw new Error(`applyEdit: unknown slide layout "${layoutId ?? ""}".`);
  }

  // Slides live in ppt/slides/, so the layout target is relative to it.
  const layoutTarget = `../${layoutId.replace(/^ppt\//, "")}`;
  const slideRelsText =
    XML_DECLARATION +
    `<Relationships xmlns="${RELS_NS}">` +
    `<Relationship Id="rId1" Type="${SLIDE_LAYOUT_REL_TYPE}" Target="${layoutTarget}"/>` +
    "</Relationships>";

  return insertSlidePart(pres, ctx, {
    slideText: buildSlideFromLayout(layout.spTree),
    slideRelsText,
    contentTypeFrom: anchor?.id,
    afterSldIdElement: anchor
      ? findSldIdEntry(ctx, anchor.id).element
      : (sldIdElements(ctx).at(-1) ?? null),
    index: anchor ? pres.slides.indexOf(anchor) + 1 : pres.slides.length,
  });
}

interface LayoutSlot {
  sp: SafeXmlNode;
  ph: Element;
  type?: string;
  idx?: number;
  kind: string;
  taken: boolean;
}

const PLACEHOLDER_WRAPPERS = [
  "nvSpPr",
  "nvPicPr",
  "nvGraphicFramePr",
  "nvCxnSpPr",
];

function placeholderElement(shape: SafeXmlNode): Element | null {
  for (const wrapper of PLACEHOLDER_WRAPPERS) {
    const ph = shape.child(wrapper).child("nvPr").child("ph").element;
    if (ph) return ph;
  }
  return null;
}

// `obj`, the type of a placeholder that names none, holds text like `body`.
function placeholderKind(type: string | undefined): string {
  return normalizePlaceholderType(type ?? "obj") ?? "body";
}

function isContentSlot(slot: LayoutSlot): boolean {
  return slot.type === undefined || slot.type === "obj";
}

// Pictures, tables, and charts only fit a placeholder of their own type or a content one.
function canHold(slot: LayoutSlot, node: SlideNode): boolean {
  return (
    node.nodeType === "shape" ||
    isContentSlot(slot) ||
    slot.type === node.placeholder?.type
  );
}

// One placeholder per slot, best match first: same kind and idx, same kind,
// then a content slot for a picture, table, or chart.
function matchLayoutSlots(
  nodes: SlideNode[],
  slots: LayoutSlot[],
): Map<SlideNode, LayoutSlot> {
  const sameKind = (node: SlideNode, slot: LayoutSlot) =>
    slot.kind === placeholderKind(node.placeholder?.type);
  const passes = [
    (node: SlideNode, slot: LayoutSlot) =>
      sameKind(node, slot) && (slot.idx ?? 0) === (node.placeholder?.idx ?? 0),
    sameKind,
    (node: SlideNode, slot: LayoutSlot) =>
      node.nodeType !== "shape" && isContentSlot(slot),
  ];

  const matches = new Map<SlideNode, LayoutSlot>();
  for (const pass of passes) {
    for (const node of nodes) {
      if (matches.has(node)) continue;
      const slot = slots.find(
        (candidate) =>
          !candidate.taken && canHold(candidate, node) && pass(node, candidate),
      );
      if (!slot) continue;
      slot.taken = true;
      matches.set(node, slot);
    }
  }
  return matches;
}

function hasVisibleText(node: SlideNode): boolean {
  const textBody = (node as ShapeNodeData).textBody;
  return (
    textBody?.paragraphs.some((paragraph) =>
      paragraph.runs.some((run) => run.text?.trim()),
    ) ?? false
  );
}

function layoutSlotBox(
  slot: LayoutSlot,
  layout: LayoutData,
  master: MasterData | undefined,
): { position: NodePosition; size: NodeSize } | undefined {
  const box: BaseNodeData = {
    id: "",
    name: "",
    nodeType: "unknown",
    position: { x: 0, y: 0 },
    size: { w: 0, h: 0 },
    rotation: 0,
    flipH: false,
    flipV: false,
    placeholder: { type: slot.type, idx: slot.idx },
    source: SafeXmlNode.EMPTY,
  };
  resolveNodePlaceholderInheritance(box, layout, master);
  return box.size.w > 0 && box.size.h > 0 ? box : undefined;
}

// A picture keeps its aspect ratio, centered in the box; a table or chart keeps
// its size, since resizing would rescale its grid.
function fitIntoBox(
  node: SlideNode,
  box: { position: NodePosition; size: NodeSize },
): { position: NodePosition; size?: NodeSize } {
  if (node.nodeType !== "picture") return { position: box.position };
  const scale = Math.min(box.size.w / node.size.w, box.size.h / node.size.h);
  if (!Number.isFinite(scale) || scale <= 0) return box;
  const size = { w: node.size.w * scale, h: node.size.h * scale };
  return {
    position: {
      x: box.position.x + (box.size.w - size.w) / 2,
      y: box.position.y + (box.size.h - size.h) / 2,
    },
    size,
  };
}

function detachElement(element: Element): () => void {
  const parent = element.parentElement;
  const ref = element.nextElementSibling;
  removeChild(element);
  return () => {
    if (parent) insertChild(parent, element, ref);
  };
}

function replaceElement(element: Element, replacement: Element): () => void {
  const parent = element.parentElement;
  if (!parent) return () => {};
  insertChild(parent, replacement, element);
  removeChild(element);
  return () => {
    insertChild(parent, element, replacement);
    removeChild(replacement);
  };
}

async function setLayoutRelationship(
  pres: PresentationData,
  slide: SlideData,
  layoutId: string,
): Promise<() => void> {
  const sourcePackage = requirePkg(pres);
  const relsPath = relsPathFor(slide.id);
  const existingText = await sourcePackage.readText(relsPath);
  const relsText = existingText ?? EMPTY_RELS;
  const relsRootElement = requireElement(parseXml(relsText), "slide rels root");
  // Slides live in ppt/slides/, so the layout target is relative to it.
  const target = `../${layoutId.replace(/^ppt\//, "")}`;

  let relElement = Array.from(relsRootElement.children).find((child) =>
    child.getAttribute("Type")?.endsWith("/slideLayout"),
  );
  if (!relElement) {
    relElement = relsRootElement.ownerDocument.createElementNS(
      RELS_NS,
      "Relationship",
    );
    relElement.setAttribute("Id", nextRelId(slide.rels));
    relElement.setAttribute("Type", SLIDE_LAYOUT_REL_TYPE);
    insertChild(relsRootElement, relElement, null);
  }
  relElement.setAttribute("Target", target);
  sourcePackage.setEntry(
    relsPath,
    serializePartText(relsRootElement, relsText),
  );

  const rId = relElement.getAttribute("Id") ?? "";
  const prevEntry = slide.rels.get(rId);
  slide.rels.set(rId, {
    type: relElement.getAttribute("Type") ?? SLIDE_LAYOUT_REL_TYPE,
    target,
  });

  return () => {
    if (prevEntry) slide.rels.set(rId, prevEntry);
    else slide.rels.delete(rId);
    if (existingText === undefined) sourcePackage.deleteEntry(relsPath);
    else sourcePackage.setEntry(relsPath, existingText);
  };
}

async function applySetSlideLayout(
  pres: PresentationData,
  op: SetSlideLayoutOperation,
): Promise<EditResult> {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  const layout = pres.layouts.get(op.layoutId);
  if (!layout) {
    throw new Error(`applyEdit: unknown slide layout "${op.layoutId}".`);
  }
  materializeSlide(pres, slide);
  const spTree = requireSpTree(pres, slide);
  const doc = spTree.ownerDocument;
  const master = pres.masters.get(pres.layoutToMaster.get(op.layoutId) ?? "");

  const slots = layout.placeholders.flatMap(({ node }): LayoutSlot[] => {
    const ph = placeholderElement(node);
    if (!ph) return [];
    const type = ph.getAttribute("type") ?? undefined;
    const idx = ph.getAttribute("idx");
    return [
      {
        sp: node,
        ph,
        type,
        idx: idx === null ? undefined : Number(idx),
        kind: placeholderKind(type),
        taken: false,
      },
    ];
  });
  const placeholders = slide.nodes.filter((node) => node.placeholder);
  const matches = matchLayoutSlots(placeholders, slots);
  let freeIdx =
    Math.max(
      0,
      ...slots.map((slot) => slot.idx ?? 0),
      ...placeholders.map((node) => node.placeholder?.idx ?? 0),
    ) + 1;

  const undos = [await setLayoutRelationship(pres, slide, op.layoutId)];
  for (const node of placeholders) {
    const element = shapeElementOf(node);
    const slot = matches.get(node);
    if (slot) {
      const ph = placeholderElement(new SafeXmlNode(element));
      const phCopy = doc.importNode(slot.ph, true) as Element;
      phCopy.removeAttribute("hasCustomPrompt");
      if (ph) undos.push(replaceElement(ph, phCopy));

      if (node.nodeType === "shape") {
        // Without its own xfrm, the shape inherits the new placeholder's geometry.
        const spPr = childNamed(element, "spPr");
        const xfrm = spPr && childNamed(spPr, "xfrm");
        if (xfrm) undos.push(detachElement(xfrm));
      } else {
        const box = layoutSlotBox(slot, layout, master);
        if (box) {
          undos.push(
            applySetNodeTransform(pres, {
              type: "setNodeTransform",
              slideId: slide.id,
              nodeId: node.id,
              ...fitIntoBox(node, box),
            }).undo,
          );
        }
      }
    } else if (
      SKIPPED_PLACEHOLDER_TYPES.has(node.placeholder?.type ?? "") ||
      (node.nodeType === "shape" && !hasVisibleText(node))
    ) {
      undos.push(
        detachElement(element),
        removeAnimationsOf(pres, slide, element),
      );
    } else {
      // A kept placeholder sharing an idx with one of the new layout's would
      // inherit that placeholder's styles and prompt.
      const ph = placeholderElement(new SafeXmlNode(element));
      const idx = node.placeholder?.idx ?? 0;
      if (ph && slots.some((slot) => (slot.idx ?? 0) === idx)) {
        const phCopy = ph.cloneNode(true) as Element;
        phCopy.setAttribute("idx", String(freeIdx++));
        undos.push(replaceElement(ph, phCopy));
      }
      // Content with nowhere to go stays where it is, so it needs its own xfrm.
      undos.push(
        applySetNodeTransform(pres, {
          type: "setNodeTransform",
          slideId: slide.id,
          nodeId: node.id,
        }).undo,
      );
    }
  }

  const extLst = childNamed(spTree, "extLst");
  let nextId = nextShapeId(spTree);
  for (const slot of slots) {
    if (slot.taken || slot.sp.localName !== "sp") continue;
    if (SKIPPED_PLACEHOLDER_TYPES.has(slot.type ?? "")) continue;
    const sp = createPlaceholderFromLayout(doc, slot.sp, nextId);
    if (!sp) continue;
    nextId++;
    insertChild(spTree, sp, extLst);
    undos.push(() => removeChild(sp));
  }

  const prevNodes = slide.nodes;
  const prevLayoutId = slide.layoutIndex;
  slide.layoutIndex = op.layoutId;
  reindexSlides(pres);
  slide.nodes = new SafeXmlNode(spTree).allChildren().flatMap((child) => {
    const node = parseRenderableChild(child, {
      rels: slide.rels,
      partPath: slide.id,
      diagramDrawings: pres.diagramDrawings,
    });
    return node ? [node] : [];
  });
  resolveSlideNodePlaceholders(pres, slide, slide.nodes);
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      for (let i = undos.length - 1; i >= 0; i--) undos[i]();
      slide.nodes = prevNodes;
      slide.layoutIndex = prevLayoutId;
      reindexSlides(pres);
      sourcePackage.markDirty(slide.id);
    },
  };
}

function applySetSlideBackground(
  pres: PresentationData,
  op: SetSlideBackgroundOperation,
): EditResult {
  const sourcePackage = requirePkg(pres);
  const slide = findSlide(pres, op.slideId);
  materializeSlide(pres, slide);
  const color = op.color === null ? null : parseHexColor(op.color);

  const cSld = sourcePackage.getXmlRoot(slide.id)?.child("cSld");
  const cSldElement = cSld ? requireElement(cSld, "cSld") : null;
  if (!cSldElement)
    throw new Error(`applyEdit: slide part "${slide.id}" is not loaded.`);

  const prevBackground = slide.background;
  const oldBg = childNamed(cSldElement, "bg");
  const ref = oldBg?.nextElementSibling ?? cSldElement.firstElementChild;

  let newBg: Element | null = null;
  if (color !== null) {
    const doc = cSldElement.ownerDocument;
    newBg = doc.createElementNS(P_NS, "p:bg");
    const bgPr = doc.createElementNS(P_NS, "p:bgPr");
    bgPr.appendChild(solidFillElement(doc, color));
    bgPr.appendChild(doc.createElementNS(A_NS, "a:effectLst"));
    newBg.appendChild(bgPr);
  }

  if (oldBg) removeChild(oldBg);
  // p:bg is the first child of p:cSld.
  if (newBg) insertChild(cSldElement, newBg, ref);
  slide.background = newBg ? new SafeXmlNode(newBg) : undefined;
  sourcePackage.markDirty(slide.id);

  return {
    affectedSlideIds: [slide.id],
    undo: () => {
      const restoreRef =
        newBg?.nextElementSibling ?? cSldElement.firstElementChild;
      if (newBg) removeChild(newBg);
      if (oldBg) insertChild(cSldElement, oldBg, restoreRef);
      slide.background = prevBackground;
      sourcePackage.markDirty(slide.id);
    },
  };
}

// Part names that differ only in case are the same part.
function getIsRelTo({ id }: RelsOwner, rel: RelEntry, path: string): boolean {
  return (
    !isExternalTargetMode(rel.targetMode) &&
    resolveRelTarget(containingDir(id), rel.target).toLowerCase() ===
      path.toLowerCase()
  );
}

async function findParts(
  pres: PresentationData,
  startPaths: string[],
  skipped: Iterable<string>,
): Promise<Map<string, RelsOwner>> {
  const sourcePackage = requirePkg(pres);
  const models = new Map<string, { rels?: Map<string, RelEntry> }>([
    ...pres.masters,
    ...pres.layouts,
    ...pres.slides.map((slide) => [slide.id, slide] as const),
  ]);
  const paths = new Map(
    sourcePackage.paths().map((path) => {
      const decoded = decodeZipPath(path);
      return [decoded.toLowerCase(), decoded];
    }),
  );
  const parts = new Map<string, RelsOwner>();
  const seen = new Set(skipped);
  let next = startPaths;
  while (next.length > 0) {
    const found = await Promise.all(
      next.map(async (id) => {
        const relsPath = id ? relsPathFor(id) : "_rels/.rels";
        const rels =
          models.get(id)?.rels ??
          parseRels((await sourcePackage.readText(relsPath)) ?? "");
        return { id, rels };
      }),
    );
    next = [];
    for (const part of found) {
      parts.set(part.id.toLowerCase(), part);
      seen.add(part.id.toLowerCase());
    }
    for (const { id, rels } of found) {
      for (const { target, targetMode } of rels.values()) {
        if (isExternalTargetMode(targetMode)) continue;
        const targetPath = resolveRelTarget(containingDir(id), target);
        const path = sourcePackage.has(targetPath)
          ? targetPath
          : paths.get(targetPath.toLowerCase());
        if (!path || seen.has(path.toLowerCase())) continue;
        seen.add(path.toLowerCase());
        next.push(path);
      }
    }
  }
  return parts;
}

const SLIDE_REFERENCE_NAMES = [
  "hlinkClick",
  "hlinkHover",
  "hlinkMouseOver",
  "sldId",
  "sld",
];

// A reference to a part that has left the package makes PowerPoint repair the file.
async function removeSlideReferences(
  pres: PresentationData,
  part: RelsOwner,
  target: SlideData,
  slideNumber: string | null,
): Promise<(() => void)[]> {
  const ids = [...part.rels].flatMap(([id, rel]) =>
    getIsRelTo(part, rel, target.id) ? [id] : [],
  );
  if (ids.length === 0) return [];

  const sourcePackage = requirePkg(pres);
  const undos: (() => void)[] = [];
  const slide = pres.slides.find(({ id }) => id === part.id);
  if (slide) materializeSlide(pres, slide);
  const liveRoot = sourcePackage.getXmlRoot(part.id);
  const text = liveRoot ? "" : ((await sourcePackage.readText(part.id)) ?? "");
  const root = (liveRoot ?? parseXml(text)).element;
  if (!root) return [(await removeSlideRels(pres, part, ids)).undo];

  for (const element of SLIDE_REFERENCE_NAMES.flatMap((name) =>
    descendantsNamed(root, name),
  )) {
    const id = new SafeXmlNode(element).attr("r:id") ?? "";
    // Sections list slides by number instead of by relationship.
    const isInSection =
      element.localName === "sldId" &&
      element.parentElement?.parentElement?.localName === "section" &&
      element.getAttribute("id") === slideNumber;
    if (!ids.includes(id) && !isInSection) continue;
    undos.push(detachElement(element));
  }
  for (const zoom of descendantsNamed(root, "sldZmObj")) {
    if (zoom.getAttribute("sldId") !== slideNumber) continue;
    let content = zoom.parentElement;
    while (content && content.localName !== "AlternateContent")
      content = content.parentElement;
    const picture =
      content && childNamed(content, "Fallback")?.firstElementChild;
    if (picture)
      undos.push(replaceElement(content!, picture.cloneNode(true) as Element));
  }

  if (undos.length > 0) {
    if (liveRoot) {
      sourcePackage.markDirty(part.id);
    } else {
      const write = (content: string) => {
        sourcePackage.setEntry(part.id, content);
        if (pres.diagramDrawings?.has(part.id))
          pres.diagramDrawings.set(part.id, content);
      };
      write(serializePartText(root, text));
      undos.push(() => write(text));
    }
  }
  for (const node of slide?.nodes ?? []) {
    const { hlinkClick } = node;
    if (!ids.includes(hlinkClick?.rId ?? "")) continue;
    node.hlinkClick = undefined;
    undos.push(() => {
      node.hlinkClick = hlinkClick;
    });
  }

  const usedIds = relationshipIdsIn(root);
  const unused = ids.filter((id) => !usedIds.includes(id));
  undos.push((await removeSlideRels(pres, part, unused)).undo);

  // A duplicated slide shares its notes, which have to name a slide that's left.
  const notesOwners = pres.slides.filter(
    (other) =>
      other !== target &&
      [...other.rels.values()].some(
        (rel) =>
          rel.type.endsWith("/notesSlide") && getIsRelTo(other, rel, part.id),
      ),
  );
  const hasOwner = notesOwners.some(({ id }) =>
    [...part.rels.values()].some((rel) => getIsRelTo(part, rel, id)),
  );
  if (notesOwners.length > 0 && !hasOwner) {
    const { undo } = await addSlideRels(pres, part, [
      { type: SLIDE_REL_TYPE, target: encodeURI(`/${notesOwners[0].id}`) },
    ]);
    undos.push(undo);
  }
  return undos;
}

async function applyDeleteSlide(
  pres: PresentationData,
  op: DeleteSlideOperation,
): Promise<EditResult> {
  if (pres.slides.length <= 1) {
    throw new Error("applyEdit: cannot delete the last slide in the deck.");
  }

  const ctx = await loadSlideListContext(pres);
  const { sourcePackage } = ctx;
  const slide = findSlide(pres, op.slideId);
  const slideIndex = pres.slides.indexOf(slide);
  const slideNumber = findSldIdEntry(ctx, op.slideId).element.getAttribute(
    "id",
  );

  const keptParts = await findParts(
    pres,
    [
      "",
      PRESENTATION_PATH,
      ...pres.layouts.keys(),
      ...pres.slides.flatMap(({ id }) => (id === slide.id ? [] : [id])),
    ],
    [slide.id.toLowerCase()],
  );
  const removedParts = await findParts(pres, [slide.id], keptParts.keys());

  const undos: (() => void)[] = [];
  const affectedSlideIds = [slide.id];
  for (const part of keptParts.values()) {
    const undoPart = await removeSlideReferences(
      pres,
      part,
      slide,
      slideNumber,
    );
    undos.push(...undoPart);
    if (undoPart.length > 0 && pres.slides.some(({ id }) => id === part.id))
      affectedSlideIds.push(part.id);
  }

  const ctText = (await sourcePackage.readText(CONTENT_TYPES_PATH)) ?? "";
  const ctRoot = parseXml(ctText);
  for (const override of ctRoot.children("Override")) {
    const path = resolveRelTarget("", override.attr("PartName") ?? "");
    if (removedParts.has(path.toLowerCase())) removeChild(override.element!);
  }
  sourcePackage.setEntry(
    CONTENT_TYPES_PATH,
    serializePartText(
      requireElement(ctRoot, "[Content_Types].xml root"),
      ctText,
    ),
  );
  undos.push(() => sourcePackage.setEntry(CONTENT_TYPES_PATH, ctText));

  for (const { id } of removedParts.values()) {
    if (id.startsWith("ppt/media/")) getIssuedMediaPaths(pres).add(id);
    undos.push(sourcePackage.detachEntry(id));
    undos.push(sourcePackage.detachEntry(relsPathFor(id)));
  }

  pres.slides.splice(slideIndex, 1);
  reindexSlides(pres);
  undos.push(() => {
    pres.slides.splice(slideIndex, 0, slide);
    reindexSlides(pres);
  });

  return { affectedSlideIds, undo: undoAll(undos) };
}
