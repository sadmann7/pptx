import * as React from "react";

import type {
  EditOperation,
  EditResult,
  GroupNodeData,
  NodeClipboard,
  NodeOrder,
  NodePosition,
  ParagraphList,
  ParagraphStyle,
  ResolvedParagraphStyle,
  SetTextBodyParagraph,
  ShapeNodeData,
  SlideNode,
  TableCellAddress,
  TableCellRange,
  TableCellStyle,
  TableNodeData,
  TextRange,
  TextBoxStyle,
  TextStyle,
} from "@diceui/pptx-core";
import {
  canUngroupNode,
  copyNodes,
  findSlideNode,
  getGroupChildren,
  getParagraphStyles,
  getTextBoxStyle,
  getTableCellOrigin,
  getTableCellRange,
  MAX_PARAGRAPH_LEVEL,
  PPTX_ATTRS,
  PPTX_DATASET,
} from "@diceui/pptx-core";

import {
  RootContext,
  useActiveSlide,
  useSlideRevision,
  useStoreContext,
  useStoreSelector,
} from "../context";
import { useLatestRef } from "../hooks";
import type { PrimitiveProps } from "../render";
import { mergeRefs, renderElement } from "../render";
import type { ActiveTextBoxStyle, DrawTool, TableChange } from "./channel";
import {
  getIsControlsEvent,
  getIsControlsTarget,
  getSelectionChannel,
} from "./channel";
import {
  readClipboardToken,
  stashNodes,
  takeStash,
  writeClipboardToken,
} from "./clipboard";
import { getReportedMode, SelectionPartsContext } from "./context";
import type { HandleDirection, Rect } from "./geometry";
import {
  constrainMove,
  DRAG_THRESHOLD,
  getHandleCursor,
  getNodeBounds,
  getNodeRect,
  getPasteboardOverhang,
  getPointerAngle,
  getResizedRects,
  isBandDrag,
  mergeSelection,
  normalizeAngle,
  ROTATION_STEP,
  toggleSelection,
} from "./geometry";
import { Marquee } from "./marquee";
import { ResizeHandle } from "./resize-handle";
import { ROTATE_CURSOR, RotateHandle } from "./rotate-handle";
import { SelectionBox } from "./selection-box";
import type { SnapGuide as SnapGuideData } from "./snap";
import { getUnionRect, SNAP_THRESHOLD, snapMove, snapResize } from "./snap";
import { SnapGuide } from "./snap-guide";
import { readCellGrid, writeCellGrid } from "./table-clipboard";
import type { ActiveTextStyle } from "./text-range";
import {
  cleanText,
  cloneRunTemplate,
  expandToLink,
  expandToWord,
  getActiveTextStyle,
  getCellAddress,
  getDomPoint,
  getIsSameCell,
  getLineBlocks,
  getMarker,
  getMarkers,
  getParagraphElements,
  getParagraphText,
  getPlainText,
  getRangeRuns,
  getTableCells,
  getTextBody,
  getTextRange,
  placeholderPromptOf,
  readBackTextBody,
  repairLineBreaks,
  replaceTextRange,
  restoreMarkers,
  textBodyChanged,
  textContainerOf,
  trimTripleClick,
} from "./text-range";

const SELECTION_NAME = "Presentation.Selection";

// A resting finger wanders more than a mouse, so a touch moves this many screen px before it drags.
const TOUCH_SLOP = 10;

// Under the 500 ms after which browsers and menus act on a long press, so they read the new selection.
const TOUCH_HOLD_DELAY = 400;

const ENABLE_DEBUG_LOG = false;

function debugLog(...args: unknown[]): void {
  if (!ENABLE_DEBUG_LOG) return;
  console.debug("[pptx-selection]", ...args);
}

// A press by touch that becomes a tap, or a pan the browser takes over.
interface PendingTap {
  x: number;
  y: number;
  nodeId: string | null;
  additive: boolean;
}

// PowerPoint extends the selection with any of these, for clicks and band drags.
function isMultiSelectEvent(event: React.PointerEvent): boolean {
  return event.shiftKey || event.ctrlKey || event.metaKey;
}

type ModifierEvent = Pick<PointerEvent, "altKey" | "ctrlKey" | "metaKey">;

function getIsMac(): boolean {
  return (
    typeof navigator !== "undefined" &&
    /Mac|iPhone|iPad/.test(navigator.platform)
  );
}

function isDuplicateDragEvent(event: ModifierEvent): boolean {
  return getIsMac() ? event.altKey : event.ctrlKey;
}

function isFreePlaceEvent(event: ModifierEvent): boolean {
  return getIsMac() ? event.metaKey : event.altKey;
}

function getIsNativeUndoTarget(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement)) return false;
  return (
    target.isContentEditable ||
    target.tagName === "INPUT" ||
    target.tagName === "TEXTAREA" ||
    target.tagName === "SELECT"
  );
}

// `boundary` is `Root`'s element, or the overlay without `Root`. An unfocused
// page (`body`) goes to the deck, so shortcuts work before anything is clicked.
function getIsPresentationEvent(
  event: Event,
  boundary: HTMLElement | null,
): boolean {
  const target = event.target;
  if (!(target instanceof Node)) return true;
  if (
    target === document ||
    target === document.body ||
    target === document.documentElement
  ) {
    return true;
  }
  // An editor toolbar is part of the deck's UI: undo after pressing Bold
  // undoes the bold.
  if (getIsControlsEvent(event)) return true;
  return boundary?.contains(target) ?? false;
}

function getAnnouncement(
  state: InternalState,
  selectedNodes: SlideNode[],
  isMultiSelect: boolean,
  parent?: SlideNode,
): string {
  const name = selectedNodes[0]?.name;
  if (state.mode === "text") return `Editing text in ${name || "shape"}`;
  if (selectedNodes.length > 1)
    return `${selectedNodes.length} shapes selected`;
  // A name alone wouldn't say whether the last tap added or removed a shape.
  if (isMultiSelect)
    return selectedNodes.length === 1
      ? "1 shape selected"
      : "No shapes selected";
  if (selectedNodes.length === 0) return "";
  return parent
    ? `${name || "Shape"} in ${parent.name || "group"} selected`
    : `${name || "Shape"} selected`;
}

function getNodePath(element: Element): string[] {
  const path: string[] = [];
  for (
    let current: Element | null = element;
    current;
    current = current.parentElement
  ) {
    const childId = current.getAttribute(PPTX_ATTRS.childId);
    const nodeId = current.getAttribute(PPTX_ATTRS.nodeId);
    if (childId !== null) path.unshift(childId);
    if (nodeId !== null) return [nodeId, ...path];
  }
  return [];
}

const VISUALLY_HIDDEN: React.CSSProperties = {
  position: "absolute",
  width: 1,
  height: 1,
  margin: -1,
  padding: 0,
  overflow: "hidden",
  clip: "rect(0 0 0 0)",
  whiteSpace: "nowrap",
  border: 0,
};

const PASTABLE_IMAGE_TYPES = new Set(["image/png", "image/jpeg", "image/gif"]);

function getIsUndoEvent(event: KeyboardEvent): boolean {
  if (!(event.ctrlKey || event.metaKey)) return false;
  return !event.shiftKey && event.key.toLowerCase() === "z";
}

function getIsRedoEvent(event: KeyboardEvent): boolean {
  if (!(event.ctrlKey || event.metaKey)) return false;
  const key = event.key.toLowerCase();
  if (key === "y") return !event.shiftKey;
  return key === "z" && event.shiftKey;
}

export type InternalState =
  | { mode: "idle" }
  | { mode: "selected"; nodeIds: string[] }
  | {
      mode: "move";
      nodeIds: string[];
      primaryId: string;
      startX: number;
      startY: number;
      dx: number;
      dy: number;
      moved: boolean;
      // The pressed shape was already the only one selected, so a click edits its text.
      wasSelected?: boolean;
      // Set only for Shift/Ctrl presses, where a click toggles the shape.
      clickIds?: string[];
      duplicate?: boolean;
      guides?: SnapGuideData[];
    }
  | {
      mode: "draw";
      tool: DrawTool;
      startX: number;
      startY: number;
      curX: number;
      curY: number;
    }
  | {
      mode: "marquee";
      startX: number;
      startY: number;
      curX: number;
      curY: number;
      // Empty for a plain band, which replaces the selection.
      baseIds: string[];
      // Set when the press landed on a shape that a click toggles.
      clickIds?: string[];
    }
  | {
      mode: "resize";
      nodeIds: string[];
      // The node whose handle is dragged sets the scale factors.
      handleNodeId: string;
      handle: HandleDirection;
      startX: number;
      startY: number;
      dx: number;
      dy: number;
      lockAspect: boolean;
      guides?: SnapGuideData[];
    }
  | {
      mode: "rotate";
      nodeIds: string[];
      // Shift steps the angle of the node whose handle is dragged.
      handleNodeId: string;
      // Client pixels.
      centerX: number;
      centerY: number;
      startAngle: number;
      delta: number;
    }
  | {
      mode: "text";
      nodeId: string;
      cell?: TableCellAddress;
      rangeEnd?: TableCellAddress;
      rangeStart?: TableCellAddress;
      editingElement: HTMLElement;
    };

interface TableBorderDrag {
  nodeId: string;
  axis: "column" | "row";
  index: number;
  start: number;
  position: NodePosition;
  columns: number[];
  rows: number[];
  next: { columns: number[]; rows: number[]; position: NodePosition } | null;
}

// One finger draws in multi-select, so the browser's own scrolling is off there.
function scrollAncestors(element: Element, dx: number, dy: number): void {
  let left = dx;
  let top = dy;
  const page = document.scrollingElement;
  for (
    let ancestor = element.parentElement;
    ancestor && (left !== 0 || top !== 0);
    ancestor = ancestor.parentElement
  ) {
    const { overflowX, overflowY } = getComputedStyle(ancestor);
    const isPage = ancestor === page;
    const { scrollLeft, scrollTop } = ancestor;
    if (isPage ? overflowX !== "hidden" : /auto|scroll/.test(overflowX))
      ancestor.scrollLeft += left;
    if (isPage ? overflowY !== "hidden" : /auto|scroll/.test(overflowY))
      ancestor.scrollTop += top;
    if (ancestor.scrollLeft !== scrollLeft) left = 0;
    if (ancestor.scrollTop !== scrollTop) top = 0;
  }
}

// Google Slides' shortcuts, by physical key since Shift changes what the digits type.
const LIST_KEYS: Record<string, ParagraphList | undefined> = {
  Digit7: "number",
  Digit8: "bullet",
};

const MAX_TYPED_LINES = 20;
const ESCAPE = "\x1b";
const MIN_TABLE_TRACK = 12;
const TABLE_BORDER_SIZE = 8;
const TABLE_EDGE_SIZE = 5;

// `stateRef` lags pending updates, such as a re-entry onto a re-rendered cell,
// so range changes apply to the latest state instead of spreading the ref.
function withCellRange(
  rangeEnd: TableCellAddress | undefined,
  rangeStart?: TableCellAddress,
): (previous: InternalState) => InternalState {
  return (previous) =>
    previous.mode === "text" ? { ...previous, rangeEnd, rangeStart } : previous;
}

function previewTableGrid(
  element: HTMLElement | null,
  columns: number[],
  rows: number[],
  position: NodePosition,
): void {
  if (!element) return;
  const width = columns.reduce((sum, size) => sum + size, 0);
  const height = rows.reduce((sum, size) => sum + size, 0);
  element.querySelectorAll<HTMLElement>("col").forEach((col, index) => {
    col.style.width = `${(columns[index] / width) * 100}%`;
  });
  element.querySelectorAll<HTMLElement>("tr").forEach((tr, index) => {
    tr.style.height = `${(rows[index] / height) * 100}%`;
  });
  element.style.left = `${position.x}px`;
  element.style.top = `${position.y}px`;
  element.style.width = `${width}px`;
  element.style.height = `${height}px`;
}

interface TextRestore {
  nodeId: string;
  cell?: TableCellAddress;
  range: TextRange;
  // Off while a toolbar field such as a font size box holds focus.
  focus: boolean;
}

/** The selection as reported to `onSelectionChange`. */
export interface SelectionChangeEvent {
  /** Ids of every selected node, in selection order. Empty when nothing is selected. */
  nodeIds: string[];

  /** The selected nodes themselves, matching `nodeIds`. */
  nodes: SlideNode[];
}

/** The current interaction state of the edit layer. */
export interface SelectionState {
  /** Interaction mode of the selection. */
  mode:
    | "idle"
    | "selected"
    | "move"
    | "resize"
    | "rotate"
    | "text"
    | "marquee"
    | "draw";

  /**
   * The slide node currently selected, or `null` when nothing is selected.
   * With a multi-selection this is the first selected node.
   */
  selectedNode: SlideNode | null;

  /** All selected slide nodes (empty when nothing is selected). */
  selectedNodes: SlideNode[];
}

export interface SelectionProps extends PrimitiveProps<"div", SelectionState> {
  /**
   * Whether `Ctrl/Cmd+Z` and `Ctrl/Cmd+Shift+Z` (or `Ctrl/Cmd+Y`) undo and redo the
   * deck within `Presentation.Root`. Text fields keep their own undo.
   *
   * @default false
   *
   * ```tsx
   * <Presentation.Selection undoRedoShortcuts />
   * ```
   */
  undoRedoShortcuts?: boolean;

  /** Event handler called after an undo triggers. */
  onUndo?: (status: "success" | "empty", error?: unknown) => void;

  /** Event handler called after a redo triggers. */
  onRedo?: (status: "success" | "empty", error?: unknown) => void;

  /** Event handler called after a node delete is attempted (keyboard or pointer). */
  onNodeDelete?: (nodeId: string, error?: unknown) => void;

  /** Event handler called after a node move or resize is attempted. */
  onNodeTransform?: (nodeId: string, error?: unknown) => void;

  /** Event handler called after inline text editing is committed (or errors). */
  onTextChange?: (nodeId: string, error?: unknown) => void;

  /**
   * Event handler called whenever the selected nodes change. Also called with an
   * empty selection when the active slide changes.
   *
   * ```tsx
   * onSelectionChange={({ nodes }) => setInspectedShape(nodes[0] ?? null)}
   * ```
   */
  onSelectionChange?: (event: SelectionChangeEvent) => void;

  /**
   * Whether moving and resizing snap to the slide's edges and center and to
   * other shapes' edges and centers, with guides showing what lined up. Hold
   * Alt, or Cmd on macOS, while dragging to place freely.
   *
   * @default true
   */
  snapping?: boolean;

  /**
   * How close, in screen pixels, an edge or center has to come to snap.
   *
   * @default 6
   */
  snapThreshold?: number;

  /** Event handler called when the interaction mode changes, such as entering text editing or starting a drag. */
  onModeChange?: (
    mode: SelectionState["mode"],
    previousMode: SelectionState["mode"],
  ) => void;
}

const SelectionImpl = React.forwardRef<HTMLDivElement, SelectionProps>(
  function SelectionImpl(
    {
      render,
      onNodeDelete,
      onNodeTransform,
      onTextChange,
      onSelectionChange,
      onModeChange,
      snapping = true,
      snapThreshold = SNAP_THRESHOLD,
      children,
      ...selectionImplProps
    },
    forwardedRef,
  ) {
    const store = useStoreContext(SELECTION_NAME);
    const presentation = useStoreSelector(store, (s) => s.presentation, null);
    const slideId = useStoreSelector(store, (s) => s.activeSlideId, null);
    const slide = useActiveSlide(store);
    const zoom = useStoreSelector(store, (s) => s.zoom, 1);

    const rootRef = React.useRef<HTMLDivElement>(null);
    const rootContext = React.useContext(RootContext);
    const frameRef = React.useRef<HTMLDivElement>(null);
    const [state, setState] = React.useState<InternalState>({ mode: "idle" });
    const [drawTool, setDrawTool] = React.useState<DrawTool | null>(null);
    const [isMultiSelect, setIsMultiSelect] = React.useState(false);
    // Table borders are measured from the rendered slide, which SlideImpl
    // replaces after this renders; one more render a frame later catches up.
    const [, setLayoutFrame] = React.useState(0);

    const stateRef = useLatestRef(state);
    const isMultiSelectRef = useLatestRef(isMultiSelect);

    // Typed text is re-wrapped in this run span clone when the browser destroys
    // every run span (select-all + delete), so it keeps the run's styling.
    const runTemplateRef = React.useRef<{
      nodeId: string;
      span: HTMLElement;
    } | null>(null);

    // List markers of the edited text as rendered, by paragraph index.
    const markersRef = React.useRef<Map<string, HTMLElement>>(new Map());

    // The last text range selected in text mode. Pressing a toolbar moves focus
    // (and often the document selection) out of the text, so formatting reads
    // the range from here once the live selection has left.
    const savedRangeRef = React.useRef<Range | null>(null);

    const pendingRestoreRef = React.useRef<TextRestore | null>(null);

    const entryTextRef = React.useRef<{
      element: HTMLElement;
      text: string;
    } | null>(null);

    // Keys typed while a re-render has replaced the text being edited, and focus
    // has nowhere to go; they're typed in once editing resumes.
    const heldKeysRef = React.useRef("");
    // Text an edit has split or joined, until the render that replaces it.
    const replacedTextRef = React.useRef<HTMLElement | null>(null);

    // Changing the markers during an IME composition would cut it off.
    const isComposingRef = React.useRef(false);

    // WebKit sends `beforeinput` for the editor's own commands too.
    const isRunningCommandRef = React.useRef(false);

    const editedStyleRef = React.useRef<{
      element: HTMLElement;
      whiteSpace: string;
      overflowY: string;
    } | null>(null);

    // A bump means SlideImpl replaces the slide DOM, so text mode re-attaches
    // contentEditable to the fresh DOM.
    const slideRevision = useSlideRevision(store, slideId);

    function findNode(nodeId: string): SlideNode | undefined {
      return presentation && slideId
        ? findSlideNode(presentation, slideId, nodeId)?.node
        : undefined;
    }

    // The groups around a node, outermost first.
    function getParents(nodeId: string): GroupNodeData[] {
      return presentation && slideId
        ? (findSlideNode(presentation, slideId, nodeId)?.parents ?? [])
        : [];
    }

    function getParent(nodeId: string): GroupNodeData | undefined {
      return getParents(nodeId).at(-1);
    }

    function getSiblings(nodeId: string): SlideNode[] {
      const parent = getParent(nodeId);
      return parent && presentation && slideId
        ? getGroupChildren(presentation, slideId, parent.id)
        : (slide?.nodes ?? []);
    }

    // A group stands for the shapes inside it, so an edit never reaches one twice.
    function dropNested(nodeIds: string[]): string[] {
      return nodeIds.filter(
        (id) => !getParents(id).some((parent) => nodeIds.includes(parent.id)),
      );
    }

    const selectedIds: string[] =
      state.mode === "selected" ||
      state.mode === "move" ||
      state.mode === "resize" ||
      state.mode === "rotate"
        ? state.nodeIds
        : state.mode === "text"
          ? [state.nodeId]
          : // An additive band keeps its base selection outlined while dragging.
            state.mode === "marquee"
            ? state.baseIds
            : [];
    const selectedNodes = selectedIds
      .map(findNode)
      .filter((node): node is SlideNode => node !== undefined);
    const selectedNode = selectedNodes[0] ?? null;
    const isSoloSelection = selectedNodes.length === 1;

    const isTextMode = state.mode === "text";
    const selectedParent = selectedNode
      ? getParent(selectedNode.id)
      : undefined;
    const announcement = getAnnouncement(
      state,
      selectedNodes,
      isMultiSelect,
      selectedParent,
    );
    const mode = getReportedMode(state);
    const publicState: SelectionState = { mode, selectedNode, selectedNodes };

    // Selection changes come from ~25 pointer and keyboard paths, some in document
    // listeners, so diffing one derived key keeps a single notification site that
    // can't drift from the rendered selection.
    const onSelectionChangeRef = useLatestRef(onSelectionChange);
    const onModeChangeRef = useLatestRef(onModeChange);
    const selectedIdsRef = useLatestRef(selectedIds);
    const selectedNodesRef = useLatestRef(selectedNodes);
    const selectionKey = selectedIds.join("\u0000");
    const cellKey =
      state.mode === "text" && state.cell
        ? `${state.cell.row},${state.cell.column},${state.rangeEnd?.row},${state.rangeEnd?.column},${state.rangeStart?.row},${state.rangeStart?.column}`
        : "";
    const previousModeRef = React.useRef(mode);

    React.useEffect(() => {
      onSelectionChangeRef.current?.({
        nodeIds: selectedIdsRef.current,
        nodes: selectedNodesRef.current,
      });
      // oxlint-disable-next-line react-hooks/exhaustive-deps -- the joined key is the change signal; payload is read from refs
    }, [selectionKey, onSelectionChangeRef, selectedIdsRef, selectedNodesRef]);

    React.useEffect(() => {
      const previousMode = previousModeRef.current;
      if (previousMode === mode) return;
      previousModeRef.current = mode;
      onModeChangeRef.current?.(mode, previousMode);
    }, [mode, onModeChangeRef]);

    const isBanding =
      state.mode === "marquee" &&
      isBandDrag(state.startX, state.startY, state.curX, state.curY);

    const handleNode =
      state.mode === "resize"
        ? selectedNodes.find((node) => node.id === state.handleNodeId)
        : null;
    const resizeRects =
      state.mode === "resize" && handleNode
        ? getResizedRects(
            selectedNodes,
            handleNode,
            state.handle,
            state.dx,
            state.dy,
            state.lockAspect,
          )
        : null;

    // Shapes dragged past the slide edge render unclipped in edit mode, so the hit
    // surface extends to every node's bounds to keep them clickable. Memoized on
    // `slideRevision`, since this re-renders on every drag pointermove and nodes
    // are mutated in place.
    const pasteboard = React.useMemo(
      () =>
        slide && presentation
          ? getPasteboardOverhang(
              slide.nodes,
              presentation.width,
              presentation.height,
            )
          : { left: 0, top: 0, right: 0, bottom: 0 },
      // oxlint-disable-next-line react-hooks/exhaustive-deps -- nodes mutate in place; revision is the change signal
      [slide, slideRevision, presentation],
    );

    function getSlideWrapper(): HTMLElement | null {
      return rootRef.current?.parentElement?.parentElement ?? null;
    }

    function getShapeElement(nodeId: string): HTMLElement | null {
      const wrapper = getSlideWrapper();
      const id = CSS.escape(nodeId);
      return (
        wrapper?.querySelector<HTMLElement>(`[${PPTX_ATTRS.nodeId}="${id}"]`) ??
        wrapper?.querySelector<HTMLElement>(
          `[${PPTX_ATTRS.childId}="${id}"]`,
        ) ??
        null
      );
    }

    // A leftover text selection under the pointer turns the next press-and-drag
    // into native drag-and-drop, which cancels the pointer stream.
    function clearDocumentSelection(): void {
      const selection = document.getSelection();
      if (selection && !selection.isCollapsed) selection.removeAllRanges();
    }

    function clientToSlide(clientX: number, clientY: number): NodePosition {
      const wrapperRect = getSlideWrapper()?.getBoundingClientRect();
      if (!wrapperRect) return { x: 0, y: 0 };
      return {
        x: (clientX - wrapperRect.left) / zoom,
        y: (clientY - wrapperRect.top) / zoom,
      };
    }

    // The node under a point and the groups around it, outermost first.
    function getHitPath(clientX: number, clientY: number): string[] {
      const root = rootRef.current;
      const wrapper = getSlideWrapper();
      if (!root || !wrapper) return [];
      for (const element of document.elementsFromPoint(clientX, clientY)) {
        if (root.contains(element)) continue;
        if (!wrapper.contains(element)) continue;
        const path = getNodePath(element);
        if (path.length > 0) return path;
      }
      return [];
    }

    // A press picks a whole group, unless the selection is already inside it.
    function getPressTarget(path: string[]): string | null {
      const selected = path.find((id) => selectedIds.includes(id));
      if (selected) return selected;
      const scope = new Set(
        selectedIds.flatMap((id) => getParents(id).map((parent) => parent.id)),
      );
      return (
        path.find(
          (id, index) =>
            index > 0 && scope.has(path[index - 1]) && !scope.has(id),
        ) ??
        path[0] ??
        null
      );
    }

    function hitTest(clientX: number, clientY: number): string | null {
      return getPressTarget(getHitPath(clientX, clientY));
    }

    // Previews a move without waiting for the edit to render.
    function offsetShape(
      node: SlideNode,
      element: HTMLElement | null,
      dx: number,
      dy: number,
    ): void {
      if (!element) return;
      const parent = getParent(node.id);
      if (!parent) {
        element.style.left = `${node.position.x + dx}px`;
        element.style.top = `${node.position.y + dy}px`;
        return;
      }
      // The element is placed along the axes of its group, which can be turned.
      const radians = (-parent.rotation * Math.PI) / 180;
      const cos = Math.cos(radians);
      const sin = Math.sin(radians);
      element.style.translate =
        dx === 0 && dy === 0
          ? ""
          : `${dx * cos - dy * sin}px ${dx * sin + dy * cos}px`;
    }

    function getIsCellPress(nodeId: string): boolean {
      if (isMultiSelect) return false;
      const node = findNode(nodeId);
      const isInGroup = selectedIds.length > 1 && selectedIds.includes(nodeId);
      return node?.nodeType === "table" && !isInGroup && nodeHasText(nodeId);
    }

    function nodeHasText(nodeId: string): boolean {
      const node = findNode(nodeId);
      if (node?.nodeType === "table") return getTableCells(node).length > 0;
      return (
        node?.nodeType === "shape" && Boolean((node as ShapeNodeData).textBody)
      );
    }

    function getTextHost(
      nodeId: string,
      cell?: TableCellAddress,
    ): HTMLElement | null {
      const shapeElement = getShapeElement(nodeId);
      if (!shapeElement || !cell) return shapeElement;
      return shapeElement.querySelector<HTMLElement>(
        `[${PPTX_ATTRS.cell}="${cell.row},${cell.column}"]`,
      );
    }

    function pressIntoCell(
      nodeId: string,
      clientX: number,
      clientY: number,
    ): void {
      const cell = resolveCell(nodeId, clientX, clientY);
      enterTextMode(nodeId, clientX, clientY, undefined, undefined, cell);
      cellDragRef.current = { nodeId, anchor: cell };
    }

    function resolveCell(
      nodeId: string,
      clientX?: number,
      clientY?: number,
    ): TableCellAddress {
      const node = findNode(nodeId);
      const cells = node ? getTableCells(node) : [];
      const shapeElement = getShapeElement(nodeId);
      if (shapeElement && clientX !== undefined && clientY !== undefined) {
        for (const element of document.elementsFromPoint(clientX, clientY)) {
          if (!shapeElement.contains(element)) continue;
          const cell = getCellAddress(element);
          if (cell && cells.some((editable) => getIsSameCell(editable, cell)))
            return cell;
        }
      }
      return cells[0]!;
    }

    function commitEdit<T>(
      action: () => Promise<T>,
      onRollback?: () => void,
      onSuccess?: (result: T) => void,
      onFailure?: (error: unknown) => void,
    ): void {
      action().then(onSuccess, (err) => {
        console.warn("[pptx] edit failed:", err);
        onRollback?.();
        onFailure?.(err);
      });
    }

    function enterTextMode(
      nodeId: string,
      clientX?: number,
      clientY?: number,
      insertText?: string,
      restore?: TextRestore | null,
      cell?: TableCellAddress,
    ): void {
      const shapeElement = getShapeElement(nodeId);
      if (!cell && findNode(nodeId)?.nodeType === "table") {
        cell = resolveCell(nodeId, clientX, clientY);
      }
      const textHost = getTextHost(nodeId, cell);
      const textElement = textHost ? textContainerOf(textHost) : null;
      setIsMultiSelect(false);
      debugLog("enterTextMode", {
        nodeId,
        shapeElementementFound: Boolean(shapeElement),
        textElementFound: Boolean(textElement),
        textElementConnected: textElement?.isConnected,
        textElementHtml: textElement?.outerHTML.slice(0, 200),
      });
      if (!textElement) {
        // Decorative shapes have no text container; don't leave move mode active.
        setState({ mode: "selected", nodeIds: [nodeId] });
        return;
      }

      // A re-render mid-composition removes the element that would have ended it.
      isComposingRef.current = false;
      if (editedStyleRef.current?.element !== textElement) {
        const { whiteSpace, overflowY } = textElement.style;
        editedStyleRef.current = {
          element: textElement,
          whiteSpace,
          overflowY,
        };
        // The shape only grows to fit its text once editing ends.
        textElement.style.overflowY = "visible";
        // Otherwise the browser turns spaces at the edges of a split into non-breaking ones.
        textElement.style.whiteSpace =
          whiteSpace === "nowrap" ? "pre" : "pre-wrap";
      }
      textElement.contentEditable = "plaintext-only";
      if (!textElement.isContentEditable) {
        textElement.contentEditable = "true";
      }
      textElement.style.cursor = "text";
      textElement.style.outline = "none";

      // Captured before the browser can mutate the DOM. A box cleared without a
      // re-render has no run spans left, so the earlier template is kept.
      const templateSource = textElement.querySelector<HTMLElement>(
        `[${PPTX_ATTRS.run}]`,
      );
      if (templateSource) {
        runTemplateRef.current = {
          nodeId,
          span: templateSource.cloneNode(false) as HTMLElement,
        };
      } else if (runTemplateRef.current?.nodeId !== nodeId) {
        runTemplateRef.current = null;
      }

      markersRef.current = getMarkers(textElement);

      // The placeholder prompt paints above the text container and would cover
      // typed text. The commit re-render restores or drops it.
      const placeholderPrompt = shapeElement
        ? placeholderPromptOf(shapeElement)
        : null;
      if (placeholderPrompt) placeholderPrompt.style.display = "none";

      // Caret-from-point hit-tests the DOM, and the overlay still covers the text
      // until React re-renders with `pointerEvents: none`.
      if (rootRef.current) rootRef.current.style.pointerEvents = "none";

      savedRangeRef.current = null;
      if (restore?.focus !== false) focusText(textElement);

      if (restore) {
        restoreTextRange(textElement, restore);
      } else if (clientX !== undefined && clientY !== undefined) {
        placeCaretAtPoint(clientX, clientY);
        const anchor = window.getSelection()?.anchorNode;
        if (!anchor || !textElement.contains(anchor))
          placeCaretAtEnd(textElement);
      } else {
        placeCaretAtEnd(textElement);
      }

      // PowerPoint starts text editing with the typed key as the first character.
      if (
        insertText &&
        !restore &&
        !insertTextNatively(textElement, nodeId, insertText)
      ) {
        insertTextAtCaret(textElement, nodeId, insertText);
      }

      syncMarkers(textElement);
      const selection = window.getSelection();
      debugLog("enterTextMode done", {
        activeElement: document.activeElement?.tagName,
        activeIsTextElement: document.activeElement === textElement,
        selectionAnchorInTextElement: selection?.anchorNode
          ? textElement.contains(selection.anchorNode)
          : null,
        selectionAnchor: selection?.anchorNode?.nodeName,
        isContentEditable: textElement.isContentEditable,
      });

      // Firefox may report no selection change until the caret first moves.
      if (selection?.rangeCount) {
        const range = selection.getRangeAt(0);
        if (textElement.contains(range.commonAncestorContainer))
          savedRangeRef.current = range.cloneRange();
      }

      entryTextRef.current = {
        element: textElement,
        text: getPlainText(readBackTextBody(textElement)),
      };
      // An updater, so a range a drag set since the last render carries over.
      setState((previous) => {
        const isSameCell =
          previous.mode === "text" &&
          previous.nodeId === nodeId &&
          getIsSameCell(previous.cell, cell);
        return {
          mode: "text",
          nodeId,
          cell,
          rangeEnd: isSameCell ? previous.rangeEnd : undefined,
          rangeStart: isSameCell ? previous.rangeStart : undefined,
          editingElement: textElement,
        };
      });
    }

    function syncMarkers(container: HTMLElement): void {
      if (isComposingRef.current) return;
      const selection = window.getSelection();
      const anchor = selection?.anchorNode ?? null;
      const active = getParagraphElements(container).find(
        (paragraph) => anchor && paragraph.contains(anchor),
      );
      restoreMarkers(container, markersRef.current, active ?? null);

      // Home puts Firefox's caret inside the marker.
      const marker = active && getMarker(active);
      if (active && selection?.isCollapsed && marker?.contains(anchor)) {
        const point = getDomPoint(container, {
          paragraphIndex: getParagraphElements(container).indexOf(active),
          offset: 0,
        });
        if (point) selection.collapse(...point);
      }
    }

    function endTextEditing(container: HTMLElement): void {
      isComposingRef.current = false;
      container.contentEditable = "false";
      container.style.cursor = "";
      if (editedStyleRef.current?.element === container) {
        container.style.whiteSpace = editedStyleRef.current.whiteSpace;
        container.style.overflowY = editedStyleRef.current.overflowY;
      }
      editedStyleRef.current = null;
      restoreMarkers(container, markersRef.current, null);
    }

    // A plain-text field takes Enter as a line feed inside the run. Only a rich one
    // splits the paragraph, and only the browser's own command stays on its undo stack.
    function runRichCommand(
      container: HTMLElement,
      command: "insertParagraph" | "insertLineBreak" | "insertText",
      text?: string,
    ): void {
      const { contentEditable } = container;
      container.contentEditable = "true";
      const selection = window.getSelection();
      const paragraph =
        selection?.rangeCount && command === "insertParagraph"
          ? getParagraphElements(container).find((element) =>
              element.contains(selection.getRangeAt(0).startContainer),
            )
          : undefined;
      // Chrome nests the new paragraph in the run when a marker precedes the caret.
      if (paragraph) getMarker(paragraph)?.remove();
      isRunningCommandRef.current = true;
      document.execCommand(command, false, text);
      isRunningCommandRef.current = false;
      container.contentEditable = contentEditable;
    }

    // Firefox can't undo a split that also joined paragraphs, and WebKit loses the caret when
    // a split replaces a whole one, so those cases go through the deck, as do long pastes,
    // which browsers insert slowly. Returns whether it rendered the text again.
    function insertLines(
      current: Extract<InternalState, { mode: "text" }>,
      lines: string[],
    ): boolean {
      const container = getEditingContainer(current);
      if (!container || !slideId) return false;
      const domRange = getEditingDomRange(container);
      const range = domRange && getTextRange(container, domRange);
      const isFlattened = getParagraphElements(container)[0] === container;
      const touched = domRange
        ? getParagraphElements(container).filter((paragraph) =>
            domRange.intersectsNode(paragraph),
          )
        : [];
      if (
        range &&
        (isFlattened ||
          lines.length > MAX_TYPED_LINES ||
          (lines.length > 1 && !domRange.collapsed) ||
          touched.length > 1 ||
          // The browser would split the line's block instead of the paragraph.
          touched.some((paragraph) => getLineBlocks(paragraph).length > 0))
      ) {
        const { paragraphs, caret } = replaceTextRange(
          readBackTextBody(container),
          range,
          lines,
        );
        pendingRestoreRef.current = {
          nodeId: current.nodeId,
          cell: current.cell,
          range: { start: caret, end: caret },
          focus: true,
        };
        replacedTextRef.current = current.editingElement;
        commitEdit(
          () =>
            store.edit({
              type: "setTextBody",
              slideId,
              nodeId: current.nodeId,
              cell: current.cell,
              paragraphs,
            }),
          () => {
            pendingRestoreRef.current = null;
            replacedTextRef.current = null;
            const keys = heldKeysRef.current;
            heldKeysRef.current = "";
            typeHeldKeys(current, keys);
          },
        );
        return true;
      }

      lines.forEach((line, index) => {
        if (index > 0) runRichCommand(container, "insertParagraph");
        if (line) runRichCommand(container, "insertText", line);
      });
      repairRunStyling(container, current.nodeId);
      syncMarkers(container);
      return false;
    }

    function insertBreak(
      current: Extract<InternalState, { mode: "text" }>,
      isSoft: boolean,
    ): boolean {
      if (!isSoft)
        return leaveList(current, "Enter") || insertLines(current, ["", ""]);
      const container = getEditingContainer(current);
      if (container) runRichCommand(container, "insertLineBreak");
      return false;
    }

    function typeHeldKeys(
      current: Extract<InternalState, { mode: "text" }>,
      keys: string,
    ): void {
      for (let index = 0; index < keys.length; index++) {
        const key = keys[index];
        if (key === ESCAPE) {
          doExitTextMode(current);
          return;
        }
        const isBreak = key === "\n" || key === "\v";
        if (!isBreak && key !== "\b") {
          document.execCommand("insertText", false, key);
        } else if (
          isBreak
            ? insertBreak(current, key === "\v")
            : leaveList(current, "Backspace")
        ) {
          heldKeysRef.current = keys.slice(index + 1);
          return;
        } else if (!isBreak) {
          document.execCommand("delete");
        }
      }
    }

    // Enter in an empty list item and Backspace at the start of one step it out of the
    // list, as in Google Slides.
    function leaveList(
      current: Extract<InternalState, { mode: "text" }>,
      key: "Enter" | "Backspace",
    ): boolean {
      const container = getEditingContainer(current);
      const domRange = container && getEditingDomRange(container);
      if (!domRange?.collapsed || current.rangeEnd) return false;
      const caret = getTextRange(container!, domRange)?.start;
      const paragraph =
        caret && getParagraphElements(container!)[caret.paragraphIndex];
      if (!paragraph || caret.offset !== 0 || !getMarker(paragraph))
        return false;
      if (key === "Enter" && getParagraphText(paragraph)) return false;
      const isNested =
        paragraph.dataset[PPTX_DATASET.level] !== undefined && key === "Enter";
      runShortcut(() =>
        isNested
          ? changeIndent(-1)
          : applyFormat("paragraph", { list: "none" }),
      );
      return true;
    }

    // A modal menu leaves the page inert while it animates closed, so the text
    // may not take focus at first.
    function focusText(textElement: HTMLElement): void {
      textElement.focus({ preventScroll: true });
      let frames = 0;
      const retry = () => {
        const current = stateRef.current;
        if (document.activeElement === textElement || !textElement.isConnected)
          return;
        if (current.mode !== "text" || current.editingElement !== textElement)
          return;
        const active = document.activeElement;
        if (
          active &&
          active !== document.body &&
          !active.closest('[role="menu"]')
        )
          return;
        textElement.focus({ preventScroll: true });
        if (++frames < 60) requestAnimationFrame(retry);
      };
      requestAnimationFrame(retry);
    }

    // The new slide DOM commits before the next paint, so a double rAF is the
    // earliest moment the replacement shape element reliably exists.
    function resumeTextEditing(
      nodeId: string,
      cell?: TableCellAddress,
      restore?: TextRestore | null,
    ): void {
      debugLog("resumeTextEditing scheduled", { nodeId });
      requestAnimationFrame(() => {
        requestAnimationFrame(() => {
          debugLog("resumeTextEditing firing", { nodeId });
          enterTextMode(nodeId, undefined, undefined, undefined, restore, cell);
        });
      });
    }

    // Text typed outside a run span renders with unstyled defaults, such as black
    // text on a dark slide.
    function snapCaretIntoRun(scope: HTMLElement): boolean {
      const runs = scope.querySelectorAll<HTMLElement>(`[${PPTX_ATTRS.run}]`);
      const last = runs[runs.length - 1];
      if (!last) return false;
      const selection = window.getSelection();
      if (!selection) return false;

      let target = last.lastChild;
      if (!target || target.nodeType !== Node.TEXT_NODE) {
        target = document.createTextNode("");
        last.appendChild(target);
      }
      // Chrome can't keep the caret in an empty text node, so the first keystroke
      // escapes the span; `interceptTextInsertion` handles that case.
      const range = document.createRange();
      range.setStart(target, (target.textContent ?? "").length);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
      return true;
    }

    function setCaret(node: Node, offset: number): void {
      const selection = window.getSelection();
      if (!selection) return;
      const range = document.createRange();
      range.setStart(node, offset);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
    }

    // An empty paragraph's placeholder `<br>` would push inserted text onto a second
    // line. Any other `<br>` is a real line break.
    function removePlaceholderBreak(from: Node, insertedText: string): void {
      const element =
        from instanceof Element ? (from as HTMLElement) : from.parentElement;
      const paragraphElement = element?.closest<HTMLElement>(
        `[${PPTX_ATTRS.paragraph}]`,
      );
      if (!paragraphElement) return;
      const text = getParagraphText(paragraphElement).replace(/\n/g, "");
      if (text !== cleanText(insertedText)) return;
      for (const child of Array.from(paragraphElement.children)) {
        if (child instanceof HTMLBRElement) child.remove();
      }
    }

    function runTemplateFor(nodeId: string): HTMLElement | null {
      const entry = runTemplateRef.current;
      return entry && entry.nodeId === nodeId ? entry.span : null;
    }

    // `execCommand` keeps the keystroke on the native undo stack. Outside a run's
    // text, a styled span with a zero-width space goes in first to keep its styling.
    function insertTextNatively(
      editingElement: HTMLElement,
      nodeId: string,
      data: string,
    ): boolean {
      const selection = window.getSelection();
      const anchor = selection?.anchorNode;
      if (
        !selection?.isCollapsed ||
        !anchor ||
        !editingElement.contains(anchor) ||
        typeof document.execCommand !== "function"
      ) {
        return false;
      }

      const isInRunText =
        anchor.nodeType === Node.TEXT_NODE &&
        Boolean(anchor.textContent) &&
        Boolean(anchor.parentElement?.closest(`[${PPTX_ATTRS.run}]`));
      if (isInRunText) return document.execCommand("insertText", false, data);

      const host = insertRunHost(editingElement, nodeId, "\u200B");
      setCaret(host, host.length);
      if (!document.execCommand("insertText", false, data)) {
        host.parentElement?.remove();
        return false;
      }
      removePlaceholderBreak(host, data);
      return true;
    }

    function insertRunHost(
      editingElement: HTMLElement,
      nodeId: string,
      text: string,
    ): Text {
      const selection = window.getSelection()!;
      const anchor = selection.anchorNode!;
      const anchorElement =
        anchor instanceof Element
          ? (anchor as HTMLElement)
          : anchor.parentElement;
      const textNode = document.createTextNode(text);

      const runSpan = anchorElement?.closest<HTMLElement>(
        `[${PPTX_ATTRS.run}]`,
      );
      if (runSpan) {
        runSpan.appendChild(textNode);
        return textNode;
      }

      const template = runTemplateFor(nodeId);
      const span = template
        ? cloneRunTemplate(template)
        : document.createElement("span");
      span.appendChild(textNode);
      if (anchorElement?.closest(`[${PPTX_ATTRS.paragraph}]`)) {
        selection.getRangeAt(0).insertNode(span);
      } else {
        // A caret at the container level would land the span below the paragraph,
        // on its own line.
        const paras = editingElement.querySelectorAll<HTMLElement>(
          `[${PPTX_ATTRS.paragraph}]`,
        );
        const lastPara = paras[paras.length - 1];
        if (lastPara) lastPara.appendChild(span);
        else selection.getRangeAt(0).insertNode(span);
      }
      return textNode;
    }

    function insertTextAtCaret(
      editingElement: HTMLElement,
      nodeId: string,
      data: string,
    ): boolean {
      const selection = window.getSelection();
      const anchor = selection?.anchorNode;
      if (
        !anchor ||
        !selection?.isCollapsed ||
        !editingElement.contains(anchor)
      )
        return false;

      const anchorElement =
        anchor instanceof Element
          ? (anchor as HTMLElement)
          : anchor.parentElement;
      const runSpan = anchorElement?.closest<HTMLElement>(
        `[${PPTX_ATTRS.run}]`,
      );

      if (runSpan) {
        if (
          anchor.nodeType === Node.TEXT_NODE &&
          (anchor.textContent ?? "").length > 0
        ) {
          const textNode = anchor as Text;
          const offset = Math.min(selection.anchorOffset, textNode.length);
          textNode.insertData(offset, data);
          setCaret(textNode, offset + data.length);
        } else {
          let textNode = runSpan.lastChild;
          if (!textNode || textNode.nodeType !== Node.TEXT_NODE) {
            textNode = document.createTextNode("");
            runSpan.appendChild(textNode);
          }
          textNode.textContent = (textNode.textContent ?? "") + data;
          setCaret(textNode, (textNode.textContent ?? "").length);
        }
        removePlaceholderBreak(runSpan, data);
        debugLog("inserted into run span", { data });
        return true;
      }

      // Read-back emits this span without a `sourceRun`, so the edit falls back to
      // paragraph defaults.
      const textNode = insertRunHost(editingElement, nodeId, data);
      removePlaceholderBreak(textNode, data);
      setCaret(textNode, textNode.length);
      return true;
    }

    // Chrome can't keep the caret in an empty text node, and select-all + delete
    // removes the run spans, so the browser would insert unstyled text.
    function interceptTextInsertion(
      event: InputEvent,
      editingElement: HTMLElement,
      nodeId: string,
    ): void {
      if (event.inputType !== "insertText" || !event.data) return;
      const selection = window.getSelection();
      const anchor = selection?.anchorNode;
      if (!anchor || !selection.isCollapsed || !editingElement.contains(anchor))
        return;

      const anchorElement =
        anchor instanceof Element
          ? (anchor as HTMLElement)
          : anchor.parentElement;

      // WebKit drops a plain space at the start of a run once more is typed. Read-back
      // turns the non-breaking one into a plain one.
      const link = anchorElement?.closest<HTMLAnchorElement>(
        `a[${PPTX_ATTRS.run}]`,
      );
      if (
        link &&
        anchor === link.lastChild &&
        selection.anchorOffset === anchor.textContent?.length
      ) {
        const span = cloneRunTemplate(link);
        const host = document.createTextNode("\u200B");
        span.appendChild(host);
        link.after(span);
        setCaret(host, host.length);
        const data = event.data.replace(/^ /, "\u00a0");
        if (document.execCommand("insertText", false, data))
          event.preventDefault();
        else span.remove();
        return;
      }

      if (
        anchor.nodeType === Node.TEXT_NODE &&
        (anchor.textContent ?? "").length > 0 &&
        anchorElement &&
        (anchorElement.closest(`[${PPTX_ATTRS.run}]`) ||
          anchorElement.tagName === "SPAN")
      ) {
        return;
      }

      // The browser types into the empty run a new paragraph starts with.
      const run = anchorElement?.closest(`[${PPTX_ATTRS.run}]`);
      if (run?.querySelector("br")) return;

      // The browser's editing pipeline keeps the keystroke on its undo stack;
      // placing it by hand is the fallback.
      if (
        insertTextNatively(editingElement, nodeId, event.data) ||
        insertTextAtCaret(editingElement, nodeId, event.data)
      ) {
        event.preventDefault();
      }
    }

    // Covers input that skips `beforeinput` interception, such as IME composition
    // or paste.
    function repairRunStyling(
      editingElement: HTMLElement,
      nodeId: string,
    ): void {
      const selection = window.getSelection();
      const anchor = selection?.anchorNode;
      if (
        !anchor ||
        !selection?.isCollapsed ||
        !editingElement.contains(anchor)
      )
        return;
      if (anchor.nodeType !== Node.TEXT_NODE) return;
      const anchorElement = anchor.parentElement;
      if (!anchorElement || anchorElement.closest(`[${PPTX_ATTRS.run}]`))
        return;

      const template = runTemplateFor(nodeId);
      if (!template) return;

      const span = cloneRunTemplate(template);
      const offset = selection.anchorOffset;
      // Moving the same text node keeps the caret offset valid.
      anchor.parentNode?.insertBefore(span, anchor);
      span.appendChild(anchor);
      removePlaceholderBreak(span, anchor.textContent ?? "");
      setCaret(anchor, Math.min(offset, (anchor.textContent ?? "").length));
      debugLog("repaired run styling at caret", {
        spanHtml: span.outerHTML.slice(0, 200),
      });
    }

    function placeCaretAtEnd(textElement: HTMLElement): void {
      try {
        if (snapCaretIntoRun(textElement)) return;
        const selection = window.getSelection();
        if (!selection) return;
        // The container's end would put typing on a new line below the paragraph.
        const paras = textElement.querySelectorAll<HTMLElement>(
          `[${PPTX_ATTRS.paragraph}]`,
        );
        const target = paras[paras.length - 1] ?? textElement;
        const range = document.createRange();
        range.selectNodeContents(target);
        range.collapse(false);
        selection.removeAllRanges();
        selection.addRange(range);
      } catch {
        // A failed caret placement leaves the caret where it was.
      }
    }

    function placeCaretAtPoint(clientX: number, clientY: number): void {
      try {
        const selection = window.getSelection();
        if (!selection) return;
        const position = document.caretPositionFromPoint(clientX, clientY);
        if (position) {
          const range = document.createRange();
          range.setStart(position.offsetNode, position.offset);
          range.collapse(true);
          selection.removeAllRanges();
          selection.addRange(range);
          fixupCaretAnchor(selection);
        }
      } catch {
        // A failed caret placement leaves the caret where it was.
      }
    }

    function fixupCaretAnchor(selection: Selection): void {
      const anchor = selection.anchorNode;
      if (!(anchor instanceof HTMLElement)) return;
      const paragraphDiv = anchor.closest<HTMLElement>(
        `[${PPTX_ATTRS.paragraph}]`,
      );
      snapCaretIntoRun(paragraphDiv ?? anchor);
    }

    function commitTextEdits(
      current: Extract<InternalState, { mode: "text" }>,
    ): void {
      const { nodeId, cell, editingElement } = current;

      endTextEditing(editingElement);

      // Without a change there's no re-render to restore the placeholder prompt.
      const shapeElement = getShapeElement(nodeId);
      const placeholderPrompt = shapeElement
        ? placeholderPromptOf(shapeElement)
        : null;
      if (placeholderPrompt) placeholderPrompt.style.display = "";
      if (replacedTextRef.current === editingElement) {
        heldKeysRef.current = "";
        return;
      }

      const node = findNode(nodeId);
      if (!node) return;
      const readBack = readBackTextBody(editingElement);
      debugLog("commitTextEdits", {
        nodeId,
        editingElementConnected: editingElement.isConnected,
        editingElementHtml: editingElement.innerHTML.slice(0, 200),
        readBack: JSON.stringify(readBack).slice(0, 300),
        changed: textBodyChanged(node, readBack, cell),
      });
      if (!textBodyChanged(node, readBack, cell)) return;

      commitEdit(
        () =>
          store.edit({
            type: "setTextBody",
            slideId: slideId!,
            nodeId,
            cell,
            paragraphs: readBack,
          }),
        undefined,
        () => {
          // The re-render steals focus from the overlay, which handles undo and redo.
          rootRef.current?.focus({ preventScroll: true });
          onTextChange?.(nodeId);
        },
        (error) => {
          rootRef.current?.focus({ preventScroll: true });
          onTextChange?.(nodeId, error);
        },
      );
    }

    // PowerPoint and Google Slides drop an empty text box once editing moves away.
    function removeIfEmptyTextBox(
      current: Extract<InternalState, { mode: "text" }>,
    ): boolean {
      const { nodeId, editingElement } = current;
      const node = findNode(nodeId);
      if (
        !slideId ||
        node?.nodeType !== "shape" ||
        !(node as ShapeNodeData).isTextBox
      )
        return false;
      const readBack = readBackTextBody(editingElement);
      if (
        readBack.some((paragraph) =>
          paragraph.runs.some((run) => run.text.length > 0),
        )
      ) {
        return false;
      }
      endTextEditing(editingElement);
      commitEdit(
        () => store.edit({ type: "deleteNode", slideId, nodeId }),
        undefined,
        () => onNodeDelete?.(nodeId),
        (error) => onNodeDelete?.(nodeId, error),
      );
      return true;
    }

    function doExitTextMode(
      current: Extract<InternalState, { mode: "text" }>,
      nextNodeId?: string | null,
    ): void {
      if (nextNodeId === undefined || !removeIfEmptyTextBox(current))
        commitTextEdits(current);

      if (nextNodeId === null) {
        setState({ mode: "idle" });
      } else {
        setState({ mode: "selected", nodeIds: [nextNodeId ?? current.nodeId] });
      }
      rootRef.current?.focus({ preventScroll: true });
    }

    function moveToCell(
      current: Extract<InternalState, { mode: "text" }>,
      cell: TableCellAddress,
      clientX?: number,
      clientY?: number,
      caret: "start" | "end" | "all" = "end",
    ): void {
      const node = findNode(current.nodeId);
      if (
        !node ||
        !getTableCells(node).some((editable) => getIsSameCell(editable, cell))
      )
        return;
      const changed = textBodyChanged(
        node,
        readBackTextBody(current.editingElement),
        current.cell,
      );
      const isReplaced = replacedTextRef.current === current.editingElement;
      commitTextEdits(current);
      enterTextMode(
        current.nodeId,
        clientX,
        clientY,
        undefined,
        undefined,
        cell,
      );
      const textHost = getTextHost(current.nodeId, cell);
      const container = textHost ? textContainerOf(textHost) : null;
      if (container && clientX === undefined && caret !== "end") {
        const range = document.createRange();
        range.selectNodeContents(container);
        if (caret === "start") range.collapse(true);
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(range);
      }
      const domRange = container ? getEditingDomRange(container) : null;
      const range =
        container && domRange ? getTextRange(container, domRange) : null;
      pendingRestoreRef.current =
        (changed || isReplaced) && range
          ? { nodeId: current.nodeId, cell, range, focus: true }
          : null;
    }

    function stepCellByArrow(
      current: Extract<InternalState, { mode: "text" }>,
      key: string,
    ): boolean {
      const table = findNode(current.nodeId);
      const container = getEditingContainer(current);
      if (
        !current.cell ||
        current.rangeEnd ||
        table?.nodeType !== "table" ||
        !container
      )
        return false;
      const domRange = getEditingDomRange(container);
      if (!domRange?.collapsed) return false;
      const caretPosition = getTextRange(container, domRange)?.start;
      if (!caretPosition) return false;
      const { paragraphIndex, offset } = caretPosition;
      const paragraphs = getParagraphElements(container);
      const lastIndex = paragraphs.length - 1;
      const isFirst = paragraphIndex === 0;
      const isLast = paragraphIndex === lastIndex;

      const caretRect = domRange.getClientRects?.()[0];
      const lineRect = (atEnd: boolean) => {
        const edge = document.createRange();
        edge.selectNodeContents(container);
        edge.collapse(!atEnd);
        return edge.getClientRects?.()[0];
      };
      const isOnLine = (atEnd: boolean) => {
        const edge = lineRect(atEnd);
        if (!caretRect || !edge) return atEnd ? isLast : isFirst;
        return Math.abs(caretRect.top - edge.top) < caretRect.height / 2;
      };

      const origin = getTableCellOrigin(table as TableNodeData, current.cell);
      const { rowSpan, gridSpan } = (table as TableNodeData).rows[origin.row]
        .cells[origin.column];
      let target: TableCellAddress;
      let caret: "start" | "end";
      if (key === "ArrowLeft" && isFirst && offset === 0) {
        target = { row: origin.row, column: origin.column - 1 };
        caret = "end";
      } else if (
        key === "ArrowRight" &&
        isLast &&
        offset === getParagraphText(paragraphs[lastIndex]).length
      ) {
        target = { row: origin.row, column: origin.column + gridSpan };
        caret = "start";
      } else if (key === "ArrowUp" && isOnLine(false)) {
        target = { row: origin.row - 1, column: origin.column };
        caret = "end";
      } else if (key === "ArrowDown" && isOnLine(true)) {
        target = { row: origin.row + rowSpan, column: origin.column };
        caret = "start";
      } else {
        return false;
      }
      const tableData = table as TableNodeData;
      if (!tableData.rows[target.row]?.cells[target.column]) return false;
      moveToCell(
        current,
        getTableCellOrigin(tableData, target),
        undefined,
        undefined,
        caret,
      );
      return true;
    }

    function getRangeGrid(): string[][] | null {
      const current = stateRef.current;
      const table = current.mode === "text" ? findNode(current.nodeId) : null;
      const range = getCellRange();
      if (!range || table?.nodeType !== "table") return null;
      const rows: string[][] = [];
      for (let row = range.start.row; row <= range.end.row; row++) {
        const values: string[] = [];
        for (
          let column = range.start.column;
          column <= range.end.column;
          column++
        ) {
          const cell = (table as TableNodeData).rows[row].cells[column];
          const paragraphs =
            cell.hMerge || cell.vMerge ? [] : (cell.textBody?.paragraphs ?? []);
          values.push(
            paragraphs
              .map((p) => p.runs.map((run) => run.text ?? "").join(""))
              .join("\n"),
          );
        }
        rows.push(values);
      }
      return rows;
    }

    async function clearCellRange(
      current: Extract<InternalState, { mode: "text" }>,
    ): Promise<void> {
      const cells = getRangeCells(current);
      if (!cells || !slideId) return;
      const operations: EditOperation[] = cells.map((cell) => ({
        type: "setTextBody",
        slideId,
        nodeId: current.nodeId,
        cell,
        paragraphs: [{ sourceParagraphIndex: 0, runs: [{ text: "" }] }],
      }));
      pendingRestoreRef.current = null;
      settleTyping(current);
      await store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      );
    }

    async function pasteIntoCells(
      current: Extract<InternalState, { mode: "text" }>,
      rows: string[][],
    ): Promise<void> {
      const table = findNode(current.nodeId);
      if (!current.cell || !slideId || table?.nodeType !== "table") return;
      const tableData = table as TableNodeData;
      const start =
        getCellRange()?.start ?? getTableCellOrigin(tableData, current.cell);
      const operations: EditOperation[] = [];
      let end = start;
      rows.forEach((values, rowOffset) => {
        values.forEach((text, columnOffset) => {
          const cell = {
            row: start.row + rowOffset,
            column: start.column + columnOffset,
          };
          const target = tableData.rows[cell.row]?.cells[cell.column];
          if (!target || target.hMerge || target.vMerge) return;
          operations.push({
            type: "setTextBody",
            slideId,
            nodeId: current.nodeId,
            cell,
            paragraphs: text.split("\n").map((line) => ({
              sourceParagraphIndex: 0,
              runs: [{ text: line }],
            })),
          });
          end = {
            row: Math.max(end.row, cell.row),
            column: Math.max(end.column, cell.column),
          };
        });
      });
      if (operations.length === 0) return;
      const readBack = readBackTextBody(current.editingElement);
      const isOverwritten = operations.some(
        (operation) =>
          "cell" in operation && getIsSameCell(operation.cell, current.cell),
      );
      if (!isOverwritten && textBodyChanged(table, readBack, current.cell)) {
        operations.unshift({
          type: "setTextBody",
          slideId,
          nodeId: current.nodeId,
          cell: current.cell,
          paragraphs: readBack,
        });
      }
      pendingRestoreRef.current = null;
      settleTyping(current);
      setState(
        withCellRange(
          getIsSameCell(end, start) ? undefined : end,
          getIsSameCell(start, current.cell) ? undefined : start,
        ),
      );
      await store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      );
    }

    function selectWholeTable(
      current: Extract<InternalState, { mode: "text" }>,
    ): boolean {
      const table = findNode(current.nodeId);
      if (!current.cell || !current.rangeEnd || table?.nodeType !== "table")
        return false;
      const { rows, columns } = table as TableNodeData;
      window.getSelection()?.removeAllRanges();
      setState(
        withCellRange(
          { row: rows.length - 1, column: columns.length - 1 },
          { row: 0, column: 0 },
        ),
      );
      return true;
    }

    function typeOverCells(
      current: Extract<InternalState, { mode: "text" }>,
      text: string,
    ): void {
      const range = getCellRange();
      if (!range) return;
      if (!getIsSameCell(range.start, current.cell)) {
        moveToCell(current, range.start);
      } else {
        const container = getEditingContainer(current);
        if (container) placeCaretAtEnd(container);
      }
      setState(withCellRange(undefined));
      document.execCommand("insertText", false, text);
    }

    // An edit made from text mode already accounts for what was typed, so the
    // re-render it causes must not save that text again as lost typing.
    function settleTyping(
      current: Extract<InternalState, { mode: "text" }>,
    ): void {
      entryTextRef.current = {
        element: current.editingElement,
        text: getPlainText(readBackTextBody(current.editingElement)),
      };
    }

    // Keys typed between a commit and its re-render land in the detached text.
    function saveDetachedTyping(
      current: Extract<InternalState, { mode: "text" }>,
    ): boolean {
      const node = findNode(current.nodeId);
      const entry = entryTextRef.current;
      if (
        !node ||
        !slideId ||
        entry?.element !== current.editingElement ||
        replacedTextRef.current === current.editingElement
      )
        return false;
      const readBack = readBackTextBody(current.editingElement);
      if (getPlainText(readBack) === entry.text) return false;
      if (!textBodyChanged(node, readBack, current.cell)) return false;
      const last = readBack.length - 1;
      const end = {
        paragraphIndex: last,
        offset: readBack[last].runs.reduce(
          (length, run) => length + run.text.length,
          0,
        ),
      };
      pendingRestoreRef.current = {
        nodeId: current.nodeId,
        cell: current.cell,
        range: { start: end, end },
        focus: true,
      };
      commitEdit(() =>
        store.edit({
          type: "setTextBody",
          slideId,
          nodeId: current.nodeId,
          cell: current.cell,
          paragraphs: readBack,
        }),
      );
      return true;
    }

    function stepCell(
      current: Extract<InternalState, { mode: "text" }>,
      step: 1 | -1,
    ): boolean {
      const node = findNode(current.nodeId);
      if (!node || !current.cell) return false;
      const cells = getTableCells(node);
      const next =
        cells[
          cells.findIndex((cell) => getIsSameCell(cell, current.cell)) + step
        ];
      if (next) moveToCell(current, next, undefined, undefined, "all");
      else if (step === 1) {
        changeTable({ type: "insertRow", side: "below" }, true).catch((error) =>
          console.warn("[pptx] edit failed:", error),
        );
      }
      return true;
    }

    function getCellRange(): TableCellRange | null {
      const current = stateRef.current;
      if (current.mode !== "text" || !current.cell || !current.rangeEnd)
        return null;
      const table = findNode(current.nodeId);
      if (table?.nodeType !== "table") return null;
      return getTableCellRange(
        table as TableNodeData,
        current.rangeStart ?? current.cell,
        current.rangeEnd,
      );
    }

    function getRangeCells(
      current: Extract<InternalState, { mode: "text" }>,
    ): TableCellAddress[] | null {
      const table = findNode(current.nodeId);
      if (!current.cell || !current.rangeEnd || table?.nodeType !== "table")
        return null;
      const { start, end } = getTableCellRange(
        table as TableNodeData,
        current.rangeStart ?? current.cell,
        current.rangeEnd,
      );
      return getTableCells(table).filter(
        (cell) =>
          cell.row >= start.row &&
          cell.row <= end.row &&
          cell.column >= start.column &&
          cell.column <= end.column,
      );
    }

    function getCellAtPoint(
      nodeId: string,
      clientX: number,
      clientY: number,
    ): TableCellAddress | undefined {
      const shapeElement = getShapeElement(nodeId);
      if (!shapeElement) return undefined;
      for (const element of document.elementsFromPoint(clientX, clientY)) {
        if (shapeElement.contains(element)) return getCellAddress(element);
      }
      return undefined;
    }

    async function changeTable(
      change: TableChange,
      enterNewRow = false,
    ): Promise<void> {
      const current = stateRef.current;
      if (current.mode !== "text" || !current.cell || !slide || !slideId)
        return;
      const { nodeId, cell } = current;
      const table = findNode(nodeId) as TableNodeData | undefined;
      const origin = table?.rows[cell.row]?.cells[cell.column];
      if (!table || !origin) return;

      const container = getEditingContainer(current);
      const readBack = container ? readBackTextBody(container) : null;
      const domRange = container ? getEditingDomRange(container) : null;
      const caret =
        container && domRange ? getTextRange(container, domRange) : null;
      const operations: EditOperation[] = [];
      if (readBack && textBodyChanged(table, readBack, cell)) {
        operations.push({
          type: "setTextBody",
          slideId,
          nodeId,
          cell,
          paragraphs: readBack,
        });
      }

      if (change.type === "mergeCells" || change.type === "splitCell") {
        const merged = getTableCellOrigin(table, cell);
        const mergedCell = table.rows[merged.row].cells[merged.column];
        let next = merged;
        if (change.type === "mergeCells") {
          if (!current.rangeEnd) return;
          operations.push({
            type: "mergeTableCells",
            slideId,
            nodeId,
            from: current.rangeStart ?? cell,
            to: current.rangeEnd,
          });
          next = getTableCellRange(
            table,
            current.rangeStart ?? cell,
            current.rangeEnd,
          ).start;
        } else {
          if (mergedCell.gridSpan === 1 && mergedCell.rowSpan === 1) return;
          operations.push({ type: "splitTableCell", slideId, nodeId, cell });
        }
        settleTyping(current);
        current.editingElement.contentEditable = "false";
        setState({ mode: "selected", nodeIds: [nodeId] });
        await store.edit(
          operations.length === 1
            ? operations[0]
            : { type: "batch", operations },
        );
        resumeTextEditing(nodeId, next);
        return;
      }

      const isRow = change.type === "insertRow" || change.type === "deleteRow";
      const isInsert =
        change.type === "insertRow" || change.type === "insertColumn";
      const position = isRow ? cell.row : cell.column;
      if (
        !isInsert &&
        (isRow ? table.rows.length : table.columns.length) === 1
      ) {
        current.editingElement.contentEditable = "false";
        setState({ mode: "idle" });
        await store.edit({ type: "deleteNode", slideId, nodeId });
        onNodeDelete?.(nodeId);
        return;
      }
      const after =
        "side" in change &&
        (change.side === "below" || change.side === "right");
      const index = after
        ? position + (isRow ? origin.rowSpan : origin.gridSpan)
        : position;

      operations.push({
        type: isInsert
          ? isRow
            ? "insertTableRow"
            : "insertTableColumn"
          : isRow
            ? "deleteTableRow"
            : "deleteTableColumn",
        slideId,
        nodeId,
        index,
      });

      settleTyping(current);
      current.editingElement.contentEditable = "false";
      setState({ mode: "selected", nodeIds: [nodeId] });
      await store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      );

      let next: TableCellAddress;
      if (enterNewRow) {
        next = { row: index, column: 0 };
      } else if (isInsert) {
        const shift = index <= position ? 1 : 0;
        next = isRow
          ? { row: cell.row + shift, column: cell.column }
          : { row: cell.row, column: cell.column + shift };
      } else {
        const updated = findNode(nodeId);
        const cells = updated ? getTableCells(updated) : [];
        const row = isRow
          ? Math.min(cell.row, (updated as TableNodeData).rows.length - 1)
          : cell.row;
        const column = isRow
          ? cell.column
          : Math.min(
              cell.column,
              (updated as TableNodeData).columns.length - 1,
            );
        next =
          cells.filter((c) => c.row <= row && c.column <= column).at(-1) ??
          cells[0];
      }
      const restore =
        isInsert && !enterNewRow && caret
          ? { nodeId, cell: next, range: caret, focus: true }
          : null;
      resumeTextEditing(nodeId, next, restore);
    }

    function restoreTextRange(
      textElement: HTMLElement,
      restore: TextRestore,
    ): void {
      const start = getDomPoint(textElement, restore.range.start);
      const end = getDomPoint(textElement, restore.range.end);
      if (!start || !end) return;
      const range = document.createRange();
      range.setStart(...start);
      range.setEnd(...end);
      savedRangeRef.current = range;
      if (!restore.focus) return;
      const selection = window.getSelection();
      selection?.removeAllRanges();
      selection?.addRange(range.cloneRange());
    }

    function getEditingContainer(
      current: Extract<InternalState, { mode: "text" }>,
    ): HTMLElement | null {
      if (current.editingElement.isConnected) return current.editingElement;
      const textHost = getTextHost(current.nodeId, current.cell);
      return textHost ? textContainerOf(textHost) : null;
    }

    function getEditingDomRange(container: HTMLElement): Range | null {
      const selection = window.getSelection();
      const live =
        selection && selection.rangeCount > 0 ? selection.getRangeAt(0) : null;
      for (const range of [live, savedRangeRef.current]) {
        if (
          range &&
          container.contains(range.startContainer) &&
          container.contains(range.endContainer)
        ) {
          return range;
        }
      }
      return null;
    }

    function readParagraphStyles(
      paragraphs: HTMLElement[],
    ): ResolvedParagraphStyle[] {
      if (!presentation || !slideId) return [];
      const byText = new Map<Element, ResolvedParagraphStyle[]>();
      return paragraphs.flatMap((paragraph) => {
        const host = paragraph.closest(
          `[${PPTX_ATTRS.cell}], [${PPTX_ATTRS.childId}], [${PPTX_ATTRS.nodeId}]`,
        );
        const nodeId = host && getNodePath(host).at(-1);
        if (!host || !nodeId) return [];
        let styles = byText.get(host);
        if (!styles) {
          const cell = getCellAddress(host);
          const node = findNode(nodeId);
          styles =
            node && getTextBody(node, cell)
              ? getParagraphStyles(presentation, slideId, nodeId, cell)
              : [];
          byText.set(host, styles);
        }
        const index = Number(paragraph.dataset[PPTX_DATASET.paragraph] ?? 0);
        return styles[index] ?? [];
      });
    }

    function readActiveTextStyle(
      runs: HTMLElement[],
      paragraphs: HTMLElement[],
    ): ActiveTextStyle | null {
      return getActiveTextStyle(
        runs,
        paragraphs,
        readParagraphStyles(paragraphs),
      );
    }

    function readTextStyle(): ActiveTextStyle | null {
      const current = stateRef.current;
      if (current.mode === "text") {
        const rangeCells = getRangeCells(current);
        if (rangeCells) {
          const containers = rangeCells
            .map((cell) => getTextHost(current.nodeId, cell))
            .map((host) => (host ? textContainerOf(host) : null))
            .filter(
              (container): container is HTMLElement => container !== null,
            );
          return readActiveTextStyle(
            containers.flatMap((container) =>
              Array.from(
                container.querySelectorAll<HTMLElement>(`[${PPTX_ATTRS.run}]`),
              ),
            ),
            containers.flatMap(getParagraphElements),
          );
        }
        const container = getEditingContainer(current);
        if (!container) return null;
        const range = getEditingDomRange(container);
        if (range) {
          const { runs, paragraphs } = getRangeRuns(container, range);
          return readActiveTextStyle(runs, paragraphs);
        }
        return readActiveTextStyle(
          Array.from(
            container.querySelectorAll<HTMLElement>(`[${PPTX_ATTRS.run}]`),
          ),
          getParagraphElements(container),
        );
      }

      const runs: HTMLElement[] = [];
      const paragraphs: HTMLElement[] = [];
      for (const nodeId of selectedIdsRef.current) {
        const shapeElement = getShapeElement(nodeId);
        if (!shapeElement || !nodeHasText(nodeId)) continue;
        const cellElements = shapeElement.querySelectorAll<HTMLElement>(
          `[${PPTX_ATTRS.cell}]`,
        );
        const containers = (
          cellElements.length > 0 ? Array.from(cellElements) : [shapeElement]
        )
          .map(textContainerOf)
          .filter((container): container is HTMLElement => container !== null);
        for (const container of containers) {
          const containerParagraphs = getParagraphElements(container);
          const containerRuns = container.querySelectorAll<HTMLElement>(
            `[${PPTX_ATTRS.run}]`,
          );
          paragraphs.push(...containerParagraphs);
          runs.push(
            ...(containerRuns.length > 0 ? containerRuns : containerParagraphs),
          );
        }
      }
      return readActiveTextStyle(runs, paragraphs);
    }

    function readTextBoxStyle(): ActiveTextBoxStyle | null {
      if (!presentation || !slideId) return null;
      const styles = selectedNodesRef.current
        .filter((node) => getTextBody(node) && nodeHasText(node.id))
        .map((node) => getTextBoxStyle(presentation, slideId, node.id));
      if (styles.length === 0) return null;
      const [{ verticalAlign, autofit }] = styles;
      return {
        verticalAlign: styles.every(
          (style) => style.verticalAlign === verticalAlign,
        )
          ? verticalAlign
          : null,
        autofit: styles.every((style) => style.autofit === autofit)
          ? autofit
          : null,
      };
    }

    const selectionChannel = getSelectionChannel(store);

    function publishSelection(): void {
      selectionChannel.publish({
        slideId,
        mode: getReportedMode(stateRef.current),
        // Ids of nodes still on the slide: an undo can remove a selected copy.
        nodeIds: selectedNodesRef.current.map((node) => node.id),
        cell:
          stateRef.current.mode === "text"
            ? (stateRef.current.cell ?? null)
            : null,
        cellRange: getCellRange(),
        textStyle: readTextStyle(),
        textBoxStyle: readTextBoxStyle(),
        drawTool,
        isMultiSelect,
      });
    }

    function setMultiSelect(enabled: boolean): void {
      if (enabled === isMultiSelect) return;
      if (enabled) {
        setDrawTool(null);
        if (stateRef.current.mode === "text") selectNodes(selectedIds);
      } else {
        cancelDrag();
        // A shape left selected would move under the next swipe.
        selectNodes([]);
      }
      setIsMultiSelect(enabled);
      rootRef.current?.focus({ preventScroll: true });
    }

    function startDrawing(tool: DrawTool | null): void {
      const current = stateRef.current;
      if (current.mode === "text") commitTextEdits(current);
      setIsMultiSelect(false);
      setState({ mode: "idle" });
      setDrawTool(tool);
      rootRef.current?.focus({ preventScroll: true });
    }

    async function insertDrawn(
      tool: DrawTool,
      rect: Rect | null,
      at: NodePosition,
    ): Promise<void> {
      if (!slideId) return;
      const placement = rect
        ? { position: { x: rect.x, y: rect.y }, size: { w: rect.w, h: rect.h } }
        : { position: at };
      const { createdNodeIds } = await store.edit(
        tool.type === "textBox"
          ? { type: "addTextBox", slideId, ...placement }
          : {
              type: "addShape",
              slideId,
              geometry: tool.geometry,
              ...placement,
            },
      );
      const nodeId = createdNodeIds?.[0];
      if (!nodeId) return;
      if (tool.type === "textBox") editTextRef.current(nodeId);
      else selectNodesRef.current([nodeId], true);
    }

    function editText(nodeId: string, cell?: TableCellAddress): void {
      const current = stateRef.current;
      if (current.mode === "text") commitTextEdits(current);
      setState({ mode: "selected", nodeIds: [nodeId] });
      resumeTextEditing(nodeId, cell);
    }

    function selectNodes(nodeIds: string[], focus = false): void {
      const ids = dropNested(nodeIds.filter((id) => findNode(id)));
      const current = stateRef.current;
      if (current.mode === "text") commitTextEdits(current);
      setState(
        ids.length > 0 ? { mode: "selected", nodeIds: ids } : { mode: "idle" },
      );
      if (focus) rootRef.current?.focus({ preventScroll: true });
    }

    function getSelectionRect(): DOMRect | null {
      const rects = selectedNodesRef.current
        .map((node) => getShapeElement(node.id)?.getBoundingClientRect())
        .filter((rect): rect is DOMRect => rect !== undefined);
      if (rects.length === 0) return null;
      const left = Math.min(...rects.map((rect) => rect.left));
      const top = Math.min(...rects.map((rect) => rect.top));
      const right = Math.max(...rects.map((rect) => rect.right));
      const bottom = Math.max(...rects.map((rect) => rect.bottom));
      return new DOMRect(left, top, right - left, bottom - top);
    }

    // Formatting re-renders the text, leaving the browser's undo nothing to undo,
    // so Ctrl/Cmd+Z goes to the deck, as in Google Slides.
    function prepareTextHistory(target: EventTarget | null): boolean {
      const current = stateRef.current;
      if (current.mode !== "text" || !slide || !(target instanceof Node))
        return false;
      const container = getEditingContainer(current);
      const node = findNode(current.nodeId);
      if (!container || !node || !container.contains(target)) return false;
      if (textBodyChanged(node, readBackTextBody(container), current.cell))
        return false;
      const domRange = getEditingDomRange(container);
      const caretRange = domRange ? getTextRange(container, domRange) : null;
      pendingRestoreRef.current = caretRange
        ? {
            nodeId: current.nodeId,
            cell: current.cell,
            range: caretRange,
            focus: true,
          }
        : null;
      return true;
    }

    async function applyCellStyle(style: TableCellStyle): Promise<void> {
      if (!slide || !slideId) return;
      const current = stateRef.current;
      if (current.mode !== "text") {
        const operations: EditOperation[] = selectedNodesRef.current
          .filter((node) => node.nodeType === "table")
          .map((node) => ({
            type: "setTableCellStyle",
            slideId,
            nodeId: node.id,
            style,
          }));
        if (operations.length === 0) return;
        await store.edit(
          operations.length === 1
            ? operations[0]
            : { type: "batch", operations },
        );
        return;
      }

      const { nodeId, cell } = current;
      const container = getEditingContainer(current);
      const node = findNode(nodeId);
      if (!cell || !container || node?.nodeType !== "table") return;
      const readBack = readBackTextBody(container);
      const operations: EditOperation[] = [];
      if (textBodyChanged(node, readBack, cell)) {
        operations.push({
          type: "setTextBody",
          slideId,
          nodeId,
          cell,
          paragraphs: readBack,
        });
      }
      operations.push({
        type: "setTableCellStyle",
        slideId,
        nodeId,
        style,
        from: current.rangeStart ?? cell,
        to: current.rangeEnd ?? cell,
      });
      const domRange = getEditingDomRange(container);
      const caretRange = domRange ? getTextRange(container, domRange) : null;
      pendingRestoreRef.current = caretRange
        ? {
            nodeId,
            cell,
            range: caretRange,
            focus:
              !getIsNativeUndoTarget(document.activeElement) ||
              container.contains(document.activeElement),
          }
        : null;
      settleTyping(current);
      try {
        await store.edit(
          operations.length === 1
            ? operations[0]
            : { type: "batch", operations },
        );
      } catch (error) {
        pendingRestoreRef.current = null;
        throw error;
      }
    }

    // Uncommitted typing commits in the same batch, so formatting undoes in one step.
    async function applyFormat(
      kind: "text" | "paragraph",
      style: TextStyle | ParagraphStyle,
    ): Promise<void> {
      if (!slideId) return;
      const link = kind === "text" ? (style as TextStyle).link : undefined;
      const toOperations = (
        nodeId: string,
        cell?: TableCellAddress,
        range?: TextRange,
      ): EditOperation[] => [
        kind === "text"
          ? {
              type: "setTextStyle",
              slideId,
              nodeId,
              cell,
              style: style as TextStyle,
              range,
            }
          : {
              type: "setParagraphStyle",
              slideId,
              nodeId,
              cell,
              style: style as ParagraphStyle,
              range,
            },
      ];
      await formatText(kind, toOperations, link);
    }

    async function applyTextBoxStyle(style: TextBoxStyle): Promise<void> {
      if (!slideId) return;
      await formatText("paragraph", (nodeId, cell) =>
        cell ? [] : [{ type: "setTextBoxStyle", slideId, nodeId, style }],
      );
    }

    function toggleList(list: ParagraphList): void {
      const isOn = readTextStyle()?.list === list;
      runShortcut(() =>
        applyFormat("paragraph", { list: isOn ? "none" : list }),
      );
    }

    async function changeIndent(step: 1 | -1): Promise<void> {
      if (!slide || !slideId) return;
      await formatText("paragraph", (nodeId, cell, range, readBack) => {
        const node = findNode(nodeId);
        const source = (node && getTextBody(node, cell)?.paragraphs) ?? [];
        const levels = readBack
          ? readBack.map(
              ({ sourceParagraphIndex }) =>
                source[sourceParagraphIndex]?.level ?? 0,
            )
          : source.map((paragraph) => paragraph.level);
        const first = range?.start.paragraphIndex ?? 0;
        const last = range?.end.paragraphIndex ?? levels.length - 1;
        return levels.flatMap((level, paragraphIndex): EditOperation[] => {
          const next = level + step;
          if (paragraphIndex < first || paragraphIndex > last) return [];
          if (next < 0 || next > MAX_PARAGRAPH_LEVEL) return [];
          const position = { paragraphIndex, offset: 0 };
          return [
            {
              type: "setParagraphStyle",
              slideId,
              nodeId,
              cell,
              style: { level: next },
              range: { start: position, end: position },
            },
          ];
        });
      });
    }

    async function formatText(
      kind: "text" | "paragraph",
      toOperations: (
        nodeId: string,
        cell?: TableCellAddress,
        range?: TextRange,
        readBack?: SetTextBodyParagraph[],
      ) => EditOperation[],
      link?: string | null,
    ): Promise<void> {
      if (!slide || !slideId) return;
      const current = stateRef.current;
      if (current.mode !== "text") {
        const operations = selectedNodesRef.current
          .filter((node) => nodeHasText(node.id))
          .flatMap((node) =>
            node.nodeType === "table"
              ? getTableCells(node).flatMap((cell) =>
                  toOperations(node.id, cell),
                )
              : toOperations(node.id),
          );
        if (operations.length === 0) return;
        await store.edit(
          operations.length === 1
            ? operations[0]
            : { type: "batch", operations },
        );
        return;
      }

      const { nodeId, cell } = current;
      const container = getEditingContainer(current);
      const node = findNode(nodeId);
      if (!container || !node || replacedTextRef.current === container) return;

      let readBack = readBackTextBody(container);
      let changed = textBodyChanged(node, readBack, cell);
      const domRange = getEditingDomRange(container);
      const pending = pendingRestoreRef.current;
      // Text that has just been replaced has no caret yet, only the one it will get.
      let caretRange = domRange
        ? getTextRange(container, domRange)
        : pending?.nodeId === nodeId && getIsSameCell(pending.cell, cell)
          ? pending.range
          : null;
      const rangeCells = getRangeCells(current);

      let range = rangeCells ? undefined : (caretRange ?? undefined);
      if (
        range &&
        kind === "text" &&
        range.start.paragraphIndex === range.end.paragraphIndex &&
        range.start.offset === range.end.offset
      ) {
        // A caret formats the word it touches, like PowerPoint. In an empty
        // paragraph it formats the paragraph mark, so typed text picks it up.
        const { paragraphIndex, offset } = range.start;
        const paragraph = getParagraphElements(container)[paragraphIndex];
        const text = paragraph ? getParagraphText(paragraph) : "";
        const word =
          (link !== undefined && paragraph
            ? expandToLink(paragraph, offset)
            : null) ?? expandToWord(text, offset);
        if (word) {
          range = {
            start: { paragraphIndex, offset: word[0] },
            end: { paragraphIndex, offset: word[1] },
          };
        } else if (link) {
          const { start } = range;
          const inserted = replaceTextRange(readBack, range, [
            link.replace(/^mailto:/, ""),
          ]);
          readBack = inserted.paragraphs;
          changed = true;
          range = { start, end: inserted.caret };
          caretRange = { start: inserted.caret, end: inserted.caret };
        } else if (text.length > 0) {
          return;
        }
      }

      const operations = rangeCells
        ? rangeCells.flatMap((target) => toOperations(nodeId, target))
        : toOperations(nodeId, cell, range, readBack);
      if (operations.length === 0) return;
      if (changed) {
        operations.unshift({
          type: "setTextBody",
          slideId,
          nodeId,
          cell,
          paragraphs: readBack,
        });
      }

      pendingRestoreRef.current = caretRange
        ? {
            nodeId,
            cell,
            range: caretRange,
            focus:
              !getIsNativeUndoTarget(document.activeElement) ||
              container.contains(document.activeElement),
          }
        : null;
      settleTyping(current);
      try {
        await store.edit(
          operations.length === 1
            ? operations[0]
            : { type: "batch", operations },
        );
      } catch (error) {
        pendingRestoreRef.current = null;
        throw error;
      }
    }

    const tableBorderDragRef = React.useRef<TableBorderDrag | null>(null);
    const tableNode =
      isSoloSelection &&
      selectedNode?.nodeType === "table" &&
      selectedNode.rotation === 0 &&
      !selectedNode.flipH &&
      !selectedNode.flipV &&
      (state.mode === "selected" || state.mode === "text")
        ? (selectedNode as TableNodeData)
        : null;
    const resizableTables =
      !drawTool &&
      !isMultiSelect &&
      (state.mode === "idle" ||
        state.mode === "selected" ||
        state.mode === "text")
        ? ((slide?.nodes.filter(
            (node) =>
              node.nodeType === "table" &&
              node.rotation === 0 &&
              !node.flipH &&
              !node.flipV &&
              (state.mode !== "text" || node.id === state.nodeId),
          ) as TableNodeData[] | undefined) ?? [])
        : [];

    function getIsActiveTable(
      tableId: string,
      current: InternalState,
    ): boolean {
      if (current.mode === "text") return current.nodeId === tableId;
      return (
        current.mode === "selected" && getIsSameIds(current.nodeIds, [tableId])
      );
    }

    // Rows grow to fit their text, so their rendered heights can exceed the model's.
    function getRowHeights(table: TableNodeData): number[] {
      const rows = getShapeElement(table.id)?.querySelector("table")?.rows;
      if (!rows || rows.length !== table.rows.length)
        return table.rows.map((row) => row.height);
      return Array.from(
        rows,
        (row) => row.getBoundingClientRect().height / zoom,
      );
    }

    function onTableBorderPointerDown(
      event: React.PointerEvent<HTMLDivElement>,
      table: TableNodeData,
      axis: TableBorderDrag["axis"],
      index: number,
    ): void {
      if (event.button !== 0) return;
      // Touch resizes only the table already selected, so a swipe from a border pans.
      if (
        event.pointerType === "touch" &&
        !getIsActiveTable(table.id, stateRef.current)
      )
        return;
      // A shape stacked over the table's border takes the press instead.
      if (hitTest(event.clientX, event.clientY) !== table.id) return;
      event.preventDefault();
      event.stopPropagation();
      event.currentTarget.setPointerCapture(event.pointerId);
      const current = stateRef.current;
      if (!getIsActiveTable(table.id, current)) {
        if (current.mode === "text") commitTextEdits(current);
        setState({ mode: "selected", nodeIds: [table.id] });
      }
      tableBorderDragRef.current = {
        nodeId: table.id,
        axis,
        index,
        start: axis === "column" ? event.clientX : event.clientY,
        position: { ...table.position },
        columns: [...table.columns],
        rows: getRowHeights(table),
        next: null,
      };
    }

    function onTableBorderPointerMove(
      event: React.PointerEvent<HTMLDivElement>,
    ): void {
      const drag = tableBorderDragRef.current;
      if (!drag) return;
      const distance =
        (drag.axis === "column" ? event.clientX : event.clientY) - drag.start;
      if (
        event.pointerType === "touch" &&
        !drag.next &&
        Math.abs(distance) <= TOUCH_SLOP
      )
        return;
      const delta = distance / zoom;
      const columns = [...drag.columns];
      const rows = [...drag.rows];
      const position = { ...drag.position };
      const tracks = drag.axis === "column" ? columns : rows;
      const { index } = drag;
      if (index === 0) {
        const size = Math.max(tracks[0] - delta, MIN_TABLE_TRACK);
        position[drag.axis === "column" ? "x" : "y"] += tracks[0] - size;
        tracks[0] = size;
      } else if (index === tracks.length) {
        tracks[index - 1] = Math.max(
          tracks[index - 1] + delta,
          MIN_TABLE_TRACK,
        );
      } else {
        const pair = tracks[index - 1] + tracks[index];
        const before = Math.min(
          Math.max(tracks[index - 1] + delta, MIN_TABLE_TRACK),
          pair - MIN_TABLE_TRACK,
        );
        tracks[index - 1] = before;
        tracks[index] = pair - before;
      }
      drag.next = { columns, rows, position };
      previewTableGrid(getShapeElement(drag.nodeId), columns, rows, position);
    }

    function onTableBorderPointerUp(): void {
      const drag = tableBorderDragRef.current;
      tableBorderDragRef.current = null;
      if (!drag?.next || !slide || !slideId) return;
      const operations: EditOperation[] = [];
      const current = stateRef.current;
      if (current.mode === "text") {
        const container = getEditingContainer(current);
        const node = findNode(current.nodeId);
        if (container && node) {
          const readBack = readBackTextBody(container);
          if (textBodyChanged(node, readBack, current.cell)) {
            operations.push({
              type: "setTextBody",
              slideId,
              nodeId: current.nodeId,
              cell: current.cell,
              paragraphs: readBack,
            });
          }
          const domRange = getEditingDomRange(container);
          const range = domRange ? getTextRange(container, domRange) : null;
          pendingRestoreRef.current = range
            ? { nodeId: current.nodeId, cell: current.cell, range, focus: true }
            : null;
        }
      }
      operations.push({
        type: "setTableGrid",
        slideId,
        nodeId: drag.nodeId,
        ...(drag.axis === "column"
          ? { columnWidths: drag.next.columns }
          : { rowHeights: drag.next.rows }),
      });
      const { position } = drag.next;
      if (position.x !== drag.position.x || position.y !== drag.position.y) {
        operations.push({
          type: "setNodeTransform",
          slideId,
          nodeId: drag.nodeId,
          position,
        });
      }
      commitEdit(
        () =>
          store.edit(
            operations.length === 1
              ? operations[0]
              : { type: "batch", operations },
          ),
        () =>
          previewTableGrid(
            getShapeElement(drag.nodeId),
            drag.columns,
            drag.rows,
            drag.position,
          ),
        () => onNodeTransform?.(drag.nodeId),
        (error) => onNodeTransform?.(drag.nodeId, error),
      );
    }

    function onTableBorderPointerCancel(): void {
      const drag = tableBorderDragRef.current;
      tableBorderDragRef.current = null;
      if (drag) {
        previewTableGrid(
          getShapeElement(drag.nodeId),
          drag.columns,
          drag.rows,
          drag.position,
        );
      }
    }

    function renderCellRange(table: TableNodeData): React.ReactNode {
      const range =
        state.mode === "text" && state.cell && state.rangeEnd
          ? getTableCellRange(
              table,
              state.rangeStart ?? state.cell,
              state.rangeEnd,
            )
          : null;
      if (!range) return null;
      const sum = (sizes: number[], from: number, to: number) =>
        sizes.slice(from, to).reduce((total, size) => total + size, 0);
      const heights = getRowHeights(table);
      return (
        <div
          data-presentation-cell-range=""
          style={{
            position: "absolute",
            pointerEvents: "none",
            left:
              (table.position.x + sum(table.columns, 0, range.start.column)) *
              zoom,
            top: (table.position.y + sum(heights, 0, range.start.row)) * zoom,
            width:
              sum(table.columns, range.start.column, range.end.column + 1) *
              zoom,
            height: sum(heights, range.start.row, range.end.row + 1) * zoom,
            background:
              "color-mix(in srgb, var(--presentation-selection, #1a73e8) 18%, transparent)",
          }}
        />
      );
    }

    function getIsSameIds(a: string[], b: string[]): boolean {
      return a.length === b.length && a.every((id, index) => id === b[index]);
    }

    function renderTableBorders(table: TableNodeData): React.ReactNode {
      const borders: {
        axis: TableBorderDrag["axis"];
        index: number;
        offset: number;
      }[] = [];
      let x = 0;
      for (let index = 0; index <= table.columns.length; index++) {
        borders.push({ axis: "column", index, offset: x });
        x += table.columns[index] ?? 0;
      }
      const heights = getRowHeights(table);
      const height = heights.reduce((total, size) => total + size, 0);
      let y = 0;
      for (let index = 0; index <= heights.length; index++) {
        borders.push({ axis: "row", index, offset: y });
        y += heights[index] ?? 0;
      }
      return borders.map(({ axis, index, offset }) => {
        const count =
          axis === "column" ? table.columns.length : table.rows.length;
        const start =
          index === 0
            ? 0
            : index === count
              ? -TABLE_EDGE_SIZE
              : -TABLE_BORDER_SIZE / 2;
        const size =
          index === 0 || index === count ? TABLE_EDGE_SIZE : TABLE_BORDER_SIZE;
        return (
          <div
            key={`${axis}-${index}`}
            data-presentation-table-border={axis}
            onPointerDown={(event) =>
              onTableBorderPointerDown(event, table, axis, index)
            }
            onPointerMove={onTableBorderPointerMove}
            onPointerUp={onTableBorderPointerUp}
            onPointerCancel={onTableBorderPointerCancel}
            style={{
              position: "absolute",
              pointerEvents: "auto",
              touchAction: getIsActiveTable(table.id, state)
                ? "none"
                : "pan-x pan-y",
              cursor: axis === "column" ? "col-resize" : "row-resize",
              ...(axis === "column"
                ? {
                    left: (table.position.x + offset) * zoom + start,
                    top: table.position.y * zoom,
                    width: size,
                    height: height * zoom,
                  }
                : {
                    left: table.position.x * zoom,
                    top: (table.position.y + offset) * zoom + start,
                    width: table.size.w * zoom,
                    height: size,
                  }),
            }}
          />
        );
      });
    }

    const enterTextModeRef = useLatestRef(enterTextMode);
    const commitTextEditsRef = useLatestRef(commitTextEdits);
    const doExitTextModeRef = useLatestRef(doExitTextMode);
    const removeIfEmptyTextBoxRef = useLatestRef(removeIfEmptyTextBox);
    const moveToCellRef = useLatestRef(moveToCell);
    const getCellAtPointRef = useLatestRef(getCellAtPoint);
    const getCellRangeRef = useLatestRef(getCellRange);
    const selectWholeTableRef = useLatestRef(selectWholeTable);
    const typeOverCellsRef = useLatestRef(typeOverCells);
    const typeHeldKeysRef = useLatestRef(typeHeldKeys);
    const getPressTargetRef = useLatestRef(getPressTarget);

    // Keys pressed while editing still pointed at a replaced cell are held until
    // the re-entered state renders, which can be after the repair frame.
    React.useLayoutEffect(() => {
      if (state.mode !== "text" || !state.editingElement.isConnected) return;
      const heldKeys = heldKeysRef.current;
      if (!heldKeys) return;
      heldKeysRef.current = "";
      if (!(document.activeElement as HTMLElement | null)?.isContentEditable)
        return;
      if (state.rangeEnd) typeOverCellsRef.current(state, heldKeys);
      else typeHeldKeysRef.current(state, heldKeys);
    }, [state, typeOverCellsRef, typeHeldKeysRef]);

    const stepCellByArrowRef = useLatestRef(stepCellByArrow);
    const getRangeGridRef = useLatestRef(getRangeGrid);
    const clearCellRangeRef = useLatestRef(clearCellRange);
    const pasteIntoCellsRef = useLatestRef(pasteIntoCells);
    const latestDragRef = React.useRef<InternalState | null>(null);
    const cellDragRef = React.useRef<{
      nodeId: string;
      anchor: TableCellAddress;
    } | null>(null);
    const pendingTapRef = React.useRef<PendingTap | null>(null);
    const pressTimeRef = React.useRef(0);
    const holdTimerRef = React.useRef<number | undefined>(undefined);
    const takeTapRef = useLatestRef(takeTap);
    const commitTapRef = useLatestRef(commitTap);
    const holdTapRef = useLatestRef(holdTap);
    const dropTapRef = useLatestRef(dropTap);
    const getIsCellPressRef = useLatestRef(getIsCellPress);
    const pressIntoCellRef = useLatestRef(pressIntoCell);
    const stepCellRef = useLatestRef(stepCell);
    const saveDetachedTypingRef = useLatestRef(saveDetachedTyping);
    const publishSelectionRef = useLatestRef(publishSelection);
    const selectNodesRef = useLatestRef(selectNodes);
    const editTextRef = useLatestRef(editText);
    const startDrawingRef = useLatestRef(startDrawing);
    const setMultiSelectRef = useLatestRef(setMultiSelect);
    const duplicateSelectionRef = useLatestRef(duplicateSelection);
    const deleteSelectionRef = useLatestRef(deleteSelection);
    const reorderSelectionRef = useLatestRef(reorderSelection);
    const groupSelectionRef = useLatestRef(groupSelection);
    const ungroupSelectionRef = useLatestRef(ungroupSelection);
    const applyTextBoxStyleRef = useLatestRef(applyTextBoxStyle);
    const applyFormatRef = useLatestRef(applyFormat);
    const changeIndentRef = useLatestRef(changeIndent);
    const toggleListRef = useLatestRef(toggleList);
    const leaveListRef = useLatestRef(leaveList);
    const insertLinesRef = useLatestRef(insertLines);
    const insertBreakRef = useLatestRef(insertBreak);
    const syncMarkersRef = useLatestRef(syncMarkers);
    const prepareTextHistoryRef = useLatestRef(prepareTextHistory);
    const getSelectionRectRef = useLatestRef(getSelectionRect);
    const changeTableRef = useLatestRef(changeTable);
    const applyCellStyleRef = useLatestRef(applyCellStyle);

    React.useEffect(
      () =>
        selectionChannel.register({
          select: (nodeIds, focus) => selectNodesRef.current(nodeIds, focus),
          editText: (nodeId, cell) => editTextRef.current(nodeId, cell),
          startDrawing: (tool) => startDrawingRef.current(tool),
          setMultiSelect: (enabled) => setMultiSelectRef.current(enabled),
          duplicate: () => duplicateSelectionRef.current(),
          remove: () => deleteSelectionRef.current(),
          reorder: (order) => reorderSelectionRef.current(order),
          group: () => groupSelectionRef.current(),
          ungroup: () => ungroupSelectionRef.current(),
          setTextStyle: (style) => applyFormatRef.current("text", style),
          setParagraphStyle: (style) =>
            applyFormatRef.current("paragraph", style),
          changeIndent: (step) => changeIndentRef.current(step),
          setTextBoxStyle: (style) => applyTextBoxStyleRef.current(style),
          changeTable: (change) => changeTableRef.current(change),
          setTableCellStyle: (style) => applyCellStyleRef.current(style),
          prepareTextHistory: (target) => prepareTextHistoryRef.current(target),
          getSelectionRect: () => getSelectionRectRef.current(),
          getOverlayElement: () => rootRef.current,
        }),
      [
        selectionChannel,
        selectNodesRef,
        editTextRef,
        startDrawingRef,
        setMultiSelectRef,
        duplicateSelectionRef,
        deleteSelectionRef,
        reorderSelectionRef,
        groupSelectionRef,
        ungroupSelectionRef,
        applyFormatRef,
        applyTextBoxStyleRef,
        changeIndentRef,
        prepareTextHistoryRef,
        getSelectionRectRef,
        changeTableRef,
        applyCellStyleRef,
        rootRef,
      ],
    );

    React.useEffect(() => {
      const frameId = requestAnimationFrame(() =>
        setLayoutFrame((frame) => frame + 1),
      );
      return () => cancelAnimationFrame(frameId);
    }, [slideRevision]);

    // SlideImpl replaces the slide DOM in its effect, which runs after this one,
    // so the text style is read again a frame later from the fresh DOM.
    React.useEffect(() => {
      publishSelectionRef.current();
      const frameId = requestAnimationFrame(() =>
        publishSelectionRef.current(),
      );
      return () => cancelAnimationFrame(frameId);
    }, [
      selectionKey,
      cellKey,
      mode,
      slideRevision,
      drawTool,
      isMultiSelect,
      publishSelectionRef,
    ]);

    React.useLayoutEffect(() => {
      if (!isTextMode) return;
      let isPressingText = false;

      function onDocMouseDown(event: MouseEvent): void {
        const currentState = stateRef.current;
        isPressingText =
          currentState.mode === "text" &&
          currentState.editingElement.contains(event.target as Node);
      }

      function onDocMouseUp(): void {
        isPressingText = false;
      }

      // Focus coming back from a menu or popover would put the caret at the start.
      function onDocFocusIn(event: FocusEvent): void {
        const currentState = stateRef.current;
        const saved = savedRangeRef.current;
        if (isPressingText || currentState.mode !== "text" || !saved) return;
        const container = currentState.editingElement;
        if (
          event.target !== container ||
          !container.contains(saved.startContainer) ||
          !container.contains(saved.endContainer)
        )
          return;
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(saved.cloneRange());
      }

      // `selectionchange` runs late, so focus can leave before it has.
      function saveRange(): void {
        const currentState = stateRef.current;
        const selection = window.getSelection();
        if (currentState.mode !== "text" || !selection?.rangeCount) return;
        const range = selection.getRangeAt(0);
        const container = currentState.editingElement;
        if (
          container.contains(range.startContainer) &&
          container.contains(range.endContainer)
        )
          savedRangeRef.current = range.cloneRange();
      }

      function onSelectionChange(): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text") return;
        saveRange();
        if (window.getSelection()?.rangeCount)
          syncMarkersRef.current(currentState.editingElement);
        publishSelectionRef.current();
      }

      document.addEventListener("mousedown", onDocMouseDown, true);
      document.addEventListener("mouseup", onDocMouseUp, true);
      document.addEventListener("focusin", onDocFocusIn);
      document.addEventListener("focusout", saveRange);
      document.addEventListener("selectionchange", onSelectionChange);
      return () => {
        document.removeEventListener("mousedown", onDocMouseDown, true);
        document.removeEventListener("mouseup", onDocMouseUp, true);
        document.removeEventListener("focusin", onDocFocusIn);
        document.removeEventListener("focusout", saveRange);
        document.removeEventListener("selectionchange", onSelectionChange);
      };
    }, [isTextMode, stateRef, publishSelectionRef, syncMarkersRef]);

    // In text mode the overlay has pointerEvents: none, so clicks outside and
    // Escape are only visible on the document. Layout effects swap these listeners
    // with the commit, since input can arrive before passive effects run.
    React.useLayoutEffect(() => {
      if (!isTextMode) return;

      // A press or Escape outside the slide waits for React's dispatch, which runs
      // after these capture listeners, to learn whether `Presentation.Controls` owns it.
      let pendingOutside: PointerEvent | KeyboardEvent | null = null;

      function resolveOutside(
        event: Event | null,
        isDispatching: boolean,
      ): void {
        const outside = pendingOutside;
        if (!outside || (event && event !== outside)) return;
        pendingOutside = null;
        const currentState = stateRef.current;
        if (currentState.mode !== "text" || getIsControlsEvent(outside)) return;
        // preventDefault keeps the overlay focused so undo/redo shortcuts still work.
        if (isDispatching) outside.preventDefault();
        doExitTextModeRef.current(
          currentState,
          outside.type === "keydown" ? undefined : null,
        );
      }

      function onWindowEvent(event: Event): void {
        resolveOutside(event, true);
      }

      function onDocPointerDown(event: PointerEvent): void {
        pendingOutside = null;
        dropTapRef.current();
        const currentState = stateRef.current;
        if (currentState.mode !== "text") return;

        if (currentState.editingElement.contains(event.target as Node)) {
          if (currentState.cell && event.button === 0 && !event.shiftKey) {
            cellDragRef.current = {
              nodeId: currentState.nodeId,
              anchor: currentState.cell,
            };
            if (currentState.rangeEnd) setState(withCellRange(undefined));
          }
          return;
        }

        if (rootRef.current?.contains(event.target as Node)) return;

        // A toolbar formats the text being edited, so pressing it keeps editing.
        if (getIsControlsTarget(event.target)) return;

        const wrapper = rootRef.current?.parentElement?.parentElement;
        if (!wrapper) return;
        const target = event.target as HTMLElement;
        const hitNodeId = wrapper.contains(target)
          ? getPressTargetRef.current(getNodePath(target))
          : null;

        const hitCell =
          hitNodeId === currentState.nodeId
            ? getCellAddress(target)
            : undefined;
        if (hitCell && currentState.cell) {
          // A context menu opened inside the range acts on the range.
          const range = getCellRangeRef.current();
          if (
            event.button === 2 &&
            range &&
            hitCell.row >= range.start.row &&
            hitCell.row <= range.end.row &&
            hitCell.column >= range.start.column &&
            hitCell.column <= range.end.column
          ) {
            return;
          }
          if (event.shiftKey) {
            event.preventDefault();
            setState(
              withCellRange(
                getIsSameCell(hitCell, currentState.cell) ? undefined : hitCell,
              ),
            );
            return;
          }
          cellDragRef.current = {
            nodeId: currentState.nodeId,
            anchor: hitCell,
          };
          if (!getIsSameCell(hitCell, currentState.cell)) {
            moveToCellRef.current(
              currentState,
              hitCell,
              event.clientX,
              event.clientY,
            );
          } else if (currentState.rangeEnd) {
            setState(withCellRange(undefined));
          }
        } else if (
          hitNodeId &&
          hitNodeId !== currentState.nodeId &&
          event.pointerType === "touch"
        ) {
          event.preventDefault();
          holdTapRef.current(event, hitNodeId);
        } else if (
          hitNodeId &&
          hitNodeId !== currentState.nodeId &&
          event.button === 0 &&
          !event.shiftKey &&
          !isDuplicateDragEvent(event) &&
          getIsCellPressRef.current(hitNodeId)
        ) {
          event.preventDefault();
          if (!removeIfEmptyTextBoxRef.current(currentState)) {
            commitTextEditsRef.current(currentState);
          }
          pressIntoCellRef.current(hitNodeId, event.clientX, event.clientY);
        } else if (hitNodeId && hitNodeId !== currentState.nodeId) {
          // PowerPoint lets the same gesture leave text mode and grab another shape.
          // preventDefault keeps the mousedown focus change from blurring the overlay.
          event.preventDefault();
          if (!removeIfEmptyTextBoxRef.current(currentState)) {
            commitTextEditsRef.current(currentState);
          }
          rootRef.current?.setPointerCapture(event.pointerId);
          rootRef.current?.focus({ preventScroll: true });
          latestDragRef.current = null;
          setState({
            mode: "move",
            nodeIds: [hitNodeId],
            primaryId: hitNodeId,
            startX: event.clientX,
            startY: event.clientY,
            dx: 0,
            dy: 0,
            moved: false,
          });
        } else if (!hitNodeId) {
          pendingOutside = event;
        }
        // A press in the same shape's padding stays in text mode.
      }

      function onDocKeyDown(event: KeyboardEvent): void {
        pendingOutside = null;
        const currentState = stateRef.current;
        if (currentState.mode !== "text") return;

        const isReplaced =
          !currentState.editingElement.isConnected ||
          replacedTextRef.current === currentState.editingElement;
        if (
          isReplaced &&
          event.key.length === 1 &&
          !event.ctrlKey &&
          !event.metaKey &&
          !event.altKey &&
          !event.isComposing
        ) {
          event.preventDefault();
          heldKeysRef.current += event.key;
          return;
        }

        if (event.key === "Escape" && isReplaced && heldKeysRef.current) {
          event.preventDefault();
          heldKeysRef.current += ESCAPE;
          return;
        }

        // Escape inside a toolbar closes its popover, not the text editing.
        if (event.key === "Escape" && !getIsControlsTarget(event.target)) {
          pendingOutside = event;
          const target = event.target as Node;
          const wrapper = rootRef.current?.parentElement?.parentElement;
          if (
            currentState.editingElement.contains(target) ||
            wrapper?.contains(target)
          ) {
            resolveOutside(event, true);
          }
          return;
        }

        // Between a re-render and the repair's render, the cell is gone and focus
        // is on the body, or already on the replacement cell.
        const target = event.target as HTMLElement;
        const wrapper = rootRef.current?.parentElement?.parentElement;
        const isInEditedNode =
          wrapper?.contains(target) === true &&
          getNodePath(target).includes(currentState.nodeId);
        const isDetached =
          isReplaced && (target === document.body || isInEditedNode);
        const isEdited =
          isDetached || currentState.editingElement.contains(target);

        // Safari ends the composition before the Enter that confirms it, sent as 229.
        const isComposing = event.isComposing || event.keyCode === 229;
        if (isComposing) {
          if (event.key === "Tab" && isEdited) event.preventDefault();
          return;
        }

        if (
          event.key === "Tab" &&
          !event.ctrlKey &&
          !event.metaKey &&
          !event.altKey &&
          isEdited
        ) {
          event.preventDefault();
          const step = event.shiftKey ? -1 : 1;
          if (isDetached && currentState.cell) return;
          if (!stepCellRef.current(currentState, step)) {
            changeIndentRef
              .current(step)
              .catch((error) => console.warn("[pptx] edit failed:", error));
          }
          return;
        }
        if (!isEdited) return;
        if (
          (event.metaKey || event.ctrlKey) &&
          !event.altKey &&
          event.key.toLowerCase() === "a" &&
          selectWholeTableRef.current(currentState)
        ) {
          event.preventDefault();
          return;
        }
        const list = LIST_KEYS[event.code];
        if (
          list &&
          event.shiftKey &&
          !event.altKey &&
          (event.ctrlKey || event.metaKey)
        ) {
          event.preventDefault();
          toggleListRef.current(list);
          return;
        }

        const isPlain =
          !event.ctrlKey && !event.metaKey && !event.altKey && !event.shiftKey;
        if (
          currentState.rangeEnd &&
          event.key.length === 1 &&
          !event.ctrlKey &&
          !event.metaKey &&
          !event.altKey
        ) {
          event.preventDefault();
          typeOverCellsRef.current(currentState, event.key);
        } else if (
          (event.key === "Delete" || event.key === "Backspace") &&
          currentState.rangeEnd
        ) {
          event.preventDefault();
          clearCellRangeRef
            .current(currentState)
            .catch((error) => console.warn("[pptx] edit failed:", error));
        } else if (event.key === "Enter" && !currentState.rangeEnd) {
          event.preventDefault();
          if (isDetached) heldKeysRef.current += event.shiftKey ? "\v" : "\n";
          else insertBreakRef.current(currentState, event.shiftKey);
        } else if (event.key === "Backspace" && isDetached) {
          event.preventDefault();
          heldKeysRef.current += "\b";
        } else if (
          event.key === "Backspace" &&
          isPlain &&
          leaveListRef.current(currentState, "Backspace")
        ) {
          event.preventDefault();
        } else if (
          isPlain &&
          !isDetached &&
          event.key.startsWith("Arrow") &&
          stepCellByArrowRef.current(currentState, event.key)
        ) {
          event.preventDefault();
        }
      }

      function onDocClick(event: MouseEvent): void {
        const currentState = stateRef.current;
        if (currentState.mode === "text" && event.detail >= 3)
          trimTripleClick(currentState.editingElement);
      }

      function onDocCopy(event: ClipboardEvent): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text" || !currentState.rangeEnd) return;
        const grid = getRangeGridRef.current();
        if (!grid || !event.clipboardData) return;
        event.preventDefault();
        const { text, html } = writeCellGrid(grid);
        event.clipboardData.setData("text/plain", text);
        event.clipboardData.setData("text/html", html);
        if (event.type === "cut") {
          clearCellRangeRef
            .current(currentState)
            .catch((error) => console.warn("[pptx] edit failed:", error));
        }
      }

      function onDocPaste(event: ClipboardEvent): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text" || !event.clipboardData) return;
        const text = event.clipboardData.getData("text/plain");
        const rows = currentState.cell
          ? readCellGrid(text, event.clipboardData.getData("text/html"))
          : null;
        if (!rows) {
          const { editingElement } = currentState;
          if (
            /[\r\n]/.test(text) &&
            editingElement.contains(event.target as Node)
          ) {
            event.preventDefault();
            insertLinesRef.current(currentState, text.split(/\r\n?|\n/));
          }
          return;
        }
        event.preventDefault();
        pasteIntoCellsRef
          .current(currentState, rows)
          .catch((error) => console.warn("[pptx] edit failed:", error));
      }

      function onDocPointerMove(event: PointerEvent): void {
        const drag = cellDragRef.current;
        const currentState = stateRef.current;
        if (!drag || event.buttons !== 1 || currentState.mode !== "text")
          return;
        if (currentState.nodeId !== drag.nodeId) return;
        const cell = getCellAtPointRef.current(
          drag.nodeId,
          event.clientX,
          event.clientY,
        );
        if (!cell) return;
        const rangeEnd = getIsSameCell(cell, drag.anchor) ? undefined : cell;
        if (rangeEnd) window.getSelection()?.removeAllRanges();
        if (
          getIsSameCell(rangeEnd, currentState.rangeEnd) &&
          !currentState.rangeStart
        )
          return;
        setState(withCellRange(rangeEnd));
      }

      function onDocPointerUp(event: PointerEvent): void {
        cellDragRef.current = null;
        const tap = takeTapRef.current(event);
        if (tap) {
          commitTapRef.current(tap);
          return;
        }
        // The press never reached the window, so its propagation was stopped.
        if (pendingOutside?.type === "pointerdown") resolveOutside(null, false);
      }

      function onDocComposition(event: CompositionEvent): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text") return;
        const { editingElement } = currentState;
        if (!editingElement.contains(event.target as Node)) return;
        isComposingRef.current = event.type === "compositionstart";
        syncMarkersRef.current(editingElement);
      }

      function onDocBeforeInput(event: Event): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text" || isRunningCommandRef.current) return;
        const { inputType } = event as InputEvent;
        const { editingElement } = currentState;
        if (!editingElement.contains(event.target as Node)) return;
        if (replacedTextRef.current === editingElement) {
          event.preventDefault();
          heldKeysRef.current +=
            inputType === "insertParagraph" || inputType === "insertLineBreak"
              ? "\n"
              : inputType === "deleteContentBackward"
                ? "\b"
                : inputType === "insertText"
                  ? ((event as InputEvent).data ?? "")
                  : "";
          return;
        }
        // On-screen keyboards send no key for Enter and Backspace.
        if (
          inputType === "insertParagraph" ||
          inputType === "insertLineBreak"
        ) {
          event.preventDefault();
          insertBreakRef.current(currentState, false);
          return;
        }
        if (
          inputType === "deleteContentBackward" &&
          leaveListRef.current(currentState, "Backspace")
        ) {
          event.preventDefault();
          return;
        }
        interceptTextInsertion(
          event as InputEvent,
          currentState.editingElement,
          currentState.nodeId,
        );
      }

      function onDocInput(event: Event): void {
        const currentState = stateRef.current;
        if (currentState.mode !== "text" || isRunningCommandRef.current) return;
        repairLineBreaks(currentState.editingElement);
        repairRunStyling(currentState.editingElement, currentState.nodeId);
        syncMarkersRef.current(currentState.editingElement);
        const target = event.target as HTMLElement;
        const selection = window.getSelection();
        const anchorNode = selection?.anchorNode;
        const anchorElement =
          anchorNode instanceof Element
            ? (anchorNode as HTMLElement)
            : (anchorNode?.parentElement ?? null);
        const rect = anchorElement?.getBoundingClientRect();
        const computedStyle = anchorElement
          ? getComputedStyle(anchorElement)
          : null;
        const elementAtCaret =
          rect && rect.width + rect.height > 0
            ? document.elementFromPoint(
                rect.x + rect.width / 2,
                rect.y + rect.height / 2,
              )
            : null;
        debugLog("input event", {
          typedContent: currentState.editingElement.textContent?.slice(0, 80),
          anchorTag: anchorElement?.tagName,
          anchorIsRunSpan:
            anchorElement?.dataset?.[PPTX_DATASET.run] !== undefined,
          anchorRect: rect
            ? `${Math.round(rect.x)},${Math.round(rect.y)} ${Math.round(rect.width)}x${Math.round(rect.height)}`
            : null,
          color: computedStyle?.color,
          fontSize: computedStyle?.fontSize,
          opacity: computedStyle?.opacity,
          visibility: computedStyle?.visibility,
          elementAtCaret: elementAtCaret
            ? `${elementAtCaret.tagName} ${(elementAtCaret as HTMLElement).dataset?.[PPTX_DATASET.nodeId] ?? ""}`
            : null,
          anchorHtml: anchorElement?.outerHTML.slice(0, 200),
          targetIsEditingElement: target === currentState.editingElement,
          editingElementConnected: currentState.editingElement.isConnected,
        });
      }

      document.addEventListener("pointerdown", onDocPointerDown, true);
      document.addEventListener("pointermove", onDocPointerMove, true);
      document.addEventListener("pointerup", onDocPointerUp, true);
      document.addEventListener("keydown", onDocKeyDown, true);
      document.addEventListener("click", onDocClick, true);
      document.addEventListener("copy", onDocCopy, true);
      document.addEventListener("cut", onDocCopy, true);
      document.addEventListener("paste", onDocPaste, true);
      document.addEventListener("beforeinput", onDocBeforeInput, true);
      document.addEventListener("compositionstart", onDocComposition, true);
      document.addEventListener("compositionend", onDocComposition, true);
      document.addEventListener("input", onDocInput, true);
      window.addEventListener("pointerdown", onWindowEvent);
      window.addEventListener("keydown", onWindowEvent);
      return () => {
        document.removeEventListener("pointerdown", onDocPointerDown, true);
        document.removeEventListener("pointermove", onDocPointerMove, true);
        document.removeEventListener("pointerup", onDocPointerUp, true);
        document.removeEventListener("keydown", onDocKeyDown, true);
        document.removeEventListener("click", onDocClick, true);
        document.removeEventListener("copy", onDocCopy, true);
        document.removeEventListener("cut", onDocCopy, true);
        document.removeEventListener("paste", onDocPaste, true);
        document.removeEventListener("beforeinput", onDocBeforeInput, true);
        document.removeEventListener(
          "compositionstart",
          onDocComposition,
          true,
        );
        document.removeEventListener("compositionend", onDocComposition, true);
        document.removeEventListener("input", onDocInput, true);
        window.removeEventListener("pointerdown", onWindowEvent);
        window.removeEventListener("keydown", onWindowEvent);
        heldKeysRef.current = "";
      };
    }, [
      isTextMode,
      stateRef,
      commitTextEditsRef,
      doExitTextModeRef,
      removeIfEmptyTextBoxRef,
      moveToCellRef,
      stepCellRef,
      changeIndentRef,
      toggleListRef,
      leaveListRef,
      insertLinesRef,
      insertBreakRef,
      syncMarkersRef,
      getCellAtPointRef,
      getCellRangeRef,
      stepCellByArrowRef,
      getRangeGridRef,
      clearCellRangeRef,
      pasteIntoCellsRef,
      takeTapRef,
      commitTapRef,
      holdTapRef,
      dropTapRef,
      getIsCellPressRef,
      pressIntoCellRef,
      selectWholeTableRef,
      getPressTargetRef,
      typeOverCellsRef,
    ]);

    const copySelectionRef = useLatestRef(copySelection);
    const pasteClipboardRef = useLatestRef(pasteClipboard);

    // Text mode keeps the browser's own clipboard for the text being edited.
    React.useLayoutEffect(() => {
      if (isTextMode) return;
      const onCopy = (event: ClipboardEvent) =>
        copySelectionRef.current(event, false);
      const onCut = (event: ClipboardEvent) =>
        copySelectionRef.current(event, true);
      const onPaste = (event: ClipboardEvent) =>
        pasteClipboardRef.current(event);
      document.addEventListener("copy", onCopy);
      document.addEventListener("cut", onCut);
      document.addEventListener("paste", onPaste);
      return () => {
        document.removeEventListener("copy", onCopy);
        document.removeEventListener("cut", onCut);
        document.removeEventListener("paste", onPaste);
      };
    }, [isTextMode, copySelectionRef, pasteClipboardRef]);

    // A press outside deselects, as in PowerPoint. It acts on release, since a touch
    // scroll starts with a pointerdown and fires pointercancel once the browser takes over.
    React.useLayoutEffect(() => {
      if (isTextMode) return;

      let pendingPress: PointerEvent | null = null;

      function onDocPointerDown(event: PointerEvent): void {
        pendingPress = null;
        // Primary button only, as in `onPointerDown`; touch and pen report 0.
        if (event.button !== 0) return;
        if (stateRef.current.mode === "idle" || isMultiSelectRef.current)
          return;
        // Drags capture the pointer onto the overlay, so this skips those too.
        if (rootRef.current?.contains(event.target as Node)) return;
        pendingPress = event;
      }

      function onDocPointerUp(): void {
        const press = pendingPress;
        pendingPress = null;
        // Toolbars act on the selection, so pressing them must keep it.
        if (!press || getIsControlsEvent(press)) return;
        setState({ mode: "idle" });
      }

      function onDocPointerCancel(): void {
        pendingPress = null;
      }

      document.addEventListener("pointerdown", onDocPointerDown, true);
      document.addEventListener("pointerup", onDocPointerUp, true);
      document.addEventListener("pointercancel", onDocPointerCancel, true);
      return () => {
        document.removeEventListener("pointerdown", onDocPointerDown, true);
        document.removeEventListener("pointerup", onDocPointerUp, true);
        document.removeEventListener("pointercancel", onDocPointerCancel, true);
      };
    }, [isTextMode, stateRef, isMultiSelectRef]);

    // A revision bump makes SlideImpl replace the slide DOM in an effect that runs
    // after this one, so the rAF re-attaches editing once the fresh DOM is in place.
    React.useEffect(() => {
      debugLog("revision effect", {
        slideRevision,
        mode: stateRef.current.mode,
      });
      if (stateRef.current.mode !== "text") return;
      const frameId = requestAnimationFrame(() => {
        const currentState = stateRef.current;
        if (currentState.mode !== "text") return;
        debugLog("repair check", {
          editingElementConnected: currentState.editingElement.isConnected,
        });
        if (currentState.editingElement.isConnected) return;
        if (saveDetachedTypingRef.current(currentState)) return;
        debugLog("repairing: re-entering text mode", {
          nodeId: currentState.nodeId,
        });
        const pending = pendingRestoreRef.current;
        const restore =
          pending?.nodeId === currentState.nodeId &&
          getIsSameCell(pending.cell, currentState.cell)
            ? pending
            : null;
        pendingRestoreRef.current = null;
        enterTextModeRef.current(
          currentState.nodeId,
          undefined,
          undefined,
          undefined,
          restore,
          currentState.cell,
        );
        // Re-read the toolbar state from the fresh text, which moves no caret
        // (and fires no selectionchange) when focus stayed in the toolbar.
        publishSelectionRef.current();
      });
      return () => cancelAnimationFrame(frameId);
    }, [
      slideRevision,
      stateRef,
      enterTextModeRef,
      publishSelectionRef,
      saveDetachedTypingRef,
    ]);

    function dropTap(): void {
      window.clearTimeout(holdTimerRef.current);
      pendingTapRef.current = null;
    }

    function holdTap(
      event: Pick<PointerEvent, "clientX" | "clientY">,
      nodeId: string | null,
      additive = false,
    ): void {
      dropTap();
      pendingTapRef.current = {
        x: event.clientX,
        y: event.clientY,
        nodeId,
        additive,
      };
      holdTimerRef.current = window.setTimeout(
        () => commitHeldTapRef.current(),
        TOUCH_HOLD_DELAY,
      );
    }

    function takeTap(
      event: Pick<PointerEvent, "clientX" | "clientY">,
    ): PendingTap | null {
      const tap = pendingTapRef.current;
      dropTap();
      if (!tap) return null;
      const distance = Math.hypot(event.clientX - tap.x, event.clientY - tap.y);
      return distance <= TOUCH_SLOP ? tap : null;
    }

    function commitHeldTap(): void {
      const tap = pendingTapRef.current;
      dropTap();
      if (tap) commitTap(tap);
    }

    function commitTap({ x, y, nodeId, additive }: PendingTap): void {
      const currentState = stateRef.current;
      if (currentState.mode === "text" && !removeIfEmptyTextBox(currentState)) {
        commitTextEdits(currentState);
      }
      if (nodeId && !additive && getIsCellPress(nodeId)) {
        pressIntoCell(nodeId, x, y);
        cellDragRef.current = null;
        return;
      }
      clearDocumentSelection();
      rootRef.current?.focus({ preventScroll: true });
      const tappedIds = nodeId ? [nodeId] : [];
      const nextIds =
        additive && nodeId ? toggleSelection(selectedIds, nodeId) : tappedIds;
      setState(
        nextIds.length > 0
          ? { mode: "selected", nodeIds: nextIds }
          : { mode: "idle" },
      );
    }

    const hasOverlay = Boolean(presentation?.sourcePackage && slide);

    // `touch-action` lets the browser pan from anywhere on the slide, so a drag
    // holds it back by canceling the touch. React's touch listeners are passive.
    React.useEffect(() => {
      const root = rootRef.current;
      if (!hasOverlay || !root) return;

      function onTouchMove(event: TouchEvent): void {
        const { mode: currentMode } = stateRef.current;
        const isDragging =
          isMultiSelectRef.current ||
          tableBorderDragRef.current !== null ||
          (currentMode !== "idle" &&
            currentMode !== "selected" &&
            currentMode !== "text");
        if (isDragging && event.cancelable) event.preventDefault();
      }

      root.addEventListener("touchmove", onTouchMove, { passive: false });
      return () => root.removeEventListener("touchmove", onTouchMove);
    }, [hasOverlay, stateRef, isMultiSelectRef]);

    // A long press selects before the context menu it opens reads the selection,
    // as a right-click does. iOS fires no `contextmenu`, so a timer covers it.
    const commitHeldTapRef = useLatestRef(commitHeldTap);
    React.useEffect(() => {
      function onDocContextMenu(): void {
        commitHeldTapRef.current();
      }

      function onDocPointerMove(event: PointerEvent): void {
        const tap = pendingTapRef.current;
        if (!tap || !event.isPrimary) return;
        const distance = Math.hypot(
          event.clientX - tap.x,
          event.clientY - tap.y,
        );
        if (distance > TOUCH_SLOP) dropTapRef.current();
      }

      function onDocPointerCancel(): void {
        dropTapRef.current();
      }

      document.addEventListener("contextmenu", onDocContextMenu, true);
      document.addEventListener("pointermove", onDocPointerMove, true);
      document.addEventListener("pointercancel", onDocPointerCancel, true);
      return () => {
        document.removeEventListener("contextmenu", onDocContextMenu, true);
        document.removeEventListener("pointermove", onDocPointerMove, true);
        document.removeEventListener("pointercancel", onDocPointerCancel, true);
        window.clearTimeout(holdTimerRef.current);
      };
    }, [commitHeldTapRef, dropTapRef]);

    // The fingers on the slide while selecting several shapes, for scrolling with two.
    const touchPanRef = React.useRef({
      points: new Map<number, NodePosition>(),
      isPanning: false,
      // Scroll positions round to whole pixels, so fractions wait for the next move.
      restX: 0,
      restY: 0,
    });

    function trackTouch(event: React.PointerEvent<HTMLDivElement>): boolean {
      const pan = touchPanRef.current;
      if (event.pointerType !== "touch" || !isMultiSelect) return false;
      // A primary touch is the first one down, so earlier ones are gone.
      if (event.isPrimary) {
        pan.points.clear();
        pan.isPanning = false;
      }
      pan.points.set(event.pointerId, { x: event.clientX, y: event.clientY });
      if (pan.points.size > 1 && !pan.isPanning) {
        pan.isPanning = true;
        pan.restX = 0;
        pan.restY = 0;
        cancelDrag();
      }
      return pan.isPanning;
    }

    function panByTouch(event: React.PointerEvent<HTMLDivElement>): boolean {
      const pan = touchPanRef.current;
      const point = pan.points.get(event.pointerId);
      if (!pan.isPanning || !point) return false;
      pan.points.set(event.pointerId, { x: event.clientX, y: event.clientY });
      const dx = pan.restX + (point.x - event.clientX) / pan.points.size;
      const dy = pan.restY + (point.y - event.clientY) / pan.points.size;
      pan.restX = dx % 1;
      pan.restY = dy % 1;
      scrollAncestors(event.currentTarget, Math.trunc(dx), Math.trunc(dy));
      return true;
    }

    // The finger still down after a pan draws and moves nothing.
    function releaseTouch(event: React.PointerEvent<HTMLDivElement>): boolean {
      const pan = touchPanRef.current;
      const { isPanning } = pan;
      pan.points.delete(event.pointerId);
      if (pan.points.size === 0) pan.isPanning = false;
      return isPanning;
    }

    function onPointerDown(event: React.PointerEvent<HTMLDivElement>): void {
      const isTouch = event.pointerType === "touch";
      dropTap();
      if (trackTouch(event)) return;
      // A second finger never takes over the first one's drag.
      if (isTouch && !event.isPrimary) return;
      pressTimeRef.current = event.timeStamp;
      latestDragRef.current = null;
      if (drawTool && !isTextMode) {
        if (event.button !== 0) {
          setDrawTool(null);
          return;
        }
        event.preventDefault();
        clearDocumentSelection();
        rootRef.current?.setPointerCapture(event.pointerId);
        rootRef.current?.focus({ preventScroll: true });
        setState({
          mode: "draw",
          tool: drawTool,
          startX: event.clientX,
          startY: event.clientY,
          curX: event.clientX,
          curY: event.clientY,
        });
        return;
      }
      if (event.button === 2 && !isTextMode) {
        // PowerPoint selects a right-clicked shape outside the selection, so a
        // context menu acts on what was clicked.
        const nodeId = hitTest(event.clientX, event.clientY);
        if (!nodeId) {
          if (!isMultiSelect) setState({ mode: "idle" });
        } else if (!selectedIds.includes(nodeId)) {
          setState({
            mode: "selected",
            nodeIds: isMultiSelect ? [...selectedIds, nodeId] : [nodeId],
          });
        }
        return;
      }
      if (event.button !== 0 || isTextMode) return;

      const nodeId = hitTest(event.clientX, event.clientY);
      // Touch drags only what is already selected, so a swipe across the slide pans it.
      if (
        isTouch &&
        !isMultiSelect &&
        (!nodeId || !selectedIds.includes(nodeId) || getIsCellPress(nodeId))
      ) {
        event.preventDefault();
        holdTap(event, nodeId, isMultiSelectEvent(event));
        return;
      }
      const selectedShapeElement = selectedNode
        ? getShapeElement(selectedNode.id)
        : null;
      debugLog("root pointerdown", {
        hit: nodeId,
        mode: state.mode,
        x: event.clientX,
        y: event.clientY,
        target: (event.target as HTMLElement)?.tagName,
        targetHandle: (event.target as HTMLElement)?.dataset
          ?.presentationResizeHandle,
        selectedRect: selectedNode ? getNodeRect(selectedNode) : null,
        selectedDomRect: selectedShapeElement
          ? (() => {
              const bounds = selectedShapeElement.getBoundingClientRect();
              return `${Math.round(bounds.x)},${Math.round(bounds.y)} ${Math.round(bounds.width)}x${Math.round(bounds.height)}`;
            })()
          : null,
      });
      if (
        nodeId &&
        !event.shiftKey &&
        !event.ctrlKey &&
        !event.metaKey &&
        !isDuplicateDragEvent(event) &&
        getIsCellPress(nodeId)
      ) {
        event.preventDefault();
        pressIntoCell(nodeId, event.clientX, event.clientY);
        return;
      }

      // Otherwise a drag extends a text selection across the slide, and the next
      // press inside it starts a native drag-and-drop that cancels the pointer stream.
      event.preventDefault();
      clearDocumentSelection();
      rootRef.current?.setPointerCapture(event.pointerId);
      rootRef.current?.focus({ preventScroll: true });

      const isAdditive = isMultiSelect || isMultiSelectEvent(event);
      // In multi-select only a selected shape moves; a drag from any other draws a band.
      if (!nodeId || (isMultiSelect && !selectedIds.includes(nodeId))) {
        if (isMultiSelect && nodeId && event.pointerType !== "mouse")
          holdTap(event, nodeId, true);
        // A click without a drag deselects on pointer-up. Shift/Ctrl adds the band
        // to the current selection, as in PowerPoint.
        setState({
          mode: "marquee",
          startX: event.clientX,
          startY: event.clientY,
          curX: event.clientX,
          curY: event.clientY,
          baseIds: isAdditive ? selectedIds : [],
          clickIds: nodeId ? toggleSelection(selectedIds, nodeId) : undefined,
        });
        return;
      }

      const duplicate = isDuplicateDragEvent(event);
      if (
        (event.ctrlKey || event.metaKey) &&
        !duplicate &&
        !isFreePlaceEvent(event)
      ) {
        const nextIds = toggleSelection(selectedIds, nodeId);
        setState(
          nextIds.length > 0
            ? { mode: "selected", nodeIds: nextIds }
            : { mode: "idle" },
        );
        return;
      }

      // Modified clicks toggle, but Shift+drag moves along one axis and Ctrl+drag
      // duplicates, and only pointer-up can tell them apart.
      setState({
        mode: "move",
        nodeIds: isAdditive
          ? mergeSelection(selectedIds, [nodeId])
          : selectedIds.includes(nodeId)
            ? selectedIds
            : [nodeId],
        primaryId: nodeId,
        startX: event.clientX,
        startY: event.clientY,
        dx: 0,
        dy: 0,
        moved: false,
        // Once the gesture starts, `nodeIds` has absorbed this shape and can't tell
        // whether a click should add it or take it out.
        clickIds: isAdditive ? toggleSelection(selectedIds, nodeId) : undefined,
        wasSelected: selectedIds.length === 1 && selectedIds[0] === nodeId,
      });
    }

    function onHandlePointerDown(
      event: React.PointerEvent<HTMLDivElement>,
      handle: HandleDirection,
      nodeId: string,
    ): void {
      debugLog("handle pointerdown", {
        handle,
        nodeId,
        mode: state.mode,
        button: event.button,
      });
      if (event.button !== 0 || !selectedIds.includes(nodeId)) return;
      event.stopPropagation();
      event.preventDefault();
      // Handles show while editing text, as in Google Slides: pressing one ends it.
      if (state.mode === "text") commitTextEdits(state);
      clearDocumentSelection();
      rootRef.current?.setPointerCapture(event.pointerId);
      rootRef.current?.focus({ preventScroll: true });
      latestDragRef.current = null;
      setState({
        mode: "resize",
        nodeIds: selectedIds,
        handleNodeId: nodeId,
        handle,
        startX: event.clientX,
        startY: event.clientY,
        dx: 0,
        dy: 0,
        lockAspect: event.shiftKey,
      });
    }

    // The drag previews on the shape elements directly; cancelling restores these.
    const rotateOriginRef = React.useRef<Map<string, string>>(new Map());

    function onRotatePointerDown(
      event: React.PointerEvent<HTMLDivElement>,
      nodeId: string,
    ): void {
      if (event.button !== 0 || !selectedIds.includes(nodeId)) return;
      const node = selectedNodes.find((selected) => selected.id === nodeId);
      const frame = frameRef.current?.getBoundingClientRect();
      if (!node || !frame) return;
      event.stopPropagation();
      event.preventDefault();
      if (state.mode === "text") commitTextEdits(state);
      clearDocumentSelection();
      rootRef.current?.setPointerCapture(event.pointerId);
      rootRef.current?.focus({ preventScroll: true });

      rotateOriginRef.current = new Map(
        selectedNodes.map((selected) => [
          selected.id,
          getShapeElement(selected.id)?.style.transform ?? "",
        ]),
      );
      const rect = getNodeRect(node);
      const centerX = frame.left + (rect.x + rect.w / 2) * zoom;
      const centerY = frame.top + (rect.y + rect.h / 2) * zoom;
      latestDragRef.current = null;
      setState({
        mode: "rotate",
        nodeIds: selectedIds,
        handleNodeId: nodeId,
        centerX,
        centerY,
        startAngle: getPointerAngle(
          centerX,
          centerY,
          event.clientX,
          event.clientY,
        ),
        delta: 0,
      });
    }

    function previewRotation(delta: number): void {
      for (const node of selectedNodes) {
        const shapeElement = getShapeElement(node.id);
        if (!shapeElement) continue;
        const original = rotateOriginRef.current.get(node.id) ?? "";
        const flips = original.replace(/rotate\([^)]*\)\s*/, "");
        shapeElement.style.transform =
          `rotate(${normalizeAngle(node.rotation - (getParent(node.id)?.rotation ?? 0) + delta)}deg) ${flips}`.trim();
      }
    }

    function restoreRotation(): void {
      for (const [nodeId, transform] of rotateOriginRef.current) {
        const shapeElement = getShapeElement(nodeId);
        if (shapeElement) shapeElement.style.transform = transform;
      }
    }

    // Pressing the frame of a shape being edited ends the editing, as in Google Slides.
    function onBorderPointerDown(
      event: React.PointerEvent<HTMLDivElement>,
    ): void {
      if (
        event.button !== 0 ||
        (state.mode !== "text" && state.mode !== "selected")
      )
        return;
      // In multi-select the overlay decides, as for a press anywhere else.
      if (isMultiSelect) return;
      event.preventDefault();
      event.stopPropagation();

      const nodeIds = state.mode === "text" ? [state.nodeId] : state.nodeIds;
      if (state.mode === "text") commitTextEdits(state);

      rootRef.current?.setPointerCapture(event.pointerId);
      rootRef.current?.focus({ preventScroll: true });
      latestDragRef.current = null;
      setState({
        mode: "move",
        nodeIds,
        primaryId: nodeIds[0],
        startX: event.clientX,
        startY: event.clientY,
        dx: 0,
        dy: 0,
        moved: false,
      });
    }

    const dragCopiesRef = React.useRef<Map<string, HTMLElement>>(new Map());

    function getDragCopy(nodeId: string): HTMLElement | null {
      const existing = dragCopiesRef.current.get(nodeId);
      if (existing?.isConnected) return existing;
      const shapeElement = getShapeElement(nodeId);
      if (!shapeElement) return null;
      const copy = shapeElement.cloneNode(true) as HTMLElement;
      for (const element of [copy, ...copy.querySelectorAll("*")]) {
        element.removeAttribute(PPTX_ATTRS.nodeId);
        element.removeAttribute(PPTX_ATTRS.childId);
      }
      const canvases = shapeElement.querySelectorAll("canvas");
      copy.querySelectorAll("canvas").forEach((canvas, index) => {
        const source = canvases[index];
        if (source?.width && source.height) {
          canvas.getContext("2d")?.drawImage(source, 0, 0);
        }
      });
      shapeElement.after(copy);
      dragCopiesRef.current.set(nodeId, copy);
      return copy;
    }

    function removeDragCopies(): void {
      for (const copy of dragCopiesRef.current.values()) copy.remove();
      dragCopiesRef.current.clear();
    }

    React.useLayoutEffect(() => {
      if (state.mode !== "move") removeDragCopies();
    }, [state.mode]);

    function getSnapTargets(draggedIds: string[]): Rect[] {
      const targets: Rect[] = [
        { x: 0, y: 0, w: presentation!.width, h: presentation!.height },
      ];
      const skippedIds = new Set(
        draggedIds.flatMap((id) => [
          id,
          ...getParents(id).map((parent) => parent.id),
        ]),
      );
      const nodes = new Set([
        ...slide!.nodes,
        ...selectedIds.flatMap(getSiblings),
      ]);
      for (const node of nodes) {
        if (!skippedIds.has(node.id)) targets.push(getNodeBounds(node));
      }
      return targets;
    }

    function onPointerMove(event: React.PointerEvent<HTMLDivElement>): void {
      // A stale closure can still see a drag mode between pointer-up and the re-render.
      if (event.buttons === 0) return;
      const isTouch = event.pointerType === "touch";
      if (panByTouch(event)) return;
      if (isTouch && !event.isPrimary) return;
      const drag = getLatestDragState();

      if (drag.mode === "marquee") {
        setDragState({ ...drag, curX: event.clientX, curY: event.clientY });
        return;
      }

      if (drag.mode === "draw") {
        let curX = event.clientX;
        let curY = event.clientY;
        if (event.shiftKey) {
          const side = Math.max(
            Math.abs(curX - drag.startX),
            Math.abs(curY - drag.startY),
          );
          curX = drag.startX + Math.sign(curX - drag.startX || 1) * side;
          curY = drag.startY + Math.sign(curY - drag.startY || 1) * side;
        }
        setDragState({ ...drag, curX, curY });
        return;
      }

      if (drag.mode === "rotate") {
        const handleNode = selectedNodes.find(
          (node) => node.id === drag.handleNodeId,
        );
        if (!handleNode) return;
        const turned =
          getPointerAngle(
            drag.centerX,
            drag.centerY,
            event.clientX,
            event.clientY,
          ) - drag.startAngle;
        // Shift steps the rotated shape's angle by 15°, as in PowerPoint.
        let angle = handleNode.rotation + turned;
        if (event.shiftKey)
          angle = Math.round(angle / ROTATION_STEP) * ROTATION_STEP;
        const delta = angle - handleNode.rotation;
        previewRotation(delta);
        setDragState({ ...drag, delta });
        return;
      }

      if (drag.mode !== "move" && drag.mode !== "resize") return;
      const dx = (event.clientX - drag.startX) / zoom;
      const dy = (event.clientY - drag.startY) / zoom;
      // The threshold is in screen pixels.
      const isSnapping = snapping && !isFreePlaceEvent(event);
      const threshold = snapThreshold / zoom;

      if (drag.mode === "move") {
        const moved =
          drag.moved ||
          Math.hypot(event.clientX - drag.startX, event.clientY - drag.startY) >
            (isTouch ? TOUCH_SLOP : DRAG_THRESHOLD);
        const duplicate = moved && isDuplicateDragEvent(event);
        // Pointer-up commits the constrained and snapped deltas without re-deriving them.
        const delta = constrainMove(dx, dy, event.shiftKey);
        const bounds = getUnionRect(selectedNodes.map(getNodeBounds));
        const next =
          moved && isSnapping && bounds
            ? snapMove(
                bounds,
                delta.x,
                delta.y,
                getSnapTargets(duplicate ? [] : drag.nodeIds),
                threshold,
                {
                  // An axis Shift locked stays put rather than snapping off it.
                  x: !(event.shiftKey && delta.x === 0),
                  y: !(event.shiftKey && delta.y === 0),
                },
              )
            : { dx: delta.x, dy: delta.y, guides: [] };
        if (moved) {
          if (!duplicate) removeDragCopies();
          for (const node of selectedNodes) {
            let shapeElement = getShapeElement(node.id);
            if (duplicate && shapeElement) {
              offsetShape(node, shapeElement, 0, 0);
              shapeElement = getDragCopy(node.id);
            }
            offsetShape(node, shapeElement, next.dx, next.dy);
          }
        }
        setDragState({
          ...drag,
          dx: next.dx,
          dy: next.dy,
          moved,
          duplicate,
          guides: next.guides,
        });
      } else {
        const lockAspect = event.shiftKey;
        const handleNode = selectedNodes.find(
          (node) => node.id === drag.handleNodeId,
        );
        const next =
          // Snapping lines up slide-axis edges, which a rotated shape doesn't have.
          isSnapping && handleNode && handleNode.rotation === 0
            ? snapResize(
                getNodeRect(handleNode),
                drag.handle,
                dx,
                dy,
                getSnapTargets(drag.nodeIds),
                threshold,
                lockAspect,
              )
            : { dx, dy, guides: [] };
        setDragState({
          ...drag,
          dx: next.dx,
          dy: next.dy,
          lockAspect,
          guides: next.guides,
        });
      }
    }

    // Moves can outrun renders, so `state` may not have the last of them yet.
    function getLatestDragState(): InternalState {
      const latest = latestDragRef.current;
      return latest?.mode === state.mode ? latest : state;
    }

    function setDragState(next: InternalState): void {
      latestDragRef.current = next;
      setState(next);
    }

    function onPointerUp(event: React.PointerEvent<HTMLDivElement>): void {
      if (releaseTouch(event)) return;
      const isHeld = event.timeStamp - pressTimeRef.current >= TOUCH_HOLD_DELAY;
      // Lifting the finger after a long press leaves the menu it opened alone.
      const isHeldTouch = event.pointerType === "touch" && isHeld;
      if (event.pointerType === "touch" && !event.isPrimary) return;
      if (event.pointerType !== "mouse") {
        const tap = takeTap(event);
        if (tap) {
          commitTap(tap);
          return;
        }
      }
      const drag = getLatestDragState();
      latestDragRef.current = null;
      if (drag.mode === "draw") {
        const { tool, startX, startY, curX, curY } = drag;
        setDrawTool(null);
        setState({ mode: "idle" });
        const a = clientToSlide(startX, startY);
        const b = clientToSlide(curX, curY);
        const rect: Rect | null = isBandDrag(startX, startY, curX, curY)
          ? {
              x: Math.min(a.x, b.x),
              y: Math.min(a.y, b.y),
              w: Math.abs(a.x - b.x),
              h: Math.abs(a.y - b.y),
            }
          : null;
        runShortcut(() => insertDrawn(tool, rect, a));
        return;
      }
      if (drag.mode === "marquee") {
        const { startX, startY, curX, curY, baseIds, clickIds } = drag;
        if (!isBandDrag(startX, startY, curX, curY)) {
          // With modifiers held, a stray click keeps the selection being added to.
          const ids = clickIds ?? baseIds;
          setState(
            ids.length > 0
              ? { mode: "selected", nodeIds: ids }
              : { mode: "idle" },
          );
          return;
        }
        // PowerPoint selects shapes fully enclosed by the rubber band.
        const a = clientToSlide(startX, startY);
        const b = clientToSlide(curX, curY);
        const box: Rect = {
          x: Math.min(a.x, b.x),
          y: Math.min(a.y, b.y),
          w: Math.abs(a.x - b.x),
          h: Math.abs(a.y - b.y),
        };
        const contained = slide!.nodes
          .filter((node) => {
            const nodeRect = getNodeBounds(node);
            return (
              nodeRect.x >= box.x &&
              nodeRect.y >= box.y &&
              nodeRect.x + nodeRect.w <= box.x + box.w &&
              nodeRect.y + nodeRect.h <= box.y + box.h
            );
          })
          .map((node) => node.id);
        const nextIds = dropNested(mergeSelection(baseIds, contained));
        setState(
          nextIds.length > 0
            ? { mode: "selected", nodeIds: nextIds }
            : { mode: "idle" },
        );
      } else if (drag.mode === "move") {
        const {
          nodeIds,
          primaryId,
          dx,
          dy,
          moved,
          clickIds,
          wasSelected,
          duplicate,
        } = drag;

        if (moved && duplicate && selectedNodes.length > 0) {
          const operations = selectedNodes.map((node) => ({
            type: "duplicateNode" as const,
            slideId: slideId!,
            nodeId: node.id,
            offset: { x: dx, y: dy },
          }));
          setState({ mode: "selected", nodeIds });
          const copies = [...dragCopiesRef.current.values()];
          dragCopiesRef.current.clear();
          commitEdit(
            () =>
              store.edit(
                operations.length === 1
                  ? operations[0]
                  : { type: "batch", operations },
              ),
            () => {
              for (const copy of copies) copy.remove();
            },
            (result) => {
              selectCopies(result.createdNodeIds, isMultiSelect);
            },
          );
        } else if (moved && selectedNodes.length > 0) {
          const movingNodes = selectedNodes;
          setState({ mode: "selected", nodeIds });
          commitEdit(
            () =>
              store.edit(
                movingNodes.length === 1
                  ? {
                      type: "setNodeTransform",
                      slideId: slideId!,
                      nodeId: movingNodes[0].id,
                      position: {
                        x: movingNodes[0].position.x + dx,
                        y: movingNodes[0].position.y + dy,
                      },
                    }
                  : {
                      type: "batch",
                      operations: movingNodes.map((node) => ({
                        type: "setNodeTransform",
                        slideId: slideId!,
                        nodeId: node.id,
                        position: {
                          x: node.position.x + dx,
                          y: node.position.y + dy,
                        },
                      })),
                    },
              ),
            () => {
              for (const node of movingNodes) {
                offsetShape(node, getShapeElement(node.id), 0, 0);
              }
            },
            () => {
              for (const id of nodeIds) onNodeTransform?.(id);
            },
            (error) => {
              for (const id of nodeIds) onNodeTransform?.(id, error);
            },
          );
        } else {
          for (const node of selectedNodes) {
            offsetShape(node, getShapeElement(node.id), 0, 0);
          }

          // As in Google Slides, clicking the selected shape again edits its text,
          // and clicking a member of a multi-selection collapses the selection to it.
          if (isMultiSelect && isHeld && event.pointerType !== "mouse") {
            setState({ mode: "selected", nodeIds });
          } else if (clickIds) {
            setState(
              clickIds.length > 0
                ? { mode: "selected", nodeIds: clickIds }
                : { mode: "idle" },
            );
          } else if (wasSelected && !isHeldTouch && nodeHasText(primaryId)) {
            enterTextMode(primaryId, drag.startX, drag.startY);
          } else {
            const path = getHitPath(drag.startX, drag.startY);
            // As in PowerPoint, clicking a selected group again picks the shape inside.
            const childId =
              wasSelected && !isHeldTouch
                ? path[path.indexOf(primaryId) + 1]
                : undefined;
            setState({ mode: "selected", nodeIds: [childId ?? primaryId] });
          }
        }
      } else if (drag.mode === "rotate") {
        const { nodeIds, delta } = drag;
        const rotatingNodes = selectedNodes;
        setState({ mode: "selected", nodeIds });
        if (normalizeAngle(delta) === 0) {
          restoreRotation();
          return;
        }
        const operations = rotatingNodes.map((node) => ({
          type: "setNodeTransform" as const,
          slideId: slideId!,
          nodeId: node.id,
          rotation: normalizeAngle(node.rotation + delta),
        }));
        commitEdit(
          () =>
            store.edit(
              operations.length === 1
                ? operations[0]
                : { type: "batch", operations },
            ),
          restoreRotation,
          () => {
            for (const id of nodeIds) onNodeTransform?.(id);
          },
          (error) => {
            for (const id of nodeIds) onNodeTransform?.(id, error);
          },
        );
      } else if (drag.mode === "resize") {
        const { nodeIds, handleNodeId, handle, dx, dy, lockAspect } = drag;
        const resizingNodes = selectedNodes;
        const handleNode =
          resizingNodes.find((node) => node.id === handleNodeId) ?? null;
        setState({ mode: "selected", nodeIds });
        debugLog("resize pointerup", {
          nodeIds,
          handleNodeId,
          handle,
          dx,
          dy,
          lockAspect,
          nodeCount: resizingNodes.length,
          baseRect: handleNode ? getNodeRect(handleNode) : null,
        });
        if (handleNode && (dx !== 0 || dy !== 0)) {
          const rects = getResizedRects(
            resizingNodes,
            handleNode,
            handle,
            dx,
            dy,
            lockAspect,
          );
          const transforms = [...rects].map(([nodeId, rect]) => ({
            nodeId,
            rect,
          }));
          commitEdit(
            () =>
              store.edit(
                transforms.length === 1
                  ? {
                      type: "setNodeTransform",
                      slideId: slideId!,
                      nodeId: transforms[0].nodeId,
                      position: {
                        x: transforms[0].rect.x,
                        y: transforms[0].rect.y,
                      },
                      size: {
                        w: transforms[0].rect.w,
                        h: transforms[0].rect.h,
                      },
                    }
                  : {
                      type: "batch",
                      operations: transforms.map(({ nodeId: id, rect }) => ({
                        type: "setNodeTransform",
                        slideId: slideId!,
                        nodeId: id,
                        position: { x: rect.x, y: rect.y },
                        size: { w: rect.w, h: rect.h },
                      })),
                    },
              ),
            undefined,
            () => {
              for (const id of nodeIds) onNodeTransform?.(id);
            },
            (error) => {
              for (const id of nodeIds) onNodeTransform?.(id, error);
            },
          );
        }
      }
    }

    function onDoubleClick(event: React.MouseEvent<HTMLDivElement>): void {
      debugLog("double click", { isTextMode });
      if (isTextMode || isMultiSelect) return;
      const nodeId = getHitPath(event.clientX, event.clientY).at(-1);
      if (nodeId && nodeHasText(nodeId)) {
        enterTextMode(nodeId, event.clientX, event.clientY);
      }
    }

    // Native drag-and-drop of slide content cancels the pointer gestures.
    function onDragStart(event: React.DragEvent<HTMLDivElement>): void {
      debugLog("dragstart blocked", {
        target: (event.target as HTMLElement)?.tagName,
      });
      event.preventDefault();
    }

    function onPointerCancel(event: React.PointerEvent<HTMLDivElement>): void {
      if (releaseTouch(event)) return;
      if (event.pointerType === "touch" && !event.isPrimary) return;
      cancelDrag();
    }

    function cancelDrag(): void {
      latestDragRef.current = null;
      debugLog("pointercancel", { mode: state.mode });
      if (state.mode === "move") {
        for (const node of selectedNodes) {
          offsetShape(node, getShapeElement(node.id), 0, 0);
        }
        setState({ mode: "selected", nodeIds: state.nodeIds });
      } else if (state.mode === "resize") {
        setState({ mode: "selected", nodeIds: state.nodeIds });
      } else if (state.mode === "rotate") {
        restoreRotation();
        setState({ mode: "selected", nodeIds: state.nodeIds });
      } else if (state.mode === "draw") {
        setState({ mode: "idle" });
      } else if (state.mode === "marquee") {
        const { baseIds } = state;
        setState(
          baseIds.length > 0
            ? { mode: "selected", nodeIds: baseIds }
            : { mode: "idle" },
        );
      }
    }

    function nudge(nodes: SlideNode[], delta: NodePosition): void {
      if (nodes.length === 0) return;
      const ops = nodes.map((node) => ({
        type: "setNodeTransform" as const,
        slideId: slideId!,
        nodeId: node.id,
        position: {
          x: node.position.x + delta.x,
          y: node.position.y + delta.y,
        },
      }));
      commitEdit(
        () =>
          store.edit(
            ops.length === 1 ? ops[0] : { type: "batch", operations: ops },
          ),
        undefined,
        () => {
          for (const node of nodes) onNodeTransform?.(node.id);
        },
        (error) => {
          for (const node of nodes) onNodeTransform?.(node.id, error);
        },
      );
    }

    function runShortcut(action: () => Promise<void>): void {
      action().catch((err) => console.warn("[pptx] edit failed:", err));
    }

    async function deleteSelection(): Promise<void> {
      await deleteNodes(selectedNodesRef.current.map((n) => n.id));
    }

    async function cutNodes(
      nodeIds: string[],
      copied: Promise<NodeClipboard>,
    ): Promise<void> {
      const { omittedNodeIds } = await copied;
      if (store.getState().presentation !== presentation) return;
      const copiedIds = nodeIds.filter((id) => !omittedNodeIds.includes(id));
      await deleteNodes(copiedIds);
      if (
        copiedIds.length > 0 &&
        omittedNodeIds.length > 0 &&
        store.getActiveSlide()?.id === slideId
      )
        setState({ mode: "selected", nodeIds: omittedNodeIds });
    }

    async function deleteNodes(nodeIds: string[]): Promise<void> {
      if (nodeIds.length === 0 || !slideId) return;
      try {
        await store.edit(
          nodeIds.length === 1
            ? { type: "deleteNode", slideId, nodeId: nodeIds[0] }
            : {
                type: "batch",
                operations: nodeIds.map((nodeId) => ({
                  type: "deleteNode" as const,
                  slideId,
                  nodeId,
                })),
              },
        );
      } catch (error) {
        for (const nodeId of nodeIds) onNodeDelete?.(nodeId, error);
        throw error;
      }
      if (store.getActiveSlide()?.id === slideId) setState({ mode: "idle" });
      for (const nodeId of nodeIds) onNodeDelete?.(nodeId);
    }

    function getIsDeckClipboardEvent(event: ClipboardEvent): boolean {
      if (getIsNativeUndoTarget(event.target)) return false;
      return getIsPresentationEvent(
        event,
        rootContext?.current ?? rootRef.current,
      );
    }

    function copySelection(event: ClipboardEvent, cut: boolean): void {
      const nodes = selectedNodesRef.current;
      if (
        !presentation ||
        !slideId ||
        nodes.length === 0 ||
        !event.clipboardData
      )
        return;
      if (!getIsDeckClipboardEvent(event)) return;
      event.preventDefault();

      const nodeIds = nodes.map((node) => node.id);
      const copied = copyNodes(presentation, slideId, nodeIds);
      const token = stashNodes(presentation, slideId, copied);
      const text = nodes
        .flatMap((node) =>
          node.nodeType === "shape"
            ? ((node as ShapeNodeData).textBody?.paragraphs.map((paragraph) =>
                paragraph.runs.map((run) => run.text).join(""),
              ) ?? [])
            : [],
        )
        .join("\n");
      writeClipboardToken(event.clipboardData, token, text);
      if (cut) runShortcut(() => cutNodes(nodeIds, copied));
    }

    function pasteClipboard(event: ClipboardEvent): void {
      const data = event.clipboardData;
      if (!presentation || !slideId || !data || !getIsDeckClipboardEvent(event))
        return;
      const selectCreated = (result: EditResult) => {
        selectCopies(result.createdNodeIds, isMultiSelect);
        rootRef.current?.focus({ preventScroll: true });
      };

      const token = readClipboardToken(data);
      const stashed = token ? takeStash(token, presentation, slideId) : null;
      if (stashed) {
        event.preventDefault();
        commitEdit(async () => {
          const clipboard = await stashed.clipboard;
          if (clipboard.nodes.length === 0) return;
          const offset = { x: stashed.offset, y: stashed.offset };
          selectCreated(
            await store.edit({
              type: "pasteNodes",
              slideId,
              clipboard,
              offset,
            }),
          );
        });
        return;
      }

      const image = Array.from(data.files).find((file) =>
        PASTABLE_IMAGE_TYPES.has(file.type),
      );
      if (!image) return;
      event.preventDefault();
      commitEdit(
        async () =>
          store.edit({
            type: "addImage",
            slideId,
            data: new Uint8Array(await image.arrayBuffer()),
            contentType: image.type,
            name: image.name || undefined,
          }),
        undefined,
        selectCreated,
      );
    }

    // As with PowerPoint's Ctrl+D, copies land just above their originals.
    async function duplicateSelection(): Promise<void> {
      if (!slideId) return;
      const operations = selectedNodesRef.current.map((node) => ({
        type: "duplicateNode" as const,
        slideId,
        nodeId: node.id,
      }));
      if (operations.length === 0) return;
      const result = await store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      );
      selectCopies(result.createdNodeIds, isMultiSelect);
    }

    // Ending multi-select while the copies were being made keeps the slide clear.
    function selectCopies(
      nodeIds: string[] | undefined,
      wasMultiSelect: boolean,
    ): void {
      if (!nodeIds?.length) return;
      if (wasMultiSelect && !isMultiSelectRef.current) return;
      setState({ mode: "selected", nodeIds });
    }

    async function reorderSelection(order: NodeOrder): Promise<void> {
      if (!slide || !slideId) return;
      // Moving one at a time from the end they travel toward keeps the selected
      // nodes' order among themselves.
      const getIndex = (node: SlideNode) => getSiblings(node.id).indexOf(node);
      const stacked = [...selectedNodesRef.current].sort(
        (a, b) => getIndex(a) - getIndex(b),
      );
      if (order === "back" || order === "forward") stacked.reverse();
      const operations = stacked.map((node) => ({
        type: "reorderNode" as const,
        slideId,
        nodeId: node.id,
        order,
      }));
      if (operations.length === 0) return;
      await store.edit(
        operations.length === 1 ? operations[0] : { type: "batch", operations },
      );
    }

    async function groupSelection(): Promise<void> {
      const nodeIds = selectedNodesRef.current.map((node) => node.id);
      if (!slideId || nodeIds.length < 2) return;
      const { createdNodeIds } = await store.edit({
        type: "groupNodes",
        slideId,
        nodeIds,
      });
      if (createdNodeIds) selectNodes(createdNodeIds);
    }

    async function ungroupSelection(): Promise<void> {
      if (!presentation || !slideId) return;
      const nodeIds = selectedNodesRef.current.map((node) => node.id);
      const groupIds = nodeIds.filter((id) =>
        canUngroupNode(presentation, slideId, id),
      );
      if (groupIds.length === 0) return;
      const { createdNodeIds } = await store.edit({
        type: "batch",
        operations: groupIds.map((nodeId) => ({
          type: "ungroupNode",
          slideId,
          nodeId,
        })),
      });
      selectNodes([
        ...nodeIds.filter((id) => !groupIds.includes(id)),
        ...(createdNodeIds ?? []),
      ]);
    }

    function onKeyDown(event: React.KeyboardEvent<HTMLDivElement>): void {
      // Text mode keys go to the document listener.
      if (isTextMode) return;

      if (drawTool && event.key === "Escape") {
        event.preventDefault();
        setDrawTool(null);
        return;
      }
      if (isMultiSelect && event.key === "Escape") {
        event.preventDefault();
        setMultiSelect(false);
        return;
      }

      const mod = event.ctrlKey || event.metaKey;
      const key = event.key.toLowerCase();

      // PowerPoint: Tab and Shift+Tab move through the slide's shapes. Past the
      // last one, focus moves on as usual, so the keyboard is never trapped. In
      // multi-select it always moves on, keeping what's selected.
      if (
        event.key === "Tab" &&
        !isMultiSelect &&
        !mod &&
        !event.altKey &&
        slide &&
        slide.nodes.length > 0
      ) {
        const nodes =
          isSoloSelection && selectedParent
            ? getSiblings(selectedNodes[0].id)
            : slide.nodes;
        const step = event.shiftKey ? -1 : 1;
        const current = isSoloSelection ? nodes.indexOf(selectedNodes[0]) : -1;
        const next =
          current === -1
            ? event.shiftKey
              ? nodes.length - 1
              : 0
            : current + step;
        if (next < 0 || next >= nodes.length) {
          if (selectedParent) {
            event.preventDefault();
            setState({ mode: "selected", nodeIds: [selectedParent.id] });
          } else {
            setState({ mode: "idle" });
          }
          return;
        }
        event.preventDefault();
        setState({ mode: "selected", nodeIds: [nodes[next].id] });
        return;
      }

      if (mod && key === "a") {
        event.preventDefault();
        const allIds = slide!.nodes.map((n) => n.id);
        if (allIds.length > 0) setState({ mode: "selected", nodeIds: allIds });
        return;
      }

      if (selectedNodes.length === 0) return;

      if (mod && key === "d") {
        event.preventDefault();
        runShortcut(duplicateSelection);
        return;
      }

      if (mod && key === "g" && !event.altKey) {
        event.preventDefault();
        runShortcut(event.shiftKey ? ungroupSelection : groupSelection);
        return;
      }

      const list = LIST_KEYS[event.code];
      if (list && mod && event.shiftKey && !event.altKey) {
        event.preventDefault();
        toggleList(list);
        return;
      }

      // Ctrl/Cmd+] and [ step through the stack; with Shift, to the front or back.
      if (
        mod &&
        (event.code === "BracketRight" || event.code === "BracketLeft")
      ) {
        event.preventDefault();
        const up = event.code === "BracketRight";
        const order = event.shiftKey
          ? up
            ? "front"
            : "back"
          : up
            ? "forward"
            : "backward";
        runShortcut(() => reorderSelection(order));
        return;
      }

      if (
        (event.key === "F2" || event.key === "Enter") &&
        isSoloSelection &&
        nodeHasText(selectedNodes[0].id)
      ) {
        event.preventDefault();
        enterTextMode(selectedNodes[0].id);
        return;
      }

      if (event.key === "Enter" && isSoloSelection && presentation) {
        const [child] = getGroupChildren(
          presentation,
          slideId!,
          selectedNodes[0].id,
        );
        if (child) {
          event.preventDefault();
          setState({ mode: "selected", nodeIds: [child.id] });
          return;
        }
      }

      // PowerPoint starts text editing with the typed key as the first character.
      if (
        event.key.length === 1 &&
        !mod &&
        !event.altKey &&
        isSoloSelection &&
        nodeHasText(selectedNodes[0].id)
      ) {
        event.preventDefault();
        enterTextMode(selectedNodes[0].id, undefined, undefined, event.key);
        return;
      }

      if (event.key === "Escape") {
        setState(
          selectedParent
            ? { mode: "selected", nodeIds: [selectedParent.id] }
            : { mode: "idle" },
        );
        return;
      }
      if (event.key === "Delete" || event.key === "Backspace") {
        event.preventDefault();
        runShortcut(deleteSelection);
        return;
      }

      const step = event.shiftKey ? 10 : 1;
      const arrows: Record<string, NodePosition> = {
        ArrowLeft: { x: -step, y: 0 },
        ArrowRight: { x: step, y: 0 },
        ArrowUp: { x: 0, y: -step },
        ArrowDown: { x: 0, y: step },
      };
      const delta = arrows[event.key];
      if (delta) {
        event.preventDefault();
        nudge(selectedNodes, delta);
      }
    }

    // Stays below every hook so the hook count never changes between renders.
    if (!presentation?.sourcePackage || !slide || !slideId) return null;

    return renderElement(
      "div",
      { render },
      {
        state: publicState,
        ref: mergeRefs(rootRef, forwardedRef),
        props: [
          {
            role: "application",
            "aria-label": "Slide editor",
            "data-presentation-selection": "",
            "data-mode": mode,
            "data-multi-select": isMultiSelect ? "" : undefined,
            tabIndex: 0,
            onPointerDown,
            onPointerMove,
            onPointerUp,
            onPointerCancel,
            onDoubleClick,
            onKeyDown,
            onDragStart,
            children: (
              <>
                {/* The root extends into the pasteboard; this frame starts at the slide's corner. */}
                <div
                  ref={frameRef}
                  style={{
                    position: "absolute",
                    left: pasteboard.left * zoom,
                    top: pasteboard.top * zoom,
                    width: presentation.width * zoom,
                    height: presentation.height * zoom,
                    pointerEvents: "none",
                  }}
                >
                  {/* Under the parts, so the resize handles on the edges win. */}
                  {resizableTables.map((table) => (
                    <React.Fragment key={table.id}>
                      {renderTableBorders(table)}
                    </React.Fragment>
                  ))}
                  {tableNode && renderCellRange(tableNode)}
                  {selectedParent && (
                    <div
                      data-presentation-group-outline=""
                      style={{
                        position: "absolute",
                        left: selectedParent.position.x * zoom,
                        top: selectedParent.position.y * zoom,
                        width: selectedParent.size.w * zoom,
                        height: selectedParent.size.h * zoom,
                        transform: selectedParent.rotation
                          ? `rotate(${selectedParent.rotation}deg)`
                          : undefined,
                        outline:
                          "1px dashed var(--presentation-selection, #1a73e8)",
                      }}
                    />
                  )}
                  <SelectionPartsContext.Provider
                    value={{
                      state,
                      zoom,
                      selectedNodes,
                      resizeRects,
                      showResizeHandles: !isBanding && !isMultiSelect,
                      frameRef,
                      slideWidth: presentation.width,
                      slideHeight: presentation.height,
                      onHandlePointerDown,
                      onBorderPointerDown,
                      onRotatePointerDown,
                    }}
                  >
                    {children ?? DEFAULT_PARTS}
                  </SelectionPartsContext.Provider>
                </div>
                <div role="status" aria-live="polite" style={VISUALLY_HIDDEN}>
                  {announcement}
                </div>
              </>
            ),
            style: {
              position: "absolute",
              // Negative insets extend the event surface over the pasteboard.
              left: -pasteboard.left * zoom,
              top: -pasteboard.top * zoom,
              right: -pasteboard.right * zoom,
              bottom: -pasteboard.bottom * zoom,
              pointerEvents: isTextMode ? "none" : "auto",
              // A drag captures the pointer onto the overlay, so the handle's
              // cursor has to come along or it reverts mid-drag.
              cursor:
                drawTool || state.mode === "draw"
                  ? "crosshair"
                  : state.mode === "rotate"
                    ? ROTATE_CURSOR
                    : state.mode === "resize"
                      ? getHandleCursor(state.handle, handleNode?.rotation ?? 0)
                      : undefined,
              outline: "none",
              touchAction:
                drawTool || state.mode === "draw" || isMultiSelect
                  ? "none"
                  : "pan-x pan-y",
            },
          },
          selectionImplProps,
        ],
      },
    );
  },
);

export const Selection = React.forwardRef<HTMLDivElement, SelectionProps>(
  function Selection(
    { undoRedoShortcuts = false, onUndo, onRedo, ...selectionProps },
    forwardedRef,
  ) {
    const store = useStoreContext(SELECTION_NAME);
    const presentation = useStoreSelector(store, (s) => s.presentation, null);
    const slideId = useStoreSelector(store, (s) => s.activeSlideId, null);
    const rootRef = React.useContext(RootContext);

    const overlayRef = React.useRef<HTMLDivElement | null>(null);
    const shouldRefocusRef = React.useRef(false);

    const onUndoRef = useLatestRef(onUndo);
    const onRedoRef = useLatestRef(onRedo);

    const editable = presentation?.sourcePackage != null;

    const [deck, setDeck] = React.useState({ presentation, count: 0 });
    if (deck.presentation !== presentation)
      setDeck({ presentation, count: deck.count + 1 });

    // On the document rather than in SelectionImpl, so an undo that changes the
    // slide (and remounts it) still lands. Only keystrokes aimed at the
    // presentation count, so an app that owns Ctrl/Cmd+Z elsewhere keeps it.
    React.useEffect(() => {
      if (!editable || !undoRedoShortcuts) return;

      function onDocKeyDown(event: KeyboardEvent): void {
        const isUndo = getIsUndoEvent(event);
        if (!isUndo && !getIsRedoEvent(event)) return;
        const boundary =
          rootRef?.current ??
          overlayRef.current?.closest<HTMLElement>(
            "[data-presentation-slide]",
          ) ??
          null;
        if (!getIsPresentationEvent(event, boundary)) return;
        if (
          getIsNativeUndoTarget(event.target) &&
          !getSelectionChannel(store)
            .getController()
            ?.prepareTextHistory(event.target)
        ) {
          return;
        }

        if (isUndo) {
          event.preventDefault();
          store.undo().then(
            (success) => onUndoRef.current?.(success ? "success" : "empty"),
            (error) => onUndoRef.current?.("empty", error),
          );
        } else {
          event.preventDefault();
          store.redo().then(
            (success) => onRedoRef.current?.(success ? "success" : "empty"),
            (error) => onRedoRef.current?.("empty", error),
          );
        }
      }

      document.addEventListener("keydown", onDocKeyDown);
      return () => document.removeEventListener("keydown", onDocKeyDown);
    }, [editable, undoRedoShortcuts, store, rootRef, onUndoRef, onRedoRef]);

    React.useEffect(
      () =>
        store.on("slideChange", ({ reason }) => {
          const overlay = overlayRef.current;
          const { activeElement } = document;
          shouldRefocusRef.current =
            reason === "edit" &&
            activeElement instanceof HTMLElement &&
            (activeElement === overlay ||
              (activeElement.isContentEditable &&
                overlay
                  ?.closest("[data-presentation-slide]")
                  ?.contains(activeElement) === true));
        }),
      [store],
    );

    React.useLayoutEffect(() => {
      if (!shouldRefocusRef.current) return;
      shouldRefocusRef.current = false;
      overlayRef.current?.focus({ preventScroll: true });
    }, [slideId]);

    if (!slideId) return null;

    return (
      // Keyed by deck and slide: shape ids repeat across slides, and slide ids
      // across decks, so a remount keeps a stale selection off the new one.
      <SelectionImpl
        key={`${deck.count}:${slideId}`}
        ref={mergeRefs(overlayRef, forwardedRef)}
        {...selectionProps}
      />
    );
  },
);

const DEFAULT_PARTS = (
  <>
    <SelectionBox
      style={{
        // Centered on the edge, over the shape's own outline.
        outline: "2px solid var(--presentation-selection, #1a73e8)",
        outlineOffset: -1,
      }}
    >
      <ResizeHandle
        style={{
          width: 9,
          height: 9,
          background: "#fff",
          border: "1.5px solid var(--presentation-selection, #1a73e8)",
          borderRadius: 2,
        }}
      />
      <RotateHandle
        style={{
          width: 10,
          height: 10,
          background: "#fff",
          border: "1.5px solid var(--presentation-selection, #1a73e8)",
          borderRadius: "50%",
        }}
      />
    </SelectionBox>
    <SnapGuide
      style={{ background: "var(--presentation-snap-guide, #f43f5e)" }}
    />
    <Marquee
      style={{
        border: "1px solid var(--presentation-selection, #1a73e8)",
        background:
          "color-mix(in srgb, var(--presentation-selection, #1a73e8) 10%, transparent)",
      }}
    />
  </>
);

export namespace Selection {
  export type State = SelectionState;
  export type Props = SelectionProps;
}
