import * as React from "react";

import type {
  AddShapeOperation,
  AddTableOperation,
  AddTextBoxOperation,
  NodeOrder,
  ParagraphStyle,
  SlideNode,
  TableCellAddress,
  TableCellRange,
  TableCellStyle,
  TextAutofit,
  TextBoxStyle,
  TextStyle,
  TextVerticalAlign,
} from "@diceui/pptx-core";
import {
  canGroupNodes,
  canUngroupNode,
  findSlideNode,
} from "@diceui/pptx-core";

import {
  useActiveSlide,
  useSlideRevision,
  useStoreContext,
  useStoreSelector,
} from "../context";
import type { Store } from "../store";
import type { SelectionState } from "./selection";
import type { ActiveTextStyle } from "./text-range";

/**
 * Marks editor UI that `Presentation.Controls` can't wrap, such as a context menu
 * around the slide, so pressing it keeps the selection and text editing.
 */
export const CONTROLS_ATTRIBUTE = "data-presentation-controls";

const controlsEvents = new WeakSet<Event>();

export function markControlsEvent(event: Event): void {
  controlsEvents.add(event);
}

export function getIsControlsTarget(target: EventTarget | null): boolean {
  const element =
    target instanceof Element
      ? target
      : target instanceof Node
        ? target.parentElement
        : null;
  return element?.closest(`[${CONTROLS_ATTRIBUTE}]`) != null;
}

export function getIsControlsEvent(event: Event): boolean {
  return controlsEvents.has(event) || getIsControlsTarget(event.target);
}

/** A row or column change at the table cell being edited. */
export type TableChange =
  | { type: "insertRow"; side: "above" | "below" }
  | { type: "insertColumn"; side: "left" | "right" }
  | { type: "deleteRow" }
  | { type: "deleteColumn" }
  | { type: "mergeCells" }
  | { type: "splitCell" };

/** What a click or drag on the slide places, once `startDrawing` arms it. */
export type DrawTool =
  | { type: "textBox" }
  | { type: "shape"; geometry: string };

export interface SelectionSnapshot {
  slideId: string | null;
  mode: SelectionState["mode"];
  nodeIds: string[];
  cell: TableCellAddress | null;
  cellRange: TableCellRange | null;
  textStyle: ActiveTextStyle | null;
  textBoxStyle: ActiveTextBoxStyle | null;
  drawTool: DrawTool | null;
  isMultiSelect: boolean;
}

/** How text sits in the selected shapes, as a toolbar shows it. */
export interface ActiveTextBoxStyle {
  /** Vertical alignment, or `null` when the selected shapes differ. */
  verticalAlign: TextVerticalAlign | null;
  /** How shape and text adapt to each other, or `null` when the selected shapes differ. */
  autofit: TextAutofit | null;
}

export interface SelectionController {
  // `focus` moves focus to the overlay, so typing starts the shapes' text.
  select: (nodeIds: string[], focus?: boolean) => void;
  editText: (nodeId: string, cell?: TableCellAddress) => void;
  startDrawing: (tool: DrawTool | null) => void;
  setMultiSelect: (enabled: boolean) => void;
  duplicate: () => Promise<void>;
  remove: () => Promise<void>;
  reorder: (order: NodeOrder) => Promise<void>;
  group: () => Promise<void>;
  ungroup: () => Promise<void>;
  setTextStyle: (style: TextStyle) => Promise<void>;
  setParagraphStyle: (style: ParagraphStyle) => Promise<void>;
  changeIndent: (step: 1 | -1) => Promise<void>;
  setTextBoxStyle: (style: TextBoxStyle) => Promise<void>;
  changeTable: (change: TableChange) => Promise<void>;
  setTableCellStyle: (style: TableCellStyle) => Promise<void>;
  prepareTextHistory: (target: EventTarget | null) => boolean;
  getSelectionRect: () => DOMRect | null;
  getOverlayElement: () => HTMLElement | null;
}

/** The selection's on-screen bounds, as a virtual element Floating UI, Base UI and Radix accept as an anchor. */
export interface SelectionAnchor {
  getBoundingClientRect: () => DOMRect;
  /** The overlay, so the anchor follows when an ancestor scrolls or resizes. */
  contextElement?: Element;
}

const IDLE_SNAPSHOT: SelectionSnapshot = {
  slideId: null,
  mode: "idle",
  nodeIds: [],
  cell: null,
  cellRange: null,
  textStyle: null,
  textBoxStyle: null,
  drawTool: null,
  isMultiSelect: false,
};

function getIsSameTextStyle(
  a: ActiveTextStyle | null,
  b: ActiveTextStyle | null,
): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (Object.keys(a) as (keyof ActiveTextStyle)[]).every(
    (key) => a[key] === b[key],
  );
}

function getIsSameSnapshot(
  a: SelectionSnapshot,
  b: SelectionSnapshot,
): boolean {
  return (
    a.slideId === b.slideId &&
    a.mode === b.mode &&
    a.isMultiSelect === b.isMultiSelect &&
    a.nodeIds.length === b.nodeIds.length &&
    a.nodeIds.every((id, index) => id === b.nodeIds[index]) &&
    a.cell?.row === b.cell?.row &&
    a.cell?.column === b.cell?.column &&
    a.cellRange?.start.row === b.cellRange?.start.row &&
    a.cellRange?.start.column === b.cellRange?.start.column &&
    a.cellRange?.end.row === b.cellRange?.end.row &&
    a.cellRange?.end.column === b.cellRange?.end.column &&
    getIsSameTextStyle(a.textStyle, b.textStyle) &&
    a.textBoxStyle?.verticalAlign === b.textBoxStyle?.verticalAlign &&
    a.textBoxStyle?.autofit === b.textBoxStyle?.autofit &&
    (a.textBoxStyle === null) === (b.textBoxStyle === null) &&
    a.drawTool?.type === b.drawTool?.type &&
    (a.drawTool?.type !== "shape" ||
      a.drawTool.geometry ===
        (b.drawTool as { geometry?: string } | null)?.geometry)
  );
}

export class SelectionChannel {
  private snapshot: SelectionSnapshot = IDLE_SNAPSHOT;
  private controller: SelectionController | null = null;
  private listeners = new Set<() => void>();

  getSnapshot = (): SelectionSnapshot => this.snapshot;

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  };

  publish(snapshot: SelectionSnapshot): void {
    if (getIsSameSnapshot(this.snapshot, snapshot)) return;
    this.snapshot = snapshot;
    for (const listener of this.listeners) listener();
  }

  register(controller: SelectionController): () => void {
    this.controller = controller;
    return () => {
      if (this.controller !== controller) return;
      this.controller = null;
      this.publish(IDLE_SNAPSHOT);
    };
  }

  getController(): SelectionController | null {
    return this.controller;
  }
}

const channels = new WeakMap<Store, SelectionChannel>();

export function getSelectionChannel(store: Store): SelectionChannel {
  let channel = channels.get(store);
  if (!channel) {
    channel = new SelectionChannel();
    channels.set(store, channel);
  }
  return channel;
}

export interface UseSelectionResult {
  /** Interaction mode of the selection overlay. */
  mode: SelectionState["mode"];

  /** Ids of every selected node, in selection order. In text mode, the edited node. */
  nodeIds: string[];

  /** The selected nodes, matching `nodeIds`. */
  nodes: SlideNode[];

  /** The table cell being edited, or `null` outside a table. */
  cell: TableCellAddress | null;

  /** Cells selected by dragging or Shift+clicking, as their top-left and bottom-right corners. */
  cellRange: TableCellRange | null;

  /** Formatting of the edited text in text mode, or of every selected shape's text, or `null` without text. */
  textStyle: ActiveTextStyle | null;

  /** Vertical alignment and autofit of the selected shapes, or `null` without a shape that holds text. */
  textBoxStyle: ActiveTextBoxStyle | null;

  /**
   * The selection's on-screen bounds for anchoring a floating toolbar, or `null` when
   * nothing is selected. A new object whenever the bounds may change, so a positioner re-measures.
   *
   * ```tsx
   * <Popover.Positioner anchor={anchor} side="top" sideOffset={8} />
   * ```
   */
  anchor: SelectionAnchor | null;

  /** Selects the given nodes on the active slide. Ends text editing. */
  select: (nodeIds: string[]) => void;

  /** Clears the selection. Ends text editing. */
  clear: () => void;

  /**
   * Starts editing a shape's text with the caret at the end, or a table's `cell` or first cell.
   * Works right after the edit that created the shape.
   */
  editText: (nodeId: string, cell?: TableCellAddress) => void;

  /** The armed draw tool, or `null`. */
  drawTool: DrawTool | null;

  /**
   * Arms a draw tool, so a click on the slide places a text box or shape at its default
   * size, or a drag draws it with Shift keeping it square. Escape or `null` disarms it.
   */
  startDrawing: (tool: DrawTool | null) => void;

  /** Whether the overlay is selecting several shapes, turned on with `setMultiSelect`. */
  isMultiSelect: boolean;

  /**
   * Starts or ends selecting several shapes without a keyboard: a tap adds or removes a
   * shape, a drag draws a selection box or moves the selected shapes, and two fingers scroll.
   * Ending it clears the selection, and so do Escape and a slide change.
   *
   * ```tsx
   * <button onClick={() => setMultiSelect(true)}>Select multiple</button>
   * ```
   */
  setMultiSelect: (enabled: boolean) => void;

  /** Duplicates the selected shapes, like Ctrl/Cmd+D, and selects the copies. */
  duplicate: () => Promise<void>;

  /** Deletes the selected shapes, like Delete. */
  remove: () => Promise<void>;

  /** Moves the selected shapes in the stacking order, keeping their order among themselves. */
  reorder: (order: NodeOrder) => Promise<void>;

  /** Whether `group` can group the selected shapes. Placeholders and tables can't be grouped. */
  canGroup: boolean;

  /** Groups the selected shapes, like Ctrl/Cmd+G, and selects the group. */
  group: () => Promise<void>;

  /** Whether a group is selected that `ungroup` can take apart. */
  canUngroup: boolean;

  /** Ungroups the selected groups, like Ctrl/Cmd+Shift+G, and selects the shapes that were inside. */
  ungroup: () => Promise<void>;

  /**
   * Adds a text box to the active slide, centered unless `position` is given,
   * and starts editing it. Resolves with the new node's id.
   */
  insertTextBox: (
    options?: Omit<AddTextBoxOperation, "type" | "slideId">,
  ) => Promise<string | undefined>;

  /**
   * Adds a preset shape such as `"rect"` to the active slide, centered unless `position`
   * is given, and selects it. Resolves with the new node's id.
   */
  insertShape: (
    geometry: string,
    options?: Omit<AddShapeOperation, "type" | "slideId" | "geometry">,
  ) => Promise<string | undefined>;

  /**
   * Adds a table to the active slide, centered unless `position` is given, and
   * starts editing its first cell. Resolves with the new node's id.
   */
  insertTable: (
    rows: number,
    columns: number,
    options?: Omit<AddTableOperation, "type" | "slideId" | "rows" | "columns">,
  ) => Promise<string | undefined>;

  /**
   * Inserts or deletes a row or column at the edited cell, merges `cellRange`, or splits a
   * merged cell. Deleting a table's last row or column deletes the table.
   *
   * ```tsx
   * <button onClick={() => void changeTable({ type: "insertRow", side: "below" })}>
   *   Insert row below
   * </button>
   * ```
   */
  changeTable: (change: TableChange) => Promise<void>;

  /**
   * Sets the fill, borders, or vertical alignment of the selected `cellRange`,
   * the cell being edited, or every cell of the selected tables.
   */
  setTableCellStyle: (style: TableCellStyle) => Promise<void>;

  /**
   * Formats the selected text or the word at the caret in text mode, otherwise all text
   * in the selected shapes, as one undo step. With a caret, `link` changes the link it is in,
   * and adds the address as text where there is no word.
   */
  setTextStyle: (style: TextStyle) => Promise<void>;

  /** Formats the paragraphs the text selection touches, or every paragraph in the selected shapes. */
  setParagraphStyle: (style: ParagraphStyle) => Promise<void>;

  /**
   * Moves the paragraphs `setParagraphStyle` would format one indent level in (`1`) or out
   * (`-1`), each from its own level, like Tab and Shift+Tab while editing text.
   */
  changeIndent: (step: 1 | -1) => Promise<void>;

  /** Sets the vertical alignment and autofit of the selected shapes. For table cells, use `setTableCellStyle`. */
  setTextBoxStyle: (style: TextBoxStyle) => Promise<void>;
}

function requireController(channel: SelectionChannel): SelectionController {
  const controller = channel.getController();
  if (!controller) {
    throw new Error("useSelection: no `Presentation.Selection` is mounted.");
  }
  return controller;
}

/**
 * Returns the editing overlay's selection and commands for it, anywhere under
 * `Presentation.Root`; wrap toolbars in `Presentation.Controls` to keep the selection.
 *
 * ```tsx
 * function BoldButton() {
 *   const { textStyle, setTextStyle } = useSelection();
 *   return (
 *     <button
 *       aria-pressed={textStyle?.bold ?? false}
 *       disabled={!textStyle}
 *       onClick={() => void setTextStyle({ bold: !textStyle?.bold })}
 *     >
 *       Bold
 *     </button>
 *   );
 * }
 * ```
 */
export function useSelection(): UseSelectionResult {
  const store = useStoreContext("useSelection");
  const channel = getSelectionChannel(store);
  const snapshot = React.useSyncExternalStore(
    channel.subscribe,
    channel.getSnapshot,
    () => IDLE_SNAPSHOT,
  );
  const slideId = useStoreSelector(store, (s) => s.activeSlideId, null);
  const presentation = useStoreSelector(store, (s) => s.presentation, null);
  const slide = useActiveSlide(store);
  // Edits mutate nodes in place; the revision is what tells the hook to re-read them.
  const revision = useSlideRevision(store, slideId);

  const nodeIds =
    snapshot.slideId === slideId ? snapshot.nodeIds : IDLE_SNAPSHOT.nodeIds;
  const nodes = React.useMemo(
    () =>
      presentation && slide
        ? nodeIds
            .map((id) => findSlideNode(presentation, slide.id, id)?.node)
            .filter((node): node is SlideNode => node !== undefined)
        : [],
    // oxlint-disable-next-line react-hooks/exhaustive-deps -- revision is the change signal for in-place edits
    [presentation, slide, nodeIds, revision],
  );
  const [canGroup, canUngroup] = React.useMemo(
    () =>
      presentation && slide
        ? [
            nodeIds.length > 1 &&
              canGroupNodes(presentation, slide.id, nodeIds),
            nodeIds.some((id) => canUngroupNode(presentation, slide.id, id)),
          ]
        : [false, false],
    // oxlint-disable-next-line react-hooks/exhaustive-deps -- revision is the change signal for in-place edits
    [presentation, slide, nodeIds, revision],
  );

  const mode = snapshot.slideId === slideId ? snapshot.mode : "idle";
  const anchor = React.useMemo<SelectionAnchor | null>(
    () =>
      nodeIds.length === 0
        ? null
        : {
            getBoundingClientRect: () =>
              channel.getController()?.getSelectionRect() ?? new DOMRect(),
            get contextElement() {
              return channel.getController()?.getOverlayElement() ?? undefined;
            },
          },
    // oxlint-disable-next-line react-hooks/exhaustive-deps -- mode and revision change the bounds without changing the ids
    [channel, nodeIds, mode, revision],
  );

  return {
    mode,
    anchor,
    nodeIds,
    nodes,
    cell: snapshot.slideId === slideId ? snapshot.cell : null,
    cellRange: snapshot.slideId === slideId ? snapshot.cellRange : null,
    textStyle: snapshot.slideId === slideId ? snapshot.textStyle : null,
    textBoxStyle: snapshot.slideId === slideId ? snapshot.textBoxStyle : null,
    drawTool: snapshot.slideId === slideId ? snapshot.drawTool : null,
    isMultiSelect: snapshot.slideId === slideId && snapshot.isMultiSelect,
    select: React.useCallback(
      (ids: string[]) => channel.getController()?.select(ids),
      [channel],
    ),
    clear: React.useCallback(
      () => channel.getController()?.select([]),
      [channel],
    ),
    editText: React.useCallback(
      (nodeId: string, cell?: TableCellAddress) =>
        channel.getController()?.editText(nodeId, cell),
      [channel],
    ),
    startDrawing: React.useCallback(
      (tool: DrawTool | null) => requireController(channel).startDrawing(tool),
      [channel],
    ),
    setMultiSelect: React.useCallback(
      (enabled: boolean) => requireController(channel).setMultiSelect(enabled),
      [channel],
    ),
    duplicate: React.useCallback(
      async () => requireController(channel).duplicate(),
      [channel],
    ),
    remove: React.useCallback(
      async () => requireController(channel).remove(),
      [channel],
    ),
    reorder: React.useCallback(
      async (order: NodeOrder) => requireController(channel).reorder(order),
      [channel],
    ),
    canGroup,
    group: React.useCallback(
      async () => requireController(channel).group(),
      [channel],
    ),
    canUngroup,
    ungroup: React.useCallback(
      async () => requireController(channel).ungroup(),
      [channel],
    ),
    insertTextBox: React.useCallback(
      async (options?: Omit<AddTextBoxOperation, "type" | "slideId">) => {
        const controller = requireController(channel);
        const activeSlideId = store.getState().activeSlideId;
        if (!activeSlideId) return undefined;
        const { createdNodeIds } = await store.edit({
          type: "addTextBox",
          slideId: activeSlideId,
          ...options,
        });
        const nodeId = createdNodeIds?.[0];
        if (nodeId) controller.editText(nodeId);
        return nodeId;
      },
      [channel, store],
    ),
    insertShape: React.useCallback(
      async (
        geometry: string,
        options?: Omit<AddShapeOperation, "type" | "slideId" | "geometry">,
      ) => {
        const controller = requireController(channel);
        const activeSlideId = store.getState().activeSlideId;
        if (!activeSlideId) return undefined;
        const { createdNodeIds } = await store.edit({
          type: "addShape",
          slideId: activeSlideId,
          geometry,
          ...options,
        });
        const nodeId = createdNodeIds?.[0];
        if (nodeId) controller.select([nodeId], true);
        return nodeId;
      },
      [channel, store],
    ),
    insertTable: React.useCallback(
      async (
        rows: number,
        columns: number,
        options?: Omit<
          AddTableOperation,
          "type" | "slideId" | "rows" | "columns"
        >,
      ) => {
        const controller = requireController(channel);
        const activeSlideId = store.getState().activeSlideId;
        if (!activeSlideId) return undefined;
        const { createdNodeIds } = await store.edit({
          type: "addTable",
          slideId: activeSlideId,
          rows,
          columns,
          ...options,
        });
        const nodeId = createdNodeIds?.[0];
        if (nodeId) controller.editText(nodeId);
        return nodeId;
      },
      [channel, store],
    ),
    changeTable: React.useCallback(
      async (change: TableChange) =>
        requireController(channel).changeTable(change),
      [channel],
    ),
    setTableCellStyle: React.useCallback(
      async (style: TableCellStyle) =>
        requireController(channel).setTableCellStyle(style),
      [channel],
    ),
    setTextStyle: React.useCallback(
      async (style: TextStyle) =>
        requireController(channel).setTextStyle(style),
      [channel],
    ),
    setParagraphStyle: React.useCallback(
      async (style: ParagraphStyle) =>
        requireController(channel).setParagraphStyle(style),
      [channel],
    ),
    changeIndent: React.useCallback(
      async (step: 1 | -1) => requireController(channel).changeIndent(step),
      [channel],
    ),
    setTextBoxStyle: React.useCallback(
      async (style: TextBoxStyle) =>
        requireController(channel).setTextBoxStyle(style),
      [channel],
    ),
  };
}
