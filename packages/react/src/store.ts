import type {
  EditOperation,
  EditResult,
  PptxSaveOptions,
  PresentationData,
  SlideData,
} from "@diceui/pptx-core";
import {
  applyEdit,
  buildPresentation,
  materializeSlide,
  readPptx,
  writePptx,
} from "@diceui/pptx-core";
import type { EmbeddedFontsHandle } from "@diceui/pptx-core/fonts";

import { DEFAULT_STORE_STATE } from "./constant";
import { clamp } from "./utils";

export const MIN_ZOOM = 0.1;
export const MAX_ZOOM = 4;
export const DEFAULT_ZOOM_STEP = 0.25;

const ABORT_ERROR = new DOMException(
  "Superseded by a newer load",
  "AbortError",
);

// Load-progress cost per byte, relative to unzipping one compressed input byte.
const READ_COST_PER_BYTE = 0.05;
const FONT_DECODE_COST_PER_BYTE = 20;

export interface SidePadding {
  top: number;
  right: number;
  bottom: number;
  left: number;
}

export type AutoFitPadding = number | Partial<SidePadding>;

interface HistoryEntry {
  id: number;
  op: EditOperation;
  result: EditResult;
  activeSlideId: string | null;
}

/** Accepted input formats for `store.load()` and the `file` prop. */
export type PreviewInput = ArrayBuffer | Uint8Array | Blob | File;

/**
 * Lifecycle status of the presentation viewer.
 *
 * - `"idle"`: no file loaded yet (initial state, or after `reset()`).
 * - `"loading"`: parsing is in progress; a deck already loaded stays until the new one is ready.
 * - `"ready"`: a presentation is loaded and slides are available.
 * - `"error"`: parsing failed with no deck to keep; inspect `PresentationState.error`.
 */
export type PresentationStatus = "idle" | "loading" | "ready" | "error";

/** Full snapshot of the presentation viewer state. */
export interface StoreState {
  /** Current lifecycle status. */
  status: PresentationStatus;

  /** Parsed presentation data, or `null` when none is loaded. */
  presentation: PresentationData | null;

  /**
   * Stable id of the active slide (`SlideData.id`), or `null` with no presentation
   * loaded. Unlike an index, it survives slides being reordered, inserted or deleted.
   */
  activeSlideId: string | null;

  /**
   * Current zoom level, where `1` equals 100%.
   *
   * @default 1
   */
  zoom: number;

  /**
   * Whether a mounted `Presentation.Viewport` refits the slide on every resize.
   * `setZoom`, `zoomIn` and `zoomOut` turn it off, and it survives `load()` and `reset()`.
   *
   * @default false
   */
  isAutoFit: boolean;

  /** Parse progress from `0` to `100` while `status` is `"loading"`. */
  progress: number;

  /**
   * Error produced by the last failed `load()` call, or `null`. A failed load keeps the
   * deck already loaded, so `status` can be `"ready"` while this is set.
   */
  error: Error | null;

  /**
   * Counter bumped on every edit, undo, or redo, and reset to `0` on `load()` and `reset()`.
   * Edits mutate `presentation` in place, so watch `revision` to react to content changes.
   */
  revision: number;
}

/**
 * What caused the active slide to change.
 *
 * - `"navigate"`: `goTo`, `goToIndex`, `next`, or `prev`.
 * - `"load"`: a presentation finished parsing and its start slide became active.
 * - `"edit"`: an edit, undo, or redo moved the active slide (e.g. the active
 *   slide was deleted, or an undo jumped to the slide it touched).
 * - `"reset"`: the viewer was cleared.
 */
export type SlideChangeReason = "navigate" | "load" | "edit" | "reset";

export interface SlideChangeEvent {
  /** Stable id of the now-active slide, or `null` when the viewer was cleared. */
  slideId: string | null;

  /** 0-based position of the now-active slide, or `-1` when there is none. */
  index: number;

  /** Stable id of the previously active slide, or `null` when there was none. */
  previousSlideId: string | null;

  /** What triggered the change. */
  reason: SlideChangeReason;
}

/** What produced an applied edit. */
export type EditSource = "edit" | "undo" | "redo";

export interface EditEvent {
  /** The operation that was applied, re-applied, or reverted. */
  operation: EditOperation;

  /** Result of applying it, including the slides it touched. */
  result: EditResult;

  /** Whether this came from `edit()`, `undo()`, or `redo()`. */
  source: EditSource;
}

export interface HistoryChangeEvent {
  /** Whether there is now an edit to undo. */
  canUndo: boolean;

  /** Whether there is now an edit to redo. */
  canRedo: boolean;

  /** Whether the deck has unsaved changes (see `store.isDirty`). */
  isDirty: boolean;
}

export interface StatusChangeEvent {
  /** The status the store just moved to. */
  status: PresentationStatus;

  /** The status it moved from. */
  previousStatus: PresentationStatus;
}

/** What produced a zoom change. */
export type ZoomChangeReason = "zoom" | "fit" | "load" | "reset";

export interface ZoomChangeEvent {
  /** The new zoom level, where `1` equals 100%. */
  zoom: number;

  /** The zoom level it changed from. */
  previousZoom: number;

  /** What triggered the change, where `"fit"` covers `fitTo()` and `Viewport autoFit` refits. */
  reason: ZoomChangeReason;
}

/** Payload delivered to each `store.on()` event. */
export interface StoreEventMap {
  slideChange: SlideChangeEvent;
  edit: EditEvent;
  historyChange: HistoryChangeEvent;
  statusChange: StatusChangeEvent;
  zoomChange: ZoomChangeEvent;
}

type StoreEventHandler<E extends keyof StoreEventMap> = (
  payload: StoreEventMap[E],
) => void;

/** Store returned by `useCreatePresentationStore` for controlled usage. */
export interface Store {
  /** Returns the current state snapshot. Non-reactive: use `subscribe` to watch for changes. */
  getState: () => StoreState;
  /**
   * Subscribes to state changes and returns an unsubscribe function.
   *
   * ```ts
   * const unsubscribe = store.subscribe(() => {
   *   console.log(store.getState().status);
   * });
   * // Later:
   * unsubscribe();
   * ```
   */
  subscribe: (listener: () => void) => () => void;

  /**
   * Listens for a store event, which carries what happened and why, and returns an
   * unsubscribe function. Handlers run after `subscribe` listeners, so `getState()` is current.
   *
   * ```ts
   * const unsubscribe = store.on("slideChange", ({ slideId, reason }) => {
   *   console.log("now on", slideId, "because of", reason);
   * });
   * ```
   */
  on: <E extends keyof StoreEventMap>(
    event: E,
    handler: StoreEventHandler<E>,
  ) => () => void;

  /**
   * Parses and displays a presentation file, resolving with its `PresentationData`.
   * The current deck and its edit history stay until the new file has parsed, and a failed
   * load keeps them. Rejects with an `"AbortError"` `DOMException`, safe to ignore, when a
   * newer `load()` supersedes it.
   *
   * ```ts
   * try {
   *   const presentation = await store.load(file);
   *   console.log("slides:", presentation.slides.length);
   * } catch (error) {
   *   if (error instanceof DOMException && error.name === "AbortError") return;
   *   console.error(error);
   * }
   * ```
   */
  load: (
    input: PreviewInput,
    options?: {
      /**
       * 0-based index of the slide to open, or a resolver called with the parsed slides.
       *
       * @default 0
       *
       * ```ts
       * // Static
       * store.load(file, { defaultSlideIndex: 2 });
       *
       * // Dynamic: last slide
       * store.load(file, { defaultSlideIndex: (slides) => slides.length - 1 });
       *
       * // Dynamic: by id
       * store.load(file, {
       *   defaultSlideIndex: (slides) => slides.findIndex(s => s.id === savedId),
       * });
       * ```
       */
      defaultSlideIndex?: number | ((slides: SlideData[]) => number);

      /** Zoom level to start at, where `1` equals 100%, overridden by a `Viewport autoFit`. */
      defaultZoom?: number;

      /**
       * When `true`, only the active slide is parsed up front and others on first render
       * or navigation, exposing empty `nodes` until then.
       *
       * @default true
       */
      lazySlides?: boolean;

      /**
       * When `true`, embedded fonts are registered before the store is `"ready"`, avoiding
       * font-swap layout shifts at the cost of a longer load.
       *
       * @default true
       */
      embedFonts?: boolean;

      /**
       * When `false`, the source package is kept so the deck can be edited with
       * `store.edit()` and saved with `store.save()`.
       *
       * @default true
       */
      readOnly?: boolean;
    },
  ) => Promise<PresentationData>;

  /**
   * Resets the viewer to its initial idle state and cancels any in-flight load.
   *
   * ```ts
   * store.reset();
   * ```
   */
  reset: () => void;

  /** Navigates to a slide by its stable id (`SlideData.id`), if it exists. */
  goTo: (slideId: string) => void;

  /** Navigates to a slide by its 0-based index, clamped to the valid range. */
  goToIndex: (index: number) => void;

  /** Navigates to the next slide. No-op when already on the last slide. */
  next: () => void;

  /** Navigates to the previous slide. No-op when already on the first slide. */
  prev: () => void;

  /**
   * Sets the zoom level, clamped to `[MIN_ZOOM, MAX_ZOOM]`, and turns auto-fit off.
   *
   * @default 1
   */
  setZoom: (zoom: number) => void;

  /**
   * Increases zoom by `step`. Turns auto-fit off.
   *
   * @default step 0.25
   */
  zoomIn: (step?: number) => void;

  /**
   * Decreases zoom by `step`. Turns auto-fit off.
   *
   * @default step 0.25
   */
  zoomOut: (step?: number) => void;

  /**
   * Turns auto-fit on or off; while on, a mounted `Presentation.Viewport` refits the
   * slide on every resize. A `Viewport autoFit` turns it on at mount.
   *
   * ```ts
   * store.setAutoFit(true); // "Fit"
   * store.setZoom(1.5); // releases it again
   * ```
   */
  setAutoFit: (isAutoFit: boolean) => void;

  /**
   * Sets zoom once to the largest level that fits the slide in the container; use
   * `setAutoFit(true)` to keep refitting on resize.
   *
   * ```ts
   * store.fitTo(containerWidth, containerHeight, 32);
   * ```
   */
  fitTo: (
    containerWidth: number,
    containerHeight: number,
    padding?: AutoFitPadding,
  ) => void;

  /** Returns the 0-based index of a slide by its stable id in constant time, or `-1` if not found. */
  getSlideIndex: (slideId: string) => number;

  /** Returns the 0-based index of the active slide, or `-1` when none is active. */
  getActiveSlideIndex: () => number;

  /** Returns the active `SlideData`, or `null` when none is active. */
  getActiveSlide: () => PresentationData["slides"][number] | null;

  /** Returns `true` when there is a next slide to navigate to. */
  canGoNext: () => boolean;

  /** Returns `true` when there is a previous slide to navigate to. */
  canGoPrev: () => boolean;

  /**
   * Applies an edit operation to a deck loaded with `{ readOnly: false }` and pushes
   * it onto the undo stack, clearing the redo stack.
   *
   * ```ts
   * await store.edit({
   *   type: "setTextRun",
   *   slideId, nodeId: "2",
   *   paragraphIndex: 0, runIndex: 0,
   *   text: "Hello",
   * });
   * ```
   */
  edit: (op: EditOperation) => Promise<EditResult>;

  /**
   * Reverts the most recent edit, after any edit still in flight. Resolves
   * `false` when the undo stack is empty.
   */
  undo: () => Promise<boolean>;

  /** Re-applies the most recently undone edit. Resolves `false` when the redo stack is empty. */
  redo: () => Promise<boolean>;

  /** Returns `true` when there is an edit to undo. */
  canUndo: () => boolean;

  /** Returns `true` when there is an edit to redo. */
  canRedo: () => boolean;

  /**
   * Returns `true` when the deck has edits not yet written by `save()`; undoing back to
   * the last save clears it. It keeps reporting the current deck while another one loads.
   *
   * ```ts
   * window.addEventListener("beforeunload", (event) => {
   *   if (store.isDirty()) event.preventDefault();
   * });
   * ```
   */
  isDirty: () => boolean;

  /**
   * Serializes the presentation to a .pptx archive, after any edit still in flight;
   * requires `{ readOnly: false }`.
   */
  save: (options?: PptxSaveOptions) => Promise<Uint8Array>;

  /** Returns a slide's render revision, bumped whenever an edit, undo, or redo affects it. */
  getSlideRevision: (slideId: string) => number;

  /** Returns a slide's content revision, which unlike `getSlideRevision` skips edits that only move or turn a shape. */
  getSlideContentRevision: (slideId: string) => number;
}

async function normalizeInput(input: PreviewInput): Promise<ArrayBuffer> {
  if (input instanceof ArrayBuffer) return input;

  if (input instanceof Uint8Array) {
    const buffer = input.buffer;
    if (
      buffer instanceof ArrayBuffer &&
      input.byteOffset === 0 &&
      input.byteLength === buffer.byteLength
    ) {
      return buffer;
    }
    return input.slice().buffer as ArrayBuffer;
  }

  if (input instanceof Blob) return input.arrayBuffer();

  throw new Error("Unsupported input type.");
}

function normalizePadding(
  padding: AutoFitPadding | undefined = 0,
): SidePadding {
  if (typeof padding === "number") {
    return { top: padding, right: padding, bottom: padding, left: padding };
  }

  return {
    top: padding?.top ?? 0,
    right: padding?.right ?? 0,
    bottom: padding?.bottom ?? 0,
    left: padding?.left ?? 0,
  };
}

export function createStore(): Store {
  let state: StoreState = { ...DEFAULT_STORE_STATE };
  const listeners = new Set<() => void>();
  const eventListeners: {
    [E in keyof StoreEventMap]: Set<StoreEventHandler<E>>;
  } = {
    slideChange: new Set(),
    edit: new Set(),
    historyChange: new Set(),
    statusChange: new Set(),
    zoomChange: new Set(),
  };
  let loadGeneration = 0;
  // Bumped whenever the deck in `state` is replaced, so work started on an older deck can tell.
  let deckGeneration = 0;
  let embeddedFonts: EmbeddedFontsHandle | undefined;
  // Fonts of a load still in flight, disposed as soon as another load or a reset supersedes it.
  let loadingFonts: EmbeddedFontsHandle | undefined;

  // Zoom is written from several paths, so each records its reason here for `emitStateEvents`.
  let zoomChangeReason: ZoomChangeReason = "zoom";

  let slideIndexById = new Map<string, number>();

  let undoStack: HistoryEntry[] = [];
  let redoStack: HistoryEntry[] = [];
  let nextHistoryEntryId = 1;
  // Id of the undo entry on top at the last save, `0` for an empty stack.
  let savedEntryId = 0;
  let slideRevisionById = new Map<string, number>();
  let slideContentRevisionById = new Map<string, number>();

  function rebuildSlideIndex(presentation: PresentationData | null): void {
    slideIndexById = new Map();
    if (!presentation) return;
    presentation.slides.forEach((slide, index) => {
      slideIndexById.set(slide.id, index);
    });
  }

  function emit(): void {
    for (const listener of listeners) listener();
  }

  function setState(
    update:
      | Partial<StoreState>
      | ((current: StoreState) => Partial<StoreState>),
  ): void {
    const patch = typeof update === "function" ? update(state) : update;
    const previous = state;
    state = { ...state, ...patch };
    if ("presentation" in patch) rebuildSlideIndex(state.presentation);
    emit();
    emitStateEvents(previous);
  }

  function replaceState(nextState: StoreState): void {
    const previous = state;
    state = nextState;
    rebuildSlideIndex(nextState.presentation);
    emit();
    emitStateEvents(previous);
  }

  // Only events derivable from two snapshots belong here; ones carrying a reason
  // or operation are emitted where the mutation happens.
  function emitStateEvents(previous: StoreState): void {
    if (state.status !== previous.status) {
      emitEvent("statusChange", {
        status: state.status,
        previousStatus: previous.status,
      });
    }
    if (state.zoom !== previous.zoom) {
      emitEvent("zoomChange", {
        zoom: state.zoom,
        previousZoom: previous.zoom,
        reason: zoomChangeReason,
      });
    }
  }

  function getState(): StoreState {
    return state;
  }

  function subscribe(listener: () => void): () => void {
    listeners.add(listener);
    return () => listeners.delete(listener);
  }

  function on<E extends keyof StoreEventMap>(
    event: E,
    handler: StoreEventHandler<E>,
  ): () => void {
    const handlers = eventListeners[event] as Set<StoreEventHandler<E>>;
    handlers.add(handler);
    return () => {
      handlers.delete(handler);
    };
  }

  function emitEvent<E extends keyof StoreEventMap>(
    event: E,
    payload: StoreEventMap[E],
  ): void {
    for (const handler of eventListeners[event] as Set<StoreEventHandler<E>>)
      handler(payload);
  }

  function emitSlideChange(
    previousSlideId: string | null,
    reason: SlideChangeReason,
  ): void {
    const slideId = state.activeSlideId;
    if (slideId === previousSlideId) return;
    emitEvent("slideChange", {
      slideId,
      index: slideId ? getSlideIndex(slideId) : -1,
      previousSlideId,
      reason,
    });
  }

  function historySnapshot(): HistoryChangeEvent {
    return { canUndo: canUndo(), canRedo: canRedo(), isDirty: isDirty() };
  }

  function emitHistoryChange(previous: HistoryChangeEvent): void {
    const next = historySnapshot();
    if (
      next.canUndo === previous.canUndo &&
      next.canRedo === previous.canRedo &&
      next.isDirty === previous.isDirty
    ) {
      return;
    }
    emitEvent("historyChange", next);
  }

  async function load(
    input: PreviewInput,
    options?: {
      defaultSlideIndex?: number | ((slides: SlideData[]) => number);
      defaultZoom?: number;
      lazySlides?: boolean;
      embedFonts?: boolean;
      readOnly?: boolean;
    },
  ): Promise<PresentationData> {
    loadGeneration += 1;
    const gen = loadGeneration;
    loadingFonts?.dispose();
    loadingFonts = undefined;

    // The current deck and its history stay until the new one is ready, so a slow
    // or failed load can't take unsaved work with it.
    setState({ status: "loading", progress: 0, error: null });

    // The budget grows once font bytes are known, so progress only ever moves forward.
    const inputBytes = Math.max(
      1,
      input instanceof Blob ? input.size : input.byteLength,
    );
    const readUnits = inputBytes * READ_COST_PER_BYTE;
    const zipUnits = inputBytes;

    let workDone = 0;
    let workTotal = readUnits + zipUnits;
    let reportedProgress = 0;
    const reportProgress = (): void => {
      if (gen !== loadGeneration) return;
      // Only the ready state reports 100.
      const pct = Math.min(99, Math.floor((workDone / workTotal) * 100));
      if (pct > reportedProgress) {
        reportedProgress = pct;
        setState({ progress: pct });
      }
    };

    try {
      const buffer = await normalizeInput(input);
      if (gen !== loadGeneration) throw ABORT_ERROR;
      workDone = readUnits;
      reportProgress();

      const files = await readPptx(buffer, {
        lazyMedia: true,
        keepSourcePackage: options?.readOnly === false,
        onProgress: (done, total) => {
          workDone = readUnits + zipUnits * (done / total);
          reportProgress();
        },
      });
      if (gen !== loadGeneration) throw ABORT_ERROR;
      workDone = readUnits + zipUnits;
      reportProgress();

      const presentation = buildPresentation(files, {
        lazySlides: options?.lazySlides ?? true,
      });
      if (gen !== loadGeneration) throw ABORT_ERROR;

      const defaultSlideIndex = options?.defaultSlideIndex;
      const requestedIndex =
        typeof defaultSlideIndex === "function"
          ? defaultSlideIndex(presentation.slides)
          : (defaultSlideIndex ?? 0);
      const startIndex = clamp(
        requestedIndex,
        0,
        presentation.slides.length - 1,
      );
      const startSlide = presentation.slides[startIndex];

      // Priority font detection needs the raw XML, which materialization
      // clears in lazy mode.
      const startSlideXml = startSlide?.sourceXml;

      // The active slide's nodes must be reliable the moment the store
      // reports "ready", even in lazy mode.
      if (startSlide) materializeSlide(presentation, startSlide);

      // All fonts are awaited while still loading so none swaps in after slides show.
      if (options?.embedFonts !== false && presentation.embeddedFonts?.length) {
        const { findPriorityTypefaces, loadEmbeddedFonts } =
          await import("@diceui/pptx-core/fonts");
        if (gen !== loadGeneration) throw ABORT_ERROR;

        // The fonts map can alias one part under two paths.
        let fontBytes = 0;
        for (const part of new Set(presentation.fonts.values())) {
          fontBytes += part.byteLength;
        }
        const fontUnits = fontBytes * FONT_DECODE_COST_PER_BYTE;
        const fontBaseUnits = workDone;
        workTotal += fontUnits;

        const priorityTypefaces = findPriorityTypefaces(presentation, [
          startSlideXml,
        ]);
        const fonts = loadEmbeddedFonts(presentation, {
          priorityTypefaces,
          // Decks share family names, so these would restyle the one still on screen.
          autoRegister: false,
          onProgress: (done, total) => {
            workDone = fontBaseUnits + fontUnits * (done / total);
            reportProgress();
          },
        });
        loadingFonts = fonts;
        await fonts.complete;
        if (gen !== loadGeneration) throw ABORT_ERROR;
      }

      const previousSlideId = state.activeSlideId;
      const previousHistory = historySnapshot();
      embeddedFonts?.dispose();
      loadingFonts?.register();
      embeddedFonts = loadingFonts;
      loadingFonts = undefined;
      clearEditHistory();

      const defaultZoom = options?.defaultZoom;
      zoomChangeReason = "load";
      // `isAutoFit` describes the viewport, which outlives the deck.
      replaceState({
        status: "ready",
        presentation,
        activeSlideId: startSlide?.id ?? null,
        zoom:
          defaultZoom !== undefined && Number.isFinite(defaultZoom)
            ? clamp(defaultZoom, MIN_ZOOM, MAX_ZOOM)
            : 1,
        isAutoFit: state.isAutoFit,
        progress: 100,
        error: null,
        revision: 0,
      });
      emitSlideChange(previousSlideId, "load");
      emitHistoryChange(previousHistory);

      return presentation;
    } catch (error) {
      if (gen === loadGeneration) {
        loadingFonts?.dispose();
        loadingFonts = undefined;
      }
      if (error instanceof DOMException && error.name === "AbortError")
        throw error;
      if (gen !== loadGeneration) throw ABORT_ERROR;
      const typedError =
        error instanceof Error ? error : new Error(String(error));
      setState(
        state.presentation
          ? { status: "ready", progress: 100, error: typedError }
          : { status: "error", error: typedError },
      );
      throw typedError;
    }
  }

  function getSlideIndex(slideId: string): number {
    return slideIndexById.get(slideId) ?? -1;
  }

  function getActiveSlideIndex(): number {
    const { activeSlideId } = state;
    if (!activeSlideId) return -1;
    return slideIndexById.get(activeSlideId) ?? -1;
  }

  function getActiveSlide(): PresentationData["slides"][number] | null {
    const { presentation } = state;
    if (!presentation) return null;
    const index = getActiveSlideIndex();
    return presentation.slides[index] ?? null;
  }

  function goTo(slideId: string): void {
    const { presentation } = state;
    if (!presentation) return;
    const previousSlideId = state.activeSlideId;
    if (previousSlideId === slideId) return;
    const index = slideIndexById.get(slideId);
    if (index === undefined) return;

    // Subscribers must see the target's nodes in lazy mode.
    const target = presentation.slides[index];
    if (target) materializeSlide(presentation, target);

    setState({ activeSlideId: slideId });
    emitSlideChange(previousSlideId, "navigate");
  }

  function goToIndex(index: number): void {
    const { presentation } = state;
    if (!presentation || presentation.slides.length === 0) return;
    const clamped = clamp(index, 0, presentation.slides.length - 1);
    const slideId = presentation.slides[clamped]?.id;
    if (slideId) goTo(slideId);
  }

  function next(): void {
    const index = getActiveSlideIndex();
    if (index === -1) return;
    goToIndex(index + 1);
  }

  function prev(): void {
    const index = getActiveSlideIndex();
    if (index === -1) return;
    goToIndex(index - 1);
  }

  function canGoNext(): boolean {
    const { presentation } = state;
    if (!presentation) return false;
    const index = getActiveSlideIndex();
    return index >= 0 && index < presentation.slides.length - 1;
  }

  function canGoPrev(): boolean {
    return getActiveSlideIndex() > 0;
  }

  // `isAutoFit` is written with the level so releasing it notifies only once.
  function applyZoom(
    zoom: number,
    reason: ZoomChangeReason,
    isAutoFit = state.isAutoFit,
  ): void {
    if (!Number.isFinite(zoom)) return;
    const clamped = clamp(zoom, MIN_ZOOM, MAX_ZOOM);
    if (Object.is(clamped, state.zoom) && isAutoFit === state.isAutoFit) return;
    zoomChangeReason = reason;
    setState({ zoom: clamped, isAutoFit });
  }

  function setZoom(zoom: number): void {
    applyZoom(zoom, "zoom", false);
  }

  function zoomIn(step = DEFAULT_ZOOM_STEP): void {
    applyZoom(state.zoom + step, "zoom", false);
  }

  function zoomOut(step = DEFAULT_ZOOM_STEP): void {
    applyZoom(state.zoom - step, "zoom", false);
  }

  function setAutoFit(isAutoFit: boolean): void {
    if (state.isAutoFit === isAutoFit) return;
    setState({ isAutoFit });
  }

  function fitTo(
    containerWidth: number,
    containerHeight: number,
    padding: AutoFitPadding = 0,
  ): void {
    const { presentation } = state;
    if (!presentation) return;
    const { top, right, bottom, left } = normalizePadding(padding);
    const availW = containerWidth - left - right;
    const availH = containerHeight - top - bottom;
    if (availW <= 0 || availH <= 0) return;
    applyZoom(
      Math.min(availW / presentation.width, availH / presentation.height),
      "fit",
    );
  }

  function reset(): void {
    loadGeneration += 1;
    const previousSlideId = state.activeSlideId;
    const previousHistory = historySnapshot();
    embeddedFonts?.dispose();
    embeddedFonts = undefined;
    loadingFonts?.dispose();
    loadingFonts = undefined;
    clearEditHistory();
    zoomChangeReason = "reset";
    replaceState({ ...DEFAULT_STORE_STATE, isAutoFit: state.isAutoFit });
    emitSlideChange(previousSlideId, "reset");
    emitHistoryChange(previousHistory);
  }

  function clearEditHistory(): void {
    deckGeneration += 1;
    undoStack = [];
    redoStack = [];
    savedEntryId = 0;
    slideRevisionById = new Map();
    slideContentRevisionById = new Map();
  }

  function topHistoryEntryId(): number {
    return undoStack.at(-1)?.id ?? 0;
  }

  // Redo keeps an entry's id and a new edit never reuses one, so once an edit replaces
  // the saved entry, no undo or redo makes the deck clean again.
  function isDirty(): boolean {
    return topHistoryEntryId() !== savedEntryId;
  }

  function getSlideRevision(slideId: string): number {
    return slideRevisionById.get(slideId) ?? 0;
  }

  function getSlideContentRevision(slideId: string): number {
    return slideContentRevisionById.get(slideId) ?? 0;
  }

  function isTransformOnly(op: EditOperation): boolean {
    // A resize can fit the text again, views patched in place don't flip, and moving a shape
    // inside a group can change the group's size.
    if (op.type === "setNodeTransform")
      return (
        !op.size &&
        op.flipH === undefined &&
        op.flipV === undefined &&
        Boolean(
          state.presentation?.slides
            .find((slide) => slide.id === op.slideId)
            ?.nodes.some((node) => node.id === op.nodeId),
        )
      );
    if (op.type === "batch") return op.operations.every(isTransformOnly);
    return false;
  }

  function commitEdit(
    affectedSlideIds: string[],
    prevActiveIndex: number,
    navigateToFirstAffected = false,
    transformOnly = false,
    fallbackSlideId: string | null = null,
  ): void {
    const { presentation } = state;
    if (!presentation) return;

    const previousSlideId = state.activeSlideId;

    for (const slideId of affectedSlideIds) {
      slideRevisionById.set(slideId, getSlideRevision(slideId) + 1);
      if (!transformOnly) {
        slideContentRevisionById.set(
          slideId,
          getSlideContentRevision(slideId) + 1,
        );
      }
    }
    rebuildSlideIndex(presentation);

    let activeSlideId = state.activeSlideId;
    const activeGone =
      activeSlideId !== null && !slideIndexById.has(activeSlideId);
    if (activeGone || activeSlideId === null) {
      const fallbackIndex = clamp(
        prevActiveIndex,
        0,
        presentation.slides.length - 1,
      );
      activeSlideId =
        fallbackSlideId !== null && slideIndexById.has(fallbackSlideId)
          ? fallbackSlideId
          : (presentation.slides[fallbackIndex]?.id ?? null);
    }
    // Undo and redo jump to the slide they touched, as PowerPoint does.
    if (navigateToFirstAffected) {
      const [target] = affectedSlideIds;
      if (target !== undefined && slideIndexById.has(target))
        activeSlideId = target;
    }
    const activeSlide = activeSlideId
      ? presentation.slides[slideIndexById.get(activeSlideId) ?? -1]
      : undefined;
    if (activeSlide) materializeSlide(presentation, activeSlide);

    setState({ activeSlideId, revision: state.revision + 1 });
    emitSlideChange(previousSlideId, "edit");
  }

  // Edits rewrite shared parts like relationships across awaits, so they run one at a time.
  let editQueue: Promise<unknown> = Promise.resolve();

  // A task asked for on one deck is dropped if another deck has replaced it by the time it runs.
  function enqueue<T>(task: () => Promise<T>): Promise<T> {
    const generation = deckGeneration;
    const runTask = () =>
      generation === deckGeneration ? task() : Promise.reject(ABORT_ERROR);
    const run = editQueue.then(runTask, runTask);
    editQueue = run.catch(() => {
      // A failed edit rejects its own caller; the queue only needs to keep going.
    });
    return run;
  }

  function edit(op: EditOperation): Promise<EditResult> {
    return enqueue(() => applyQueuedEdit(op));
  }

  async function applyQueuedEdit(op: EditOperation): Promise<EditResult> {
    const { presentation, status } = state;
    if (presentation && status === "loading") {
      throw new Error(
        "PresentationStore.edit: another presentation is loading.",
      );
    }
    if (!presentation || status !== "ready") {
      throw new Error("PresentationStore.edit: no presentation is loaded.");
    }
    if (!presentation.sourcePackage) {
      throw new Error(
        "PresentationStore.edit: presentation was loaded read-only; pass { readOnly: false } to load().",
      );
    }

    const generation = deckGeneration;
    const prevActiveIndex = getActiveSlideIndex();
    const activeSlideId = state.activeSlideId;
    const result = await applyEdit(presentation, op);
    // The edit changed a deck that has since been replaced.
    if (generation !== deckGeneration) throw ABORT_ERROR;

    const previousHistory = historySnapshot();
    undoStack.push({ id: nextHistoryEntryId++, op, result, activeSlideId });
    redoStack = [];
    commitEdit(
      result.affectedSlideIds,
      prevActiveIndex,
      false,
      isTransformOnly(op),
    );
    emitEvent("edit", { operation: op, result, source: "edit" });
    emitHistoryChange(previousHistory);
    return result;
  }

  function undo(): Promise<boolean> {
    return enqueue(async () => applyQueuedUndo());
  }

  function applyQueuedUndo(): boolean {
    const previousHistory = historySnapshot();
    const entry = undoStack.pop();
    if (!entry) return false;
    const prevActiveIndex = getActiveSlideIndex();
    entry.result.undo();
    redoStack.push(entry);
    // Undoing a duplicate removes the created slide, so its views need invalidating.
    const affected = entry.result.createdSlideId
      ? [...entry.result.affectedSlideIds, entry.result.createdSlideId]
      : entry.result.affectedSlideIds;
    commitEdit(
      affected,
      prevActiveIndex,
      true,
      isTransformOnly(entry.op),
      entry.activeSlideId,
    );
    emitEvent("edit", {
      operation: entry.op,
      result: entry.result,
      source: "undo",
    });
    emitHistoryChange(previousHistory);
    return true;
  }

  function redo(): Promise<boolean> {
    return enqueue(applyQueuedRedo);
  }

  async function applyQueuedRedo(): Promise<boolean> {
    const entry = redoStack.pop();
    if (!entry) return false;
    const { presentation } = state;
    if (!presentation) return false;

    const generation = deckGeneration;
    const prevActiveIndex = getActiveSlideIndex();
    const result = await applyEdit(presentation, entry.op);
    if (generation !== deckGeneration) throw ABORT_ERROR;

    const previousHistory = historySnapshot();
    undoStack.push({ ...entry, result });
    commitEdit(
      result.affectedSlideIds,
      prevActiveIndex,
      true,
      isTransformOnly(entry.op),
    );
    emitEvent("edit", { operation: entry.op, result, source: "redo" });
    emitHistoryChange(previousHistory);
    return true;
  }

  function canUndo(): boolean {
    return undoStack.length > 0;
  }

  function canRedo(): boolean {
    return redoStack.length > 0;
  }

  async function save(options?: PptxSaveOptions): Promise<Uint8Array> {
    const generation = deckGeneration;
    await editQueue;
    if (generation !== deckGeneration) throw ABORT_ERROR;
    const { presentation } = state;
    if (!presentation) {
      throw new Error("PresentationStore.save: no presentation is loaded.");
    }
    if (!presentation.sourcePackage) {
      throw new Error(
        "PresentationStore.save: presentation was loaded read-only; pass { readOnly: false } to load().",
      );
    }
    // `writePptx` reads every part before its first await, so the bytes match the
    // history as it is now, not when the archive is done.
    const savePoint = topHistoryEntryId();
    const bytes = await writePptx(presentation, options);
    if (generation === deckGeneration) {
      const previousHistory = historySnapshot();
      savedEntryId = savePoint;
      emitHistoryChange(previousHistory);
    }
    return bytes;
  }

  return {
    getState,
    subscribe,
    on,
    load,
    reset,
    goTo,
    goToIndex,
    next,
    prev,
    setZoom,
    zoomIn,
    zoomOut,
    setAutoFit,
    fitTo,
    getSlideIndex,
    getActiveSlideIndex,
    getActiveSlide,
    canGoNext,
    canGoPrev,
    edit,
    undo,
    redo,
    canUndo,
    canRedo,
    isDirty,
    save,
    getSlideRevision,
    getSlideContentRevision,
  };
}
