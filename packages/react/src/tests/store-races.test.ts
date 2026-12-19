// @vitest-environment jsdom
/**
 * Runs under jsdom because happy-dom's XML parser drops namespaced attributes
 * like `r:id` on `p:sldId`, which slide-level edits need.
 */
import type { ShapeNodeData, SlideData } from "@diceui/pptx-core";
import { buildPresentation, readPptx } from "@diceui/pptx-core";
import { beforeAll, describe, expect, it } from "vitest";

import type { HistoryChangeEvent, Store } from "../store";
import { buildMinimalPptx, FIXTURE_SLIDE_COUNT } from "./minimal-pptx";
import { editableStore } from "./test-utils";

let otherDeck: ArrayBuffer;

beforeAll(async () => {
  otherDeck = await buildMinimalPptx(2);
});

const DAMAGED = new TextEncoder().encode("not a zip").buffer;

function firstText(slides: SlideData[] | undefined): string | undefined {
  const shape = slides?.[0]?.nodes.find((n) => n.nodeType === "shape") as
    | ShapeNodeData
    | undefined;
  return shape?.textBody?.paragraphs[0]?.runs[0]?.text;
}

function shownText(store: Store): string | undefined {
  return firstText(store.getState().presentation?.slides);
}

function setText(store: Store, text: string) {
  const slideId = store.getState().presentation!.slides[0].id;
  return store.edit({
    type: "setTextRun",
    slideId,
    nodeId: "2",
    paragraphIndex: 0,
    runIndex: 0,
    text,
  });
}

async function savedText(bytes: Uint8Array): Promise<string | undefined> {
  const files = await readPptx(bytes.slice().buffer as ArrayBuffer);
  return firstText(buildPresentation(files, { lazySlides: false }).slides);
}

// Lets an edit queued just before get past its checks and into core.
async function letQueuedEditStart(): Promise<void> {
  await Promise.resolve();
  await Promise.resolve();
}

function history(store: Store) {
  return {
    canUndo: store.canUndo(),
    canRedo: store.canRedo(),
    isDirty: store.isDirty(),
  };
}

describe("opening a deck while one is loaded", () => {
  it("keeps the deck and its unsaved history while the new file loads", async () => {
    const store = await editableStore();
    await setText(store, "Unsaved");
    const deck = store.getState().presentation;
    const events: HistoryChangeEvent[] = [];
    store.on("historyChange", (event) => events.push(event));

    const loading = store.load(otherDeck, {
      readOnly: false,
      embedFonts: false,
    });

    expect(store.getState().status).toBe("loading");
    expect(store.getState().presentation).toBe(deck);
    expect(history(store)).toEqual({
      canUndo: true,
      canRedo: false,
      isDirty: true,
    });
    expect(events).toEqual([]);
    await expect(setText(store, "During load")).rejects.toThrow(/loading/);

    await loading;
    expect(store.getState().presentation!.slides).toHaveLength(2);
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
    expect(events).toEqual([
      { canUndo: false, canRedo: false, isDirty: false },
    ]);
  });

  it("keeps the deck, its history and its unsaved marker when the open fails", async () => {
    const store = await editableStore();
    await setText(store, "Unsaved");
    const deck = store.getState().presentation;
    const events: HistoryChangeEvent[] = [];
    store.on("historyChange", (event) => events.push(event));

    await expect(
      store.load(DAMAGED, { readOnly: false, embedFonts: false }),
    ).rejects.toThrow();

    const state = store.getState();
    expect(state.status).toBe("ready");
    expect(state.presentation).toBe(deck);
    expect(state.error).toBeInstanceOf(Error);
    expect(state.presentation!.slides).toHaveLength(FIXTURE_SLIDE_COUNT);
    expect(shownText(store)).toBe("Unsaved");
    expect(history(store)).toEqual({
      canUndo: true,
      canRedo: false,
      isDirty: true,
    });
    expect(events).toEqual([]);

    await expect(store.undo()).resolves.toBe(true);
    expect(shownText(store)).toBe("Slide 1");
    expect(store.isDirty()).toBe(false);
  });

  it("still edits the kept deck after a failed open", async () => {
    const store = await editableStore();
    await store
      .load(DAMAGED, { readOnly: false, embedFonts: false })
      .catch(() => {});

    await setText(store, "After failed open");
    expect(shownText(store)).toBe("After failed open");
    expect(store.isDirty()).toBe(true);
  });
});

describe("opening a deck while an edit on the last one runs", () => {
  it("starts the new deck with no undo history and no unsaved marker", async () => {
    const store = await editableStore();
    // Lands on the last deck while the new one loads, or is dropped after.
    const adding = store.edit({ type: "addSlide" }).catch(() => {});
    await letQueuedEditStart();
    await store.load(otherDeck, { readOnly: false, embedFonts: false });
    await adding;

    expect(store.getState().presentation!.slides).toHaveLength(2);
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
    expect(store.getState().revision).toBe(0);
  });

  it("drops edits still queued behind it instead of applying them to the new deck", async () => {
    const store = await editableStore();
    const first = store.edit({ type: "addSlide" }).catch(() => {});
    const second = store.edit({ type: "addSlide" });
    const undoing = store.undo();
    await letQueuedEditStart();
    await store.load(otherDeck, { readOnly: false, embedFonts: false });
    await first;

    await expect(second).rejects.toMatchObject({ name: "AbortError" });
    await expect(undoing).rejects.toMatchObject({ name: "AbortError" });
    expect(store.getState().presentation!.slides).toHaveLength(2);
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
  });

  it("leaves nothing for undo to revert on the new deck", async () => {
    const store = await editableStore();
    const adding = store.edit({ type: "addSlide" }).catch(() => {});
    await letQueuedEditStart();
    await store.load(otherDeck, { readOnly: false, embedFonts: false });
    await adding;

    await expect(store.undo()).resolves.toBe(false);
    expect(store.getState().presentation!.slides).toHaveLength(2);
  });

  it("starts the new deck with no history when a redo was running", async () => {
    const store = await editableStore();
    await store.edit({ type: "addSlide" });
    await store.undo();
    const redoing = store.redo().catch(() => {});
    await letQueuedEditStart();
    await store.load(otherDeck, { readOnly: false, embedFonts: false });
    await redoing;

    expect(store.getState().presentation!.slides).toHaveLength(2);
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
  });

  it("keeps an edit that lands while the new file is still loading", async () => {
    const store = await editableStore();
    const editing = setText(store, "Landed during load");
    await letQueuedEditStart();
    const loading = store.load(DAMAGED, {
      readOnly: false,
      embedFonts: false,
    });
    await editing;
    await loading.catch(() => {});

    expect(shownText(store)).toBe("Landed during load");
    expect(history(store)).toEqual({
      canUndo: true,
      canRedo: false,
      isDirty: true,
    });
  });
});

describe("resetting while an edit runs", () => {
  it("drops the edit and leaves the idle store with no undo history", async () => {
    const store = await editableStore();
    const adding = store.edit({ type: "addSlide" });
    await letQueuedEditStart();
    store.reset();

    await expect(adding).rejects.toMatchObject({ name: "AbortError" });
    expect(store.getState().status).toBe("idle");
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
  });

  it("drops a redo and leaves the idle store with no undo history", async () => {
    const store = await editableStore();
    await store.edit({ type: "addSlide" });
    await store.undo();
    const redoing = store.redo();
    await letQueuedEditStart();
    store.reset();

    await expect(redoing).rejects.toMatchObject({ name: "AbortError" });
    expect(history(store)).toEqual({
      canUndo: false,
      canRedo: false,
      isDirty: false,
    });
  });
});

describe("exporting while editing", () => {
  it("keeps the unsaved marker for an edit that lands during export", async () => {
    const store = await editableStore();
    const exporting = store.save();
    const editing = setText(store, "Typed during export");
    const [bytes] = await Promise.all([exporting, editing]);

    expect(await savedText(bytes)).toBe("Slide 1");
    expect(shownText(store)).toBe("Typed during export");
    expect(store.isDirty()).toBe(true);
  });

  it("keeps the unsaved marker for an undo that lands during export", async () => {
    const store = await editableStore();
    await setText(store, "Edited");
    const exporting = store.save();
    const undoing = store.undo();
    const [bytes] = await Promise.all([exporting, undoing]);

    expect(await savedText(bytes)).toBe("Edited");
    expect(shownText(store)).toBe("Slide 1");
    expect(store.isDirty()).toBe(true);
  });

  it("keeps the unsaved marker when an undo and a new edit land during export", async () => {
    const store = await editableStore();
    await setText(store, "Exported");
    const exporting = store.save();
    void store.undo();
    const editing = setText(store, "Replaced during export");
    const [bytes] = await Promise.all([exporting, editing]);

    expect(await savedText(bytes)).toBe("Exported");
    expect(store.isDirty()).toBe(true);
    await store.undo();
    await store.redo();
    expect(store.isDirty()).toBe(true);
  });

  it("exports edits queued before the export started", async () => {
    const store = await editableStore();
    const editing = setText(store, "Queued before export");
    const bytes = await store.save();
    await editing;

    expect(await savedText(bytes)).toBe("Queued before export");
    expect(store.isDirty()).toBe(false);
  });

  it("is clean again after undo and redo back to the exported state", async () => {
    const store = await editableStore();
    await setText(store, "Exported");
    await store.save();
    await store.undo();
    expect(store.isDirty()).toBe(true);
    await store.redo();
    expect(store.isDirty()).toBe(false);
  });

  it("drops an export asked for before another deck opened", async () => {
    const store = await editableStore();
    const editing = store.edit({ type: "addSlide" }).catch(() => {});
    const exporting = store.save();
    await letQueuedEditStart();
    store.reset();
    await editing;

    await expect(exporting).rejects.toMatchObject({ name: "AbortError" });
  });

  it("doesn't mark a deck opened during the export as saved", async () => {
    const store = await editableStore();
    await setText(store, "Old deck");
    const exporting = store.save();
    await store.load(otherDeck, { readOnly: false, embedFonts: false });
    await setText(store, "New deck edit");
    await exporting;

    expect(shownText(store)).toBe("New deck edit");
    expect(store.isDirty()).toBe(true);
  });
});
