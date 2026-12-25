// @vitest-environment jsdom
/**
 * Runs under jsdom because happy-dom's XML parser drops namespaced attributes
 * like `r:id` on `p:sldId`, which slide-level edits need.
 */
import { act } from "@testing-library/react";
import { expect, it } from "vitest";

import type { UseSlideResult } from "../context";
import { useSlide } from "../context";
import { FIXTURE_SLIDE_COUNT } from "./minimal-pptx";
import { editableStore, withStore } from "./test-utils";

it("follows the active slide when slides move and go", async () => {
  const store = await editableStore();
  let slide!: UseSlideResult;
  // Any other store hook would re-render the probe on every edit.
  function Probe() {
    slide = useSlide();
    return null;
  }
  withStore(store, <Probe />);
  const [first, second] = store.getState().presentation!.slides;

  await act(() =>
    store.edit({
      type: "moveSlide",
      slideId: first.id,
      toIndex: FIXTURE_SLIDE_COUNT - 1,
    }),
  );
  expect(slide.slideId).toBe(first.id);
  expect(slide.index).toBe(FIXTURE_SLIDE_COUNT - 1);
  expect(slide.isFirst).toBe(false);
  expect(slide.isLast).toBe(true);

  await act(() => store.edit({ type: "deleteSlide", slideId: second.id }));
  expect(slide.slideId).toBe(first.id);
  expect(slide.index).toBe(FIXTURE_SLIDE_COUNT - 2);
  expect(slide.total).toBe(FIXTURE_SLIDE_COUNT - 1);
});
