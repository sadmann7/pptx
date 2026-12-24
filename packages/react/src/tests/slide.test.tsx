import * as React from "react";

import { act, screen, waitFor } from "@testing-library/react";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { Presentation } from "../index";
import { createStore } from "../store";
import {
  editableStore,
  loadedStore,
  loadFixture,
  withStore,
} from "./test-utils";

describe("Presentation.Slide", () => {
  it("mounts the wrapper with data-status and renders slide content when ready", async () => {
    const store = await loadedStore();
    const { container } = withStore(
      store,
      <Presentation.Slide data-testid="slide" />,
    );

    const wrapper = screen.getByTestId("slide");
    expect(wrapper.getAttribute("data-status")).toBe("ready");
    await waitFor(() => {
      expect(
        container.querySelector(
          "[data-slide-root], svg, .pptx-slide, div div div",
        ),
      ).not.toBeNull();
    });
  });

  it("keeps the wrapper mounted with data-status=idle before load", () => {
    const store = createStore();
    withStore(store, <Presentation.Slide data-testid="slide" />);
    expect(screen.getByTestId("slide").getAttribute("data-status")).toBe(
      "idle",
    );
  });

  it("shows a revised deck whose shapes have the same ids and sizes", async () => {
    const store = await editableStore();
    withStore(store, <Presentation.Slide data-testid="slide" />);
    const wrapper = screen.getByTestId("slide");
    expect(wrapper.textContent).toContain("Slide 1");

    const zip = await JSZip.loadAsync(await loadFixture());
    const path = "ppt/slides/slide1.xml";
    const xml = await zip.file(path)!.async("string");
    zip.file(path, xml.replace("Slide 1<", "Revised<"));
    const revised = await zip.generateAsync({ type: "arraybuffer" });
    await act(() =>
      store.load(revised, { readOnly: false, embedFonts: false }),
    );

    expect(wrapper.textContent).toContain("Revised");
    expect(wrapper.textContent).not.toContain("Slide 1");
  });

  it("moves a shape without rendering the slide again, through undo and redo", async () => {
    const store = await editableStore();
    withStore(store, <Presentation.Slide data-testid="slide" />);
    const getShape = () =>
      screen
        .getByTestId("slide")
        .querySelector<HTMLElement>('[data-pptx-node-id="2"]')!;
    const shape = getShape();
    const left = shape.style.left;

    await act(() =>
      store.edit({
        type: "setNodeTransform",
        slideId: store.getState().activeSlideId!,
        nodeId: "2",
        position: { x: 300, y: 40 },
      }),
    );
    expect(getShape()).toBe(shape);
    expect(shape.style.left).toBe("300px");

    await act(() => store.undo());
    expect(getShape()).toBe(shape);
    expect(shape.style.left).toBe(left);
    await act(() => store.redo());
    expect(getShape()).toBe(shape);
    expect(shape.style.left).toBe("300px");
  });
});
