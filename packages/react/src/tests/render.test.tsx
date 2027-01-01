import * as React from "react";

import { render, screen } from "@testing-library/react";
import { describe, expect, it, vi } from "vitest";

import { mergeProps, mergeRefs, renderElement } from "../render";

describe("mergeProps", () => {
  it("joins className and shallow-merges style", () => {
    const merged = mergeProps(
      { className: "a", style: { color: "red", margin: 1 } },
      { className: "b", style: { color: "blue" } },
    );
    expect(merged.className).toBe("a b");
    expect(merged.style).toEqual({ color: "blue", margin: 1 });
  });

  it("chains on* handlers, a then b", () => {
    const order: string[] = [];
    const merged = mergeProps(
      { onClick: () => order.push("a") },
      { onClick: () => order.push("b") },
    );
    (merged.onClick as () => void)();
    expect(order).toEqual(["a", "b"]);
  });

  it("lets b overwrite other keys", () => {
    expect(mergeProps({ id: "a", role: "status" }, { id: "b" })).toEqual({
      id: "b",
      role: "status",
    });
  });
});

describe("mergeRefs", () => {
  it("writes through to object and callback refs", () => {
    const objectRef = React.createRef<HTMLDivElement>();
    const callback = vi.fn();
    const node = document.createElement("div");

    mergeRefs(objectRef, callback, null, undefined)(node);

    expect(objectRef.current).toBe(node);
    expect(callback).toHaveBeenCalledWith(node);
  });

  it("runs a callback ref's cleanup instead of calling it with null", () => {
    const objectRef = React.createRef<HTMLDivElement>();
    const cleanup = vi.fn();
    const withCleanup = vi.fn(() => cleanup);
    const withoutCleanup = vi.fn();
    const { unmount } = render(
      <div ref={mergeRefs(objectRef, withCleanup, withoutCleanup)} />,
    );
    const node = objectRef.current;

    unmount();
    expect(cleanup).toHaveBeenCalledOnce();
    expect(withCleanup.mock.calls).toEqual([[node]]);
    expect(withoutCleanup.mock.calls).toEqual([[node], [null]]);
    expect(objectRef.current).toBeNull();
  });

  it("returns the same callback for the same refs", () => {
    const objectRef = React.createRef<HTMLDivElement>();
    const callback = vi.fn();

    expect(mergeRefs(objectRef, callback)).toBe(
      mergeRefs(objectRef, null, callback),
    );
    expect(mergeRefs(objectRef, callback)).not.toBe(
      mergeRefs(callback, objectRef),
    );
    expect(mergeRefs(objectRef, callback)).not.toBe(mergeRefs(objectRef));
  });
});

describe("renderElement", () => {
  it("renders the default tag with composed props", () => {
    render(
      renderElement(
        "div",
        {},
        { state: {}, props: { role: "status", children: "idle" } },
      ),
    );
    expect(screen.getByRole("status").textContent).toBe("idle");
  });

  it("calls a function render with composed props and state", () => {
    render(
      renderElement(
        "div",
        {
          render: (props, state: { progress: number }) => (
            <span {...props}>at {state.progress}%</span>
          ),
        },
        { state: { progress: 40 }, props: { role: "status" } },
      ),
    );
    expect(screen.getByRole("status").textContent).toBe("at 40%");
  });

  it("clones a ReactElement render and lets its props win", () => {
    render(
      renderElement(
        "div",
        { render: <section data-slot="custom">replaced</section> },
        { state: {}, props: { "data-slot": "default", role: "region" } },
      ),
    );
    const element = screen.getByRole("region");
    expect(element.tagName).toBe("SECTION");
    expect(element.getAttribute("data-slot")).toBe("custom");
    expect(element.textContent).toBe("replaced");
  });

  it("composes className and style from componentProps on top of params", () => {
    render(
      renderElement(
        "div",
        { className: "user", style: { color: "blue" } },
        {
          state: {},
          props: {
            className: "internal",
            style: { color: "red", margin: 4 },
            children: "x",
          },
        },
      ),
    );
    const element = screen.getByText("x");
    expect(element.className).toBe("internal user");
    expect(element.style.color).toBe("blue");
    expect(element.style.margin).toBe("4px");
  });

  it("skips undefined entries when merging a props array", () => {
    render(
      renderElement(
        "div",
        {},
        {
          state: {},
          props: [{ role: "note" }, undefined, { children: "kept" }],
        },
      ),
    );
    expect(screen.getByRole("note").textContent).toBe("kept");
  });

  it("merges param refs with a render element's ref", () => {
    const paramRef = React.createRef<HTMLButtonElement>();
    const renderRef = React.createRef<HTMLButtonElement>();

    render(
      renderElement(
        "button",
        { render: <button type="button" ref={renderRef} /> },
        { state: {}, ref: paramRef, props: { children: "Go" } },
      ),
    );

    const node = screen.getByRole("button");
    expect(paramRef.current).toBe(node);
    expect(renderRef.current).toBe(node);
  });

  it("keeps the ref of a render element that holds it beside its props", () => {
    const renderRef = React.createRef<HTMLElement>();
    const paramRef = React.createRef<HTMLElement>();
    // React 18 isn't installed, so a React 19 element is reshaped its way.
    const legacyElement: React.ReactElement = Object.defineProperties(
      {} as React.ReactElement,
      {
        ...Object.getOwnPropertyDescriptors(<section />),
        ref: { value: renderRef },
      },
    );

    function Part() {
      return renderElement(
        "div",
        { render: legacyElement },
        { state: {}, ref: paramRef, props: {} },
      );
    }
    render(<Part />);

    expect(renderRef.current?.tagName).toBe("SECTION");
    expect(paramRef.current).toBe(renderRef.current);
  });

  it.each([
    ["18.3.1", ""],
    ["19.0.0", true],
  ])("passes `inert` the way React %s reads it", async (version, expected) => {
    vi.resetModules();
    vi.doMock("react", async (importOriginal) => ({
      ...(await importOriginal<typeof React>()),
      version,
    }));
    try {
      const { renderElement } = await import("../render");
      const element = renderElement(
        "div",
        {},
        { state: {}, props: { inert: true } },
      );
      expect(element.props).toHaveProperty("inert", expected);
    } finally {
      vi.doUnmock("react");
      vi.resetModules();
    }
  });

  it("keeps refs attached across re-renders", () => {
    const objectRef = React.createRef<HTMLDivElement>();
    const merged = vi.fn();
    const lone = vi.fn();

    function Parts({ label }: { label: string }) {
      return (
        <>
          {renderElement(
            "div",
            {},
            { state: {}, ref: [objectRef, merged], props: { children: label } },
          )}
          {renderElement(
            "span",
            {},
            { state: {}, ref: lone, props: { children: label } },
          )}
        </>
      );
    }

    const { rerender } = render(<Parts label="a" />);
    rerender(<Parts label="b" />);

    expect(screen.getAllByText("b")).toHaveLength(2);
    expect(merged).toHaveBeenCalledTimes(1);
    expect(lone).toHaveBeenCalledTimes(1);
    expect(objectRef.current?.textContent).toBe("b");
  });

  it("warns when a function render looks like a component", () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});

    function LooksLikeComponent(props: React.HTMLAttributes<HTMLDivElement>) {
      return <div {...props} />;
    }

    render(
      renderElement(
        "div",
        { render: LooksLikeComponent },
        { state: {}, props: { children: "x" } },
      ),
    );
    expect(warn).toHaveBeenCalledOnce();
    expect(String(warn.mock.calls[0]?.[0])).toContain("LooksLikeComponent");

    warn.mockClear();
    render(
      renderElement(
        "div",
        {
          render: function renderSpan(
            props: React.HTMLAttributes<HTMLSpanElement>,
          ) {
            return <span {...props} />;
          },
        },
        { state: {}, props: { children: "ok" } },
      ),
    );
    expect(warn).not.toHaveBeenCalled();
    warn.mockRestore();
  });
});
