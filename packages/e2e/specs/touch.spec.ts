/**
 * A finger pans the slide and only moves what it selected first. The browser
 * decides between the two, so the swipes are real touches, which only
 * Chromium's protocol can send.
 */
import { expect, test, type CDPSession, type Page } from "@playwright/test";

const DECK = "geometry-of-attention-cartesian.pptx";

test.use({ hasTouch: true, viewport: { width: 390, height: 600 } });

interface Point {
  x: number;
  y: number;
}

async function open(page: Page, path = `/editing.html?file=${DECK}`) {
  await page.goto(path);
  await page.waitForFunction(
    () => window.__editingReady === true || window.__renderError !== undefined,
  );
  expect(await page.evaluate(() => window.__renderError)).toBeUndefined();
  const overlay = page.locator("[data-presentation-selection]");
  await expect(overlay).toHaveAttribute("data-mode", "idle");
  return overlay;
}

async function swipe(
  client: CDPSession,
  from: Point,
  by: Point,
): Promise<void> {
  const steps = 10;
  await client.send("Input.dispatchTouchEvent", {
    type: "touchStart",
    touchPoints: [{ x: from.x, y: from.y }],
  });
  for (let step = 1; step <= steps; step++) {
    await client.send("Input.dispatchTouchEvent", {
      type: "touchMove",
      touchPoints: [
        {
          x: from.x + (by.x * step) / steps,
          y: from.y + (by.y * step) / steps,
        },
      ],
    });
  }
  await client.send("Input.dispatchTouchEvent", {
    type: "touchEnd",
    touchPoints: [],
  });
}

// The first shape with text and a point of it the viewport shows, not covered by another shape.
function findShape(page: Page, nodeType = "shape") {
  return page.evaluate((type) => {
    const overlay = document.querySelector("[data-presentation-selection]")!;
    for (const node of window.__editStore!.getActiveSlide()!.nodes) {
      if (node.nodeType !== type) continue;
      // Thumbnails render the same node ids.
      const rect = document
        .querySelector("[data-presentation-slide]")!
        .querySelector(`[data-pptx-node-id="${CSS.escape(node.id)}"]`)!
        .getBoundingClientRect();
      const x = (Math.max(rect.left, 40) + Math.min(rect.right, 340)) / 2;
      const y = (Math.max(rect.top, 180) + Math.min(rect.bottom, 560)) / 2;
      const hit = document
        .elementsFromPoint(x, y)
        .find((element) => !overlay.contains(element))
        ?.closest("[data-pptx-node-id]");
      if (hit?.getAttribute("data-pptx-node-id") === node.id)
        return { id: node.id, x, y };
    }
    throw new Error(`No ${type} in view`);
  }, nodeType);
}

function findOtherShape(page: Page, editedId: string) {
  return page.evaluate((excludedId) => {
    for (let y = 180; y < 560; y += 10) {
      for (let x = 300; x > 220; x -= 10) {
        const id = document
          .elementFromPoint(x, y)
          ?.closest("[data-pptx-node-id]")
          ?.getAttribute("data-pptx-node-id");
        if (id && id !== excludedId) return { id, x, y };
      }
    }
    throw new Error("No other shape in view");
  }, editedId);
}

function readDeck(page: Page) {
  return page.evaluate(() => {
    const store = window.__editStore!;
    return {
      isDirty: store.isDirty(),
      positions: store
        .getActiveSlide()!
        .nodes.map((node) => [node.id, node.position.x, node.position.y]),
    };
  });
}

function getScrollLeft(page: Page) {
  return page.evaluate(
    () => document.querySelector("[data-presentation-slide]")!.scrollLeft,
  );
}

test("a tap selects a shape, a second one edits its text, and a tap elsewhere deselects", async ({
  page,
}) => {
  const overlay = await open(page);
  const shape = await findShape(page);
  const before = await readDeck(page);

  await page.touchscreen.tap(shape.x, shape.y);
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await page.touchscreen.tap(shape.x, shape.y);
  await expect(overlay).toHaveAttribute("data-mode", "text");
  await page.getByTestId("outside").tap();
  await expect(overlay).toHaveAttribute("data-mode", "idle");
  expect(await readDeck(page)).toEqual(before);
});

// Only Chromium can send real swipes, so this covers the overlay's side in the others.
test("a moving touch on an unselected shape is left to the browser", async ({
  page,
}) => {
  const overlay = await open(page);
  const shape = await findShape(page);
  const before = await readDeck(page);
  await expect(overlay).toHaveCSS("touch-action", "pan-x pan-y");

  const isHeldBack = await overlay.evaluate((element, { x, y }) => {
    const send = (type: string, dx: number) =>
      element.dispatchEvent(
        new PointerEvent(type, {
          bubbles: true,
          cancelable: true,
          pointerType: "touch",
          isPrimary: true,
          buttons: type === "pointercancel" ? 0 : 1,
          clientX: x + dx,
          clientY: y,
        }),
      );
    send("pointerdown", 0);
    for (let dx = 10; dx <= 60; dx += 10) send("pointermove", dx);
    const touchMove = new Event("touchmove", {
      bubbles: true,
      cancelable: true,
    });
    element.dispatchEvent(touchMove);
    send("pointercancel", 60);
    return touchMove.defaultPrevented;
  }, shape);

  expect(isHeldBack).toBe(false);
  await expect(overlay).toHaveAttribute("data-mode", "idle");
  expect(await readDeck(page)).toEqual(before);
});

// iOS fires no `contextmenu`, so menus there open on a timer and read the selection.
test("holding a finger on another shape saves the typing and selects it", async ({
  page,
}) => {
  const overlay = await open(page);
  const shape = await findShape(page);
  await page.touchscreen.tap(shape.x, shape.y);
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await page.touchscreen.tap(shape.x, shape.y);
  await expect(overlay).toHaveAttribute("data-mode", "text");
  await page.keyboard.type("Typed");
  const other = await findOtherShape(page, shape.id);

  await page.evaluate(({ x, y }) => {
    document.elementFromPoint(x, y)!.dispatchEvent(
      new PointerEvent("pointerdown", {
        bubbles: true,
        cancelable: true,
        pointerType: "touch",
        isPrimary: true,
        buttons: 1,
        clientX: x,
        clientY: y,
      }),
    );
  }, other);

  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await expect
    .poll(() =>
      page.evaluate(
        (id) =>
          JSON.stringify(
            window
              .__editStore!.getActiveSlide()!
              .nodes.find((node) => node.id === id),
          ),
        shape.id,
      ),
    )
    .toContain("Typed");
});

test.describe("swipes", () => {
  test.skip(({ browserName }) => browserName !== "chromium");

  test("a swipe that starts on a shape pans the slide and changes nothing", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const shape = await findShape(page);
    const before = await readDeck(page);

    await swipe(client, shape, { x: -200, y: 0 });

    await expect.poll(() => getScrollLeft(page)).toBeGreaterThan(100);
    await expect(overlay).toHaveAttribute("data-mode", "idle");
    expect(await readDeck(page)).toEqual(before);
  });

  test("a tap selects a shape, and a drag then moves it without panning", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const shape = await findShape(page);
    const xOf = async () =>
      (await readDeck(page)).positions.find(([id]) => id === shape.id)![1];
    const before = Number(await xOf());

    await page.touchscreen.tap(shape.x, shape.y);
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    await expect(overlay).toBeFocused();

    await swipe(client, shape, { x: -60, y: 0 });

    await expect.poll(xOf).toBeLessThan(before - 40);
    expect(await getScrollLeft(page)).toBe(0);
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(xOf).toBe(before);
  });

  test("a swipe from another shape while editing text keeps the editing", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const shape = await findShape(page);
    await page.touchscreen.tap(shape.x, shape.y);
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    await page.touchscreen.tap(shape.x, shape.y);
    await expect(overlay).toHaveAttribute("data-mode", "text");
    const other = await findOtherShape(page, shape.id);
    const before = await readDeck(page);

    await swipe(client, other, { x: -200, y: 0 });
    await expect.poll(() => getScrollLeft(page)).toBeGreaterThan(100);
    await expect(overlay).toHaveAttribute("data-mode", "text");
    expect(await readDeck(page)).toEqual(before);
  });

  test("a swipe across a table pans, and a tap edits the cell", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page, "/editing.html?file=table-borders.pptx");
    const table = await findShape(page, "table");

    await swipe(client, table, { x: -200, y: 0 });
    await expect.poll(() => getScrollLeft(page)).toBeGreaterThan(100);
    await expect(overlay).toHaveAttribute("data-mode", "idle");

    await page.touchscreen.tap(table.x, table.y);
    await expect(overlay).toHaveAttribute("data-mode", "text");
  });

  test("a swipe from a table border pans until the table is selected", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page, "/editing.html?file=table-borders.pptx");
    const before = await readDeck(page);
    const border = await page.evaluate(() => {
      for (const element of document.querySelectorAll(
        "[data-presentation-table-border=row]",
      )) {
        const rect = element.getBoundingClientRect();
        const x = 300;
        const y = rect.top + rect.height / 2;
        if (document.elementFromPoint(x, y) === element) return { x, y };
      }
      throw new Error("No table border in view");
    });

    await swipe(client, border, { x: -200, y: 0 });

    await expect.poll(() => getScrollLeft(page)).toBeGreaterThan(100);
    await expect(overlay).toHaveAttribute("data-mode", "idle");
    expect(await readDeck(page)).toEqual(before);
  });

  for (const hasContextMenuEvent of [true, false]) {
    test(`a long press opens the pressed shape's menu ${hasContextMenuEvent ? "with" : "without, as on iOS,"} a contextmenu event`, async ({
      page,
    }) => {
      const client = await page.context().newCDPSession(page);
      if (!hasContextMenuEvent) {
        await page.addInitScript(() => {
          window.addEventListener(
            "contextmenu",
            (event) => event.stopImmediatePropagation(),
            true,
          );
        });
      }
      const overlay = await open(page, `/slide-editor.html?file=${DECK}`);
      await overlay.evaluate((element) =>
        element.scrollIntoView({ block: "center" }),
      );
      const shape = await findShape(page);
      const menu = page.getByRole("menu", { name: "Shape" });

      // The first press selects the shape and the second finds it selected.
      for (let press = 0; press < 2; press++) {
        await client.send("Input.dispatchTouchEvent", {
          type: "touchStart",
          touchPoints: [{ x: shape.x, y: shape.y }],
        });
        await expect(menu).toBeVisible();
        await client.send("Input.dispatchTouchEvent", {
          type: "touchEnd",
          touchPoints: [],
        });
        await expect(menu).toBeVisible();
        await expect(overlay).toHaveAttribute("data-mode", "selected");
        await page.keyboard.press("Escape");
        await expect(menu).toBeHidden();
        await expect(overlay).toBeFocused();
        await expect(overlay).toHaveAttribute("data-mode", "selected");
      }
    });
  }
});
