/**
 * Selecting several shapes without a keyboard, in the docs editor. Fingers are
 * real touches, which only Chromium's protocol can send; mouse and pen presses
 * go through pointer events in every browser.
 */
import {
  expect,
  test,
  type CDPSession,
  type Locator,
  type Page,
} from "@playwright/test";

const DECK = "geometry-of-attention-cartesian.pptx";

test.use({ hasTouch: true, viewport: { width: 390, height: 844 } });

interface Point {
  x: number;
  y: number;
}

interface Shape extends Point {
  id: string;
}

async function open(page: Page, file = DECK) {
  await page.goto(`/slide-editor.html?file=${file}`);
  await page.waitForFunction(
    () => window.__editingReady === true || window.__renderError !== undefined,
  );
  expect(await page.evaluate(() => window.__renderError)).toBeUndefined();
  const overlay = page.locator("[data-presentation-selection]");
  await expect(overlay).toHaveAttribute("data-mode", "idle");
  // The harness has no Tailwind, so the slide would fit a column too narrow to tap.
  await setZoom(page, 0.4);
  await overlay.evaluate((element) =>
    element.scrollIntoView({ block: "center" }),
  );
  return overlay;
}

// Every shape with a point in view that no other shape covers, away from its edges.
function findShapes(page: Page): Promise<Shape[]> {
  return page.evaluate(() => {
    const overlay = document.querySelector("[data-presentation-selection]")!;
    const bounds = document
      .querySelector("[data-presentation-slide]")!
      .getBoundingClientRect();
    const found = new Map<string, [number, number][]>();
    for (let y = bounds.top + 4; y < bounds.bottom - 4; y += 4) {
      for (let x = bounds.left + 4; x < bounds.right - 4; x += 4) {
        const stack = document.elementsFromPoint(x, y);
        if (!overlay.contains(stack[0])) continue;
        const id = stack
          .find((element) => !overlay.contains(element))
          ?.closest("[data-pptx-node-id]")
          ?.getAttribute("data-pptx-node-id");
        if (id) found.set(id, [...(found.get(id) ?? []), [x, y]]);
      }
    }
    return [...found].map(([id, points]) => {
      const cx = points.reduce((sum, [x]) => sum + x, 0) / points.length;
      const cy = points.reduce((sum, [, y]) => sum + y, 0) / points.length;
      const distance = ([x, y]: [number, number]) => Math.hypot(x - cx, y - cy);
      const [x, y] = points.reduce((best, point) =>
        distance(point) < distance(best) ? point : best,
      );
      return { id, x, y };
    });
  });
}

function findEmptyPoint(page: Page): Promise<Point> {
  return page.evaluate(() => {
    const overlay = document.querySelector("[data-presentation-selection]")!;
    const bounds = document
      .querySelector("[data-presentation-slide]")!
      .getBoundingClientRect();
    for (let y = bounds.top + 4; y < bounds.bottom; y += 4) {
      for (let x = bounds.left + 4; x < bounds.right; x += 4) {
        const stack = document.elementsFromPoint(x, y);
        if (!overlay.contains(stack[0])) continue;
        const under = stack.find((element) => !overlay.contains(element));
        if (!under?.closest("[data-pptx-node-id]")) return { x, y };
      }
    }
    throw new Error("No empty spot in view");
  });
}

function getPositions(page: Page) {
  return page.evaluate(() =>
    Object.fromEntries(
      window
        .__editStore!.getActiveSlide()!
        .nodes.map((node) => [
          node.id,
          { x: node.position.x, y: node.position.y },
        ]),
    ),
  );
}

function getBar(page: Page) {
  return page.getByRole("toolbar", { name: "Selected shapes" });
}

// The bar takes room below the slide, so the shapes are found again once it shows.
async function refind(page: Page, shapes: Shape[]): Promise<Shape[]> {
  const found = new Map(
    (await findShapes(page)).map((shape) => [shape.id, shape]),
  );
  return shapes.map(({ id }) => found.get(id)!);
}

async function enter(page: Page, overlay: Locator): Promise<Shape[]> {
  const shapes = await findShapes(page);
  await enterFrom(page, overlay, shapes[0]);
  return refind(page, shapes);
}

async function enterFrom(page: Page, overlay: Locator, shape: Point) {
  await page.mouse.click(shape.x, shape.y, { button: "right" });
  await page.getByRole("menuitem", { name: "Select multiple" }).click();
  await expect(getBar(page)).toContainText("1 selected");
  await expect(page.getByRole("menu")).toBeHidden();
  await expect(overlay).toBeFocused();
}

async function touch(
  client: CDPSession,
  type: "touchStart" | "touchMove" | "touchEnd",
  points: Point[],
) {
  await client.send("Input.dispatchTouchEvent", {
    type,
    touchPoints: points.map(({ x, y }, id) => ({ x, y, id })),
  });
}

async function swipe(client: CDPSession, fingers: Point[], by: Point) {
  const steps = 10;
  // Fingers land one after the other.
  for (let count = 1; count <= fingers.length; count++)
    await touch(client, "touchStart", fingers.slice(0, count));
  for (let step = 1; step <= steps; step++) {
    await touch(
      client,
      "touchMove",
      fingers.map(({ x, y }) => ({
        x: x + (by.x * step) / steps,
        y: y + (by.y * step) / steps,
      })),
    );
  }
  await touch(client, "touchEnd", []);
}

async function setZoom(page: Page, zoom: number) {
  await page.evaluate((next) => window.__editStore!.setZoom(next), zoom);
  await expect
    .poll(() =>
      page.evaluate(() => {
        const { width } = window.__editStore!.getState().presentation!;
        const overlay = document.querySelector(
          "[data-presentation-selection]",
        )!;
        return overlay.getBoundingClientRect().width / width;
      }),
    )
    .toBeGreaterThanOrEqual(zoom - 0.01);
}

function getScroll(page: Page) {
  return page.evaluate(() => {
    const slide = document.querySelector("[data-presentation-slide]")!;
    return { left: slide.scrollLeft, top: slide.scrollTop };
  });
}

test("Select multiple toggles shapes by tap, and Done clears them", async ({
  page,
}) => {
  const overlay = await open(page);
  const before = await getPositions(page);
  const [first, second, third] = await enter(page, overlay);
  const status = overlay.getByRole("status");
  await expect(status).toHaveText("1 shape selected");

  await page.touchscreen.tap(second.x, second.y);
  await page.touchscreen.tap(third.x, third.y);
  await expect(getBar(page)).toContainText("3 selected");
  await expect(status).toHaveText("3 shapes selected");
  await page.touchscreen.tap(first.x, first.y);
  await expect(getBar(page)).toContainText("2 selected");

  // A second tap on a shape with text removes it rather than editing it.
  await page.touchscreen.tap(second.x, second.y);
  await page.touchscreen.tap(third.x, third.y);
  await expect(getBar(page)).toContainText("0 selected");
  await expect(status).toHaveText("No shapes selected");
  await expect(overlay).toHaveAttribute("data-multi-select");
  const actions = getBar(page).getByRole("button");
  await expect(actions.filter({ hasText: "Delete" })).toBeDisabled();
  await expect(actions.filter({ hasText: "Duplicate" })).toBeDisabled();

  const [again] = await refind(page, [first]);
  await page.touchscreen.tap(again.x, again.y);
  await expect(getBar(page)).toContainText("1 selected");
  await actions.filter({ hasText: "Done" }).tap();
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).toBeFocused();
  await expect(overlay).toHaveAttribute("data-mode", "idle");
  await expect(overlay).toHaveCSS("touch-action", "pan-x pan-y");
  expect(await getPositions(page)).toEqual(before);
});

test("a tap on empty space or outside the slide keeps the selection", async ({
  page,
}) => {
  const overlay = await open(page);
  const [first, second] = await enter(page, overlay);
  await page.touchscreen.tap(second.x, second.y);
  await expect(getBar(page)).toContainText("2 selected");

  const empty = await findEmptyPoint(page);
  await page.touchscreen.tap(empty.x, empty.y);
  const canvas = (await page
    .locator("[data-slot=presentation-viewport]")
    .boundingBox())!;
  await page.touchscreen.tap(canvas.x + 20, canvas.y + canvas.height - 20);
  await page.touchscreen.tap(first.x, first.y);
  await expect(getBar(page)).toContainText("1 selected");
});

test("the menu item, Tab and Escape work from the keyboard", async ({
  page,
}) => {
  const overlay = await open(page);
  const shapes = await findShapes(page);
  const [first] = shapes;
  await page.mouse.click(first.x, first.y, { button: "right" });
  const item = page.getByRole("menuitem", { name: "Select multiple" });
  await expect(page.getByRole("menu", { name: "Shape" })).toBeFocused();
  for (let press = 0; press < 5; press++) {
    await page.keyboard.press("ArrowDown");
    if (await item.evaluate((element) => element === document.activeElement))
      break;
  }
  await expect(item).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(getBar(page)).toContainText("1 selected");
  await expect(overlay).toBeFocused();

  const [, second] = await refind(page, shapes);
  await page.mouse.click(second.x, second.y);
  await expect(getBar(page)).toContainText("2 selected");
  await page.keyboard.press("Tab");
  await expect(getBar(page).getByRole("button").first()).toBeFocused();
  await expect(getBar(page)).toContainText("2 selected");

  await page.keyboard.press("Escape");
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).toBeFocused();
  await expect(overlay).toHaveAttribute("data-mode", "idle");

  await enter(page, overlay);
  await page.keyboard.press("Escape");
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).toBeFocused();
});

test("changing slide ends the mode", async ({ page }) => {
  const overlay = await open(page);
  await enter(page, overlay);
  await page.evaluate(() => {
    const store = window.__editStore!;
    store.goTo(store.getState().presentation!.slides[1].id);
  });
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).not.toHaveAttribute("data-multi-select");
  await expect(overlay).toHaveAttribute("data-mode", "idle");
});

// Both decks' first slides and their shapes share ids.
test("opening another deck ends the mode and clears the selection", async ({
  page,
}) => {
  const overlay = await open(page);
  const [first] = await enter(page, overlay);
  const ids = await page.evaluate(async (file) => {
    const store = window.__editStore!;
    const before = store.getActiveSlide()!.id;
    const response = await fetch(`/${file}`);
    await store.load(await response.arrayBuffer(), {
      readOnly: false,
      embedFonts: false,
    });
    return { before, after: store.getActiveSlide()!.id };
  }, DECK);
  expect(ids.after).toBe(ids.before);
  expect(Object.keys(await getPositions(page))).toContain(first.id);
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).toHaveAttribute("data-mode", "idle");
});

test("Done right after Duplicate leaves nothing selected", async ({ page }) => {
  const overlay = await open(page);
  const before = Object.keys(await getPositions(page)).length;
  await enter(page, overlay);
  await getBar(page).evaluate((bar) => {
    for (const name of ["Duplicate", "Done"])
      [...bar.querySelectorAll("button")]
        .find((button) => button.textContent === name)!
        .click();
  });
  await page.evaluate(() => window.__editsSettled!());
  await expect
    .poll(async () => Object.keys(await getPositions(page)).length)
    .toBe(before + 1);
  await expect(getBar(page)).toBeHidden();
  await expect(overlay).toHaveAttribute("data-mode", "idle");
});

test("Delete removes every selected shape and one undo restores them", async ({
  page,
}) => {
  const overlay = await open(page);
  const before = await getPositions(page);
  const [first, second, third] = await enter(page, overlay);
  await page.touchscreen.tap(second.x, second.y);
  await page.touchscreen.tap(third.x, third.y);
  await expect(getBar(page)).toContainText("3 selected");

  await getBar(page).getByRole("button", { name: "Delete" }).tap();
  await expect(getBar(page)).toContainText("0 selected");
  await page.evaluate(() => window.__editsSettled!());
  const left = await getPositions(page);
  expect(Object.keys(left)).toHaveLength(Object.keys(before).length - 3);
  for (const { id } of [first, second, third]) expect(left[id]).toBeUndefined();

  await page.getByRole("button", { name: "Undo" }).tap();
  await expect.poll(() => getPositions(page)).toEqual(before);
});

test("Duplicate copies every selected shape and selects the copies", async ({
  page,
}) => {
  const overlay = await open(page);
  const before = await getPositions(page);
  const [, second] = await enter(page, overlay);
  await page.touchscreen.tap(second.x, second.y);
  await getBar(page).getByRole("button", { name: "Duplicate" }).tap();
  await expect
    .poll(async () => Object.keys(await getPositions(page)).length)
    .toBe(Object.keys(before).length + 2);
  await expect(getBar(page)).toContainText("2 selected");
});

test("a table is toggled, not edited", async ({ page }) => {
  const overlay = await open(page, "table-borders.pptx");
  const findTable = () =>
    page.evaluate(() => {
      const { id } = window
        .__editStore!.getActiveSlide()!
        .nodes.find((node) => node.nodeType === "table")!;
      const rect = document
        .querySelector("[data-presentation-slide]")!
        .querySelector(`[data-pptx-node-id="${CSS.escape(id)}"]`)!
        .getBoundingClientRect();
      return {
        id,
        x: rect.left + rect.width / 2,
        y: rect.top + rect.height / 2,
      };
    });
  let table = await findTable();
  // A press on a table edits a cell, so the menu opens over text editing.
  await page.mouse.click(table.x, table.y);
  await expect(overlay).toHaveAttribute("data-mode", "text");
  // The unstyled toolbar wraps as its tools change, which moves the slide.
  table = await findTable();
  await enterFrom(page, overlay, table);
  table = await findTable();
  await page.touchscreen.tap(table.x, table.y);
  await expect(getBar(page)).toContainText("0 selected");
  table = await findTable();
  await page.touchscreen.tap(table.x, table.y);
  await expect(getBar(page)).toContainText("1 selected");
  await expect(overlay).toHaveAttribute("data-mode", "selected");
});

// A pen outside the mode drags an unselected shape; in it, only selected ones move.
test("a pen toggles shapes, draws the selection box and moves the selection", async ({
  page,
  browserName,
}) => {
  const overlay = await open(page);
  const before = await getPositions(page);
  const [first, second] = await enter(page, overlay);

  async function drag(from: Point, by: Point) {
    const send = (type: string, at: number) =>
      overlay.evaluate(
        (element, init) =>
          element.dispatchEvent(
            new PointerEvent(init.type, {
              bubbles: true,
              cancelable: true,
              pointerType: "pen",
              // The mouse's id, the one pointer synthetic events can capture.
              pointerId: init.pointerId,
              isPrimary: true,
              buttons: init.type === "pointerup" ? 0 : 1,
              clientX: init.x,
              clientY: init.y,
            }),
          ),
        {
          type,
          x: from.x + by.x * at,
          y: from.y + by.y * at,
          pointerId: browserName === "firefox" ? 0 : 1,
        },
      );
    await send("pointerdown", 0);
    if (by.x !== 0 || by.y !== 0) {
      await send("pointermove", 0.5);
      await send("pointermove", 1);
    }
    await send("pointerup", 1);
  }

  await drag(second, { x: 0, y: 0 });
  await expect(getBar(page)).toContainText("2 selected");
  await drag(second, { x: 0, y: 0 });
  await expect(getBar(page)).toContainText("1 selected");
  await drag(second, { x: 12, y: 12 });
  expect(await getPositions(page)).toEqual(before);
  await drag(second, { x: 0, y: 0 });
  await drag(second, { x: 30, y: 0 });
  await page.evaluate(() => window.__editsSettled!());
  const after = await getPositions(page);
  for (const { id } of [first, second])
    expect(after[id].x).toBeGreaterThan(before[id].x);
});

test.describe("fingers", () => {
  test.skip(({ browserName }) => browserName !== "chromium");

  for (const hasContextMenuEvent of [true, false]) {
    test(`holding a shape opens the menu that starts the mode ${hasContextMenuEvent ? "with" : "without, as on iOS,"} a contextmenu event`, async ({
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
      const overlay = await open(page);
      const shapes = await findShapes(page);
      const menu = page.getByRole("menu", { name: "Shape" });

      await touch(client, "touchStart", [shapes[0]]);
      await expect(menu).toBeVisible();
      await touch(client, "touchEnd", []);
      await menu.getByRole("menuitem", { name: "Select multiple" }).tap();
      await expect(getBar(page)).toContainText("1 selected");
      await expect(menu).toBeHidden();
      await expect(overlay).toBeFocused();

      const [, second, third] = await refind(page, shapes);
      // In the mode a hold adds the shape, or keeps it, and opens the same menu.
      await page.touchscreen.tap(second.x, second.y);
      for (const shape of [third, second]) {
        await touch(client, "touchStart", [shape]);
        await expect(menu).toBeVisible();
        await touch(client, "touchEnd", []);
        await expect(
          menu.getByRole("menuitem", { name: "Select multiple" }),
        ).toHaveCount(0);
        await page.keyboard.press("Escape");
        await expect(menu).toBeHidden();
        await expect(getBar(page)).toContainText("3 selected");
      }
    });
  }

  test("lifting the finger that opened the menu presses no item under it", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    await page.addInitScript(() => {
      window.addEventListener(
        "contextmenu",
        (event) => event.stopImmediatePropagation(),
        true,
      );
    });
    const overlay = await open(page);
    // Too small for the menu to fit beside the finger.
    await page.setViewportSize({ width: 200, height: 300 });
    await overlay.evaluate((element) =>
      element.scrollIntoView({ block: "center" }),
    );
    const before = await getPositions(page);
    const menu = page.getByRole("menu", { name: "Shape" });
    const shape = (await findShapes(page)).at(-1)!;
    const finger = { x: 100, y: shape.y };

    await touch(client, "touchStart", [finger]);
    await expect(menu).toBeVisible();
    const hasItemUnderFinger = () =>
      page.evaluate(
        ({ x, y }) =>
          document.elementFromPoint(x, y)?.closest("[role=menuitem]") != null,
        finger,
      );
    await expect.poll(hasItemUnderFinger).toBe(true);
    await touch(client, "touchEnd", []);

    // The next tap still presses an item.
    await menu.getByRole("menuitem", { name: "Select multiple" }).tap();
    await expect(getBar(page)).toContainText("1 selected");
    expect(await getPositions(page)).toEqual(before);
  });

  test("a drag from empty space or an unselected shape adds what its box encloses", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const before = await getPositions(page);
    const [first] = await enter(page, overlay);
    await page.touchscreen.tap(first.x, first.y);
    await expect(getBar(page)).toContainText("0 selected");

    const bounds = (await overlay.boundingBox())!;
    const corner = { x: bounds.x + 2, y: bounds.y + 2 };
    await touch(client, "touchStart", [corner]);
    const end = {
      x: bounds.x + bounds.width - 2,
      y: bounds.y + bounds.height - 2,
    };
    await touch(client, "touchMove", [
      { x: (corner.x + end.x) / 2, y: (corner.y + end.y) / 2 },
    ]);
    await touch(client, "touchMove", [end]);
    await expect(page.locator("[data-presentation-marquee]")).toBeVisible();
    await touch(client, "touchEnd", []);

    await expect(overlay).toHaveAttribute("data-mode", "selected");
    await expect
      .poll(async () => parseInt(await getBar(page).innerText(), 10))
      .toBeGreaterThan(1);
    expect(await getPositions(page)).toEqual(before);
  });

  test("dragging a selected shape moves them all, and an unselected one none", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const before = await getPositions(page);
    const [first, second, third] = await enter(page, overlay);
    await page.touchscreen.tap(second.x, second.y);

    await swipe(client, [third], { x: 20, y: 20 });
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    expect(await getPositions(page)).toEqual(before);
    // The box may have enclosed more, so start again from two.
    await page.keyboard.press("Escape");
    await expect(getBar(page)).toBeHidden();
    await enter(page, overlay);
    await page.touchscreen.tap(second.x, second.y);
    await expect(getBar(page)).toContainText("2 selected");

    await swipe(client, [second], { x: 40, y: 30 });
    await expect
      .poll(async () => (await getPositions(page))[first.id].x)
      .toBeGreaterThan(before[first.id].x);
    const after = await getPositions(page);
    for (const id of Object.keys(before)) {
      const isMoved = id === first.id || id === second.id;
      expect(after[id].x - before[id].x).toBeCloseTo(
        isMoved ? after[first.id].x - before[first.id].x : 0,
      );
    }
    await expect(getBar(page)).toContainText("2 selected");
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => getPositions(page)).toEqual(before);
  });

  // Browsers fire `contextmenu` for a hold that has drifted enough to start a drag.
  test("a slow drag of the selection opens no menu", async ({ page }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const before = await getPositions(page);
    const [first] = await enter(page, overlay);

    await touch(client, "touchStart", [first]);
    await touch(client, "touchMove", [{ x: first.x + 8, y: first.y + 8 }]);
    await expect(overlay).toHaveAttribute("data-mode", "move");
    await overlay.dispatchEvent("contextmenu", {
      bubbles: true,
      cancelable: true,
      clientX: first.x + 8,
      clientY: first.y + 8,
    });
    await touch(client, "touchMove", [{ x: first.x + 40, y: first.y + 40 }]);
    await touch(client, "touchEnd", []);
    await expect
      .poll(async () => (await getPositions(page))[first.id].x)
      .toBeGreaterThan(before[first.id].x);
    await expect(page.getByRole("menu")).toHaveCount(0);
    await expect(getBar(page)).toContainText("1 selected");
  });

  test("a hold on empty space opens the menu, but not once it draws a box", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    await enter(page, overlay);
    const empty = await findEmptyPoint(page);
    const menu = page.getByRole("menu");

    await touch(client, "touchStart", [empty]);
    await expect(menu).toBeVisible();
    await touch(client, "touchEnd", []);
    await page.keyboard.press("Escape");
    await expect(menu).toBeHidden();
    await expect(getBar(page)).toContainText("1 selected");

    const drifted = { x: empty.x + 8, y: empty.y + 8 };
    await touch(client, "touchStart", [empty]);
    await touch(client, "touchMove", [drifted]);
    await expect(page.locator("[data-presentation-marquee]")).toBeVisible();
    await overlay.dispatchEvent("contextmenu", {
      bubbles: true,
      cancelable: true,
      clientX: drifted.x,
      clientY: drifted.y,
    });
    await touch(client, "touchEnd", []);
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    await expect(menu).toHaveCount(0);
  });

  test("two fingers scroll the slide and change nothing", async ({ page }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    await setZoom(page, 1);
    const before = await getPositions(page);
    const [first] = await enter(page, overlay);

    const fingers = [first, { x: first.x + 60, y: first.y + 20 }];
    await swipe(client, fingers, { x: -120, y: 0 });
    await expect.poll(async () => (await getScroll(page)).left).toBe(120);
    await expect(getBar(page)).toContainText("1 selected");
    expect(await getPositions(page)).toEqual(before);

    // One finger doesn't scroll.
    const empty = await findEmptyPoint(page);
    await swipe(client, [empty], { x: -40, y: 0 });
    expect((await getScroll(page)).left).toBe(120);

    // After Done it does again.
    await getBar(page).getByRole("button", { name: "Done" }).tap();
    await expect(getBar(page)).toBeHidden();
    const [visible] = await findShapes(page);
    await swipe(client, [visible], { x: -100, y: 0 });
    await expect
      .poll(async () => (await getScroll(page)).left)
      .toBeGreaterThan(150);
    expect(await getPositions(page)).toEqual(before);
  });

  test("a second finger cancels the drag the first one started", async ({
    page,
  }) => {
    const client = await page.context().newCDPSession(page);
    const overlay = await open(page);
    const before = await getPositions(page);
    const [first] = await enter(page, overlay);

    const moved = { x: first.x + 30, y: first.y + 30 };
    await touch(client, "touchStart", [first]);
    await touch(client, "touchMove", [moved]);
    await expect(overlay).toHaveAttribute("data-mode", "move");
    await touch(client, "touchStart", [moved, { x: moved.x + 50, y: moved.y }]);
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    // The finger left on the slide doesn't pick the drag up again.
    await touch(client, "touchEnd", [moved]);
    await touch(client, "touchMove", [first]);
    await touch(client, "touchEnd", []);
    expect(await getPositions(page)).toEqual(before);
    await expect(getBar(page)).toContainText("1 selected");
  });
});
