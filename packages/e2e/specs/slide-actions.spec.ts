/** The docs editor's slide shortcuts, which act on the slide whose thumbnail has focus. */
import { expect, test, type Page } from "@playwright/test";

const DECK = "geometry-of-attention-cartesian.pptx";

async function open(
  page: Page,
  deck = DECK,
  isStyled = false,
): Promise<string> {
  await page.goto(
    `/slide-editor.html?file=${deck}${isStyled ? "&styled" : ""}`,
  );
  await page.waitForFunction(
    () => window.__editingReady === true || window.__renderError !== undefined,
  );
  expect(await page.evaluate(() => window.__renderError)).toBeUndefined();
  return page.evaluate(
    () => window.__editStore!.getState().presentation!.slides[0]!.id,
  );
}

// Both presses land in one task, before the first move's awaits in core resume.
async function pressTogether(
  page: Page,
  slideId: string,
  keys: ("ArrowUp" | "ArrowDown")[],
): Promise<number> {
  return page.evaluate(
    async ([id, pressed]) => {
      const thumbnail = document.querySelector<HTMLElement>(
        `[data-slot=presentation-editor] [role=option][data-slide-id="${id}"]`,
      )!;
      thumbnail.focus();
      for (const key of pressed) {
        thumbnail.dispatchEvent(
          new KeyboardEvent("keydown", {
            key,
            ctrlKey: true,
            bubbles: true,
            cancelable: true,
          }),
        );
      }
      await window.__editsSettled!();
      return window.__editStore!.getSlideIndex(id);
    },
    [slideId, keys] as const,
  );
}

test.describe("pasting while a thumbnail has focus", () => {
  const overlay = (page: Page) => page.locator("[data-presentation-selection]");

  // Tab selects the first object on the slide, and Shift+Tab the last.
  async function copyToSecondSlide(page: Page, key: string): Promise<void> {
    await open(page, "graphic-frames.pptx");
    await overlay(page).focus();
    await page.keyboard.press(key);
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    await page.keyboard.press("ControlOrMeta+c");
    await page.getByRole("option", { name: "Slide 2" }).click();
    await expect(overlay(page)).toHaveAttribute("data-mode", "idle");
    await page.keyboard.press("ControlOrMeta+v");
  }

  const readSlides = (page: Page) =>
    page.evaluate(() =>
      window
        .__editStore!.getState()
        .presentation!.slides.map((slide) =>
          slide.nodes.map((node) => node.position.x),
        ),
    );

  test("sends the next keys to the copy", async ({ page }) => {
    await copyToSecondSlide(page, "Tab");
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    const [first, [original, x]] = await readSlides(page);
    await expect(overlay(page)).toBeFocused();

    await page.keyboard.press("ArrowRight");
    await expect
      .poll(() => readSlides(page))
      .toEqual([first, [original, x + 1]]);
    await page.keyboard.press("Delete");
    await expect.poll(() => readSlides(page)).toEqual([first, [original]]);
    await page.keyboard.press("ControlOrMeta+z");
    await expect
      .poll(() => readSlides(page))
      .toEqual([first, [original, x + 1]]);
  });

  test("shifts each further copy so none hides another", async ({ page }) => {
    await copyToSecondSlide(page, "Tab");
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    const [first, [original, x]] = await readSlides(page);

    await page.keyboard.press("ControlOrMeta+v");
    await expect
      .poll(() => readSlides(page))
      .toEqual([first, [original, x, x + 10]]);
    await page.keyboard.press("ControlOrMeta+v");
    await expect
      .poll(() => readSlides(page))
      .toEqual([first, [original, x, x + 10, x + 20]]);
  });

  test("still deletes the slide when nothing was pasted", async ({ page }) => {
    // The last object links to another slide, so it can't be copied.
    await copyToSecondSlide(page, "Shift+Tab");
    await page.keyboard.press("Delete");
    await expect.poll(() => readSlides(page)).toHaveLength(1);
  });
});

test.describe("keys after undo and redo", () => {
  const thumbnail = (page: Page, slideId: string) =>
    page.locator(`[role=option][data-slide-id="${slideId}"]`);

  const readSlideIds = (page: Page) =>
    page.evaluate(() =>
      window.__editStore!.getState().presentation!.slides.map(({ id }) => id),
    );

  const readActiveSlideId = (page: Page) =>
    page.evaluate(() => window.__editStore!.getState().activeSlideId);

  for (const [name, index] of [
    ["first", 0],
    ["second", 1],
    ["last", -1],
  ] as const) {
    test(`deletes the ${name} slide again after undo`, async ({ page }) => {
      await open(page);
      const before = await readSlideIds(page);
      const slideId = before.at(index)!;
      const after = before.filter((id) => id !== slideId);
      await thumbnail(page, slideId).click();

      await page.keyboard.press("Delete");
      await expect.poll(() => readSlideIds(page)).toEqual(after);
      await page.keyboard.press("ControlOrMeta+z");
      await expect(thumbnail(page, slideId)).toBeFocused();
      expect(await readActiveSlideId(page)).toBe(slideId);

      await page.keyboard.press("ControlOrMeta+Shift+z");
      await expect.poll(() => readSlideIds(page)).toEqual(after);
      await expect(
        thumbnail(page, (await readActiveSlideId(page))!),
      ).toBeFocused();
      await page.keyboard.press("ControlOrMeta+z");
      await expect(thumbnail(page, slideId)).toBeFocused();
      await page.keyboard.press("Delete");
      await expect.poll(() => readSlideIds(page)).toEqual(after);
    });
  }

  test("deletes the copy after redoing a duplicate", async ({ page }) => {
    await open(page);
    const before = await readSlideIds(page);
    await thumbnail(page, before[1]).click();
    await page.keyboard.press("ControlOrMeta+d");
    await expect.poll(() => readSlideIds(page)).toHaveLength(before.length + 1);
    await page.keyboard.press("ControlOrMeta+z");
    await expect(thumbnail(page, before[1])).toBeFocused();

    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect.poll(() => readSlideIds(page)).toHaveLength(before.length + 1);
    const copyId = (await readActiveSlideId(page))!;
    expect(before).not.toContain(copyId);
    await expect(thumbnail(page, copyId)).toBeFocused();
    await page.keyboard.press("Delete");
    await expect.poll(() => readSlideIds(page)).toEqual(before);
  });

  test("keeps focus on the slide when undo and redo switch slides", async ({
    page,
  }) => {
    await open(page);
    const [, second, third] = await readSlideIds(page);
    const overlay = page.locator("[data-presentation-selection]");
    await thumbnail(page, second).click();
    await page.keyboard.press("Delete");
    await expect(thumbnail(page, third)).toBeFocused();
    await overlay.focus();

    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => readActiveSlideId(page)).toBe(second);
    await expect(overlay).toBeFocused();
    await page.keyboard.press("ControlOrMeta+Shift+z");
    await expect.poll(() => readActiveSlideId(page)).toBe(third);
    await expect(overlay).toBeFocused();
  });

  test("focuses the slide when an undo leaves the text being edited", async ({
    page,
  }) => {
    await open(page);
    const [first, second] = await readSlideIds(page);
    const overlay = page.locator("[data-presentation-selection]");
    await overlay.focus();
    await page.keyboard.press("Tab");
    await page.keyboard.press("ArrowRight");
    await page.waitForFunction(() => window.__editStore!.canUndo());

    await thumbnail(page, second).click();
    await overlay.focus();
    await page.keyboard.press("Tab");
    await page.keyboard.press("Enter");
    await expect(overlay).toHaveAttribute("data-mode", "text");
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => readActiveSlideId(page)).toBe(first);
    await expect(overlay).toBeFocused();
  });

  test("stays on the restored slide when undo follows a delete at once", async ({
    page,
  }) => {
    await open(page);
    const [, second] = await readSlideIds(page);
    await thumbnail(page, second).click();
    await page.evaluate(async () => {
      document.activeElement!.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Delete", bubbles: true }),
      );
      await window.__editsSettled!();
      await window.__editStore!.undo();
      // The editor moves focus in an animation frame after the delete.
      await new Promise((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(resolve)),
      );
    });
    expect(await readActiveSlideId(page)).toBe(second);
    await expect(thumbnail(page, second)).toBeFocused();
  });

  for (const when of ["during", "right after"]) {
    test(`leaves focus on the slide when it moves there ${when} a delete`, async ({
      page,
    }) => {
      await open(page);
      const [, second] = await readSlideIds(page);
      await thumbnail(page, second).click();
      await page.evaluate(async (when) => {
        document.activeElement!.dispatchEvent(
          new KeyboardEvent("keydown", { key: "Delete", bubbles: true }),
        );
        if (when === "right after") await window.__editsSettled!();
        document
          .querySelector<HTMLElement>("[data-presentation-selection]")!
          .focus();
        await window.__editsSettled!();
        // The editor moves focus in an animation frame after the delete.
        await new Promise((resolve) =>
          requestAnimationFrame(() => requestAnimationFrame(resolve)),
        );
      }, when);
      await expect(page.locator("[data-presentation-selection]")).toBeFocused();
      expect(await readSlideIds(page)).not.toContain(second);
    });
  }

  test("leaves focus on the toolbar's undo button", async ({ page }) => {
    await open(page);
    const [, second] = await readSlideIds(page);
    await thumbnail(page, second).click();
    await page.keyboard.press("Delete");
    await expect(thumbnail(page, second)).toHaveCount(0);

    const undo = page.getByRole("button", { name: "Undo" });
    await undo.click();
    await expect(thumbnail(page, second)).toBeVisible();
    await expect(undo).toBeFocused();
  });
});

test.describe("slide move shortcuts", () => {
  test("moves the slide one place per press while a move is running", async ({
    page,
  }) => {
    const slideId = await open(page);
    expect(await pressTogether(page, slideId, ["ArrowDown", "ArrowDown"])).toBe(
      2,
    );
  });

  test("applies an up press that follows a down press during its move", async ({
    page,
  }) => {
    const slideId = await open(page);
    expect(await pressTogether(page, slideId, ["ArrowDown", "ArrowUp"])).toBe(
      0,
    );
    // Two moves that cancel out, not one dropped press.
    expect(await page.evaluate(() => window.__editStore!.canUndo())).toBe(true);
  });

  test("moves one place per real key press", async ({ page }) => {
    const slideId = await open(page);
    await page
      .locator(
        `[data-slot=presentation-editor] [role=option][data-slide-id="${slideId}"]`,
      )
      .focus();
    await page.keyboard.down("Control");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.up("Control");
    await page.evaluate(() => window.__editsSettled!());
    expect(
      await page.evaluate(
        (id) => window.__editStore!.getSlideIndex(id),
        slideId,
      ),
    ).toBe(3);
  });
});

test.describe("focus after the slide menu", () => {
  for (const { screen, width } of [
    { screen: "a narrow", width: 390 },
    { screen: "a wide", width: 1280 },
  ]) {
    for (const name of ["Duplicate", "Delete"]) {
      test(`survives ${name} on ${screen} screen`, async ({ page }) => {
        await page.setViewportSize({ width, height: 800 });
        await open(page);
        const readSlideCount = () =>
          page.evaluate(
            () => window.__editStore!.getState().presentation!.slides.length,
          );
        const count = await readSlideCount();
        const isNarrow = width === 390;
        if (isNarrow)
          await page.getByRole("button", { name: "Toggle thumbnails" }).click();

        await page
          .getByRole("option", { name: "Slide 2" })
          .click({ button: "right" });
        await page.getByRole("menuitem", { name }).click();

        await expect
          .poll(readSlideCount)
          .toBe(name === "Delete" ? count - 1 : count + 1);
        await expect(
          isNarrow
            ? page.locator("[data-presentation-selection]")
            : page.getByRole("option", { selected: true }),
        ).toBeFocused();
      });
    }
  }

  for (const { screen, width, input, target } of [
    { screen: "a narrow", width: 390, input: "a tap", target: "slide" },
    { screen: "a narrow", width: 390, input: "keys", target: "thumbnail" },
    { screen: "a wide", width: 1280, input: "a tap", target: "thumbnail" },
    { screen: "a wide", width: 1280, input: "keys", target: "thumbnail" },
  ]) {
    test(`moves to the ${target} after choosing a layout with ${input} on ${screen} screen`, async ({
      page,
    }) => {
      await page.setViewportSize({ width, height: 800 });
      await open(page);
      if (width === 390)
        await page.getByRole("button", { name: "Toggle thumbnails" }).click();

      await page
        .getByRole("option", { name: "Slide 2" })
        .click({ button: "right" });
      const trigger = page.getByRole("menuitem", { name: "Layout" });
      const layout = page.getByRole("menuitemradio").first();
      if (input === "keys") {
        await trigger.focus();
        await page.keyboard.press("ArrowRight");
        await expect(layout).toBeFocused();
        await page.keyboard.press("Enter");
      } else {
        await trigger.click();
        await layout.click();
      }

      await page.waitForFunction(() => window.__editStore!.canUndo());
      await expect(
        target === "slide"
          ? page.locator("[data-presentation-selection]")
          : page.getByRole("option", { selected: true }),
      ).toBeFocused();
    });
  }

  test("shows a ring on the slide only for the keyboard, with nothing selected", async ({
    page,
  }) => {
    await open(page, DECK, true);
    const slide = page.locator("[data-presentation-slide]");
    const overlay = page.locator("[data-presentation-selection]");
    const ring = /0px 0px 0px 2px/;
    await page.getByRole("option", { name: "Slide 1" }).focus();
    await page.keyboard.press("Tab");
    await expect(overlay).toBeFocused();
    await expect(slide).toHaveCSS("box-shadow", ring);
    await page.keyboard.press("Tab");
    await expect(overlay).toHaveAttribute("data-mode", "selected");
    await expect(slide).not.toHaveCSS("box-shadow", ring);

    await page.keyboard.press("Escape");
    await expect(slide).toHaveCSS("box-shadow", ring);
    await overlay.click({ position: { x: 4, y: 4 } });
    await expect(overlay).toBeFocused();
    await expect(slide).not.toHaveCSS("box-shadow", ring);

    // WebKit's Shift+Tab stays on a button whose text was clicked, so this is a field.
    await page.evaluate(() => {
      const input = document.createElement("input");
      input.ariaLabel = "After the editor";
      Object.assign(input.style, { position: "fixed", right: 0, bottom: 0 });
      document.body.append(input);
    });
    await page.getByRole("textbox", { name: "After the editor" }).click();
    await page.keyboard.press("Shift+Tab");
    await expect(overlay).toBeFocused();
    await expect(slide).toHaveCSS("box-shadow", ring);
  });

  test("stays on the toolbar's New slide button on a narrow screen", async ({
    page,
  }) => {
    await page.setViewportSize({ width: 390, height: 800 });
    const firstId = await open(page);
    const button = page.getByRole("button", { name: "New slide" });
    await button.focus();
    await page.keyboard.press("Enter");
    await expect
      .poll(() =>
        page.evaluate(() => window.__editStore!.getState().activeSlideId),
      )
      .not.toBe(firstId);
    await page.evaluate(() => new Promise(requestAnimationFrame));
    await expect(button).toBeFocused();
  });
});

test("offers Edit text only on objects that can hold text", async ({
  page,
}) => {
  const slideId = await open(page, "graphic-frames.pptx");
  await page.evaluate(async (id) => {
    const store = window.__editStore!;
    store.setZoom(0.4);
    const size = { w: 300, h: 100 };
    await store.edit({
      type: "addShape",
      slideId: id,
      geometry: "rect",
      size,
      position: { x: 60, y: 60 },
    });
    await store.edit({
      type: "addTable",
      slideId: id,
      rows: 1,
      columns: 1,
      size,
      position: { x: 420, y: 60 },
    });
  }, slideId);

  const overlay = page.locator("[data-presentation-selection]");
  await overlay.evaluate((element) =>
    element.scrollIntoView({ block: "center" }),
  );

  const menu = page.getByRole("menu", { name: "Shape" });
  for (const { id, count } of [
    { id: "5", count: 0 },
    { id: "7", count: 1 },
    { id: "8", count: 1 },
  ]) {
    const box = (await page
      .locator(`[data-presentation-slide] [data-pptx-node-id="${id}"]`)
      .boundingBox())!;
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2, {
      button: "right",
    });
    await expect(menu.getByRole("menuitem", { name: "Delete" })).toBeVisible();
    await expect(menu.getByRole("menuitem", { name: "Edit text" })).toHaveCount(
      count,
    );
    await page.keyboard.press("Escape");
    await expect(menu).toBeHidden();
    await expect(overlay).toBeFocused();
  }
});

test("keeps the Layout list on a narrow screen", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 800 });
  await open(page, DECK, true);
  await page.getByRole("button", { name: "Toggle thumbnails" }).click();
  await page
    .getByRole("option", { name: "Slide 2" })
    .click({ button: "right" });
  await page.getByRole("menuitem", { name: "Layout" }).click();
  await expect(page.getByRole("menu", { name: "Layout" })).toBeInViewport({
    ratio: 1,
  });
});
