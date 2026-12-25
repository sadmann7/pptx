/** The docs editor's slide shortcuts, which act on the slide whose thumbnail has focus. */
import { expect, test, type Page } from "@playwright/test";

const DECK = "geometry-of-attention-cartesian.pptx";

async function open(page: Page, deck = DECK): Promise<string> {
  await page.goto(`/slide-editor.html?file=${deck}`);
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
