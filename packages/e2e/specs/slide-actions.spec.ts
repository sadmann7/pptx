/**
 * The docs editor moves a slide with Ctrl+ArrowUp and Ctrl+ArrowDown, and a
 * press that arrives while an earlier move is still running has to count too.
 */
import { expect, test, type Page } from "@playwright/test";

const DECK = "geometry-of-attention-cartesian.pptx";

async function open(page: Page): Promise<string> {
  await page.goto(`/slide-editor.html?file=${DECK}`);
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
