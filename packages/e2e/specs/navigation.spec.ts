import { expect, test, type Page } from "@playwright/test";

import { openSlide, slideContainer, waitForRender } from "./utils";

test.describe("slide navigation", () => {
  // Structurally identical slides still differ in content, so they must rebuild.
  test("re-renders when switching to another slide", async ({ page }) => {
    await openSlide(page, "basic.pptx", 0);
    await expect(slideContainer(page)).toContainText("Slide one");

    await page.evaluate(() => window.__showSlide?.(1));
    await waitForRender(page);
    await expect(slideContainer(page)).toContainText("Slide two");
    await expect(slideContainer(page)).not.toContainText("Slide one");

    await page.evaluate(() => window.__showSlide?.(2));
    await waitForRender(page);
    await expect(slideContainer(page)).toContainText("Slide three");
  });

  test("reports the deck's slide count", async ({ page }) => {
    await openSlide(page, "basic.pptx", 0);
    expect(await page.evaluate(() => window.__slideCount)).toBe(3);
  });
});

test.describe("wheel over a shape in a zoomed viewer", () => {
  const SHAPE = '[data-pptx-node-id="5"]';
  const INSET = 20;
  const ZOOM = 1.5;

  async function openZoomed(page: Page) {
    await page.goto("/viewer.html?file=graphic-frames.pptx");
    await page.waitForFunction(
      () =>
        window.__viewerLoaded === true || window.__renderError !== undefined,
    );
    expect(await page.evaluate(() => window.__renderError)).toBeUndefined();
    await page.evaluate((zoom) => window.__viewerStore!.setZoom(zoom), ZOOM);

    const box = (await page.locator(SHAPE).boundingBox())!;
    const point = { x: box.x + INSET, y: box.y + INSET };
    // The shape has no text over it, so the wheel lands on its SVG path.
    expect(
      await page.evaluate(
        ({ x, y }) => document.elementFromPoint(x, y) instanceof SVGElement,
        point,
      ),
    ).toBe(true);
    await page.mouse.move(point.x, point.y);
    return point;
  }

  test("scrolls the slide before it changes slides", async ({ page }) => {
    await openZoomed(page);
    await page.mouse.wheel(0, 100);

    await expect
      .poll(() =>
        page
          .locator("[data-presentation-slide]")
          .evaluate((scroller) => scroller.scrollTop),
      )
      .toBeGreaterThan(0);
    expect(
      await page.evaluate(() => window.__viewerStore!.getState().activeSlideId),
    ).toBe("ppt/slides/slide1.xml");
  });

  test("zooms around the pointer", async ({ page }) => {
    const point = await openZoomed(page);
    await page.keyboard.down("Control");
    await page.mouse.wheel(0, -100);
    await page.keyboard.up("Control");

    await expect
      .poll(async () => {
        const zoom = await page.evaluate(
          () => window.__viewerStore!.getState().zoom,
        );
        const box = (await page.locator(SHAPE).boundingBox())!;
        const inset = (INSET * zoom) / ZOOM;
        return zoom > ZOOM
          ? Math.hypot(box.x + inset - point.x, box.y + inset - point.y)
          : Number.NaN;
      })
      .toBeLessThan(2);
  });
});
