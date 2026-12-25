import { expect, test } from "@playwright/test";

// Strict Mode runs every effect's cleanup once before the list is used.
test("thumbnails follow their list's width in Strict Mode", async ({
  page,
}) => {
  await page.goto("/thumbnails.html?file=basic.pptx&strict");
  await page.waitForFunction(
    () =>
      window.__thumbnailsReady === true || window.__renderError !== undefined,
  );
  expect(await page.evaluate(() => window.__renderError)).toBeUndefined();

  const shape = page.locator('#thumbnail-list [data-pptx-node-id="2"]').first();
  await expect(shape).toBeVisible();
  const { width } = (await shape.boundingBox())!;

  await page.locator("#thumbnail-list").evaluate((list) => {
    list.style.width = "360px";
  });
  await expect
    .poll(async () => (await shape.boundingBox())!.width)
    .toBeGreaterThan(width * 1.5);
});
