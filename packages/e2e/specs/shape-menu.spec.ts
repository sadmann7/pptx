/** The docs editor's shape menus, opened and used from the keyboard. */
import { expect, test, type Page } from "@playwright/test";

// Room for a menu to open below the shape it belongs to.
test.use({ viewport: { width: 1280, height: 1000 } });

const overlay = (page: Page) => page.locator("[data-presentation-selection]");
const shape = (page: Page, id: string) =>
  page.locator(`[data-presentation-slide] [data-pptx-node-id="${id}"]`);
const menu = (page: Page) => page.getByRole("menu", { name: "Shape" });

async function open(page: Page, deck: string): Promise<void> {
  await page.goto(`/slide-editor.html?file=${deck}`);
  await page.waitForFunction(() => window.__editingReady === true);
  await page.evaluate(() => window.__editStore!.setZoom(0.4));
  await expect(overlay(page)).toHaveAttribute("data-mode", "idle");
}

test("Shift+F10 opens the menu at the selected shape", async ({
  page,
  browserName,
}) => {
  test.skip(
    browserName !== "chromium",
    "Playwright's keys open no context menu in the others",
  );
  await open(page, "word-art.pptx");
  await overlay(page).focus();
  await page.keyboard.press("Tab");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
  await page.keyboard.press("Shift+F10");
  await expect(menu(page)).toBeVisible();

  const box = (await shape(page, "2").boundingBox())!;
  const { x, y } = (await menu(page).boundingBox())!;
  expect(x).toBeGreaterThanOrEqual(box.x);
  expect(x).toBeLessThanOrEqual(box.x + box.width);
  expect(y).toBeGreaterThanOrEqual(box.y);
  expect(y).toBeLessThanOrEqual(box.y + box.height);

  await page.keyboard.press("Escape");
  await expect(menu(page)).toBeHidden();
  await expect(overlay(page)).toBeFocused();
});

test("Shift+F10 opens the menu in view when the shape is scrolled away", async ({
  page,
  browserName,
}) => {
  test.skip(
    browserName !== "chromium",
    "Playwright's keys open no context menu in the others",
  );
  await open(page, "word-art.pptx");
  await page.addStyleTag({
    content:
      "[data-slot=presentation-viewport] { width: 500px; height: 300px; overflow: auto }",
  });
  await overlay(page).focus();
  await page.keyboard.press("Tab");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
  const viewport = page.locator("[data-slot=presentation-viewport]");
  await page.evaluate(() => window.__editStore!.setZoom(3));
  await viewport.evaluate((element) => {
    element.scrollTop = element.scrollHeight;
    element.scrollLeft = element.scrollWidth;
  });
  await page.keyboard.press("Shift+F10");
  await expect(menu(page)).toBeVisible();

  const box = (await viewport.boundingBox())!;
  const { x, y } = (await menu(page).boundingBox())!;
  expect(x).toBeGreaterThanOrEqual(box.x);
  expect(x).toBeLessThanOrEqual(box.x + box.width);
  expect(y).toBeGreaterThanOrEqual(box.y);
  expect(y).toBeLessThanOrEqual(box.y + box.height + 10);
});

test("choosing a shape from the keyboard moves focus to the slide", async ({
  page,
}) => {
  await open(page, "word-art.pptx");
  await page.getByRole("button", { name: "Shape", exact: true }).focus();
  await page.keyboard.press("Enter");
  await expect(
    menu(page).getByRole("menuitem", { name: "Rectangle", exact: true }),
  ).toBeFocused();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(menu(page)).toHaveCount(0);
  await expect(overlay(page)).toBeFocused();
});

test("closing the shape list without choosing returns focus to its button", async ({
  page,
}) => {
  await open(page, "word-art.pptx");
  const button = page.getByRole("button", { name: "Shape", exact: true });
  await button.focus();
  await page.keyboard.press("Enter");
  await expect(
    menu(page).getByRole("menuitem", { name: "Rectangle", exact: true }),
  ).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(menu(page)).toHaveCount(0);
  await expect(button).toBeFocused();
});

test("Edit text is off for arched text, which can't be edited in place", async ({
  page,
}) => {
  await open(page, "word-art.pptx");
  const editText = menu(page).getByRole("menuitem", { name: "Edit text" });

  await shape(page, "2").click({ button: "right", force: true });
  await expect(editText).toHaveAttribute("aria-disabled", "true");
  await page.keyboard.press("Escape");
  await expect(menu(page)).toHaveCount(0);

  await shape(page, "3").click({ button: "right", force: true });
  await expect(editText).not.toHaveAttribute("aria-disabled", "true");
  await editText.click();
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
});
