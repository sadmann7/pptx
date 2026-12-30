/** The message the docs show when an action can't be done. */
import { expect, test, type Page } from "@playwright/test";

const CHART = "2";
const RECTANGLE = "5";
const SLIDE_LINK = "6";

const overlay = (page: Page) => page.locator("[data-presentation-selection]");
const messages = (page: Page) => page.locator("[data-sonner-toast]");

async function open(page: Page): Promise<void> {
  await page.goto("/slide-editor.html?file=graphic-frames.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  await page.evaluate(() => window.__editStore!.setZoom(0.4));
}

async function select(page: Page, ids: string[]): Promise<void> {
  for (const [index, id] of ids.entries()) {
    await page
      .locator(`[data-presentation-slide] [data-pptx-node-id="${id}"]`)
      .click({ force: true, modifiers: index > 0 ? ["Shift"] : [] });
  }
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
}

const readNodes = (page: Page) =>
  page.evaluate(() =>
    window.__editStore!.getActiveSlide()!.nodes.map((node) => node.id),
  );

const stallLoad = (page: Page) =>
  page.evaluate(() => {
    const unread = new Blob();
    unread.arrayBuffer = () => new Promise(() => {});
    void window.__editStore!.load(unread, { readOnly: false });
  });

test.describe("copying what can't be copied", () => {
  for (const { key, action } of [
    { key: "c", action: "copy" },
    { key: "x", action: "cut" },
  ]) {
    test(`says so when ${action} takes nothing`, async ({ page }) => {
      await open(page);
      const all = await readNodes(page);
      await select(page, [SLIDE_LINK]);
      await page.keyboard.press(`ControlOrMeta+${key}`);
      await expect(messages(page)).toHaveCount(1);
      await expect(messages(page)).toContainText(
        `Couldn't ${action} this object`,
      );
      await expect(overlay(page)).toBeFocused();
      expect(await readNodes(page)).toEqual(all);
    });

    test(`counts what ${action} leaves out`, async ({ page }) => {
      await open(page);
      await select(page, [RECTANGLE, SLIDE_LINK]);
      await page.keyboard.press(`ControlOrMeta+${key}`);
      await expect(messages(page)).toHaveCount(1);
      await expect(messages(page)).toContainText(
        `Couldn't ${action} 1 of 2 objects`,
      );
    });
  }

  test("stays quiet when everything is copied", async ({ page }) => {
    await open(page);
    await select(page, [RECTANGLE]);
    await page.keyboard.press("ControlOrMeta+c");
    await select(page, [SLIDE_LINK]);
    await page.keyboard.press("ControlOrMeta+c");
    await expect(messages(page)).toHaveCount(1);
  });
});

for (const key of ["ControlOrMeta+x", "Delete"]) {
  test(`${key} says so when the objects can't be removed`, async ({ page }) => {
    await open(page);
    const all = await readNodes(page);
    await select(page, [RECTANGLE, CHART]);
    await stallLoad(page);
    await page.keyboard.press(key);
    await expect(messages(page)).toHaveCount(1);
    await expect(messages(page)).toHaveText("Couldn't delete the selection");
    expect(await readNodes(page)).toEqual(all);
  });
}

test("Delete in the shape menu says so once when it fails", async ({
  page,
}) => {
  await open(page);
  await select(page, [RECTANGLE]);
  await stallLoad(page);
  await page
    .locator(`[data-presentation-slide] [data-pptx-node-id="${RECTANGLE}"]`)
    .click({ button: "right", force: true });
  await page.getByRole("menuitem", { name: "Delete" }).click();
  await expect(messages(page)).toHaveCount(1);
  await expect(messages(page)).toHaveText("Couldn't delete the selection");
});

test("undo and redo say so when they fail, and can be tried again", async ({
  page,
}) => {
  await open(page);
  const original = await readNodes(page);
  await page.evaluate(
    async ([nodeId]) => {
      const store = window.__editStore!;
      const slideId = store.getActiveSlide()!.id;
      const op = { type: "deleteNode" as const, slideId, nodeId };
      const result = await store.edit(op);
      const { undo } = result;
      result.undo = () => {
        result.undo = () => {
          undo();
          op.nodeId = "missing";
        };
        throw new Error("internal detail");
      };
    },
    [RECTANGLE],
  );
  const edited = await readNodes(page);
  await overlay(page).focus();

  await page.keyboard.press("ControlOrMeta+z");
  await expect(messages(page)).toHaveText("Couldn't undo the last change");
  expect(await readNodes(page)).toEqual(edited);

  await page.getByRole("button", { name: "Undo" }).click();
  await expect.poll(() => readNodes(page)).toEqual(original);

  await overlay(page).focus();
  await page.keyboard.press("ControlOrMeta+Shift+z");
  await expect(
    messages(page).filter({ hasText: "Couldn't redo the last change" }),
  ).toHaveCount(1);
  await page.getByRole("button", { name: "Redo" }).click();
  await expect(
    messages(page).filter({ hasText: "Couldn't redo the last change" }),
  ).toHaveCount(2);
});

test("Copy Page says so when the page can't be read", async ({ page }) => {
  await page.route("**/page.md", (route) => route.fulfill({ status: 500 }));
  await page.goto("/playground.html");
  await page.getByRole("button", { name: "Copy Page" }).click();
  await expect(messages(page)).toHaveText("Couldn't copy the page");
});

test("the playground says so when a deck can't be downloaded", async ({
  page,
}) => {
  await page.route("**/assets/worst-case/one.pptx", (route) =>
    route.fulfill({ status: 404, body: "Not found" }),
  );
  await page.goto("/playground.html?data=one");
  await expect(messages(page)).toHaveText("Couldn't open One slide");
  await expect(page.getByText("No presentation open")).toBeVisible();
});
