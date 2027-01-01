/** Selecting, cutting, copying and pasting objects that keep their data in parts of their own. */
import { expect, test, type Page } from "@playwright/test";

// Room for the whole slide below the harness toolbar, which WebKit wraps more.
test.use({ viewport: { width: 1280, height: 1000 } });

const CHART = "2";
const SMART_ART = "3";
const SHEET = "4";
const RECTANGLE = "5";
const SLIDE_LINK = "6";

const overlay = (page: Page) => page.locator("[data-presentation-selection]");

async function open(page: Page) {
  await page.goto("/editing.html?file=graphic-frames.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  await expect(overlay(page)).toHaveAttribute("data-mode", "idle");
}

async function select(page: Page, ids: string[]): Promise<void> {
  for (const [index, id] of ids.entries()) {
    const box = (await page
      .locator(`[data-presentation-slide] [data-pptx-node-id="${id}"]`)
      .first()
      .boundingBox())!;
    if (index > 0) await page.keyboard.down("Shift");
    await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
    if (index > 0) await page.keyboard.up("Shift");
  }
  await expectSelected(page, ids);
}

const readSelected = async (page: Page): Promise<string[]> =>
  JSON.parse((await page.getByTestId("state").textContent())!).nodeIds ?? [];

const expectSelected = (page: Page, ids: string[]) =>
  expect.poll(() => readSelected(page)).toEqual(ids);

const readNodes = (page: Page) =>
  page.evaluate(() =>
    window.__editStore!.getActiveSlide()!.nodes.map((node) => node.id),
  );

const canUndo = (page: Page) =>
  page.evaluate(() => window.__editStore!.canUndo());

for (const { name, ids, drawn } of [
  { name: "a chart", ids: [CHART], drawn: "canvas, svg" },
  { name: "SmartArt", ids: [SMART_ART], drawn: "text=Build" },
  { name: "an embedded sheet", ids: [SHEET], drawn: "img" },
  {
    name: "all of them with a shape",
    ids: [CHART, SMART_ART, SHEET, RECTANGLE],
    drawn: "canvas, svg",
  },
]) {
  test(`cuts and pastes ${name} in one undo step each`, async ({ page }) => {
    await open(page);
    const all = await readNodes(page);
    const rest = all.filter((id) => !ids.includes(id));
    await select(page, ids);

    await page.keyboard.press("ControlOrMeta+x");
    await expect.poll(() => readNodes(page)).toEqual(rest);
    await page.keyboard.press("ControlOrMeta+v");
    await expect.poll(() => readNodes(page)).toHaveLength(all.length);

    const pasted = (await readNodes(page)).slice(rest.length);
    await expectSelected(page, pasted);
    await expect(
      page
        .locator(`[data-presentation-slide] [data-pptx-node-id="${pasted[0]}"]`)
        .locator(drawn)
        .first(),
    ).toBeVisible();

    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => readNodes(page)).toEqual(rest);
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => readNodes(page)).toEqual(all);
    expect(await canUndo(page)).toBe(false);
  });
}

test("reports no text style for SmartArt, whose text it can't format", async ({
  page,
}) => {
  const readBold = async () =>
    JSON.parse((await page.getByTestId("state").textContent())!).bold;
  await open(page);
  await select(page, [SMART_ART]);
  expect(await readBold()).toBeNull();

  await page.keyboard.press("Escape");
  await page.getByTestId("text-box").click();
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
  await page.keyboard.type("Text");
  await page.keyboard.press("Escape");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
  expect(await readBold()).toBe(false);
});

test("cut leaves in place what it can't copy", async ({ page }) => {
  await open(page);
  const all = await readNodes(page);
  await select(page, [RECTANGLE, SLIDE_LINK]);
  await page.keyboard.press("ControlOrMeta+x");
  await expect
    .poll(() => readNodes(page))
    .toEqual(all.filter((id) => id !== RECTANGLE));
  await expectSelected(page, [SLIDE_LINK]);
});

test("cutting and pasting nothing leaves no undo step", async ({ page }) => {
  await open(page);
  const all = await readNodes(page);
  await select(page, [SLIDE_LINK]);
  await page.keyboard.press("ControlOrMeta+x");
  await page.keyboard.press("ControlOrMeta+v");

  await page.keyboard.press("Escape");
  await select(page, [RECTANGLE]);
  await page.keyboard.press("ControlOrMeta+c");
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(() => readNodes(page)).toHaveLength(all.length + 1);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readNodes(page)).toEqual(all);
  expect(await canUndo(page)).toBe(false);
});

const readX = (page: Page) =>
  page.evaluate(() =>
    window.__editStore!.getActiveSlide()!.nodes.map((node) => node.position.x),
  );

for (const isUndone of [false, true]) {
  test(`pastes a cut shape ${isUndone ? "beside the original once the cut is undone" : "where it was, and the next one beside it"}`, async ({
    page,
  }) => {
    await open(page);
    const all = await readNodes(page);
    const x = (await readX(page))[all.indexOf(RECTANGLE)];
    await select(page, [RECTANGLE]);
    await page.keyboard.press("ControlOrMeta+x");
    await expect.poll(() => readNodes(page)).toHaveLength(all.length - 1);
    if (isUndone) {
      await page.keyboard.press("ControlOrMeta+z");
      await expect.poll(() => readNodes(page)).toEqual(all);
    }

    await page.keyboard.press("ControlOrMeta+v");
    await page.keyboard.press("ControlOrMeta+v");
    await expect
      .poll(() => readX(page))
      .toHaveLength(all.length + (isUndone ? 2 : 1));
    expect((await readX(page)).slice(-2)).toEqual(
      isUndone ? [x + 10, x + 20] : [x, x + 10],
    );
  });
}

test("pastes a cut shape where it was after a new shape takes its id", async ({
  page,
}) => {
  await open(page);
  const addShape = (position: { x: number; y: number }) =>
    page.evaluate(async (position) => {
      const store = window.__editStore!;
      await store.edit({
        type: "addShape",
        slideId: store.getActiveSlide()!.id,
        geometry: "rect",
        position,
      });
    }, position);
  await addShape({ x: 40, y: 40 });
  const cutId = (await readNodes(page)).at(-1)!;
  await select(page, [cutId]);

  await page.keyboard.press("ControlOrMeta+x");
  await expect.poll(() => readNodes(page)).not.toContain(cutId);
  await addShape({ x: 5, y: 5 });
  const nodeIds = await readNodes(page);
  expect(nodeIds).toContain(cutId);
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(() => readNodes(page)).toHaveLength(nodeIds.length + 1);
  expect((await readX(page)).at(-1)).toBe(40);
});

test("pastes beside a cut shape that undo and redo brought back", async ({
  page,
}) => {
  await open(page);
  const all = await readNodes(page);
  await page.evaluate(async () => {
    const store = window.__editStore!;
    await store.edit({
      type: "addShape",
      slideId: store.getActiveSlide()!.id,
      geometry: "rect",
      position: { x: 40, y: 40 },
    });
  });
  const id = (await readNodes(page)).at(-1)!;
  await select(page, [id]);
  await page.keyboard.press("ControlOrMeta+x");
  await expect.poll(() => readNodes(page)).toEqual(all);
  await page.evaluate(async () => {
    const store = window.__editStore!;
    await store.undo();
    await store.undo();
    await store.redo();
  });
  await expect.poll(() => readNodes(page)).toEqual([...all, id]);

  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(() => readNodes(page)).toHaveLength(all.length + 2);
  expect((await readX(page)).at(-1)).toBe(50);
});

for (const { name, key, offset } of [
  { name: "copies", key: "c", offset: 10 },
  { name: "cuts", key: "x", offset: 0 },
]) {
  test(`${name} a shape after Escape ends editing its text`, async ({
    page,
  }) => {
    await open(page);
    const all = await readNodes(page);
    await page.getByTestId("text-box").click();
    await expect(overlay(page)).toHaveAttribute("data-mode", "text");
    await page.keyboard.type("Text");
    await page.keyboard.press("Escape");
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    await expect(overlay(page)).toBeFocused();
    const edited = await readNodes(page);
    const x = (await readX(page)).at(-1)!;

    await page.keyboard.press(`ControlOrMeta+${key}`);
    const rest = key === "x" ? all : edited;
    await expect.poll(() => readNodes(page)).toEqual(rest);
    await page.keyboard.press("ControlOrMeta+v");
    await expect.poll(() => readNodes(page)).toHaveLength(rest.length + 1);
    expect((await readX(page)).at(-1)).toBe(x + offset);
  });
}

test("copies a shape from a toolbar button after Escape ends editing its text", async ({
  page,
}) => {
  await open(page);
  await page.getByTestId("text-box").click();
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
  await page.keyboard.type("Text");
  await page.keyboard.press("Escape");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
  const edited = await readNodes(page);

  await page.getByTestId("italic").focus();
  await page.keyboard.press("ControlOrMeta+c");
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(() => readNodes(page)).toHaveLength(edited.length + 1);
});

test("copies a shape after Escape leaves its text selected", async ({
  page,
}) => {
  await open(page);
  await page.getByTestId("text-box").click();
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
  await page.keyboard.type("Text");
  await page.keyboard.press("Escape");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
  const edited = await readNodes(page);
  await page.keyboard.press("Enter");
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.press("Escape");
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");

  await page.keyboard.press("ControlOrMeta+c");
  await page.keyboard.press("ControlOrMeta+v");
  await expect.poll(() => readNodes(page)).toHaveLength(edited.length + 1);
});

for (const contentEditable of ["true", "false"]) {
  test(`leaves selected page text to the browser with a toolbar button focused, contenteditable ${contentEditable}`, async ({
    page,
  }) => {
    await open(page);
    const all = await readNodes(page);
    await select(page, [RECTANGLE]);
    await page.evaluate((contentEditable) => {
      const notes = document.createElement("div");
      notes.id = "notes";
      notes.contentEditable = contentEditable;
      notes.textContent = "Notes";
      document.body.append(notes);
      notes.focus();
      getSelection()!.selectAllChildren(notes);
      window.addEventListener("cut", (event) => {
        notes.dataset.prevented = String(event.defaultPrevented);
      });
    }, contentEditable);
    await page.getByTestId("italic").focus();
    await page.keyboard.press("ControlOrMeta+x");
    await expect(page.locator("#notes")).toHaveAttribute(
      "data-prevented",
      "false",
    );
    expect(await readNodes(page)).toEqual(all);
  });
}

test("reports where WebKit sends a cut after focus leaves selected page text", async ({
  page,
  browserName,
}) => {
  test.skip(browserName !== "webkit");
  await open(page);
  await select(page, [RECTANGLE]);
  const seen: unknown[] = [];
  for (const order of ["select, focus", "focus, select"]) {
    await page.evaluate((order) => {
      document.querySelector("#notes")?.remove();
      const notes = document.createElement("div");
      notes.id = "notes";
      notes.textContent = "Notes";
      document.body.append(notes);
      const italic = document.querySelector<HTMLElement>(
        "[data-testid=italic]",
      )!;
      const describe = (target: EventTarget | null) =>
        target instanceof HTMLElement
          ? `${target.tagName}#${target.id || target.dataset.testid}`
          : String(target);
      if (order === "focus, select") italic.focus();
      getSelection()!.selectAllChildren(notes);
      if (order === "select, focus") italic.focus();
      window.addEventListener(
        "copy",
        (event) => {
          const selection = getSelection()!;
          notes.dataset.seen = [
            `target ${describe(event.target)}`,
            `active ${describe(document.activeElement)}`,
            `selection ${selection.type} ${selection.anchorNode?.nodeName} "${selection}"`,
          ].join(", ");
        },
        { capture: true, once: true },
      );
    }, order);
    await page.keyboard.press("ControlOrMeta+c");
    await expect(page.locator("#notes")).toHaveAttribute("data-seen", /.+/);
    seen.push([order, await page.locator("#notes").getAttribute("data-seen")]);
  }
  expect(seen).toEqual([]);
});
