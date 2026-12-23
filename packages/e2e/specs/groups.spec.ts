/** Grouping, ungrouping, and working on a shape inside a group. */
import { expect, test, type Page } from "@playwright/test";

// Room for the whole slide below the harness toolbar, which WebKit wraps more.
test.use({ viewport: { width: 1280, height: 1000 } });

async function open(page: Page) {
  await page.goto("/editing.html?file=groups.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  await expect(overlay(page)).toHaveAttribute("data-mode", "idle");
}

const overlay = (page: Page) => page.locator("[data-presentation-selection]");

const shape = (page: Page, id: string) =>
  page
    .locator(
      `[data-presentation-slide] :is([data-pptx-node-id="${id}"], [data-pptx-child-id="${id}"])`,
    )
    .first();

async function centerOf(page: Page, id: string) {
  const box = (await shape(page, id).boundingBox())!;
  return { x: box.x + box.width / 2, y: box.y + box.height / 2 };
}

async function click(
  page: Page,
  id: string,
  modifiers: "Shift"[] = [],
): Promise<void> {
  const { x, y } = await centerOf(page, id);
  for (const key of modifiers) await page.keyboard.down(key);
  await page.mouse.click(x, y);
  for (const key of modifiers) await page.keyboard.up(key);
}

const expectSelected = (page: Page, nodeIds: string[], mode = "selected") =>
  expect
    .poll(async () => {
      const state = JSON.parse(
        (await page.getByTestId("state").textContent())!,
      );
      return { mode: state.mode, nodeIds: state.nodeIds };
    })
    .toEqual({ mode, nodeIds });

// The ids on the slide, with a group's shapes nested after its own id.
const readOutline = (page: Page) =>
  page.evaluate(() => {
    const visit = (element: Element): unknown[] =>
      [...element.children]
        .filter((child) => /^(sp|grpSp)$/.test(child.localName))
        .map((child) => {
          const id = child
            .getElementsByTagName("p:cNvPr")[0]
            .getAttribute("id");
          return child.localName === "grpSp" ? [id, ...visit(child)] : id;
        });
    const { presentation } = window.__editStore!.getState();
    const root = presentation!.sourcePackage!.getXmlRoot(
      presentation!.slides[0].id,
    )!;
    return visit(root.element!.getElementsByTagName("p:spTree")[0]);
  });

async function reopen(page: Page) {
  await page.evaluate(async () => {
    const store = window.__editStore!;
    const saved = await store.save();
    await store.load(saved.slice().buffer, {
      readOnly: false,
      embedFonts: false,
    });
  });
  await expect(overlay(page)).toHaveAttribute("data-mode", "idle");
}

const TURNED = ["10", "11", "12"];
const NESTED = ["20", "21", ["22", "23", "24"]];
const OUTLINE = ["2", "3", "4", TURNED, NESTED];

test("groups the selected shapes, moves them together, and ungroups them", async ({
  page,
}) => {
  await open(page);
  const before = await centerOf(page, "3");
  await click(page, "2");
  await expect(page.getByTestId("group")).toBeDisabled();
  await click(page, "3", ["Shift"]);
  await expectSelected(page, ["2", "3"]);
  await page.keyboard.press("ControlOrMeta+g");
  await expectSelected(page, ["25"]);
  await expect
    .poll(() => readOutline(page))
    .toEqual([["25", "2", "3"], "4", TURNED, NESTED]);
  expect(await centerOf(page, "3")).toEqual(before);

  await page.keyboard.press("Shift+ArrowDown");
  await expect
    .poll(async () => (await centerOf(page, "3")).y)
    .toBeGreaterThan(before.y + 1);
  await page.keyboard.press("ControlOrMeta+Shift+g");
  await expectSelected(page, ["2", "3"]);
  await expect.poll(() => readOutline(page)).toEqual(OUTLINE);

  for (let step = 0; step < 3; step++)
    await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readOutline(page)).toEqual(OUTLINE);
  await expect.poll(() => centerOf(page, "3")).toEqual(before);
});

test("ungrouping a turned group leaves its shapes where they are", async ({
  page,
}) => {
  await open(page);
  const before = await shape(page, "12").boundingBox();
  await click(page, "11");
  await expectSelected(page, ["10"]);
  await page.getByTestId("ungroup").click();
  await expectSelected(page, ["11", "12"]);
  const after = (await shape(page, "12").boundingBox())!;
  for (const key of ["x", "y", "width", "height"] as const)
    expect(after[key]).toBeCloseTo(before![key], 0);
});

test("a click picks the group, then the shape inside, then its text", async ({
  page,
}) => {
  await open(page);
  await click(page, "24");
  await expectSelected(page, ["20"]);
  await click(page, "24");
  await expectSelected(page, ["22"]);
  await expect(page.locator("[data-presentation-group-outline]")).toBeVisible();
  await click(page, "24");
  await expectSelected(page, ["24"]);
  await click(page, "23");
  await expectSelected(page, ["23"]);
  await click(page, "23");
  await expectSelected(page, ["23"], "text");
  await page.keyboard.press("Escape");
  await click(page, "2");
  await expectSelected(page, ["2"]);
  await click(page, "23");
  await expectSelected(page, ["20"]);
});

test("a shape dragged inside a turned group follows the pointer and stays on export", async ({
  page,
}) => {
  await open(page);
  await click(page, "11");
  await click(page, "11");
  await expectSelected(page, ["11"]);
  const from = await centerOf(page, "11");
  const other = await centerOf(page, "12");
  await page.mouse.move(from.x, from.y);
  await page.mouse.down();
  await page.keyboard.down("Alt");
  await page.mouse.move(from.x + 40, from.y - 30, { steps: 5 });
  const isAtPointer = async () => {
    const at = await centerOf(page, "11");
    expect(at.x).toBeCloseTo(from.x + 40, 0);
    expect(at.y).toBeCloseTo(from.y - 30, 0);
  };
  await expect(isAtPointer).toPass();
  await page.mouse.up();
  await page.keyboard.up("Alt");
  await expect
    .poll(() => page.evaluate(() => window.__editStore!.isDirty()))
    .toBe(true);
  await expect(isAtPointer).toPass();
  await reopen(page);
  await isAtPointer();
  const otherAfter = await centerOf(page, "12");
  expect(otherAfter.x).toBeCloseTo(other.x, 0);
  expect(otherAfter.y).toBeCloseTo(other.y, 0);
});

test("text inside a group is edited, undone, and exported", async ({
  page,
}) => {
  await open(page);
  const { x, y } = await centerOf(page, "12");
  await page.mouse.dblclick(x, y);
  await expectSelected(page, ["12"], "text");
  await page.keyboard.press("End");
  await page.keyboard.type(" edited");
  await page.keyboard.press("Escape");
  await expectSelected(page, ["12"]);
  await expect(shape(page, "12")).toHaveText("Shape 12 edited");
  await page.keyboard.press("ControlOrMeta+z");
  await expect(shape(page, "12")).toHaveText("Shape 12");
  await page.keyboard.press("ControlOrMeta+Shift+z");
  await expect(shape(page, "12")).toHaveText("Shape 12 edited");
  await reopen(page);
  await expect(shape(page, "12")).toHaveText("Shape 12 edited");
  expect(await readOutline(page)).toEqual(OUTLINE);
});

test("the keyboard alone reaches a shape inside a group", async ({ page }) => {
  await open(page);
  await click(page, "4");
  await page.keyboard.press("Tab");
  await expectSelected(page, ["10"]);
  await page.keyboard.press("Enter");
  await expectSelected(page, ["11"]);
  await expect(page.getByText("Rect 11 in Group 10 selected")).toBeAttached();
  await page.keyboard.press("Tab");
  await expectSelected(page, ["12"]);
  await page.keyboard.press("Enter");
  await expectSelected(page, ["12"], "text");
  await page.keyboard.press("Escape");
  await expectSelected(page, ["12"]);
  await page.keyboard.press("Tab");
  await expectSelected(page, ["10"]);
  await page.keyboard.press("Enter");
  await page.keyboard.press("Escape");
  await expectSelected(page, ["10"]);
  await page.keyboard.press("Escape");
  await expectSelected(page, [], "idle");
});

test("deleting the shapes in a group one by one removes the group", async ({
  page,
}) => {
  await open(page);
  await click(page, "11");
  await page.keyboard.press("Enter");
  await expectSelected(page, ["11"]);
  await page.keyboard.press("Delete");
  await expect
    .poll(() => readOutline(page))
    .toEqual(["2", "3", "4", ["10", "12"], NESTED]);
  await click(page, "12");
  await click(page, "12");
  await expectSelected(page, ["12"]);
  await page.keyboard.press("Delete");
  await expect.poll(() => readOutline(page)).toEqual(["2", "3", "4", NESTED]);
  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readOutline(page)).toEqual(OUTLINE);
});

test.describe("touch", () => {
  test.use({ hasTouch: true });

  test("taps go into a group", async ({ page }) => {
    await open(page);
    const other = await centerOf(page, "11");
    await page.touchscreen.tap(other.x, other.y);
    await expectSelected(page, ["10"]);
    const { x, y } = await centerOf(page, "12");
    await page.touchscreen.tap(x, y);
    await expectSelected(page, ["12"]);
    await page.touchscreen.tap(x, y);
    await expectSelected(page, ["12"], "text");
  });
});
