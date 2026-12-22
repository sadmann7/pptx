/**
 * Links, highlight, vertical alignment and autofit. Autofit is fitted by measuring
 * laid-out text, which happy-dom doesn't do.
 */
import { expect, test, type Page } from "@playwright/test";

async function open(page: Page) {
  await page.goto("/editing.html?file=text-box.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  await expect(page.locator("[data-presentation-selection]")).toBeVisible();
}

const overlay = (page: Page) => page.locator("[data-presentation-selection]");

async function select(page: Page, nodeId: string) {
  const node = page.locator(`[data-pptx-node-id="${nodeId}"]`);
  await node.scrollIntoViewIfNeeded();
  const box = (await node.boundingBox())!;
  await page.mouse.click(box.x + box.width - 6, box.y + box.height - 6);
  await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
}

async function edit(page: Page, nodeId: string) {
  await select(page, nodeId);
  await page.keyboard.press("Enter");
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
}

async function clickRun(page: Page, nodeId: string, text: string) {
  const run = page
    .locator(`[data-pptx-node-id="${nodeId}"] [data-pptx-r]`)
    .filter({ hasText: text });
  const box = (await run.boundingBox())!;
  await page.mouse.click(box.x + box.width / 2, box.y + box.height / 2);
}

const readState = (page: Page) =>
  page
    .getByTestId("state")
    .textContent()
    .then((text) => JSON.parse(text!));

// Each run as its text, followed by its link and highlight.
const readRuns = (page: Page, nodeId: string) =>
  page
    .locator(`[data-pptx-node-id="${nodeId}"] [data-pptx-r]`)
    .evaluateAll((runs) =>
      runs.map((run) =>
        [
          run.textContent,
          run.getAttribute("href"),
          (run as HTMLElement).style.backgroundColor,
        ]
          .filter(Boolean)
          .join("|"),
      ),
    );

function readBox(page: Page, nodeId: string) {
  return page.evaluate((id) => {
    const node = window
      .__editStore!.getActiveSlide()!
      .nodes.find((candidate) => candidate.id === id) as unknown as {
      position: { x: number; y: number };
      size: { w: number; h: number };
      source: { element: Element };
    };
    const bodyPr = node.source.element.getElementsByTagName("a:bodyPr")[0];
    const fit = bodyPr.firstElementChild;
    return {
      top: node.position.y,
      height: node.size.h,
      bottom: node.position.y + node.size.h,
      anchor: bodyPr.getAttribute("anchor"),
      autofit: fit?.localName ?? null,
      fontScale: Number(fit?.getAttribute("fontScale") ?? 100000) / 1000,
    };
  }, nodeId);
}

const DOCS = "the docs|https://pptx.diceui.com/docs";
const EXAMPLE = "https://example.com/";
const PARAGRAPH = "Several words that take up more than one line of the box. ";

test("shows and keeps the links and highlight a deck has", async ({ page }) => {
  await open(page);
  await edit(page, "2");
  await clickRun(page, "2", "the docs");
  await expect
    .poll(() => readState(page))
    .toMatchObject({ link: "https://pptx.diceui.com/docs", highlight: null });
  await clickRun(page, "2", "this");
  await expect
    .poll(() => readState(page))
    .toMatchObject({ link: null, highlight: "#00FF00" });
  await page.keyboard.press("End");
  await page.keyboard.type("!");
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readRuns(page, "2"))
    .toEqual(["Read ", DOCS, " and ", "this!|rgb(0, 255, 0)"]);
});

test("a caret changes the whole link it is in", async ({ page }) => {
  await open(page);
  await edit(page, "2");
  await clickRun(page, "2", "the docs");
  await page.getByTestId("link").click();
  await expect
    .poll(async () => (await readRuns(page, "2"))[1])
    .toBe(`the docs|${EXAMPLE}`);
  await page.getByTestId("unlink").click();
  await expect
    .poll(async () => (await readRuns(page, "2"))[1])
    .toBe("the docs");

  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await readRuns(page, "2"))[1]).toBe(DOCS);
});

test("links and highlights the word at the caret", async ({ page }) => {
  await open(page);
  await edit(page, "4");
  await clickRun(page, "4", "Stays");
  await page.getByTestId("link").click();
  await page.getByTestId("highlight").click();
  await expect
    .poll(() => readRuns(page, "4"))
    .toEqual([`Stays|${EXAMPLE}|rgb(255, 255, 0)`]);
  await expect
    .poll(() => readState(page))
    .toMatchObject({ mode: "text", link: EXAMPLE, highlight: "#FFFF00" });
});

test("adds the address as text where there is no word", async ({ page }) => {
  await open(page);
  await edit(page, "4");
  await page.keyboard.press("End");
  await page.keyboard.type(" see ");
  await page.getByTestId("link").click();
  await expect
    .poll(() => readRuns(page, "4"))
    .toEqual(["Stays see ", `${EXAMPLE}|${EXAMPLE}`]);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readRuns(page, "4")).toEqual(["Stays"]);
});

test("a box that resizes grows with its text and back", async ({ page }) => {
  await open(page);
  await edit(page, "2");
  const before = await readBox(page, "2");
  await page.keyboard.press("End");
  await page.keyboard.insertText(` ${PARAGRAPH.repeat(2)}`);
  await page.keyboard.press("Escape");
  await expect
    .poll(async () => (await readBox(page, "2")).height)
    .toBeGreaterThan(before.height * 1.5);
  const after = await readBox(page, "2");
  expect(after.top).toBeCloseTo(before.top, 1);
  const shape = page.locator('[data-pptx-node-id="2"]');
  const last = (await shape.locator("[data-pptx-p]").last().boundingBox())!;
  const box = (await shape.boundingBox())!;
  expect(last.y + last.height).toBeLessThanOrEqual(box.y + box.height);

  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readBox(page, "2")).toEqual(before);
});

test("a text change that keeps its lines leaves the box alone", async ({
  page,
}) => {
  await open(page);
  await edit(page, "2");
  const before = await readBox(page, "2");
  await page.keyboard.press("End");
  await page.keyboard.type("!");
  await page.keyboard.press("Escape");
  await expect
    .poll(async () => (await readRuns(page, "2")).at(-1))
    .toContain("this!");
  expect(await readBox(page, "2")).toEqual(before);
});

test("a bottom-aligned box grows upward", async ({ page }) => {
  await open(page);
  await select(page, "4");
  await page.getByTestId("autofit-resize").click();
  await expect
    .poll(async () => (await readBox(page, "4")).autofit)
    .toBe("spAutoFit");
  const before = await readBox(page, "4");
  await overlay(page).focus();
  await page.keyboard.press("Enter");
  await expect(overlay(page)).toHaveAttribute("data-mode", "text");
  await page.keyboard.press("End");
  await page.keyboard.insertText(` ${PARAGRAPH.repeat(2)}`);
  await page.keyboard.press("Escape");
  await expect
    .poll(async () => (await readBox(page, "4")).height)
    .toBeGreaterThan(before.height * 1.5);
  expect((await readBox(page, "4")).bottom).toBeCloseTo(before.bottom, 1);
});

test("text shrinks to its box and grows back", async ({ page }) => {
  await open(page);
  await edit(page, "3");
  const before = await readBox(page, "3");
  await page.keyboard.press("End");
  await page.keyboard.insertText(` ${PARAGRAPH.repeat(2)}`);
  await page.keyboard.press("Escape");
  await expect
    .poll(async () => (await readBox(page, "3")).fontScale)
    .toBeLessThan(80);
  const after = await readBox(page, "3");
  expect(after.height).toBe(before.height);
  const shape = page.locator('[data-pptx-node-id="3"]');
  const text = (await shape.locator("[data-pptx-p]").boundingBox())!;
  const box = (await shape.boundingBox())!;
  expect(text.height).toBeLessThanOrEqual(box.height);

  await page.getByTestId("autofit-none").click();
  await expect
    .poll(() => readBox(page, "3"))
    .toMatchObject({ autofit: "noAutofit", fontScale: 100, anchor: "ctr" });
});

test("sets vertical alignment and autofit while editing", async ({ page }) => {
  await open(page);
  await edit(page, "3");
  await expect
    .poll(async () => (await readState(page)).textBoxStyle)
    .toEqual({ verticalAlign: "middle", autofit: "shrink" });
  await page.keyboard.press("End");
  await page.keyboard.type("!");
  await page.getByTestId("align-bottom").click();
  await expect
    .poll(() => readState(page))
    .toMatchObject({
      mode: "text",
      textBoxStyle: { verticalAlign: "bottom", autofit: "shrink" },
    });
  await expect.poll(() => readRuns(page, "3")).toEqual(["Shrinks!"]);
});

test("shapes with different values show neither", async ({ page }) => {
  await open(page);
  await select(page, "3");
  await page.keyboard.press("ControlOrMeta+a");
  await expect
    .poll(async () => (await readState(page)).textBoxStyle)
    .toEqual({ verticalAlign: null, autofit: null });
  await page.getByTestId("align-bottom").click();
  await expect
    .poll(async () => (await readState(page)).textBoxStyle)
    .toEqual({ verticalAlign: "bottom", autofit: null });
});

test("a saved deck reopens with its links and fit", async ({ page }) => {
  await open(page);
  await edit(page, "4");
  await clickRun(page, "4", "Stays");
  await page.getByTestId("link").click();
  await expect.poll(() => readRuns(page, "4")).toEqual([`Stays|${EXAMPLE}`]);
  await page.keyboard.press("Escape");
  await page.getByTestId("autofit-resize").click();
  await expect
    .poll(async () => (await readBox(page, "4")).autofit)
    .toBe("spAutoFit");
  const before = await readBox(page, "4");
  await page.evaluate(async () => {
    const store = window.__editStore!;
    const saved = await store.save();
    await store.load(saved.slice().buffer, { embedFonts: false });
  });
  await expect.poll(() => readRuns(page, "4")).toEqual([`Stays|${EXAMPLE}`]);
  const after = await readBox(page, "4");
  expect(after.height).toBeCloseTo(before.height, 1);
  expect(after.autofit).toBe("spAutoFit");
});

test("keeps typing after a link out of it", async ({ page }) => {
  await open(page);
  await edit(page, "2");
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("Site");
  await page.keyboard.press("ControlOrMeta+a");
  await page.getByTestId("link").click();
  await expect
    .poll(() => readState(page).then(({ link }) => link))
    .toBe(EXAMPLE);
  // The text loses focus while the edit renders it again.
  await expect(page.locator("[contenteditable]:focus")).toBeAttached();
  await page.keyboard.press("End");
  await page.keyboard.type(" and");
  await page.keyboard.press("Enter");
  await page.keyboard.type("more");
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readRuns(page, "2"))
    .toEqual([`Site|${EXAMPLE}`, " and", "more"]);
});

test("puts the selection back when focus returns to the text", async ({
  page,
}) => {
  await open(page);
  await edit(page, "4");
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+ArrowLeft");
  await page.keyboard.press("Shift+ArrowLeft");
  const text = () =>
    page
      .locator('[data-pptx-node-id="4"] [data-pptx-p]')
      .last()
      .textContent()
      .then((value) => value!.trim());
  const before = await text();
  await expect
    .poll(() => page.evaluate(() => getSelection()!.toString()))
    .toHaveLength(2);
  await page.getByTestId("link").focus();
  await page.locator("[contenteditable]").focus();
  await page.keyboard.type("W");
  await expect.poll(text).toBe(`${before.slice(0, -2)}W`);
});

test("keeps the saved scale of text that already shrinks", async ({ page }) => {
  await open(page);
  await page.evaluate(() => {
    const node = window
      .__editStore!.getActiveSlide()!
      .nodes.find(({ id }) => id === "3") as unknown as {
      source: { element: Element };
    };
    const fit = node.source.element.getElementsByTagName("a:normAutofit")[0];
    fit.setAttribute("fontScale", "55000");
  });
  await select(page, "3");
  await page.getByTestId("autofit-shrink").click();
  await page.getByTestId("align-bottom").click();
  await expect
    .poll(() => readBox(page, "3"))
    .toMatchObject({ anchor: "b", fontScale: 55 });
});

test("a press in the text wins over the selection it had", async ({ page }) => {
  await open(page);
  await edit(page, "4");
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+ArrowRight");
  await page.getByTestId("popover-input").focus();
  const run = page.locator('[data-pptx-node-id="4"] [data-pptx-r]');
  const box = (await run.boundingBox())!;
  await page.mouse.click(box.x + box.width - 1, box.y + box.height / 2);
  await page.keyboard.type("!");
  await expect(run).toHaveText("Stays!");
});

const readParagraphs = (page: Page, nodeId: string) =>
  page.evaluate((id) => {
    const node = window
      .__editStore!.getActiveSlide()!
      .nodes.find((candidate) => candidate.id === id) as unknown as {
      textBody: { paragraphs: { runs: { text: string }[] }[] };
    };
    return node.textBody.paragraphs.map(({ runs }) =>
      runs.map((run) => run.text).join(""),
    );
  }, nodeId);

test.describe("lines of an exact height", () => {
  for (const [name, text, keys, expected] of [
    ["typing at the end of a line", "one", ["End", "X"], ["oneX\ntwo"]],
    [
      "Backspace at the end of a line",
      "one",
      ["End", "Backspace"],
      ["on\ntwo"],
    ],
    [
      "Enter inside a line",
      "two",
      ["Home", "ArrowRight", "Enter", "X"],
      ["one\nt", "Xwo"],
    ],
    ["Enter at the end", "two", ["End", "Enter", "X"], ["one\ntwo", "X"]],
  ] as const) {
    test(`keep their break after ${name}`, async ({ page }) => {
      await open(page);
      await edit(page, "5");
      await clickRun(page, "5", text);
      for (const key of keys) await page.keyboard.press(key);
      await page.keyboard.press("Escape");
      await expect
        .poll(() => readParagraphs(page, "5"))
        .toEqual(["Plain", ...expected]);
    });
  }
});

test("typing after a link on a line of its own stays out of it", async ({
  page,
}) => {
  await open(page);
  await edit(page, "5");
  await page.keyboard.press("ControlOrMeta+End");
  await page.keyboard.type(" more");
  await page.keyboard.press("Enter");
  await page.keyboard.type("last");
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readRuns(page, "5"))
    .toEqual([
      "Plain",
      "one",
      "two|https://pptx.diceui.com/docs",
      " more",
      "last",
    ]);
});

test("every view of a slide shows text fitted again by a resize", async ({
  page,
}) => {
  await page.goto("/slide-editor.html?file=text-box.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  const views = page.locator('[data-pptx-node-id="3"]');
  await expect(views).toHaveCount(2);
  // The scale each view shows, then the one the deck stores.
  const readScales = async () => [
    ...(await views.evaluateAll((nodes) =>
      nodes.map(
        (node) =>
          Math.round(
            Number(
              node
                .querySelector("[data-pptx-font-scale]")
                ?.getAttribute("data-pptx-font-scale") ?? 1,
            ) * 1000,
          ) / 10,
      ),
    )),
    (await readBox(page, "3")).fontScale,
  ];
  const resize = (heights: number[]) =>
    page.evaluate(async (steps) => {
      const store = window.__editStore!;
      const slide = store.getActiveSlide()!;
      const { size } = slide.nodes.find(({ id }) => id === "3")!;
      await store.edit({
        type: "batch",
        operations: steps.map((scale) => ({
          type: "setNodeTransform" as const,
          slideId: slide.id,
          nodeId: "3",
          size: { w: size.w, h: size.h * scale },
        })),
      });
    }, heights);

  await resize([0.4]);
  await expect.poll(async () => (await readScales())[2]).toBeLessThan(100);
  const [, , shrunk] = await readScales();
  await expect.poll(readScales).toEqual([shrunk, shrunk, shrunk]);
  await page.evaluate(() => window.__editStore!.undo());
  await expect.poll(readScales).toEqual([100, 100, 100]);
  await page.evaluate(() => window.__editStore!.redo());
  await expect.poll(readScales).toEqual([shrunk, shrunk, shrunk]);

  // The box ends at the size it had, but a saved scale made elsewhere is replaced.
  await page.evaluate(() => window.__editStore!.undo());
  await page.evaluate(async () => {
    const store = window.__editStore!;
    const slide = store.getActiveSlide()!;
    const node = slide.nodes.find(({ id }) => id === "3") as unknown as {
      source: { element: Element };
    };
    const fit = node.source.element.getElementsByTagName("a:normAutofit")[0];
    fit.setAttribute("fontScale", "55000");
    await store.edit({
      type: "setTextBoxStyle",
      slideId: slide.id,
      nodeId: "3",
      style: { verticalAlign: "bottom" },
    });
  });
  await expect.poll(readScales).toEqual([55, 55, 55]);
  await resize([0.4, 1]);
  await expect.poll(readScales).toEqual([100, 100, 100]);
});
