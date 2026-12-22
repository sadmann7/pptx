/**
 * Editing lists as people do: splitting, joining and indenting paragraphs in the
 * browser's own editing pipeline, which happy-dom doesn't have.
 */
import { expect, test, type Locator, type Page } from "@playwright/test";
import { fileURLToPath } from "node:url";

const LINE_START = process.platform === "darwin" ? "Meta+ArrowLeft" : "Home";
const LINE_END = process.platform === "darwin" ? "Meta+ArrowRight" : "End";

async function open(page: Page, file = "lists.pptx") {
  await page.goto(`/editing.html?file=${file}`);
  await page.waitForFunction(() => window.__editingReady === true);
  const overlay = page.locator("[data-presentation-selection]");
  await expect(overlay).toBeVisible();
  return overlay;
}

// What the slide shows: each paragraph's marker, text and indent level.
function readLines(page: Page, nodeId: string) {
  return page
    .locator(`[data-pptx-node-id="${nodeId}"] [data-pptx-p]`)
    .evaluateAll((paragraphs) =>
      paragraphs.map((paragraph) => {
        const marker = paragraph.querySelector("[data-pptx-bullet]");
        const level = Number(paragraph.getAttribute("data-pptx-level") ?? 0);
        const text = (paragraph.textContent ?? "")
          .slice(marker?.textContent?.length ?? 0)
          .replace(/\u200b/g, "");
        return `${">".repeat(level)}${(marker?.textContent ?? "").trim()}|${text}`;
      }),
    );
}

// What the deck stores, by paragraph.
function readModel(page: Page, nodeId: string) {
  return page.evaluate((id) => {
    const node = window
      .__editStore!.getActiveSlide()!
      .nodes.find((candidate) => candidate.id === id) as unknown as {
      textBody: {
        paragraphs: { level: number; runs: { text: string }[] }[];
      };
    };
    return node.textBody.paragraphs.map(
      ({ level, runs }) =>
        `${">".repeat(level)}${runs.map((run) => run.text).join("")}`,
    );
  }, nodeId);
}

async function editLine(
  page: Page,
  overlay: Locator,
  nodeId: string,
  line: number,
  edge: string,
) {
  const node = page.locator(`[data-pptx-node-id="${nodeId}"]`);
  const box = (await node.boundingBox())!;
  await page.mouse.click(box.x + 4, box.y + box.height - 4);
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await page.keyboard.press("Enter");
  await expect(overlay).toHaveAttribute("data-mode", "text");
  const run = node.locator("[data-pptx-p]").nth(line).locator("[data-pptx-r]");
  const text = (await run.first().boundingBox())!;
  await page.mouse.click(text.x + text.width / 2, text.y + text.height / 2);
  await page.keyboard.press(edge);
}

// The text loses focus while an edit renders it again.
const expectTextFocus = (page: Page) =>
  expect(page.locator("[contenteditable]:focus")).toBeAttached();

test("shows the lists a deck already has", async ({ page }) => {
  await open(page);
  expect(await readLines(page, "2")).toEqual([
    "•|Apples",
    ">–|Green",
    "•|Pears",
  ]);
  expect(await readLines(page, "3")).toEqual([
    "1.|First",
    ">a.|Nested",
    "2.|Second",
  ]);
});

test("Enter starts a new item, Tab nests it, and undo takes them back", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_END);

  await page.keyboard.press("Enter");
  await page.keyboard.type("New item");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", "2.|New item", ">a.|Nested", "3.|Second"]);

  await page.keyboard.press("Tab");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["First", ">New item", ">Nested", "Second"]);
  await expect(overlay).toHaveAttribute("data-mode", "text");
  await page.keyboard.type("!");
  await expect
    .poll(async () => (await readLines(page, "3"))[1])
    .toContain("|New item!");

  await page.keyboard.press("Shift+Tab");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["First", "New item!", ">Nested", "Second"]);

  await page.keyboard.press("Escape");
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await expect(async () => {
    await page.keyboard.press("ControlOrMeta+z");
    expect(await readModel(page, "3")).toEqual(["First", ">Nested", "Second"]);
  }).toPass();
});

test("splits an item in the middle, and native undo joins it again", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "2", 0, LINE_START);
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Enter");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Ap", "•|ples", ">–|Green", "•|Pears"]);

  await page.keyboard.press("ControlOrMeta+z");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|Green", "•|Pears"]);
});

test("Enter in an empty item steps out a level, then out of the list", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 1, LINE_END);
  await page.keyboard.press("Enter");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", ">a.|Nested", ">b.|", "2.|Second"]);

  await page.keyboard.press("Enter");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["First", ">Nested", "", "Second"]);
  await page.keyboard.press("Enter");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", ">a.|Nested", "|", "1.|Second"]);

  await page.keyboard.type("Plain");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", ">a.|Nested", "|Plain", "1.|Second"]);
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["First", ">Nested", "Plain", "Second"]);
});

test("Backspace at the start of an item removes its marker before joining lines", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "2", 2, LINE_START);
  await page.keyboard.press("Backspace");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|Green", "|Pears"]);
  await page.keyboard.press("Backspace");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|GreenPears"]);
});

test("Shift+Enter breaks the line inside an item", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "2", 0, LINE_END);
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.type("and more");
  await page.keyboard.press("Escape");
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await expect
    .poll(() => readModel(page, "2"))
    .toEqual(["Apples\nand more", ">Green", "Pears"]);
  expect(await readLines(page, "2")).toHaveLength(3);
});

test("pastes lines as items", async ({ page, browserName }) => {
  test.skip(
    browserName === "firefox",
    "Firefox drops clipboardData on scripted clipboard events",
  );
  const overlay = await open(page);
  await editLine(page, overlay, "3", 2, LINE_END);
  await page.evaluate(() => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", " one\r\ntwo\nthree");
    document.activeElement!.dispatchEvent(
      new ClipboardEvent("paste", {
        clipboardData,
        bubbles: true,
        cancelable: true,
      }),
    );
  });
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", ">a.|Nested", "2.|Second one", "3.|two", "4.|three"]);
});

test("toggles lists from the keyboard, and shows a mixed selection as neither", async ({
  page,
}) => {
  const overlay = await open(page);
  const state = async () =>
    JSON.parse((await page.getByTestId("state").textContent())!) as {
      list: string | null;
      level: number | null;
      lineSpacing: number | null;
    };

  await editLine(page, overlay, "2", 0, LINE_START);
  await expect.poll(state).toMatchObject({
    list: "bullet",
    level: 0,
    lineSpacing: 0.9,
  });
  await page.keyboard.press("ControlOrMeta+Shift+Digit7");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["1.|Apples", ">–|Green", "•|Pears"]);

  await page.keyboard.press("Escape");
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await expect.poll(state).toMatchObject({ list: null, level: null });

  await page.keyboard.press("ControlOrMeta+Shift+Digit8");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|Green", "•|Pears"]);
  await page.keyboard.press("ControlOrMeta+Shift+Digit8");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["|Apples", ">|Green", "|Pears"]);

  await page.keyboard.press("ControlOrMeta+z");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|Green", "•|Pears"]);
});

test("formats every selected line at once", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_START);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.press("Tab");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual([">First", ">>Nested", ">Second"]);
  await page.getByTestId("bullets").click();
  await page.getByTestId("spacing").click();
  await expect
    .poll(async () =>
      JSON.parse((await page.getByTestId("state").textContent())!),
    )
    .toMatchObject({ mode: "text", list: "bullet", lineSpacing: 1.5 });
});

test("starts a list in an empty text box", async ({ page }) => {
  const overlay = await open(page);
  await page.getByTestId("text-box").click();
  await expect(overlay).toHaveAttribute("data-mode", "text");
  const nodeId = await page.evaluate(
    () => window.__editStore!.getActiveSlide()!.nodes.at(-1)!.id,
  );

  await page.getByTestId("bullets").click();
  await expect.poll(() => readLines(page, nodeId)).toEqual(["•|"]);
  await page.keyboard.type("One");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Two");
  await expect.poll(() => readLines(page, nodeId)).toEqual(["•|One", "•|Two"]);
  await page.keyboard.press("Escape");
  await expect.poll(() => readModel(page, nodeId)).toEqual(["One", "Two"]);
});

test("keeps right-to-left markers on the right while editing", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "4", 0, LINE_END);
  await page.keyboard.press("Enter");
  await page.keyboard.type("ענבים");
  await expect
    .poll(() => readLines(page, "4"))
    .toEqual(["•|תפוחים", "•|ענבים", "•|אגסים"]);

  const line = page.locator('[data-pptx-node-id="4"] [data-pptx-p]').nth(1);
  const marker = (await line.locator("[data-pptx-bullet]").boundingBox())!;
  const text = (await line.locator("[data-pptx-r]").boundingBox())!;
  expect(marker.x).toBeGreaterThanOrEqual(text.x + text.width);
});

test("Tab still moves between table cells, and lists work inside one", async ({
  page,
}) => {
  const overlay = await open(page);
  await page.getByTestId("insert-table").click();
  await expect(overlay).toHaveAttribute("data-mode", "text");
  const nodeId = await page.evaluate(
    () => window.__editStore!.getActiveSlide()!.nodes.at(-1)!.id,
  );
  await page.keyboard.type("A");
  await page.keyboard.press("Tab");
  // Saving a cell renders the table again, and shortcuts pressed within that frame are lost.
  await expect
    .poll(() =>
      page.evaluate(() => {
        const table = window
          .__editStore!.getActiveSlide()!
          .nodes.at(-1) as unknown as {
          rows: {
            cells: {
              textBody?: { paragraphs: { runs: { text: string }[] }[] };
            }[];
          }[];
        };
        const [cell] = table.rows[0].cells;
        return cell.textBody?.paragraphs[0].runs[0]?.text;
      }),
    )
    .toBe("A");
  await page.keyboard.type("B");
  await expect
    .poll(async () => (await readLines(page, nodeId)).slice(0, 2))
    .toEqual(["|A", "|B"]);
  await page.keyboard.press("ControlOrMeta+Shift+Digit8");
  await page.keyboard.press("Enter");
  await page.keyboard.type("C");
  await page.keyboard.press("Tab");
  await expect
    .poll(async () => (await readLines(page, nodeId)).slice(0, 3))
    .toEqual(["|A", "•|B", "•|C"]);
});

test("a saved deck reopens with the same list", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "2", 2, LINE_END);
  await page.keyboard.press("Enter");
  await page.keyboard.type("Plums");
  await page.keyboard.press("ControlOrMeta+Shift+Digit7");
  await page.getByTestId("indent").click();
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readModel(page, "2"))
    .toEqual(["Apples", ">Green", "Pears", ">Plums"]);
  const lines = await readLines(page, "2");

  await page.evaluate(async () => {
    const store = window.__editStore!;
    const saved = await store.save();
    await store.load(saved.slice().buffer as ArrayBuffer, {
      readOnly: false,
      embedFonts: false,
    });
  });
  await expect.poll(() => readLines(page, "2")).toEqual(lines);
  expect(lines).toEqual(["•|Apples", ">–|Green", "•|Pears", ">1.|Plums"]);
});

test("the playground's toolbar makes, indents and spaces a list", async ({
  page,
}) => {
  await page.goto("/slide-editor.html?file=lists.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  const overlay = page.locator("[data-presentation-selection]");
  await overlay.focus();
  await page.keyboard.press("Tab");
  await page.keyboard.press("Tab");
  await expect(overlay).toHaveAttribute("data-mode", "selected");

  const toolbar = page.getByRole("toolbar", { name: "Edit presentation" });
  const bullets = toolbar.getByRole("button", { name: "Bulleted list" });
  const numbers = toolbar.getByRole("button", { name: "Numbered list" });
  await expect(numbers).toHaveAttribute("aria-pressed", "true");
  await bullets.click();
  await expect(bullets).toHaveAttribute("aria-pressed", "true");
  await expect(numbers).toHaveAttribute("aria-pressed", "false");

  await toolbar.getByRole("button", { name: "Increase indent" }).click();
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual([">First", ">>Nested", ">Second"]);
  await toolbar.getByRole("button", { name: "Decrease indent" }).click();
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["First", ">Nested", "Second"]);

  await toolbar
    .getByRole("button", { name: "Line and paragraph spacing" })
    .click();
  await expect(
    page.getByRole("menuitemradio", { name: "1", exact: true }),
  ).toBeChecked();
  await page.getByRole("menuitemradio", { name: "1.5" }).click();
  await page.keyboard.press("Escape");
  await expect(page.getByRole("menuitemradio")).toHaveCount(0);
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  await toolbar
    .getByRole("button", { name: "Line and paragraph spacing" })
    .click();
  await expect(page.getByRole("menuitemradio", { name: "1.5" })).toBeChecked();
});

test("composes text in a new item", async ({ page, browserName }) => {
  test.skip(browserName !== "chromium", "Only Chromium can script an IME");
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_END);
  await page.keyboard.press("Enter");
  const ime = await page.context().newCDPSession(page);
  for (const text of ["n", "ni", "に"]) {
    await ime.send("Input.imeSetComposition", {
      text,
      selectionStart: text.length,
      selectionEnd: text.length,
    });
  }
  await ime.send("Input.insertText", { text: "日" });
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", "2.|日", ">a.|Nested", "3.|Second"]);
});

test("Enter over several items leaves a split that undoes", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_START);
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Shift+ArrowDown");
  await page.keyboard.press("Shift+ArrowDown");
  await expect
    .poll(() => page.evaluate(() => String(window.getSelection())))
    .toContain("Nested");
  const before = await readModel(page, "3");
  await page.keyboard.press("Enter");
  await expect.poll(() => readModel(page, "3")).toHaveLength(2);
  expect((await readModel(page, "3"))[0]).toBe("F");

  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readModel(page, "3")).toEqual(before);
});

test("keeps typing and Escape pressed before a split shows", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_START);
  await page.keyboard.press(`Shift+${LINE_END}`);
  await page.evaluate(() => {
    const store = window.__editStore!;
    const { edit } = store;
    const isReleased = new Promise<void>((resolve) => {
      window.addEventListener("release", () => resolve(), { once: true });
    });
    store.edit = async (op) => {
      await isReleased;
      return edit(op);
    };
  });
  await page.keyboard.press("Enter");
  await page.keyboard.type("Nex");
  await page.keyboard.press("Backspace");
  await page.keyboard.type("w");
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.dispatchEvent(new Event("release")));
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["", "New", ">Nested", "Second"]);
  await expect(overlay).toHaveAttribute("data-mode", "selected");
});

test("retypes a whole list", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_START);
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.type("New");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Two");
  await page.keyboard.press("Escape");
  await expect.poll(() => readLines(page, "3")).toEqual(["1.|New", "2.|Two"]);
});

test("keeps Enter pressed while a list change is still rendering", async ({
  page,
}) => {
  const overlay = await open(page);
  await editLine(page, overlay, "2", 2, LINE_END);
  // Runs once the change has replaced the text and before editing resumes.
  await page.evaluate(() => {
    const slide = document.querySelector("[data-presentation-slide]")!;
    const text = document.activeElement!;
    new MutationObserver((_, observer) => {
      if (text.isConnected) return;
      observer.disconnect();
      for (const key of ["!", "Enter", "x"]) {
        document.body.dispatchEvent(
          new KeyboardEvent("keydown", {
            key,
            bubbles: true,
            cancelable: true,
          }),
        );
      }
    }).observe(slide, { childList: true, subtree: true });
  });
  await page.keyboard.press("ControlOrMeta+Shift+Digit7");
  await expect
    .poll(() => readLines(page, "2"))
    .toEqual(["•|Apples", ">–|Green", "1.|Pears!", "2.|x"]);
});

test("keeps a no-wrap box on one line through editing", async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  const overlay = await open(page);
  const line = page.locator('[data-pptx-node-id="5"] [data-pptx-p]');
  const height = (await line.boundingBox())!.height;
  await editLine(page, overlay, "5", 0, LINE_END);
  expect((await line.boundingBox())!.height).toBeCloseTo(height, 0);
  await page.keyboard.press("Escape");
  await expect(overlay).toHaveAttribute("data-mode", "selected");
  expect((await line.boundingBox())!.height).toBeCloseTo(height, 0);
});

test("reaches the spacing menu from the keyboard", async ({ page }) => {
  await page.goto("/slide-editor.html?file=lists.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  const overlay = page.locator("[data-presentation-selection]");
  await overlay.focus();
  await page.keyboard.press("Tab");
  await expect(overlay).toHaveAttribute("data-mode", "selected");

  await page.keyboard.press("Alt+F10");
  const spacing = page
    .getByRole("toolbar", { name: "Edit presentation" })
    .getByRole("button", { name: "Line and paragraph spacing" });
  const getIsFocused = () =>
    spacing.evaluate((button) => button === document.activeElement);
  for (let step = 0; step < 40 && !(await getIsFocused()); step++)
    await page.keyboard.press("ArrowRight");
  await expect(spacing).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(page.getByRole("menuitemradio", { name: "1.5" })).toBeVisible();
});

test("Tab while composing leaves the item where it is", async ({
  page,
  browserName,
}) => {
  test.skip(browserName !== "chromium", "Only Chromium can script an IME");
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_END);
  await page.keyboard.press("Enter");
  const ime = await page.context().newCDPSession(page);
  await ime.send("Input.imeSetComposition", {
    text: "に",
    selectionStart: 1,
    selectionEnd: 1,
  });
  await page.keyboard.press("Tab");
  await ime.send("Input.insertText", { text: "日" });
  await page.keyboard.press("Enter");
  await page.keyboard.type("Next");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["1.|First", "2.|日", "3.|Next", ">a.|Nested", "4.|Second"]);
});

test("a triple-clicked item is changed alone", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_START);
  const text = (await page
    .locator('[data-pptx-node-id="3"] [data-pptx-r]')
    .first()
    .boundingBox())!;
  await page.mouse.click(text.x + 10, text.y + text.height / 2, {
    clickCount: 3,
  });
  await page.keyboard.press("ControlOrMeta+Shift+Digit8");
  await expect
    .poll(() => readLines(page, "3"))
    .toEqual(["•|First", ">a.|Nested", "1.|Second"]);
  await expectTextFocus(page);
  await page.keyboard.press("Enter");
  await page.keyboard.type("New");
  await page.keyboard.press("Escape");
  await expect
    .poll(() => readModel(page, "3"))
    .toEqual(["", "New", ">Nested", "Second"]);
});

test("select all includes an empty last item", async ({ page }) => {
  const overlay = await open(page);
  await editLine(page, overlay, "3", 2, LINE_END);
  await page.keyboard.press("Enter");
  await page.keyboard.press("ControlOrMeta+a");
  await page.keyboard.press("ControlOrMeta+Shift+Digit8");
  await expect
    .poll(async () => (await readLines(page, "3"))[2])
    .toBe("•|Second");
  await expectTextFocus(page);
  await page.keyboard.press("ControlOrMeta+End");
  await page.keyboard.type("Third");
  await expect
    .poll(async () => (await readLines(page, "3"))[3])
    .toBe("•|Third");
});

test("line spacing grows from what the text already has", async ({ page }) => {
  await open(page);
  await page.addStyleTag({
    content: `@font-face {
      font-family: "Tall";
      src: local("Liberation Sans"), local("DejaVu Sans"), local("Arial"), local("Helvetica");
      ascent-override: 120%;
      descent-override: 40%;
    }`,
  });
  const heights = await page.evaluate(async () => {
    await document.fonts.load('16px "Tall"');
    const store = window.__editStore!;
    const slideId = store.getActiveSlide()!.id;
    const measured: number[] = [];
    // Its lines are naturally taller than the usual 1.2 times the font size.
    await store.edit({
      type: "setTextStyle",
      slideId,
      nodeId: "3",
      style: { fontFamily: "Tall" },
    });
    for (const lineSpacing of [null, 1, 1.15, 1.5]) {
      await store.edit({
        type: "setParagraphStyle",
        slideId,
        nodeId: "3",
        style: { lineSpacing },
      });
      await new Promise((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(resolve)),
      );
      const line = document.querySelector(
        '[data-pptx-node-id="3"] [data-pptx-p]',
      )!;
      measured.push(line.getBoundingClientRect().height);
    }
    return measured;
  });
  expect(heights[1]).toBeCloseTo(heights[0], 1);
  expect(heights[2]).toBeGreaterThan(heights[1] * 1.1);
  expect(heights[3]).toBeGreaterThan(heights[2] * 1.2);
});

test("pastes a long list in one undo step", async ({ page, browserName }) => {
  test.skip(browserName === "firefox", "Firefox drops synthetic paste data");
  const overlay = await open(page);
  await editLine(page, overlay, "3", 0, LINE_END);
  const before = await readModel(page, "3");
  await page.evaluate(() => {
    const clipboardData = new DataTransfer();
    clipboardData.setData(
      "text/plain",
      Array.from({ length: 200 }, (_, index) => `Line ${index}`).join("\n"),
    );
    document.activeElement!.dispatchEvent(
      new ClipboardEvent("paste", {
        clipboardData,
        bubbles: true,
        cancelable: true,
      }),
    );
  });
  await expect
    .poll(async () => (await readModel(page, "3")).length)
    .toBe(before.length + 199);
  await expect(overlay).toHaveAttribute("data-mode", "text");
  await page.keyboard.press("Escape");
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => readModel(page, "3")).toEqual(before);
});

test("measures line heights again once a deck brings its fonts", async ({
  page,
}) => {
  await open(page);
  await page.evaluate(async () => {
    const store = window.__editStore!;
    const slideId = store.getActiveSlide()!.id;
    await store.edit({
      type: "setTextStyle",
      slideId,
      nodeId: "3",
      style: { fontFamily: "Cormorant Soft Editorial" },
    });
    await store.edit({
      type: "setParagraphStyle",
      slideId,
      nodeId: "3",
      style: { lineSpacing: 1.5 },
    });
    const deck = await fetch("/the-good-room-soft-editorial.pptx");
    await store.load(await deck.arrayBuffer(), { defaultSlideIndex: 1 });
  });
  const paragraph = page
    .locator("[data-pptx-p]")
    .filter({ hasText: /^room begins/ });
  const natural = await page.evaluate(() => {
    const probe = document.createElement("div");
    probe.style.cssText =
      'font: 100px/normal "Cormorant Soft Editorial"; position: fixed';
    probe.textContent = "x";
    document.body.append(probe);
    const height = probe.offsetHeight / 100;
    probe.remove();
    return height;
  });
  const lineHeight = await paragraph.evaluate((element) =>
    Number(element.style.lineHeight),
  );
  expect(lineHeight).toBeCloseTo(natural * 1.22, 2);
});

// A font whose lines are 1.6 times its size.
async function addTallFont(page: Page) {
  await page.route("**/tall.ttf", (route) =>
    route.fulfill({
      path: fileURLToPath(
        new URL("../fixtures/fonts/tall.ttf", import.meta.url),
      ),
    }),
  );
  await page.addStyleTag({
    content: '@font-face { font-family: "Tall"; src: url("/tall.ttf"); }',
  });
}

async function setSpacedFont(page: Page, characters?: [number, number]) {
  await page.evaluate(async (offsets) => {
    const store = window.__editStore!;
    const slideId = store.getActiveSlide()!.id;
    await store.edit({
      type: "setParagraphStyle",
      slideId,
      nodeId: "3",
      style: { lineSpacing: 1.5 },
    });
    await store.edit({
      type: "setTextStyle",
      slideId,
      nodeId: "3",
      style: { fontFamily: "Tall" },
      range: offsets && {
        start: { paragraphIndex: 0, offset: offsets[0] },
        end: { paragraphIndex: 0, offset: offsets[1] },
      },
    });
  }, characters);
}

for (const isBodyReplaced of [false, true]) {
  test(`line spacing follows a font that loads after the slide${isBodyReplaced ? " and a new page body" : ""}`, async ({
    page,
  }) => {
    await open(page);
    await setSpacedFont(page);
    const paragraph = page
      .locator('[data-pptx-node-id="3"] [data-pptx-p]')
      .first();
    const readLineHeight = () =>
      paragraph.evaluate((element) => Number(element.style.lineHeight));
    const fallback = await readLineHeight();
    expect(fallback).toBeGreaterThan(1.5);
    expect(fallback).toBeLessThan(2.2);

    if (isBodyReplaced) {
      // As routers do that swap the body and keep an element of it.
      await paragraph.evaluate((element) => {
        let root: HTMLElement = element;
        while (root.parentElement !== document.body) root = root.parentElement!;
        const body = document.createElement("body");
        body.append(root);
        document.body.replaceWith(body);
      });
    }
    await addTallFont(page);
    await expect.poll(readLineHeight).toBeCloseTo(2.4, 1);
  });
}

for (const isHidden of [false, true]) {
  test(`text fits its box again when a font loads after the slide${isHidden ? " while it's hidden" : ""}`, async ({
    page,
  }) => {
    await open(page);
    await setSpacedFont(page);
    await page.evaluate(async () => {
      const store = window.__editStore!;
      const slide = store.getActiveSlide()!;
      const node = slide.nodes.find(({ id }) => id === "3") as unknown as {
        size: { w: number };
        source: { element: Element };
      };
      const bodyPr = node.source.element.getElementsByTagName("a:bodyPr")[0];
      bodyPr.replaceChildren(
        bodyPr.ownerDocument.createElementNS(
          bodyPr.namespaceURI,
          "a:normAutofit",
        ),
      );
      const text = [
        ...document.querySelectorAll('[data-pptx-node-id="3"] [data-pptx-p]'),
      ].reduce((sum, line) => sum + line.getBoundingClientRect().height, 0);
      await store.edit({
        type: "setNodeTransform",
        slideId: slide.id,
        nodeId: "3",
        size: { w: node.size.w, h: text + 12 },
      });
      const bytes = await store.save();
      await store.load(bytes, { readOnly: false, embedFonts: false });
    });
    const readScaled = () =>
      page
        .locator('[data-pptx-node-id="3"] *')
        .evaluateAll((elements) =>
          elements.some((element) =>
            (element as HTMLElement).style.transform.includes("scale("),
          ),
        );
    expect(await readScaled()).toBe(false);
    if (!isHidden) {
      await addTallFont(page);
      await expect.poll(readScaled).toBe(true);
      return;
    }

    const setDisplay = (display: string) =>
      page
        .locator('[data-pptx-node-id="3"]')
        .first()
        .evaluate((element, value) => {
          element.parentElement!.style.display = value;
        }, display);
    await setDisplay("none");
    await addTallFont(page);
    await page.evaluate(async () => {
      await document.fonts.load('16px "Tall"');
      const line = document.querySelector<HTMLElement>(
        '[data-pptx-node-id="3"] [data-pptx-p]',
      )!;
      const waitForFrame = () =>
        new Promise((resolve) => requestAnimationFrame(resolve));
      while (Number(line.style.lineHeight) < 2.3) await waitForFrame();
      for (let frame = 0; frame < 4; frame++) await waitForFrame();
    });
    await setDisplay("");
    await expect.poll(readScaled).toBe(true);
  });
}

test("a slide off the page follows the fonts its deck brings", async ({
  page,
}) => {
  await page.goto("/?file=the-good-room-soft-editorial.pptx&slide=1");
  await page.waitForFunction(() => window.__renderDone === true);
  const [before, after] = await page.evaluate(async () => {
    const container = document.getElementById("slide-container")!;
    const slide = container.firstElementChild!;
    slide.remove();
    const line = [...slide.querySelectorAll<HTMLElement>("[data-pptx-p]")].find(
      (element) => element.textContent?.startsWith("room begins"),
    )!;
    const previous = line.style.lineHeight;
    await window.__loadFonts!();
    return [previous, line.style.lineHeight].map(Number);
  });
  expect(before).toBeGreaterThan(1);
  expect(after).not.toBeCloseTo(before, 2);
});

test("each line that mixes fonts is as tall as its tallest one", async ({
  page,
}) => {
  await open(page);
  await addTallFont(page);
  await page.evaluate(() => document.fonts.load('16px "Tall"'));
  await setSpacedFont(page, [0, 2]);
  const measure = () =>
    page
      .locator('[data-pptx-node-id="3"] [data-pptx-p]')
      .first()
      .evaluate((element) => {
        const run = element.querySelector("[data-pptx-r]")!;
        return (
          element.getBoundingClientRect().height /
          Number.parseFloat(getComputedStyle(run).fontSize)
        );
      });
  expect(await measure()).toBeGreaterThan(2.35);

  await page.evaluate(() => {
    const store = window.__editStore!;
    return store.edit({
      type: "setParagraphStyle",
      slideId: store.getActiveSlide()!.id,
      nodeId: "3",
      style: { list: "bullet" },
    });
  });
  const marker = page
    .locator('[data-pptx-node-id="3"] [data-pptx-bullet]')
    .first();
  await expect
    .poll(() =>
      marker.evaluate(
        (element) =>
          Number(getComputedStyle(element).lineHeight.replace("px", "")) /
          Number.parseFloat(getComputedStyle(element).fontSize),
      ),
    )
    .toBeGreaterThan(2.35);

  // The second line has none of the tall font.
  await page.evaluate(async () => {
    const store = window.__editStore!;
    await store.edit({
      type: "setTextBody",
      slideId: store.getActiveSlide()!.id,
      nodeId: "3",
      paragraphs: [
        {
          sourceParagraphIndex: 0,
          runs: [
            { text: "Fi", sourceRun: [0, 0] },
            { text: "rst\nsecond", sourceRun: [0, 1] },
          ],
        },
      ],
    });
  });
  await expect.poll(measure).toBeGreaterThan(3.9);
  expect(await measure()).toBeLessThan(4.5);

  await setSpacedFont(page, [2, 5]);
  await expect(
    page.locator('[data-pptx-node-id="3"] [data-pptx-r]').nth(1),
  ).toHaveCSS("font-family", /Tall/);
  await expect.poll(measure).toBeGreaterThan(3.9);
});
