/**
 * Hiding an editor with `<Activity>` runs the same effect cleanups as unmounting
 * it, but only an unmount may drop the deck.
 */
import { expect, type Page, test } from "@playwright/test";

const DECK = "adventure-club-pin-and-paper.pptx";
const STORES = ["root", "hook-file", "hook"] as const;

async function open(page: Page, query: string, file = DECK): Promise<void> {
  await page.goto(`/activity.html?${query}`);
  await page.waitForFunction(() => window.__activity?.editors[0].store);
  await setFile(page, file);
  await waitForDeck(page);
}

async function setFile(page: Page, name: string, index = 0): Promise<void> {
  await page.evaluate(
    async ([from, target]) => {
      const file = await fetch(from).then((response) => response.blob());
      const activity = window.__activity!;
      activity.update(target, { file });
      if (location.search.includes("store=hook&"))
        activity.editors[target]
          .store!.load(file, { readOnly: false })
          .catch((error: Error) => {
            if (error.name !== "AbortError") throw error;
          });
    },
    [name, index] as const,
  );
}

async function waitForDeck(page: Page, index = 0): Promise<void> {
  await page.waitForFunction((target) => {
    const { store } = window.__activity!.editors[target];
    return store?.getState().status === "ready";
  }, index);
}

async function setHidden(
  page: Page,
  hidden: boolean,
  index = 0,
): Promise<void> {
  await page.evaluate(
    ([value, target]) => window.__activity!.update(target, { hidden: value }),
    [hidden, index] as const,
  );
}

async function editSecondSlide(page: Page, index = 0): Promise<void> {
  await page.evaluate(async (target) => {
    const store = window.__activity!.editors[target].store!;
    store.goToIndex(1);
    const slide = store.getActiveSlide()!;
    await store.edit({
      type: "setNodeTransform",
      slideId: slide.id,
      nodeId: slide.nodes[0].id,
      position: { x: 123, y: 45 },
    });
  }, index);
}

function getDeck(page: Page, index = 0) {
  return page.evaluate((target) => {
    const store = window.__activity!.editors[target].store!;
    const { presentation, status } = store.getState();
    return {
      status,
      slide: store.getActiveSlideIndex(),
      x: presentation?.slides[1]?.nodes[0]?.position.x ?? null,
      canUndo: store.canUndo(),
      isDirty: store.isDirty(),
    };
  }, index);
}

const EDITED = {
  status: "ready",
  slide: 1,
  x: 123,
  canUndo: true,
  isDirty: true,
};

for (const store of STORES) {
  for (const strict of ["", "&strict"]) {
    test(`keeps the edited deck while hidden (${store}${strict})`, async ({
      page,
    }) => {
      await open(page, `store=${store}&${strict}`);
      await editSecondSlide(page);

      await setHidden(page, true);
      expect(await getDeck(page)).toEqual(EDITED);

      await setHidden(page, false);
      expect(await getDeck(page)).toEqual(EDITED);
      await expect(
        page.locator("[data-presentation-slide] [data-pptx-node-id]").first(),
      ).toBeVisible();

      await page.evaluate(() => window.__activity!.editors[0].store!.undo());
      expect(await getDeck(page)).toMatchObject({
        canUndo: false,
        isDirty: false,
      });
    });
  }
}

test.describe("unmounting", () => {
  test.beforeEach(async ({ page }) => {
    await page.addInitScript(() => {
      const urls = new Set<string>();
      const createObjectURL = URL.createObjectURL.bind(URL);
      const revokeObjectURL = URL.revokeObjectURL.bind(URL);
      URL.createObjectURL = (source) => {
        const url = createObjectURL(source);
        urls.add(url);
        return url;
      };
      URL.revokeObjectURL = (url) => {
        urls.delete(url);
        revokeObjectURL(url);
      };
      window.__liveUrls = urls;
    });
  });

  for (const store of STORES) {
    for (const hidden of [false, true]) {
      test(`frees a ${hidden ? "hidden" : "visible"} deck (${store})`, async ({
        page,
      }) => {
        for (const [file, kind] of [
          [DECK, "fonts"],
          ["pictures.pptx", "urls"],
        ] as const) {
          await open(page, `store=${store}&`, file);
          await expect
            .poll(async () => (await getHeld(page))[kind])
            .toBeGreaterThan(0);

          if (hidden) await setHidden(page, true);
          await unmount(page);
          expect(await getHeld(page)).toEqual({
            isLoaded: false,
            fonts: 0,
            urls: 0,
          });
        }
      });

      test(`drops a load a ${hidden ? "hidden" : "visible"} editor leaves behind (${store})`, async ({
        page,
      }) => {
        await page.goto(`/activity.html?editors=2&store=${store}&`);
        await page.waitForFunction(() => window.__activity?.editors[0].store);
        await setFile(page, DECK);
        if (hidden) await setHidden(page, true);
        await unmount(page);

        // Outlasts the dropped load, so fonts it added late would show up.
        await setFile(page, DECK, 1);
        await waitForDeck(page, 1);
        await unmount(page, 1);
        expect(await getHeld(page)).toEqual({
          isLoaded: false,
          fonts: 0,
          urls: 0,
        });
      });
    }
  }
});

function unmount(page: Page, index = 0): Promise<void> {
  return page.evaluate(
    (target) => window.__activity!.update(target, { unmounted: true }),
    index,
  );
}

function getHeld(page: Page) {
  return page.evaluate(() => ({
    isLoaded:
      window.__activity!.editors[0].store!.getState().presentation !== null,
    fonts: document.fonts.size,
    urls: window.__liveUrls!.size,
  }));
}

function getEvents(page: Page): Promise<string[]> {
  return page.evaluate(() => window.__activity!.editors[0].events);
}

test("finishes a load while hidden, once", async ({ page }) => {
  await page.goto("/activity.html");
  await page.waitForFunction(() => window.__activity?.editors[0].store);
  await setFile(page, DECK);
  await setHidden(page, true);
  await waitForDeck(page);
  expect(await getEvents(page)).toEqual(["loading", "ready"]);
  await setHidden(page, false);
  await expect(page.locator("[data-pptx-node-id]").first()).toBeVisible();
  await waitForDeck(page);
  expect(await page.evaluate(() => window.__activity!.editors[0].loads)).toBe(
    1,
  );
});

test("opens a file changed while hidden, and the same bytes as a new object", async ({
  page,
}) => {
  await open(page, "");
  await editSecondSlide(page);
  await setHidden(page, true);
  await setFile(page, "basic.pptx");
  expect(await getDeck(page)).toEqual(EDITED);
  await setHidden(page, false);
  await waitForDeck(page);
  expect(await getDeck(page)).toMatchObject({ slide: 0, canUndo: false });

  await editSecondSlide(page);
  await setHidden(page, true);
  await setFile(page, "basic.pptx");
  await setHidden(page, false);
  await waitForDeck(page);
  expect(await getDeck(page)).toMatchObject({ slide: 0, canUndo: false });
});

test("keeps a zoom level set before hiding", async ({ page }) => {
  await open(page, "");
  await page.evaluate(() => window.__activity!.editors[0].store!.setZoom(0.3));
  await setHidden(page, true);
  await setHidden(page, false);
  expect(
    await page.evaluate(
      () => window.__activity!.editors[0].store!.getState().zoom,
    ),
  ).toBe(0.3);
});

test.describe("mid-interaction", () => {
  const overlay = (page: Page) => page.locator("[data-presentation-selection]");

  async function getShape(page: Page) {
    return page.evaluate(() => {
      const slide = window.__activity!.editors[0].store!.getActiveSlide()!;
      const [node] = slide.nodes;
      const text = "textBody" in node ? node.textBody : undefined;
      return {
        x: node.position.x,
        text: text?.paragraphs
          .flatMap(({ runs }) => runs.map((run) => run.text))
          .join(""),
      };
    });
  }

  test("saves text being typed and stays out of text editing", async ({
    page,
  }) => {
    await open(page, "", "text-box.pptx");
    const shape = page
      .locator("[data-presentation-slide] [data-pptx-node-id]")
      .first();
    await shape.click({ force: true });
    await shape.click({ force: true });
    await expect(overlay(page)).toHaveAttribute("data-mode", "text");
    await page.keyboard.type("Typed ");
    await setHidden(page, true);
    await expect
      .poll(async () => (await getShape(page)).text)
      .toContain("Typed ");
    expect((await getEvents(page)).slice(-2)).toEqual(["setTextBody", "dirty"]);

    await setHidden(page, false);
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    await expect(shape).toContainText("Typed ");
  });

  test("drops a drag", async ({ page }) => {
    await open(page, "", "text-box.pptx");
    const { x } = await getShape(page);
    const shape = page
      .locator("[data-presentation-slide] [data-pptx-node-id]")
      .first();
    const box = (await shape.boundingBox())!;
    await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2 + 60, box.y + 40, {
      steps: 4,
    });
    await expect(overlay(page)).toHaveAttribute("data-mode", "move");

    // In one call, so the release comes before the hidden editor re-renders.
    await overlay(page).evaluate((element) => {
      window.__activity!.update(0, { hidden: true });
      element.dispatchEvent(
        new PointerEvent("pointerup", { bubbles: true, isPrimary: true }),
      );
    });
    await page.mouse.up();
    await setHidden(page, false);
    await expect(overlay(page)).toHaveAttribute("data-mode", "selected");
    expect((await getShape(page)).x).toBe(x);
    expect((await shape.boundingBox())!.x).toBeCloseTo(box.x, 0);
  });
});

test("leaves the keyboard to the other editor while hidden", async ({
  page,
}) => {
  await open(page, "editors=2");
  await setFile(page, DECK, 1);
  await waitForDeck(page, 1);
  await editSecondSlide(page, 0);
  await editSecondSlide(page, 1);

  const focusSlide = (index: number) =>
    page
      .getByTestId(`editor-${index}`)
      .locator("[data-presentation-selection]")
      .focus();

  await focusSlide(0);
  await setHidden(page, true);
  await page.keyboard.press("ControlOrMeta+z");
  await focusSlide(1);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await getDeck(page, 1)).canUndo).toBe(false);
  expect(await getDeck(page)).toEqual(EDITED);

  await unmount(page, 1);
  await setHidden(page, false);
  await focusSlide(0);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await getDeck(page)).canUndo).toBe(false);
});
