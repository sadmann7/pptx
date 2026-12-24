import { expect, type Page, test } from "@playwright/test";
import JSZip from "jszip";
/**
 * A viewer that unmounts has to take its blob URLs and embedded fonts with it,
 * or every deck opened in a long-lived page stays in memory for good.
 */
import { readFile } from "node:fs/promises";
import { join } from "node:path";
import sharp from "sharp";

async function mountViewer(
  page: Page,
  file: string,
  store: ViewerStore = "root",
): Promise<void> {
  await page.evaluate(([name, from]) => window.__mountViewer?.(name, from), [
    file,
    store,
  ] as const);
}

async function waitForLoad(page: Page): Promise<void> {
  await page.waitForFunction(
    () => window.__viewerLoaded === true || window.__renderError !== undefined,
  );
  expect(await page.evaluate(() => window.__renderError)).toBeUndefined();
}

async function isBlobAlive(page: Page, url: string): Promise<boolean> {
  return page.evaluate(
    (src) =>
      fetch(src).then(
        () => true,
        () => false,
      ),
    url,
  );
}

test.beforeEach(async ({ page }) => {
  await page.goto("/lifecycle.html");
});

test("unmounting the viewer revokes the slide's picture URLs", async ({
  page,
}) => {
  await mountViewer(page, "pictures.pptx");
  await waitForLoad(page);

  const picture = page.locator("[data-presentation-slide] img");
  await expect(picture).toHaveCount(1);
  const src = await picture.getAttribute("src");
  if (!src?.startsWith("blob:"))
    throw new Error(`expected a blob URL, got ${src}`);
  expect(await isBlobAlive(page, src)).toBe(true);

  await page.evaluate(() => window.__unmountViewer?.());
  expect(await isBlobAlive(page, src)).toBe(false);
});

test("a revised deck shows its own picture under the same file name", async ({
  page,
}) => {
  const fixture = join(import.meta.dirname, "../fixtures/pictures.pptx");
  const zip = await JSZip.loadAsync(await readFile(fixture));
  const [media] = zip.file(/^ppt\/media\//);
  const image = {
    width: 2,
    height: 2,
    channels: 3,
    background: "red",
  } as const;
  zip.file(media.name, await sharp({ create: image }).png().toBuffer());
  const revised = await zip.generateAsync({ type: "nodebuffer" });
  await page.route("**/revised.pptx", (route) =>
    route.fulfill({ body: revised }),
  );

  await page.goto("/editing.html?file=pictures.pptx");
  await page.waitForFunction(() => window.__editingReady === true);
  const picture = page.locator("[data-presentation-slide] img");
  const width = () =>
    picture.evaluate((image: HTMLImageElement) => image.naturalWidth);
  await expect.poll(width).toBe(1);
  const src = (await picture.getAttribute("src"))!;

  await page.evaluate(async () => {
    const file = await fetch("/revised.pptx").then((response) =>
      response.arrayBuffer(),
    );
    await window.__editStore!.load(file, { embedFonts: false });
  });
  await expect.poll(width).toBe(2);
  await expect.poll(() => isBlobAlive(page, src)).toBe(false);
});

const FONT_DECK = "adventure-club-pin-and-paper.pptx";

const STORES: readonly { store: ViewerStore; label: string }[] = [
  { store: "root", label: "Root's own store" },
  { store: "hook", label: "useCreatePresentationStore" },
];

for (const { store, label } of STORES) {
  test.describe(`with ${label}`, () => {
    test("unmounting the viewer removes the deck's embedded fonts", async ({
      page,
    }) => {
      await mountViewer(page, FONT_DECK, store);
      await waitForLoad(page);
      expect(await page.evaluate(() => document.fonts.size)).toBeGreaterThan(0);

      await page.evaluate(() => window.__unmountViewer?.());
      expect(await page.evaluate(() => document.fonts.size)).toBe(0);
    });

    test("unmounting the viewer mid-load leaves none of its fonts behind", async ({
      page,
    }) => {
      await mountViewer(page, FONT_DECK, store);
      await page.evaluate(() => window.__unmountViewer?.());

      // Outlasts the abandoned load, so fonts it added late would still be there.
      await mountViewer(page, FONT_DECK, store);
      await waitForLoad(page);
      await page.evaluate(() => window.__unmountViewer?.());
      expect(await page.evaluate(() => document.fonts.size)).toBe(0);
    });
  });
}

test("a deck keeps its own fonts while another one that shares a family loads", async ({
  page,
}) => {
  await page.goto("/editing.html?file=basic.pptx");
  await page.waitForFunction(() => window.__editingReady === true);

  const result = await page.evaluate(async () => {
    const store = window.__editStore!;
    // Both embed JetBrains Mono, with different glyphs.
    const [first, second] = await Promise.all(
      [
        "make-something-strange-creative-mode.pptx",
        "pocket-machines-sakura-chroma.pptx",
      ].map((name) => fetch(`/${name}`).then((file) => file.arrayBuffer())),
    );
    await store.load(first);
    await document.fonts.ready;

    const getFaces = () => [...document.fonts];
    const own = getFaces();
    const families = new Set(own.map((face) => face.family));
    // Small fonts register after the last progress update, so this watches each one.
    const addedBesideOwn: string[] = [];
    const add = document.fonts.add.bind(document.fonts);
    document.fonts.add = (face) => {
      if (own.some((ownFace) => document.fonts.has(ownFace)))
        addedBesideOwn.push(face.family);
      return add(face);
    };
    await store.load(second);

    const current = getFaces();
    return {
      addedBesideOwn,
      shared: current.some((face) => families.has(face.family)),
      replaced:
        current.length > 0 && !current.some((face) => own.includes(face)),
    };
  });

  expect(result.addedBesideOwn).toEqual([]);
  expect(result.shared).toBe(true);
  expect(result.replaced).toBe(true);
});
