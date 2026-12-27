import { expect, test } from "@playwright/test";

import { openSlide, slideContainer } from "./utils";

test.beforeEach(async ({ page }) => {
  await openSlide(page, "picture-fills.pptx", 0);
});

test("recolors a duotone picture that is cropped to a shape", async ({
  page,
}) => {
  const image = slideContainer(page).locator("svg image").first();

  await expect(image).toHaveAttribute("href", /^data:image\/png/);
});

test("tiles a picture fill at the image's own size", async ({ page }) => {
  const patterns = await slideContainer(page)
    .locator("svg pattern")
    .evaluateAll((elements) =>
      elements.map((pattern) => ({
        box: ["x", "y", "width", "height"].map((name) =>
          Number(pattern.getAttribute(name)),
        ),
        tiles: [...pattern.querySelectorAll("image")].map((image) => [
          Number(image.getAttribute("width")),
          Number(image.getAttribute("height")),
        ]),
        cells: [...pattern.children].map((cell) =>
          cell.getAttribute("transform"),
        ),
      })),
    );

  expect(patterns).toEqual([
    {
      box: [98, 46, 32, 8],
      tiles: [
        [16, 4],
        [16, 4],
        [16, 4],
        [16, 4],
      ],
      cells: [
        "translate(0 0) scale(1 1)",
        "translate(0 8) scale(1 -1)",
        "translate(32 0) scale(-1 1)",
        "translate(32 8) scale(-1 -1)",
      ],
    },
    {
      box: [0, 0, 4, 4],
      tiles: [[8, 4]],
      cells: ["translate(0 0) scale(1 1)"],
    },
  ]);
});
