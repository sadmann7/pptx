import { expect, test } from "@playwright/test";
/**
 * Production builds of an app, from core's source and from its published bundle.
 * Every other spec runs on the dev server, which never tree-shakes.
 */
import { join } from "node:path";
import { build, preview } from "vite";

const E2E = join(import.meta.dirname, "..");
const CORE = join(E2E, "..", "core");

const CORES = [
  { core: "source", alias: undefined },
  {
    core: "published bundle",
    alias: [
      {
        find: /^@diceui\/pptx-core$/,
        replacement: join(CORE, "dist", "index.mjs"),
      },
      {
        find: /^@diceui\/pptx-core\/fonts$/,
        replacement: join(CORE, "dist", "fonts", "index.mjs"),
      },
    ],
  },
];

for (const { core, alias } of CORES) {
  test(`charts draw in an app built with core's ${core}`, async ({
    page,
    browserName,
  }, testInfo) => {
    test.skip(browserName !== "chromium", "The build is the same everywhere.");
    const root = join(E2E, "harness");
    const outDir = testInfo.outputPath("app");
    await build({
      root,
      configFile: false,
      logLevel: "error",
      publicDir: join(E2E, "fixtures"),
      resolve: { alias },
      // ECharts only reports a chart type or component it doesn't have outside production.
      define: { "process.env.NODE_ENV": '"development"' },
      build: { outDir, rollupOptions: { input: join(root, "index.html") } },
    });
    const server = await preview({
      root,
      configFile: false,
      logLevel: "error",
      build: { outDir },
      preview: { port: 0 },
    });

    try {
      const errors: string[] = [];
      page.on("console", (message) => {
        if (message.type() === "error") errors.push(message.text());
      });
      for (const slide of [0, 1]) {
        await page.goto(
          `${server.resolvedUrls!.local[0]}?file=nested-charts.pptx&slide=${slide}`,
        );
        await page.waitForFunction(
          () =>
            window.__renderDone === true || window.__renderError !== undefined,
        );
        await expect(page.locator("[data-pptx-chart] canvas")).toBeVisible();
      }
      expect(errors).toEqual([]);
    } finally {
      await server.close();
    }
  });
}
