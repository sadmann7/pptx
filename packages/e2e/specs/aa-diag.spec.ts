import { expect, test } from "@playwright/test";

for (let round = 0; round < 40; round++) {
  test(`diagnose ${round}`, async ({ page, browserName }) => {
    test.skip(browserName !== "webkit" && process.env.CI !== undefined);
    test.info().config.failOnFlakyTests;
    await page.goto("/editing.html?file=text-box.pptx");
    await page.waitForFunction(() => window.__editingReady === true);
    const node = page.locator('[data-pptx-node-id="2"]');
    const box = (await node.boundingBox())!;
    await page.mouse.click(box.x + box.width - 6, box.y + box.height - 6);
    await page.keyboard.press("Enter");
    await expect(page.locator("[contenteditable]:focus")).toBeAttached();
    await page.evaluate(() => {
      const log: string[] = [];
      Object.assign(window, { __log: log });
      const start = performance.now();
      const describe = (type: string, event?: Event) => {
        const s = getSelection()!;
        const text = document.querySelector(
          '[data-pptx-node-id="2"] [data-pptx-p]',
        )?.parentElement;
        const html = text?.innerHTML
          .replace(/ style="[^"]*"/g, "")
          .replace(/ (target|rel)="[^"]*"/g, "");
        const e = event as InputEvent & KeyboardEvent;
        log.push(
          `${Math.round(performance.now() - start)} ${type} ${e?.key ?? ""} ${e?.inputType ?? ""} ${JSON.stringify(e?.data ?? "")} prevented=${event?.defaultPrevented} focus=${document.activeElement?.tagName}/${(document.activeElement as HTMLElement)?.isContentEditable} sel=${s.anchorNode?.nodeName}:${s.anchorNode?.textContent}:${s.anchorOffset}-${s.focusOffset} in=${s.anchorNode?.parentElement?.tagName} | ${html}`,
        );
      };
      for (const type of [
        "keydown",
        "beforeinput",
        "input",
        "selectionchange",
        "focusin",
        "focusout",
      ])
        window.addEventListener(type, (event) => describe(type, event));
      new MutationObserver(() => describe("MUTATION")).observe(document.body, {
        childList: true,
        subtree: true,
      });
    });
    await page.keyboard.press("ControlOrMeta+a");
    await page.keyboard.type("Site");
    await page.keyboard.press("ControlOrMeta+a");
    await page.getByTestId("link").click();
    await expect
      .poll(async () => await page.getByTestId("state").textContent())
      .toContain("example.com");
    await expect(page.locator("[contenteditable]:focus")).toBeAttached();
    await page.keyboard.press("End");
    await page.keyboard.type(" and");
    await page.waitForTimeout(100);
    const text = await node.textContent();
    const log = await page.evaluate(
      () => (window as unknown as { __log: string[] }).__log,
    );
    if (
      !text
        ?.replace(/\u200b/g, "")
        .replace(/\u00a0/g, " ")
        .includes("Site and")
    )
      throw new Error(`DIAG text=${text}\n${log.join("\n")}`);
  });
}
