/**
 * Times opening and rendering the bench decks in headless Chromium against a
 * production build of harness/bench.html:
 *
 *   pnpm bench [--runs 7] [--decks small,text-heavy] [--out result.json]
 *              [--compare baseline.json] [--save-build dir] [--against dir]
 *              [--dist dir] [--shots dir] [--profile dir]
 *
 * Each run gets a fresh page, and every number is the median across runs.
 * `--save-build` keeps a copy of the build, and `--against` runs that saved
 * build and this one alternately, so load from anything else on the machine
 * lands on both sides of the comparison. `--dist` measures a saved build
 * instead of building. `--shots` screenshots every slide of every deck at
 * native size, for `pnpm bench:diff` to compare two builds pixel by pixel.
 */
import { type Browser, chromium, type Page } from "@playwright/test";
import {
  cpSync,
  createReadStream,
  existsSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { createServer, type Server } from "node:http";
import type { AddressInfo } from "node:net";
import { dirname, extname, join, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { build } from "vite";

import type { BenchResult } from "../../harness/bench";
import { BENCH_DECKS, BENCH_DECKS_DIR, generateBenchDecks } from "./decks";

const HERE = dirname(fileURLToPath(import.meta.url));
const E2E = join(HERE, "..", "..");
const DIST = join(E2E, "recordings", "bench", "dist");

function arg(name: string): string | undefined {
  const index = process.argv.indexOf(`--${name}`);
  return index >= 0 ? process.argv[index + 1] : undefined;
}

const runs = Number(arg("runs") ?? 7);
if (!Number.isInteger(runs) || runs < 1) {
  console.error("--runs takes a whole number of at least 1");
  process.exit(2);
}
const decks = (arg("decks")?.split(",") ?? [...BENCH_DECKS]).filter(Boolean);
const shotsDir = arg("shots");
const outFile = arg("out");
const compareFile = arg("compare");
const profileDir = arg("profile");
const saveBuildDir = arg("save-build");
const againstDir = arg("against");
const distDir = arg("dist");

const METRICS = [
  ["unzipMs", "unzip"],
  ["parseMs", "XML parse (whole run)"],
  ["modelMs", "model build"],
  ["firstRenderMs", "first render"],
  ["firstSlideMs", "open → first slide"],
  ["allSlidesMs", "open → all slides"],
  ["heapMb", "heap (MB)"],
] as const;

type MetricKey = (typeof METRICS)[number][0];
type DeckResult = Record<MetricKey, number> & { slides: number };
type Results = Record<string, DeckResult>;
type Sample = BenchResult & { heapMb: number };

const MIME: Record<string, string> = {
  ".html": "text/html",
  ".js": "text/javascript",
  ".css": "text/css",
  ".pptx":
    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
};

function serve(dist: string): Promise<Server> {
  const server = createServer((req, res) => {
    const url = decodeURIComponent((req.url ?? "/").split("?")[0]);
    const root = url.startsWith("/decks/") ? BENCH_DECKS_DIR : resolve(dist);
    const relative = url.startsWith("/decks/")
      ? url.slice("/decks/".length)
      : url === "/"
        ? "bench.html"
        : url.slice(1);
    const path = resolve(root, relative);
    if (!path.startsWith(root + sep) || !existsSync(path)) {
      res.statusCode = 404;
      res.end();
      return;
    }
    res.setHeader(
      "Content-Type",
      MIME[extname(path)] ?? "application/octet-stream",
    );
    createReadStream(path).pipe(res);
  });
  return new Promise((done) =>
    server.listen(0, "127.0.0.1", () => done(server)),
  );
}

function median(values: number[]): number {
  const sorted = [...values].sort((a, b) => a - b);
  const mid = Math.floor(sorted.length / 2);
  return sorted.length % 2 ? sorted[mid] : (sorted[mid - 1] + sorted[mid]) / 2;
}

async function heapMb(page: Page): Promise<number> {
  const cdp = await page.context().newCDPSession(page);
  await cdp.send("HeapProfiler.collectGarbage");
  const usage = (await cdp.send("Runtime.getHeapUsage")) as {
    usedSize: number;
    backingStorageSize?: number;
  };
  await cdp.detach();
  return (usage.usedSize + (usage.backingStorageSize ?? 0)) / 1024 / 1024;
}

function format(key: MetricKey, value: number): string {
  return key === "heapMb" ? value.toFixed(1) : value.toFixed(0);
}

function table(results: Results, baseline?: Results): string {
  const lines = [
    `| deck | slides | ${METRICS.map(([, label]) => label).join(" | ")} |`,
    `| --- | ---: | ${METRICS.map(() => "---:").join(" | ")} |`,
  ];
  for (const [deck, result] of Object.entries(results)) {
    const cells = METRICS.map(([key]) => {
      const after = format(key, result[key]);
      const before = baseline?.[deck]?.[key];
      if (before === undefined) return after;
      const ratio = before / Math.max(result[key], 0.01);
      return `${format(key, before)} → ${after} (${ratio >= 1 ? `${ratio.toFixed(1)}×` : `${ratio.toFixed(2)}×`})`;
    });
    lines.push(`| ${deck} | ${result.slides} | ${cells.join(" | ")} |`);
  }
  return lines.join("\n");
}

interface ProfileNode {
  id: number;
  callFrame: { functionName: string; url: string; lineNumber: number };
  children?: number[];
}

// Self time per function, the first thing to read before opening the profile in DevTools.
function printHotspots(
  deck: string,
  profile: { nodes: ProfileNode[]; samples?: number[]; timeDeltas?: number[] },
): void {
  const byId = new Map(profile.nodes.map((node) => [node.id, node]));
  const self = new Map<string, number>();
  const samples = profile.samples ?? [];
  const deltas = profile.timeDeltas ?? [];
  for (let i = 0; i < samples.length; i++) {
    const frame = byId.get(samples[i])!.callFrame;
    const key = `${frame.functionName || "(anonymous)"} ${frame.url.split("/").pop()}:${frame.lineNumber + 1}`;
    self.set(key, (self.get(key) ?? 0) + (deltas[i] ?? 0) / 1000);
  }
  const top = [...self].sort((a, b) => b[1] - a[1]).slice(0, 25);
  console.log(`\n${deck}: top self time (ms)`);
  for (const [key, ms] of top)
    console.log(`${ms.toFixed(1).padStart(8)}  ${key}`);
}

async function main(): Promise<void> {
  if (
    decks.some((deck) => !existsSync(join(BENCH_DECKS_DIR, `${deck}.pptx`)))
  ) {
    await generateBenchDecks();
  }

  if (!distDir) await buildHarness();
  if (saveBuildDir && resolve(saveBuildDir) !== resolve(distDir ?? DIST)) {
    rmSync(saveBuildDir, { recursive: true, force: true });
    cpSync(distDir ?? DIST, saveBuildDir, { recursive: true });
  }

  const server = await serve(distDir ?? DIST);
  const origin = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
  const againstServer = againstDir ? await serve(againstDir) : undefined;
  const againstOrigin = againstServer
    ? `http://127.0.0.1:${(againstServer.address() as AddressInfo).port}`
    : undefined;
  const browser = await chromium.launch({ headless: true });

  try {
    await measure(browser, origin, againstOrigin);
  } finally {
    await browser.close();
    server.close();
    againstServer?.close();
  }
}

async function buildHarness(): Promise<void> {
  await build({
    root: join(E2E, "harness"),
    configFile: false,
    logLevel: "warn",
    publicDir: false,
    esbuild: { jsx: "automatic" },
    // Core declares `sideEffects: false`, which lets Vite 8 drop the ECharts
    // registration in renderer/chart/echarts.ts and fail every chart.
    plugins: [
      {
        name: "bench-keep-chart-registration",
        transform(code, id) {
          return id.includes("chart/echarts.ts")
            ? { code, moduleSideEffects: true }
            : null;
        },
      },
    ],
    build: {
      minify: !profileDir,
      chunkSizeWarningLimit: 4096,
      sourcemap: !!profileDir,
      outDir: DIST,
      emptyOutDir: true,
      rollupOptions: { input: join(E2E, "harness", "bench.html") },
    },
  });
}

async function sample(
  browser: Browser,
  origin: string,
  deck: string,
): Promise<Sample> {
  const context = await browser.newContext({
    viewport: { width: 1400, height: 900 },
  });
  const page = await context.newPage();
  await page.goto(`${origin}/`);
  const result = await page.evaluate(
    (url) => window.__bench!(url),
    `/decks/${deck}.pptx`,
  );
  const heap = await heapMb(page);
  await context.close();
  return { ...result, heapMb: heap };
}

function summarize(samples: Sample[]): DeckResult {
  const summary = { slides: samples[0].slides } as DeckResult;
  for (const [key] of METRICS) {
    summary[key] = median(samples.map((entry) => entry[key]));
  }
  return summary;
}

function readResults(file: string): Results {
  const saved = JSON.parse(readFileSync(file, "utf8")) as
    | Results
    | { after: Results };
  return "after" in saved ? (saved.after as Results) : (saved as Results);
}

async function measure(
  browser: Browser,
  origin: string,
  againstOrigin: string | undefined,
): Promise<void> {
  if (shotsDir) {
    for (const deck of decks) {
      const dir = join(shotsDir, deck);
      mkdirSync(dir, { recursive: true });
      const page = await browser.newPage({
        viewport: { width: 1400, height: 900 },
      });
      const warnings = new Set<string>();
      page.on("console", (message) => {
        if (message.type() === "warning" || message.type() === "error") {
          warnings.add(message.text());
        }
      });
      page.on("pageerror", (error) => warnings.add(String(error)));
      await page.goto(`${origin}/`);
      const { slides } = await page.evaluate(
        (url) => window.__benchOpen!(url),
        `/decks/${deck}.pptx`,
      );
      for (let index = 0; index < slides; index++) {
        await page.evaluate((i) => window.__benchShow!(i), index);
        await page.locator("#bench-stage").screenshot({
          path: join(dir, `${String(index + 1).padStart(3, "0")}.png`),
        });
      }
      await page.close();
      console.log(`${deck}: ${slides} slides → ${dir}`);
      for (const warning of warnings) console.log(`  ${warning}`);
    }
    return;
  }

  if (profileDir) {
    mkdirSync(profileDir, { recursive: true });
    for (const deck of decks) {
      const page = await browser.newPage({
        viewport: { width: 1400, height: 900 },
      });
      await page.goto(`${origin}/`);
      const cdp = await page.context().newCDPSession(page);
      await cdp.send("Profiler.enable");
      await cdp.send("Profiler.setSamplingInterval", { interval: 100 });
      await cdp.send("Profiler.start");
      await page.evaluate((url) => window.__bench!(url), `/decks/${deck}.pptx`);
      const { profile } = await cdp.send("Profiler.stop");
      writeFileSync(
        join(profileDir, `${deck}.cpuprofile`),
        JSON.stringify(profile),
      );
      printHotspots(deck, profile);
      await page.close();
    }
    return;
  }

  const results: Results = {};
  const before: Results = {};
  for (const deck of decks) {
    const samples: Sample[] = [];
    const beforeSamples: Sample[] = [];
    for (let run = 0; run < runs; run++) {
      // Alternating which build goes first keeps warm-up out of the ratio.
      if (againstOrigin && run % 2 === 0) {
        beforeSamples.push(await sample(browser, againstOrigin, deck));
      }
      samples.push(await sample(browser, origin, deck));
      if (againstOrigin && run % 2 === 1) {
        beforeSamples.push(await sample(browser, againstOrigin, deck));
      }
    }
    results[deck] = summarize(samples);
    if (againstOrigin) before[deck] = summarize(beforeSamples);
    console.log(
      `${deck}: ${METRICS.map(([key, label]) => `${label} ${format(key, results[deck][key])}`).join(", ")}`,
    );
  }

  const baseline = againstOrigin
    ? before
    : compareFile
      ? readResults(compareFile)
      : undefined;
  console.log(
    `\nMedian of ${runs} runs${againstOrigin ? `, alternating with ${againstDir}` : ""}, milliseconds unless noted.\n`,
  );
  console.log(table(results, baseline));
  if (outFile) {
    writeFileSync(
      outFile,
      JSON.stringify(
        againstOrigin ? { before, after: results } : results,
        null,
        2,
      ),
    );
  }
}

await main();
