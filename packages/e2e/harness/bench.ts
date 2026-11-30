/**
 * Open-and-render benchmark page, driven by scripts/bench/run.ts against a
 * production build.
 *
 * `__bench(url)` reads and builds a deck with the options
 * `PresentationStore.load` passes (lazy media, lazy slides, first slide
 * materialized) and times each stage. Embedded fonts are left out, as
 * font-perf.spec.ts measures them, so decks that embed fonts render in
 * fallback faces. `__benchOpen(url)` and `__benchShow(index)` render one slide
 * at a time at native size for the pixel comparison.
 */
import type { PresentationData, SlideHandle } from "@diceui/pptx-core";
import {
  buildPresentation,
  materializeSlide,
  readPptx,
  renderSlide,
} from "@diceui/pptx-core";

const stage = document.getElementById("bench-stage") as HTMLDivElement;
const grid = document.getElementById("bench-grid") as HTMLDivElement;
const THUMBNAIL_SCALE = 0.15;

let parseMs = 0;
const parseFromString = Object.getOwnPropertyDescriptor(
  DOMParser.prototype,
  "parseFromString",
)!.value as DOMParser["parseFromString"];
DOMParser.prototype.parseFromString = function timedParse(
  this: DOMParser,
  ...args: Parameters<DOMParser["parseFromString"]>
) {
  const start = performance.now();
  try {
    return parseFromString.apply(this, args);
  } finally {
    parseMs += performance.now() - start;
  }
} as DOMParser["parseFromString"];

async function fetchDeck(url: string): Promise<ArrayBuffer> {
  const response = await fetch(url);
  if (!response.ok) throw new Error(`fetch ${url}: HTTP ${response.status}`);
  return response.arrayBuffer();
}

// Image decoding runs off the main thread, so a slide counts as rendered once
// its images are decoded and its layout is computed, not at the next paint.
async function settle(root: HTMLElement): Promise<void> {
  await Promise.all(
    Array.from(root.querySelectorAll("img"), (img) =>
      img.decode().catch(() => undefined),
    ),
  );
  void root.getBoundingClientRect();
}

async function open(url: string): Promise<{
  presentation: PresentationData;
  unzipMs: number;
  modelMs: number;
}> {
  const buffer = await fetchDeck(url);
  const start = performance.now();
  const files = await readPptx(buffer, { lazyMedia: true });
  const unzipped = performance.now();
  const presentation = buildPresentation(files, { lazySlides: true });
  materializeSlide(presentation, presentation.slides[0]);
  return {
    presentation,
    unzipMs: unzipped - start,
    modelMs: performance.now() - unzipped,
  };
}

declare global {
  interface Window {
    __bench?: (url: string) => Promise<BenchResult>;
    __benchOpen?: (url: string) => Promise<{
      slides: number;
      width: number;
      height: number;
    }>;
    __benchShow?: (index: number) => Promise<void>;
    __benchKeep?: unknown;
  }
}

export interface BenchResult {
  slides: number;
  unzipMs: number;
  parseMs: number;
  modelMs: number;
  firstRenderMs: number;
  firstSlideMs: number;
  allSlidesMs: number;
  domNodes: number;
}

window.__bench = async (url) => {
  parseMs = 0;
  const mediaUrlCache = new Map<string, string>();
  const { presentation, unzipMs, modelMs } = await open(url);
  const openMs = unzipMs + modelMs;

  const firstStart = performance.now();
  const first = renderSlide(presentation, presentation.slides[0], {
    mediaUrlCache,
  });
  stage.appendChild(first.element);
  await first.ready;
  await settle(stage);
  const firstRenderMs = performance.now() - firstStart;

  const handles: SlideHandle[] = [first];
  const restStart = performance.now();
  for (const slide of presentation.slides.slice(1)) {
    const handle = renderSlide(presentation, slide, { mediaUrlCache });
    const cell = document.createElement("div");
    cell.style.cssText = `display:inline-block;width:${presentation.width * THUMBNAIL_SCALE}px;height:${presentation.height * THUMBNAIL_SCALE}px;overflow:hidden`;
    handle.element.style.transformOrigin = "0 0";
    handle.element.style.transform = `scale(${THUMBNAIL_SCALE})`;
    cell.appendChild(handle.element);
    grid.appendChild(cell);
    handles.push(handle);
  }
  await Promise.all(handles.map((handle) => handle.ready));
  await settle(grid);
  const restMs = performance.now() - restStart;

  window.__benchKeep = { presentation, handles };
  return {
    slides: presentation.slides.length,
    unzipMs,
    parseMs,
    modelMs,
    firstRenderMs,
    firstSlideMs: openMs + firstRenderMs,
    allSlidesMs: openMs + firstRenderMs + restMs,
    domNodes: document.getElementsByTagName("*").length,
  };
};

let shown: { presentation: PresentationData; handle?: SlideHandle } | null =
  null;
const shotMediaCache = new Map<string, string>();

window.__benchOpen = async (url) => {
  const { presentation } = await open(url);
  shown = { presentation };
  stage.style.cssText = `position:relative;overflow:hidden;width:${presentation.width}px;height:${presentation.height}px`;
  return {
    slides: presentation.slides.length,
    width: presentation.width,
    height: presentation.height,
  };
};

window.__benchShow = async (index) => {
  if (!shown) throw new Error("no deck open");
  shown.handle?.dispose();
  stage.replaceChildren();
  const handle = renderSlide(
    shown.presentation,
    shown.presentation.slides[index],
    {
      mediaUrlCache: shotMediaCache,
    },
  );
  shown.handle = handle;
  stage.appendChild(handle.element);
  await handle.ready;
  await settle(stage);
  await new Promise((resolve) =>
    requestAnimationFrame(() => requestAnimationFrame(resolve)),
  );
};
