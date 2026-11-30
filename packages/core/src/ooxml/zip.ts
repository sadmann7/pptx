import JSZip from "jszip";

import type { MediaResolver, ResolvedMedia } from "../media/resolve";
import { resolveMediaPathCandidates } from "../media/resolve";
import { decodeZipPath, PptxPackage } from "./package";
import {
  decodeUtf8,
  getHasNativeInflate,
  inflateZipEntry,
  readZipDirectory,
} from "./unzip";

export interface PptxFiles {
  contentTypes: string;
  presentation: string;
  presentationRels: string;
  slides: Map<string, string>;
  slideRels: Map<string, string>;
  slideLayouts: Map<string, string>;
  slideLayoutRels: Map<string, string>;
  slideMasters: Map<string, string>;
  slideMasterRels: Map<string, string>;
  themes: Map<string, string>;
  themeOverrides?: Map<string, string>;
  media: Map<string, Uint8Array>;
  mediaResolver?: MediaResolver;
  tableStyles?: string;
  charts: Map<string, string>; // ppt/charts/chart*.xml.
  chartRels?: Map<string, string>; // ppt/charts/_rels/chart*.xml.rels.
  chartStyles: Map<string, string>; // ppt/charts/style*.xml.
  chartColors: Map<string, string>; // ppt/charts/colors*.xml.
  diagramDrawings: Map<string, string>; // ppt/diagrams/drawing*.xml (SmartArt fallback).
  fonts: Map<string, Uint8Array>; // ppt/fonts/* (embedded fonts).
  /**
   * The source package kept for round-trip saves, present when parsed with
   * `keepSourcePackage: true`.
   */
  sourcePackage?: PptxPackage;
}

export interface PptxReadOptions {
  /**
   * Resource limits enforced while reading, with {@link RECOMMENDED_PPTX_READ_LIMITS} as
   * sensible defaults for untrusted input.
   *
   * @default no limits
   */
  limits?: PptxReadLimits;
  /** Called after each zip entry is read, with the processed and total entry counts. */
  onProgress?: (done: number, total: number) => void;
  /**
   * Whether to keep the source archive on `PptxFiles.sourcePackage` so edits can be written
   * back to a .pptx.
   *
   * @default false
   */
  keepSourcePackage?: boolean;
  /**
   * Whether to decode media on demand, leaving `PptxFiles.media` empty until
   * `mediaResolver.resolve()` is called.
   *
   * @default false
   */
  lazyMedia?: boolean;
}

export interface PptxReadLimits {
  /** Maximum number of non-directory entries in the zip archive. */
  maxEntries?: number;
  /** Maximum uncompressed size for any single entry (bytes). */
  maxEntryUncompressedBytes?: number;
  /** Maximum total uncompressed size across all entries (bytes). */
  maxTotalUncompressedBytes?: number;
  /** Maximum uncompressed size across media entries under `ppt/media/` (bytes). */
  maxMediaBytes?: number;
  /** Maximum concurrent zip entry reads during parsing. */
  maxConcurrency?: number;
}

export const RECOMMENDED_PPTX_READ_LIMITS = Object.freeze({
  maxEntries: 4_000,
  maxEntryUncompressedBytes: 32 * 1024 * 1024,
  maxTotalUncompressedBytes: 256 * 1024 * 1024,
  maxMediaBytes: 192 * 1024 * 1024,
  maxConcurrency: 8,
}) satisfies Required<PptxReadLimits>;

function throwZipLimitExceeded(reason: string): never {
  throw new Error(`PPTX read limit exceeded: ${reason}.`);
}

function getIsMediaPath(path: string): boolean {
  return path.startsWith("ppt/media/");
}

function getIsFontPath(path: string): boolean {
  return path.startsWith("ppt/fonts/") && !path.endsWith(".rels");
}

function setPathMapEntry<T>(map: Map<string, T>, path: string, value: T): void {
  map.set(path, value);
  const decodedPath = decodeZipPath(path);
  if (decodedPath !== path && !map.has(decodedPath)) {
    map.set(decodedPath, value);
  }
}

function readUncompressedSize(file: JSZip.JSZipObject): number | undefined {
  const data = (file as unknown as { _data?: { uncompressedSize?: number } })
    ._data;
  const size = data?.uncompressedSize;
  return typeof size === "number" && Number.isFinite(size) ? size : undefined;
}

function textByteLength(text: string): number {
  return new TextEncoder().encode(text).byteLength;
}

interface ArchiveEntry {
  path: string;
  // The size the zip directory declares, which the decoded size is checked against.
  declaredSize?: number;
  readBytes(): Promise<Uint8Array>;
  // `byteLength` is the decoded size in bytes, computed only when asked.
  readText(): Promise<{ text: string; byteLength: () => number }>;
}

interface Archive {
  entries: ArchiveEntry[];
  // JSZip parses lazily, so this costs a directory read and no inflating.
  loadJsZip: () => Promise<JSZip>;
}

function readNativeArchive(buffer: ArrayBuffer): Archive | undefined {
  if (!getHasNativeInflate()) return undefined;
  const bytes = new Uint8Array(buffer);
  const directory = readZipDirectory(bytes);
  if (!directory) return undefined;

  const entries = new Map<string, ArchiveEntry>();
  for (const entry of directory) {
    if (entry.isDir) {
      entries.delete(entry.name);
      continue;
    }
    // A repeated name keeps the first one's position and the last one's data, like JSZip.
    entries.set(entry.name, {
      path: entry.name,
      declaredSize: entry.uncompressedSize,
      readBytes: () => inflateZipEntry(bytes, entry),
      readText: async () => {
        const data = await inflateZipEntry(bytes, entry);
        return { text: decodeUtf8(data), byteLength: () => data.byteLength };
      },
    });
  }
  return {
    entries: [...entries.values()],
    loadJsZip: () => JSZip.loadAsync(buffer),
  };
}

async function readJsZipArchive(buffer: ArrayBuffer): Promise<Archive> {
  const zip = await JSZip.loadAsync(buffer);
  const entries = Object.entries(zip.files)
    .filter(([, file]) => !file.dir)
    .map(([path, file]): ArchiveEntry => ({
      path,
      declaredSize: readUncompressedSize(file),
      readBytes: () => file.async("uint8array"),
      readText: async () => {
        const text = await file.async("string");
        return { text, byteLength: () => textByteLength(text) };
      },
    }));
  return { entries, loadJsZip: async () => zip };
}

interface PptxReadLimitState {
  limits: PptxReadLimits;
  knownSizeByPath: Map<string, number>;
  knownTotalBytes: number;
  knownMediaBytes: number;
  unknownTotalBytes: number;
  unknownMediaBytes: number;
}

interface LazyMediaEntry {
  path: string;
  file: ArchiveEntry;
}

class ZipLazyMediaResolver implements MediaResolver {
  private inflight = new Map<string, Promise<Uint8Array>>();
  private loadedPaths = new Set<string>();
  readonly totalCount: number;

  constructor(
    private readonly entries: Map<string, LazyMediaEntry>,
    private readonly media: Map<string, Uint8Array>,
    private readonly state: PptxReadLimitState,
    readonly totalBytes: number,
  ) {
    this.totalCount = new Set(
      Array.from(entries.values(), (entry) => entry.path),
    ).size;
  }

  get loadedBytes(): number {
    let total = 0;
    for (const path of this.loadedPaths) {
      total += this.media.get(path)?.byteLength ?? 0;
    }
    return total;
  }

  get loadedCount(): number {
    return this.loadedPaths.size;
  }

  async resolve(target: string): Promise<ResolvedMedia | undefined> {
    for (const mediaPath of resolveMediaPathCandidates(target)) {
      const data = this.media.get(mediaPath);
      if (data) return { mediaPath, data };
    }

    for (const mediaPath of resolveMediaPathCandidates(target)) {
      const entry = this.entries.get(mediaPath);
      if (!entry) continue;

      const data = await this.readEntry(entry);
      return { mediaPath, data };
    }

    return undefined;
  }

  private async readEntry(entry: LazyMediaEntry): Promise<Uint8Array> {
    let read = this.inflight.get(entry.path);
    if (!read) {
      read = readZipBinaryEntry(entry.path, entry.file, this.state).then(
        (bytes) => {
          setPathMapEntry(this.media, entry.path, bytes);
          this.loadedPaths.add(entry.path);
          return bytes;
        },
      );
      this.inflight.set(entry.path, read);
    }

    try {
      return await read;
    } finally {
      this.inflight.delete(entry.path);
    }
  }
}

function validateDecodedEntrySize(
  path: string,
  getSize: () => number,
  state: PptxReadLimitState,
): void {
  const isKnownSize = state.knownSizeByPath.has(path);
  if (isKnownSize && state.limits.maxEntryUncompressedBytes === undefined) {
    return;
  }

  const size = getSize();
  if (
    state.limits.maxEntryUncompressedBytes !== undefined &&
    size > state.limits.maxEntryUncompressedBytes
  ) {
    throwZipLimitExceeded(
      `${path} is ${size} bytes > maxEntryUncompressedBytes ${state.limits.maxEntryUncompressedBytes}`,
    );
  }

  if (isKnownSize) return;

  state.unknownTotalBytes += size;
  const totalBytes = state.knownTotalBytes + state.unknownTotalBytes;
  if (
    state.limits.maxTotalUncompressedBytes !== undefined &&
    totalBytes > state.limits.maxTotalUncompressedBytes
  ) {
    throwZipLimitExceeded(
      `total uncompressed bytes ${totalBytes} > maxTotalUncompressedBytes ${state.limits.maxTotalUncompressedBytes}`,
    );
  }

  if (getIsMediaPath(path)) {
    state.unknownMediaBytes += size;
    const mediaBytes = state.knownMediaBytes + state.unknownMediaBytes;
    if (
      state.limits.maxMediaBytes !== undefined &&
      mediaBytes > state.limits.maxMediaBytes
    ) {
      throwZipLimitExceeded(
        `media bytes ${mediaBytes} > maxMediaBytes ${state.limits.maxMediaBytes}`,
      );
    }
  }
}

async function readZipTextEntry(
  path: string,
  file: ArchiveEntry,
  state: PptxReadLimitState,
): Promise<string> {
  const { text, byteLength } = await file.readText();
  validateDecodedEntrySize(path, byteLength, state);
  return text;
}

async function readZipBinaryEntry(
  path: string,
  file: ArchiveEntry,
  state: PptxReadLimitState,
): Promise<Uint8Array> {
  const bytes = await file.readBytes();
  validateDecodedEntrySize(path, () => bytes.byteLength, state);
  return bytes;
}

async function countUncategorizedEntryIfNeeded(
  path: string,
  file: ArchiveEntry,
  state: PptxReadLimitState,
): Promise<void> {
  if (state.knownSizeByPath.has(path)) return;
  if (
    state.limits.maxEntryUncompressedBytes === undefined &&
    state.limits.maxTotalUncompressedBytes === undefined
  ) {
    return;
  }

  const bytes = await file.readBytes();
  validateDecodedEntrySize(path, () => bytes.byteLength, state);
}

async function mapWithConcurrency<T>(
  items: T[],
  concurrency: number,
  mapper: (item: T) => Promise<void>,
): Promise<void> {
  if (items.length === 0) return;
  const workerCount = Math.min(concurrency, items.length);
  let cursor = 0;

  const workers = Array.from({ length: workerCount }, async () => {
    while (true) {
      const index = cursor++;
      if (index >= items.length) return;
      await mapper(items[index]);
    }
  });

  await Promise.all(workers);
}

/** Reads a .pptx buffer and extracts its parts, categorized by type. */
export async function readPptx(
  buffer: ArrayBuffer,
  options: PptxReadOptions = {},
): Promise<PptxFiles> {
  return readPptxInternal(buffer, options.limits ?? {}, {
    lazyMedia: options.lazyMedia ?? false,
    onProgress: options.onProgress,
    keepSourcePackage: options.keepSourcePackage,
  });
}

async function readPptxInternal(
  buffer: ArrayBuffer,
  limits: PptxReadLimits,
  options: {
    lazyMedia: boolean;
    onProgress?: (done: number, total: number) => void;
    keepSourcePackage?: boolean;
  },
): Promise<PptxFiles> {
  const maxConcurrency = limits.maxConcurrency ?? 8;
  if (!Number.isInteger(maxConcurrency) || maxConcurrency < 1) {
    throwZipLimitExceeded(
      `maxConcurrency ${limits.maxConcurrency} must be an integer >= 1`,
    );
  }

  const archive = readNativeArchive(buffer) ?? (await readJsZipArchive(buffer));
  const entries = archive.entries;

  if (limits.maxEntries !== undefined && entries.length > limits.maxEntries) {
    throwZipLimitExceeded(
      `entries ${entries.length} > maxEntries ${limits.maxEntries}`,
    );
  }

  const knownSizeByPath = new Map<string, number>();
  let knownTotalBytes = 0;
  let knownMediaBytes = 0;

  for (const file of entries) {
    const normalizedPath = file.path.replace(/\\/g, "/");
    const size = file.declaredSize;
    if (size === undefined) continue;

    knownSizeByPath.set(normalizedPath, size);

    if (
      limits.maxEntryUncompressedBytes !== undefined &&
      size > limits.maxEntryUncompressedBytes
    ) {
      throwZipLimitExceeded(
        `${normalizedPath} is ${size} bytes > maxEntryUncompressedBytes ${limits.maxEntryUncompressedBytes}`,
      );
    }

    knownTotalBytes += size;
    if (
      limits.maxTotalUncompressedBytes !== undefined &&
      knownTotalBytes > limits.maxTotalUncompressedBytes
    ) {
      throwZipLimitExceeded(
        `total uncompressed bytes ${knownTotalBytes} > maxTotalUncompressedBytes ${limits.maxTotalUncompressedBytes}`,
      );
    }

    if (getIsMediaPath(normalizedPath)) {
      knownMediaBytes += size;
      if (
        limits.maxMediaBytes !== undefined &&
        knownMediaBytes > limits.maxMediaBytes
      ) {
        throwZipLimitExceeded(
          `media bytes ${knownMediaBytes} > maxMediaBytes ${limits.maxMediaBytes}`,
        );
      }
    }
  }

  const result: PptxFiles = {
    contentTypes: "",
    presentation: "",
    presentationRels: "",
    slides: new Map(),
    slideRels: new Map(),
    slideLayouts: new Map(),
    slideLayoutRels: new Map(),
    slideMasters: new Map(),
    slideMasterRels: new Map(),
    themes: new Map(),
    themeOverrides: new Map(),
    media: new Map(),
    charts: new Map(),
    chartRels: new Map(),
    chartStyles: new Map(),
    chartColors: new Map(),
    diagramDrawings: new Map(),
    fonts: new Map(),
  };

  const limitState: PptxReadLimitState = {
    limits,
    knownSizeByPath,
    knownTotalBytes,
    knownMediaBytes,
    unknownTotalBytes: 0,
    unknownMediaBytes: 0,
  };
  const lazyMediaEntries = new Map<string, LazyMediaEntry>();

  let entriesDone = 0;
  const reportEntryDone = (): void => {
    entriesDone += 1;
    options.onProgress?.(entriesDone, entries.length);
  };

  await mapWithConcurrency(entries, maxConcurrency, async (file) => {
    try {
      await categorizeEntry(file.path, file);
    } finally {
      reportEntryDone();
    }
  });

  async function categorizeEntry(
    path: string,
    file: ArchiveEntry,
  ): Promise<void> {
    const normalizedPath = path.replace(/\\/g, "/");

    if (normalizedPath === "[Content_Types].xml") {
      result.contentTypes = await readZipTextEntry(
        normalizedPath,
        file,
        limitState,
      );
      return;
    }

    if (normalizedPath === "ppt/presentation.xml") {
      result.presentation = await readZipTextEntry(
        normalizedPath,
        file,
        limitState,
      );
      return;
    }

    if (normalizedPath === "ppt/_rels/presentation.xml.rels") {
      result.presentationRels = await readZipTextEntry(
        normalizedPath,
        file,
        limitState,
      );
      return;
    }

    if (normalizedPath === "ppt/tableStyles.xml") {
      result.tableStyles = await readZipTextEntry(
        normalizedPath,
        file,
        limitState,
      );
      return;
    }

    if (getIsMediaPath(normalizedPath)) {
      if (options.lazyMedia) {
        setPathMapEntry(lazyMediaEntries, normalizedPath, {
          path: normalizedPath,
          file,
        });
        return;
      }

      const bytes = await readZipBinaryEntry(normalizedPath, file, limitState);
      setPathMapEntry(result.media, normalizedPath, bytes);
      return;
    }

    if (getIsFontPath(normalizedPath)) {
      const bytes = await readZipBinaryEntry(normalizedPath, file, limitState);
      setPathMapEntry(result.fonts, normalizedPath, bytes);
      return;
    }

    if (/^ppt\/slides\/_rels\/[^/]+\.xml\.rels$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slideRels,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/slides\/[^/]+\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slides,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/slideLayouts\/_rels\/[^/]+\.xml\.rels$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slideLayoutRels,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/slideLayouts\/[^/]+\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slideLayouts,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/slideMasters\/_rels\/[^/]+\.xml\.rels$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slideMasterRels,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/slideMasters\/[^/]+\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.slideMasters,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    // A master finds its theme by relationship, so some generators nest it
    // (ppt/slideMasters/theme/theme2.xml); match a theme/ folder at any depth.
    if (
      /^ppt\/(?:[^/]+\/)*theme\/(?!themeOverride[^/]*\.xml$)[^/]+\.xml$/.test(
        normalizedPath,
      )
    ) {
      setPathMapEntry(
        result.themes,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (
      /^ppt\/(?:[^/]+\/)*theme\/themeOverride[^/]*\.xml$/.test(normalizedPath)
    ) {
      if (result.themeOverrides) {
        setPathMapEntry(
          result.themeOverrides,
          normalizedPath,
          await readZipTextEntry(normalizedPath, file, limitState),
        );
      }
      return;
    }

    // Chart parts canonically live in ppt/charts/, but the location is
    // relationship-defined, and some generators (e.g. Open XML SDK) nest them
    // per-slide (ppt/slides/charts/chart1.xml), so match any depth under ppt/.
    if (
      /^ppt\/(?:[^/]+\/)*charts\/_rels\/[^/]+\.xml\.rels$/.test(normalizedPath)
    ) {
      if (result.chartRels) {
        setPathMapEntry(
          result.chartRels,
          normalizedPath,
          await readZipTextEntry(normalizedPath, file, limitState),
        );
      }
      return;
    }

    if (
      /^ppt\/(?:[^/]+\/)*charts\/(?!style[^/]*\.xml$)(?!colors[^/]*\.xml$)[^/]+\.xml$/.test(
        normalizedPath,
      )
    ) {
      setPathMapEntry(
        result.charts,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/(?:[^/]+\/)*charts\/style[^/]*\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.chartStyles,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/(?:[^/]+\/)*charts\/colors[^/]*\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.chartColors,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    if (/^ppt\/diagrams\/[^/]+\.xml$/.test(normalizedPath)) {
      setPathMapEntry(
        result.diagramDrawings,
        normalizedPath,
        await readZipTextEntry(normalizedPath, file, limitState),
      );
      return;
    }

    await countUncategorizedEntryIfNeeded(normalizedPath, file, limitState);
  }

  if (options.lazyMedia) {
    result.mediaResolver = new ZipLazyMediaResolver(
      lazyMediaEntries,
      result.media,
      limitState,
      knownMediaBytes,
    );
  }

  if (options.keepSourcePackage) {
    result.sourcePackage = new PptxPackage(await archive.loadJsZip());
  }

  return result;
}
