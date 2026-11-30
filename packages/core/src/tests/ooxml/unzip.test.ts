import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import {
  getHasNativeInflate,
  inflateZipEntry,
  readZipDirectory,
} from "../../ooxml/unzip";
import { readPptx } from "../../ooxml/zip";
import { buildCustomPptx, fakePngBytes } from "../fixtures/fixture-extras";

const BOM_SLIDE = `﻿<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree/></p:cSld></p:sld>`;

async function deck(compression: "STORE" | "DEFLATE"): Promise<ArrayBuffer> {
  const source = await buildCustomPptx({
    extraFiles: {
      "ppt/media/image1.png": fakePngBytes(64),
      "ppt/fonts/font1.fntdata": fakePngBytes(48),
      "ppt/notesSlides/notesSlide1.xml": "<p:notes/>",
      "ppt/media/café photo.png": fakePngBytes(16),
    },
  });
  const zip = await JSZip.loadAsync(source);
  zip.file("ppt/slides/slide1.xml", BOM_SLIDE);
  zip.folder("ppt/embeddings");
  return zip.generateAsync({ type: "arraybuffer", compression });
}

async function expectSameAsJsZip(buffer: ArrayBuffer): Promise<void> {
  const zip = await JSZip.loadAsync(buffer);
  const files = await readPptx(buffer);

  const textMaps = [
    files.slides,
    files.slideRels,
    files.slideLayouts,
    files.slideLayoutRels,
    files.slideMasters,
    files.slideMasterRels,
    files.themes,
  ];
  for (const map of textMaps) {
    for (const [path, text] of map) {
      const entry = zip.file(path);
      if (!entry) continue;
      expect(text).toBe(await entry.async("string"));
    }
  }
  expect(files.presentation).toBe(
    await zip.file("ppt/presentation.xml")!.async("string"),
  );
  expect(files.contentTypes).toBe(
    await zip.file("[Content_Types].xml")!.async("string"),
  );
  for (const map of [files.media, files.fonts]) {
    for (const [path, bytes] of map) {
      const entry = zip.file(path);
      if (!entry) continue;
      expect(bytes).toEqual(await entry.async("uint8array"));
    }
  }
  expect([...files.media.keys()].sort()).toEqual([
    "ppt/media/café photo.png",
    "ppt/media/image1.png",
  ]);
  expect([...files.fonts.keys()]).toEqual(["ppt/fonts/font1.fntdata"]);
}

function centralDirectoryOffset(bytes: Uint8Array): number {
  const view = new DataView(bytes.buffer);
  for (let offset = bytes.byteLength - 22; offset >= 0; offset--) {
    if (view.getUint32(offset, true) === 0x06054b50) {
      return view.getUint32(offset + 16, true);
    }
  }
  throw new Error("no end of central directory");
}

describe("readPptx native unzip", () => {
  it("reads the same parts as JSZip from a deflated deck", async () => {
    expect(getHasNativeInflate()).toBe(true);
    await expectSameAsJsZip(await deck("DEFLATE"));
  });

  it("reads the same parts as JSZip from a stored deck", async () => {
    await expectSameAsJsZip(await deck("STORE"));
  });

  it("keeps a leading byte-order mark like JSZip", async () => {
    const files = await readPptx(await deck("DEFLATE"));
    expect(files.slides.get("ppt/slides/slide1.xml")?.charCodeAt(0)).toBe(
      0xfeff,
    );
  });

  it("lists directories apart from files and inflates both methods", async () => {
    for (const compression of ["STORE", "DEFLATE"] as const) {
      const bytes = new Uint8Array(await deck(compression));
      const directory = readZipDirectory(bytes)!;
      expect(
        directory.find((entry) => entry.name === "ppt/embeddings/")?.isDir,
      ).toBe(true);
      const slide = directory.find(
        (entry) => entry.name === "ppt/slides/slide1.xml",
      )!;
      expect(slide.isDir).toBe(false);
      expect(slide.method).toBe(compression === "STORE" ? 0 : 8);
      const inflated = await inflateZipEntry(bytes, slide);
      expect(inflated.byteLength).toBe(slide.uncompressedSize);
    }
  });

  it("leaves encrypted archives to JSZip, which rejects them", async () => {
    const bytes = new Uint8Array(await deck("DEFLATE"));
    const central = centralDirectoryOffset(bytes);
    bytes[central + 8] |= 0x1;
    expect(readZipDirectory(bytes)).toBeUndefined();
    await expect(readPptx(bytes.buffer)).rejects.toThrow(/Encrypted zip/);
  });

  it("leaves zip64 archives to JSZip", async () => {
    const bytes = new Uint8Array(await deck("DEFLATE"));
    const central = centralDirectoryOffset(bytes);
    new DataView(bytes.buffer).setUint32(central + 24, 0xffffffff, true);
    expect(readZipDirectory(bytes)).toBeUndefined();
  });

  it("rejects what isn't a zip like JSZip does", async () => {
    const notZip = new TextEncoder().encode("not a zip archive at all").buffer;
    await expect(readPptx(notZip)).rejects.toThrow(/zip/i);
  });
});

function replaceAll(bytes: Uint8Array, from: string, to: string): void {
  const a = new TextEncoder().encode(from);
  const b = new TextEncoder().encode(to);
  expect(b.byteLength).toBe(a.byteLength);
  let found = 0;
  for (let i = 0; i <= bytes.byteLength - a.byteLength; i++) {
    if (a.every((byte, j) => bytes[i + j] === byte)) {
      bytes.set(b, i);
      found++;
    }
  }
  expect(found).toBeGreaterThan(0);
}

describe("readPptx native unzip against hostile headers", () => {
  it("rejects an entry that inflates past its declared size", async () => {
    const zip = await JSZip.loadAsync(await deck("DEFLATE"));
    zip.file("ppt/media/big.png", new Uint8Array(200_000));
    const bytes = new Uint8Array(
      await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" }),
    );
    const entry = readZipDirectory(bytes)!.find(
      (candidate) => candidate.name === "ppt/media/big.png",
    )!;
    const view = new DataView(bytes.buffer);
    const central = centralDirectoryOffset(bytes);
    for (let offset = central; offset < bytes.byteLength - 46; offset++) {
      if (
        view.getUint32(offset, true) === 0x02014b50 &&
        view.getUint32(offset + 42, true) === entry.localHeaderOffset
      ) {
        view.setUint32(offset + 24, 100, true);
      }
    }
    view.setUint32(entry.localHeaderOffset + 22, 100, true);

    await expect(
      readPptx(bytes.buffer, { limits: { maxMediaBytes: 1_000 } }),
    ).rejects.toThrow(/declared size/);
  });

  it("names entries the way JSZip does, dropping `./` and empty segments", async () => {
    const zip = await JSZip.loadAsync(await deck("DEFLATE"));
    zip.file("ppt/media/xxdot.png", fakePngBytes(8));
    zip.file("ppt/slideXX/slide9.xml", BOM_SLIDE);
    const bytes = new Uint8Array(
      await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" }),
    );
    replaceAll(bytes, "ppt/media/xxdot.png", "./ppt/media/dot.png");
    replaceAll(bytes, "ppt/slideXX/slide9.xml", "ppt/slides//slide9.xml");

    const files = await readPptx(bytes.buffer);
    expect(files.media.has("ppt/media/dot.png")).toBe(true);
    expect(files.slides.has("ppt/slides/slide9.xml")).toBe(true);
    const jszip = await JSZip.loadAsync(bytes.buffer);
    expect(jszip.file("ppt/media/dot.png")).not.toBeNull();
    expect(jszip.file("ppt/slides/slide9.xml")).not.toBeNull();
  });
});

describe("readPptx native unzip edge entries", () => {
  it("keeps a Unix-made file whose mode bits look like a directory", async () => {
    const bytes = new Uint8Array(await deck("DEFLATE"));
    const view = new DataView(bytes.buffer);
    const central = centralDirectoryOffset(bytes);
    for (let offset = central; offset < bytes.byteLength - 46; offset++) {
      if (view.getUint32(offset, true) !== 0x02014b50) continue;
      view.setUint8(offset + 5, 3);
      view.setUint32(offset + 38, 0o140644 << 16, true);
    }
    const files = await readPptx(bytes.buffer);
    expect(files.slides.has("ppt/slides/slide1.xml")).toBe(true);
    expect(files.presentation).not.toBe("");
  });

  it("reads a deflated entry that declares no data as empty", async () => {
    const zip = await JSZip.loadAsync(await deck("DEFLATE"));
    zip.file("ppt/fonts/empty.fntdata", new Uint8Array(0));
    const bytes = new Uint8Array(
      await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" }),
    );
    const entry = readZipDirectory(bytes)!.find(
      (candidate) => candidate.name === "ppt/fonts/empty.fntdata",
    )!;
    // JSZip stores an empty file; other writers deflate it to nothing.
    const view = new DataView(bytes.buffer);
    const central = centralDirectoryOffset(bytes);
    for (let offset = central; offset < bytes.byteLength - 46; offset++) {
      if (
        view.getUint32(offset, true) === 0x02014b50 &&
        view.getUint32(offset + 42, true) === entry.localHeaderOffset
      ) {
        view.setUint16(offset + 10, 8, true);
      }
    }
    view.setUint16(entry.localHeaderOffset + 8, 8, true);

    const files = await readPptx(bytes.buffer);
    expect(files.fonts.get("ppt/fonts/empty.fntdata")?.byteLength).toBe(0);
  });
});
