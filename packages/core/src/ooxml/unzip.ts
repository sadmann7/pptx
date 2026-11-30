// Reads a zip's central directory and inflates entries with the platform's
// DecompressionStream, which runs native zlib instead of JSZip's JavaScript
// inflate. Archives it doesn't cover (zip64, encryption, split archives, other
// compression methods) return undefined so the caller can fall back to JSZip.

const EOCD_SIGNATURE = 0x06054b50;
const CENTRAL_SIGNATURE = 0x02014b50;
const LOCAL_SIGNATURE = 0x04034b50;
const EOCD_SIZE = 22;
const MAX_COMMENT_SIZE = 0xffff;
const UNICODE_PATH_EXTRA_FIELD = 0x7075;

export interface ZipDirectoryEntry {
  name: string;
  isDir: boolean;
  method: number;
  compressedSize: number;
  uncompressedSize: number;
  localHeaderOffset: number;
}

let utf8Decoder: TextDecoder | undefined;

// Keeps a leading BOM, as JSZip's string output does; parseXml strips it.
export function decodeUtf8(bytes: Uint8Array): string {
  utf8Decoder ??= new TextDecoder("utf-8", { ignoreBOM: true });
  return utf8Decoder.decode(bytes);
}

let hasNativeInflate: boolean | undefined;

// Some runtimes ship DecompressionStream without the "deflate-raw" format.
export function getHasNativeInflate(): boolean {
  if (hasNativeInflate === undefined) {
    try {
      new DecompressionStream("deflate-raw");
      hasNativeInflate = true;
    } catch {
      hasNativeInflate = false;
    }
  }
  return hasNativeInflate;
}

// JSZip's `utils.resolve`, which names every entry it loads: drops `.` and
// empty segments and resolves `..`, so `./ppt//a.xml` is `ppt/a.xml`.
function resolveEntryName(name: string): string {
  const parts = name.split("/");
  const result: string[] = [];
  for (let index = 0; index < parts.length; index++) {
    const part = parts[index];
    if (
      part === "." ||
      (part === "" && index !== 0 && index !== parts.length - 1)
    ) {
      continue;
    }
    if (part === "..") result.pop();
    else result.push(part);
  }
  return result.join("/");
}

function findEndOfCentralDirectory(view: DataView): number {
  const min = Math.max(0, view.byteLength - EOCD_SIZE - MAX_COMMENT_SIZE);
  for (let offset = view.byteLength - EOCD_SIZE; offset >= min; offset--) {
    if (view.getUint32(offset, true) === EOCD_SIGNATURE) return offset;
  }
  return -1;
}

function hasExtraField(
  bytes: Uint8Array,
  view: DataView,
  start: number,
  length: number,
  id: number,
): boolean {
  let offset = start;
  const end = Math.min(start + length, bytes.byteLength);
  while (offset + 4 <= end) {
    if (view.getUint16(offset, true) === id) return true;
    offset += 4 + view.getUint16(offset + 2, true);
  }
  return false;
}

export function readZipDirectory(
  bytes: Uint8Array,
): ZipDirectoryEntry[] | undefined {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.byteLength < EOCD_SIZE) return undefined;
  const eocd = findEndOfCentralDirectory(view);
  if (eocd < 0) return undefined;

  const diskNumber = view.getUint16(eocd + 4, true);
  const centralDisk = view.getUint16(eocd + 6, true);
  const diskEntries = view.getUint16(eocd + 8, true);
  const totalEntries = view.getUint16(eocd + 10, true);
  const centralSize = view.getUint32(eocd + 12, true);
  const centralOffset = view.getUint32(eocd + 16, true);
  if (
    diskNumber !== 0 ||
    centralDisk !== 0 ||
    diskEntries !== totalEntries ||
    totalEntries === 0xffff ||
    centralSize === 0xffffffff ||
    centralOffset === 0xffffffff ||
    centralOffset + centralSize > eocd
  ) {
    return undefined;
  }

  const entries: ZipDirectoryEntry[] = [];
  let offset = centralOffset;
  for (let i = 0; i < totalEntries; i++) {
    if (
      offset + 46 > bytes.byteLength ||
      view.getUint32(offset, true) !== CENTRAL_SIGNATURE
    ) {
      return undefined;
    }
    const flags = view.getUint16(offset + 8, true);
    const method = view.getUint16(offset + 10, true);
    const compressedSize = view.getUint32(offset + 20, true);
    const uncompressedSize = view.getUint32(offset + 24, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extraLength = view.getUint16(offset + 30, true);
    const commentLength = view.getUint16(offset + 32, true);
    const externalAttributes = view.getUint32(offset + 38, true);
    const localHeaderOffset = view.getUint32(offset + 42, true);
    const nameStart = offset + 46;
    const isEncrypted = (flags & 0x1) !== 0;
    const isUtf8 = (flags & 0x800) !== 0;

    if (
      isEncrypted ||
      (method !== 0 && method !== 8) ||
      compressedSize === 0xffffffff ||
      uncompressedSize === 0xffffffff ||
      localHeaderOffset === 0xffffffff ||
      nameStart + nameLength + extraLength > bytes.byteLength ||
      (!isUtf8 &&
        hasExtraField(
          bytes,
          view,
          nameStart + nameLength,
          extraLength,
          UNICODE_PATH_EXTRA_FIELD,
        ))
    ) {
      return undefined;
    }

    const rawName = decodeUtf8(
      bytes.subarray(nameStart, nameStart + nameLength),
    );
    entries.push({
      name: resolveEntryName(rawName),
      // JSZip's test: the DOS directory bit whatever the host, or a trailing slash.
      isDir: (externalAttributes & 0x10) !== 0 || rawName.endsWith("/"),
      method,
      compressedSize,
      uncompressedSize,
      localHeaderOffset,
    });
    offset = nameStart + nameLength + extraLength + commentLength;
  }
  return entries;
}

function concat(chunks: Uint8Array[], total: number): Uint8Array {
  if (chunks.length === 1) return chunks[0];
  const out = new Uint8Array(total);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out;
}

function sizeMismatch(name: string): Error {
  return new Error(`Corrupted zip: ${name} doesn't match its declared size.`);
}

const INPUT_SLICE_BYTES = 16 * 1024;

// Stops at the declared size, like JSZip's check, so a lying header can't slip
// past the read limits. The input goes in slices with backpressure because
// Chromium inflates a whole write before the first read returns.
async function inflateRaw(
  data: Uint8Array,
  name: string,
  expectedSize: number,
): Promise<Uint8Array> {
  const stream = new DecompressionStream("deflate-raw");
  const writer = stream.writable.getWriter();
  const pump = (async () => {
    for (
      let offset = 0;
      offset < data.byteLength;
      offset += INPUT_SLICE_BYTES
    ) {
      await writer.ready;
      await writer.write(
        data.subarray(
          offset,
          offset + INPUT_SLICE_BYTES,
        ) as Uint8Array<ArrayBuffer>,
      );
    }
    await writer.close();
  })();
  // The reader reports a corrupt or cancelled stream; this would only repeat it.
  pump.catch(() => undefined);

  const reader = stream.readable.getReader();
  const chunks: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    let result: ReadableStreamReadResult<Uint8Array>;
    try {
      result = await reader.read();
    } catch (error) {
      throw new Error(`Corrupted zip: can't inflate ${name}.`, {
        cause: error,
      });
    }
    if (result.done) break;
    total += result.value.byteLength;
    if (total > expectedSize) {
      reader.cancel().catch(() => undefined);
      throw sizeMismatch(name);
    }
    chunks.push(result.value);
  }
  if (total !== expectedSize) throw sizeMismatch(name);
  return concat(chunks, total);
}

export async function inflateZipEntry(
  bytes: Uint8Array,
  entry: ZipDirectoryEntry,
): Promise<Uint8Array> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const header = entry.localHeaderOffset;
  if (
    header + 30 > bytes.byteLength ||
    view.getUint32(header, true) !== LOCAL_SIGNATURE
  ) {
    throw new Error(`Corrupted zip: missing local header for ${entry.name}.`);
  }
  const start =
    header +
    30 +
    view.getUint16(header + 26, true) +
    view.getUint16(header + 28, true);
  const end = start + entry.compressedSize;
  if (end > bytes.byteLength) {
    throw new Error(`Corrupted zip: ${entry.name} runs past the archive.`);
  }

  // JSZip reads any entry that declares no data as empty, without inflating it.
  if (entry.uncompressedSize === 0) return new Uint8Array(0);
  const data = bytes.subarray(start, end);
  if (entry.method === 0) {
    if (data.byteLength !== entry.uncompressedSize) {
      throw sizeMismatch(entry.name);
    }
    return data.slice();
  }
  return inflateRaw(data, entry.name, entry.uncompressedSize);
}
