/**
 * Compares two `pnpm bench --shots` directories pixel by pixel:
 *
 *   pnpm bench:diff <before-dir> <after-dir> [--out diff-dir]
 *
 * Prints, per deck, how many slides match exactly and the worst slide, and
 * writes a red-on-grey diff image for every slide that differs. Exits non-zero
 * when any slide differs or is missing.
 */
import { existsSync, mkdirSync, readdirSync } from "node:fs";
import { join } from "node:path";
import sharp from "sharp";

const [before, after] = process.argv
  .slice(2)
  .filter((arg) => !arg.startsWith("--"));
const outIndex = process.argv.indexOf("--out");
const outDir = outIndex >= 0 ? process.argv[outIndex + 1] : undefined;

if (!before || !after) {
  console.error("usage: pnpm bench:diff <before-dir> <after-dir> [--out dir]");
  process.exit(2);
}

async function raw(path: string) {
  const { data, info } = await sharp(path)
    .ensureAlpha()
    .raw()
    .toBuffer({ resolveWithObject: true });
  return { data, width: info.width, height: info.height };
}

function deckDirs(dir: string): string[] {
  if (!existsSync(dir)) {
    console.error(`${dir} doesn't exist`);
    process.exit(2);
  }
  return readdirSync(dir, { withFileTypes: true })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
}

let failed = false;
const beforeDecks = deckDirs(before);
for (const deck of deckDirs(after)) {
  if (!existsSync(join(before, deck))) {
    console.log(`${deck}: missing before`);
    failed = true;
  }
}
for (const deck of beforeDecks) {
  const slides = readdirSync(join(before, deck))
    .filter((file) => file.endsWith(".png"))
    .sort();
  for (const file of existsSync(join(after, deck))
    ? readdirSync(join(after, deck))
    : []) {
    if (file.endsWith(".png") && !slides.includes(file)) {
      console.log(`${deck}/${file}: missing before`);
      failed = true;
    }
  }
  let identical = 0;
  let worst = { file: "", pixels: 0 };
  for (const file of slides) {
    const afterPath = join(after, deck, file);
    if (!existsSync(afterPath)) {
      console.log(`${deck}/${file}: missing after`);
      failed = true;
      continue;
    }
    const a = await raw(join(before, deck, file));
    const b = await raw(afterPath);
    if (a.width !== b.width || a.height !== b.height) {
      console.log(
        `${deck}/${file}: size ${a.width}x${a.height} → ${b.width}x${b.height}`,
      );
      failed = true;
      continue;
    }
    let pixels = 0;
    const diff = Buffer.alloc(a.data.length);
    for (let i = 0; i < a.data.length; i += 4) {
      const differs =
        a.data[i] !== b.data[i] ||
        a.data[i + 1] !== b.data[i + 1] ||
        a.data[i + 2] !== b.data[i + 2] ||
        a.data[i + 3] !== b.data[i + 3];
      const grey = Math.round(
        (a.data[i] + a.data[i + 1] + a.data[i + 2]) / 9 + 170,
      );
      diff[i] = differs ? 255 : grey;
      diff[i + 1] = differs ? 0 : grey;
      diff[i + 2] = differs ? 0 : grey;
      diff[i + 3] = 255;
      if (differs) pixels++;
    }
    if (pixels === 0) {
      identical++;
      continue;
    }
    failed = true;
    if (pixels > worst.pixels) worst = { file, pixels };
    if (outDir) {
      mkdirSync(join(outDir, deck), { recursive: true });
      await sharp(diff, {
        raw: { width: a.width, height: a.height, channels: 4 },
      })
        .png()
        .toFile(join(outDir, deck, file));
    }
  }
  console.log(
    `${deck}: ${identical}/${slides.length} identical${worst.pixels ? `, worst ${worst.file} with ${worst.pixels} pixels` : ""}`,
  );
}

process.exit(failed ? 1 : 0);
