# @diceui/pptx-e2e

Browser tests for the renderer and editor, and the tooling for debugging what
they catch. Everything runs against a Vite harness that renders one slide of
one deck in isolation, with no viewer or docs app in the way.

## Running the tests

```bash
pnpm test                # chromium, firefox and webkit
pnpm test:headed
pnpm test:update         # re-record screenshot baselines
pnpm report
```

The Playwright config starts the harness itself, so no dev server is needed.
`production-build` also tests core's published bundle, so run
`pnpm -F @diceui/pptx-core build` first when you call Playwright directly.

## Layers

| Spec               | Asserts on                                                                                |
| ------------------ | ----------------------------------------------------------------------------------------- |
| `structural`       | the parsed model: nodes, transforms, text, with no pixels involved                        |
| `render`           | screenshot baselines per browser                                                          |
| `table-borders`    | border ownership and hairline rasterization at fractional scale                           |
| `navigation`       | switching slides in a loaded deck                                                         |
| `exported-decks`   | every slide of an exported deck renders with content and no failures                      |
| `production-build` | charts draw in a production build of core's source and of its published bundle (chromium) |
| `oracle`           | SSIM and painted coverage against PNGs exported from real PowerPoint                      |
| `editing`          | a toolbar outside the slide formats text without ending the editing (not in webkit yet)   |

Structural specs are the cheapest place to pin a parser fix; reach for pixels
only when the bug is in how something rasterizes.

## Performance

```bash
pnpm -F @diceui/pptx-core build   # font-perf needs the published bundle
pnpm test:perf                    # thumbnail-perf and font-perf, chromium only
```

Both specs report numbers instead of asserting a baseline, since timings are
machine-dependent, and both are skipped unless `PERF=1`. `thumbnail-perf` scrolls
the real thumbnail list and counts skeletons; `font-perf` decodes embedded fonts
through the Worker pool, through the main-thread fallback, and through a
time-sliced main thread, under CPU throttling, to size what the worker is worth
against the copy of the decoder it costs the bundle.

`font-perf` substitutes MTX-compressed payloads (`fixtures/fonts/`, taken from
the core decode fixtures) because every deck committed here embeds plain EOT,
where decoding is a header strip. Point it at a real deck instead with
`FONT_PERF_DECK=decks/whatever.pptx`, which measures the deck as it is.

`pnpm bench` (also from the repo root) times opening and rendering five
generated decks in headless Chromium against a production build of
`harness/bench.html`: small, text-heavy, image-heavy, 300 slides, and shapes
with charts. It reports unzip, model build, first render, time to the first
slide, time to every slide, retained heap, and the XML parsing done across the
whole run (slides parse lazily, so most of it falls inside rendering). Every
number is the median of `--runs` fresh pages (7 by default). `--out` saves
the numbers and `--compare` prints a before and after table against a saved
run. The machine's load moves
those numbers between runs, so for a before and after, save the baseline build
with `--save-build <dir>` and measure the change with `--against <dir>`, which
alternates the two builds run by run. `--profile <dir>` writes
an unminified CPU profile per deck and prints the functions with the most self
time. Embedded fonts are left out, since `font-perf` measures them, so decks
that embed fonts render in fallback faces.

A speedup must not change the output: `pnpm bench --shots <dir>` screenshots
every slide of every deck, and `pnpm bench:diff <before> <after>` compares two
such directories pixel by pixel and exits non-zero on any difference. The decks
are written to the gitignored `recordings/bench/decks/` by
`scripts/bench/decks.ts` from the fixtures here, so none is committed.

The docs editor is profiled with `pnpm profile:editor` against a production
docs build; see the header of `scripts/profile.ts` for the setup. `pnpm a11y`
runs axe over the docs playground and editing page against a docs dev server.

`pnpm tsx scripts/scan-fonts.mts` prints what each deck's font parts are, what
wrote them, and what decoding them costs; it takes directories as arguments, so
a downloaded corpus can be classified without copying anything in.

## Fixtures

Decks are listed in `specs/decks.ts`, which the oracle and exported-deck specs
both iterate; add a deck there once PowerPoint's export of it exists.

The generated decks come from `scripts/generate-fixtures.ts` (`pnpm fixtures`)
and are committed so runs are deterministic. Each is minimal and targets
specific regressions, so read the header comment in the generator before adding
to one.

The exported decks come from an authoring tool, committed as-is. They carry
the full theme/layout/master chain, images, gradients, charts and mixed text
that the minimal fixtures deliberately leave out, so they are what catches
fidelity drift in the parts of the renderer no hand-written fixture reaches.
Hand-written assertions against them would be guesswork, so they are checked
against PowerPoint's own export instead.

The PNGs under `fixtures/powerpoint/` are PowerPoint's own rendering of each
slide, produced by `pnpm oracle:export` (Windows, PowerPoint installed) at the
deck's native slide size. They are what the oracle scores against.

Each slide's scores against those PNGs are recorded per platform in
`specs/oracle-baselines/`, since Linux scores lower for want of the decks' fonts
(~0.015, and 0.06 on the worst slide). Re-record locally with
`pnpm test:oracle-update`, and for Linux with the `Record PowerPoint oracle
baselines` workflow, which uploads them as an artifact to review before
committing.

Three numbers are recorded, because SSIM alone scores a _blank_ region higher
than a _misplaced_ one and so rates some broken renders above correct ones.
`specs/oracle.ts` explains what each covers. `pnpm faults` is how that claim
stays honest: it breaks a rendered slide in known ways (hides a text block,
shrinks one, hides a graphic, shifts everything, recolours a fill) and prints
which of the three notice, so a tolerance can be sized against real damage
instead of against the bug that happened to motivate it. Re-run it when
changing those tolerances; it needs `pnpm harness` running.

## Debugging a rendering bug

Start the harness and open a slide directly:

```bash
pnpm harness
# http://localhost:5100/?file=table-borders.pptx&slide=0&scale=0.86
```

| Param   | Meaning                                                                 |
| ------- | ----------------------------------------------------------------------- |
| `file`  | fixture name, or `decks/<name>.pptx` for a local deck (gitignored)      |
| `slide` | 0-based index                                                           |
| `scale` | display scale, for reproducing anything that only breaks when scaled    |
| `mode`  | `zoom` (what the viewer ships) or `transform`, to compare rasterization |

Then screenshot and inspect it at the pixel level:

```bash
pnpm shoot --file decks/kickflip.pptx --slide 6 --scale 0.86 --select "table td"
pnpm probe out/decks-kickflip.pptx-6.png --row 292 --x 350:365
pnpm probe out/decks-kickflip.pptx-6.png --crop 340,270,40,30 --zoom 9
```

`--select` prints client rects plus the styles that decide where an edge lands
on the device pixel grid. `probe` prints channel values along a row or column,
which is the only way to tell a washed-out hairline (partial coverage spread
over two pixels) from a genuinely wrong colour.

Drop decks that cannot be committed into `decks/`; screenshots land in `out/`.
Both are gitignored.
