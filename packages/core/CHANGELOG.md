# @diceui/pptx-core

## 0.6.0

### Minor Changes

- 9ad91de: Shapes can be grouped and ungrouped, and a shape inside a group can be selected and edited. Ctrl/Cmd+G groups the selection and Ctrl/Cmd+Shift+G takes a group apart. Clicking a selected group again, or pressing Enter, selects a shape inside it, double-clicking edits its text, and Escape goes back to the group. `useSelection` adds `group`, `ungroup`, `canGroup`, and `canUngroup`.

  The core adds the `groupNodes` and `ungroupNode` operations with `canGroupNodes` and `canUngroupNode`, plus `findSlideNode` and `getGroupChildren` for reaching shapes inside groups. Every shape edit takes a grouped shape's id, with positions in slide pixels. Grouped shapes render with `data-pptx-child-id`.

  Shapes turned inside a group that is flipped on one axis now turn the right way.

  Grouping animated shapes or taking an animated group apart removes their animations, as in PowerPoint, and so does deleting an animated shape. They used to stay behind for shapes that were gone, which PowerPoint offers to repair. Slides that use one shape id twice get unique ids as they load.

- 04c14e3: Text can be linked and highlighted. `setTextStyle` takes `link` (an `https:`, `http:` or `mailto:` address) and `highlight` (a hex color), with `null` removing them, and `textStyle` reports them. A link that gets a new address loses its old tooltip, and an address its text no longer links to is left out of the saved file when nothing else on the slide uses it.

  A new `setTextBoxStyle` operation sets a shape's `verticalAlign` (`"top"`, `"middle"`, or `"bottom"`) and `autofit` (`"none"`, `"shrink"`, or `"resize"`). `useSelection` adds `textBoxStyle` and `setTextBoxStyle`, and the core adds `getTextBoxStyle`. Shapes set to shrink or resize are now fitted again when an edit changes how much room their text takes, as in PowerPoint, so a text box grows with its text instead of squeezing it.

  Text now takes its vertical alignment, insets and autofit from the master where the layout leaves them out.

  Editing text whose line spacing is an exact height keeps its line breaks.

- b831f20: Lists, indent levels, and paragraph spacing can be edited. `setParagraphStyle` takes `list` (`"bullet"`, `"number"`, or `"none"`), `level`, `lineSpacing`, `spaceBefore`, and `spaceAfter`, with `null` going back to what the layout sets, and `textStyle` reports them. `useSelection` adds `changeIndent`, and the core adds `getParagraphStyles`.

  While editing text, Tab and Shift+Tab change the indent level (they still move between table cells), Ctrl/Cmd+Shift+8 and 7 toggle bullets and numbers, Enter in an empty item leaves the list, and Backspace at the start of an item removes its marker. Enter now starts a new paragraph, where it used to add a line break. Shift+Enter adds the line break.

  Nested numbers restart under each parent, right-to-left lists keep their markers on the right, and titles show bullets set on their own paragraphs.

  Text with no alignment of its own no longer takes the page's, so thumbnails inside a button stop centering it.

  Line spacing set as a percentage now builds on each font's own line height, as in PowerPoint. Lines used to sit too close together, so text in decks that set it takes more room, and text that runs past an autofit box shows instead of being cut off. Lines follow a font that loads after the slide does, and a line that mixes fonts is as tall as its tallest one.

  Wrapped text in a box that resizes to fit, with no spacing of its own, also uses the font's own line height. It used a fixed 1.1 times the font size, so its lines sit further apart with most fonts.

  A line break typed inside a paragraph is saved as `a:br`, where it used to collapse into a space.

### Patch Changes

- 01173b5: `renderSlide` measures every autofit text box on a slide in one layout pass instead of one per box.
- 755f102: Charts draw closer to PowerPoint. Numbers keep the zeros, currency symbols and other text their format asks for, so `0.00` shows `2.50` and `"$"#,##0` shows `$1,234`, and a comma after the digits scales by a thousand. Labels in horizontal bar charts sit at the end of the bar instead of above it. Series lines draw at their full width, where they were 25% too thin.
- 6f2264a: A duplicated slide gets its own charts, workbooks, SmartArt, embedded files and comments. It used to share them with the original, so PowerPoint asked to repair the saved file and then showed the copy blank. A chart, SmartArt or embedded file duplicated on its own slide gets its own data too.
- 4d9dd83: Deleting a slide also removes it from sections, custom shows, layout, master and notes links and the outline view. Its notes, comments, charts and media leave the saved file unless another slide uses them, and undo brings everything back.
- df1c1a3: A duplicated slide gets its own speaker notes. It used to share them with the original, so the saved file had two slides pointing at one set of notes.
- 7f8ce90: A deck on screen keeps its own fonts while another one loads. `loadEmbeddedFonts` takes `autoRegister: false`, which holds the decoded fonts back until the handle's `register()` is called.
- 91b2fb3: Two different HSL or scRGB colors on one slide each draw as their own color, where both used to draw as the first one. Short preset color names such as `dkBlue`, `ltGray` and `medBlue` draw as their color instead of black.
- a635bdd: Editing text in a shape whose picture fill hasn't loaded yet no longer leaks the picture.
- 1723337: ECharts loads in the background once a deck with charts renders, so decks without charts no longer download it.
- b7fef94: Lettered lists continue past the 26th item as `aa.`, `bb.`, `cc.`, where they used to start again at `a.`.
- 84a9f55: Deleting a slide removes the links that pointed to it, and undo brings them back. A link to a slide that isn't in the deck does nothing, where it used to open another slide. A row inserted below merged table cells gets valid merge data, and merged cells keep their fill and borders when their first row or column is deleted.
- 300f35f: SmartArt can be moved, resized and duplicated, where every one of these used to throw, and a failed duplicate left a copy that couldn't be undone. A moved or resized embedded object, such as an Excel sheet, stays where it was put after saving.
- cba2f9a: A moved slide joins the section it lands in. It used to stay listed in its old section, so PowerPoint could show it somewhere else. Between two sections it stays in its own if that's one of them, and otherwise joins the one above.
- 3bb2bd2: Decks unzip with the browser's native `DecompressionStream`, so `readPptx` is 3 to 6 times faster. Browsers without it, and archives it doesn't cover such as zip64, still go through JSZip.
- 7c74b22: An added or duplicated slide joins the section of the slide it follows. It used to be left out of every section.
- d4a451c: Charts, SmartArt and embedded objects, such as an Excel sheet, can be cut, copied and pasted, on the same slide, on another slide or in another deck. Cutting them used to remove them with nothing to paste. The paste has its own data, so changing or deleting the original leaves it alone. Cut now leaves in place what still can't be copied, such as video and shapes that link to another slide, where it used to delete them. `NodeClipboard` has a new optional `parts` field that holds the data.
- 9b960b8: Pictures cropped to a shape keep their grayscale, duotone, brightness and black-and-white effects, and crop to every preset shape with its adjusted corners and its lighter and darker faces, such as the top of a can. Picture fills in shapes honor their crop, transparency and tiling.
- 9b90a72: Pasting an object more than once on another slide shifts each copy, `useSelection().textStyle` is `null` for SmartArt and groups, a zoomed slide scrolls and zooms with the pointer over a shape, and a picture that finishes loading after its slide is disposed is freed.
- 18035b2: Deleting the first row or column of merged table cells keeps the rest of them merged. The width or height of the merge used to be lost, which left a cell hidden.
- c690c86: Images, links and slides added to a deck with long relationship ids each get their own id. Two images added to such a slide used to share one, so the first showed the second's picture and PowerPoint could refuse the saved file.

## 0.5.0

### Minor Changes

- ed5b39d: Switch a slide to another layout with the `setSlideLayout` edit, list a deck's layouts with `getLayouts` and `getLayoutGroups`, and preview them with `renderLayout` and `Presentation.LayoutPreview`.

### Patch Changes

- 2fa5348: Render a placeholder with its layout's fill, outline, and shape when it has none of its own, and show the prompt of the layout placeholder it shares an index with.
- 2e5d162: Undoing an edit puts its parts back to how they were, so a deck undone to its original state saves those parts byte-for-byte instead of re-serializing them.

## 0.4.1

### Patch Changes

- 4460e3b: Rename the attributes the React primitives write to `data-presentation-*`, matching the `--presentation-*` CSS variables. Toolbars and their popovers now mark themselves with `data-presentation-controls` (`CONTROLS_ATTRIBUTE`, formerly `KEEP_SELECTION_ATTRIBUTE`), and parts carry `data-presentation-selection-box`, `data-presentation-resize-handle`, `data-presentation-rotate-handle`, `data-presentation-snap-guide`, and `data-presentation-marquee`. The viewer's slide wrappers carry `data-pptx-slide-index` instead of `data-slide-index`.

## 0.4.0

### Minor Changes

- 2a84577: Add table editing: `addTable` inserts a table, the text operations take a `cell` to edit one table cell, `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` change its rows and columns, `setTableGrid` sizes them, `mergeTableCells` and `splitTableCell` merge and split cells, `setTableCellStyle` sets cell fill, borders, and vertical alignment, and `setTableOptions` toggles the header row, banded rows, and other table style parts. In the editor, click into a cell to edit it, Tab and Shift+Tab move between cells and select their text, arrow keys at the edge of a cell's text move to the next one, Tab on the last cell adds a row, dragging any of its borders resizes a row or column, and dragging across cells or Shift+clicking selects a range to format, merge, clear, or copy. Pasting tab-separated text fills cells. `useSelection` adds `insertTable`, `cell`, `cellRange`, `changeTable`, and `setTableCellStyle`, and `editText` takes a cell.

  Undo and redo shortcuts also work while editing text in apps without `Presentation.Root`.

## 0.3.0

### Minor Changes

- 043a412: Add edit operations for building a slide editor.

  - `setTextStyle`, `setParagraphStyle`, `setOutline`, `addSlide`, `setSlideBackground`, `addTextBox`, `addShape`, `addImage`, `duplicateNode`, `reorderNode`, and `pasteNodes` with `copyNodes()`. Edits that create nodes report them in `EditResult.createdNodeIds`.
  - `getPresentationFonts()` and `getPresetShapePath()` for font and shape pickers. Layouts now carry their `name`.
  - `setTextStyle` rejects font sizes outside the 1–4000pt OOXML allows.
  - Fix themes nested in another folder (such as `ppt/slideMasters/theme/`) not loading, which rendered theme colors and new slides' backgrounds black.

## 0.2.1

### Patch Changes

- 9de30ee: Load embedded fonts whatever extension their part uses. Only `ppt/fonts/*.fntdata` parts were read, which is what PowerPoint writes, so decks from producers that pick another extension (Walnut Exporter writes `.dat`) had every embedded font reported missing and rendered with a fallback typeface. Any part under `ppt/fonts/` is now read.

## 0.2.0

### Minor Changes

- f07e526: Add an `onError` option to `loadEmbeddedFonts` so an embedded font that cannot be used is reported instead of silently falling back. Each report names the part, the typefaces left without it, whether it went missing, failed to decode, or was rejected by the `FontFace` API, and the decoder's message.

## 0.1.4

### Patch Changes

- 86adcc8: Support embedded fonts with CFF outlines, and only use the font worker when a part actually needs MTX decompression. The MTX decoder previously required the TrueType `glyf` and `loca` tables, so decks carrying an OpenType/CFF font (`OTTO` sfnt version) failed to decode and fell back to a substitute font; such fonts now pass the `CFF ` table through and skip TrueType glyph reconstruction. Uncompressed EOT parts, which most non-PowerPoint producers emit, are cheap enough to unwrap inline and now avoid the worker and its lazily loaded chunk entirely. When no worker is available, the main-thread fallback yields on a 5ms time budget instead of once per font part, which cuts decode time substantially for decks with many embedded fonts while keeping frames responsive.

## 0.1.3

### Patch Changes

- f82d8ae: Fix a build failure in consuming apps (`Module not found: Can't resolve './worker.ts'`) when importing the package from npm. The embedded-font worker was spawned from a relative source path that only resolved inside the repo, so the published build pointed at a file it never shipped. The worker is now bundled into the build and spawned from a blob URL, the same way the PDF renderer already worked.

## 0.1.2

### Patch Changes

- 1a2c368: Fix text disappearing from a slide's rendered DOM when a deferred autofit measurement pass ran while the slide was detached (e.g. a thumbnail scrolled out of view). The pass now waits for the slide to reattach instead of relocating it to measure, which could delete the shape.

## 0.1.1

### Patch Changes

- 1f6d781: Link the documentation site from the package README and update the package description.

## 0.1.0

### Minor Changes

- Initial release. PPTX engine for parsing, rendering, editing, and saving PowerPoint presentations in the browser.
