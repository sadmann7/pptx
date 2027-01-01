# @diceui/pptx

## 0.7.0

### Minor Changes

- 9ad91de: Shapes can be grouped and ungrouped, and a shape inside a group can be selected and edited. Ctrl/Cmd+G groups the selection and Ctrl/Cmd+Shift+G takes a group apart. Clicking a selected group again, or pressing Enter, selects a shape inside it, double-clicking edits its text, and Escape goes back to the group. `useSelection` adds `group`, `ungroup`, `canGroup`, and `canUngroup`.

  The core adds the `groupNodes` and `ungroupNode` operations with `canGroupNodes` and `canUngroupNode`, plus `findSlideNode` and `getGroupChildren` for reaching shapes inside groups. Every shape edit takes a grouped shape's id, with positions in slide pixels. Grouped shapes render with `data-pptx-child-id`.

  Shapes turned inside a group that is flipped on one axis now turn the right way.

  Grouping animated shapes or taking an animated group apart removes their animations, as in PowerPoint, and so does deleting an animated shape. They used to stay behind for shapes that were gone, which PowerPoint offers to repair. Slides that use one shape id twice get unique ids as they load.

- 04c14e3: Text can be linked and highlighted. `setTextStyle` takes `link` (an `https:`, `http:` or `mailto:` address) and `highlight` (a hex color), with `null` removing them, and `textStyle` reports them. A link that gets a new address loses its old tooltip, and an address its text no longer links to is left out of the saved file when nothing else on the slide uses it.

  A new `setTextBoxStyle` operation sets a shape's `verticalAlign` (`"top"`, `"middle"`, or `"bottom"`) and `autofit` (`"none"`, `"shrink"`, or `"resize"`). `useSelection` adds `textBoxStyle` and `setTextBoxStyle`, and the core adds `getTextBoxStyle`. Shapes set to shrink or resize are now fitted again when an edit changes how much room their text takes, as in PowerPoint, so a text box grows with its text instead of squeezing it.

  Text now takes its vertical alignment, insets and autofit from the master where the layout leaves them out.

  Editing text whose line spacing is an exact height keeps its line breaks.

- d9494db: `useSelection` adds `isMultiSelect` and `setMultiSelect`, so people can select several shapes by touch or pen. While it's on, a tap adds or removes a shape, dragging a selected shape moves them all, a drag from anywhere else draws a selection box, and two fingers scroll the slide. Escape, a slide change, or `setMultiSelect(false)` ends it and clears the selection.

  Opening another deck now clears the selection, where shapes with the same ids used to stay selected in the new deck.

- b831f20: Lists, indent levels, and paragraph spacing can be edited. `setParagraphStyle` takes `list` (`"bullet"`, `"number"`, or `"none"`), `level`, `lineSpacing`, `spaceBefore`, and `spaceAfter`, with `null` going back to what the layout sets, and `textStyle` reports them. `useSelection` adds `changeIndent`, and the core adds `getParagraphStyles`.

  While editing text, Tab and Shift+Tab change the indent level (they still move between table cells), Ctrl/Cmd+Shift+8 and 7 toggle bullets and numbers, Enter in an empty item leaves the list, and Backspace at the start of an item removes its marker. Enter now starts a new paragraph, where it used to add a line break. Shift+Enter adds the line break.

  Nested numbers restart under each parent, right-to-left lists keep their markers on the right, and titles show bullets set on their own paragraphs.

  Text with no alignment of its own no longer takes the page's, so thumbnails inside a button stop centering it.

  Line spacing set as a percentage now builds on each font's own line height, as in PowerPoint. Lines used to sit too close together, so text in decks that set it takes more room, and text that runs past an autofit box shows instead of being cut off. Lines follow a font that loads after the slide does, and a line that mixes fonts is as tall as its tallest one.

  Wrapped text in a box that resizes to fit, with no spacing of its own, also uses the font's own line height. It used a fixed 1.1 times the font size, so its lines sit further apart with most fonts.

  A line break typed inside a paragraph is saved as `a:br`, where it used to collapse into a space.

### Patch Changes

- 69391ec: Typing on a slide does less work per keystroke. It no longer measures the page for debug logging that was always off.
- 6f2264a: A duplicated slide gets its own charts, workbooks, SmartArt, embedded files and comments. It used to share them with the original, so PowerPoint asked to repair the saved file and then showed the copy blank. A chart, SmartArt or embedded file duplicated on its own slide gets its own data too.
- 5b8995e: A shape that is cut and pasted on the same slide goes back where it was. It used to land 10px down and to the right.
- 4d9dd83: Deleting a slide also removes it from sections, custom shows, layout, master and notes links and the outline view. Its notes, comments, charts and media leave the saved file unless another slide uses them, and undo brings everything back.
- df1c1a3: A duplicated slide gets its own speaker notes. It used to share them with the original, so the saved file had two slides pointing at one set of notes.
- 3d9de48: An undo or redo that fails stays in the history, so it can be tried again. It used to be dropped, and the next undo then reverted an older edit instead.
- 18de4e5: Copy, cut and paste act on the selected shape in Firefox after Escape ends text editing, with the slide or a toolbar button focused. Without `Presentation.Root` around the slide, they did nothing. The same goes for Chrome when Escape left the shape's text highlighted.
- 7f8ce90: A deck on screen keeps its own fonts while another one loads. `loadEmbeddedFonts` takes `autoRegister: false`, which holds the decoded fonts back until the handle's `register()` is called.
- 84a9f55: Deleting a slide removes the links that pointed to it, and undo brings them back. A link to a slide that isn't in the deck does nothing, where it used to open another slide. A row inserted below merged table cells gets valid merge data, and merged cells keep their fill and borders when their first row or column is deleted.
- cba2f9a: A moved slide joins the section it lands in. It used to stay listed in its old section, so PowerPoint could show it somewhere else. Between two sections it stays in its own if that's one of them, and otherwise joins the one above.
- 7c74b22: An added or duplicated slide joins the section of the slide it follows. It used to be left out of every section.
- d4a451c: Charts, SmartArt and embedded objects, such as an Excel sheet, can be cut, copied and pasted, on the same slide, on another slide or in another deck. Cutting them used to remove them with nothing to paste. The paste has its own data, so changing or deleting the original leaves it alone. Cut now leaves in place what still can't be copied, such as video and shapes that link to another slide, where it used to delete them. `NodeClipboard` has a new optional `parts` field that holds the data.
- 7c951b3: Pasting now moves focus to the slide, so Delete, the arrow keys and other shortcuts act on what was pasted. After pasting with a thumbnail focused, an editor that deletes slides from their thumbnails used to delete the whole slide.
- a635bdd: A callback ref that returns a cleanup function now has it called when the element goes away.
- 9b90a72: Pasting an object more than once on another slide shifts each copy, `useSelection().textStyle` is `null` for SmartArt and groups, a zoomed slide scrolls and zooms with the pointer over a shape, and a picture that finishes loading after its slide is disposed is freed.
- c50ad84: `Presentation.Slide` shows the new deck when one loads over another with the same shape ids and sizes, such as a revised copy. It used to keep the first deck's slide on screen, and its pictures wherever the file names matched.
- 228e67b: `load()` keeps the current deck, its edit history and `isDirty()` until the new file has parsed, and a failed load leaves them as they were with `status` back at `"ready"` and the failure in `error`. `save()` waits for queued edits and marks as saved only the history it wrote, so an edit or undo that lands during an export stays unsaved. An edit or redo still running when another deck opens, or when the store resets, rejects with an `"AbortError"` instead of landing in the new deck's history.
- bb3e0e4: A swipe across an editable slide scrolls it instead of moving the shape under the finger. Tap a shape to select it, then drag it to move it. Mouse and pen work as before.
- d2809f7: Undo and redo now keep keyboard focus on the slide they show, when a thumbnail or the slide had it. After undoing a slide deletion, focus used to stay on a neighboring thumbnail, so an editor that deletes slides from their thumbnails could delete the wrong slide.
- 46ad01a: `useSlide()` updates when the active slide moves or the slide count changes, thumbnails keep resizing in Strict Mode, and a ref on an element passed to `render` is kept in React 18.
- Updated dependencies [01173b5]
- Updated dependencies [755f102]
- Updated dependencies [6f2264a]
- Updated dependencies [4d9dd83]
- Updated dependencies [df1c1a3]
- Updated dependencies [7f8ce90]
- Updated dependencies [9ad91de]
- Updated dependencies [91b2fb3]
- Updated dependencies [a635bdd]
- Updated dependencies [1723337]
- Updated dependencies [b7fef94]
- Updated dependencies [04c14e3]
- Updated dependencies [84a9f55]
- Updated dependencies [300f35f]
- Updated dependencies [cba2f9a]
- Updated dependencies [3bb2bd2]
- Updated dependencies [7c74b22]
- Updated dependencies [b831f20]
- Updated dependencies [d4a451c]
- Updated dependencies [9b960b8]
- Updated dependencies [9b90a72]
- Updated dependencies [18035b2]
- Updated dependencies [c690c86]
  - @diceui/pptx-core@0.6.0

## 0.6.0

### Minor Changes

- 79e83f7: Dragging a shape with Ctrl held, or Option on macOS, drops a copy and leaves the original in place, as in PowerPoint. On macOS, Cmd now places a shape freely instead of Option.
- ed5b39d: Switch a slide to another layout with the `setSlideLayout` edit, list a deck's layouts with `getLayouts` and `getLayoutGroups`, and preview them with `renderLayout` and `Presentation.LayoutPreview`.

### Patch Changes

- 337de6e: Navigating or editing a long deck re-renders only the thumbnail previews it changes, and parts keep their refs attached across renders.
- 9fc62b0: A paste, Delete, Ctrl/Cmd+A, or Escape pressed the moment text editing starts, such as right after inserting a table, is no longer dropped.
- Updated dependencies [2fa5348]
- Updated dependencies [ed5b39d]
- Updated dependencies [2e5d162]
  - @diceui/pptx-core@0.5.0

## 0.5.0

### Minor Changes

- 4460e3b: Rename the attributes the React primitives write to `data-presentation-*`, matching the `--presentation-*` CSS variables. Toolbars and their popovers now mark themselves with `data-presentation-controls` (`CONTROLS_ATTRIBUTE`, formerly `KEEP_SELECTION_ATTRIBUTE`), and parts carry `data-presentation-selection-box`, `data-presentation-resize-handle`, `data-presentation-rotate-handle`, `data-presentation-snap-guide`, and `data-presentation-marquee`. The viewer's slide wrappers carry `data-pptx-slide-index` instead of `data-slide-index`.
- 39ab536: Add `Presentation.Controls` for editor UI outside the slide. Pressing it keeps the selection and text editing, and so does pressing the popovers and menus it renders, without marking each one with `data-presentation-controls`.

### Patch Changes

- c16ca47: A move, resize, rotate, draw, or marquee drag now ends where the pointer is released, even when it's released before the last moves render. A cell range dragged while the table re-renders is kept, and Delete pressed on the selected cells right after a re-render clears them.
- b1fabfd: Pressing a shape or starting a drawing no longer scrolls the page when the editor is partly off screen.
- 3bcc36f: Keys typed over selected table cells while the table re-renders are no longer lost, and Ctrl/Cmd+A and Backspace pressed then act on the selected cells.
- 46bfa12: Unmounting a viewer now frees the active slide's picture URLs and removes the deck's embedded fonts from `document.fonts`, including when it unmounts mid-load. `Presentation.Root` resets the store it creates, and `useCreatePresentationStore` resets its store when the calling component unmounts.
- Updated dependencies [4460e3b]
  - @diceui/pptx-core@0.4.1

## 0.4.0

### Minor Changes

- 2a84577: Add table editing: `addTable` inserts a table, the text operations take a `cell` to edit one table cell, `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` change its rows and columns, `setTableGrid` sizes them, `mergeTableCells` and `splitTableCell` merge and split cells, `setTableCellStyle` sets cell fill, borders, and vertical alignment, and `setTableOptions` toggles the header row, banded rows, and other table style parts. In the editor, click into a cell to edit it, Tab and Shift+Tab move between cells and select their text, arrow keys at the edge of a cell's text move to the next one, Tab on the last cell adds a row, dragging any of its borders resizes a row or column, and dragging across cells or Shift+clicking selects a range to format, merge, clear, or copy. Pasting tab-separated text fills cells. `useSelection` adds `insertTable`, `cell`, `cellRange`, `changeTable`, and `setTableCellStyle`, and `editText` takes a cell.

  Undo and redo shortcuts also work while editing text in apps without `Presentation.Root`.

### Patch Changes

- Updated dependencies [2a84577]
  - @diceui/pptx-core@0.4.0

## 0.3.0

### Minor Changes

- 043a412: Add editing toolbar support and more PowerPoint-style editing to `Presentation.Selection`.

  - `useSelection` reads the selection and its text formatting, formats text and paragraphs, and selects, duplicates, deletes, reorders, and inserts text boxes and shapes, including draw tools (`startDrawing`) that place them where the slide is clicked or dragged. Pressing UI marked `data-pptx-keep-selection` keeps the selection. `anchor` positions a floating toolbar over the selection, and `mode` only turns to `"move"` once a press drags.
  - Snapping with guides (`snapping`, `snapThreshold`, Alt to place freely), rotation, resizing rotated shapes, copy and paste, arrange and duplicate shortcuts, and Tab between shapes with screen reader announcements.
  - The overlay is composable from `SelectionBox`, `ResizeHandle`, `RotateHandle`, `SnapGuide`, and `Marquee` parts, styled with `className`, `style`, and CSS variables.
  - A click now selects a text box or placeholder; click again, double-click, or type to edit. An empty text box is removed when editing moves elsewhere, and the default selection color is `#1a73e8`.
  - Resize handles sit outside shapes too small to grab between them, and a flat line shows only its two ends.
  - The thumbnail list keeps at most 50 rendered miniatures, so memory stays flat on long decks.
  - Re-exports `copyNodes`, `getPresentationFonts`, and `getPresetShapePath` with the new operation types.
  - Undoing an added or duplicated slide returns to the slide that was active before it.
  - Arrow keys in the thumbnail list follow page order after a slide is added or moved.
  - Edits, undo, and redo run one at a time; `undo()` now returns a promise, like `redo()`. Line breaks survive text editing, and Ctrl/Cmd+Z in a text box undoes formatting applied to it.

### Patch Changes

- Updated dependencies [043a412]
  - @diceui/pptx-core@0.3.0

## 0.2.2

### Patch Changes

- 5dee95f: Stop reading and writing refs during render, for React Compiler compatibility.

## 0.2.1

### Patch Changes

- Updated dependencies [9de30ee]
  - @diceui/pptx-core@0.2.1

## 0.2.0

### Minor Changes

- 3f8ac02: Add `initialFocus` to `ThumbnailList`. Loading a deck on mount no longer captures the first tab stop.

## 0.1.5

### Patch Changes

- Updated dependencies [f07e526]
  - @diceui/pptx-core@0.2.0

## 0.1.4

### Patch Changes

- Updated dependencies [86adcc8]
  - @diceui/pptx-core@0.1.4

## 0.1.3

### Patch Changes

- Updated dependencies [f82d8ae]
  - @diceui/pptx-core@0.1.3

## 0.1.2

### Patch Changes

- Updated dependencies [1a2c368]
  - @diceui/pptx-core@0.1.2

## 0.1.1

### Patch Changes

- 1f6d781: Link the documentation site from the package README and update the package description.
- Updated dependencies [1f6d781]
  - @diceui/pptx-core@0.1.1

## 0.1.0

### Minor Changes

- Initial release. Composable primitives for viewing and editing PowerPoint presentations in the browser.
