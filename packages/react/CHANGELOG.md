# @diceui/pptx

## 0.6.1

### Patch Changes

- Updated dependencies [01173b5]
- Updated dependencies [1723337]
- Updated dependencies [3bb2bd2]
  - @diceui/pptx-core@0.5.1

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
