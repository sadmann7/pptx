---
"@diceui/pptx": minor
---

`useSelection` adds `isMultiSelect` and `setMultiSelect`, so people can select several shapes by touch or pen. While it's on, a tap adds or removes a shape, dragging a selected shape moves them all, a drag from anywhere else draws a selection box, and two fingers scroll the slide. Escape, a slide change, or `setMultiSelect(false)` ends it and clears the selection.

Opening another deck now clears the selection, where shapes with the same ids used to stay selected in the new deck.
