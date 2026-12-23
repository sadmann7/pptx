---
"@diceui/pptx-core": minor
"@diceui/pptx": minor
---

Text can be linked and highlighted. `setTextStyle` takes `link` (an `https:`, `http:` or `mailto:` address) and `highlight` (a hex color), with `null` removing them, and `textStyle` reports them. A link that gets a new address loses its old tooltip, and an address its text no longer links to is left out of the saved file when nothing else on the slide uses it.

A new `setTextBoxStyle` operation sets a shape's `verticalAlign` (`"top"`, `"middle"`, or `"bottom"`) and `autofit` (`"none"`, `"shrink"`, or `"resize"`). `useSelection` adds `textBoxStyle` and `setTextBoxStyle`, and the core adds `getTextBoxStyle`. Shapes set to shrink or resize are now fitted again when an edit changes how much room their text takes, as in PowerPoint, so a text box grows with its text instead of squeezing it.

Text now takes its vertical alignment, insets and autofit from the master where the layout leaves them out.

Editing text whose line spacing is an exact height keeps its line breaks.
