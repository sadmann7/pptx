---
"@diceui/pptx": patch
---

Copy, cut and paste act on the selected shape in Firefox after Escape ends text editing, with the slide or a toolbar button focused. Without `Presentation.Root` around the slide, they did nothing. The same goes for Chrome when Escape left the shape's text highlighted.
