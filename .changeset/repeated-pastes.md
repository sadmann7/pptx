---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

Pasting an object more than once on another slide shifts each copy, `useSelection().textStyle` is `null` for SmartArt and groups, a zoomed slide scrolls and zooms with the pointer over a shape, and a picture that finishes loading after its slide is disposed is freed.
