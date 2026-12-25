---
"@diceui/pptx": patch
---

Undo and redo now keep keyboard focus on the slide they show, when a thumbnail or the slide had it. After undoing a slide deletion, focus used to stay on a neighboring thumbnail, so an editor that deletes slides from their thumbnails could delete the wrong slide.
