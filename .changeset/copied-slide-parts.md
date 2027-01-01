---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

A duplicated slide gets its own charts, workbooks, SmartArt, embedded files and comments. It used to share them with the original, so PowerPoint asked to repair the saved file and then showed the copy blank. A chart, SmartArt or embedded file duplicated on a slide gets its own too, so resizing the SmartArt copy no longer resizes the original.
