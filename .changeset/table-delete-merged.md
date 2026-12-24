---
"@diceui/pptx-core": patch
---

Deleting the first row or column of merged table cells keeps the rest of them merged. The width or height of the merge used to be lost, which left a cell hidden.
