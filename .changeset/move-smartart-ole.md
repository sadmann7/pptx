---
"@diceui/pptx-core": patch
---

SmartArt can be moved, resized and duplicated, where every one of these used to throw, and a failed duplicate left a copy that couldn't be undone. A moved or resized embedded object, such as an Excel sheet, stays where it was put after saving. `copyNodes` lists both in `omittedNodeIds` instead of throwing, so the rest of the selection still copies.
