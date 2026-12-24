---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

Charts, SmartArt and embedded objects, such as an Excel sheet, can be cut, copied and pasted, on the same slide, on another slide or in another deck. Cutting them used to remove them with nothing to paste. The paste has its own data, so changing or deleting the original leaves it alone. Cut now leaves in place what still can't be copied, such as video and shapes that link to another slide, where it used to delete them. `NodeClipboard` has a new optional `parts` field that holds the data.
