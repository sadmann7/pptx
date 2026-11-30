---
"@diceui/pptx-core": patch
---

Decks unzip with the browser's native `DecompressionStream`, so `readPptx` is 3 to 6 times faster. Browsers without it, and archives it doesn't cover such as zip64, still go through JSZip.
