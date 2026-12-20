---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

A deck on screen keeps its own fonts while another one loads. `loadEmbeddedFonts` takes `autoRegister: false`, which holds the decoded fonts back until the handle's `register()` is called.
