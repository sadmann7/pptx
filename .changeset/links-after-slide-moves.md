---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

A link to a slide opens the right one after slides move or are deleted, in apps that pass `onNavigate` to the core renderer. It used to open whichever slide had taken the old position until the link's own slide was redrawn.
