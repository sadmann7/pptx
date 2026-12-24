---
"@diceui/pptx-core": patch
---

Images, links and slides added to a deck with long relationship ids each get their own id. Two images added to such a slide used to share one, so the first showed the second's picture and PowerPoint could refuse the saved file.
