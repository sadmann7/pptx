---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

Deleting a slide removes the links that pointed to it, and undo brings them back. A link to a slide that isn't in the deck does nothing, where it used to open another slide. A row inserted below merged table cells gets valid merge data, and merged cells keep their fill and borders when their first row or column is deleted.
