---
"@diceui/pptx": patch
---

`load()` keeps the current deck, its edit history and `isDirty()` until the new file has parsed, and a failed load leaves them as they were with `status` back at `"ready"` and the failure in `error`. `save()` waits for queued edits and marks as saved only the history it wrote, so an edit or undo that lands during an export stays unsaved. An edit or redo still running when another deck opens, or when the store resets, rejects with an `"AbortError"` instead of landing in the new deck's history.
