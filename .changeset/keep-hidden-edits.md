---
"@diceui/pptx": patch
---

Hiding an editor with React's `<Activity mode="hidden">` keeps its deck, edits, undo history, current slide and zoom, and showing it again no longer reloads the same `file`. Text being typed is saved to the deck when the editor hides, and a drag in progress is dropped. Unmounting still frees everything, including from a hidden tree.
