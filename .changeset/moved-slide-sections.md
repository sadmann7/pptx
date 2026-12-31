---
"@diceui/pptx-core": patch
"@diceui/pptx": patch
---

A moved slide joins the section it lands in. It used to stay listed in its old section, so PowerPoint could show it somewhere else. Between two sections it stays in its own if that's one of them, and otherwise joins the one above.
