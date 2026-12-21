---
"@diceui/pptx-core": minor
"@diceui/pptx": minor
---

Lists, indent levels, and paragraph spacing can be edited. `setParagraphStyle` takes `list` (`"bullet"`, `"number"`, or `"none"`), `level`, `lineSpacing`, `spaceBefore`, and `spaceAfter`, with `null` going back to what the layout sets, and `textStyle` reports them. `useSelection` adds `changeIndent`, and the core adds `getParagraphStyles`.

While editing text, Tab and Shift+Tab change the indent level (they still move between table cells), Ctrl/Cmd+Shift+8 and 7 toggle bullets and numbers, Enter in an empty item leaves the list, and Backspace at the start of an item removes its marker. Enter now starts a new paragraph, where it used to add a line break. Shift+Enter adds the line break.

Nested numbers restart under each parent, right-to-left lists keep their markers on the right, and titles show bullets set on their own paragraphs.

Text with no alignment of its own no longer takes the page's, so thumbnails inside a button stop centering it.

Line spacing set as a percentage now matches PowerPoint, where single spacing is about 1.2 times the font size. Lines used to sit too close together, so text in decks that set it takes more room. A line break typed inside a paragraph is saved as `a:br`, where it used to collapse into a space.
