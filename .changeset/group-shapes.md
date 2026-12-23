---
"@diceui/pptx-core": minor
"@diceui/pptx": minor
---

Shapes can be grouped and ungrouped, and a shape inside a group can be selected and edited. Ctrl/Cmd+G groups the selection and Ctrl/Cmd+Shift+G takes a group apart. Clicking a selected group again, or pressing Enter, selects a shape inside it, double-clicking edits its text, and Escape goes back to the group. `useSelection` adds `group`, `ungroup`, `canGroup`, and `canUngroup`.

The core adds the `groupNodes` and `ungroupNode` operations with `canGroupNodes` and `canUngroupNode`, plus `findSlideNode` and `getGroupChildren` for reaching shapes inside groups. Every shape edit takes a grouped shape's id, with positions in slide pixels. Grouped shapes render with `data-pptx-child-id`.

Shapes turned inside a group that is flipped on one axis now turn the right way.

Grouping animated shapes or taking an animated group apart removes their animations, as in PowerPoint, and so does deleting an animated shape. They used to stay behind for shapes that were gone, which PowerPoint offers to repair. Slides that use one shape id twice get unique ids as they load.
