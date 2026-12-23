/**
 * Data attributes the slide renderer writes, for mapping rendered shapes, paragraphs, and
 * runs back to the model. Renaming one breaks anything that selects against rendered output.
 */
export const PPTX_ATTRS = {
  /** Shape/node wrapper element; the value is the node id. */
  nodeId: "data-pptx-node-id",
  /** Wrapper element of a shape inside a group; the value is the shape's node id. */
  childId: "data-pptx-child-id",
  /** Paragraph div inside a text body; the value is the source paragraph index. */
  paragraph: "data-pptx-p",
  /** Styled run span inside a paragraph; the value is the source run index. */
  run: "data-pptx-r",
  /** Bullet marker span inside a paragraph, excluded from text read-back; the value is its character. */
  bullet: "data-pptx-bullet",
  /** Numbered marker's OOXML scheme, such as "arabicPeriod". */
  autoNumber: "data-pptx-auto-number",
  /** First number of a numbered list that sets one. */
  startAt: "data-pptx-start-at",
  /** Paragraph's indent level, from 1; absent at the top level. */
  level: "data-pptx-level",
  /** Placeholder prompt overlay ("Click to add text"). */
  placeholderPrompt: "data-pptx-placeholder-prompt",
  /** Wrapper of an empty placeholder shape. */
  placeholderEmpty: "data-pptx-placeholder-empty",
  /** Text container shrunk by `normAutofit`; the value is the font scale (0–1). */
  fontScale: "data-pptx-font-scale",
  /** Table cell; the value is "row,column". */
  cell: "data-pptx-cell",
  /** Line break that only holds an empty paragraph open, not a line break in the text. */
  emptyLine: "data-pptx-empty-line",
} as const;

/**
 * `element.dataset` keys corresponding to {@link PPTX_ATTRS} (camelCase per
 * the HTML dataset API), for reads like `element.dataset[PPTX_DATASET.run]`.
 */
export const PPTX_DATASET = {
  nodeId: "pptxNodeId",
  paragraph: "pptxP",
  run: "pptxR",
  bullet: "pptxBullet",
  autoNumber: "pptxAutoNumber",
  startAt: "pptxStartAt",
  level: "pptxLevel",
  fontScale: "pptxFontScale",
  cell: "pptxCell",
  emptyLine: "pptxEmptyLine",
} as const;
