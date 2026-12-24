export { applySlideScale, PptxViewer } from "./viewer";
export type {
  FitMode,
  ListRenderOptions,
  PptxSource,
  PptxViewerEventMap,
  PptxViewerOptions,
  SearchHighlightHandle,
  SearchHighlightOptions,
  ThumbnailRenderOptions,
} from "./viewer";

export {
  applyEdit,
  canGroupNodes,
  canUngroupNode,
  copyNodes,
  getParagraphStyles,
  getTextBoxStyle,
  getTableCellOrigin,
  getTableCellRange,
} from "./edit/operation";
export type {
  AddImageOperation,
  AddShapeOperation,
  AddTextBoxOperation,
  AddSlideOperation,
  AddTableOperation,
  DeleteTableColumnOperation,
  DeleteTableRowOperation,
  InsertTableColumnOperation,
  InsertTableRowOperation,
  MergeTableCellsOperation,
  SplitTableCellOperation,
  SetTableCellStyleOperation,
  SetTableOptionsOperation,
  TableCellStyle,
  TableCellVerticalAlign,
  TableOptions,
  TableCellRange,
  BatchOperation,
  ClipboardPart,
  ClipboardRelationship,
  DeleteNodeOperation,
  DeleteSlideOperation,
  DuplicateNodeOperation,
  DuplicateSlideOperation,
  EditOperation,
  EditResult,
  GroupNodesOperation,
  MoveSlideOperation,
  NodeClipboard,
  NodeOrder,
  PasteNodesOperation,
  ReorderNodeOperation,
  SetNodeTransformOperation,
  SetOutlineOperation,
  SetParagraphStyleOperation,
  SetSlideBackgroundOperation,
  SetSlideLayoutOperation,
  SetSolidFillOperation,
  SetTableGridOperation,
  SetTextBodyOperation,
  SetTextBodyParagraph,
  SetTextBodyRun,
  SetTextRunOperation,
  SetTextBoxStyleOperation,
  SetTextStyleOperation,
  TableCellAddress,
  TextPosition,
  TextRange,
  TextStyle,
  UngroupNodeOperation,
} from "./edit/operation";
export { MAX_PARAGRAPH_LEVEL } from "./edit/paragraph-style";
export type {
  ParagraphAlign,
  ParagraphList,
  ParagraphStyle,
  ResolvedParagraphStyle,
} from "./edit/paragraph-style";
export type {
  ResolvedTextBoxStyle,
  TextAutofit,
  TextBoxStyle,
  TextVerticalAlign,
} from "./edit/text-box-style";
export type { MediaResolver, ResolvedMedia } from "./media/resolve";
export { PptxPackage } from "./ooxml/package";
export type { PptxSaveOptions } from "./ooxml/package";
export { writePptx } from "./ooxml/writer";
export { readPptx, RECOMMENDED_PPTX_READ_LIMITS } from "./ooxml/zip";
export type { PptxReadLimits, PptxReadOptions } from "./ooxml/zip";

export {
  buildPresentation,
  materializeAllSlides,
  materializeSlide,
} from "./model/presentation";
export type {
  BuildPresentationOptions,
  EmbeddedFontEntry,
  EmbeddedFontVariant,
  PresentationData,
} from "./model/presentation";
export type { LayoutData } from "./model/layout";
export { findSlideNode, getGroupChildren } from "./model/group-children";
export type { SlideNodeMatch } from "./model/group-children";
export { getPresetShapePath } from "./geometry/preset";
export { getPresentationFonts } from "./model/presentation-fonts";
export type { PresentationFonts } from "./model/presentation-fonts";
export { getLayoutGroups, getLayouts } from "./model/presentation-layouts";
export type {
  PresentationLayout,
  PresentationLayoutGroup,
} from "./model/presentation-layouts";

export { serializePresentation } from "./model/serialize";
export type {
  SerializedNode,
  SerializedPresentation,
  SerializedSlide,
} from "./model/serialize";

export {
  buildTextIndex,
  searchPresentation,
  searchText,
} from "./model/text-search";
export type {
  SearchTextKind,
  TextBounds,
  TextIndexEntry,
  TextIndexOptions,
  TextSearchOptions,
  TextSearchResult,
} from "./model/text-search";

export type { PdfjsConfig, PdfjsOptions } from "./media/pdf";
export { PPTX_ATTRS, PPTX_DATASET } from "./renderer/dom-attributes";
export { updateListMarkers } from "./renderer/list-marker";
export { renderLayout, renderSlide, renderThumbnail } from "./renderer/slide";
export type {
  SlideHandle,
  SlideRendererOptions,
  ThumbnailRendererOptions,
} from "./renderer/slide";

export type {
  BaseNodeData,
  HyperlinkAction,
  NodePosition,
  NodeSize,
  NodeType,
  PlaceholderInfo,
} from "./model/nodes/base";
export type { ChartNodeData } from "./model/nodes/chart";
export type { GroupNodeData } from "./model/nodes/group";
export type { CropRect, PictureNodeData } from "./model/nodes/picture";
export type {
  LineEndInfo,
  ShapeNodeData,
  TextBody,
  TextBoxBounds,
  TextParagraph,
  TextRun,
} from "./model/nodes/shape";
export type { TableCell, TableNodeData, TableRow } from "./model/nodes/table";
export type { SlideData, SlideNode } from "./model/slide";
export type { ThemeData } from "./model/theme";
export type { PptxFiles } from "./ooxml/zip";
