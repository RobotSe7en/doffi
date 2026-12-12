export { mountWordV3Editor, WordV3Editor } from "./editor.js";
export type { WordV3ChromeOptions, WordV3EditorOptions, WordV3EditorMode } from "./editor.js";
export { WordV3Selection, wordV3DomPoint, wordV3DomBoundary } from "./selection.js";
export type { WordV3Point, WordV3Range, WordV3TextPart } from "./selection.js";
export { WordV3Commands } from "./commands.js";
export { WordV3Input } from "./input.js";
export { WordV3Pins, WordV3TableResize } from "./table-resize.js";
export type { WordV3Resize } from "./table-resize.js";
export { WordV3Collaboration } from "./collaboration-ui.js";

export { WordV3Annotations } from "./annotations.js";

export { WordV3Fields } from "./fields.js";
export type { WordV3TocEntry } from "./fields.js";

export { WordV3Review } from "./review.js";

export { planWordV3TocRefresh } from "./toc-plan.js";
export type { WordV3TocField, WordV3TocPlan, WordV3TocNodeChange } from "./toc-plan.js";

export { parseWordV3Clipboard, wordV3ClipboardContent, wordV3ClipboardHtml } from "./clipboard.js";
export type { WordV3PasteData } from "./clipboard.js";

export type { WordV3EditorState, WordV3SelectionFormat, WordV3OutlineItem, WordV3NumberingOption, WordV3TableCellContext } from "./state.js";
export { WordV3Find } from "./find.js";
export type { WordV3FindMatch, WordV3FindOptions, WordV3FindResult } from "./find.js";

export { WordV3LivePreview } from "./live-preview.js";
export { WORD_V3_DEFAULT_TEMPLATE_KEY, loadWordV3DefaultTemplate, saveWordV3DefaultTemplate, resetWordV3DefaultTemplate } from "./default-template.js";
export type { WordV3DefaultTemplate, WordV3TemplateStorage } from "./default-template.js";
export { WORD_V3_AUTOTEXT_KEY, loadWordV3AutoText, saveWordV3AutoText, resetWordV3AutoText, wordV3AutoTextBuildingBlock } from "./auto-text.js";
export type { WordV3AutoTextEntry } from "./auto-text.js";
