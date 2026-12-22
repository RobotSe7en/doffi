export { mountWordEditor, WordEditorController } from "./editor.js";
export type { WordChromeOptions, WordEditorOptions, WordEditorMode } from "./editor.js";
export { WordSelection, wordDomPoint, wordDomBoundary } from "./selection.js";
export type { WordPoint, WordRange, WordTextPart } from "./selection.js";
export { WordCommands } from "./commands.js";
export { WordInput } from "./input.js";
export { WordPins, WordTableResize } from "./table-resize.js";
export type { WordResize } from "./table-resize.js";
export { WordCollaboration } from "./collaboration-ui.js";

export { WordAnnotations } from "./annotations.js";

export { WordFields } from "./fields.js";

export { WordReview } from "./review.js";


export { parseWordClipboard, wordClipboardContent, wordClipboardHtml } from "./clipboard.js";
export type { WordPasteData } from "./clipboard.js";

export type { WordEditorState, WordSelectionFormat, WordOutlineItem, WordNumberingOption, WordTableCellContext } from "./state.js";
export { WordFind } from "./find.js";
export type { WordFindMatch, WordFindOptions, WordFindResult } from "./find.js";

export { WordLivePreview } from "./live-preview.js";
export { WORD_DEFAULT_TEMPLATE_KEY, loadWordDefaultTemplate, saveWordDefaultTemplate, resetWordDefaultTemplate } from "./default-template.js";
export type { WordDefaultTemplate, WordTemplateStorage } from "./default-template.js";
export { WORD_AUTOTEXT_KEY, loadWordAutoText, saveWordAutoText, resetWordAutoText, wordAutoTextBuildingBlock } from "./auto-text.js";
export type { WordAutoTextEntry } from "./auto-text.js";
