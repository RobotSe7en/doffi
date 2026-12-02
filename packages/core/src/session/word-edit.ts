import type { WordContentCommentContext } from "./word-content-comments.js";
import { pasteWordBlockContent } from "./word-block-content.js";
import { pasteWordInlineContent } from "./word-inline-content.js";
import { cutWordContent, cutWordDrawings, linkWordContentMove } from "./word-content-move.js";
import { formatWordParagraphMark } from "./word-paragraph-mark.js";
import { applyWordWatermark } from "./word-watermark.js";
import { editWordStyle } from "./word-styles.js";
import { applyWordRevision, isWordRevisionOperation } from "./word-revisions.js";
import { applyWordDrawing, isWordDrawingOperation } from "./word-drawing-edit.js";
import { applyWordReference, isWordReferenceOperation } from "./word-reference-edit.js";
import { applyWordMath, isWordMathOperation } from "./word-math-edit.js";
import { applyWordControl, isWordControlOperation } from "./word-control-edit.js";
import { applyWordComment, isWordCommentOperation } from "./word-comments.js";
import {
  deleteWordTable,
  editAndFormatWordTable,
  formatWordCell,
  insertWordTable,
  splitWordTable,
} from "./word-table-edit.js";
import {
  cloneWordStory,
  insertWordStory,
  setWordOptions,
  setWordSection,
  setWordStoryContent,
  splitWordSection,
  syncWordSectionNoteOptions,
} from "./word-section-edit.js";
import {
  applyWordCharacterStyle,
  formatWordText,
  insertWordField,
  insertWordRuby,
  removeWordRuby,
  resetWordText,
  setWordTabs,
} from "./word-text-format-edit.js";
import {
  reorderWordNodes,
  setWordList,
  setWordNumbering,
  setWordParagraph,
} from "./word-list-edit.js";
import type { Annotation } from "../contracts/annotations.js";
import type { DocumentReadLimits } from "../runtime.js";
import { DocumentError } from "../errors.js";
import type { WordOperation } from "../contracts/word-operations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentEdit } from "../document/edit.js";
import type { ParsedHtml } from "../document/html.js";
import type { SourceStyleEdit } from "./source-styles.js";

function fail(message: string): never {
  throw new DocumentError("InvalidOperation", message);
}

const wordOpNames = new Set([
  "pasteWordBlockContent",
  "pasteWordInlineContent",
  "cutWordContent",
  "cutWordDrawings",
  "setWordWatermark",
  "resetWordText",
  "cloneWordStory",
  "setWordOptions",
  "insertWordRuby",
  "removeWordRuby",
  "splitWordTable",
  "setWordTabs",
  "insertWordField",
  "setWordSection",
  "splitWordSection",
  "insertWordStory",
  "setWordStoryContent",
  "insertWordTable",
  "reorderWordNodes",
  "deleteWordTable",
  "editWordTable",
  "formatWordTable",
  "formatWordCell",
  "formatWordText",
  "formatWordParagraphMark",
  "applyWordCharacterStyle",
  "setWordParagraph",
  "setWordStyle",
  "deleteWordStyle",
  "setWordNumbering",
  "setWordList",
]);

export function isWordOperation(operation: { readonly op: string }): operation is WordOperation {
  return (
    wordOpNames.has(operation.op) ||
    isWordRevisionOperation(operation) ||
    isWordCommentOperation(operation) ||
    isWordDrawingOperation(operation) ||
    isWordReferenceOperation(operation) ||
    isWordMathOperation(operation) ||
    isWordControlOperation(operation)
  );
}

export function applyWordOperation(
  metadata: WordDocumentMetadata,
  edit: DocumentEdit,
  parse: () => ParsedHtml,
  styles: SourceStyleEdit,
  operation: WordOperation,
  limits: DocumentReadLimits,
  annotations: Annotation[] = [],
  commentContext?: WordContentCommentContext,
): void {
  if (!metadata.word) {
    const source = parse(),
      rootId = source.nodeIds().find((id) => source.peekNode(id)!.parentNodeId === null)!;
    metadata.word = {
      stories: [{ storyId: "main", kind: "main", rootNodeId: rootId }],
      styles: [],
      numbering: [],
      hyperlinks: [],
      bookmarks: [],
      fields: [],
      tabs: [],
      revisions: [],
      tables: [],
    };
    edit.attributes(rootId, { "data-office-story": "main" });
  }
  const word = metadata.word;
  const node = parse().peekNode(operation.nodeId);
  if (!node) fail("The Word source target is missing.");
  if (operation.op === "formatWordParagraphMark") {
    formatWordParagraphMark(word, edit, parse, operation.nodeId, operation.properties);
    return;
  }
  if (operation.op === "setWordWatermark") {
    applyWordWatermark(metadata, edit, parse, operation, (nextOp) =>
      applyWordOperation(metadata, edit, parse, styles, nextOp, limits, annotations),
    );
    return;
  }
  if (isWordRevisionOperation(operation)) {
    applyWordRevision(word, edit, parse, operation, limits, metadata.sections, styles);
    return;
  }
  if (isWordCommentOperation(operation)) {
    applyWordComment(metadata, annotations, edit, parse, operation);
    return;
  }
  if (isWordDrawingOperation(operation)) {
    applyWordDrawing(metadata, edit, parse, operation, limits);
    return;
  }
  if (isWordReferenceOperation(operation)) {
    if (operation.op === "setWordNoteOptions")
      syncWordSectionNoteOptions(metadata, parse, node, operation);
    applyWordReference(metadata, edit, parse, operation);
    return;
  }
  if (isWordMathOperation(operation)) {
    applyWordMath(word, edit, parse, operation);
    return;
  }
  if (isWordControlOperation(operation)) {
    applyWordControl(word, edit, parse, operation);
    return;
  }
  switch (operation.op) {
    case "setWordStyle":
    case "deleteWordStyle":
      editWordStyle(word, edit, parse, styles, operation, limits);
      return;
    case "resetWordText":
      resetWordText(word, edit, parse, styles, node, operation, limits);
      return;
    case "setWordOptions":
      setWordOptions(metadata, edit, styles, node, operation);
      return;
    case "insertWordRuby":
      insertWordRuby(edit, parse, node, operation);
      return;
    case "removeWordRuby":
      removeWordRuby(edit, node, operation);
      return;
    case "splitWordTable":
      splitWordTable(word, edit, parse, node, operation);
      return;
    case "setWordTabs":
      setWordTabs(word, parse, node, operation);
      return;
    case "insertWordField":
      insertWordField(word, edit, node, operation);
      return;
    case "setWordSection":
      setWordSection(metadata, operation);
      return;
    case "splitWordSection":
      splitWordSection(metadata, edit, parse, node, operation);
      return;
    case "insertWordStory":
      insertWordStory(metadata, edit, parse, operation);
      return;
    case "cloneWordStory":
      cloneWordStory(metadata, edit, parse, operation);
      return;
    case "setWordStoryContent":
      setWordStoryContent(word, edit, operation);
      return;
    case "cutWordContent":
      cutWordContent(metadata, edit, parse, operation);
      return;
    case "cutWordDrawings":
      cutWordDrawings(metadata, edit, parse, operation);
      return;
    case "pasteWordBlockContent":
    case "pasteWordInlineContent": {
      const before = new Set(word.revisions.map((r) => r.revisionId ?? r.nodeId));
      if (operation.op === "pasteWordBlockContent")
        pasteWordBlockContent(metadata, edit, parse, styles, operation, undefined, commentContext);
      else pasteWordInlineContent(metadata, edit, parse, styles, operation, commentContext);
      linkWordContentMove(word, edit, parse, operation.cutId, before);
      return;
    }
    case "deleteWordTable":
      deleteWordTable(word, edit, parse, node, operation, limits);
      return;
    case "reorderWordNodes":
      reorderWordNodes(edit, parse, node, operation);
      return;
    case "insertWordTable":
      insertWordTable(metadata, edit, parse, styles, node, operation, limits);
      return;
    case "editWordTable":
    case "formatWordTable":
      editAndFormatWordTable(metadata, edit, parse, styles, node, operation, limits);
      return;
    case "formatWordCell":
      formatWordCell(word, edit, parse, node, operation);
      return;
    case "applyWordCharacterStyle":
      applyWordCharacterStyle(word, edit, parse, styles, operation);
      return;
    case "formatWordText":
      formatWordText(word, edit, parse, styles, operation);
      return;
    case "setWordNumbering":
      setWordNumbering(word, styles, node, operation);
      return;
    case "setWordList":
      setWordList(word, edit, parse, node, operation);
      return;
    case "setWordParagraph":
      setWordParagraph(word, edit, parse, node, operation);
      return;
  }
}
