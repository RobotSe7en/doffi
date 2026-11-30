import { createWordFontControls } from "./word-font-controls.js";
import { createWordStyleControls } from "./word-style-controls.js";
import { trackedWordInput, trackedSelection } from "./rich-text/tracked-input.js";
import { createWordReviewControls } from "./word-review-controls.js";
import type { WordRevisionDisplay } from "./word-review-controls.js";
import { createWordChartControls } from "./word-chart-controls.js";
import { createWordControlControls } from "./word-control-controls.js";
import { createWordPageControls } from "./word-page-controls.js";
import { createWordListControls } from "./word-list-controls.js";
import { wordStoryPreview } from "./word-story-preview.js";
import { createWordTableControls } from "./word-table-controls.js";
import { createWordDrawingControls } from "./word-drawing-controls.js";
import { createWordToolsControls } from "./word-tools-controls.js";
import type { WordTableQuickAction } from "./word-tools-controls.js";
import { createWordParityControls } from "./word-parity-controls.js";
import { createWordAcademicControls } from "./word-academic-controls.js";
import { createWordTemplateControls } from "./word-template-controls.js";
import { createWordDrawTableController } from "./word-draw-table.js";
import type { WordTableToolMode } from "./word-draw-table.js";
import { WordMultiSelection } from "./word-multi-selection.js";
import { createOfficeDialog } from "./office-dialog.js";
import { createWordDockedPane, replaceSameSideDock, wordPaneStyles } from "./word-pane-chrome.js";
import {
  WORD_COLOR_SCHEMES,
  WORD_FONT_SCHEMES,
  WORD_STYLE_SETS,
  WORD_THEMES,
} from "./word-theme-presets.js";
import { createWordContextMenu } from "./word-context-menu.js";
import type { WordContextMenuItem } from "./word-context-menu.js";
import { createWordReferenceControls } from "./word-reference-controls.js";
import { createWordLinkControls } from "./word-link-controls.js";
import { createWordMathControls } from "./word-math-controls.js";
import { bindWordLineSelection } from "./line-selection.js";
import { bindWordSelectionScroll } from "./word-selection-scroll.js";
import { showWordWhitespace } from "./word-marks.js";
import {
  captureZoomAnchor,
  computeWordFitZoom,
  restoreZoomAnchor,
  scrollToWordPage,
} from "./viewport-zoom.js";
import type { WordPageZoomMode, ZoomAnchor } from "./viewport-zoom.js";
import { executeClipboard } from "./clipboard-command.js";
import type { WordPasteMode } from "./clipboard-command.js";
import {
  copyClipboardImages,
  pasteClipboardImages,
  WORD_CLIPBOARD_BYTES,
} from "./rich-text/clipboard-images.js";
import { pasteClipboardFormat } from "./rich-text/clipboard-format.js";
import { mergeClipboardResources } from "./rich-text/clipboard-resources.js";
import { copyClipboardObjects } from "./rich-text/clipboard-objects.js";
import { copyWordClipboardFormat as copyClipboardFormat } from "@doffi/render";
import { readTextFormat } from "./text-format-state.js";
import type { TextFormatState } from "./text-format-state.js";
import {
  findWordText,
  wordTextReplacementOperations,
  getWordOutline,
  getWordTextStatistics,
  getWordTextDefaults,
  createOpaqueId,
  WordStyleSchema,
  DocumentError,
  wordScriptRole,
} from "@doffi/core";
import type {
  ContentDocumentModel,
  ContentDocumentSnapshot,
  DocumentEditingSession,
  DocumentSelection,
  ReconciledTextEdit,
  TransactionPrepareOptions,
  DocumentOperation,
} from "@doffi/core";
import { mountPreview } from "./preview.js";
import { wordReviewPreview } from "./word-review-preview.js";
import { projectWordColumnReview } from "./word-column-review.js";
import { bindWordTableResize } from "./word-table-resize.js";
import { createWordWatermarkControls } from "./word-watermark-controls.js";
import {
  PreviewSource,
  hasUnloadedWordWebFonts,
  loadWordWebFonts,
  resolveWordWebFontPreview,
  sourceSelectionText,
  stripClipboardIdentities,
  DEFAULT_RENDER_LIMITS,
} from "@doffi/render";
import type { DocumentPreviewOptions } from "./preview.js";
import type { DocumentRenderReport } from "@doffi/render";
import {
  blockSelector,
  bookmark,
  caretAt,
  inputProofs,
  inputStep,
  offsetAt,
  restoreBookmark,
  sourceText,
} from "./rich-text/dom.js";
import type { InputStep, SelectionBookmark } from "./rich-text/dom.js";
import { SourceProjection } from "./rich-text/projection.js";
import {
  deleteNativeRange,
  nativeDeletionRange,
  styleNativeRange,
} from "./rich-text/operations.js";
import { workspaceControls } from "./workspace.js";

export interface DocumentTextEditorOptions extends DocumentPreviewOptions {
  readonly appearance?: "default" | "workspace";
  readonly storyId?: string;
  readonly onFormatStateChange?: (state: TextFormatState) => void;
  readonly onError?: (error: Error) => void;
  readonly onPrint?: () => void;
  readonly onUpdateFields?: () => void;
  readonly onImportTemplateFile?: (file: File) => Promise<{
    name: string;
    theme?: import("@doffi/core").WordTheme;
    pageSetup?: import("@doffi/core").PageSetup;
  }>;
}
export type DocumentTextCommand =
  | { readonly type: "toggle"; readonly property: "bold" | "italic" | "underline" }
  | {
      readonly type: "format";
      readonly property:
        | "font-weight"
        | "font-style"
        | "text-decoration"
        | "color"
        | "font-size"
        | "font-family"
        | "background-color"
        | "vertical-align"
        | "letter-spacing"
        | "text-decoration-line";
      readonly value: string;
    }
  | { readonly type: "align"; readonly value: "left" | "center" | "right" | "justify" }
  | {
      readonly type: "word";
      readonly action: "paragraph";
      readonly properties: Readonly<Record<string, string>>;
      readonly outlineLevel?: number | null;
    }
  | {
      readonly type: "word";
      readonly action: "paragraphMark";
      readonly properties: Readonly<Record<string, string>>;
    }
  | { readonly type: "word"; readonly action: "style"; readonly styleId: string }
  | {
      readonly type: "word";
      readonly action: "setOutlineLevel";
      readonly level: number | null;
    }
  | {
      readonly type: "word";
      readonly action: "list";
      readonly kind: "bullet" | "numbering" | "none";
      readonly level?: number;
      readonly preset?: "disc" | "circle" | "square" | "decimal" | "lowerLetter" | "upperRoman";
    }
  | {
      readonly type: "word";
      readonly action: "insertTableGrid";
      readonly rows: number;
      readonly columns: number;
    }
  | {
      readonly type: "word";
      readonly action: "quickShape";
      readonly preset: Extract<import("@doffi/core").WordDrawing, { kind: "shape" }>["preset"];
    }
  | {
      readonly type: "word";
      readonly action: "setPageMargins";
      readonly top: number;
      readonly right: number;
      readonly bottom: number;
      readonly left: number;
    }
  | {
      readonly type: "word";
      readonly action: "setPageOrientation";
      readonly orientation: "portrait" | "landscape";
    }
  | {
      readonly type: "word";
      readonly action: "setPageSize";
      readonly width: number;
      readonly height: number;
    }
  | {
      readonly type: "word";
      readonly action: "setPageColumns";
      readonly count: number;
    }
  | {
      readonly type: "word";
      readonly action: "insertSectionBreak";
      readonly breakType: "nextPage" | "continuous" | "evenPage" | "oddPage";
    }
  | {
      readonly type: "word";
      readonly action: "insertPageNumberAt";
      readonly location: "header" | "footer" | "inline";
    }
  | {
      readonly type: "word";
      readonly action: "setDrawingWrap";
      readonly mode: "inline" | "floating";
      readonly wrap?: "square" | "tight" | "through" | "topAndBottom" | "none";
      readonly behindText?: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "transformDrawing";
      readonly mode: "rotateRight" | "rotateLeft" | "flipH" | "flipV";
    }
  | {
      readonly type: "word";
      readonly action: "setTableCellAlign";
      readonly horizontal: "left" | "center" | "right";
      readonly vertical: "top" | "middle" | "bottom";
    }
  | {
      readonly type: "word";
      readonly action: "setTableCellDirection";
      readonly direction: "lrTb" | "tbRl" | "btLr";
    }
  | {
      readonly type: "word";
      readonly action: "applyTableQuickStyle";
      readonly preset: "grid" | "blueHeader" | "banded" | "academic3Line";
    }
  | {
      readonly type: "word";
      readonly action: "setTableStyleFlag";
      readonly flag: "firstRow" | "lastRow" | "firstCol" | "lastCol" | "noHBand" | "noVBand";
      readonly enabled: boolean;
    }
  | { readonly type: "word"; readonly action: "clearFormat" }
  | {
      readonly type: "word";
      readonly action: "changeCase";
      readonly mode: "sentence" | "lower" | "upper" | "title" | "toggle";
    }
  | { readonly type: "word"; readonly action: "indent"; readonly direction: -1 | 1 }
  | { readonly type: "word"; readonly action: "showMarks"; readonly visible: boolean }
  | {
      readonly type: "word";
      readonly action: "paintFormat";
      readonly properties: Readonly<Record<string, string>>;
      readonly paragraphProperties?: Readonly<Record<string, string>>;
    }
  | {
      readonly type: "word";
      readonly action: "defineStyle";
      readonly styleId: string;
      readonly properties: Readonly<Record<string, string>>;
    }
  | {
      readonly type: "word";
      readonly action: "tableAction";
      readonly operation: WordTableQuickAction;
    }
  | {
      readonly type: "word";
      readonly action: "tableShading";
      readonly color: string;
    }
  | {
      readonly type: "word";
      readonly action: "tableDiagonalBorder";
      readonly mode: "tl2br" | "tr2bl" | "none";
    }
  | {
      readonly type: "word";
      readonly action: "setTheme";
      readonly themeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setColorScheme";
      readonly schemeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setFontScheme";
      readonly schemeId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setStyleSet";
      readonly styleSetId: string;
    }
  | {
      readonly type: "word";
      readonly action: "setPageColor";
      readonly color: string | null;
    }
  | {
      readonly type: "word";
      readonly action: "setHyphenation";
      readonly enabled: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "setLineNumbers";
      readonly mode: "none" | "continuous" | "newPage" | "newSection";
    }
  | {
      readonly type: "word";
      readonly action: "setReviewDisplay";
      readonly mode: WordRevisionDisplay;
    }
  | {
      readonly type: "word";
      readonly action: "chineseLayout";
      readonly mode: "combine" | "vert" | "fit";
    }
  | {
      readonly type: "word";
      readonly action: "headerFooterOptions";
      readonly differentFirstPage?: boolean;
      readonly evenAndOddHeaders?: boolean;
    }
  | {
      readonly type: "word";
      readonly action: "setBibliographyStyle";
      readonly style: "APA" | "MLA" | "GB7714" | "Chicago" | "IEEE";
    }
  | {
      readonly type: "word";
      readonly action: "setTableTool";
      readonly mode: WordTableToolMode;
    }
  | {
      readonly type: "word";
      readonly action: "livePreview";
      readonly properties: Readonly<Record<string, string>> | null;
      readonly scope?: "run" | "paragraph" | "theme";
      readonly themeColors?: Readonly<Record<string, string | undefined>>;
    }
  | {
      readonly type: "word";
      readonly action:
        | "find"
        | "replace"
        | "goTo"
        | "outline"
        | "outlineView"
        | "wordCount"
        | "insertTable"
        | "tableSettings"
        | "tableFormula"
        | "listSettings"
        | "pageSettings"
        | "pageBorders"
        | "toc"
        | "insertTof"
        | "ruby"
        | "enclosedChar"
        | "symbols"
        | "dropCap"
        | "docProperties"
        | "protection"
        | "citations"
        | "insertCitation"
        | "bibliography"
        | "markIndexEntry"
        | "insertIndex"
        | "markToaCitation"
        | "insertToa"
        | "insertField"
        | "coverPage"
        | "removeCoverPage"
        | "quickParts"
        | "templateSettings"
        | "saveDefaultTemplate"
        | "wordArt"
        | "pasteSpecial"
        | "tabSettings"
        | "clearMultiSelection"
        | "editHeader"
        | "editFooter"
        | "mainStory"
        | "sectionBreak"
        | "pageBreak"
        | "insertBlankPage"
        | "insertDateTime"
        | "pageNumber"
        | "insertImage"
        | "insertShape"
        | "insertTextBox"
        | "insertConnector"
        | "drawingSettings"
        | "editDrawingText"
        | "selectionPane"
        | "bringForward"
        | "sendBackward"
        | "groupDrawings"
        | "sort"
        | "textToTable"
        | "tableToText"
        | "insertFootnote"
        | "insertEndnote"
        | "nextFootnote"
        | "showNotes"
        | "referenceSettings"
        | "insertLink"
        | "bookmarks"
        | "crossReference"
        | "caption"
        | "insertEquation"
        | "equationSettings"
        | "insertControl"
        | "controlSettings"
        | "insertChart"
        | "chartSettings"
        | "review"
        | "toggleTrackChanges"
        | "prevRevision"
        | "nextRevision"
        | "acceptRevision"
        | "rejectRevision"
        | "acceptAllRevisions"
        | "rejectAllRevisions"
        | "styleSettings"
        | "fontSettings"
        | "watermark";
    };
export interface DocumentTextEditor {
  readonly element: HTMLElement;
  readonly ready: Promise<void>;
  settled(): Promise<DocumentRenderReport>;
  /** While pagination is pending, a passive read returns the last measured revision. */
  layout(current?: boolean): DocumentRenderReport;
  focus(): void;
  execute(command: DocumentTextCommand): void;
  formatState(): TextFormatState;
  setZoom(zoom: number): void;
  fitPage(mode: WordPageZoomMode): number;
  goToPage(page: number): Promise<void>;
  setShowGridlines(visible: boolean): void;
  printDocument(): Document;
  editStory(storyId?: string): void;
  selection(): DocumentSelection | undefined;
  clipboard(action: "copy" | "cut" | "paste", options?: { readonly pasteMode?: WordPasteMode }): Promise<void>;
  /** Core owns persistent state and history. Disposal releases only this view. */
  dispose(): void;
}

/** Native input over the same scriptless HTML/CSS renderer used by preview. */
export function mountDocumentTextEditor(
  container: HTMLElement,
  session: DocumentEditingSession,
  options: DocumentTextEditorOptions = {},
): DocumentTextEditor {
  const wordMetadata = () => {
    const metadata = session.snapshot().metadata;
    if (metadata.presentation !== undefined)
      throw new DocumentError("UnsupportedFeature", "Presentation input is not implemented yet.");
    return metadata;
  };
  wordMetadata();
  const document = container.ownerDocument,
    element = document.createElement("div"),
    shadow = element.attachShadow({ mode: "open" });
  element.dataset.wordDockHost = "true";
  const style = document.createElement("style");
  style.textContent =
    wordPaneStyles +
    ":host{display:block;font:14px system-ui}button,select{font:inherit;padding:6px 10px}.toolbar{display:flex;gap:6px;flex-wrap:wrap;margin:10px 0}.stage{max-height:70vh;overflow:auto;border:1px solid #ccd3dc}.error{color:#a00000}";
  if (options.appearance === "workspace")
    style.textContent +=
      workspaceControls +
      ".toolbar{display:var(--doffi-text-controls,flex);margin:0;padding:7px 16px;background:#f8faff;border-bottom:1px solid #e0e6f0}.stage{border:0;min-height:420px;height:var(--doffi-canvas-height,calc(100dvh - 282px));max-height:var(--doffi-canvas-height,calc(100dvh - 282px));background:#eceef1}.toolbar button,.toolbar select{font-size:11px}";
  const toolbar = document.createElement("div");
  toolbar.className = "toolbar";
  toolbar.setAttribute("role", "toolbar");
  toolbar.setAttribute("aria-label", "正文格式");
  const stage = document.createElement("div");
  stage.className = "stage";
  const error = document.createElement("p");
  error.setAttribute("role", "alert");
  error.className = "error";
  error.hidden = true;
  const plane = document.createElement("div");
  plane.style.cssText = "position:relative;margin-inline:auto;min-width:0";
  stage.append(plane);
  shadow.append(style, toolbar, stage, error);
  container.append(element);
  const controls = new AbortController(),
    initial = session.snapshot();
  let viewControls = new AbortController();
  let disposed = false,
    committing = false,
    composing = false,
    compositionRevision: number | undefined;
  let root: HTMLElement | undefined,
    frame: Document | undefined,
    revision = session.snapshot().manifest.revision,
    renderedSnapshot: ContentDocumentSnapshot = initial,
    sourceDirty = false;
  let projection = new SourceProjection(),
    proofs: ReconciledTextEdit[] = [],
    pending: InputStep | undefined;
  let savedSelection: SelectionBookmark | undefined;
  let compositionInsertion: { from: number; to: number } | undefined;
  let wholeStoryReplacement = false;
  let reflowTimer: number | undefined;
  let localComposition: {
    target: LocalRange;
    value: string;
    observer: MutationObserver;
    outside: boolean;
  } | undefined;
  let localBlockComposition: {
    block: HTMLElement;
    beforeHeight: number;
    step: InputStep;
    observer: MutationObserver;
    outside: boolean;
  } | undefined;
  let pendingCut: { token: string; cutId: string; revision: number; html: string } | undefined;
  const typingStyles = new Map<string, string>();
  let typingAnchor: string | undefined;
  let activeStoryId = options.storyId;
  const inPlaceStory = (id: string | undefined): boolean => !!id &&
    (session.snapshot().metadata.word?.drawings ?? []).some(item =>
      "textStoryId" in item && item.textStoryId === id && !item.layout.hidden);
  let revisionDisplay: WordRevisionDisplay = "all";
  let showGridlines = Boolean(options.showGridlines);
  let activeRevisionIndex = -1;
  let activeNoteIndex = -1;
  let showMarks = false,
    clearMarks: () => void = () => {};
  const isBodyProtected = (): boolean => {
    const prot = session.snapshot().metadata.word?.protection;
    return Boolean(prot?.enforcement && (prot.edit === "readOnly" || prot.edit === "comments" || prot.edit === "forms"));
  };
  const ensureBodyEditable = (): void => {
    if (isBodyProtected())
      throw new DocumentError(
        "InvalidOperation",
        "当前文档已启用保护，不允许直接修改正文内容。请在“审阅 → 保护”中取消保护。",
      );
  };
  let wordPanel: HTMLElement | undefined;
  const report = (reason: unknown): void => {
    if (disposed) return;
    const value = reason instanceof Error ? reason : new Error("正文输入失败。");
    error.textContent = value.message;
    error.hidden = false;
    options.onError?.(value);
  };
  const tableControls = createWordTableControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        node = range?.startContainer;
      const element = node?.nodeType === 1 ? (node as Element) : node?.parentElement;
      const paragraphId = element?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6")?.dataset.nodeId,
        tableId = element?.closest<HTMLElement>("table")?.dataset.nodeId,
        cellId = element?.closest<HTMLElement>("td,th")?.dataset.nodeId;
      return {
        ...(paragraphId ? { paragraphId } : {}),
        ...(tableId ? { tableId } : {}),
        ...(cellId ? { cellId } : {}),
      };
    },
    report,
  );
  const currentSection = (): string => {
    const range = selectedRange(),
      metadata = wordMetadata();
    return (
      metadata.sections.find((section) => {
        const element =
          root?.querySelector('[data-node-id="' + CSS.escape(section.rootNodeId) + '"]') ??
          (root?.dataset.nodeId === section.rootNodeId ? root : undefined);
        return element && range && element.contains(range.startContainer);
      })?.rootNodeId ?? metadata.sections[0]!.rootNodeId
    );
  };
  const pageControls = createWordPageControls(
    shadow,
    stage,
    session,
    currentSection,
    editStory,
    report,
  );
  const watermarkControls = createWordWatermarkControls(
    shadow,
    stage,
    session,
    currentSection,
    report,
  );
  const fontControls = createWordFontControls(
    shadow,
    stage,
    (mark) => {
      if (mark && root && frame) {
        const paragraph = selectedParagraphs(false)[0],
          marker = paragraph?.querySelector('[data-word-paragraph-mark="true"]');
        if (marker) {
          const range = frame.createRange();
          range.selectNodeContents(marker);
          range.collapse(true);
          return readTextFormat(root, range, new Map(), projection.ignored);
        }
      }
      return formatState();
    },
    (properties, mark) => {
      if (mark)
        wordCommand({
          type: "word",
          action: "paragraphMark",
          properties: Object.fromEntries(properties),
        });
      else formatAppearance(properties);
    },
    report,
    options.wordWebFonts?.filter(font => !font.fallbackOnly).flatMap(font => [font.family, ...font.aliases]),
  );
  const styleControls = createWordStyleControls(
    shadow,
    stage,
    session,
    (style) => {
      const snapshot = session.snapshot(),
        range = selectedRange();
      if (style.kind === "paragraph") {
        wordCommand({ type: "word", action: "style", styleId: style.styleId });
        return;
      }
      let operations: import("@doffi/core").DocumentOperation[] = [];
      if (style.kind === "character" && range) {
        const anchor = currentSource().textAnchor(range, session);
        if (anchor?.kind === "text" || anchor?.kind === "text-set")
          operations = (anchor.kind === "text" ? [anchor] : anchor.ranges).map((item) => ({
            op: "applyWordCharacterStyle",
            nodeId: item.nodeId,
            from: item.from,
            to: item.to,
            expectedText: item.quote,
            styleId: style.styleId,
          }));
      }
      if (style.kind === "table" && range) {
        const node =
            range.startContainer.nodeType === 1
              ? (range.startContainer as Element)
              : range.startContainer.parentElement,
          table = node?.closest<HTMLElement>("table");
        if (table?.dataset.nodeId)
          operations = [
            { op: "formatWordTable", nodeId: table.dataset.nodeId, styleId: style.styleId },
          ];
      }
      if (!operations.length)
        throw new DocumentError("InvalidOperation", "请先选择相应文字或表格。");
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations,
        }),
      );
    },
    report,
  );
  const listControls = createWordListControls(
    shadow,
    stage,
    session,
    () => selectedParagraphs().map((node) => node.dataset.nodeId!),
    report,
  );
  const contextMenu = createWordContextMenu(shadow, report);
  let pendingPasteMode: WordPasteMode | undefined;
  const toolsControls = createWordToolsControls(
    shadow,
    stage,
    session,
    () => {
      const paragraphs = selectedParagraphs();
      const range = selectedRange();
      const focusNode = range
        ? range.startContainer.nodeType === 1
          ? (range.startContainer as Element)
          : range.startContainer.parentElement
        : paragraphs[0];
      const table = focusNode?.closest<HTMLElement>("table");
      const cell = focusNode?.closest<HTMLElement>("td,th");
      const firstPara = paragraphs[0];
      return {
        paragraphIds: paragraphs.map((p) => p.dataset.nodeId!).filter(Boolean),
        ...(table?.dataset.nodeId ? { tableId: table.dataset.nodeId } : {}),
        ...(cell?.dataset.nodeId ? { cellId: cell.dataset.nodeId } : {}),
        ...(firstPara?.dataset.nodeId && range
          ? {
              caret: {
                nodeId: firstPara.dataset.nodeId,
                offset: offsetAt(firstPara, range.startContainer, range.startOffset, projection.ignored),
              },
            }
          : {}),
      };
    },
    report,
  );
  const readParitySelection = () => {
    const paragraphs = selectedParagraphs();
    const range = selectedRange();
    const firstPara = paragraphs[0];
    const focusEl = range
      ? range.startContainer.nodeType === 1
        ? (range.startContainer as Element)
        : range.startContainer.parentElement
      : firstPara;
    const rubyEl = focusEl?.closest<HTMLElement>('[data-word-ruby="true"]');
    const tableEl = focusEl?.closest<HTMLElement>("table");
    const cellEl = focusEl?.closest<HTMLElement>("td,th");
    const from =
      firstPara && range && firstPara.contains(range.startContainer)
        ? offsetAt(firstPara, range.startContainer, range.startOffset, projection.ignored)
        : 0;
    const to =
      firstPara && range && firstPara.contains(range.endContainer)
        ? offsetAt(firstPara, range.endContainer, range.endOffset, projection.ignored)
        : from;
    const paraText = firstPara?.dataset.nodeId
      ? (session.getNode(firstPara.dataset.nodeId)?.text ?? "")
      : "";
    return {
      ...(firstPara?.dataset.nodeId ? { paragraphId: firstPara.dataset.nodeId } : {}),
      paragraphIds: paragraphs.map((p) => p.dataset.nodeId!).filter(Boolean),
      from,
      to,
      text: paraText.slice(from, to),
      ...(rubyEl?.dataset.nodeId
        ? { rubyNodeId: rubyEl.dataset.nodeId, rubyText: rubyEl.dataset.wordRubyText ?? "" }
        : {}),
      ...(tableEl?.dataset.nodeId ? { tableId: tableEl.dataset.nodeId } : {}),
      ...(cellEl?.dataset.nodeId ? { cellId: cellEl.dataset.nodeId } : {}),
      sectionRootId: currentSection(),
    };
  };
  const parityControls = createWordParityControls(shadow, stage, session, readParitySelection, {
    ...(options.onUpdateFields ? { onUpdateFields: options.onUpdateFields } : {}),
    focusNode: (nodeId) => {
      const node = root?.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
      if (node && root && frame) {
        root.focus();
        node.scrollIntoView({ block: "center" });
        select(...caretAt(node, 0, projection.ignored));
        savedSelection = bookmark(root, projection.ignored);
        notifyFormat();
      }
    },
    onError: report,
  });
  const academicControls = createWordAcademicControls(shadow, stage, session, readParitySelection, {
    ...(options.onUpdateFields ? { onUpdateFields: options.onUpdateFields } : {}),
    onError: report,
  });
  const templateControls = createWordTemplateControls(shadow, stage, session, readParitySelection, {
    ...(options.onUpdateFields ? { onUpdateFields: options.onUpdateFields } : {}),
    ...(options.onImportTemplateFile ? { onImportTemplateFile: options.onImportTemplateFile } : {}),
    onError: report,
  });
  const drawTable = createWordDrawTableController(session, {
    onModeChange: () => notifyFormat(),
    onError: report,
  });
  const multiSelection = new WordMultiSelection();
  let shortcutCopiedFormat:
    | { run: Record<string, string>; paragraph: Record<string, string> }
    | undefined;
  interface LivePreviewTextWrap {
    readonly originalText: Text;
    readonly originalData: string;
    readonly wrapper: HTMLSpanElement;
    readonly leadingText: Text | undefined;
    readonly trailingText: Text | undefined;
  }
  let livePreviewStyle: HTMLStyleElement | undefined;
  let livePreviewScope: "run" | "paragraph" | "theme" | undefined;
  let livePreviewMeasurementPaused = false;
  let livePreviewWraps: LivePreviewTextWrap[] = [];
  let livePreviewOriginalSelection:
    | {
        readonly anchorNode: Node;
        readonly anchorOffset: number;
        readonly focusNode: Node;
        readonly focusOffset: number;
      }
    | undefined;
  let livePreviewSavedBookmark: SelectionBookmark | undefined;
  let livePreviewSuppressSelectionChange = false;
  let livePreviewFontTimer: number | undefined;
  let livePreviewFontGeneration = 0;
  let tabStopDialog: ReturnType<typeof createOfficeDialog> | undefined;
  let tabStopController: AbortController | undefined;

  const suppressPreviewSelectionEvent = (): void => {
    livePreviewSuppressSelectionChange = true;
    const view = frame?.defaultView ?? document.defaultView;
    if (view) {
      view.setTimeout(() => {
        livePreviewSuppressSelectionChange = false;
      }, 0);
    } else {
      livePreviewSuppressSelectionChange = false;
    }
  };
  const unwrapLivePreviewRuns = (): void => {
    if (!livePreviewWraps.length) {
      livePreviewOriginalSelection = undefined;
      livePreviewSavedBookmark = undefined;
      return;
    }
    const wraps = livePreviewWraps;
    livePreviewWraps = [];
    const origSel = livePreviewOriginalSelection;
    const origBookmark = livePreviewSavedBookmark;
    livePreviewOriginalSelection = undefined;
    livePreviewSavedBookmark = undefined;
    livePreviewSuppressSelectionChange = true;
    for (let i = wraps.length - 1; i >= 0; i--) {
      const item = wraps[i]!;
      if (item.wrapper.parentNode) {
        item.wrapper.parentNode.insertBefore(item.originalText, item.wrapper);
        item.wrapper.remove();
      }
      item.leadingText?.remove();
      item.trailingText?.remove();
      if (item.originalText.data !== item.originalData) {
        item.originalText.data = item.originalData;
      }
    }
    if (frame && root) {
      const sel = frame.getSelection();
      if (
        sel &&
        origSel &&
        origSel.anchorNode.isConnected &&
        origSel.focusNode.isConnected &&
        root.contains(origSel.anchorNode) &&
        root.contains(origSel.focusNode)
      ) {
        try {
          sel.setBaseAndExtent(
            origSel.anchorNode,
            origSel.anchorOffset,
            origSel.focusNode,
            origSel.focusOffset,
          );
        } catch {
          restoreBookmark(root, origBookmark, projection.ignored);
        }
      } else if (origBookmark) {
        restoreBookmark(root, origBookmark, projection.ignored);
      }
    }
    suppressPreviewSelectionEvent();
  };
  const ensureLivePreviewRunWraps = (): boolean => {
    if (livePreviewWraps.length > 0) return true;
    if (!frame || !root) return false;
    let range = selectedRange();
    if (!range && savedSelection) {
      livePreviewSuppressSelectionChange = true;
      restoreBookmark(root, savedSelection, projection.ignored);
      suppressPreviewSelectionEvent();
      range = selectedRange();
    }
    if (!range || range.collapsed) return false;
    const slices: { text: Text; from: number; to: number }[] = [];
    const collect = (node: Node): void => {
      if (node.nodeType !== 3) return;
      const text = node as Text;
      const parentEl = text.parentElement;
      if (
        !text.data.length ||
        !parentEl ||
        parentEl.matches("table,thead,tbody,tfoot,tr,colgroup,ul,ol") ||
        !root!.contains(text) ||
        projection.ignored(text) ||
        !range!.intersectsNode(text)
      )
        return;
      const from = range!.startContainer === text ? range!.startOffset : 0;
      const to = range!.endContainer === text ? range!.endOffset : text.data.length;
      if (from < to) slices.push({ text, from, to });
    };
    const common = range.commonAncestorContainer;
    if (common.nodeType === 3) {
      collect(common);
    } else {
      const walker = frame.createTreeWalker(common, 4);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) collect(node);
    }
    if (!slices.length) return false;
    const sel = frame.getSelection();
    const isBackward = Boolean(
      sel?.anchorNode &&
        (sel.anchorNode !== range.startContainer || sel.anchorOffset !== range.startOffset),
    );
    livePreviewOriginalSelection =
      sel?.anchorNode && sel.focusNode
        ? {
            anchorNode: sel.anchorNode,
            anchorOffset: sel.anchorOffset,
            focusNode: sel.focusNode,
            focusOffset: sel.focusOffset,
          }
        : undefined;
    livePreviewSavedBookmark = bookmark(root, projection.ignored) ?? savedSelection;
    livePreviewSuppressSelectionChange = true;
    for (const { text, from, to } of slices) {
      const parent = text.parentNode;
      if (!parent) continue;
      const originalData = text.data;
      const wrapper = frame.createElement("span");
      wrapper.setAttribute("data-sdk-live-preview-run", "true");
      projection.markWrapper(wrapper);
      parent.insertBefore(wrapper, text);
      let leadingText: Text | undefined;
      let trailingText: Text | undefined;
      if (from > 0) {
        leadingText = frame.createTextNode(originalData.slice(0, from));
        parent.insertBefore(leadingText, wrapper);
      }
      if (to < originalData.length) {
        trailingText = frame.createTextNode(originalData.slice(to));
        parent.insertBefore(trailingText, wrapper.nextSibling);
      }
      if (from > 0 || to < originalData.length) text.data = originalData.slice(from, to);
      wrapper.append(text);
      livePreviewWraps.push({ originalText: text, originalData, wrapper, leadingText, trailingText });
    }
    if (sel && livePreviewWraps.length) {
      const first = livePreviewWraps[0]!.originalText;
      const last = livePreviewWraps.at(-1)!.originalText;
      try {
        if (isBackward) sel.setBaseAndExtent(last, last.data.length, first, 0);
        else sel.setBaseAndExtent(first, 0, last, last.data.length);
      } catch {
        /* Keep visual preview even if selection endpoints cannot be set. */
      }
    }
    suppressPreviewSelectionEvent();
    return livePreviewWraps.length > 0;
  };
  const clearLivePreview = (): void => {
    livePreviewFontGeneration++;
    if (livePreviewFontTimer !== undefined) {
      document.defaultView?.clearTimeout(livePreviewFontTimer);
      livePreviewFontTimer = undefined;
    }
    livePreviewStyle?.remove();
    livePreviewStyle = undefined;
    livePreviewScope = undefined;
    unwrapLivePreviewRuns();
    if (livePreviewMeasurementPaused) {
      livePreviewMeasurementPaused = false;
      if (!pendingLocalHeights.size && reflowTimer === undefined) preview.pauseMeasurement?.(false);
    }
  };
  const applyLivePreview = (
    properties: Readonly<Record<string, string>> | null,
    scope: "run" | "paragraph" | "theme" = "run",
    themeColors?: Readonly<Record<string, string | undefined>>,
  ): void => {
    if (!frame || !root || !properties) {
      clearLivePreview();
      return;
    }
    if (livePreviewScope && livePreviewScope !== scope) {
      clearLivePreview();
    }
    livePreviewFontGeneration++;
    if (livePreviewFontTimer !== undefined) {
      document.defaultView?.clearTimeout(livePreviewFontTimer);
      livePreviewFontTimer = undefined;
    }
    const effectiveProperties: Record<string, string> = { ...properties };
    if (effectiveProperties["font-family"] && options.wordWebFonts?.length) {
      const resolved = resolveWordWebFontPreview(
        options.wordWebFonts,
        effectiveProperties["font-family"],
      );
      effectiveProperties["font-family"] = resolved.stack;
      for (const role of ["ascii", "hAnsi", "eastAsia", "cs"]) {
        if (effectiveProperties["--word-font-" + role] !== undefined) {
          effectiveProperties["--word-font-" + role] = resolved.stack;
        }
      }
      if (resolved.faces.length && hasUnloadedWordWebFonts(frame, resolved.faces)) {
        const expectedGen = livePreviewFontGeneration;
        const targetFrame = frame;
        const facesToLoad = resolved.faces;
        livePreviewFontTimer = document.defaultView?.setTimeout(() => {
          livePreviewFontTimer = undefined;
          if (disposed || expectedGen !== livePreviewFontGeneration) return;
          void loadWordWebFonts(targetFrame, facesToLoad).catch(() => {});
        }, 50);
      }
    }
    const rules: string[] = [];
    if (scope === "theme") {
      if (themeColors) {
        const aliases: Record<string, string> = { dk1: "tx1", lt1: "bg1", dk2: "tx2", lt2: "bg2" };
        const vars = Object.entries(themeColors)
          .filter((entry): entry is [string, string] => Boolean(entry[1]))
          .flatMap(([k, hex]) => {
            const val = "#" + hex.replace(/^#/, "");
            return [
              `--office-theme-${k}:${val}!important`,
              ...(aliases[k] ? [`--office-theme-${aliases[k]}:${val}!important`] : []),
            ];
          });
        if (vars.length) rules.push(`[data-office-kind="document"]{${vars.join(";")}}`);
      }
      const decls = Object.entries(effectiveProperties)
        .map(([k, v]) => `${k}:${v}!important`)
        .join(";");
      if (decls) rules.push(`h1,h2,h3,p{${decls}}`);
    } else if (scope === "run" && !multiSelection.size) {
      if (!ensureLivePreviewRunWraps()) {
        clearLivePreview();
        return;
      }
      const declsList = Object.entries(effectiveProperties).map(([k, v]) => `${k}:${v}!important`);
      if (effectiveProperties["font-size"] && !effectiveProperties["line-height"]) {
        declsList.push("line-height:normal!important");
      }
      if (declsList.length) {
        rules.push(`[data-sdk-live-preview-run],[data-sdk-live-preview-run] *{${declsList.join(";")}}`);
      }
    } else {
      const activeParas = selectedParagraphs(false)
        .map((p) => p.dataset.nodeId)
        .filter((id): id is string => Boolean(id));
      const fallbackId = !activeParas.length && savedSelection?.anchor.nodeId
        ? root
            .querySelector<HTMLElement>(`[data-node-id="${CSS.escape(savedSelection.anchor.nodeId)}"]`)
            ?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li")?.dataset.nodeId
        : undefined;
      const targetIds = multiSelection.size
        ? [...new Set(multiSelection.ranges().map((r) => r.nodeId))]
        : activeParas.length
          ? activeParas
          : fallbackId
            ? [fallbackId]
            : [];
      const decls = Object.entries(effectiveProperties)
        .map(([k, v]) => `${k}:${v}!important`)
        .join(";");
      if (decls && targetIds.length) {
        const selector = targetIds
          .map((id) => `[data-node-id="${CSS.escape(id)}"],[data-node-id="${CSS.escape(id)}"] *`)
          .join(",");
        rules.push(`${selector}{${decls}}`);
      }
    }
    if (!rules.length) {
      clearLivePreview();
      return;
    }
    if (!livePreviewMeasurementPaused) {
      livePreviewMeasurementPaused = true;
      preview.pauseMeasurement?.(true);
    }
    if (!livePreviewStyle || !livePreviewStyle.isConnected) {
      const style = frame.createElement("style");
      style.dataset.sdkLivePreview = "true";
      frame.head.append(style);
      livePreviewStyle = style;
    }
    livePreviewScope = scope;
    livePreviewStyle.textContent = rules.join("\n");
  };

  const openTabStopsDialog = (): void => {
    tabStopController?.abort();
    tabStopDialog?.close();
    tabStopDialog?.dialog.remove();
    const para = selectedParagraphs()[0];
    if (!para?.dataset.nodeId) throw new DocumentError("InvalidOperation", "请先选择正文段落。");
    const paraId = para.dataset.nodeId;
    const existing = session
      .snapshot()
      .metadata.word?.tabs.find((t) => t.paragraphNodeId === paraId);
    const stops: {
      position: number;
      alignment: "left" | "center" | "right" | "decimal" | "clear";
      leader: "none" | "dot" | "hyphen" | "underscore" | "heavy" | "middleDot";
    }[] = existing ? existing.stops.map((s) => ({ ...s })) : [];
    let defaultInterval = existing?.defaultInterval ?? 36;
    tabStopController = new AbortController();
    const signal = tabStopController.signal;
    const ui = createOfficeDialog(document, "制表位");
    ui.dialog.style.width = "460px";
    ui.content.style.minHeight = "0";
    tabStopDialog = ui;
    shadow.insertBefore(ui.dialog, stage);
    const closeTabs = () => {
      tabStopController?.abort();
      tabStopDialog?.close();
      tabStopDialog?.dialog.remove();
      tabStopDialog = undefined;
    };
    ui.dialog.addEventListener("cancel", (e) => { e.preventDefault(); closeTabs(); }, { signal });
    const stack = document.createElement("div");
    stack.className = "dialog-stack";
    ui.content.append(stack);

    const defLabel = document.createElement("label");
    defLabel.textContent = "默认制表位（磅）";
    const defInput = document.createElement("input");
    defInput.type = "number";
    defInput.min = "6";
    defInput.max = "400";
    defInput.value = String(defaultInterval);
    defInput.setAttribute("aria-label", "默认制表位（磅）");
    defLabel.append(defInput);

    const posLabel = document.createElement("label");
    posLabel.textContent = "制表位位置（磅）";
    const posInput = document.createElement("input");
    posInput.type = "number";
    posInput.min = "0";
    posInput.max = "1000";
    posInput.value = "144";
    posInput.setAttribute("aria-label", "制表位位置（磅）");
    posLabel.append(posInput);

    const alignLabel = document.createElement("label");
    alignLabel.textContent = "对齐方式";
    const alignSel = document.createElement("select");
    alignSel.setAttribute("aria-label", "制表位对齐方式");
    for (const [v, t] of [["left", "左对齐"], ["center", "居中"], ["right", "右对齐"], ["decimal", "小数点对齐"]] as const) {
      const o = document.createElement("option");
      o.value = v;
      o.textContent = t;
      alignSel.append(o);
    }
    alignLabel.append(alignSel);

    const leaderLabel = document.createElement("label");
    leaderLabel.textContent = "前导符";
    const leaderSel = document.createElement("select");
    leaderSel.setAttribute("aria-label", "制表位前导符");
    for (const [v, t] of [["none", "无"], ["dot", "…… (点)"], ["hyphen", "---- (短线)"], ["underscore", "____ (下划线)"]] as const) {
      const o = document.createElement("option");
      o.value = v;
      o.textContent = t;
      leaderSel.append(o);
    }
    leaderLabel.append(leaderSel);

    const listEl = document.createElement("div");
    listEl.style.cssText = "border:1px solid #d5dce6;border-radius:4px;padding:6px;min-height:60px;max-height:120px;overflow:auto;display:flex;flex-direction:column;gap:4px";
    const renderStops = () => {
      listEl.replaceChildren();
      if (!stops.length) {
        listEl.textContent = "（暂无自定义制表位）";
        return;
      }
      stops.sort((a, b) => a.position - b.position);
      stops.forEach((s, idx) => {
        const row = document.createElement("div");
        row.style.cssText = "display:flex;align-items:center;justify-content:space-between;font-size:12px";
        row.textContent = `${s.position} pt — ${s.alignment} (${s.leader})`;
        const rm = document.createElement("button");
        rm.type = "button";
        rm.textContent = "清除";
        rm.style.cssText = "font-size:11px;padding:2px 6px";
        rm.addEventListener("click", () => {
          stops.splice(idx, 1);
          renderStops();
        }, { signal });
        row.append(rm);
        listEl.append(row);
      });
    };
    renderStops();

    const addStopBtn = document.createElement("button");
    addStopBtn.type = "button";
    addStopBtn.textContent = "设置制表位";
    addStopBtn.addEventListener("click", () => {
      const pos = Number(posInput.value);
      if (!Number.isFinite(pos) || pos < 0) return;
      const existingIdx = stops.findIndex((s) => Math.abs(s.position - pos) < 0.01);
      const next = {
        position: pos,
        alignment: alignSel.value as (typeof stops)[number]["alignment"],
        leader: leaderSel.value as (typeof stops)[number]["leader"],
      };
      if (existingIdx >= 0) stops[existingIdx] = next;
      else stops.push(next);
      renderStops();
    }, { signal });

    const clearAllBtn = document.createElement("button");
    clearAllBtn.type = "button";
    clearAllBtn.textContent = "全部清除";
    clearAllBtn.addEventListener("click", () => {
      stops.length = 0;
      renderStops();
    }, { signal });

    const btnRow = document.createElement("div");
    btnRow.style.cssText = "display:flex;gap:8px";
    btnRow.append(addStopBtn, clearAllBtn);

    const grid = document.createElement("div");
    grid.className = "dialog-options";
    grid.append(defLabel, posLabel, alignLabel, leaderLabel);
    stack.append(grid, btnRow, listEl);

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.textContent = "取消";
    cancel.addEventListener("click", closeTabs, { signal });
    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "primary";
    ok.textContent = "确定";
    ok.addEventListener("click", () => {
      try {
        defaultInterval = Math.max(6, Number(defInput.value) || 36);
        const snap = session.snapshot();
        session.commit(
          session.prepare({
            protocolVersion: 1,
            documentId: snap.manifest.documentId,
            baseRevision: snap.manifest.revision,
            operations: [
              {
                op: "setWordTabs",
                nodeId: paraId,
                defaultInterval,
                stops,
              },
            ],
          }),
        );
        closeTabs();
      } catch (err) {
        ui.error(err);
        report(err);
      }
    }, { signal });
    ui.footer.append(cancel, ok);
    ui.show();
  };
  const drawingControls = createWordDrawingControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      if (!range || !paragraph) return;
      return {
        paragraphId: paragraph.dataset.nodeId!,
        offset: offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored),
      };
    },
    editStory,
    report,
    notifyFormat,
  );
  const referenceControls = createWordReferenceControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      if (!range || !paragraph) return;
      return {
        paragraphId: paragraph.dataset.nodeId!,
        offset: offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored),
      };
    },
    editStory,
    report,
  );
  const chartControls = createWordChartControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      if (!range || !paragraph) return;
      return {
        paragraphId: paragraph.dataset.nodeId!,
        offset: offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored),
      };
    },
    report,
  );
  const controlControls = createWordControlControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      if (!range || !paragraph) return;
      return {
        paragraphId: paragraph.dataset.nodeId!,
        offset: offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored),
      };
    },
    report,
  );
  const reviewControls = createWordReviewControls(
    shadow,
    stage,
    session,
    report,
    () => revisionDisplay,
    (mode) => {
      revisionDisplay = mode;
      refresh(savedSelection);
    },
    (nodeId) => {
      const node = root?.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
      if (node) node.scrollIntoView({ block: "center" });
    },
  );
  const mathControls = createWordMathControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      if (!range || !paragraph) return;
      return {
        paragraphId: paragraph.dataset.nodeId!,
        offset: offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored),
      };
    },
    report,
  );
  const linkControls = createWordLinkControls(
    shadow,
    stage,
    session,
    () => {
      const range = selectedRange(),
        paragraph = selectedParagraphs()[0];
      const last = selectedParagraphs().at(-1);
      if (!range || !paragraph || !last || !root) return;
      const from = paragraph.contains(range.startContainer)
          ? offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored)
          : 0,
        to = last.contains(range.endContainer)
          ? offsetAt(last, range.endContainer, range.endOffset, projection.ignored)
          : session.getNode(last.dataset.nodeId!)!.text.length,
        begin = offsetAt(root, range.startContainer, range.startOffset, projection.ignored),
        end = offsetAt(root, range.endContainer, range.endOffset, projection.ignored);
      return {
        paragraphId: paragraph.dataset.nodeId!,
        endNodeId: last.dataset.nodeId!,
        from,
        to,
        text: session.getNode(root.dataset.nodeId!)!.text.slice(begin, end),
      };
    },
    (nodeId) => {
      const node = root?.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
      if (node) {
        node.scrollIntoView({ block: "center" });
        const range = frame!.createRange();
        range.selectNode(node);
        range.collapse(true);
        root!.focus();
        frame!.getSelection()!.removeAllRanges();
        frame!.getSelection()!.addRange(range);
      }
    },
    report,
  );
  let cachedView:
    | {
        snapshot: ReturnType<typeof session.snapshot>;
        storyId: string | undefined;
        display: WordRevisionDisplay;
        model: ContentDocumentModel;
      }
    | undefined;
  const viewModel = () => {
    const snapshot = session.snapshot();
    if (
      activeStoryId &&
      !snapshot.metadata.word?.stories.some((story) => story.storyId === activeStoryId)
    )
      activeStoryId = undefined;
    if (
      cachedView?.snapshot === snapshot &&
      cachedView.storyId === activeStoryId &&
      cachedView.display === revisionDisplay
    )
      return cachedView.model;
    const source = wordStoryPreview(session, inPlaceStory(activeStoryId) ? undefined : activeStoryId),
      model = revisionDisplay === "original" ? wordReviewPreview(source) : source;
    cachedView = { snapshot, storyId: activeStoryId, display: revisionDisplay, model };
    return model;
  };
  function editStory(storyId?: string, point?: { x: number; y: number }): void {
    if (composing) throw new DocumentError("InvalidOperation", "请先完成当前输入法组合。");
    const leavingTextBox = !storyId && inPlaceStory(activeStoryId);
    const sameCanvas = (!activeStoryId || inPlaceStory(activeStoryId)) && (!storyId || inPlaceStory(storyId));
    activeStoryId = storyId;
    savedSelection = undefined;
    if (sameCanvas && frame && root) {
      root.contentEditable = "false";
      root.removeAttribute("data-office-editor"); root.removeAttribute("role");
      viewControls.abort(); viewControls = new AbortController();
      root = rootElement(frame);
      projection = new SourceProjection();
      activate(rootElement(sourceDocument()));
      root.focus({ preventScroll: true });
      let range = point ? frame.caretRangeFromPoint?.(point.x, point.y) : undefined;
      const caret = !range && point ? frame.caretPositionFromPoint?.(point.x, point.y) : undefined;
      if (caret) {
        range = frame.createRange();
        range.setStart(caret.offsetNode, caret.offset);
        range.collapse(true);
      }
      if (range && root.contains(range.startContainer)) {
        frame.getSelection()!.removeAllRanges(); frame.getSelection()!.addRange(range);
      } else if (leavingTextBox) frame.getSelection()!.removeAllRanges();
      else select(...caretAt(root, 0, projection.ignored));
      savedSelection = bookmark(root, projection.ignored);
      notifyFormat();
      return;
    }
    refresh();
  }
  const sourceDocument = (): Document =>
    new DOMParser().parseFromString(session.snapshot().html, "text/html");
  const rootElement = (source: Document): HTMLElement => {
    if (source === frame && inPlaceStory(activeStoryId)) {
      const instances = [...source.querySelectorAll<HTMLElement>('[data-sdk-word-text-story="' + CSS.escape(activeStoryId!) + '"]')];
      const visible = instances.find(node => node.getClientRects().length && source.defaultView!.getComputedStyle(node).visibility === "visible");
      if (visible) return visible;
    }
    const main = session
      .snapshot()
      .metadata.word?.stories.find((story) =>
        activeStoryId ? story.storyId === activeStoryId : story.kind === "main",
      );
    const result = main
      ? source.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(main.rootNodeId) + '"]')
      : source.querySelector<HTMLElement>('body > [data-office-kind="document"]');
    if (!result) throw new DocumentError("InvalidDocument", "正文内容域不存在。");
    return result;
  };
  const selectedRange = (): Range | undefined => {
    const selection = frame?.getSelection();
    if (!selection?.rangeCount || !root) return;
    const range = selection.getRangeAt(0);
    return root.contains(range.startContainer) && root.contains(range.endContainer)
      ? range.cloneRange()
      : undefined;
  };
  function formatState(): TextFormatState {
    const snap = session.snapshot();
    const word = snap.metadata.word;
    const selected = drawingControls.selectedNodeIds(),
      drawing = word?.drawings?.find(item => selected.includes(item.nodeId) ||
        !!activeStoryId && "textStoryId" in item && item.textStoryId === activeStoryId);
    if (!root || composing || disposed) return { enabled: false };
    const range = selectedRange();
    const hadLivePreview = Boolean(livePreviewStyle && !livePreviewStyle.disabled);
    if (hadLivePreview && livePreviewStyle) livePreviewStyle.disabled = true;
    const base = readTextFormat(root, range, typingStyles, projection.ignored);
    if (hadLivePreview && livePreviewStyle) livePreviewStyle.disabled = false;
    const section = snap.metadata.sections?.find((s) => s.rootNodeId === currentSection()) ?? snap.metadata.sections?.[0];
    const secSetup = section?.pageSetup ?? snap.metadata.pageSetup;
    const focusEl = range
      ? range.startContainer.nodeType === 1
        ? (range.startContainer as Element)
        : range.startContainer.parentElement
      : undefined;
    const tableEl = focusEl?.closest<HTMLElement>("table");
    const tableMeta = tableEl?.dataset.nodeId
      ? word?.tables.find((t) => t.nodeId === tableEl.dataset.nodeId)
      : undefined;
    const lookMask = tableMeta?.lookMask ?? 0x04a0;
    const rubyActive = Boolean(focusEl?.closest('[data-word-ruby="true"]'));
    const dropCapRaw = base.paragraphProperties?.["--word-drop-cap"];
    const outlineRaw = base.paragraphProperties?.["--doffi-outline-level"];
    return {
      ...base,
      editingText: true,
      editingInPlace: !!root.dataset.sdkWordTextStory,
      ...(drawing ? { drawingKind: drawing.kind, drawingCount: selected.length || 1 } : {}),
      storyKind:
        word?.stories.find((story) =>
          activeStoryId ? story.storyId === activeStoryId : story.kind === "main",
        )?.kind ?? "main",
      wordState: {
        trackChanges: Boolean(word?.trackChanges),
        reviewDisplay: revisionDisplay,
        ...(word?.protection ? { protectionEdit: word.protection.edit, protectionEnforced: word.protection.enforcement } : {}),
        automaticHyphenation: Boolean(word?.automaticHyphenation),
        ...(section?.lineNumbers ? { lineNumbersRestart: section.lineNumbers.restart ?? "newPage" } : {}),
        ...(word?.pageBackground?.color ? { pageBackgroundColor: "#" + word.pageBackground.color } : {}),
        ...(word?.theme?.name ? { themeName: word.theme.name } : {}),
        differentFirstPage: Boolean(section?.differentFirstPage),
        evenAndOddHeaders: Boolean(word?.evenAndOddHeaders),
        ...(dropCapRaw === "drop" || dropCapRaw === "margin" ? { dropCap: dropCapRaw } : {}),
        rubyActive,
        outlineLevel: outlineRaw !== undefined && outlineRaw !== "" ? Number(outlineRaw) : null,
        bibliographyStyle: word?.bibliography?.style ?? "APA",
        tableToolMode: drawTable.mode(),
        multiRangeCount: multiSelection.size,
        ...(word?.theme?.majorLatin ? { themeMajorLatin: word.theme.majorLatin } : {}),
        ...(word?.theme?.minorLatin ? { themeMinorLatin: word.theme.minorLatin } : {}),
        ...(word?.theme?.majorEastAsia ? { themeMajorEastAsia: word.theme.majorEastAsia } : {}),
        ...(word?.theme?.minorEastAsia ? { themeMinorEastAsia: word.theme.minorEastAsia } : {}),
        ...(word?.template?.name ? { templateName: word.template.name } : {}),
        ...(secSetup ? { pageOrientation: secSetup.width > secSetup.height ? "landscape" : "portrait" } : {}),
        columnCount: section?.columns?.count ?? 1,
        ...(tableMeta
          ? {
              tableFirstRow: Boolean(lookMask & 0x0020),
              tableLastRow: Boolean(lookMask & 0x0040),
              tableFirstCol: Boolean(lookMask & 0x0080),
              tableLastCol: Boolean(lookMask & 0x0100),
              tableBandedRows: !(lookMask & 0x0200),
              tableBandedCols: !(lookMask & 0x0400),
            }
          : {}),
      },
    };
  }
  let lastFormatState = "";
  function notifyFormat(): void {
    if (disposed) return;
    const state = formatState(),
      key = JSON.stringify(state);
    if (key === lastFormatState) return;
    lastFormatState = key;
    try {
      options.onFormatStateChange?.(state);
    } catch {
      /* Host UI only. */
    }
  }
  function toggle(property: "bold" | "italic" | "underline"): void {
    const state = formatState(),
      active = state[property] === true;
    if (property === "underline") {
      format(
        "text-decoration",
        [!active ? "underline" : "", state.strikethrough ? "line-through" : ""]
          .filter(Boolean)
          .join(" ") || "none",
      );
      notifyFormat();
      return;
    }
    format(
      property === "bold"
        ? "font-weight"
        : property === "italic"
          ? "font-style"
          : "text-decoration",
      property === "bold"
        ? active
          ? "400"
          : "700"
        : property === "italic"
          ? active
            ? "normal"
            : "italic"
          : active
            ? "none"
            : "underline",
    );
    notifyFormat();
  }
  const select = (node: Node, offset: number): void => {
    const range = frame!.createRange();
    range.setStart(node, offset);
    range.collapse(true);
    const selection = frame!.getSelection()!;
    selection.removeAllRanges();
    selection.addRange(range);
  };
  function currentSource(): PreviewSource {
    const existing = preview.source();
    if (existing) {
      if (sourceDirty) {
        existing.reindex();
        sourceDirty = false;
      }
      return existing;
    }
    return new PreviewSource(frame!, viewModel());
  }
  const localPatchExcludeSelector =
    ".sdk-number-marker,.sdk-word-run-decoration,ins,del,img,svg,canvas,[data-word-drawing],[data-word-field],[data-word-field-end],[data-word-equation],[data-word-note-reference],[data-word-tab],[data-word-ruby],[data-word-content-control],[data-word-native-object],[data-word-bookmark],[data-word-move-range],[data-doffi-asset],[data-asset-path]";
  const runDecorationHtmlPattern =
    /--word-(?:dstrike|run-border|underline-style|text-|ea-|fit-text|opentype-|run-native-|drop-cap)/;
  function tryPatchSingleParagraph(
    block: HTMLElement,
    nextSnapshot: ContentDocumentSnapshot,
    restoreSelectionBookmark?: SelectionBookmark,
  ): boolean {
    if (
      !root ||
      !frame ||
      !block.isConnected ||
      !preview.reflow ||
      !preview.composeParagraph ||
      activeStoryId ||
      revisionDisplay !== "all" ||
      showMarks ||
      block.classList.contains("sdk-word-run-decoration") ||
      block.closest(
        "del,ins,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-content-control],[data-word-native-object]",
      ) ||
      block.querySelector(localPatchExcludeSelector)
    )
      return false;
    const blockId = block.dataset.nodeId;
    const nextNode = blockId ? session.getNode(blockId) : undefined;
    if (!nextNode || runDecorationHtmlPattern.test(nextNode.html)) return false;
    const parsed = new DOMParser()
      .parseFromString(nextNode.html, "text/html")
      .body.firstElementChild as HTMLElement | null;
    if (
      !parsed ||
      parsed.localName !== block.localName ||
      parsed.querySelector(localPatchExcludeSelector)
    )
      return false;
    const authoredBefore = projection.shell(block);
    if (
      !authoredBefore ||
      authoredBefore.localName !== parsed.localName ||
      authoredBefore.attributes.length !== parsed.attributes.length
    )
      return false;
    for (const attr of Array.from(parsed.attributes)) {
      if (authoredBefore.getAttribute(attr.name) !== attr.value) return false;
    }
    const hadGap = Boolean(block.querySelector(".sdk-page-gap"));
    const beforeHeight = pendingLocalHeights.get(block) ?? block.getBoundingClientRect().height;
    const imported = frame.importNode(parsed, true) as HTMLElement;
    block.replaceChildren(...imported.childNodes);
    preview.composeParagraph(block, parsed, viewModel());
    projection.capture(block, parsed);
    if (restoreSelectionBookmark) restoreBookmark(root, restoreSelectionBookmark, projection.ignored);
    savedSelection = bookmark(root, projection.ignored);
    sourceDirty = true;
    pendingParagraphPatch = true;
    renderedSnapshot = nextSnapshot;
    revision = nextSnapshot.manifest.revision;
    error.hidden = true;
    scheduleReflow(block, hadGap ? -1 : beforeHeight);
    notifyFormat();
    return true;
  }
  function refresh(selection = savedSelection, focus = true): void {
    if (!root || !frame || disposed) return;
    clearLivePreview();
    clearLocalReflowState();
    const renderedModel = viewModel();
    const source = rootElement(sourceDocument());
    viewControls.abort();
    viewControls = new AbortController();
    try {
      preview.update(renderedModel);
      root = rootElement(frame);
      projection = new SourceProjection();
      activate(source);
      renderedSnapshot = renderedModel.snapshot();
      revision = renderedSnapshot.manifest.revision;
      sourceDirty = false;
      proofs = [];
      pending = undefined;
      typingStyles.clear();
      typingAnchor = undefined;
      compositionInsertion = undefined;
      wholeStoryReplacement = false;
    } catch (reason) {
      root.contentEditable = "false";
      report(reason);
      return;
    }
    const active = document.activeElement;
    if (focus) root.focus({ preventScroll: true });
    restoreBookmark(root, selection, projection.ignored);
    if (!focus && active instanceof HTMLElement) active.focus({ preventScroll: true });
    savedSelection = bookmark(root, projection.ignored);
    notifyFormat();
  }
  const pendingLocalHeights = new Map<HTMLElement, number>();
  let pendingParagraphPatch = false;
  function clearLocalReflowState(): void {
    if (reflowTimer !== undefined) document.defaultView!.clearTimeout(reflowTimer);
    reflowTimer = undefined;
    pendingLocalHeights.clear();
    pendingParagraphPatch = false;
    delete element.dataset.layoutPending;
    if (!livePreviewMeasurementPaused) preview.pauseMeasurement?.(false);
  }
  function flushLayout(forceFull = false): void {
    if (composing || !root || !frame || disposed) return;
    if (reflowTimer === undefined && !pendingParagraphPatch && !pendingLocalHeights.size) return;
    const needsFull = forceFull && pendingParagraphPatch;
    let heightChanged = false;
    for (const [paragraph, beforeHeight] of pendingLocalHeights) {
      if (
        !paragraph.isConnected ||
        paragraph.querySelector(".sdk-page-gap") ||
        Math.abs(paragraph.getBoundingClientRect().height - beforeHeight) >= 0.5
      ) {
        heightChanged = true;
        break;
      }
    }
    const hadPending = reflowTimer !== undefined || pendingLocalHeights.size > 0 || pendingParagraphPatch;
    if (needsFull) {
      clearLocalReflowState();
      refresh(bookmark(root, projection.ignored));
      return;
    }
    const keepPatchFlag = pendingParagraphPatch;
    clearLocalReflowState();
    if (!hadPending) return;
    if (keepPatchFlag) pendingParagraphPatch = true;
    if (!heightChanged && preview.syncTextModel) {
      preview.syncTextModel(viewModel());
      return;
    }
    if (preview.reflow) {
      preview.reflow(viewModel());
      sourceDirty = false;
      savedSelection = bookmark(root, projection.ignored);
      return;
    }
    refresh(bookmark(root, projection.ignored));
  }
  function scheduleReflow(paragraph?: HTMLElement, beforeHeight?: number): void {
    const host = document.defaultView!;
    if (paragraph && beforeHeight !== undefined && !pendingLocalHeights.has(paragraph)) {
      pendingLocalHeights.set(paragraph, beforeHeight);
    }
    preview.pauseMeasurement?.(true);
    element.dataset.layoutPending = "true";
    if (reflowTimer !== undefined) host.clearTimeout(reflowTimer);
    const delay = preview.layout().pages.length >= 16 ? 900 : 260;
    reflowTimer = host.setTimeout(() => {
      if (composing) scheduleReflow();
      else flushLayout(false);
    }, delay);
  }

  function localRange(range: Range) {
    if (!root || activeStoryId || revisionDisplay !== "all" || showMarks || typingStyles.size ||
      wordMetadata().word?.trackChanges) return;
    const node = range.startContainer;
    if (node.nodeType !== 3 || node !== range.endContainer || projection.ignored(node)) return;
    const leaf = node as Text, owner = leaf.parentElement?.closest<HTMLElement>("[data-node-id]");
    const paragraph = owner?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
    if (!owner || !paragraph || !paragraph.dataset.nodeId || paragraph.closest("del,ins,[data-word-drawing],[data-word-field]")) return;
    const source = session.getNode(owner.dataset.nodeId!);
    if (!source) return;
    if (source.childNodeIds.length) {
      if (!owner.matches("span,p,h1,h2,h3,h4,h5,h6,strong,em,u,s,sub,sup") ||
        owner.querySelector("del,ins,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-note-reference],[data-word-control],[data-word-native-object],[data-word-tab],[data-word-break],.sdk-page-gap,.sdk-number-marker"))
        return;
    }
    const annotations = session.snapshot().annotations;
    if (annotations.length) {
      const ids = new Set<string>([owner.dataset.nodeId!, paragraph.dataset.nodeId!]);
      if (source.childNodeIds.length) {
        for (const desc of owner.querySelectorAll<HTMLElement>("[data-node-id]")) {
          if (desc.dataset.nodeId) ids.add(desc.dataset.nodeId);
        }
      }
      for (let el = paragraph.parentElement; el && root.contains(el); el = el.parentElement) {
        if (el.dataset.nodeId) ids.add(el.dataset.nodeId);
      }
      for (const annotation of annotations) {
        const anchor = annotation.anchor;
        if (
          ("nodeId" in anchor && ids.has(anchor.nodeId)) ||
          (anchor.kind === "text-set" && anchor.ranges.some((item) => ids.has(item.nodeId)))
        )
          return;
      }
    }
    if (source.text !== sourceText(owner, projection.ignored)) return;
    const offset = offsetAt(owner, leaf, 0, projection.ignored);
    return { leaf, owner, paragraph, source, offset, from: range.startOffset, to: range.endOffset };
  }
  type LocalRange = NonNullable<ReturnType<typeof localRange>>;
  function commitLocalText(target: LocalRange, text: string, alreadyInView = false): boolean {
    const { leaf, owner, paragraph, source, offset, from, to } = target;
    if (!leaf.isConnected || !paragraph.isConnected || /[\r\n\t]/u.test(text)) return false;
    const rawScript = leaf.parentElement?.closest<HTMLElement>("[data-word-script]")?.dataset.wordScript;
    const script = rawScript ?? (leaf.parentElement?.closest<HTMLElement>("[data-word-run]") ? "ascii" : undefined);
    const scriptMismatch =
      (script === "ascii" || script === "eastAsia" || script === "hAnsi" || script === "cs") &&
      [...text].some((character) => wordScriptRole(character, script) !== script);
    const start = offset + from, end = offset + to;
    const expectedText = source.text.slice(start, end);
    if (expectedText === text) return false;
    const snapshot = session.snapshot();
    if (revision !== snapshot.manifest.revision || source.text !== session.getNode(source.nodeId)?.text)
      return false;
    let opNodeId = source.nodeId;
    let opStart = start;
    let opEnd = end;
    if (
      scriptMismatch &&
      from === to &&
      text.length > 0 &&
      (start === 0 || start === source.text.length) &&
      owner.tagName === "SPAN" &&
      owner.hasAttribute("data-word-script") &&
      !owner.hasAttribute("data-word-run") &&
      Object.entries(source.attributes).every(
        ([k, v]) =>
          k === "data-node-id" ||
          k === "data-word-script" ||
          (k === "style" && /^font-family\s*:\s*[^;]+;?\s*$/i.test(v.trim())),
      )
    ) {
      const parentOwner = owner.parentElement?.closest<HTMLElement>("[data-node-id]");
      const parentSource =
        parentOwner && parentOwner !== owner && paragraph.contains(parentOwner)
          ? session.getNode(parentOwner.dataset.nodeId!)
          : undefined;
      if (parentSource) {
        const parentRawScript = parentOwner!.closest<HTMLElement>("[data-word-script]")?.dataset.wordScript;
        const parentScript =
          parentRawScript ?? (parentOwner!.closest<HTMLElement>("[data-word-run]") ? "ascii" : undefined);
        if (
          (parentScript === "ascii" ||
            parentScript === "eastAsia" ||
            parentScript === "hAnsi" ||
            parentScript === "cs") &&
          [...text].every((character) => wordScriptRole(character, parentScript) === parentScript)
        ) {
          const parentViewText = sourceText(parentOwner!, projection.ignored);
          const expectedLen = parentSource.text.length + (alreadyInView ? text.length : 0);
          if (parentViewText.length === expectedLen) {
            const parentOffset = offsetAt(parentOwner!, leaf, from, projection.ignored);
            if (parentOffset >= 0 && parentOffset <= parentSource.text.length) {
              opNodeId = parentSource.nodeId;
              opStart = parentOffset;
              opEnd = parentOffset;
            }
          }
        }
      }
    }
    const beforeHeight = pendingLocalHeights.get(paragraph) ?? paragraph.getBoundingClientRect().height;
    const paragraphId = paragraph.dataset.nodeId!;
    let candidate: ReturnType<typeof session.prepare> | undefined;
    try {
      candidate = session.prepare({
        protocolVersion: 1, documentId: snapshot.manifest.documentId, baseRevision: revision,
        operations: [{ op: "replaceText", nodeId: opNodeId, from: opStart, to: opEnd, expectedText, text }],
      });
      const next = candidate.model.getNode(source.nodeId);
      // Fast same-script leaf / direct-text edit: zero DOM rebuild, O(1) text leaf update.
      if (!scriptMismatch && next && next.childNodeIds.length === source.childNodeIds.length && candidate.preview.metadata === snapshot.metadata) {
        committing = true;
        const result = session.commit(candidate);
        revision = result.revision;
        renderedSnapshot = session.snapshot();
        sourceDirty = true;
        if (!alreadyInView) leaf.replaceData(from, to - from, text);
        select(leaf, from + text.length);
        savedSelection = bookmark(root!, projection.ignored);
        error.hidden = true;
        scheduleReflow(paragraph, beforeHeight);
        return true;
      }
      // Fast mixed-script single-paragraph edit (e.g. typing Chinese inside an ASCII run
      // or mixed Chinese+digits): commit atomic replaceText and patch ONLY this paragraph
      // in place instead of tearing down and re-paginating the entire document.
      const prevMeta = snapshot.metadata, nextMeta = candidate.preview.metadata;
      const metaUnchanged =
        nextMeta === prevMeta ||
        ((nextMeta.sections?.length ?? 0) === (prevMeta.sections?.length ?? 0) &&
          (nextMeta.word?.tables.length ?? 0) === (prevMeta.word?.tables.length ?? 0) &&
          (nextMeta.word?.fields.length ?? 0) === (prevMeta.word?.fields.length ?? 0) &&
          (nextMeta.word?.revisions.length ?? 0) === (prevMeta.word?.revisions.length ?? 0));
      const nextParagraph = metaUnchanged ? candidate.model.getNode(paragraphId) : undefined;
      if (
        !nextParagraph ||
        paragraph.querySelector(
          '.sdk-number-marker,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-note-reference],[data-word-tab],[data-word-reset-text="true"],[data-word-current-format="true"],[data-word-run-overlay="true"],[data-word-ruby]',
        )
      ) {
        session.discard(candidate);
        return false;
      }
      const hadGap = Boolean(paragraph.querySelector(".sdk-page-gap"));
      const parsedParagraph = new DOMParser().parseFromString(nextParagraph.html, "text/html").body.firstElementChild as HTMLElement | null;
      if (!parsedParagraph) {
        session.discard(candidate);
        return false;
      }
      const paraOffsetBefore = offsetAt(paragraph, leaf, from, projection.ignored);
      committing = true;
      const result = session.commit(candidate);
      revision = result.revision;
      renderedSnapshot = session.snapshot();
      sourceDirty = true;
      const imported = frame!.importNode(parsedParagraph, true) as HTMLElement;
      paragraph.replaceChildren(...imported.childNodes);
      preview.composeParagraph?.(paragraph, parsedParagraph, viewModel());
      projection.capture(paragraph, parsedParagraph);
      const targetCaretOffset = paraOffsetBefore + text.length;
      const [caretNode, caretOff] = caretAt(paragraph, targetCaretOffset, projection.ignored);
      select(caretNode, caretOff);
      savedSelection = bookmark(root!, projection.ignored);
      error.hidden = true;
      pendingParagraphPatch = true;
      scheduleReflow(paragraph, hadGap ? -1 : beforeHeight);
      return true;
    } catch (reason) {
      if (candidate) {
        try { session.discard(candidate); } catch { /* The candidate may have been consumed. */ }
      }
      refresh();
      report(reason);
      return true;
    } finally {
      committing = false;
    }
  }
  const protectedLocalSelector =
    "ins,del,img,[data-word-field],[data-word-field-end],[data-word-content-control],[data-word-native-object],[data-word-drawing],[data-word-equation],[data-word-note-reference],[data-word-bookmark],[data-word-move-range]";
  function simpleLocalBlock(range: Range): HTMLElement | undefined {
    if (!root || activeStoryId || revisionDisplay !== "all" || showMarks || wordMetadata().word?.trackChanges) return;
    const startParent =
      range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement;
    const endParent =
      range.endContainer.nodeType === 1 ? (range.endContainer as Element) : range.endContainer.parentElement;
    const startBlock = startParent?.closest<HTMLElement>(blockSelector);
    const endBlock = endParent?.closest<HTMLElement>(blockSelector);
    if (!startBlock || startBlock !== endBlock || startBlock === root || !startBlock.matches("p,h1,h2,h3,h4,h5,h6")) return;
    const blockId = startBlock.dataset.nodeId;
    if (!blockId || !session.getNode(blockId)) return;
    if (startBlock.closest("del,ins,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-content-control],[data-word-native-object]"))
      return;
    if (startBlock.querySelector(protectedLocalSelector)) return;
    const ids = new Set<string>([blockId]);
    for (const desc of startBlock.querySelectorAll<HTMLElement>("[data-node-id]")) {
      if (desc.dataset.nodeId) ids.add(desc.dataset.nodeId);
    }
    const snapshot = session.snapshot();
    for (const annotation of snapshot.annotations) {
      const anchor = annotation.anchor;
      if (
        ("nodeId" in anchor && ids.has(anchor.nodeId)) ||
        (anchor.kind === "text-set" && anchor.ranges.some((item) => ids.has(item.nodeId)))
      )
        return;
    }
    const word = snapshot.metadata.word;
    if (word) {
      if (word.fields.some((f) => ids.has(f.nodeId) || (f.endNodeId !== undefined && ids.has(f.endNodeId)) || (f.resultNodeIds?.some((id) => ids.has(id)) ?? false))) return;
      if (word.revisions.some((r) => ids.has(r.nodeId))) return;
      if (word.bookmarks.some((b) => ids.has(b.startNodeId) || ids.has(b.endNodeId))) return;
      if (word.controls?.some((c) => ids.has(c.nodeId))) return;
    }
    return startBlock;
  }
  function filterNormalizedProofs(serialized: HTMLElement, edits: readonly ReconciledTextEdit[]): ReconciledTextEdit[] {
    const values = new Map<string, string>();
    for (const edit of edits) {
      const previous = values.get(edit.nodeId) ?? session.getNode(edit.nodeId)?.text;
      if (previous === undefined) continue;
      values.set(edit.nodeId, previous.slice(0, edit.from) + edit.text + previous.slice(edit.to));
    }
    const changed = new Set(
      [...values]
        .filter(([id, value]) => {
          const node =
            id === serialized.dataset.nodeId
              ? serialized
              : serialized.querySelector('[data-node-id="' + CSS.escape(id) + '"]');
          return node && sourceText(node, () => false) !== value;
        })
        .map(([id]) => id),
    );
    return edits.filter((edit) => !changed.has(edit.nodeId));
  }
  function commitLocalBlockReconcile(
    block: HTMLElement,
    step: InputStep,
    beforeHeight: number,
  ): boolean {
    if (!root || !frame || !block.isConnected) return false;
    const blockId = block.dataset.nodeId!;
    const snapshot = session.snapshot();
    if (revision !== snapshot.manifest.revision) return false;
    const hadGap = Boolean(block.querySelector(".sdk-page-gap"));
    const selected = frame.getSelection();
    const caretOffset =
      selected?.anchorNode && block.contains(selected.anchorNode)
        ? offsetAt(block, selected.anchorNode, selected.anchorOffset, projection.ignored)
        : sourceText(block, projection.ignored).length;
    const serialized = projection.serialize(block);
    const rawEdits = inputProofs(block, step, projection.ignored).filter((edit) => Boolean(session.getNode(edit.nodeId)));
    const textEdits = filterNormalizedProofs(serialized, rawEdits);
    let candidate: ReturnType<typeof session.prepare> | undefined;
    try {
      candidate = session.prepare({
        protocolVersion: 1,
        documentId: snapshot.manifest.documentId,
        baseRevision: revision,
        operations: [{ op: "reconcileFragment", nodeId: blockId, html: serialized.innerHTML, textEdits }],
      });
      const nextBlock = candidate.model.getNode(blockId);
      const parsed = nextBlock
        ? (new DOMParser().parseFromString(nextBlock.html, "text/html").body.firstElementChild as HTMLElement | null)
        : null;
      committing = true;
      const result = session.commit(candidate);
      revision = result.revision;
      error.hidden = true;
      compositionRevision = undefined;
      if (parsed && preview.reflow) {
        const imported = frame.importNode(parsed, true) as HTMLElement;
        block.replaceChildren(...imported.childNodes);
        preview.composeParagraph?.(block, parsed, viewModel());
        projection.capture(block, parsed);
        const [caretNode, caretOff] = caretAt(block, caretOffset, projection.ignored);
        select(caretNode, caretOff);
        savedSelection = bookmark(root, projection.ignored);
        renderedSnapshot = session.snapshot();
        sourceDirty = true;
        pendingParagraphPatch = true;
        scheduleReflow(block, hadGap ? -1 : beforeHeight);
      } else {
        refresh({ anchor: { nodeId: blockId, path: [], offset: caretOffset }, focus: { nodeId: blockId, path: [], offset: caretOffset } });
      }
      return true;
    } catch (reason) {
      if (candidate) {
        try { session.discard(candidate); } catch { /* The candidate may have been consumed. */ }
      }
      refresh();
      report(reason);
      return true;
    } finally {
      committing = false;
    }
  }
  function commitLocalBlockMutation(range: Range, action: () => void): boolean {
    if (!root || composing || disposed || proofs.length) return false;
    const block = simpleLocalBlock(range);
    if (!block) return false;
    const beforeHeight = pendingLocalHeights.get(block) ?? block.getBoundingClientRect().height;
    const step = inputStep(block, range, projection.ignored);
    try {
      action();
      return commitLocalBlockReconcile(block, step, beforeHeight);
    } catch (reason) {
      refresh();
      report(reason);
      return true;
    }
  }
  function commitLocalParagraphBreak(range: Range): boolean {
    if (!root || !frame || composing || disposed || proofs.length) return false;
    const block = simpleLocalBlock(range);
    if (!block) return false;
    // Empty list item exit modifies block's own attributes (numbering/margins), so use root flush.
    if (block.dataset.wordNumbering && !sourceText(block, projection.ignored).trim()) return false;
    const blockId = block.dataset.nodeId!;
    const snapshot = session.snapshot();
    if (revision !== snapshot.manifest.revision) return false;
    const baseNode = session.getNode(blockId);
    const parentNodeId = baseNode?.parentNodeId;
    if (!baseNode || !parentNodeId) return false;
    const hasNumbering = Boolean(block.dataset.wordNumbering);
    const beforeSerializedHtml = projection.serialize(block).innerHTML;
    const step = inputStep(block, range, projection.ignored);
    const beforeBlockLen = sourceText(block, projection.ignored).length;
    const moved: InputStep = { ...step, to: Math.max(step.to, beforeBlockLen) };
    let candidate: ReturnType<typeof session.prepare> | undefined;
    try {
      paragraphBreak(range);
      const next = block.nextElementSibling as HTMLElement | null;
      if (!next || next.dataset.nodeId) {
        refresh();
        return false;
      }
      const serializedBlock = projection.serialize(block);
      const serializedNext = projection.serialize(next);
      // Strip any cloned source node identities in the newly inserted paragraph so core allocates fresh IDs.
      serializedNext.removeAttribute("data-node-id");
      for (const el of serializedNext.querySelectorAll("[data-node-id]")) el.removeAttribute("data-node-id");
      const sampleRun = serializedBlock.querySelector('[data-word-run="true"]');
      if (sampleRun && !serializedNext.querySelector("[data-word-run]")) {
        const wrapper = document.createElement("span");
        for (const name of ["data-word-run", "class", "style"]) {
          const attribute = sampleRun.getAttribute(name);
          if (attribute) wrapper.setAttribute(name, attribute);
        }
        const word = snapshot.metadata.word;
        const style = word?.styles.find((item) => item.styleId === serializedBlock.getAttribute("data-word-style"));
        const following = word?.styles.find((item) => item.styleId === style?.nextStyleId && item.kind === "paragraph");
        if (following) {
          if (style?.runCssClass) wrapper.classList.remove(style.runCssClass);
          if (following.runCssClass) wrapper.classList.add(following.runCssClass);
        }
        wrapper.append(...serializedNext.childNodes);
        serializedNext.append(wrapper);
      }
      const blockChanged = serializedBlock.innerHTML !== beforeSerializedHtml;
      const operations: DocumentOperation[] = [];
      if (blockChanged) {
        const rawEdits = inputProofs(block, moved, projection.ignored).filter((edit) => Boolean(session.getNode(edit.nodeId)));
        const textEdits = filterNormalizedProofs(serializedBlock, rawEdits);
        operations.push({ op: "reconcileFragment", nodeId: blockId, html: serializedBlock.innerHTML, textEdits });
      }
      operations.push({ op: "insertFragment", nodeId: blockId, position: "after", html: serializedNext.outerHTML });
      candidate = session.prepare({
        protocolVersion: 1,
        documentId: snapshot.manifest.documentId,
        baseRevision: revision,
        operations,
      });
      const parentAfter = candidate.model.getNode(parentNodeId);
      const blockIdx = parentAfter ? parentAfter.childNodeIds.indexOf(blockId) : -1;
      const nextId = blockIdx >= 0 ? parentAfter!.childNodeIds[blockIdx + 1] : undefined;
      const blockNode = candidate.model.getNode(blockId);
      const nextNode = nextId ? candidate.model.getNode(nextId) : undefined;
      committing = true;
      const result = session.commit(candidate);
      revision = result.revision;
      error.hidden = true;
      compositionRevision = undefined;
      const canPatchInPlace =
        !hasNumbering &&
        !next.dataset.wordNumbering &&
        Boolean(blockNode && nextNode && preview.reflow);
      if (canPatchInPlace) {
        const parsedNext = new DOMParser().parseFromString(nextNode!.html, "text/html").body.firstElementChild as HTMLElement | null;
        const parsedBlock = blockChanged
          ? (new DOMParser().parseFromString(blockNode!.html, "text/html").body.firstElementChild as HTMLElement | null)
          : null;
        if (parsedNext) {
          const nextModel = viewModel();
          if (parsedBlock) {
            const importedBlock = frame.importNode(parsedBlock, true) as HTMLElement;
            block.replaceChildren(...importedBlock.childNodes);
            preview.composeParagraph?.(block, parsedBlock, nextModel);
            projection.capture(block, parsedBlock);
          }
          const importedNext = frame.importNode(parsedNext, true) as HTMLElement;
          next.replaceWith(importedNext);
          preview.composeParagraph?.(importedNext, parsedNext, nextModel);
          projection.capture(importedNext, parsedNext);
          select(...caretAt(importedNext, 0, projection.ignored));
          savedSelection = bookmark(root, projection.ignored);
          renderedSnapshot = session.snapshot();
          sourceDirty = true;
          pendingParagraphPatch = true;
          scheduleReflow(importedNext, 0);
          return true;
        }
      }
      refresh(
        nextId
          ? { anchor: { nodeId: nextId, path: [], offset: 0 }, focus: { nodeId: nextId, path: [], offset: 0 } }
          : bookmark(root, projection.ignored),
      );
      return true;
    } catch (reason) {
      if (candidate) {
        try { session.discard(candidate); } catch { /* The candidate may have been consumed. */ }
      }
      refresh();
      report(reason);
      return true;
    } finally {
      committing = false;
    }
  }
  function normalizedRoot(): HTMLElement {
    const value = projection.serialize(root!),
      source = sourceDocument(),
      original = rootElement(source);
    const sections = wordMetadata()
      .sections.map((section) =>
        source.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(section.rootNodeId) + '"]',
        ),
      )
      .filter((section): section is HTMLElement =>
        Boolean(section && section !== original && original.contains(section)),
      )
      .sort((a, b) => (a.compareDocumentPosition(b) & 4 ? -1 : 1));
    const survivingSections = sections.some((section) =>
      value.querySelector('[data-node-id="' + CSS.escape(section.dataset.nodeId!) + '"]'),
    );
    const survivingOutside = [...original.querySelectorAll<HTMLElement>("[data-node-id]")].some(
      (node) =>
        !sections.some((section) => section === node || section.contains(node)) &&
        value.querySelector('[data-node-id="' + CSS.escape(node.dataset.nodeId!) + '"]'),
    );
    for (const [index, section] of sections.entries()) {
      if (value.querySelector('[data-node-id="' + CSS.escape(section.dataset.nodeId!) + '"]'))
        continue;
      let reference: Element | null = null;
      const following =
        section.parentElement === original
          ? [...original.children].slice([...original.children].indexOf(section) + 1)
          : sections.slice(index + 1);
      for (const node of following) {
        const id = node.getAttribute("data-node-id");
        if (id) reference = value.querySelector('[data-node-id="' + CSS.escape(id) + '"]');
        if (reference) break;
      }
      while (reference?.parentElement && reference.parentElement !== value)
        reference = reference.parentElement;
      value.insertBefore(section.cloneNode(false), reference);
    }
    let target: Element = value;
    if (wholeStoryReplacement && sections.length && !survivingSections && !survivingOutside) {
      target = value.querySelector(
        '[data-node-id="' + CSS.escape(sections[0]!.dataset.nodeId!) + '"]',
      )!;
      for (const child of [...value.childNodes]) {
        if (
          child === target ||
          (child.nodeType === 1 &&
            sections.some(
              (section) =>
                (child as Element).querySelector(
                  '[data-node-id="' + CSS.escape(section.dataset.nodeId!) + '"]',
                ) || (child as Element).getAttribute("data-node-id") === section.dataset.nodeId,
            ))
        )
          continue;
        if (child.nodeType !== 3 || child.textContent!.trim()) target.append(child);
      }
    }
    if (
      [...target.childNodes].some((child) => child.nodeType === 3 && child.textContent!.trim()) &&
      !target.querySelector(blockSelector)
    ) {
      const paragraph = document.createElement("p");
      paragraph.append(...target.childNodes);
      target.append(paragraph);
    }
    const paragraph = original.querySelector("p"),
      run = paragraph?.querySelector('[data-word-run="true"]');
    for (const node of value.querySelectorAll("p:not([data-node-id])")) {
      if (paragraph && !node.hasAttribute("class") && !node.hasAttribute("style"))
        for (const name of ["class", "style", "data-word-style", "data-word-line-rule"]) {
          const attribute = paragraph.getAttribute(name);
          if (attribute) node.setAttribute(name, attribute);
        }
      if (run && !node.querySelector("[data-word-run]")) {
        const wrapper = document.createElement("span");
        for (const name of ["data-word-run", "class", "style"]) {
          const attribute = run.getAttribute(name);
          if (attribute) wrapper.setAttribute(name, attribute);
        }
        wrapper.append(...node.childNodes);
        node.append(wrapper);
      }
    }
    return value;
  }
  function flush(
    resources?: TransactionPrepareOptions,
    prefix: readonly DocumentOperation[] = [],
  ): void {
    if (!root || disposed || composing) return;
    let selection = bookmark(root, projection.ignored);
    try {
      const baseRevision = compositionRevision ?? revision;
      if (baseRevision !== session.snapshot().manifest.revision)
        throw new DocumentError("RevisionConflict", "输入期间文档已变化，请基于当前修订重新输入。");
      const normalized = normalizedRoot(),
        values = new Map<string, string>();
      for (const edit of proofs) {
        const previous = values.get(edit.nodeId) ?? session.getNode(edit.nodeId)!.text;
        values.set(edit.nodeId, previous.slice(0, edit.from) + edit.text + previous.slice(edit.to));
      }
      const changedByNormalization = new Set(
        [...values]
          .filter(([id, value]) => {
            const node =
              id === normalized.dataset.nodeId
                ? normalized
                : normalized.querySelector('[data-node-id="' + CSS.escape(id) + '"]');
            return node && sourceText(node, () => false) !== value;
          })
          .map(([id]) => id),
      );
      const tracked = trackedWordInput(
        session,
        rootElement(sourceDocument()),
        normalized,
        typingStyles,
        proofs.filter((edit) => !changedByNormalization.has(edit.nodeId)),
      );
      const candidate = session.prepare(
        {
          protocolVersion: 1,
          documentId: session.snapshot().manifest.documentId,
          baseRevision,
          operations: [
            ...prefix,
            ...(tracked ?? [
              {
                op: "reconcileFragment",
                nodeId: root.dataset.nodeId!,
                html: normalized.innerHTML,
                textEdits: proofs.filter((edit) => !changedByNormalization.has(edit.nodeId)),
              },
            ]),
          ],
        },
        resources,
      );
      if (tracked) selection = trackedSelection(selection, session, candidate.model);
      committing = true;
      try {
        session.commit(candidate);
      } catch (reason) {
        session.discard(candidate);
        throw reason;
      } finally {
        committing = false;
      }
      error.hidden = true;
      compositionRevision = undefined;
      refresh(selection);
    } catch (reason) {
      compositionRevision = undefined;
      proofs = [];
      refresh(selection);
      report(reason);
    }
  }
  function mutate(
    range: Range,
    action: () => void,
    split = false,
    resources?: TransactionPrepareOptions,
    prefix: readonly DocumentOperation[] = [],
  ): void {
    if (!root || composing || disposed) return;
    const step = inputStep(root, range, projection.ignored);
    wholeStoryReplacement =
      step.from === 0 && step.to > 0 && step.to === sourceText(root, projection.ignored).length;
    const parent =
      range.startContainer.nodeType === 1
        ? (range.startContainer as Element)
        : range.startContainer.parentElement;
    const block = parent?.closest(blockSelector);
    const moved =
      split && block && !block.matches("td,th,li")
        ? {
            ...step,
            to: Math.max(
              step.to,
              offsetAt(root, block, block.childNodes.length, projection.ignored),
            ),
          }
        : undefined;
    try {
      action();
      const actual = inputProofs(root, step, projection.ignored),
        known = new Set(actual.map((edit) => edit.nodeId));
      proofs.push(
        ...actual,
        ...(moved
          ? inputProofs(root, moved, projection.ignored).filter((edit) => !known.has(edit.nodeId))
          : []),
      );
      flush(resources, prefix);
    } catch (reason) {
      refresh();
      report(reason);
    }
  }
  function insert(range: Range, content: Node): void {
    deleteRange(range);
    range.insertNode(content);
    select(
      content.parentNode!,
      [...content.parentNode!.childNodes].indexOf(content as ChildNode) + 1,
    );
  }
  function deleteRange(range: Range): void {
    deleteNativeRange(range);
  }
  function deletionRange(range: Range, kind: string): Range {
    return root ? nativeDeletionRange(root, range, kind, projection.ignored) : range;
  }
  function lineBreak(range: Range): void {
    insert(range, frame!.createElement("br"));
  }
  function paragraphBreak(range: Range): void {
    deleteRange(range);
    const parent =
      range.startContainer.nodeType === 1
        ? (range.startContainer as Element)
        : range.startContainer.parentElement;
    const block = parent?.closest<HTMLElement>(blockSelector);
    if (!block || block === root || block.matches("td,th,li")) {
      lineBreak(range);
      return;
    }
    if (block.dataset.wordNumbering && !sourceText(block, projection.ignored).trim()) {
      block.removeAttribute("data-word-numbering");
      block.removeAttribute("data-word-level");
      projection.setStyles(
        block,
        new Map([
          ["margin-left", "0pt"],
          ["text-indent", "0pt"],
        ]),
      );
      return;
    }
    const tail = frame!.createRange();
    tail.setStart(range.startContainer, range.startOffset);
    tail.setEnd(block, block.childNodes.length);
    const authored = projection.serialize(block),
      word = session.snapshot().metadata.word,
      style = word?.styles.find(
        (style) => style.styleId === authored.getAttribute("data-word-style"),
      ),
      following = word?.styles.find(
        (item) => item.styleId === style?.nextStyleId && item.kind === "paragraph",
      ),
      next = frame!.createElement(
        following
          ? following.outlineLevel !== undefined && following.outlineLevel < 6
            ? "h" + (following.outlineLevel + 1)
            : "p"
          : block.localName,
      );
    for (const attribute of authored.attributes)
      if (!["id", "data-node-id"].includes(attribute.name))
        next.setAttribute(attribute.name, attribute.value);
    const content = projection.serializeRange(tail);
    // A range beginning at the end of inserted text still clones its empty
    // revision ancestor. Keep its font shell, but never create an unowned
    // revision in the next paragraph. Real content and zero-width native
    // structures retain their source ownership and review boundary.
    const protectedContent =
      "img,br,[data-word-field],[data-word-field-end],[data-word-content-control],[data-word-native-object],[data-word-drawing],[data-word-equation],[data-word-note-reference],[data-word-bookmark],[data-word-move-range]";
    for (const revision of content.querySelectorAll<HTMLElement>("ins,del")) {
      const id = revision.dataset.nodeId;
      if (
        !id ||
        !session.getNode(id)?.text ||
        sourceText(revision, () => false) ||
        revision.matches(protectedContent) ||
        revision.querySelector(protectedContent)
      )
        continue;
      const shell = frame!.createElement("span");
      for (const attribute of revision.attributes)
        if (!["data-node-id", "id"].includes(attribute.name))
          shell.setAttribute(attribute.name, attribute.value);
      shell.dataset.wordRunOverlay = "true";
      shell.append(...revision.childNodes);
      revision.replaceWith(shell);
    }
    tail.deleteContents();
    next.append(content);
    if (following) {
      next.dataset.wordStyle = following.styleId;
      next.className = [...authored.classList]
        .filter((name) => name !== style?.cssClass)
        .concat(following.cssClass)
        .join(" ");
      next.removeAttribute("data-word-outline-level");
      for (const run of next.querySelectorAll<HTMLElement>("[data-word-run]")) {
        if (style?.runCssClass) run.classList.remove(style.runCssClass);
        if (following.runCssClass) run.classList.add(following.runCssClass);
      }
    }
    block.after(next);
    select(next, 0);
  }
  function format(property: string, value: string): void {
    const properties = new Map([[property, value]]);
    if (property === "font-family")
      for (const role of ["ascii", "hAnsi", "eastAsia", "cs"])
        properties.set("--word-font-" + role, value);
    formatAppearance(properties);
  }
  function formatAppearance(properties: ReadonlyMap<string, string>): void {
    if (!root || composing) return;
    ensureBodyEditable();
    clearLivePreview();
    if (multiSelection.size > 0) {
      const snapshot = session.snapshot();
      const ops = multiSelection.batchFormatOps(Object.fromEntries(properties), session);
      if (ops.length) {
        const candidate = session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: ops,
        });
        committing = true;
        try {
          session.commit(candidate);
        } catch (error) {
          session.discard(candidate);
          throw error;
        } finally {
          committing = false;
        }
        multiSelection.clear();
        refresh();
        return;
      }
    }
    root.focus();
    if (!selectedRange()) restoreBookmark(root, savedSelection, projection.ignored);
    const range = selectedRange();
    if (!range) return;
    if (range.collapsed) {
      for (const [name, value] of properties) typingStyles.set(name, value);
      typingAnchor = JSON.stringify(bookmark(root, projection.ignored));
      notifyFormat();
      return;
    }
    const selection = bookmark(root, projection.ignored),
      snapshot = session.snapshot();
    if (snapshot.metadata.word) {
      const anchor = currentSource().textAnchor(range, session);
      if (!anchor || (anchor.kind !== "text" && anchor.kind !== "text-set"))
        throw new DocumentError("InvalidOperation", "请选择可格式化的正文。");
      const ranges = anchor.kind === "text" ? [anchor] : anchor.ranges;
      const decorationTriggerProp =
        /^(?:font-family|--word-font-|--word-dstrike|--word-run-border|--word-underline-style|--word-text-|--word-ea-|--word-fit-text|--word-opentype-|--word-run-native-)/;
      const localBlock =
        ranges.length === 1 &&
        ![...properties.keys()].some((key) => decorationTriggerProp.test(key))
          ? simpleLocalBlock(range)
          : undefined;
      const candidate = session.prepare({
        protocolVersion: 1,
        documentId: snapshot.manifest.documentId,
        baseRevision: snapshot.manifest.revision,
        operations: ranges.map((item) => ({
          op: "formatWordText",
          nodeId: item.nodeId,
          from: item.from,
          to: item.to,
          expectedText: item.quote,
          properties: Object.fromEntries(properties),
        })),
      });
      const canPatch =
        Boolean(localBlock) &&
        candidate.preview.styles === snapshot.styles &&
        candidate.preview.metadata === snapshot.metadata;
      committing = true;
      try {
        session.commit(candidate);
      } catch (error) {
        session.discard(candidate);
        throw error;
      } finally {
        committing = false;
      }
      if (canPatch && localBlock && tryPatchSingleParagraph(localBlock, session.snapshot(), selection))
        return;
      refresh(selection);
      return;
    }
    mutate(range, () => {
      styleRange(range, properties);
      if (root) restoreBookmark(root, selection, projection.ignored);
    });
  }
  function styleRange(range: Range, properties: ReadonlyMap<string, string>): void {
    if (root) styleNativeRange(root, range, properties, projection.ignored, projection.setStyles);
  }
  function button(label: string, action: () => void): void {
    const control = document.createElement("button");
    control.type = "button";
    control.textContent = label;
    control.addEventListener("mousedown", (event) => event.preventDefault(), {
      signal: controls.signal,
    });
    control.addEventListener(
      "click",
      () => {
        try {
          action();
        } catch (reason) {
          report(reason);
        }
      },
      { signal: controls.signal },
    );
    toolbar.append(control);
  }
  button("加粗", () => toggle("bold"));
  button("常规字重", () => format("font-weight", "400"));
  button("斜体", () => toggle("italic"));
  button("下划线", () => toggle("underline"));
  button("深蓝色", () => format("color", "#1f4b99"));
  const size = document.createElement("select");
  size.setAttribute("aria-label", "字号");
  for (const value of [9, 10, 11, 12, 14, 16, 18, 24]) {
    const option = document.createElement("option");
    option.value = value + "pt";
    option.textContent = value + " 磅";
    size.append(option);
  }
  size.value = "12pt";
  size.addEventListener("change", () => format("font-size", size.value), {
    signal: controls.signal,
  });
  toolbar.append(size);
  function align(alignment: "left" | "center" | "right" | "justify"): void {
    if (!root || composing) return;
    if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
    ensureBodyEditable();
    root.focus();
    if (!selectedRange()) restoreBookmark(root, savedSelection, projection.ignored);
    const range = selectedRange();
    if (!range) return;
    const nodes = [...root.querySelectorAll<HTMLElement>(blockSelector)].filter(
      (node) => node.dataset.nodeId && rangeTouchesBlock(range, node),
    );
    if (!nodes.length) return;
    savedSelection = bookmark(root, projection.ignored);
    const candidate = session.prepare({
      protocolVersion: 1,
      documentId: session.snapshot().manifest.documentId,
      baseRevision: revision,
      operations: nodes.map((node) => ({
        op: "setWordParagraph" as const,
        nodeId: node.dataset.nodeId!,
        properties: { "text-align": alignment, "--word-distributed": "0" },
      })),
    });
    try {
      session.commit(candidate);
    } catch (reason) {
      session.discard(candidate);
      throw reason;
    }
  }
  function openWordPanel(action: "find" | "replace" | "goTo" | "outline" | "wordCount"): void {
    wordPanel?.remove();
    const dock = action === "wordCount" ? "floating" : "left";
    replaceSameSideDock(shadow, dock);
    const chrome = createWordDockedPane(document, {
      ariaLabel:
        action === "outline"
          ? "文档大纲"
          : action === "wordCount"
            ? "字数统计"
            : action === "goTo"
              ? "定位"
              : "查找和替换",
      title:
        action === "outline"
          ? "导航"
          : action === "wordCount"
            ? "字数统计"
            : action === "goTo"
              ? "定位"
              : action === "replace"
                ? "查找和替换"
                : "在文档中查找",
      dock,
      closeLabel: "关闭",
      onClose: () => {
        panel.remove();
        wordPanel = undefined;
      },
      signal: controls.signal,
      width: action === "wordCount" ? "300px" : "292px",
    });
    const panel = chrome.panel;
    const body = chrome.body;
    wordPanel = panel;
    const addButton = (
      label: string,
      run: () => void,
      container: HTMLElement = body,
      primary = false,
    ): HTMLButtonElement => {
      const button = document.createElement("button");
      button.type = "button";
      button.textContent = label;
      if (primary) button.className = "word-btn-primary";
      button.addEventListener(
        "click",
        () => {
          try {
            run();
          } catch (error) {
            report(error);
          }
        },
        { signal: controls.signal },
      );
      container.append(button);
      return button;
    };
    const focus = (nodeId: string, from?: number, to?: number, endNodeId = nodeId): void => {
      const node = root?.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
      if (!node || !root || !frame) return;
      root.focus();
      node.scrollIntoView({ block: "center" });
      const range = frame.createRange();
      if (from === undefined) range.selectNodeContents(node);
      else {
        range.setStart(...caretAt(node, from, projection.ignored, "forward"));
        range.setEnd(
          ...caretAt(
            root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(endNodeId) + '"]') ??
              node,
            to ?? from,
            projection.ignored,
          ),
        );
      }
      const selected = frame.getSelection()!;
      selected.removeAllRanges();
      selected.addRange(range);
      savedSelection = bookmark(root, projection.ignored);
      notifyFormat();
    };
    if (action === "outline") {
      const navTabs = document.createElement("div");
      navTabs.className = "word-pane-tabs";
      const listArea = document.createElement("div");
      listArea.style.cssText = "display:flex;flex-direction:column;gap:4px";
      let activeNav: "headings" | "pages" = "headings";
      const setTabState = (mode: "headings" | "pages") => {
        activeNav = mode;
        headingTab.setAttribute("aria-selected", String(mode === "headings"));
        pagesTab.setAttribute("aria-selected", String(mode === "pages"));
      };
      const showHeadings = () => {
        setTabState("headings");
        listArea.replaceChildren();
        const headings = getWordOutline(session, { revisionView: revisionDisplay === "simple" ? "final" : revisionDisplay });
        for (const heading of headings) {
          const btn = addButton(heading.text || "空标题", () => focus(heading.nodeId), listArea);
          btn.className = "word-style-item";
          btn.style.paddingLeft = 8 + (heading.level - 1) * 14 + "px";
        }
        if (!headings.length) {
          const empty = document.createElement("p");
          empty.className = "word-pane-muted";
          empty.textContent = "当前文档暂无标题。";
          listArea.append(empty);
        }
      };
      const showPages = () => {
        setTabState("pages");
        listArea.replaceChildren();
        const grid = document.createElement("div");
        grid.style.cssText = "display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:10px";
        const report = preview.layout();
        const total = Math.max(1, report.pages.length);
        for (let p = 1; p <= total; p++) {
          const btn = addButton(`第 ${p} 页`, () => {
            scrollToWordPage(stage, preview.element, report, p, zoom);
          }, grid);
          btn.style.cssText = "height:96px;border:1px solid #d0d7e2;border-radius:5px;background:#fff;box-shadow:0 2px 6px rgba(0,0,0,.06);font-weight:500";
        }
        listArea.append(grid);
      };
      const headingTab = addButton("标题", showHeadings, navTabs);
      const pagesTab = addButton("页面缩略", showPages, navTabs);
      addButton("查找", () => openWordPanel("find"), navTabs);
      panel.insertBefore(navTabs, body);
      const foot = document.createElement("div");
      foot.className = "word-pane-row";
      addButton("大纲编排…", () => {
        panel.remove();
        wordPanel = undefined;
        parityControls.openOutlineView();
      }, foot);
      body.append(listArea, foot);
      if (activeNav === "headings") showHeadings();
    } else if (action === "goTo") {
      const modeTabs = document.createElement("div");
      modeTabs.className = "word-pane-tabs";
      addButton("查找", () => openWordPanel("find"), modeTabs).setAttribute("aria-selected", "false");
      addButton("替换", () => openWordPanel("replace"), modeTabs).setAttribute("aria-selected", "false");
      addButton("定位", () => {}, modeTabs).setAttribute("aria-selected", "true");
      panel.insertBefore(modeTabs, body);
      const card = document.createElement("div");
      card.className = "word-pane-section";
      const kindLabel = document.createElement("label");
      kindLabel.textContent = "定位目标";
      const targetKind = document.createElement("select");
      targetKind.setAttribute("aria-label", "定位目标");
      for (const [val, label] of [
        ["page", "页码"],
        ["heading", "标题"],
        ["bookmark", "书签"],
      ] as const) {
        const opt = document.createElement("option");
        opt.value = val;
        opt.textContent = label;
        targetKind.append(opt);
      }
      kindLabel.append(targetKind);
      const pageLabel = document.createElement("label");
      pageLabel.textContent = "输入页号";
      const pageInput = document.createElement("input");
      pageInput.type = "number";
      pageInput.min = "1";
      pageInput.value = "1";
      pageInput.setAttribute("aria-label", "定位页码");
      pageLabel.append(pageInput);
      const itemLabel = document.createElement("label");
      itemLabel.textContent = "选择目标";
      itemLabel.hidden = true;
      const itemSelect = document.createElement("select");
      itemSelect.setAttribute("aria-label", "定位条目");
      itemSelect.hidden = true;
      itemLabel.append(itemSelect);
      const syncChoices = () => {
        const kind = targetKind.value;
        pageLabel.hidden = pageInput.hidden = kind !== "page";
        itemLabel.hidden = itemSelect.hidden = kind === "page";
        itemSelect.replaceChildren();
        if (kind === "heading") {
          for (const h of getWordOutline(session)) {
            const opt = document.createElement("option");
            opt.value = h.nodeId;
            opt.textContent = "  ".repeat(h.level - 1) + (h.text || "空标题");
            itemSelect.append(opt);
          }
        } else if (kind === "bookmark") {
          for (const bm of session.snapshot().metadata.word?.bookmarks ?? []) {
            const opt = document.createElement("option");
            opt.value = bm.startNodeId;
            opt.textContent = bm.name;
            itemSelect.append(opt);
          }
        }
      };
      targetKind.addEventListener("change", syncChoices, { signal: controls.signal });
      const goRow = document.createElement("div");
      goRow.className = "word-pane-row";
      goRow.style.justifyContent = "flex-end";
      addButton("转到", () => {
        if (targetKind.value === "page") {
          const p = Math.max(1, Math.round(Number(pageInput.value) || 1));
          const report = preview.layout();
          scrollToWordPage(stage, preview.element, report, Math.min(p, Math.max(1, report.pages.length)), zoom);
        } else if (itemSelect.value) {
          focus(itemSelect.value);
        }
      }, goRow, true);
      card.append(kindLabel, pageLabel, itemLabel, goRow);
      body.append(card);
    } else if (action === "wordCount") {
      const stats = getWordTextStatistics(session, { revisionView: revisionDisplay === "simple" ? "final" : revisionDisplay });
      const table = document.createElement("table");
      table.className = "word-stat-table";
      for (const [k, v] of [
        ["字数", String(stats.words)],
        ["字符数（计空格）", String(stats.characters)],
        ["字符数（不计空格）", String(stats.charactersWithoutSpaces)],
        ["段落数", String(stats.paragraphs)],
      ]) {
        const tr = document.createElement("tr");
        tr.innerHTML = `<td>${k}</td><td>${v}</td>`;
        table.append(tr);
      }
      const text = document.createElement("p");
      text.className = "word-pane-muted";
      text.textContent = `字数 ${stats.words} · 字符数 ${stats.characters} · 不计空格 ${stats.charactersWithoutSpaces} · 段落 ${stats.paragraphs}`;
      body.append(table, text);
    } else {
      const modeTabs = document.createElement("div");
      modeTabs.className = "word-pane-tabs";
      addButton("查找", () => openWordPanel("find"), modeTabs).setAttribute("aria-selected", String(action === "find"));
      addButton("替换", () => openWordPanel("replace"), modeTabs).setAttribute("aria-selected", String(action === "replace"));
      addButton("定位", () => openWordPanel("goTo"), modeTabs).setAttribute("aria-selected", "false");
      panel.insertBefore(modeTabs, body);

      const card = document.createElement("div");
      card.className = "word-pane-section";
      const query = document.createElement("input"),
        replacement = document.createElement("input"),
        matchCase = document.createElement("input"),
        wholeWord = document.createElement("input"),
        wildcards = document.createElement("input"),
        specialChars = document.createElement("input"),
        results = document.createElement("div"),
        summary = document.createElement("p");
      summary.className = "word-pane-muted";
      results.style.cssText = "display:flex;flex-direction:column;gap:4px";
      query.setAttribute("aria-label", "查找内容");
      query.placeholder = "查找内容（支持通配符或 ^t/^l）";
      replacement.setAttribute("aria-label", "替换为");
      replacement.placeholder = "替换为";
      matchCase.type = wholeWord.type = wildcards.type = specialChars.type = "checkbox";
      specialChars.checked = true;
      card.append(query);
      if (action === "replace") card.append(replacement);
      const optGrid = document.createElement("div");
      optGrid.className = "word-pane-grid";
      for (const [input, label] of [
        [matchCase, "区分大小写"],
        [wholeWord, "全字匹配"],
        [wildcards, "使用通配符"],
        [specialChars, "特殊字符(^t/^l)"],
      ] as const) {
        const wrapper = document.createElement("label");
        wrapper.append(input, label);
        optGrid.append(wrapper);
      }
      card.append(optGrid);
      let matches: ReturnType<typeof findWordText> = [],
        current = 0;
      const search = (): void => {
        matches = findWordText(session, query.value, {
          matchCase: matchCase.checked,
          wholeWord: wholeWord.checked,
          wildcards: wildcards.checked,
          specialChars: specialChars.checked,
          revisionView: revisionDisplay === "simple" ? "final" : revisionDisplay,
        });
        current = Math.min(current, Math.max(0, matches.length - 1));
        summary.textContent = matches.length + " 处匹配";
        results.replaceChildren();
        for (const [index, match] of matches.entries()) {
          const button = document.createElement("button");
          button.type = "button";
          button.className = "word-style-item";
          button.textContent = index + 1 + " · " + match.expectedText;
          button.addEventListener(
            "click",
            () => {
              current = index;
              focus(
                match.nodeId,
                match.from,
                match.ranges?.at(-1)?.to ?? match.to,
                match.ranges?.at(-1)?.nodeId,
              );
            },
            { signal: controls.signal },
          );
          results.append(button);
        }
      };
      const next = (direction: number): void => {
        search();
        if (!matches.length) return;
        current = (current + direction + matches.length) % matches.length;
        const match = matches[current]!;
        focus(
          match.nodeId,
          match.from,
          match.ranges?.at(-1)?.to ?? match.to,
          match.ranges?.at(-1)?.nodeId,
        );
      };
      query.addEventListener("input", search, { signal: controls.signal });
      matchCase.addEventListener("change", search, { signal: controls.signal });
      wholeWord.addEventListener("change", search, { signal: controls.signal });
      wildcards.addEventListener("change", search, { signal: controls.signal });
      specialChars.addEventListener("change", search, { signal: controls.signal });
      query.addEventListener(
        "keydown",
        (event) => {
          if (event.key === "Enter") {
            event.preventDefault();
            next(event.shiftKey ? -1 : 1);
          }
        },
        { signal: controls.signal },
      );
      const navRow = document.createElement("div");
      navRow.className = "word-pane-row";
      addButton("上一处", () => next(-1), navRow);
      addButton("下一处", () => next(1), navRow, true);
      card.append(navRow);
      const replace = (all: boolean): void => {
        ensureBodyEditable();
        search();
        const selected = all ? matches : matches.slice(current, current + 1);
        if (!selected.length) return;
        const snapshot = session.snapshot();
        session.commit(
          session.prepare({
            protocolVersion: 1,
            documentId: snapshot.manifest.documentId,
            baseRevision: snapshot.manifest.revision,
            operations: [
              ...wordTextReplacementOperations(session, selected, replacement.value, {
                specialChars: specialChars.checked,
              }),
            ],
          }),
        );
        search();
      };
      if (action === "replace") {
        const repRow = document.createElement("div");
        repRow.className = "word-pane-row";
        addButton("替换当前", () => replace(false), repRow);
        addButton("全部替换", () => replace(true), repRow);
        card.append(repRow);
      }
      card.append(summary);
      body.append(card, results);
      queueMicrotask(() => query.focus());
    }
    shadow.insertBefore(panel, stage);
  }
  function rangeTouchesBlock(range: Range, node: HTMLElement): boolean {
    if (!range.intersectsNode(node)) return false;
    if (range.collapsed) return true;
    const startsInside = node.contains(range.startContainer);
    const endsInside = node.contains(range.endContainer);
    if (
      endsInside &&
      !startsInside &&
      offsetAt(node, range.endContainer, range.endOffset, projection.ignored) === 0
    )
      return false;
    if (startsInside && !endsInside) {
      const length = sourceText(node, projection.ignored).length;
      if (
        length > 0 &&
        offsetAt(node, range.startContainer, range.startOffset, projection.ignored) >= length
      )
        return false;
    }
    return true;
  }
  function selectedParagraphs(focus = true): HTMLElement[] {
    if (!root) return [];
    if (focus) {
      root.focus();
      if (!selectedRange()) restoreBookmark(root, savedSelection, projection.ignored);
    }
    const range = selectedRange();
    if (!range) return [];
    if (range.collapsed) {
      const element =
        range.startContainer.nodeType === 1
          ? (range.startContainer as Element)
          : range.startContainer.parentElement;
      const paragraph = element?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li");
      return paragraph?.dataset.nodeId ? [paragraph] : [];
    }
    return [...root.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li")].filter(
      (node) => node.dataset.nodeId && rangeTouchesBlock(range, node),
    );
  }
  function wordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void {
    if (!root || composing) return;
    if (command.action !== "livePreview" && (livePreviewStyle || livePreviewWraps.length)) {
      clearLivePreview();
    }
    const readOnlyAllowed = [
      "find",
      "goTo",
      "outline",
      "wordCount",
      "protection",
      "setReviewDisplay",
      "prevRevision",
      "nextRevision",
      "review",
      "showMarks",
      "mainStory",
      "nextFootnote",
      "showNotes",
      "docProperties",
      "livePreview",
    ].includes(command.action);
    if (!readOnlyAllowed) ensureBodyEditable();
    const getDocumentRootId = () =>
      new DOMParser()
        .parseFromString(session.snapshot().html, "text/html")
        .querySelector<HTMLElement>('[data-office-kind="document"]')!.dataset.nodeId!;
    const commitWord = (ops: DocumentOperation[]): void => {
      const snap = session.snapshot();
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snap.manifest.documentId,
          baseRevision: snap.manifest.revision,
          operations: ops,
        }),
      );
    };
    const openAuxiliaryHeaderFooter = (kind: "header" | "footer"): void => {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = currentSection();
      const idx = Math.max(0, snap.metadata.sections.findIndex((s) => s.rootNodeId === secId));
      const key = kind === "header" ? "headers" : "footers";
      let storyId: string | undefined;
      for (let i = idx; i >= 0 && !storyId; i--) storyId = snap.metadata.sections[i]?.[key]?.default;
      if (!storyId) {
        commitWord([
          {
            op: "insertWordStory",
            nodeId: snap.metadata.sections[idx]!.rootNodeId,
            kind,
            variant: "default",
            html: "<p></p>",
          },
        ]);
        const nextMeta = session.snapshot().metadata;
        if (!nextMeta.presentation) storyId = nextMeta.sections[idx]?.[key]?.default;
      }
      if (storyId) editStory(storyId);
    };
    if (command.action === "pageBorders") {
      parityControls.openPageBorders();
      return;
    }
    if (command.action === "toc") {
      parityControls.openTocDialog();
      return;
    }
    if (command.action === "insertTof") {
      const paragraph = selectedParagraphs()[0];
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        {
          op: "insertWordField",
          nodeId: paragraph.dataset.nodeId!,
          instruction: ' TOC \\h \\z \\c "图" ',
          cachedText: "插图目录",
        },
      ]);
      queueMicrotask(() => {
        try { options.onUpdateFields?.(); } catch { /* async layout */ }
      });
      return;
    }
    if (command.action === "ruby") {
      parityControls.openRubyDialog();
      return;
    }
    if (command.action === "enclosedChar") {
      parityControls.openEnclosedCharDialog();
      return;
    }
    if (command.action === "symbols") {
      parityControls.openSymbolsDialog();
      return;
    }
    if (command.action === "tableFormula") {
      parityControls.openTableFormulaDialog();
      return;
    }
    if (command.action === "dropCap") {
      parityControls.openDropCapDialog();
      return;
    }
    if (command.action === "chineseLayout") {
      parityControls.openChineseLayoutDialog(command.mode);
      return;
    }
    if (command.action === "docProperties") {
      parityControls.openDocPropertiesDialog();
      return;
    }
    if (command.action === "protection") {
      parityControls.openProtectionDialog();
      return;
    }
    if (command.action === "outlineView") {
      parityControls.openOutlineView();
      return;
    }
    if (command.action === "livePreview") {
      applyLivePreview(command.properties, command.scope ?? "run", command.themeColors);
      return;
    }
    if (command.action === "citations") {
      academicControls.openCitationsManager();
      return;
    }
    if (command.action === "insertCitation") {
      academicControls.openInsertCitationDialog();
      return;
    }
    if (command.action === "bibliography") {
      academicControls.openBibliographyDialog();
      return;
    }
    if (command.action === "setBibliographyStyle") {
      academicControls.setBibliographyStyle(command.style);
      return;
    }
    if (command.action === "markIndexEntry") {
      academicControls.openMarkIndexEntryDialog();
      return;
    }
    if (command.action === "insertIndex") {
      academicControls.openInsertIndexDialog();
      return;
    }
    if (command.action === "markToaCitation") {
      academicControls.openMarkToaCitationDialog();
      return;
    }
    if (command.action === "insertToa") {
      academicControls.openInsertToaDialog();
      return;
    }
    if (command.action === "insertField") {
      academicControls.openInsertFieldDialog();
      return;
    }
    if (command.action === "coverPage") {
      templateControls.openCoverPageDialog();
      return;
    }
    if (command.action === "removeCoverPage") {
      templateControls.removeCoverPage();
      return;
    }
    if (command.action === "quickParts") {
      templateControls.openQuickPartsDialog();
      return;
    }
    if (command.action === "templateSettings") {
      templateControls.openTemplateDialog();
      return;
    }
    if (command.action === "saveDefaultTemplate") {
      templateControls.saveCurrentAsDefaultTemplate();
      return;
    }
    if (command.action === "wordArt") {
      templateControls.openWordArtDialog();
      return;
    }
    if (command.action === "setTableTool") {
      drawTable.setMode(command.mode);
      return;
    }
    if (command.action === "tabSettings") {
      openTabStopsDialog();
      return;
    }
    if (command.action === "clearMultiSelection") {
      multiSelection.clear();
      notifyFormat();
      return;
    }
    if (command.action === "pasteSpecial") {
      parityControls.openPasteSpecialDialog(async (mode) => {
        if (!root || disposed || composing) return;
        if (mode === "image") {
          const view = root.ownerDocument.defaultView!;
          if (!view.navigator.clipboard?.read)
            throw new DocumentError("UnsupportedFeature", "浏览器不允许读取系统剪贴板图片。");
          const items = await view.navigator.clipboard.read();
          for (const item of items) {
            const imgType = item.types.find((t) => /^image\/(?:png|jpeg|webp)$/.test(t));
            if (imgType) {
              const blob = await item.getType(imgType);
              const ext = imgType.split("/")[1] ?? "png";
              const file = new File([blob], `pasted.${ext}`, { type: imgType });
              await drawingControls.insertImage(file);
              return;
            }
          }
          throw new DocumentError("InvalidOperation", "系统剪贴板中没有可用的 PNG/JPEG/WebP 图片。");
        }
        pendingPasteMode = mode;
        await executeClipboard(
          root,
          () => {
            root?.focus();
            if (root) restoreBookmark(root, savedSelection, projection.ignored);
          },
          "paste",
          () => !disposed && !composing,
          mode,
        );
      });
      return;
    }
    if (command.action === "insertTableGrid") {
      const paragraph =
        selectedParagraphs()[0] ??
        frame?.querySelector<HTMLElement>(
          '[data-office-story="main"] [data-node-id]:is(p,h1,h2,h3,h4,h5,h6), [data-node-id]:is(p,h1,h2,h3,h4,h5,h6)',
        );
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        {
          op: "insertWordTable",
          nodeId: paragraph.dataset.nodeId!,
          position: "after",
          rows: Math.max(1, Math.min(20, Math.round(command.rows))),
          columns: Math.max(1, Math.min(12, Math.round(command.columns))),
        },
      ]);
      return;
    }
    if (command.action === "quickShape") {
      drawingControls.insertQuickShape(command.preset);
      return;
    }
    if (command.action === "setPageMargins") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = currentSection();
      const target = snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              margins: {
                top: command.top,
                right: command.right,
                bottom: command.bottom,
                left: command.left,
              },
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageOrientation") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = currentSection();
      const target = snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      const shortSide = Math.min(base.width, base.height);
      const longSide = Math.max(base.width, base.height);
      const nextWidth = command.orientation === "landscape" ? longSide : shortSide;
      const nextHeight = command.orientation === "landscape" ? shortSide : longSide;
      if (Math.abs(nextWidth - base.width) < 0.1 && Math.abs(nextHeight - base.height) < 0.1) return;
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              width: nextWidth,
              height: nextHeight,
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageSize") {
      const snap = session.snapshot();
      if (snap.metadata.presentation) return;
      const secId = currentSection();
      const target = snap.metadata.sections.find((s) => s.rootNodeId === secId) ?? snap.metadata.sections[0];
      if (!target) return;
      const base = target.pageSetup ?? snap.metadata.pageSetup;
      const isLandscape = base.width > base.height;
      const shortSide = Math.min(command.width, command.height);
      const longSide = Math.max(command.width, command.height);
      commitWord([
        {
          op: "setWordSection",
          nodeId: target.rootNodeId,
          changes: {
            pageSetup: {
              ...base,
              width: isLandscape ? longSide : shortSide,
              height: isLandscape ? shortSide : longSide,
            },
          },
        },
      ]);
      return;
    }
    if (command.action === "setPageColumns") {
      commitWord([
        {
          op: "setWordSection",
          nodeId: currentSection(),
          changes: {
            columns: { count: Math.max(1, Math.min(6, Math.round(command.count))), gap: 21.25 },
          },
        },
      ]);
      return;
    }
    if (command.action === "insertSectionBreak") {
      const paragraph =
        selectedParagraphs()[0] ??
        frame?.querySelector<HTMLElement>(
          '[data-office-story="main"] [data-node-id]:is(p,h1,h2,h3,h4,h5,h6), [data-node-id]:is(p,h1,h2,h3,h4,h5,h6)',
        );
      if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
      commitWord([
        { op: "splitWordSection", nodeId: paragraph.dataset.nodeId!, breakType: command.breakType },
      ]);
      return;
    }
    if (command.action === "insertPageNumberAt") {
      if (command.location === "inline") {
        const paragraph = selectedParagraphs()[0];
        if (!paragraph) throw new DocumentError("InvalidOperation", "请先在正文段落中放置光标。");
        commitWord([
          {
            op: "insertWordField",
            nodeId: paragraph.dataset.nodeId!,
            instruction: " PAGE ",
            cachedText: "1",
          },
        ]);
        return;
      }
      openAuxiliaryHeaderFooter(command.location);
      const snap = session.snapshot();
      const targetStory = snap.metadata.word?.stories.find((s) => s.storyId === activeStoryId);
      const firstPara = targetStory
        ? session.getNode(targetStory.rootNodeId)?.childNodeIds.find((id) => /^p$|^h[1-6]$/.test(session.getNode(id)?.tagName ?? ""))
        : undefined;
      if (firstPara) {
        commitWord([
          { op: "setWordParagraph", nodeId: firstPara, properties: { "text-align": "center" } },
          { op: "insertWordField", nodeId: firstPara, instruction: " PAGE ", cachedText: "1" },
        ]);
      }
      return;
    }
    if (command.action === "setDrawingWrap") {
      drawingControls.setSelectedWrap({
        mode: command.mode,
        ...(command.wrap ? { wrap: command.wrap } : {}),
        ...(command.behindText !== undefined ? { behindText: command.behindText } : {}),
      });
      return;
    }
    if (command.action === "transformDrawing") {
      drawingControls.transformSelected(command.mode);
      return;
    }
    if (command.action === "setTableCellAlign") {
      toolsControls.setTableCellAlign(command.horizontal, command.vertical);
      return;
    }
    if (command.action === "setTableCellDirection") {
      toolsControls.setTableCellDirection(command.direction);
      return;
    }
    if (command.action === "applyTableQuickStyle") {
      toolsControls.applyTableQuickStyle(command.preset);
      return;
    }
    if (command.action === "setTableStyleFlag") {
      toolsControls.setTableStyleFlag(command.flag, command.enabled);
      return;
    }
    if (command.action === "tableDiagonalBorder") {
      toolsControls.setTableCellDiagonalBorder(command.mode);
      return;
    }
    if (command.action === "editHeader" || command.action === "editFooter") {
      openAuxiliaryHeaderFooter(command.action === "editHeader" ? "header" : "footer");
      return;
    }
    if (command.action === "headerFooterOptions") {
      const ops: DocumentOperation[] = [];
      if (command.differentFirstPage !== undefined) {
        ops.push({
          op: "setWordSection",
          nodeId: currentSection(),
          changes: { differentFirstPage: command.differentFirstPage },
        });
      }
      if (command.evenAndOddHeaders !== undefined) {
        ops.push({
          op: "setWordOptions",
          nodeId: getDocumentRootId(),
          evenAndOddHeaders: command.evenAndOddHeaders,
        });
      }
      if (ops.length) commitWord(ops);
      return;
    }
    if (command.action === "setTheme") {
      const preset = WORD_THEMES.find((t) => t.id === command.themeId);
      if (!preset) return;
      commitWord([{ op: "setWordOptions", nodeId: getDocumentRootId(), theme: preset.theme }]);
      return;
    }
    if (command.action === "setColorScheme") {
      const preset = WORD_COLOR_SCHEMES.find((c) => c.id === command.schemeId);
      if (!preset) return;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: getDocumentRootId(),
          theme: {
            ...(session.snapshot().metadata.word?.theme ?? {}),
            colorSchemeName: preset.label,
            colors: preset.colors,
          },
        },
      ]);
      return;
    }
    if (command.action === "setFontScheme") {
      const preset = WORD_FONT_SCHEMES.find((f) => f.id === command.schemeId);
      if (!preset) return;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: getDocumentRootId(),
          theme: {
            ...(session.snapshot().metadata.word?.theme ?? {}),
            fontSchemeName: preset.label,
            majorLatin: preset.majorLatin,
            minorLatin: preset.minorLatin,
            majorEastAsia: preset.majorEastAsia,
            minorEastAsia: preset.minorEastAsia,
          },
        },
      ]);
      return;
    }
    if (command.action === "setStyleSet") {
      const preset = WORD_STYLE_SETS.find((s) => s.id === command.styleSetId);
      if (!preset) return;
      const snap = session.snapshot();
      const rootId = getDocumentRootId();
      const stylesList = snap.metadata.word?.styles ?? [];
      const ops: DocumentOperation[] = [];
      const normal = stylesList.find((s) => s.kind === "paragraph" && (s.default || s.styleId === "Normal"));
      ops.push({
        op: "setWordStyle",
        nodeId: rootId,
        style: normal
          ? WordStyleSchema.parse(normal)
          : { styleId: "Normal", kind: "paragraph", cssClass: "word-style-normal", default: true },
        paragraphProperties: { "line-height": preset.lineHeight, "margin-bottom": preset.spaceAfter },
        runProperties: {
          "font-family": JSON.stringify(preset.bodyFont),
          "--word-font-eastAsia": JSON.stringify(preset.bodyFont),
        },
      });
      for (const [id, size, level] of [
        ["Heading1", "18pt", 0],
        ["Heading2", "15pt", 1],
        ["Heading3", "13pt", 2],
        ["Title", "24pt", undefined],
      ] as const) {
        const existing = stylesList.find((s) => s.styleId === id);
        ops.push({
          op: "setWordStyle",
          nodeId: rootId,
          style: existing
            ? WordStyleSchema.parse(existing)
            : {
                styleId: id,
                kind: "paragraph",
                cssClass: "word-style-" + id.toLowerCase(),
                ...(level !== undefined ? { outlineLevel: level } : {}),
              },
          paragraphProperties: { "margin-top": "12pt", "margin-bottom": "6pt", "break-after": "avoid" },
          runProperties: {
            "font-family": JSON.stringify(preset.headingFont),
            "--word-font-eastAsia": JSON.stringify(preset.headingFont),
            "font-size": size,
            "font-weight": "700",
            color: preset.headingColor,
            "font-style": preset.headingItalic ? "italic" : "normal",
            "text-transform": preset.headingUppercase ? "uppercase" : "none",
          },
        });
      }
      commitWord(ops);
      return;
    }
    if (command.action === "setPageColor") {
      const hex = command.color ? command.color.replace(/^#/, "") : undefined;
      commitWord([
        {
          op: "setWordOptions",
          nodeId: getDocumentRootId(),
          pageBackground: hex && /^[0-9a-f]{6}$/i.test(hex) ? { color: hex.toUpperCase() } : null,
        },
      ]);
      return;
    }
    if (command.action === "setHyphenation") {
      commitWord([{ op: "setWordOptions", nodeId: getDocumentRootId(), automaticHyphenation: command.enabled }]);
      return;
    }
    if (command.action === "setLineNumbers") {
      commitWord([
        {
          op: "setWordSection",
          nodeId: currentSection(),
          changes: {
            lineNumbers:
              command.mode === "none"
                ? null
                : { restart: command.mode, start: 1, countBy: 1, distance: 18 },
          },
        },
      ]);
      return;
    }
    if (command.action === "toggleTrackChanges") {
      const word = session.snapshot().metadata.word;
      const next = !(word?.trackChanges ?? false);
      if (!next && word?.protection?.enforcement && word.protection.edit === "trackedChanges") {
        throw new DocumentError("InvalidOperation", "当前文档已启用强制修订保护，无法关闭修订记录。");
      }
      commitWord([
        {
          op: "setWordReview",
          nodeId: getDocumentRootId(),
          trackChanges: next,
          author: word?.trackingAuthor || "审阅者",
        },
      ]);
      return;
    }
    if (command.action === "setReviewDisplay") {
      revisionDisplay = command.mode;
      refresh(savedSelection);
      return;
    }
    if (command.action === "prevRevision" || command.action === "nextRevision") {
      const revisions = session.snapshot().metadata.word?.revisions ?? [];
      if (!revisions.length) return;
      const dir = command.action === "nextRevision" ? 1 : -1;
      activeRevisionIndex =
        activeRevisionIndex < 0
          ? dir > 0
            ? 0
            : revisions.length - 1
          : (activeRevisionIndex + dir + revisions.length) % revisions.length;
      const target = revisions[activeRevisionIndex]!;
      const node = root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(target.nodeId) + '"]');
      if (node) node.scrollIntoView({ block: "center" });
      return;
    }
    if (command.action === "acceptRevision" || command.action === "rejectRevision") {
      const revisions = session.snapshot().metadata.word?.revisions ?? [];
      if (!revisions.length) return;
      const idx = activeRevisionIndex >= 0 && activeRevisionIndex < revisions.length ? activeRevisionIndex : 0;
      const target = revisions[idx]!;
      commitWord([
        {
          op: "reviewWordRevision",
          nodeId: target.nodeId,
          revisionId: target.revisionId ?? target.nodeId,
          decision: command.action === "acceptRevision" ? "accept" : "reject",
        },
      ]);
      const remaining = session.snapshot().metadata.word?.revisions ?? [];
      if (remaining.length) {
        activeRevisionIndex = idx % remaining.length;
        const nextNode = root?.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(remaining[activeRevisionIndex]!.nodeId) + '"]',
        );
        if (nextNode) nextNode.scrollIntoView({ block: "center" });
      } else activeRevisionIndex = -1;
      return;
    }
    if (command.action === "acceptAllRevisions" || command.action === "rejectAllRevisions") {
      commitWord([
        {
          op: "reviewWordRevisions",
          nodeId: getDocumentRootId(),
          decision: command.action === "acceptAllRevisions" ? "accept" : "reject",
        },
      ]);
      activeRevisionIndex = -1;
      return;
    }
    if (command.action === "nextFootnote" || command.action === "showNotes") {
      const word = session.snapshot().metadata.word;
      const refs = word?.noteReferences ?? [];
      if (!refs.length) throw new DocumentError("InvalidOperation", "当前文档中没有脚注或尾注。");
      if (command.action === "nextFootnote") {
        activeNoteIndex = (activeNoteIndex + 1) % refs.length;
        const ref = refs[activeNoteIndex]!;
        const node = root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(ref.nodeId) + '"]');
        if (node) node.scrollIntoView({ block: "center" });
      } else {
        const ref = refs[Math.max(0, activeNoteIndex) % refs.length]!;
        const note = word?.notes?.find((n) => n.noteId === ref.noteId);
        if (note) editStory(note.storyId);
      }
      return;
    }
    if (command.action === "setOutlineLevel") {
      const paragraphs = selectedParagraphs();
      if (!paragraphs.length) throw new DocumentError("InvalidOperation", "请先选择段落。");
      commitWord(
        paragraphs.map((p) => ({
          op: "setWordParagraph",
          nodeId: p.dataset.nodeId!,
          outlineLevel: command.level,
          ...(command.level !== null && command.level <= 5
            ? { styleId: "Heading" + (command.level + 1) }
            : command.level === null
              ? { styleId: "Normal" }
              : {}),
        })),
      );
      return;
    }
    if (command.action === "paragraphMark") {
      const paragraphs = selectedParagraphs(),
        snapshot = session.snapshot();
      if (!paragraphs.length) throw new DocumentError("InvalidOperation", "请先选择正文段落。");
      savedSelection = bookmark(root, projection.ignored);
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: paragraphs.map((paragraph) => ({
            op: "formatWordParagraphMark",
            nodeId: paragraph.dataset.nodeId!,
            properties: { ...command.properties },
          })),
        }),
      );
      return;
    }
    if (command.action === "review") {
      reviewControls.open();
      return;
    }
    if (command.action === "listSettings") {
      listControls.open();
      return;
    }
    if (command.action === "editDrawingText") {
      drawingControls.editSelectedText();
      return;
    }
    if (
      command.action === "insertImage" ||
      command.action === "insertShape" ||
      command.action === "insertTextBox" ||
      command.action === "insertConnector" ||
      command.action === "drawingSettings" ||
      command.action === "selectionPane"
    ) {
      drawingControls.open(command.action);
      return;
    }
    if (
      command.action === "insertFootnote" ||
      command.action === "insertEndnote" ||
      command.action === "referenceSettings"
    ) {
      referenceControls.open(
        command.action === "insertFootnote"
          ? "footnote"
          : command.action === "insertEndnote"
            ? "endnote"
            : "settings",
      );
      return;
    }
    if (
      command.action === "insertLink" ||
      command.action === "bookmarks" ||
      command.action === "crossReference" ||
      command.action === "caption"
    ) {
      linkControls.open(
        command.action === "insertLink"
          ? "link"
          : command.action === "bookmarks"
            ? "bookmark"
            : command.action === "crossReference"
              ? "reference"
              : "caption",
      );
      return;
    }
    if (command.action === "insertChart" || command.action === "chartSettings") {
      chartControls.open(command.action === "insertChart");
      return;
    }
    if (command.action === "insertControl" || command.action === "controlSettings") {
      controlControls.open(command.action === "insertControl");
      return;
    }
    if (command.action === "insertEquation" || command.action === "equationSettings") {
      mathControls.open(command.action === "insertEquation");
      return;
    }
    if (command.action === "bringForward") {
      drawingControls.reorderSelected("forward");
      return;
    }
    if (command.action === "sendBackward") {
      drawingControls.reorderSelected("backward");
      return;
    }
    if (command.action === "groupDrawings") {
      drawingControls.groupOrUngroupSelected();
      return;
    }
    if (command.action === "sort") {
      toolsControls.openSort();
      return;
    }
    if (command.action === "textToTable") {
      toolsControls.openTextToTable();
      return;
    }
    if (command.action === "tableToText") {
      toolsControls.openTableToText();
      return;
    }
    if (command.action === "insertBlankPage") {
      toolsControls.insertBlankPage();
      return;
    }
    if (command.action === "insertDateTime") {
      toolsControls.openDateTime();
      return;
    }
    if (command.action === "tableAction") {
      toolsControls.runTableAction(command.operation);
      return;
    }
    if (command.action === "tableShading") {
      toolsControls.setTableCellShading(command.color);
      return;
    }
    if (command.action === "fontSettings") {
      fontControls.open();
      return;
    }
    if (command.action === "styleSettings") {
      styleControls.open();
      return;
    }
    if (command.action === "pageSettings") {
      pageControls.open();
      return;
    }
    if (command.action === "watermark") {
      watermarkControls.open();
      return;
    }
    if (command.action === "mainStory") {
      editStory();
      return;
    }
    if (command.action === "pageBreak") {
      const range = selectedRange();
      if (!range) return;
      mutate(range, () => {
        const breaker = frame!.createElement("br");
        breaker.dataset.wordBreak = "page";
        insert(range, breaker);
      });
      return;
    }
    if (command.action === "sectionBreak" || command.action === "pageNumber") {
      const paragraph = selectedParagraphs()[0];
      if (!paragraph) return;
      const snapshot = session.snapshot();
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: [
            command.action === "sectionBreak"
              ? { op: "splitWordSection", nodeId: paragraph.dataset.nodeId!, breakType: "nextPage" }
              : {
                  op: "insertWordField",
                  nodeId: paragraph.dataset.nodeId!,
                  instruction: " PAGE ",
                  cachedText: "1",
                },
          ],
        }),
      );
      return;
    }
    if (command.action === "insertTable" || command.action === "tableSettings") {
      tableControls.open(command.action === "insertTable");
      return;
    }
    if (["find", "replace", "goTo", "outline", "wordCount"].includes(command.action)) {
      openWordPanel(command.action as "find" | "replace" | "goTo" | "outline" | "wordCount");
      return;
    }
    if (command.action === "showMarks") {
      showMarks = command.visible;
      updateMarks();
      if (root.querySelector('[data-sdk-word-hidden="true"]')) void preview.settled();
      return;
    }
    if (command.action === "changeCase") {
      const range = selectedRange();
      if (!range) return;
      savedSelection = bookmark(root, projection.ignored);
      const transform = (text: string): string => {
        if (command.mode === "lower") return text.toLocaleLowerCase();
        if (command.mode === "upper") return text.toLocaleUpperCase();
        if (command.mode === "toggle") {
          let out = "";
          for (const ch of text) {
            const upper = ch.toLocaleUpperCase(),
              lower = ch.toLocaleLowerCase();
            out += ch === upper && upper !== lower ? lower : upper;
          }
          return out;
        }
        if (command.mode === "title") {
          let out = "",
            boundary = true;
          for (const ch of text) {
            if (/[\p{L}\p{N}]/u.test(ch)) {
              out += boundary ? ch.toLocaleUpperCase() : ch.toLocaleLowerCase();
              boundary = false;
            } else {
              out += ch;
              boundary = true;
            }
          }
          return out;
        }
        let out = "",
          sentenceStart = true;
        for (const ch of text) {
          if (/[.!?。！？\n\t]/.test(ch)) {
            out += ch;
            sentenceStart = true;
          } else if (/[\p{L}]/u.test(ch)) {
            out += sentenceStart ? ch.toLocaleUpperCase() : ch.toLocaleLowerCase();
            sentenceStart = false;
          } else {
            out += ch;
          }
        }
        return out;
      };
      const snapshot = session.snapshot();
      if (multiSelection.size > 0) {
        const multiOps = multiSelection.batchCaseOps(transform, session);
        if (multiOps.length) {
          session.commit(
            session.prepare({
              protocolVersion: 1,
              documentId: snapshot.manifest.documentId,
              baseRevision: snapshot.manifest.revision,
              operations: multiOps,
            }),
          );
          multiSelection.clear();
        }
        return;
      }
      const targetRanges: { nodeId: string; from: number; to: number }[] = [];
      if (range.collapsed) {
        const paragraph = selectedParagraphs()[0];
        if (!paragraph?.dataset.nodeId) return;
        const full = session.getNode(paragraph.dataset.nodeId)?.text ?? "";
        const caret = offsetAt(paragraph, range.startContainer, range.startOffset, projection.ignored);
        let from = caret,
          to = caret;
        while (from > 0 && /[\p{L}\p{N}_]/u.test(full[from - 1]!)) from--;
        while (to < full.length && /[\p{L}\p{N}_]/u.test(full[to]!)) to++;
        if (from === to) return;
        targetRanges.push({ nodeId: paragraph.dataset.nodeId, from, to });
      } else {
        const anchor = currentSource().textAnchor(range, session);
        if (!anchor || !(anchor.kind === "text" || anchor.kind === "text-set")) return;
        for (const item of anchor.kind === "text" ? [anchor] : anchor.ranges)
          if (item.to > item.from)
            targetRanges.push({ nodeId: item.nodeId, from: item.from, to: item.to });
      }
      const ops: DocumentOperation[] = [];
      for (const item of targetRanges) {
        const nodeText = session.getNode(item.nodeId)?.text ?? "";
        const original = nodeText.slice(item.from, item.to);
        const replaced = transform(original);
        if (replaced === original) continue;
        // Split at inline DOM text-node boundaries within the paragraph and
        // apply right-to-left so each run keeps its formatting cleanly.
        const paragraphEl = root.querySelector<HTMLElement>(
          '[data-node-id="' + CSS.escape(item.nodeId) + '"]',
        );
        const cuts = new Set<number>([item.from, item.to]);
        if (paragraphEl) {
          const walker = frame!.createTreeWalker(paragraphEl, 4);
          let cursor = 0;
          for (let textNode = walker.nextNode(); textNode; textNode = walker.nextNode()) {
            if (projection.ignored(textNode)) continue;
            const len = (textNode as Text).length;
            if (cursor > item.from && cursor < item.to) cuts.add(cursor);
            cursor += len;
            if (cursor > item.from && cursor < item.to) cuts.add(cursor);
          }
        }
        const sorted = [...cuts].sort((a, b) => a - b);
        const mapped = sorted.map((cut) => cut - item.from);
        if (replaced.length === original.length) {
          for (let i = sorted.length - 1; i > 0; i--) {
            const a = sorted[i - 1]!,
              b = sorted[i]!;
            const expectedText = nodeText.slice(a, b);
            const nextText = replaced.slice(mapped[i - 1]!, mapped[i]!);
            if (nextText !== expectedText)
              ops.push({ op: "replaceText", nodeId: item.nodeId, from: a, to: b, expectedText, text: nextText });
          }
        } else {
          ops.push({
            op: "replaceText",
            nodeId: item.nodeId,
            from: item.from,
            to: item.to,
            expectedText: original,
            text: replaced,
          });
        }
      }
      if (!ops.length) return;
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: ops,
        }),
      );
      return;
    }
    if (command.action === "clearFormat") {
      if (multiSelection.size > 0) {
        const snapshot = session.snapshot();
        const multiOps = multiSelection.batchResetOps(session);
        if (multiOps.length) {
          session.commit(
            session.prepare({
              protocolVersion: 1,
              documentId: snapshot.manifest.documentId,
              baseRevision: snapshot.manifest.revision,
              operations: multiOps,
            }),
          );
          multiSelection.clear();
        }
        return;
      }
      const paragraph = selectedParagraphs()[0],
        range = selectedRange();
      if (!paragraph || !range) return;
      savedSelection = bookmark(root, projection.ignored);
      if (range.collapsed) {
        typingStyles.clear();
        for (const [property, value] of Object.entries(
          getWordTextDefaults(session, paragraph.dataset.nodeId!),
        ))
          typingStyles.set(property, value);
        typingAnchor = JSON.stringify(savedSelection);
        notifyFormat();
        return;
      }
      const anchor = currentSource().textAnchor(range, session);
      if (!anchor || !(anchor.kind === "text" || anchor.kind === "text-set")) return;
      const snapshot = session.snapshot(),
        ranges = anchor.kind === "text" ? [anchor] : anchor.ranges;
      session.commit(
        session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: ranges.map((range) => ({
            op: "resetWordText",
            nodeId: range.nodeId,
            from: range.from,
            to: range.to,
            expectedText: range.quote,
            resetParagraph:
              range.from === 0 && range.to === session.getNode(range.nodeId)!.text.length,
          })),
        }),
      );
      return;
    }
    const paragraphs = selectedParagraphs();
    if (!paragraphs.length) return;
    savedSelection = bookmark(root, projection.ignored);
    const snapshot = session.snapshot(),
      operations: import("@doffi/core").DocumentOperation[] = [];
    const documentRoot = new DOMParser()
      .parseFromString(snapshot.html, "text/html")
      .querySelector<HTMLElement>('[data-office-kind="document"]')!.dataset.nodeId!;
    if (
      command.action === "find" ||
      command.action === "replace" ||
      command.action === "outline" ||
      command.action === "wordCount"
    )
      return;
    if (command.action === "defineStyle") {
      const current = snapshot.metadata.word?.styles.find(
        (style) => style.styleId === command.styleId,
      );
      const definition = current
        ? WordStyleSchema.parse(current)
        : {
            styleId: command.styleId,
            kind: "paragraph" as const,
            cssClass: "word-style-" + createOpaqueId().replaceAll("-", ""),
          };
      operations.push({
        op: "setWordStyle",
        nodeId: documentRoot,
        style: definition,
        runProperties: { ...command.properties },
      });
    } else if (command.action === "style") {
      const known = snapshot.metadata.word?.styles.find(
        (style) => style.styleId === command.styleId,
      );
      if (!known) {
        const accent1 = snapshot.metadata.word?.theme?.colors?.accent1
          ? "#" + snapshot.metadata.word.theme.colors.accent1
          : "#2f5496";
        const heading = /^Heading([1-9])$/.exec(command.styleId);
        const cssClass = "word-user-" + command.styleId.toLowerCase();
        const builtinPresets: Readonly<
          Record<
            string,
            {
              name: string;
              paragraph: Record<string, string>;
              run: Record<string, string>;
              outlineLevel?: number;
            }
          >
        > = {
          NoSpacing: {
            name: "无间隔",
            paragraph: { "margin-top": "0pt", "margin-bottom": "0pt", "line-height": "1" },
            run: {},
          },
          Title: {
            name: "标题",
            paragraph: { "margin-top": "0pt", "margin-bottom": "6pt" },
            run: { "font-size": "28pt", "font-weight": "400", color: "#1f1f1f" },
          },
          Subtitle: {
            name: "副标题",
            paragraph: { "margin-top": "0pt", "margin-bottom": "8pt" },
            run: { "font-size": "12pt", color: "#595959", "letter-spacing": "0.75pt" },
          },
          SubtleEmphasis: {
            name: "不明显强调",
            paragraph: {},
            run: { "font-style": "italic", color: "#595959" },
          },
          Emphasis: {
            name: "强调",
            paragraph: {},
            run: { "font-style": "italic" },
          },
          IntenseEmphasis: {
            name: "明显强调",
            paragraph: {},
            run: { "font-style": "italic", color: accent1 },
          },
          Strong: {
            name: "要点",
            paragraph: {},
            run: { "font-weight": "700" },
          },
          Quote: {
            name: "引用",
            paragraph: { "margin-top": "10pt", "margin-bottom": "8pt", "text-align": "center" },
            run: { "font-style": "italic", color: "#404040" },
          },
          IntenseQuote: {
            name: "明显引用",
            paragraph: {
              "margin-top": "12pt",
              "margin-bottom": "12pt",
              "margin-left": "28pt",
              "margin-right": "28pt",
              "text-align": "center",
              "border-top": `0.5pt solid ${accent1}`,
              "border-bottom": `0.5pt solid ${accent1}`,
            },
            run: { "font-style": "italic", color: accent1 },
          },
          BookTitle: {
            name: "书籍标题",
            paragraph: {},
            run: { "font-weight": "700", "font-style": "italic", "font-variant": "small-caps" },
          },
        };
        const preset = builtinPresets[command.styleId];
        operations.push({
          op: "setWordStyle",
          nodeId: documentRoot,
          style: {
            styleId: command.styleId,
            ...(preset ? { name: preset.name } : heading ? { name: "标题 " + heading[1] } : {}),
            kind: "paragraph",
            cssClass,
            ...(heading ? { outlineLevel: Number(heading[1]) - 1 } : {}),
          },
          paragraphProperties: preset
            ? preset.paragraph
            : {
                "margin-top": heading ? "12pt" : "0pt",
                "margin-bottom": heading ? "6pt" : "0pt",
                ...(heading ? { "break-after": "avoid" } : {}),
              },
          runProperties: preset
            ? preset.run
            : heading
              ? {
                  "font-size": Math.max(11, 20 - Number(heading[1]) * 2) + "pt",
                  "font-weight": "700",
                  color: Number(heading[1]) <= 4 ? accent1 : "#222222",
                }
              : { "font-size": "12pt", "font-weight": "400" },
        });
      }
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          styleId: command.styleId,
          clearDirectFormatting: true,
        });
    } else if (command.action === "paragraph") {
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          ...(Object.keys(command.properties).length ? { properties: { ...command.properties } } : {}),
          ...(command.outlineLevel !== undefined ? { outlineLevel: command.outlineLevel } : {}),
        });
    } else if (command.action === "list") {
      const presetKey = command.preset ?? (command.kind === "bullet" ? "disc" : "decimal");
      const numberingId =
        command.kind === "none"
          ? null
          : command.preset
            ? "word-user-" + command.kind + "-" + presetKey
            : "word-user-" + command.kind;
      if (
        numberingId &&
        !snapshot.metadata.word?.numbering.some((n) => n.numberingId === numberingId)
      ) {
        const bulletSymbols: Record<string, readonly [string, string, string]> = {
          disc: ["•", "◦", "▪"],
          circle: ["◦", "▪", "•"],
          square: ["▪", "•", "◦"],
        };
        const numFormats: Record<string, "decimal" | "lowerLetter" | "upperRoman"> = {
          decimal: "decimal",
          lowerLetter: "lowerLetter",
          upperRoman: "upperRoman",
        };
        const chosenBullets = bulletSymbols[presetKey] ?? bulletSymbols.disc!;
        const chosenNumFmt = numFormats[presetKey] ?? "decimal";
        operations.push({
          op: "setWordNumbering",
          nodeId: documentRoot,
          numberingId,
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            start: 1,
            format: command.kind === "bullet" ? ("bullet" as const) : chosenNumFmt,
            text:
              command.kind === "bullet"
                ? chosenBullets[level % 3]!
                : level === 0
                  ? "%1."
                  : Array.from({ length: level + 1 }, (_, n) => "%" + (n + 1)).join(".") + ".",
            suffix: "tab" as const,
            cssClass: "word-list-" + command.kind + "-" + presetKey + "-" + level,
          })),
        });
      }
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordList",
          nodeId: paragraph.dataset.nodeId!,
          numberingId,
          level: command.level ?? 0,
        });
    } else if (command.action === "indent") {
      for (const paragraph of paragraphs)
        operations.push({
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          properties: {
            "margin-left":
              Math.max(
                0,
                parseFloat(frame!.defaultView!.getComputedStyle(paragraph).marginLeft) * 0.75 +
                  command.direction * 24,
              ) + "pt",
          },
        });
    } else if (command.action === "paintFormat") {
      if (Object.keys(command.properties).length) {
        formatAppearance(
          new Map(
            Object.entries({
              ...command.properties,
              ...(command.properties["font-family"]
                ? Object.fromEntries(
                    ["ascii", "hAnsi", "eastAsia", "cs"].map((role) => [
                      "--word-font-" + role,
                      command.properties["font-family"]!,
                    ]),
                  )
                : {}),
            }),
          ),
        );
      }
      if (command.paragraphProperties && Object.keys(command.paragraphProperties).length) {
        const latest = session.snapshot();
        const paraOps: DocumentOperation[] = paragraphs.map((p) => ({
          op: "setWordParagraph",
          nodeId: p.dataset.nodeId!,
          properties: { ...command.paragraphProperties },
        }));
        if (paraOps.length) {
          session.commit(
            session.prepare({
              protocolVersion: 1,
              documentId: latest.manifest.documentId,
              baseRevision: latest.manifest.revision,
              operations: paraOps,
            }),
          );
        }
      }
      return;
    } else throw new DocumentError("InvalidOperation", "未知 Word 格式命令。");
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: snapshot.manifest.documentId,
        baseRevision: snapshot.manifest.revision,
        operations,
      }),
    );
  }
  for (const [label, alignment] of [
    ["左对齐", "left"],
    ["居中", "center"],
    ["右对齐", "right"],
  ] as const)
    button(label, () => align(alignment));
  button("撤销输入", () => {
    session.undo();
  });
  button("重做输入", () => {
    session.redo();
  });

  function clipboardRange(range: Range): {
    start: HTMLElement;
    end: HTMLElement;
    from: number;
    to: number;
    expectedText: string;
  } {
    if (!root) throw new DocumentError("InvalidOperation", "剪贴板选区缺少源故事。");
    const selector = "p,h1,h2,h3,h4,h5,h6";
    const owner = (node: Node) =>
      (node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest<HTMLElement>(
        selector,
      );
    const paragraphs = [...root.querySelectorAll<HTMLElement>(selector)].filter((p) =>
      range.intersectsNode(p),
    );
    const start = owner(range.startContainer) ?? paragraphs[0],
      end = owner(range.endContainer) ?? paragraphs.at(-1);
    if (!start || !end)
      throw new DocumentError("InvalidOperation", "剪贴板操作需要准确的段落选区。");
    const from = start.contains(range.startContainer)
        ? offsetAt(start, range.startContainer, range.startOffset, projection.ignored)
        : 0,
      to = end.contains(range.endContainer)
        ? offsetAt(end, range.endContainer, range.endOffset, projection.ignored)
        : sourceText(end, projection.ignored).length;
    return {
      start,
      end,
      from,
      to,
      expectedText: session
        .getNode(root.dataset.nodeId!)!
        .text.slice(
          offsetAt(root, start, 0, projection.ignored) + from,
          offsetAt(root, end, 0, projection.ignored) + to,
        ),
    };
  }

  function paste(event: ClipboardEvent): void {
    event.preventDefault();
    const pasteMode = pendingPasteMode ?? "keepSource";
    pendingPasteMode = undefined;
    if (!event.clipboardData || composing || !root) return;
    if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
    try {
      ensureBodyEditable();
    } catch (reason) {
      report(reason);
      return;
    }
    const raw = pasteMode === "plainText" ? "" : event.clipboardData.getData("text/html"),
      image =
        pasteMode === "plainText"
          ? undefined
          : Array.from(event.clipboardData?.files ?? []).find((file) =>
              /^image\/(?:png|jpeg|webp)$/.test(file.type),
            );
    if (image && !raw) {
      event.preventDefault();
      void drawingControls.insertImage(image).catch(report);
      return;
    }
    try {
      const text = event.clipboardData.getData("text/plain");
      if (raw.length > WORD_CLIPBOARD_BYTES || text.length > WORD_CLIPBOARD_BYTES)
        throw new DocumentError("ResourceLimitExceeded", "粘贴内容超过 64 MiB。");
      const template = document.createElement("template");
      if (raw) {
        template.innerHTML = raw;
        if (pasteMode === "mergeFormatting") {
          for (const el of template.content.querySelectorAll<HTMLElement>("*")) {
            el.removeAttribute("data-doffi-word-clipboard");
            el.removeAttribute("data-doffi-word-node");
            el.removeAttribute("data-word-style");
            el.removeAttribute("class");
            for (const prop of [
              "font-family",
              "font-size",
              "color",
              "background-color",
              "--word-font-ascii",
              "--word-font-hAnsi",
              "--word-font-eastAsia",
              "--word-font-cs",
              "--word-font-size-cs",
              "--word-run-shading",
            ])
              el.style.removeProperty(prop);
            if (!el.getAttribute("style")?.trim()) el.removeAttribute("style");
          }
        }
      } else
        text
          .replace(/\r\n?/g, "\n")
          .split("\n")
          .forEach((line, index) => {
            if (index) template.content.append(document.createElement("br"));
            template.content.append(document.createTextNode(line));
          });
      const format = pasteClipboardFormat(template.content, session),
        prefix = format.operations,
        resources = mergeClipboardResources(
          format.resources,
          pasteClipboardImages(template.content, session),
        );
      const cutId =
        pendingCut &&
        pendingCut.revision === session.snapshot().manifest.revision &&
        pendingCut.html === raw &&
        template.content
          .querySelector("[data-doffi-word-cut]")
          ?.getAttribute("data-doffi-word-cut") === pendingCut.token
          ? pendingCut.cutId
          : undefined;
      for (const node of template.content.querySelectorAll("[data-doffi-word-cut]"))
        node.removeAttribute("data-doffi-word-cut");
      for (const node of template.content.querySelectorAll("[data-node-id],[id]")) {
        if (!format.semantics) node.removeAttribute("data-node-id");
        node.removeAttribute("id");
      }
      const block = [...template.content.children].some((node) =>
        /^(?:p|h[1-6]|div|section|article|table|ul|ol)$/.test(node.localName),
      );
      if (!format.semantics) {
        const validation = session.prepare(
          {
            protocolVersion: 1,
            documentId: session.snapshot().manifest.documentId,
            baseRevision: revision,
            operations: [
              ...prefix,
              {
                op: "insertFragment",
                nodeId: root.dataset.nodeId!,
                position: "end",
                html: block ? template.innerHTML : "<p>" + template.innerHTML + "</p>",
              },
            ],
          },
          resources,
        );
        session.discard(validation);
      }
      const range = selectedRange();
      if (!range) return;
      const receiving = session.snapshot().metadata.word ? clipboardRange(range) : undefined;
      const start = receiving?.start,
        end = receiving?.end;
      if (
        format.semantics ||
        cutId ||
        (session.snapshot().metadata.word && start && end && start !== end) ||
        (block &&
          start &&
          end &&
          session.snapshot().metadata.word &&
          !template.content.querySelector("table,section,article"))
      ) {
        if (!start || !end) throw new DocumentError("InvalidOperation", "粘贴需要准确的段落选区。");
        const from = receiving!.from,
          to = receiving!.to,
          nodeId = start.dataset.nodeId!,
          snapshot = session.snapshot(),
          word = snapshot.metadata.word!,
          author = word.trackingAuthor ?? "",
          fold =
            start === end &&
            word.revisions.some((revision) => {
              if (revision.kind !== "insert" || revision.author !== author) return false;
              const node = start.querySelector<HTMLElement>(
                '[data-node-id="' + CSS.escape(revision.nodeId) + '"]',
              );
              if (!node) return false;
              const begin = offsetAt(start, node, 0, projection.ignored);
              return from >= begin && to <= begin + session.getNode(revision.nodeId)!.text.length;
            }),
          caret =
            (word.trackChanges && !fold ? to : from) +
            sourceText(template.content, () => false).length;
        const candidate = session.prepare(
          {
            protocolVersion: 1,
            documentId: snapshot.manifest.documentId,
            baseRevision: snapshot.manifest.revision,
            operations: [
              ...prefix,
              {
                op: block ? "pasteWordBlockContent" : "pasteWordInlineContent",
                nodeId,
                ...(start !== end ? { endNodeId: end.dataset.nodeId! } : {}),
                from,
                to,
                expectedText: receiving!.expectedText,
                html: template.innerHTML,
                semantics: format.semantics,
                ...(cutId ? { cutId } : {}),
              },
            ],
          },
          resources,
        );
        let landing = { nodeId, offset: caret, path: [] as number[] };
        if (block) {
          const beforeParent = session.getNode(session.getNode(nodeId)!.parentNodeId!)!,
            next = beforeParent.childNodeIds[beforeParent.childNodeIds.indexOf(nodeId) + 1],
            parent = candidate.model.getNode(beforeParent.nodeId)!,
            siblings = parent.childNodeIds.slice(parent.childNodeIds.indexOf(nodeId) + 1),
            until = next ? siblings.slice(0, siblings.indexOf(next)) : siblings,
            lastBlock = until.at(-2);
          if (lastBlock) {
            const walk = (id: string): string[] => {
                const node = candidate.model.getNode(id)!;
                return /^p$|^h[1-6]$/.test(node.tagName) ? [id] : node.childNodeIds.flatMap(walk);
              },
              last = walk(lastBlock).at(-1);
            if (last)
              landing = {
                nodeId: last,
                offset: candidate.model.getNode(last)!.text.length,
                path: [],
              };
          }
          const baseIds = new Set(
            [...session.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)].map(
              (match) => match[1]!,
            ),
          );
          const tails = new Set(candidate.mapping.textTransfers?.map((move) => move.targetNodeId));
          const walkInserted = (id: string): string[] => {
            const node = candidate.model.getNode(id)!;
            return /^p$|^h[1-6]$/.test(node.tagName)
              ? !baseIds.has(id) && !tails.has(id)
                ? [id]
                : []
              : node.childNodeIds.flatMap(walkInserted);
          };
          const last = walkInserted(root.dataset.nodeId!).at(-1);
          if (last)
            landing = {
              nodeId: last,
              offset: candidate.model.getNode(last)!.text.length,
              path: [],
            };
        } else if (start !== end) {
          const retained =
            candidate.model.getNode(nodeId) ?? candidate.model.getNode(end.dataset.nodeId!)!;
          landing = {
            nodeId: retained.nodeId,
            offset:
              retained.nodeId === nodeId
                ? retained.text.length
                : from + sourceText(template.content, () => false).length,
            path: [],
          };
        }
        committing = true;
        try {
          session.commit(candidate);
          pendingCut = undefined;
        } catch (error) {
          session.discard(candidate);
          throw error;
        } finally {
          committing = false;
        }
        refresh({ anchor: landing, focus: landing });
        return;
      }
      if (session.snapshot().metadata.word?.trackChanges && !block) {
        const start = (
            range.startContainer.nodeType === 1
              ? (range.startContainer as Element)
              : range.startContainer.parentElement
          )?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6"),
          end = (
            range.endContainer.nodeType === 1
              ? (range.endContainer as Element)
              : range.endContainer.parentElement
          )?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
        if (!start || start !== end)
          throw new DocumentError("UnsupportedFeature", "记录修订的行内粘贴需要限定在同一段落。");
        const from = offsetAt(start, range.startContainer, range.startOffset, projection.ignored),
          to = offsetAt(start, range.endContainer, range.endOffset, projection.ignored),
          nodeId = start.dataset.nodeId!,
          snapshot = session.snapshot(),
          word = snapshot.metadata.word!,
          author = word.trackingAuthor ?? "",
          fold = word.revisions.some((revision) => {
            if (revision.kind !== "insert" || revision.author !== author) return false;
            const node = start.querySelector<HTMLElement>(
              '[data-node-id="' + CSS.escape(revision.nodeId) + '"]',
            );
            if (!node) return false;
            const begin = offsetAt(start, node, 0, projection.ignored);
            return from >= begin && to <= begin + session.getNode(revision.nodeId)!.text.length;
          }),
          caret = (fold ? from : to) + sourceText(template.content, () => false).length,
          selection = {
            anchor: { nodeId, offset: caret, path: [] },
            focus: { nodeId, offset: caret, path: [] },
          };
        const candidate = session.prepare(
          {
            protocolVersion: 1,
            documentId: snapshot.manifest.documentId,
            baseRevision: snapshot.manifest.revision,
            operations: [
              ...prefix,
              {
                op: "trackWordInlineContent",
                nodeId,
                from,
                to,
                expectedText: session.getNode(nodeId)!.text.slice(from, to),
                html: template.innerHTML,
              },
            ],
          },
          resources,
        );
        committing = true;
        try {
          session.commit(candidate);
        } catch (error) {
          session.discard(candidate);
          throw error;
        } finally {
          committing = false;
        }
        refresh(selection);
        return;
      }
      mutate(
        range,
        () => {
          if (block) {
            paragraphBreak(range);
            const current = selectedRange()!,
              parent =
                current.startContainer.nodeType === 1
                  ? (current.startContainer as Element)
                  : current.startContainer.parentElement!;
            const paragraph = parent.closest(blockSelector);
            if (!paragraph)
              throw new DocumentError("UnsupportedFeature", "当前位置不支持区块粘贴。");
            const last = template.content.lastChild!;
            paragraph.before(template.content);
            select(last, last.childNodes.length);
          } else {
            const last = template.content.lastChild;
            deleteRange(range);
            range.insertNode(template.content);
            if (last)
              select(
                last.parentNode!,
                [...last.parentNode!.childNodes].indexOf(last as ChildNode) + 1,
              );
          }
        },
        false,
        resources,
        prefix,
      );
    } catch (reason) {
      report(reason);
    }
  }
  function copy(event: ClipboardEvent, cut: boolean): void {
    if (!root || !frame || !event.clipboardData) return;
    event.preventDefault();
    if (composing) return;
    if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
    if (multiSelection.size > 0) {
      const combined = multiSelection.plainText(session);
      if (combined) {
        event.clipboardData.setData("text/plain", combined);
        if (cut) {
          const snap = session.snapshot();
          const ops = multiSelection.batchDeleteOps(session);
          if (ops.length) {
            session.commit(
              session.prepare({
                protocolVersion: 1,
                documentId: snap.manifest.documentId,
                baseRevision: snap.manifest.revision,
                operations: ops,
              }),
            );
            multiSelection.clear();
          }
        }
        return;
      }
    }
    let range = selectedRange();
    const objects =
      !range || range.collapsed
        ? copyClipboardObjects(session, drawingControls.selectedNodeIds(), frame)
        : undefined;
    if (!objects && (!range || range.collapsed)) return;
    const holder = frame.createElement("div");
    let fragment: Node = objects ? objects.holder : projection.serializeRange(range!),
      ancestor = objects ? root : range!.commonAncestorContainer;
    if (ancestor.nodeType !== 1) ancestor = ancestor.parentNode!;
    while (ancestor !== root && root.contains(ancestor)) {
      // A selection within a paragraph is inline. Only explicitly selected
      // blocks or table structure carry block wrappers to the clipboard.
      if ((ancestor as Element).matches(blockSelector + ",section,article,div,ul,ol")) break;
      const wrapper = projection.shell(ancestor as Element);
      if (wrapper) {
        wrapper.appendChild(fragment);
        fragment = wrapper;
      }
      if ((ancestor as Element).matches("table")) break;
      ancestor = ancestor.parentNode!;
    }
    if (objects) holder.append(...objects.holder.childNodes);
    else holder.append(fragment);
    const source = holder;
    try {
      copyClipboardImages(source, viewModel());
      copyClipboardFormat(
        source,
        viewModel(),
        objects?.contextId ??
          (ancestor as HTMLElement).dataset.nodeId ??
          session.snapshot().metadata.word?.stories[0]?.rootNodeId ??
          root.dataset.nodeId!,
        objects?.complete ?? projection.completeClipboardNodes(range!),
        objects ? undefined : projection.clipboardSourceRanges(range!),
      );
      if (source.innerHTML.length > WORD_CLIPBOARD_BYTES)
        throw new DocumentError("ResourceLimitExceeded", "复制内容超过 64 MiB。");
    } catch (reason) {
      report(reason);
      return;
    }
    stripClipboardIdentities(source);
    pendingCut = undefined;
    if (cut && session.snapshot().metadata.word) {
      try {
        const objectIds = objects ? drawingControls.selectedNodeIds() : undefined;
        if (objectIds?.length) {
          const snapshot = session.snapshot(),
            cutId = "word-cut-" + createOpaqueId(),
            token = createOpaqueId();
          const candidate = session.prepare({
            protocolVersion: 1,
            documentId: snapshot.manifest.documentId,
            baseRevision: snapshot.manifest.revision,
            operations: [
              { op: "cutWordDrawings", nodeId: objectIds[0]!, nodeIds: [...objectIds], cutId },
            ],
          });
          committing = true;
          try {
            session.commit(candidate);
          } catch (reason) {
            session.discard(candidate);
            throw reason;
          } finally {
            committing = false;
          }
          const marker =
            source.firstElementChild ?? source.appendChild(frame.createElement("span"));
          marker.setAttribute("data-doffi-word-cut", token);
          pendingCut = {
            token,
            cutId,
            revision: session.snapshot().manifest.revision,
            html: source.innerHTML,
          };
          refresh();
          event.clipboardData.setData("text/html", source.innerHTML);
          event.clipboardData.setData("text/plain", sourceSelectionText(source));
          return;
        }
        const { start, end, from, to, expectedText } = clipboardRange(range!);
        const nodeId = start.dataset.nodeId!,
          endNodeId = end.dataset.nodeId!,
          snapshot = session.snapshot(),
          cutId = "word-cut-" + createOpaqueId(),
          token = createOpaqueId();
        const candidate = session.prepare({
          protocolVersion: 1,
          documentId: snapshot.manifest.documentId,
          baseRevision: snapshot.manifest.revision,
          operations: [
            {
              op: "cutWordContent",
              nodeId,
              ...(nodeId !== endNodeId ? { endNodeId } : {}),
              from,
              to,
              expectedText,
              cutId,
            },
          ],
        });
        const retained = candidate.model.getNode(nodeId) ?? candidate.model.getNode(endNodeId)!;
        const landing = {
          nodeId: retained.nodeId,
          offset: Math.min(from, retained.text.length),
          path: [] as number[],
        };
        committing = true;
        try {
          session.commit(candidate);
        } catch (reason) {
          session.discard(candidate);
          throw reason;
        } finally {
          committing = false;
        }
        const marker = source.firstElementChild ?? source.appendChild(frame.createElement("span"));
        marker.setAttribute("data-doffi-word-cut", token);
        pendingCut = {
          token,
          cutId,
          revision: session.snapshot().manifest.revision,
          html: source.innerHTML,
        };
        refresh({ anchor: landing, focus: landing });
      } catch (reason) {
        report(reason);
        return;
      }
    } else if (cut)
      mutate(range!, () => {
        deleteRange(range!);
        select(range!.startContainer, range!.startOffset);
      });
    event.clipboardData.setData("text/html", source.innerHTML);
    event.clipboardData.setData("text/plain", sourceSelectionText(source));
  }
  function changeListLevel(direction: -1 | 1): void {
    const snapshot = session.snapshot(),
      definitions = new Map<string, import("@doffi/core").WordMetadata["numbering"][number]>(),
      operations: import("@doffi/core").DocumentOperation[] = [];
    for (const paragraph of selectedParagraphs()) {
      const numberingId = paragraph.dataset.wordNumbering;
      if (!numberingId) continue;
      const current = Number(paragraph.dataset.wordLevel ?? 0),
        level = Math.min(8, current + direction);
      if (level === current) continue;
      if (level < 0) {
        operations.push({
          op: "setWordList",
          nodeId: paragraph.dataset.nodeId!,
          numberingId: null,
        });
        continue;
      }
      const source = snapshot.metadata.word!.numbering.find(
        (item) => item.numberingId === numberingId,
      )!;
      let definition = definitions.get(numberingId);
      if (
        !source.levels.some((item) => item.level === level) &&
        !definition?.levels.some((item) => item.level === level)
      ) {
        definition ??= JSON.parse(
          JSON.stringify(source),
        ) as import("@doffi/core").WordMetadata["numbering"][number];
        const base = source.levels.find((item) => item.level === current) ?? source.levels[0]!;
        definition.levels.push({
          ...base,
          level,
          cssClass: "number-level-" + createOpaqueId(),
          text:
            base.format === "bullet"
              ? base.text
              : Array.from({ length: level + 1 }, (_, n) => "%" + (n + 1)).join(".") + ".",
          start: 1,
        });
        definitions.set(numberingId, definition);
      }
      const style = frame!.defaultView!.getComputedStyle(paragraph);
      operations.push(
        { op: "setWordList", nodeId: paragraph.dataset.nodeId!, numberingId, level },
        {
          op: "setWordParagraph",
          nodeId: paragraph.dataset.nodeId!,
          properties: {
            "margin-left":
              Math.max(
                0,
                Math.round(parseFloat(style.marginLeft) * 0.75 * 100) / 100 + direction * 24,
              ) + "pt",
            "text-indent": Math.round(parseFloat(style.textIndent) * 0.75 * 100) / 100 + "pt",
          },
        },
      );
    }
    if (!operations.length) return;
    const article = new DOMParser()
      .parseFromString(snapshot.html, "text/html")
      .querySelector<HTMLElement>('[data-office-kind="document"]')!;
    savedSelection = root ? bookmark(root, projection.ignored) : undefined;
    session.commit(
      session.prepare({
        protocolVersion: 1,
        documentId: snapshot.manifest.documentId,
        baseRevision: snapshot.manifest.revision,
        operations: [
          ...[...definitions.values()].map((definition) => ({
            op: "setWordNumbering" as const,
            nodeId: article.dataset.nodeId!,
            numberingId: definition.numberingId,
            copyFromNumberingId: definition.numberingId,
            levels: definition.levels,
          })),
          ...operations,
        ],
      }),
    );
  }
  function keydown(event: KeyboardEvent): void {
    if (!root || composing) return;
    if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
    if (event.key === "Escape") {
      if (multiSelection.size > 0) {
        event.preventDefault();
        multiSelection.clear();
        notifyFormat();
        return;
      }
      if (drawTable.mode() !== "off") {
        event.preventDefault();
        drawTable.setMode("off");
        return;
      }
      if (root.dataset.sdkWordTextStory || activeStoryId) {
        event.preventDefault();
        editStory();
        return;
      }
    }
    if ((event.key === "Backspace" || event.key === "Delete") && multiSelection.size > 0) {
      event.preventDefault();
      try {
        ensureBodyEditable();
        const snap = session.snapshot();
        const ops = multiSelection.batchDeleteOps(session);
        if (ops.length) {
          session.commit(
            session.prepare({
              protocolVersion: 1,
              documentId: snap.manifest.documentId,
              baseRevision: snap.manifest.revision,
              operations: ops,
            }),
          );
        }
        multiSelection.clear();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (event.key === "F9") {
      event.preventDefault();
      try {
        options.onUpdateFields?.();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    const key = event.key.toLowerCase();
    const mod = event.ctrlKey || event.metaKey;
    if (event.altKey && event.shiftKey && !mod && (key === "x" || key === "i")) {
      event.preventDefault();
      try {
        if (key === "x") academicControls.openMarkIndexEntryDialog();
        else academicControls.openMarkToaCitationDialog();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && event.altKey && key === "v") {
      event.preventDefault();
      try {
        wordCommand({ type: "word", action: "pasteSpecial" });
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && event.altKey && ["1", "2", "3"].includes(key)) {
      event.preventDefault();
      try {
        wordCommand({ type: "word", action: "style", styleId: "Heading" + key });
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && event.shiftKey && key === "n") {
      event.preventDefault();
      try {
        wordCommand({ type: "word", action: "style", styleId: "Normal" });
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && event.shiftKey && key === "c") {
      event.preventDefault();
      const st = formatState();
      shortcutCopiedFormat = {
        run: {
          "font-weight": st.bold ? "700" : "400",
          "font-style": st.italic ? "italic" : "normal",
          ...(st.fontSize ? { "font-size": st.fontSize + "pt" } : {}),
          ...(st.fontFamily ? { "font-family": st.fontFamily } : {}),
          ...(st.color ? { color: st.color } : {}),
        },
        paragraph: st.alignment ? { "text-align": st.alignment } : {},
      };
      return;
    }
    if (mod && !event.altKey && !event.shiftKey && ["1", "2", "5"].includes(key)) {
      event.preventDefault();
      try {
        const lh = key === "1" ? "1" : key === "2" ? "2" : "1.5";
        wordCommand({
          type: "word",
          action: "paragraph",
          properties: { "line-height": lh, "--word-line-rule": "auto" },
        });
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && event.shiftKey && key === "v") {
      event.preventDefault();
      if (shortcutCopiedFormat) {
        try {
          const copied = shortcutCopiedFormat;
          shortcutCopiedFormat = undefined;
          wordCommand({
            type: "word",
            action: "paintFormat",
            properties: copied.run,
            ...(Object.keys(copied.paragraph).length ? { paragraphProperties: copied.paragraph } : {}),
          });
        } catch (reason) {
          report(reason);
        }
        return;
      }
      pendingPasteMode = "plainText";
      void executeClipboard(
        root,
        () => {
          root?.focus();
          if (root) restoreBookmark(root, savedSelection, projection.ignored);
        },
        "paste",
        () => !disposed && !composing,
        "plainText",
      ).catch((reason) => {
        pendingPasteMode = undefined;
        report(reason);
      });
      return;
    }
    if (mod && event.key === "Enter") {
      event.preventDefault();
      try {
        wordCommand({ type: "word", action: "pageBreak" });
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && ["f", "h", "g", "k", "p"].includes(key)) {
      event.preventDefault();
      try {
        if (key === "f") openWordPanel("find");
        else if (key === "h") openWordPanel("replace");
        else if (key === "g") openWordPanel("goTo");
        else if (key === "k") wordCommand({ type: "word", action: "insertLink" });
        else if (key === "p") options.onPrint?.();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && (event.key === "]" || event.key === "[")) {
      event.preventDefault();
      try {
        const currentSize = formatState().fontSize ?? 12;
        const nextSize = Math.max(1, Math.min(1638, currentSize + (event.key === "]" ? 1 : -1)));
        format("font-size", nextSize + "pt");
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (mod && ["z", "y", "b", "i", "u", "e", "l", "r", "j"].includes(key)) {
      event.preventDefault();
      try {
        if (key === "z" || key === "y") {
          if (event.shiftKey || key === "y") session.redo();
          else session.undo();
        } else if (["e", "l", "r", "j"].includes(key))
          align(key === "e" ? "center" : key === "l" ? "left" : key === "r" ? "right" : "justify");
        else toggle(key === "b" ? "bold" : key === "i" ? "italic" : "underline");
      } catch (reason) {
        report(reason);
      }
      return;
    }
    const range = selectedRange();
    if (!range) return;
    if (event.key === "Enter") {
      event.preventDefault();
      try {
        ensureBodyEditable();
      } catch (reason) {
        report(reason);
        return;
      }
      if (!event.shiftKey && commitLocalParagraphBreak(range)) return;
      if (event.shiftKey && commitLocalBlockMutation(range, () => lineBreak(range))) return;
      mutate(
        range,
        () => (event.shiftKey ? lineBreak(range) : paragraphBreak(range)),
        !event.shiftKey,
      );
    }
    if (event.key === "Tab") {
      const parent =
        range.startContainer.nodeType === 1
          ? (range.startContainer as Element)
          : range.startContainer.parentElement;
      const cell = parent?.closest("td,th"),
        table = cell?.closest<HTMLElement>("table"),
        tableCells = table
          ? [...table.querySelectorAll("td,th")].filter(
              (node) => !projection.ignored(node) && !node.hasAttribute("data-word-grid-gap"),
            )
          : [],
        cells = [...root.querySelectorAll("td,th")].filter(
          (node) => !projection.ignored(node) && !node.hasAttribute("data-word-grid-gap"),
        );
      if (cell && cells.includes(cell)) {
        event.preventDefault();
        if (!event.shiftKey && table?.dataset.nodeId && tableCells.at(-1) === cell) {
          try {
            ensureBodyEditable();
            const rowCount = table.querySelectorAll("tr").length;
            const snap = session.snapshot();
            session.commit(
              session.prepare({
                protocolVersion: 1,
                documentId: snap.manifest.documentId,
                baseRevision: snap.manifest.revision,
                operations: [
                  {
                    op: "editWordTable",
                    nodeId: table.dataset.nodeId,
                    change: { kind: "insertRows", at: rowCount, count: 1 },
                  },
                ],
              }),
            );
            const updatedTable = root?.querySelector<HTMLElement>(
              '[data-node-id="' + CSS.escape(table.dataset.nodeId) + '"]',
            );
            const lastRowFirstCell = updatedTable?.querySelector("tr:last-child > td, tr:last-child > th");
            if (lastRowFirstCell) select(...caretAt(lastRowFirstCell, 0, projection.ignored));
          } catch (error) {
            report(error);
          }
          return;
        }
        const next = cells[cells.indexOf(cell) + (event.shiftKey ? -1 : 1)];
        if (next) select(...caretAt(next, 0, projection.ignored));
      } else if (parent?.closest("[data-word-numbering]")) {
        event.preventDefault();
        try {
          ensureBodyEditable();
          changeListLevel(event.shiftKey ? -1 : 1);
        } catch (error) {
          report(error);
        }
      }
    }
  }
  function beforeinput(event: InputEvent): void {
    if (!root) return;
    if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
    if (isBodyProtected()) {
      event.preventDefault();
      try {
        ensureBodyEditable();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    let range = selectedRange();
    const target = event.getTargetRanges?.()[0];
    if (target) {
      const native = frame!.createRange();
      native.setStart(target.startContainer, target.startOffset);
      native.setEnd(target.endContainer, target.endOffset);
      // Browsers can canonicalize a run-start caret onto the preceding run's
      // end. Equal text positions retain the user's explicit source context.
      if (
        !(
          event.inputType.startsWith("insert") &&
          range?.collapsed &&
          native.collapsed &&
          (range.startContainer === native.startContainer
            ? range.startOffset === native.startOffset
            : offsetAt(root, range.startContainer, range.startOffset, projection.ignored) ===
              offsetAt(root, native.startContainer, native.startOffset, projection.ignored))
        )
      )
        range = native;
    }
    if (!range || !root.contains(range.commonAncestorContainer)) {
      event.preventDefault();
      return;
    }
    if (composing || event.isComposing || event.inputType === "insertCompositionText") {
      if (localComposition) {
        if (range.startContainer !== localComposition.target.leaf || range.endContainer !== localComposition.target.leaf)
          localComposition.outside = true;
        return;
      }
      if (localBlockComposition) {
        if (
          !localBlockComposition.block.contains(range.startContainer) ||
          !localBlockComposition.block.contains(range.endContainer)
        )
          localBlockComposition.outside = true;
        return;
      }
      pending = inputStep(root, range, projection.ignored);
      wholeStoryReplacement ||=
        pending.from === 0 &&
        pending.to > 0 &&
        pending.to === sourceText(root, projection.ignored).length;
      return;
    }
    event.preventDefault();
    if (event.inputType === "historyUndo" || event.inputType === "historyRedo") {
      try {
        if (event.inputType === "historyUndo") session.undo();
        else session.redo();
      } catch (reason) {
        report(reason);
      }
      return;
    }
    if (["insertText", "insertReplacementText"].includes(event.inputType)) {
      const local = localRange(range);
      if (local && commitLocalText(local, event.data ?? "")) return;
      const insertAction = () => {
        let content: Node = frame!.createTextNode(event.data ?? "");
        if (typingStyles.size) {
          const span = frame!.createElement("span");
          for (const [property, value] of typingStyles) span.style.setProperty(property, value);
          span.append(content);
          content = span;
        }
        insert(range!, content);
      };
      if (commitLocalBlockMutation(range, insertAction)) return;
      mutate(range, insertAction);
    } else if (event.inputType.startsWith("delete")) {
      if (range.collapsed) range = deletionRange(range, event.inputType);
      const local = localRange(range);
      if (local && commitLocalText(local, "")) return;
      const deleteAction = () => {
        deleteRange(range!);
        select(range!.startContainer, range!.startOffset);
      };
      if (commitLocalBlockMutation(range, deleteAction)) return;
      mutate(range, deleteAction);
    } else if (event.inputType === "insertParagraph") {
      if (commitLocalParagraphBreak(range)) return;
      mutate(range, () => paragraphBreak(range!), true);
    } else if (event.inputType === "insertLineBreak") {
      if (commitLocalBlockMutation(range, () => lineBreak(range!))) return;
      mutate(range, () => lineBreak(range!), false);
    } else
      report(new DocumentError("UnsupportedFeature", "当前不支持此输入操作：" + event.inputType));
  }
  function updateMarks(): void {
    clearMarks();
    clearMarks = () => {};
    if (!root) return;
    projection.setViewAttribute(root, "data-doffi-show-marks", showMarks ? "" : null);
    if (showMarks)
      clearMarks = showWordWhitespace(
        root,
        projection,
        options.limits?.maxNodes ?? DEFAULT_RENDER_LIMITS.maxNodes,
      );
  }
  function activate(source: HTMLElement): void {
    if (!root || !frame) return;
    const inPlace = !!root.dataset.sdkWordTextStory;
    if (inPlace)
      for (const node of [root, ...root.querySelectorAll<HTMLElement>("[data-sdk-word-text-node]")]) {
        const id = node.dataset.sdkWordTextNode;
        if (id) projection.setViewAttribute(node, "data-node-id", id);
      }
    const reviewStyle = frame.createElement("style");
    if (revisionDisplay === "simple") frame.documentElement.dataset.wordReviewView = "simple";
    else delete frame.documentElement.dataset.wordReviewView;
    for (const paper of frame.querySelectorAll<HTMLElement>(".sdk-paper")) {
      if (showGridlines) paper.dataset.sdkGridlines = "true";
      else delete paper.dataset.sdkGridlines;
    }
    reviewStyle.textContent =
      '[data-sdk-word-revision="insert"]{background:#dff7e5;text-decoration:underline}[data-sdk-word-revision="delete"]{background:#ffe3e3;text-decoration:line-through}[data-sdk-word-revision="format"]{outline:1px dotted #827600}[data-sdk-word-text-review="insert"]{background:#dff7e5!important}[data-sdk-word-text-review="delete"]{background:#ffe3e3!important}' +
      (revisionDisplay === "final" || revisionDisplay === "simple"
        ? '[data-sdk-word-deleted]{display:none!important}[data-sdk-word-revision="insert"]{background:transparent;text-decoration:none}[data-sdk-word-text-review="insert"]{color:var(--sdk-word-authored-color)!important;background:var(--sdk-word-authored-background)!important;text-decoration-line:var(--sdk-word-authored-decoration)!important}'
        : revisionDisplay === "original"
          ? '[data-sdk-word-inserted]{display:none!important}[data-sdk-word-revision="delete"]{background:transparent;text-decoration:none}[data-sdk-word-text-review="delete"]{color:var(--sdk-word-authored-color)!important;background:var(--sdk-word-authored-background)!important;text-decoration-line:var(--sdk-word-authored-decoration)!important}'
          : "");
    frame.head.append(reviewStyle);
    viewControls.signal.addEventListener("abort", () => reviewStyle.remove(), { once: true });
    for (const item of session.snapshot().metadata.word?.revisions ?? []) {
      const node = root.querySelector<HTMLElement>(
        '[data-node-id="' + CSS.escape(item.nodeId) + '"]',
      );
      if (node) {
        projection.setViewAttribute(
          node,
          "data-sdk-word-revision",
          ["moveTo", "insert", "rowInsert", "cellInsert", "nativeInsert"].includes(item.kind)
            ? "insert"
            : ["moveFrom", "delete", "rowDelete", "cellDelete"].includes(item.kind)
              ? "delete"
              : item.kind,
        );
        if (["moveTo", "insert", "rowInsert", "cellInsert", "nativeInsert"].includes(item.kind))
          projection.setViewAttribute(node, "data-sdk-word-inserted", "true");
        if (["delete", "moveFrom", "rowDelete", "cellDelete"].includes(item.kind)) {
          projection.setViewAttribute(node, "data-sdk-word-deleted", "true");
          projection.setViewAttribute(node, "contenteditable", "false");
        }
      }
    }
    projectWordColumnReview(
      root,
      session.snapshot().metadata.word,
      revisionDisplay === "simple" ? "final" : revisionDisplay,
      projection,
      options.limits?.maxNodes ?? DEFAULT_RENDER_LIMITS.maxNodes,
    );
    drawingControls.bind(root, projection, viewControls.signal);
    bindWordTableResize(root, session, report, viewControls.signal);
    chartControls.bind(root, viewControls.signal);
    controlControls.bind(root, viewControls.signal);
    mathControls.bind(root, viewControls.signal);
    bindWordSelectionScroll(stage, preview.element, root, {
      signal: viewControls.signal,
      enabled: () => !composing && !disposed,
      ignored: projection.ignored,
      changed() {
        if (root) savedSelection = bookmark(root, projection.ignored);
        notifyFormat();
      },
    });
    root.contentEditable = "true";
    root.setAttribute("data-office-editor", "");
    root.setAttribute("role", "textbox");
    root.setAttribute("aria-label", "文档正文");
    root.setAttribute("aria-multiline", "true");
    root.spellcheck = false;
    for (const marker of root.querySelectorAll<HTMLElement>(".sdk-number-marker,[data-word-tab]"))
      marker.contentEditable = "false";
    // Noneditable marker text corrupts Chromium's native composition offsets:
    // later preedit updates can target the number instead of the new paragraph.
    // Keep the same visible label without adding text to the input DOM.
    for (const marker of root.querySelectorAll<HTMLElement>(".sdk-number-marker")) {
      if (!projection.ignored(marker)) continue;
      const picBullet = marker.querySelector<HTMLImageElement>("img.sdk-picture-bullet");
      if (picBullet) {
        marker.replaceChildren(picBullet);
        continue;
      }
      marker.setAttribute("data-sdk-number-text", marker.textContent ?? "");
      marker.replaceChildren();
    }
    if (inPlace) projection.captureInstance(root, source);
    else projection.capture(root, source);
    if (inPlace) frame.addEventListener("pointerdown", event => {
      if (!composing && root && !root.contains(event.target as Node)) editStory();
    }, { signal: viewControls.signal, capture: true });
    updateMarks();
    bindWordLineSelection(frame, root, {
      signal: viewControls.signal,
      enabled: () => !disposed && !composing,
      ignored: projection.ignored,
      layout: () => preview.layout(),
      setup: () => wordMetadata().pageSetup,
      changed() {
        if (root) savedSelection = bookmark(root, projection.ignored);
        notifyFormat();
      },
    });
    if (!frame.querySelector("style[data-sdk-input]")) {
      const viewStyle = frame.createElement("style");
      viewStyle.setAttribute("data-sdk-input", "");
      viewStyle.textContent =
        '[data-office-editor][data-doffi-show-marks] :is(p,h1,h2,h3,h4,h5,h6)::after{content:"¶";color:var(--sdk-word-mark-color,#8a9ab0);font-family:var(--sdk-word-mark-font-family,inherit);font-size:var(--sdk-word-mark-font-size,inherit);font-weight:var(--sdk-word-mark-font-weight,normal);font-style:var(--sdk-word-mark-font-style,normal);text-decoration-line:var(--sdk-word-mark-text-decoration-line,none);text-decoration-style:var(--sdk-word-mark-text-decoration-style,solid);position:absolute;pointer-events:none}[data-office-editor] .sdk-space-mark{position:relative}[data-office-editor][data-doffi-show-marks] .sdk-space-mark::after{content:attr(data-sdk-space-mark);position:absolute;left:0;top:0;color:#8a9ab0;pointer-events:none}[data-office-editor][data-doffi-show-marks] [data-word-tab]::after{content:"→";color:#8a9ab0;position:absolute;left:0;pointer-events:none}[data-office-editor]:focus{outline:none}[data-office-editor]{min-height:100px}[data-office-editor] [data-word-tab]{user-select:all;position:relative}[data-office-editor] .sdk-number-marker::before{content:attr(data-sdk-number-text)}';
      frame.head.append(viewStyle);
      viewStyle.textContent += '[data-sdk-word-text-story][data-office-editor]{min-height:0}';
    }
    if (!root.querySelector(blockSelector)) {
      const first = wordMetadata().sections[0]!.rootNodeId;
      const target =
        first === root.dataset.nodeId
          ? (root.querySelector(".sdk-page-flow") ?? root)
          : (root.querySelector('[data-node-id="' + CSS.escape(first) + '"]') ?? root);
      const paragraph = frame.createElement("p");
      paragraph.append(...target.childNodes);
      target.append(paragraph);
      if (!paragraph.childNodes.length) {
        const filler = frame.createElement("br");
        projection.markDerived(filler);
        paragraph.append(filler);
      }
    }
    root.addEventListener("beforeinput", beforeinput as EventListener, {
      signal: viewControls.signal,
    });
    frame.addEventListener(
      "contextmenu",
      (event: MouseEvent) => {
        if (event.shiftKey || composing || !root) return;
        event.preventDefault();
        const target = event.target as Element | null;
        const objectEl = target?.closest<HTMLElement>("[data-sdk-word-object]");
        const tableCell = target?.closest<HTMLElement>("td,th");
        const iframeRect = preview.element.getBoundingClientRect();
        const hostX = iframeRect.left + event.clientX * zoom;
        const hostY = iframeRect.top + event.clientY * zoom;
        const items: WordContextMenuItem[] = [];
        const runClipboard = (action: "copy" | "cut" | "paste", pasteMode?: WordPasteMode) => {
          const expected = revision,
            sel = JSON.stringify(bookmark(root!, projection.ignored));
          pendingPasteMode = action === "paste" ? pasteMode : undefined;
          void executeClipboard(
            root!,
            () => {
              root?.focus();
              if (root) restoreBookmark(root, savedSelection, projection.ignored);
            },
            action,
            () =>
              !disposed &&
              !composing &&
              revision === expected &&
              (!root || JSON.stringify(bookmark(root, projection.ignored)) === sel),
            pasteMode,
          ).catch((reason) => {
            pendingPasteMode = undefined;
            report(reason);
          });
        };
        if (objectEl?.dataset.sdkWordObject) {
          const id = objectEl.dataset.sdkWordObject;
          if (!drawingControls.selectedNodeIds().includes(id)) drawingControls.selectByNodeId(id);
          const drawing = session
            .snapshot()
            .metadata.word?.drawings?.find((item) => item.nodeId === id);
          items.push(
            { label: "剪切", run: () => runClipboard("cut") },
            { label: "复制", run: () => runClipboard("copy") },
            { label: "删除对象", run: () => drawingControls.removeSelected() },
            { separator: true },
          );
          if (drawing?.kind === "chart")
            items.push({ label: "编辑图表…", run: () => chartControls.open(false) });
          if (drawing?.kind === "shape" || drawing?.kind === "textBox")
            items.push({ label: "编辑文字", run: () => drawingControls.editSelectedText() });
          items.push(
            { label: "前移一层", run: () => drawingControls.reorderSelected("forward") },
            { label: "后移一层", run: () => drawingControls.reorderSelected("backward") },
            { label: "设置对象格式…", run: () => drawingControls.open("drawingSettings") },
            { label: "选择窗格", run: () => drawingControls.open("selectionPane") },
          );
        } else {
          const hasTextSelection = Boolean(selectedRange() && !selectedRange()!.collapsed);
          items.push(
            { label: "剪切", disabled: !hasTextSelection, run: () => runClipboard("cut") },
            { label: "复制", disabled: !hasTextSelection, run: () => runClipboard("copy") },
            { label: "粘贴（保留源格式）", run: () => runClipboard("paste", "keepSource") },
            { label: "合并格式粘贴", run: () => runClipboard("paste", "mergeFormatting") },
            { label: "仅保留文本粘贴", run: () => runClipboard("paste", "plainText") },
            { separator: true },
            { label: "字体…", run: () => fontControls.open() },
            { label: "拼音指南…", disabled: !hasTextSelection, run: () => parityControls.openRubyDialog() },
            { label: "带圈字符…", run: () => parityControls.openEnclosedCharDialog() },
            { label: "首字下沉…", run: () => parityControls.openDropCapDialog() },
            { label: "排序…", run: () => toolsControls.openSort() },
          );
          if (tableCell) {
            items.push(
              { separator: true },
              { label: "在上方插入行", run: () => toolsControls.runTableAction("insertRowAbove") },
              { label: "在下方插入行", run: () => toolsControls.runTableAction("insertRowBelow") },
              { label: "在左侧插入列", run: () => toolsControls.runTableAction("insertColLeft") },
              { label: "在右侧插入列", run: () => toolsControls.runTableAction("insertColRight") },
              { label: "删除行", run: () => toolsControls.runTableAction("deleteRow") },
              { label: "删除列", run: () => toolsControls.runTableAction("deleteCol") },
              { label: "拆分表格", run: () => toolsControls.runTableAction("splitTable") },
              { label: "插入公式…", run: () => parityControls.openTableFormulaDialog() },
              { label: "表格转换成文本…", run: () => toolsControls.openTableToText() },
              { label: "表格属性…", run: () => tableControls.open(false) },
            );
          }
        }
        contextMenu.open(hostX, hostY, items);
      },
      { signal: viewControls.signal },
    );
    frame.addEventListener(
      "dblclick",
      (event) => {
        if (composing) return;
        const target = event.target as Element | null;
        let pageStoryEl = target?.closest<HTMLElement>("[data-sdk-page-story-id]") ?? null;
        if (!pageStoryEl && frame) {
          for (const candidate of frame.querySelectorAll<HTMLElement>("[data-sdk-page-story-id]")) {
            const rect = candidate.getBoundingClientRect();
            if (
              rect.width > 0 &&
              rect.height > 0 &&
              event.clientX >= rect.left &&
              event.clientX <= rect.right &&
              event.clientY >= rect.top &&
              event.clientY <= rect.bottom
            ) {
              pageStoryEl = candidate;
              break;
            }
          }
        }
        const pageStoryId = pageStoryEl?.dataset.sdkPageStoryId;
        if (
          pageStoryId &&
          session
            .snapshot()
            .metadata.word?.stories.some(
              (story) => story.storyId === pageStoryId && (story.kind === "header" || story.kind === "footer"),
            )
        ) {
          event.preventDefault();
          editStory(pageStoryId);
          return;
        }
        const storyId = target?.closest<HTMLElement>("[data-sdk-word-note-story]")?.dataset
          .sdkWordNoteStory;
        if (
          storyId &&
          session
            .snapshot()
            .metadata.word?.stories.some(
              (story) => story.storyId === storyId && ["footnote", "endnote"].includes(story.kind),
            )
        ) {
          event.preventDefault();
          editStory(storyId);
        }
      },
      { signal: viewControls.signal },
    );
    root.addEventListener(
      "input",
      () => {
        if (!root || disposed) return;
        if (pending) {
          const edits = inputProofs(root, pending, projection.ignored);
          proofs.push(...edits);
          const rootEdit = edits.find((edit) => edit.nodeId === root!.dataset.nodeId);
          if (rootEdit)
            compositionInsertion = {
              from: rootEdit.from,
              to: rootEdit.from + rootEdit.text.length,
            };
        }
        pending = undefined;
        if (!composing) flush();
      },
      { signal: viewControls.signal },
    );
    root.addEventListener("keydown", keydown, { signal: viewControls.signal });
    drawTable.bind(frame, root, viewControls.signal);
    root.addEventListener(
      "pointerdown",
      (event) => {
        if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
        if (!event.ctrlKey && !event.metaKey && multiSelection.size > 0) {
          multiSelection.clear();
          notifyFormat();
        }
      },
      { signal: viewControls.signal },
    );
    const captureMultiRange = (event: MouseEvent | PointerEvent) => {
      if (!(event.ctrlKey || event.metaKey) || !frame || !root) return;
      const range = selectedRange();
      if (!range || range.collapsed) return;
      if (multiSelection.addFromDomRange(range, frame, session, viewModel)) {
        multiSelection.paint(frame, root, projection.ignored);
        notifyFormat();
      }
    };
    frame.addEventListener("pointerup", captureMultiRange, { signal: viewControls.signal });
    frame.addEventListener("dblclick", captureMultiRange, { signal: viewControls.signal });
    root.addEventListener("paste", paste as EventListener, { signal: viewControls.signal });
    root.addEventListener(
      "copy",
      ((event: ClipboardEvent) => copy(event, false)) as EventListener,
      { signal: viewControls.signal },
    );
    root.addEventListener("cut", ((event: ClipboardEvent) => copy(event, true)) as EventListener, {
      signal: viewControls.signal,
    });
    root.addEventListener(
      "drop",
      (event) => {
        event.preventDefault();
        const image = Array.from(event.dataTransfer?.files ?? []).find((file) =>
          /^image\/(?:png|jpeg|webp)$/.test(file.type),
        );
        if (image) {
          void drawingControls.insertImage(image).catch(report);
          return;
        }
        report(new DocumentError("UnsupportedFeature", "请通过粘贴或宿主资源接口插入内容。"));
      },
      { signal: viewControls.signal },
    );
    root.addEventListener(
      "compositionstart",
      () => {
        if (livePreviewStyle || livePreviewWraps.length) clearLivePreview();
        composing = true;
        compositionRevision = revision;
        const selected = selectedRange(), target = selected && localRange(selected);
        if (target) {
          const observer = new MutationObserver(records => {
            if (records.some(record => record.type !== "characterData" || record.target !== target.leaf) && localComposition)
              localComposition.outside = true;
          });
          observer.observe(target.paragraph, { subtree: true, childList: true, characterData: true });
          localComposition = { target, observer, value: target.leaf.data, outside: false };
        } else {
          const block = !typingStyles.size && !proofs.length && selected ? simpleLocalBlock(selected) : undefined;
          if (block && selected) {
            const beforeHeight = pendingLocalHeights.get(block) ?? block.getBoundingClientRect().height;
            const observer = new MutationObserver(records => {
              if (records.some(record => !block.contains(record.target)) && localBlockComposition)
                localBlockComposition.outside = true;
            });
            if (block.parentElement) observer.observe(block.parentElement, { childList: true });
            localBlockComposition = {
              block,
              beforeHeight,
              step: inputStep(block, selected, projection.ignored),
              observer,
              outside: false,
            };
          } else {
            notifyFormat();
          }
        }
      },
      { signal: viewControls.signal },
    );
    root.addEventListener(
      "compositionend",
      () => {
        queueMicrotask(() => {
          if (disposed || !root || !frame) return;
          composing = false;
          const local = localComposition;
          localComposition = undefined;
          if (local) {
            const unexpected = local.observer.takeRecords().some(record =>
              record.type !== "characterData" || record.target !== local.target.leaf);
            local.observer.disconnect();
            const { target, value } = local;
            const current = target.leaf.data, tail = value.slice(target.to);
            if (
              !local.outside &&
              !unexpected &&
              current.startsWith(value.slice(0, target.from)) &&
              current.endsWith(tail) &&
              target.from + tail.length <= current.length &&
              revision === session.snapshot().manifest.revision
            ) {
              const committed = current.slice(target.from, current.length - tail.length);
              if (committed === value.slice(target.from, target.to)) {
                compositionRevision = undefined;
                return;
              }
              if (commitLocalText(target, committed, true)) {
                compositionRevision = undefined;
                return;
              }
            }
          }
          const localBlock = localBlockComposition;
          localBlockComposition = undefined;
          if (localBlock) {
            const unexpected = localBlock.observer.takeRecords().some(record => !localBlock.block.contains(record.target));
            localBlock.observer.disconnect();
            if (
              !localBlock.outside &&
              !unexpected &&
              localBlock.block.isConnected &&
              revision === session.snapshot().manifest.revision &&
              commitLocalBlockReconcile(localBlock.block, localBlock.step, localBlock.beforeHeight)
            ) {
              return;
            }
          }
          if (
            compositionInsertion &&
            typingStyles.size &&
            revision === session.snapshot().manifest.revision
          ) {
            const selected = bookmark(root, projection.ignored),
              range = frame.createRange();
            range.setStart(...caretAt(root, compositionInsertion.from, projection.ignored));
            range.setEnd(...caretAt(root, compositionInsertion.to, projection.ignored));
            styleRange(range, typingStyles);
            restoreBookmark(root, selected, projection.ignored);
          }
          flush();
        });
      },
      { signal: viewControls.signal },
    );
  }
  function tryLocalSubscriptionUpdate(affectedNodeIds: readonly string[]): boolean {
    if (
      !root ||
      !frame ||
      !preview.reflow ||
      !preview.composeParagraph ||
      activeStoryId ||
      revisionDisplay !== "all" ||
      showMarks ||
      wordMetadata().word?.trackChanges ||
      !affectedNodeIds.length
    )
      return false;
    const nextSnapshot = session.snapshot();
    if (
      nextSnapshot.styles !== renderedSnapshot.styles ||
      nextSnapshot.metadata !== renderedSnapshot.metadata ||
      nextSnapshot.annotations.length !== renderedSnapshot.annotations.length
    )
      return false;
    let targetBlock: HTMLElement | undefined;
    let rootAncestors: Set<string> | undefined;
    const ancestorEls: HTMLElement[] = [];
    const blockMatch = "p,h1,h2,h3,h4,h5,h6";
    for (const id of affectedNodeIds) {
      const existingEl: HTMLElement | null =
        id === root.dataset.nodeId
          ? root
          : root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]');
      if (existingEl) {
        const matchedBlock: HTMLElement | null = existingEl.closest<HTMLElement>(blockMatch);
        if (matchedBlock && root.contains(matchedBlock) && matchedBlock !== root) {
          if (!matchedBlock.dataset.nodeId) return false;
          if (!targetBlock) targetBlock = matchedBlock;
          else if (targetBlock !== matchedBlock) return false;
        } else {
          ancestorEls.push(existingEl);
        }
        continue;
      }
      if (!rootAncestors) {
        rootAncestors = new Set<string>();
        for (
          let cur: string | null | undefined = root.dataset.nodeId
            ? session.getNode(root.dataset.nodeId)?.parentNodeId
            : null;
          cur;
          cur = session.getNode(cur)?.parentNodeId ?? null
        )
          rootAncestors.add(cur);
      }
      if (rootAncestors.has(id)) continue;
      let found: HTMLElement | undefined;
      for (
        let cur: string | null | undefined = session.getNode(id)?.parentNodeId;
        cur;
        cur = session.getNode(cur)?.parentNodeId ?? null
      ) {
        const ancestor: HTMLElement | null =
          cur === root.dataset.nodeId
            ? root
            : root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(cur) + '"]');
        if (ancestor) {
          const matchedBlock: HTMLElement | null = ancestor.closest<HTMLElement>(blockMatch);
          if (matchedBlock && root.contains(matchedBlock) && matchedBlock !== root) found = matchedBlock;
          break;
        }
      }
      if (!found || !found.dataset.nodeId) return false;
      if (!targetBlock) targetBlock = found;
      else if (targetBlock !== found) return false;
    }
    if (!targetBlock || !targetBlock.dataset.nodeId || !session.getNode(targetBlock.dataset.nodeId))
      return false;
    for (const el of ancestorEls) {
      if (el === targetBlock || !el.contains(targetBlock)) return false;
      const elId = el.dataset.nodeId;
      const nextAncestor = elId ? session.getNode(elId) : undefined;
      const shell = projection.shell(el);
      if (!nextAncestor || !shell) return false;
      const nextAttrs = nextAncestor.attributes;
      const nextKeys = Object.keys(nextAttrs);
      if (shell.attributes.length !== nextKeys.length) return false;
      for (const key of nextKeys) {
        if (shell.getAttribute(key) !== nextAttrs[key]) return false;
      }
    }
    if (nextSnapshot.annotations.length > 0) {
      const ids = new Set<string>(affectedNodeIds);
      if (targetBlock.dataset.nodeId) ids.add(targetBlock.dataset.nodeId);
      for (const desc of targetBlock.querySelectorAll<HTMLElement>("[data-node-id]")) {
        if (desc.dataset.nodeId) ids.add(desc.dataset.nodeId);
      }
      const touchesTarget = (annotation: (typeof nextSnapshot.annotations)[number]): boolean => {
        const anchor = annotation.anchor;
        return (
          ("nodeId" in anchor && ids.has(anchor.nodeId)) ||
          (anchor.kind === "text-set" && anchor.ranges.some((item) => ids.has(item.nodeId)))
        );
      };
      if (renderedSnapshot.annotations.some(touchesTarget) || nextSnapshot.annotations.some(touchesTarget))
        return false;
    }
    const sel = bookmark(root, projection.ignored) ?? savedSelection;
    return tryPatchSingleParagraph(targetBlock, nextSnapshot, sel);
  }
  const unsubscribe = session.subscribe((event) => {
    if (event.type !== "error" && !committing && !disposed && !composing) {
      if (event.type === "documentChanged" && tryLocalSubscriptionUpdate(event.affectedNodeIds))
        return;
      refresh();
    }
  });
  let fontRefreshPending = false;
  function refreshFonts(): void {
    if (disposed || !root || !frame) return;
    fontRefreshPending = true;
    if (composing) return;
    fontRefreshPending = false;
    const styles = new Map(typingStyles), anchor = typingAnchor;
    refresh(bookmark(root, projection.ignored) ?? savedSelection, document.activeElement === preview.element);
    for (const [property, value] of styles) typingStyles.set(property, value);
    typingAnchor = anchor;
    notifyFormat();
  }
  const preview = mountPreview(plane, viewModel(), { ...options, title: "正文编辑", onFontsReady: refreshFonts });
  let zoom = 1;
  function resizePlane(
    anchor: ZoomAnchor | undefined = captureZoomAnchor(stage, plane, zoom),
  ): void {
    if (disposed || !stage.clientWidth) return;
    const word = wordMetadata(),
      minimum =
        (Math.max(
          word.pageSetup.width,
          ...word.sections.map((section) => (section.pageSetup ?? word.pageSetup).width),
        ) *
          4) /
          3 +
        48;
    const viewportWidth = Math.max(stage.clientWidth, minimum) + "px";
    if (preview.element.style.width !== viewportWidth) preview.element.style.width = viewportWidth;
    preview.element.style.transformOrigin = "0 0";
    preview.element.style.transform = `scale(${zoom})`;
    const width = preview.element.offsetWidth * zoom + "px",
      height = preview.element.offsetHeight * zoom + "px";
    if (plane.style.width !== width) plane.style.width = width;
    if (plane.style.height !== height) plane.style.height = height;
    restoreZoomAnchor(stage, plane, zoom, anchor);
  }
  function setZoom(value: number): void {
    if (disposed || !Number.isFinite(value) || value < 0.25 || value > 4)
      throw new DocumentError("InvalidOperation", "缩放范围为 25% 至 400%。");
    const anchor = captureZoomAnchor(stage, plane, zoom);
    zoom = value;
    resizePlane(anchor);
  }
  function fitPage(mode: WordPageZoomMode): number {
    const metadata = wordMetadata();
    const setup = preview.layout().pages[0]?.setup ?? metadata.pageSetup;
    const target = computeWordFitZoom(stage, setup.width, setup.height, mode);
    setZoom(target);
    return target;
  }
  const geometryObserver = new ResizeObserver(() => resizePlane());
  geometryObserver.observe(stage);
  geometryObserver.observe(preview.element);
  const ready = preview.ready
    .then(() => {
      if (disposed) return;
      frame = preview.element.contentDocument!;
      frame.addEventListener("compositionend", () => {
        queueMicrotask(() => queueMicrotask(() => { if (fontRefreshPending) refreshFonts(); }));
      }, { signal: controls.signal });
      root = rootElement(frame);
      const source = rootElement(new DOMParser().parseFromString(initial.html, "text/html"));
      activate(source);
      renderedSnapshot = initial;
      if (revision !== session.snapshot().manifest.revision) refresh();
      if (options.appearance === "workspace" && !bookmark(root, projection.ignored)) {
        select(...caretAt(root, 0, projection.ignored));
        savedSelection = bookmark(root, projection.ignored);
      }
      resizePlane();
      notifyFormat();
      frame.addEventListener(
        "selectionchange",
        () => {
          if (composing || committing || livePreviewWraps.length > 0 || livePreviewSuppressSelectionChange)
            return;
          if (root) {
            const next = bookmark(root, projection.ignored);
            if (typingAnchor && next && JSON.stringify(next) !== typingAnchor) {
              typingStyles.clear();
              typingAnchor = undefined;
            }
            savedSelection = next ?? savedSelection;
            notifyFormat();
          }
        },
        { signal: controls.signal },
      );
    })
    .catch((reason: unknown) => {
      report(reason);
      throw reason;
    });
  return {
    element,
    ready,
    async settled() {
      await ready;
      flushLayout(true);
      const result = await preview.settled();
      resizePlane();
      return result;
    },
    formatState,
    setZoom,
    fitPage,
    async goToPage(page) {
      await ready;
      flushLayout(true);
      const report = await preview.settled();
      resizePlane();
      scrollToWordPage(stage, preview.element, report, page, zoom);
    },
    setShowGridlines(visible) {
      showGridlines = visible;
      if (frame) {
        for (const paper of frame.querySelectorAll<HTMLElement>(".sdk-paper")) {
          if (visible) paper.dataset.sdkGridlines = "true";
          else delete paper.dataset.sdkGridlines;
        }
      }
    },
    printDocument() {
      flushLayout(true);
      return preview.printDocument();
    },
    editStory,
    selection() {
      const range = selectedRange();
      if (!frame || !range || range.collapsed || composing || disposed) return undefined;
      const anchor = currentSource().textAnchor(range, session);
      if (!anchor) return undefined;
      const manifest = session.snapshot().manifest;
      return { documentId: manifest.documentId, baseRevision: manifest.revision, anchor };
    },
    clipboard(action, clipOptions) {
      if (!root || disposed || composing)
        return Promise.reject(new DocumentError("InvalidOperation", "正文尚不可编辑。"));
      const expected = revision,
        selection = JSON.stringify(bookmark(root, projection.ignored));
      pendingPasteMode = action === "paste" ? clipOptions?.pasteMode : undefined;
      return executeClipboard(
        root,
        () => {
          root?.focus();
          if (root) restoreBookmark(root, savedSelection, projection.ignored);
        },
        action,
        () =>
          !disposed &&
          !composing &&
          revision === expected &&
          (!root || JSON.stringify(bookmark(root, projection.ignored)) === selection),
        clipOptions?.pasteMode,
      ).catch((reason) => {
        pendingPasteMode = undefined;
        throw reason;
      });
    },
    layout(current = false) {
      if (current) flushLayout();
      return preview.layout();
    },
    focus: () => {
      root?.focus();
    },
    execute(command) {
      if (disposed || !root || composing)
        throw new DocumentError("InvalidOperation", "请等待正文输入就绪或完成输入法组合。");
      if (command?.type === "toggle" && ["bold", "italic", "underline"].includes(command.property))
        toggle(command.property);
      else if (
        command?.type === "format" &&
        [
          "font-weight",
          "font-style",
          "text-decoration",
          "color",
          "font-size",
          "font-family",
          "background-color",
          "vertical-align",
          "letter-spacing",
          "text-decoration-line",
        ].includes(command.property) &&
        typeof command.value === "string"
      )
        format(command.property, command.value);
      else if (
        command?.type === "align" &&
        ["left", "center", "right", "justify"].includes(command.value)
      )
        align(command.value);
      else if (command?.type === "word") {
        wordCommand(command);
        if (command.action === "livePreview") return;
      }
      else throw new DocumentError("InvalidOperation", "未知正文格式命令。");
      notifyFormat();
    },
    dispose: () => {
      if (disposed) return;
      clearLivePreview();
      disposed = true;
      if (reflowTimer !== undefined) document.defaultView!.clearTimeout(reflowTimer);
      localComposition?.observer.disconnect();
      localBlockComposition?.observer.disconnect();
      geometryObserver.disconnect();
      unsubscribe();
      controls.abort();
      viewControls.abort();
      preview.dispose();
      clearMarks();
      reviewControls.dispose();
      chartControls.dispose();
      controlControls.dispose();
      mathControls.dispose();
      linkControls.dispose();
      referenceControls.dispose();
      drawingControls.dispose();
      toolsControls.dispose();
      parityControls.dispose();
      academicControls.dispose();
      templateControls.dispose();
      multiSelection.clear();
      clearLivePreview();
      tabStopController?.abort();
      tabStopDialog?.close();
      tabStopDialog?.dialog.remove();
      contextMenu.dispose();
      listControls.dispose();
      styleControls.dispose();
      fontControls.dispose();
      watermarkControls.dispose();
      pageControls.dispose();
      tableControls.dispose();
      wordPanel?.remove();
      wordPanel = undefined;
      root = undefined;
      frame = undefined;
      proofs = [];
      pending = undefined;
      savedSelection = undefined;
      element.remove();
    },
  };
}
