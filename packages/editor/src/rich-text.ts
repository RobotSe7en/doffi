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
import { createWordParityControls } from "./word-parity-controls.js";
import { createWordAcademicControls } from "./word-academic-controls.js";
import { createWordTemplateControls } from "./word-template-controls.js";
import { createWordDrawTableController } from "./word-draw-table.js";
import { WordMultiSelection } from "./word-multi-selection.js";
import { wordPaneStyles } from "./word-pane-chrome.js";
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
import { readTextFormat } from "./text-format-state.js";
import type { TextFormatState } from "./text-format-state.js";
import {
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
import type { SharedPreviewHost } from "./shared-preview.js";
import { wordReviewPreview } from "./word-review-preview.js";
import { projectWordColumnReview } from "./word-column-review.js";
import { bindWordTableResize } from "./word-table-resize.js";
import { createWordWatermarkControls } from "./word-watermark-controls.js";
import { PreviewSource } from "@doffi/render";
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
  tryPatchSingleParagraph as patchLocalParagraph,
  tryLocalSubscriptionUpdate as reconcileLocalSubscription,
} from "./rich-text/local-reconcile.js";
import type { LocalReconcileContext } from "./rich-text/local-reconcile.js";
import {
  deleteNativeRange,
  nativeDeletionRange,
  styleNativeRange,
} from "./rich-text/operations.js";
import { createWordLivePreview } from "./rich-text/word-live-preview.js";
import { createWordFindPanel } from "./rich-text/word-find-panel.js";
import type { WordPanelAction } from "./rich-text/word-find-panel.js";
import { createWordClipboardHandler } from "./rich-text/word-clipboard.js";
import { createWordCommandRouter } from "./rich-text/word-command-router.js";
import type { DocumentTextCommand } from "./rich-text/word-command-types.js";
export type { DocumentTextCommand } from "./rich-text/word-command-types.js";
import { workspaceControls } from "./workspace.js";

const INSERT_REVISION_KINDS = new Set([
  "moveTo",
  "insert",
  "rowInsert",
  "cellInsert",
  "nativeInsert",
]);
const DELETE_REVISION_KINDS = new Set([
  "moveFrom",
  "delete",
  "rowDelete",
  "cellDelete",
]);

function samePlainValue(before: unknown, after: unknown): boolean {
  return before === after || JSON.stringify(before) === JSON.stringify(after);
}

export interface DocumentTextEditorOptions extends DocumentPreviewOptions {
  readonly sharedPreview?: SharedPreviewHost;
  readonly initialSuspended?: boolean;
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
  focusAnnotation(annotationId: string): boolean;
  clipboard(action: "copy" | "cut" | "paste", options?: { readonly pasteMode?: WordPasteMode }): Promise<void>;
  /** Detach native input while retaining the shared canvas and selection. */
  setSuspended(suspended: boolean): Promise<void>;
  /** Core owns persistent state and history. Disposal releases only this view. */
  dispose(): void;
}

/** Native input over the same scriptless HTML/CSS renderer used by preview. */
export function mountDocumentTextEditor(
  container: HTMLElement,
  session: DocumentEditingSession,
  options: DocumentTextEditorOptions = {},
): DocumentTextEditor {
  if (options.sharedPreview && options.sharedPreview.owner !== session)
    throw new DocumentError("InvalidOperation", "A shared preview must belong to this exact editing session.");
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
  const shared = options.sharedPreview;
  if (shared) style.textContent += ":host{display:block!important;position:relative}.word-dock-pane[data-word-dock=left],.word-dock-pane[data-word-dock=right]{position:absolute;top:100%;z-index:30;box-shadow:0 8px 28px #0002}.word-dock-pane[data-word-dock=left]{left:0}.word-dock-pane[data-word-dock=right]{right:0}";
  const stage = shared?.stage ?? document.createElement("div");
  if (!shared) stage.className = "stage";
  const error = document.createElement("p");
  error.setAttribute("role", "alert");
  error.className = "error";
  error.hidden = true;
  const plane = shared?.plane ?? document.createElement("div");
  if (!shared) {
    plane.style.cssText = "position:relative;margin-inline:auto;min-width:0";
    stage.append(plane);
  }
  shadow.append(style, toolbar);
  if (!shared) shadow.append(stage);
  shadow.append(error);
  const panelAnchor = shared ? error : stage;
  container.append(element);
  const controls = new AbortController(),
    initial = session.snapshot();
  let viewControls = new AbortController();
  let disposed = false,
    suspended = Boolean(options.initialSuspended),
    bindingView = false,
    committing = false,
    composing = false,
    compositionRevision: number | undefined;
  let root: HTMLElement | undefined,
    frame: Document | undefined,
    activatedRoot: HTMLElement | undefined,
    revision = session.snapshot().manifest.revision,
    renderedSnapshot: ContentDocumentSnapshot = initial,
    sourceDirty = false;
  let projection = new SourceProjection(),
    proofs: ReconciledTextEdit[] = [],
    pending: InputStep | undefined;
  const editingAttributes = new Map<Element, Map<string, string | null>>();
  const numberingContents = new Map<HTMLElement, readonly ChildNode[]>();
  let editingUserSelect: { node: HTMLElement; value: string; priority: string; hadStyle: boolean } | undefined;
  function editingAttribute(node: Element, name: string, value: string | null): void {
    let original = editingAttributes.get(node);
    if (!original) { original = new Map(); editingAttributes.set(node, original); }
    if (!original.has(name)) original.set(name, node.getAttribute(name));
    projection.setViewAttribute(node, name, value);
  }
  function restoreReadonlyView(): void {
    for (const [node, children] of numberingContents) node.replaceChildren(...children);
    numberingContents.clear();
    for (const [node, attributes] of editingAttributes)
      for (const [name, value] of attributes) {
        if (value === null) node.removeAttribute(name);
        else node.setAttribute(name, value);
      }
    editingAttributes.clear();
    if (editingUserSelect) {
      const { node, value, priority, hadStyle } = editingUserSelect;
      if (value) node.style.setProperty("user-select", value, priority);
      else node.style.removeProperty("user-select");
      if (!hadStyle && !node.style.length) node.removeAttribute("style");
      editingUserSelect = undefined;
    }
    activatedRoot = undefined;
  }
  let savedSelection: SelectionBookmark | undefined;
  let hostPointerActive = false;
  let lastNonCollapsedFormat: TextFormatState | undefined;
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
  const typingStyles = new Map<string, string>();
  let typingAnchor: string | undefined;
  let activeStoryId = options.storyId;
  const inPlaceStory = (id: string | undefined): boolean => !!id &&
    (session.snapshot().metadata.word?.drawings ?? []).some(item =>
      "textStoryId" in item && item.textStoryId === id && !item.layout.hidden);
  let revisionDisplay: WordRevisionDisplay = "all";
  let showGridlines = Boolean(options.showGridlines);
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
  const report = (reason: unknown): void => {
    if (disposed) return;
    const value = reason instanceof Error ? reason : new Error("正文输入失败。");
    error.textContent = value.message;
    error.hidden = false;
    options.onError?.(value);
  };
  const tableControls = createWordTableControls(
    shadow,
    panelAnchor,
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
    panelAnchor,
    session,
    currentSection,
    editStory,
    report,
  );
  const watermarkControls = createWordWatermarkControls(
    shadow,
    panelAnchor,
    session,
    currentSection,
    report,
  );
  const fontControls = createWordFontControls(
    shadow,
    panelAnchor,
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
    panelAnchor,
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
    panelAnchor,
    session,
    () => selectedParagraphs().map((node) => node.dataset.nodeId!),
    report,
  );
  const contextMenu = createWordContextMenu(shadow, report);
  const toolsControls = createWordToolsControls(
    shadow,
    panelAnchor,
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
    const range = effectiveRange();
    const paragraphs = selectedParagraphs();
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
  const parityControls = createWordParityControls(shadow, panelAnchor, session, readParitySelection, {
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
  const academicControls = createWordAcademicControls(shadow, panelAnchor, session, readParitySelection, {
    ...(options.onUpdateFields ? { onUpdateFields: options.onUpdateFields } : {}),
    onError: report,
  });
  const templateControls = createWordTemplateControls(shadow, panelAnchor, session, readParitySelection, {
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
  const livePreview = createWordLivePreview({
    document,
    ...(options.wordWebFonts ? { wordWebFonts: options.wordWebFonts } : {}),
    multiSelection,
    getFrame: () => frame,
    getRoot: () => root,
    getProjection: () => projection,
    getSavedSelection: () => savedSelection,
    selectedRange: () => selectedRange(),
    selectedParagraphs: (focus) => selectedParagraphs(focus),
    isDisposed: () => disposed,
    hasPendingLocalReflow: () => pendingLocalHeights.size > 0 || reflowTimer !== undefined,
    pauseMeasurement: (paused) => preview.pauseMeasurement?.(paused),
  });
  const clearLivePreview = (): void => livePreview.clear();
  const clearLivePreviewIfActive = (): void => {
    if (livePreview.isActive()) livePreview.clear();
  };
  const drawingControls = createWordDrawingControls(
    shadow,
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
    panelAnchor,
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
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
    panelAnchor,
    session,
    () => {
      const range = effectiveRange(),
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
      projection = shared?.projection ?? new SourceProjection();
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
  function effectiveRange(): Range | undefined {
    const range = selectedRange();
    if (!range || (range.collapsed && isNonCollapsedBookmark(savedSelection) && (!frame?.hasFocus() || hostPointerActive))) {
      if (root && savedSelection) restoreBookmark(root, savedSelection, projection.ignored);
      return selectedRange();
    }
    return range;
  }
  function isNonCollapsedBookmark(value: SelectionBookmark | undefined): boolean {
    return !!value && (value.anchor.nodeId !== value.focus.nodeId ||
      value.anchor.offset !== value.focus.offset ||
      value.anchor.path.length !== value.focus.path.length ||
      value.anchor.path.some((part, index) => part !== value.focus.path[index]));
  }
  function formatState(): TextFormatState {
    const snap = session.snapshot();
    const word = snap.metadata.word;
    const selected = drawingControls.selectedNodeIds(),
      drawing = word?.drawings?.find(item => selected.includes(item.nodeId) ||
        !!activeStoryId && "textStoryId" in item && item.textStoryId === activeStoryId);
    if (!root || composing || disposed || suspended) return { enabled: false };
    const range = selectedRange();
    const base = livePreview.withPreviewDisabled(() =>
      readTextFormat(root!, range, typingStyles, projection.ignored),
    );
    if (!range || range.collapsed) {
      if ((!frame?.hasFocus() || hostPointerActive) && isNonCollapsedBookmark(savedSelection))
        return { ...(lastNonCollapsedFormat ?? base), hasSelection: true };
      if (frame?.hasFocus() && !hostPointerActive) lastNonCollapsedFormat = undefined;
    }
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
    const state: TextFormatState = {
      ...base,
      editingText: true,
      editingInPlace: !!root.dataset.sdkWordTextStory,
      ...(drawing ? { drawingKind: drawing.kind, drawingCount: selected.length || 1 } : {}),
      storyKind:
        word?.stories.find((story) =>
          activeStoryId ? story.storyId === activeStoryId : story.kind === "main",
        )?.kind ?? "main",
      wordState: {
        formatPainter: commandRouter.formatPainterMode(),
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
    if (range && !range.collapsed) lastNonCollapsedFormat = state;
    return state;
  }
  let lastFormatState = "";
  function notifyFormat(): void {
    if (disposed || bindingView) return;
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
  function localReconcileContext(
    nextSnapshot: ContentDocumentSnapshot,
    selection: SelectionBookmark | undefined,
  ): LocalReconcileContext {
    let paragraphStylesSynced = false;
    return {
      root: root!, frame: frame!, model: viewModel(),
      previous: renderedSnapshot, next: nextSnapshot, projection, selection,
      composeParagraph: (block, parsed) => {
        if (!paragraphStylesSynced && !samePlainValue(renderedSnapshot.styles, nextSnapshot.styles)) {
          frame!.head.querySelector<HTMLStyleElement>("style[data-sdk-source-styles]")!.textContent =
            nextSnapshot.styles.map(sheet => sheet.css).join("\n").replace(/<\/style/gi, value => "<\\" + value.slice(1));
        }
        paragraphStylesSynced = true;
        preview.composeParagraph!(block, parsed, viewModel());
      },
      ...(preview.composeTable ? { composeTable: (table: HTMLTableElement, parsed: HTMLElement) => preview.composeTable!(table, parsed as HTMLTableElement, viewModel()) } : {}),
      beforeHeight: (block) => pendingLocalHeights.get(block) ?? block.getBoundingClientRect().height,
      scheduleReflow,
    };
  }
  function finishLocalReconcile(nextSnapshot: ContentDocumentSnapshot): void {
    savedSelection = bookmark(root!, projection.ignored, { includePath: true });
    sourceDirty = true;
    // Every local reconciliation composes and captures its blocks; pending layout
    // can finish through reflow, including undo of an earlier native DOM patch.
    pendingParagraphPatch = false;
    renderedSnapshot = nextSnapshot;
    revision = nextSnapshot.manifest.revision;
    error.hidden = true;
    notifyFormat();
  }
  function tryPatchSingleParagraph(
    block: HTMLElement,
    nextSnapshot: ContentDocumentSnapshot,
    restoreSelectionBookmark?: SelectionBookmark,
  ): boolean {
    if (!root || !frame || !preview.reflow || !preview.composeParagraph ||
      activeStoryId || revisionDisplay !== "all" || showMarks) return false;
    if (!patchLocalParagraph(localReconcileContext(nextSnapshot, restoreSelectionBookmark), block)) return false;
    finishLocalReconcile(nextSnapshot);
    return true;
  }
  function refresh(selection = savedSelection, focus = true): void {
    if (!root || !frame || disposed || suspended) return;
    shared?.acquireMutationLock("editor");
    clearLivePreview();
    clearLocalReflowState();
    const renderedModel = viewModel();
    const source = rootElement(sourceDocument());
    viewControls.abort();
    viewControls = new AbortController();
    try {
      if (shared) shared.updateLayoutMode(renderedModel);
      else preview.update(renderedModel);
      root = rootElement(frame);
      projection = shared?.projection ?? new SourceProjection();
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
    savedSelection = bookmark(root, projection.ignored, { includePath: true });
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
    if (!livePreview.isMeasurementPaused()) preview.pauseMeasurement?.(false);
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
      refresh(bookmark(root, projection.ignored, { includePath: true }));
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
      savedSelection = bookmark(root, projection.ignored, { includePath: true });
      return;
    }
    refresh(bookmark(root, projection.ignored, { includePath: true }));
  }
  function scheduleReflow(paragraph?: HTMLElement, beforeHeight?: number): void {
    const host = document.defaultView!;
    if (paragraph && beforeHeight !== undefined && (!pendingLocalHeights.has(paragraph) || beforeHeight < 0)) {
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
  function isSimpleLocalParagraph(block: HTMLElement): boolean {
    if (activeStoryId || revisionDisplay !== "all" || showMarks || wordMetadata().word?.trackChanges ||
      block === root || !block.matches("p,h1,h2,h3,h4,h5,h6")) return false;
    const blockId = block.dataset.nodeId;
    if (!blockId || !session.getNode(blockId)) return false;
    if (block.closest("del,ins,[data-word-drawing],[data-word-field],[data-word-equation],[data-word-content-control],[data-word-native-object]"))
      return false;
    if (block.querySelector(protectedLocalSelector)) return false;
    const ids = new Set<string>([blockId]);
    for (const desc of block.querySelectorAll<HTMLElement>("[data-node-id]")) {
      if (desc.dataset.nodeId) ids.add(desc.dataset.nodeId);
    }
    const snapshot = session.snapshot();
    for (const annotation of snapshot.annotations) {
      const anchor = annotation.anchor;
      if (
        ("nodeId" in anchor && ids.has(anchor.nodeId)) ||
        ("nodeIds" in anchor && anchor.nodeIds.some((id) => ids.has(id))) ||
        (anchor.kind === "text-set" && anchor.ranges.some((item) => ids.has(item.nodeId)))
      )
        return false;
    }
    const word = snapshot.metadata.word;
    if (word) {
      if (word.fields.some((f) => ids.has(f.nodeId) || (f.endNodeId !== undefined && ids.has(f.endNodeId)) || (f.resultNodeIds?.some((id) => ids.has(id)) ?? false))) return false;
      if (word.revisions.some((r) => ids.has(r.nodeId))) return false;
      if (word.bookmarks.some((b) => ids.has(b.startNodeId) || ids.has(b.endNodeId))) return false;
      if (word.controls?.some((c) => ids.has(c.nodeId))) return false;
    }
    return true;
  }
  function simpleLocalBlock(range: Range): HTMLElement | undefined {
    if (!root) return;
    const startParent =
      range.startContainer.nodeType === 1 ? (range.startContainer as Element) : range.startContainer.parentElement;
    const endParent =
      range.endContainer.nodeType === 1 ? (range.endContainer as Element) : range.endContainer.parentElement;
    const startBlock = startParent?.closest<HTMLElement>(blockSelector);
    const endBlock = endParent?.closest<HTMLElement>(blockSelector);
    if (!startBlock || startBlock !== endBlock || !isSimpleLocalParagraph(startBlock)) return;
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
        savedSelection = bookmark(root, projection.ignored, { includePath: true });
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
          savedSelection = bookmark(root, projection.ignored, { includePath: true });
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
          : bookmark(root, projection.ignored, { includePath: true }),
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
  function commitLocalParagraphMerge(range: Range): boolean {
    if (!root || !frame || composing || disposed || proofs.length) return false;
    const startParent = range.startContainer.nodeType === 1 ? range.startContainer as Element : range.startContainer.parentElement;
    const endParent = range.endContainer.nodeType === 1 ? range.endContainer as Element : range.endContainer.parentElement;
    const first = startParent?.closest<HTMLElement>(blockSelector), last = endParent?.closest<HTMLElement>(blockSelector);
    if (!first || !last || first === last || first.parentElement !== last.parentElement) return false;
    let following = first.nextElementSibling;
    while (following && projection.ignored(following)) following = following.nextElementSibling;
    if (following !== last || !isSimpleLocalParagraph(first) || !isSimpleLocalParagraph(last) ||
      first.dataset.wordNumbering || last.dataset.wordNumbering ||
      first.querySelector(".sdk-number-marker") || last.querySelector(".sdk-number-marker")) return false;
    const snapshot = session.snapshot(), firstId = first.dataset.nodeId!, lastId = last.dataset.nodeId!;
    if (revision !== snapshot.manifest.revision) return false;
    const firstNode = session.getNode(firstId), lastNode = session.getNode(lastId);
    if (!firstNode?.parentNodeId || firstNode.parentNodeId !== lastNode?.parentNodeId) return false;
    const caretOffset = offsetAt(first, range.startContainer, range.startOffset, projection.ignored);
    const beforeFirstHtml = projection.serialize(first).innerHTML;
    const firstTailRange = frame.createRange();
    firstTailRange.setStart(range.startContainer, range.startOffset);
    firstTailRange.setEnd(first, first.childNodes.length);
    const step = inputStep(first, firstTailRange, projection.ignored);
    const lastDescendantIds = new Set<string>([lastId,
      ...[...last.querySelectorAll<HTMLElement>("[data-node-id]")].map(el => el.dataset.nodeId!)]);
    let candidate: ReturnType<typeof session.prepare> | undefined;
    let consumed = false;
    try {
      deleteRange(range);
      const serializedFirst = projection.serialize(first);
      for (const el of serializedFirst.querySelectorAll<HTMLElement>("[data-node-id]")) {
        if (!lastDescendantIds.has(el.dataset.nodeId!)) continue;
        // Empty runs moved from an Enter placeholder have no surviving text or atomic content.
        const hasContent = el.textContent !== "" || Boolean(el.querySelector("br,img,[data-word-tab]"));
        if (el.matches("span") && !hasContent && serializedFirst.childNodes.length > 1) el.remove();
        else el.removeAttribute("data-node-id");
      }
      const operations: DocumentOperation[] = [{ op: "removeNode", nodeId: lastId }];
      if (serializedFirst.innerHTML !== beforeFirstHtml) {
        const rawEdits = inputProofs(first, step, projection.ignored).filter(edit =>
          Boolean(session.getNode(edit.nodeId)) && !lastDescendantIds.has(edit.nodeId));
        const textEdits = filterNormalizedProofs(serializedFirst, rawEdits);
        operations.push({ op: "reconcileFragment", nodeId: firstId, html: serializedFirst.innerHTML, textEdits });
      }
      candidate = session.prepare({
        protocolVersion: 1, documentId: snapshot.manifest.documentId, baseRevision: revision, operations,
      });
      const nextFirstNode = candidate.model.getNode(firstId);
      const parsedFirst = nextFirstNode
        ? new DOMParser().parseFromString(nextFirstNode.html, "text/html").body.firstElementChild as HTMLElement | null
        : null;
      committing = true;
      const result = session.commit(candidate);
      consumed = true;
      revision = result.revision;
      error.hidden = true;
      compositionRevision = undefined;
      if (preview.reflow && parsedFirst) {
        const imported = frame.importNode(parsedFirst, true);
        first.replaceChildren(...imported.childNodes);
        preview.composeParagraph?.(first, parsedFirst, viewModel());
        projection.capture(first, parsedFirst);
        select(...caretAt(first, caretOffset, projection.ignored));
        savedSelection = bookmark(root, projection.ignored, { includePath: true });
        renderedSnapshot = session.snapshot();
        sourceDirty = true;
        pendingParagraphPatch = true;
        scheduleReflow(first, -1);
      } else {
        refresh({ anchor: { nodeId: firstId, path: [], offset: caretOffset }, focus: { nodeId: firstId, path: [], offset: caretOffset } });
      }
      return true;
    } catch (reason) {
      if (candidate && !consumed) session.discard(candidate);
      refresh();
      report(reason);
      return true;
    } finally {
      committing = false;
    }
  }
  function normalizedRoot(source: Document = sourceDocument()): HTMLElement {
    const value = projection.serialize(root!),
      original = rootElement(source);
    const valueById = new Map<string, Element>();
    if (value.dataset.nodeId) valueById.set(value.dataset.nodeId, value);
    for (const el of value.querySelectorAll("[data-node-id]")) {
      const id = el.getAttribute("data-node-id");
      if (id && !valueById.has(id)) valueById.set(id, el);
    }
    const sourceById = new Map<string, HTMLElement>();
    if (original.dataset.nodeId) sourceById.set(original.dataset.nodeId, original);
    for (const el of original.querySelectorAll<HTMLElement>("[data-node-id]")) {
      const id = el.dataset.nodeId;
      if (id && !sourceById.has(id)) sourceById.set(id, el);
    }
    const sections = wordMetadata()
      .sections.map((section) => sourceById.get(section.rootNodeId))
      .filter((section): section is HTMLElement =>
        Boolean(section && section !== original && original.contains(section)),
      )
      .sort((a, b) => (a.compareDocumentPosition(b) & 4 ? -1 : 1));
    const sectionSet = new Set<Element>(sections);
    const sectionIds = new Set<string>(sections.map((s) => s.dataset.nodeId!).filter(Boolean));
    const survivingSections = sections.some((section) => valueById.has(section.dataset.nodeId!));
    let survivingOutside = false;
    if (sections.length) {
      for (const [id, node] of sourceById) {
        if (node === original || !valueById.has(id)) continue;
        let insideSection = false;
        for (let cur: Element | null = node; cur && cur !== original; cur = cur.parentElement) {
          if (sectionSet.has(cur)) {
            insideSection = true;
            break;
          }
        }
        if (!insideSection) {
          survivingOutside = true;
          break;
        }
      }
    }
    const originalChildren = sections.length ? [...original.children] : [];
    for (const [index, section] of sections.entries()) {
      const secId = section.dataset.nodeId!;
      if (valueById.has(secId)) continue;
      let reference: Element | null = null;
      const following =
        section.parentElement === original
          ? originalChildren.slice(originalChildren.indexOf(section) + 1)
          : sections.slice(index + 1);
      for (const node of following) {
        const id = node.getAttribute("data-node-id");
        if (id) reference = valueById.get(id) ?? null;
        if (reference) break;
      }
      while (reference?.parentElement && reference.parentElement !== value)
        reference = reference.parentElement;
      const cloned = section.cloneNode(false) as Element;
      value.insertBefore(cloned, reference);
      valueById.set(secId, cloned);
    }
    let target: Element = value;
    if (wholeStoryReplacement && sections.length && !survivingSections && !survivingOutside) {
      target = valueById.get(sections[0]!.dataset.nodeId!)!;
      for (const child of [...value.childNodes]) {
        if (child === target) continue;
        if (child.nodeType === 1) {
          const el = child as Element;
          const elId = el.getAttribute("data-node-id");
          let hasSection = Boolean(elId && sectionIds.has(elId));
          if (!hasSection) {
            for (const secId of sectionIds) {
              const secNode = valueById.get(secId);
              if (secNode && el.contains(secNode)) {
                hasSection = true;
                break;
              }
            }
          }
          if (hasSection) continue;
        }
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
    let selection = bookmark(root, projection.ignored, { includePath: true });
    try {
      const baseRevision = compositionRevision ?? revision;
      if (baseRevision !== session.snapshot().manifest.revision)
        throw new DocumentError("RevisionConflict", "输入期间文档已变化，请基于当前修订重新输入。");
      const source = sourceDocument(),
        normalized = normalizedRoot(source),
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
        rootElement(source),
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
    focusAndRestoreSelection();
    const range = selectedRange();
    if (!range) return;
    if (range.collapsed) {
      for (const [name, value] of properties) typingStyles.set(name, value);
      typingAnchor = JSON.stringify(bookmark(root, projection.ignored));
      notifyFormat();
      return;
    }
    const selection = bookmark(root, projection.ignored, { includePath: true }),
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
        ![...properties].some(([key, value]) => decorationTriggerProp.test(key) &&
          !(key === "--word-dstrike" && value === "0" &&
            livePreview.withPreviewDisabled(() => readTextFormat(root!, range, typingStyles, projection.ignored)).doubleStrikethrough === false))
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
    clearLivePreviewIfActive();
    ensureBodyEditable();
    focusAndRestoreSelection();
    const range = selectedRange();
    if (!range) return;
    const element = range.startContainer.nodeType === 1 ? range.startContainer as Element : range.startContainer.parentElement;
    const block = range.collapsed ? element?.closest<HTMLElement>(blockSelector) : undefined;
    const nodes = range.collapsed ? (block?.dataset.nodeId ? [block] : []) : [...root.querySelectorAll<HTMLElement>(blockSelector)].filter(
      (node) => node.dataset.nodeId && rangeTouchesBlock(range, node),
    );
    if (!nodes.length) return;
    savedSelection = bookmark(root, projection.ignored, { includePath: true });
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
  const findPanel = createWordFindPanel({
    document,
    shadow,
    stage,
    before: panelAnchor,
    session,
    getPreviewElement: () => preview.element,
    getRoot: () => root,
    getFrame: () => frame,
    getProjection: () => projection,
    getRevisionDisplay: () => revisionDisplay,
    getZoom: () => zoom,
    getLayout: () => preview.layout(),
    setSavedSelection: (selection) => {
      savedSelection = selection;
    },
    notifyFormat,
    ensureBodyEditable,
    openOutlineView: () => parityControls.openOutlineView(),
    onError: report,
  });
  function openWordPanel(action: WordPanelAction): void {
    findPanel.open(action);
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
  function focusAndRestoreSelection(focus = true): void {
    if (!root || !focus) return;
    const beforeFocus = selectedRange();
    const needRestore = isNonCollapsedBookmark(savedSelection) && (!beforeFocus || beforeFocus.collapsed);
    root.focus({ preventScroll: true });
    if (needRestore || !selectedRange()) restoreBookmark(root, savedSelection, projection.ignored);
  }
  function selectedParagraphs(focus = true): HTMLElement[] {
    if (!root) return [];
    focusAndRestoreSelection(focus);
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
  const commandRouter = createWordCommandRouter({
    document,
    shadow,
    stage,
    before: panelAnchor,
    session,
    multiSelection,
    typingStyles,
    parityControls,
    academicControls,
    templateControls,
    drawTable,
    drawingControls,
    referenceControls,
    linkControls,
    chartControls,
    controlControls,
    mathControls,
    toolsControls,
    reviewControls,
    listControls,
    fontControls,
    styleControls,
    pageControls,
    watermarkControls,
    tableControls,
    ...(options.onUpdateFields ? { onUpdateFields: options.onUpdateFields } : {}),
    getRoot: () => root,
    getFrame: () => frame,
    isDisposed: () => disposed,
    isComposing: () => composing,
    getProjection: () => projection,
    getActiveStoryId: () => activeStoryId,
    getSavedSelection: () => savedSelection,
    setSavedSelection: (selection) => {
      savedSelection = selection;
    },
    setTypingAnchor: (anchor) => {
      typingAnchor = anchor;
    },
    setPendingPasteMode: (mode) => clipboardHandler.setPendingPasteMode(mode),
    setRevisionDisplay: (mode) => {
      revisionDisplay = mode;
    },
    setShowMarks: (visible) => {
      showMarks = visible;
      updateMarks();
      if (root?.querySelector('[data-sdk-word-hidden="true"]')) void preview.settled();
    },
    ensureBodyEditable,
    currentSection,
    currentSource,
    selectedRange,
    selectedParagraphs,
    editStory,
    openWordPanel,
    applyLivePreview: (properties, scope, themeColors) =>
      livePreview.apply(properties, scope, themeColors),
    clearLivePreviewIfActive,
    formatAppearance,
    mutate: (range, action) => mutate(range, action),
    insert,
    refresh: (selection) => refresh(selection),
    notifyFormat,
    onError: report,
  });
  function wordCommand(command: Extract<DocumentTextCommand, { type: "word" }>): void {
    commandRouter.executeWordCommand(command);
  }
  for (const [label, alignment] of [
    ["左对齐", "left"],
    ["居中", "center"],
    ["右对齐", "right"],
  ] as const)
    button(label, () => align(alignment));
  button("撤销输入", () => {
    if (root) savedSelection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
    session.undo();
  });
  button("重做输入", () => {
    if (root) savedSelection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
    session.redo();
  });

  const clipboardHandler = createWordClipboardHandler({
    document,
    session,
    multiSelection,
    getRoot: () => root,
    getFrame: () => frame,
    getRevision: () => revision,
    isComposing: () => composing,
    getProjection: () => projection,
    viewModel,
    selectedRange,
    selectedDrawingNodeIds: () => drawingControls.selectedNodeIds(),
    insertImage: (file) => drawingControls.insertImage(file),
    ensureBodyEditable,
    clearLivePreviewIfActive,
    setCommitting: (value) => {
      committing = value;
    },
    refresh: (selection) => refresh(selection),
    mutate,
    paragraphBreak,
    deleteRange,
    select,
    onError: report,
  });
  function paste(event: ClipboardEvent): void {
    clipboardHandler.paste(event);
  }
  function copy(event: ClipboardEvent, cut: boolean): void {
    clipboardHandler.copy(event, cut);
  }
  function changeListLevel(direction: -1 | 1): void {
    commandRouter.changeListLevel(direction);
  }
  function keydown(event: KeyboardEvent): void {
    if (!root || composing) return;
    clearLivePreviewIfActive();
    if (event.key === "Escape") {
      if (commandRouter.cancelFormatPainter()) {
        event.preventDefault();
        return;
      }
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
      clipboardHandler.setPendingPasteMode("plainText");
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
        clipboardHandler.setPendingPasteMode(undefined);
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
          if (root) savedSelection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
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
      } else if (parent?.closest("[data-word-numbering]") || commandRouter.isListSelection()) {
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
  function sameTextPosition(a: Range, b: Range): boolean {
    if (a.startContainer === b.startContainer) return a.startOffset === b.startOffset;
    if (!root) return false;
    const blockOf = (node: Node): HTMLElement | null => {
      const el = node.nodeType === 1 ? (node as Element) : node.parentElement;
      const block = el?.closest<HTMLElement>(blockSelector) ?? null;
      return block && root!.contains(block) ? block : null;
    };
    const blockA = blockOf(a.startContainer);
    const blockB = blockA ? blockOf(b.startContainer) : null;
    if (blockA && blockA === blockB) {
      return (
        offsetAt(blockA, a.startContainer, a.startOffset, projection.ignored) ===
        offsetAt(blockA, b.startContainer, b.startOffset, projection.ignored)
      );
    }
    return (
      offsetAt(root, a.startContainer, a.startOffset, projection.ignored) ===
      offsetAt(root, b.startContainer, b.startOffset, projection.ignored)
    );
  }
  function beforeinput(event: InputEvent): void {
    if (!root) return;
    clearLivePreviewIfActive();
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
          sameTextPosition(range, native)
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
        if (root) savedSelection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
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
      if (commitLocalParagraphMerge(range)) return;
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
        options.limits?.maxNodes ?? 300_000,
      );
  }
  function activate(source?: HTMLElement, rebind = false): void {
    bindingView = true;
    restoreReadonlyView();
    try { activateView(source, rebind); activatedRoot = root; }
    finally { bindingView = false; }
  }
  function activateView(source?: HTMLElement, rebind = false): void {
    if (!root || !frame) return;
    const inPlace = !!root.dataset.sdkWordTextStory;
    if (inPlace && !rebind)
      for (const node of [root, ...root.querySelectorAll<HTMLElement>("[data-sdk-word-text-node]")]) {
        const id = node.dataset.sdkWordTextNode;
        if (id) editingAttribute(node, "data-node-id", id);
      }
    const reviewStyle = frame.createElement("style");
    if (revisionDisplay === "simple") frame.documentElement.dataset.wordReviewView = "simple";
    else delete frame.documentElement.dataset.wordReviewView;
    for (const paper of frame.querySelectorAll<HTMLElement>(".sdk-paper")) {
      if (showGridlines) paper.dataset.sdkGridlines = "true";
      else delete paper.dataset.sdkGridlines;
    }
    reviewStyle.textContent =
      '[data-doffi-format-painter="true"],[data-doffi-format-painter="true"] *{cursor:copy!important}' +
      '[data-sdk-word-revision="insert"]{background:#dff7e5;text-decoration:underline}[data-sdk-word-revision="delete"]{background:#ffe3e3;text-decoration:line-through}[data-sdk-word-revision="format"]{outline:1px dotted #827600}[data-sdk-word-text-review="insert"]{background:#dff7e5!important}[data-sdk-word-text-review="delete"]{background:#ffe3e3!important}' +
      (revisionDisplay === "final" || revisionDisplay === "simple"
        ? '[data-sdk-word-deleted]{display:none!important}[data-sdk-word-revision="insert"]{background:transparent;text-decoration:none}[data-sdk-word-text-review="insert"]{color:var(--sdk-word-authored-color)!important;background:var(--sdk-word-authored-background)!important;text-decoration-line:var(--sdk-word-authored-decoration)!important}'
        : revisionDisplay === "original"
          ? '[data-sdk-word-inserted]{display:none!important}[data-sdk-word-revision="delete"]{background:transparent;text-decoration:none}[data-sdk-word-text-review="delete"]{color:var(--sdk-word-authored-color)!important;background:var(--sdk-word-authored-background)!important;text-decoration-line:var(--sdk-word-authored-decoration)!important}'
          : "");
    frame.head.append(reviewStyle);
    viewControls.signal.addEventListener("abort", () => reviewStyle.remove(), { once: true });
    const revisions = session.snapshot().metadata.word?.revisions ?? [];
    const indexedSource = preview.source();
    for (const item of revisions) {
      const primary = indexedSource?.elements.get(item.nodeId)?.element;
      const node = primary && root.contains(primary) ? primary :
        indexedSource?.instanceElements(item.nodeId).find(node => root!.contains(node));
      if (!node) continue;
      const isInsert = INSERT_REVISION_KINDS.has(item.kind);
      const isDelete = DELETE_REVISION_KINDS.has(item.kind);
      editingAttribute(node, "data-sdk-word-revision", isInsert ? "insert" : isDelete ? "delete" : item.kind);
      if (isInsert) editingAttribute(node, "data-sdk-word-inserted", "true");
      if (isDelete) {
        editingAttribute(node, "data-sdk-word-deleted", "true");
        editingAttribute(node, "contenteditable", "false");
      }
    }
    if (!rebind) {
      projectWordColumnReview(
        root,
        session.snapshot().metadata.word,
        revisionDisplay === "simple" ? "final" : revisionDisplay,
        projection,
        options.limits?.maxNodes ?? 300_000,
      );
    }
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
    editingAttribute(root, "contenteditable", "true");
    editingAttribute(root, "data-office-editor", "");
    editingAttribute(root, "role", "textbox");
    editingAttribute(root, "aria-label", "文档正文");
    editingAttribute(root, "aria-multiline", "true");
    editingAttribute(root, "spellcheck", "false");
    editingUserSelect = { node: root, value: root.style.getPropertyValue("user-select"),
      priority: root.style.getPropertyPriority("user-select"), hadStyle: root.hasAttribute("style") };
    projection.setViewStyles(root, { "user-select": "text" });
    for (const marker of root.querySelectorAll<HTMLElement>(".sdk-number-marker,[data-word-tab]")) {
      editingAttribute(marker, "contenteditable", "false");
      // IME offsets must exclude the painted numbering label. Keep its original
      // view children so leaving editing restores the same read-only DOM.
      if (!marker.classList.contains("sdk-number-marker") || !projection.ignored(marker)) continue;
      numberingContents.set(marker, [...marker.childNodes]);
      const picBullet = marker.querySelector<HTMLImageElement>("img.sdk-picture-bullet");
      if (picBullet) marker.replaceChildren(picBullet);
      else {
        editingAttribute(marker, "data-sdk-number-text", marker.textContent ?? "");
        marker.replaceChildren();
      }
    }
    if (!rebind) {
      if (source) {
        if (inPlace) projection.captureInstance(root, source);
        else if (!shared) projection.capture(root, source);
      }
    }
    if (inPlace) frame.addEventListener("pointerdown", event => {
      if (!composing && root && !root.contains(event.target as Node)) editStory();
    }, { signal: viewControls.signal, capture: true });
    if (!rebind) updateMarks();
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
    if (!rebind && !root.querySelector(blockSelector)) {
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
          clipboardHandler.setPendingPasteMode(action === "paste" ? pasteMode : undefined);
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
            clipboardHandler.setPendingPasteMode(undefined);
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
    commandRouter.bindFormatPainter(root, viewControls.signal);
    drawTable.bind(frame, root, viewControls.signal);
    root.addEventListener(
      "pointerdown",
      (event) => {
        clearLivePreviewIfActive();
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
        clearLivePreviewIfActive();
        localComposition?.observer.disconnect();
        localComposition = undefined;
        localBlockComposition?.observer.disconnect();
        localBlockComposition = undefined;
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
    const selection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
    if (!reconcileLocalSubscription(localReconcileContext(nextSnapshot, selection), affectedNodeIds)) return false;
    finishLocalReconcile(nextSnapshot);
    return true;
  }
  const unsubscribe = session.subscribe((event) => {
    if (event.type !== "error" && !committing && !disposed && !composing && !suspended) {
      // Core delivers mapped annotation changes after the document event for the
      // same snapshot, which the local patch (or refresh) has already consumed.
      if (event.type === "annotationChanged" && renderedSnapshot === session.snapshot()) return;
      if (root) {
        savedSelection = bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection;
      }
      const nextSnapshot = session.snapshot();
      if (root && frame && renderedSnapshot && !activeStoryId && revisionDisplay === "all" && !showMarks &&
        samePlainValue(renderedSnapshot.styles, nextSnapshot.styles)) {
        const previousMetadata = renderedSnapshot.metadata, nextMetadata = nextSnapshot.metadata;
        if (renderedSnapshot.html === nextSnapshot.html ||
          (event.type === "documentChanged" &&
            samePlainValue(previousMetadata.sections, nextMetadata.sections) &&
            samePlainValue(previousMetadata.pageSetup, nextMetadata.pageSetup) &&
            (["tables", "fields", "numbering", "styles", "revisions", "drawings", "trackChanges"] as const)
              .every(key => samePlainValue(previousMetadata.word?.[key], nextMetadata.word?.[key])) &&
            !event.affectedNodeIds.some(id => {
              const element = root!.dataset.nodeId === id ? root! :
                root!.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]');
              const section = element?.closest<HTMLElement>("section");
              return section && previousMetadata.sections!.some(item => item.rootNodeId === section.dataset.nodeId);
            }))) {
          preview.syncTextModel?.(viewModel());
          renderedSnapshot = nextSnapshot;
          revision = nextSnapshot.manifest.revision;
          error.hidden = true;
          notifyFormat();
          return;
        }
      }
      if (event.type === "documentChanged" && tryLocalSubscriptionUpdate(event.affectedNodeIds))
        return;
      refresh();
    }
  });
  let fontRefreshPending = false;
  function refreshFonts(): void {
    if (disposed || (shared && suspended)) return;
    fontRefreshPending = true;
    if (!root || !frame || composing || suspended) return;
    fontRefreshPending = false;
    const styles = new Map(typingStyles), anchor = typingAnchor;
    refresh(bookmark(root, projection.ignored, { includePath: true }) ?? savedSelection, document.activeElement === preview.element);
    for (const [property, value] of styles) typingStyles.set(property, value);
    typingAnchor = anchor;
    notifyFormat();
  }
  const preview = shared?.preview ?? mountPreview(plane, viewModel(), { ...options, title: "正文编辑", onFontsReady: refreshFonts });
  const unsubscribeFonts = shared?.onFontsReady(refreshFonts);
  document.addEventListener("pointerdown", function hostPointerDown(event) {
    hostPointerActive = !event.composedPath().includes(preview.element);
  }, { capture: true, signal: controls.signal });
  function clearHostPointer(): void {
    hostPointerActive = false;
  }
  function releaseHostPointer(): void {
    document.defaultView!.setTimeout(clearHostPointer, 0);
  }
  document.addEventListener("pointerup", releaseHostPointer, { capture: true, signal: controls.signal });
  document.addEventListener("blur", releaseHostPointer, { capture: true, signal: controls.signal });
  let zoom = shared?.zoom ?? 1;
  let resizeRaf: number | undefined;
  function resizePlane(
    anchor: ZoomAnchor | undefined = shared ? undefined : captureZoomAnchor(stage, plane, zoom),
  ): void {
    if (disposed || !stage.clientWidth) return;
    if (shared) { shared.setZoom(zoom); return; }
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
    if (preview.element.style.transformOrigin !== "0 0") preview.element.style.transformOrigin = "0 0";
    const nextTransform = `scale(${zoom})`;
    if (preview.element.style.transform !== nextTransform)
      preview.element.style.transform = nextTransform;
    const width = preview.element.offsetWidth * zoom + "px",
      height = preview.element.offsetHeight * zoom + "px";
    if (plane.style.width !== width) plane.style.width = width;
    if (plane.style.height !== height) plane.style.height = height;
    restoreZoomAnchor(stage, plane, zoom, anchor);
  }
  function scheduleResizePlane(): void {
    if (disposed || resizeRaf !== undefined) return;
    const view = document.defaultView;
    if (view?.requestAnimationFrame) {
      resizeRaf = view.requestAnimationFrame(() => {
        resizeRaf = undefined;
        resizePlane();
      });
    } else {
      resizePlane();
    }
  }
  function setZoom(value: number): void {
    if (disposed || !Number.isFinite(value) || value < 0.25 || value > 4)
      throw new DocumentError("InvalidOperation", "缩放范围为 25% 至 400%。");
    const anchor = shared ? undefined : captureZoomAnchor(stage, plane, zoom);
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
  const geometryObserver = new ResizeObserver(() => scheduleResizePlane());
  if (!shared) {
    geometryObserver.observe(stage);
    geometryObserver.observe(preview.element);
  }
  const ready = preview.ready
    .then(function initializeEditingView() {
      if (disposed) return;
      frame = preview.element.contentDocument!;
      frame.addEventListener("pointerdown", clearHostPointer, { capture: true, signal: controls.signal });
      frame.addEventListener("keydown", clearHostPointer, { capture: true, signal: controls.signal });
      frame.addEventListener("compositionend", () => {
        queueMicrotask(() => queueMicrotask(() => { if (fontRefreshPending) refreshFonts(); }));
      }, { signal: controls.signal });
      root = rootElement(frame);
      projection = shared?.projection ?? projection;
      if (!suspended) {
        const source = shared ? undefined : rootElement(new DOMParser().parseFromString(initial.html, "text/html"));
        activate(source);
      }
      renderedSnapshot = initial;
      if (revision !== session.snapshot().manifest.revision) refresh();
      resizePlane();
      if (suspended) notifyFormat();
      else scheduleModeFormat();
      frame.addEventListener(
        "selectionchange",
        function selectionChanged() {
          if (
            suspended ||
            composing ||
            committing ||
            livePreview.hasWraps() ||
            livePreview.isSelectionSuppressed()
          )
            return;
          if (root) {
            const next = bookmark(root, projection.ignored);
            if ((!frame!.hasFocus() || hostPointerActive) && isNonCollapsedBookmark(savedSelection) && !isNonCollapsedBookmark(next))
              return;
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
  let suspensionSequence = 0, modeFormatFrame: number | undefined;
  function ensureWorkspaceCaret(): void {
    if (!root || !frame || options.appearance !== "workspace") return;
    const selected = frame.getSelection(), anchor = selected?.anchorNode;
    const element = anchor?.nodeType === 1 ? anchor as Element : anchor?.parentElement;
    if (!anchor || !root.contains(anchor) ||
      (selected!.isCollapsed && !element?.closest(blockSelector))) {
      select(...caretAt(root, 0, projection.ignored));
      savedSelection = bookmark(root, projection.ignored);
    }
  }
  function scheduleModeFormat(): void {
    const sequence = suspensionSequence;
    if (modeFormatFrame !== undefined) document.defaultView!.cancelAnimationFrame(modeFormatFrame);
    modeFormatFrame = document.defaultView!.requestAnimationFrame(() => {
      modeFormatFrame = undefined;
      if (disposed || suspended || sequence !== suspensionSequence || !root) return;
      // Installing a native caret can synchronously lay out the whole canvas.
      // Keep it in the frame update; explicit focus initializes it immediately.
      ensureWorkspaceCaret();
      const selected = frame?.getSelection(), anchor = selected?.anchorNode;
      const element = anchor?.nodeType === 1 ? anchor as Element : anchor?.parentElement;
      if (!selected?.isCollapsed || element?.closest(blockSelector))
        savedSelection = bookmark(root, projection.ignored) ?? savedSelection;
      notifyFormat();
    });
  }
  async function setSuspended(value: boolean): Promise<void> {
    const sequence = ++suspensionSequence;
    if (!value) suspended = false;
    await ready;
    if (disposed || sequence !== suspensionSequence || !root || !frame) return;
    if (value) {
      // A native composition normally ends when the mode button takes focus.
      // Programmatic switches also wait for its final queued reconciliation.
      if (composing) {
        root.dispatchEvent(new Event("compositionend", { bubbles: true }));
        await Promise.resolve();
        if (disposed || sequence !== suspensionSequence) return;
      }
      if (proofs.length || pending) flush();
      flushLayout();
      clearLivePreview();
      if (activeStoryId || revisionDisplay !== "all" || showMarks) {
        activeStoryId = undefined;
        revisionDisplay = "all";
        showMarks = false;
        refresh(savedSelection, false);
      }
      suspended = true;
      viewControls.abort();
      restoreReadonlyView();
      findPanel.dispose();
      contextMenu.dispose();
      root.contentEditable = "false";
      preview.pauseMeasurement?.(false);
    } else {
      const changed = fontRefreshPending || renderedSnapshot !== session.snapshot() || root !== rootElement(frame) ||
        (shared && projection !== shared.projection);
      if (activatedRoot === root && !viewControls.signal.aborted && !changed) return;
      if (shared) zoom = shared.zoom;
      if (changed && (fontRefreshPending || preview.layout().revision !== session.snapshot().manifest.revision)) {
        if (shared) shared.updateLayoutMode(viewModel());
        else preview.update(viewModel());
      }
      root = rootElement(frame);
      projection = shared?.projection ?? (changed ? new SourceProjection() : projection);
      // The live selection already belongs to this unchanged DOM. Do not walk
      // the full source to turn a browser's root-level caret into a bookmark.
      const transferredSelection = changed ? savedSelection : undefined;
      if (!changed) savedSelection = undefined;
      viewControls.abort();
      viewControls = new AbortController();
      // A read-only transaction has already updated this same renderer.
      // Reuse its projection instead of reparsing the source on mode entry.
      activate(!shared && changed ? rootElement(sourceDocument()) : undefined, !changed);
      fontRefreshPending = false;
      renderedSnapshot = session.snapshot();
      revision = renderedSnapshot.manifest.revision;
      sourceDirty = false;
      if (transferredSelection) restoreBookmark(root, transferredSelection, projection.ignored);
      scheduleModeFormat();
    }
  }
  return {
    element,
    ready,
    setSuspended,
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
    focusAnnotation(annotationId) {
      if (!root || !frame || disposed || composing || suspended) return false;
      const annotation = session.getAnnotations().find(item => item.annotationId === annotationId);
      if (!annotation || annotation.status === "needs_reanchor") return false;
      const anchor = annotation.anchor;
      const target = anchor.kind === "text-set" ? anchor.ranges[0]! : anchor;
      const nodeId = "nodeId" in target ? target.nodeId : "nodeIds" in target ? target.nodeIds[0] : undefined;
      if (!nodeId) return false;
      const node = root.dataset.nodeId === nodeId ? root : root.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(nodeId) + '"]');
      if (!node) return false;
      node.scrollIntoView({ block: "center" });
      root.focus({ preventScroll: true });
      const range = frame.createRange();
      range.setStart(...caretAt(node, "from" in target ? target.from : 0, projection.ignored));
      range.setEnd(...caretAt(node, "to" in target ? target.to : 0, projection.ignored));
      frame.getSelection()!.removeAllRanges();
      frame.getSelection()!.addRange(range);
      savedSelection = bookmark(root, projection.ignored, { includePath: true });
      notifyFormat();
      return true;
    },
    selection() {
      const range = effectiveRange();
      if (!frame || !range || range.collapsed || composing || disposed || suspended) return undefined;
      const anchor = currentSource().textAnchor(range, session);
      if (!anchor) return undefined;
      const manifest = session.snapshot().manifest;
      return { documentId: manifest.documentId, baseRevision: manifest.revision, anchor };
    },
    clipboard(action, clipOptions) {
      if (!root || disposed || composing || suspended)
        return Promise.reject(new DocumentError("InvalidOperation", "正文尚不可编辑。"));
      const expected = revision,
        selection = JSON.stringify(bookmark(root, projection.ignored));
      clipboardHandler.setPendingPasteMode(action === "paste" ? clipOptions?.pasteMode : undefined);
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
        clipboardHandler.setPendingPasteMode(undefined);
        throw reason;
      });
    },
    layout(current = false) {
      if (current) flushLayout();
      return preview.layout();
    },
    focus: () => {
      if (suspended) return;
      ensureWorkspaceCaret();
      frame?.defaultView?.focus();
      root?.focus();
    },
    execute(command) {
      if (disposed || !root || composing || suspended)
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
      livePreview.dispose();
      disposed = true;
      if (reflowTimer !== undefined) document.defaultView?.clearTimeout(reflowTimer);
      if (resizeRaf !== undefined) document.defaultView?.cancelAnimationFrame?.(resizeRaf);
      if (modeFormatFrame !== undefined) document.defaultView?.cancelAnimationFrame(modeFormatFrame);
      resizeRaf = undefined;
      localComposition?.observer.disconnect();
      localComposition = undefined;
      localBlockComposition?.observer.disconnect();
      localBlockComposition = undefined;
      geometryObserver.disconnect();
      unsubscribe();
      controls.abort();
      viewControls.abort();
      restoreReadonlyView();
      unsubscribeFonts?.();
      if (!shared) preview.dispose();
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
      commandRouter.dispose();
      findPanel.dispose();
      clipboardHandler.clearPendingCut();
      contextMenu.dispose();
      listControls.dispose();
      styleControls.dispose();
      fontControls.dispose();
      watermarkControls.dispose();
      pageControls.dispose();
      tableControls.dispose();
      root = undefined;
      frame = undefined;
      proofs = [];
      pending = undefined;
      savedSelection = undefined;
      element.remove();
    },
  };
}
