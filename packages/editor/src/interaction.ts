import { createWordCommentControls } from "./word-comment-controls.js";
import { createWordReadingControls } from "./word-reading-controls.js";
import { bindWordLineSelection } from "./line-selection.js";
import {
  captureZoomAnchor,
  computeWordFitZoom,
  restoreZoomAnchor,
  scrollToWordPage,
} from "./viewport-zoom.js";
import type { WordPageZoomMode, ZoomAnchor } from "./viewport-zoom.js";
import { AnchorSchema, createOpaqueId, DocumentError } from "@doffi/core";
import type {
  Anchor,
  ContentDocumentSnapshot,
  DeepReadonly,
  DocumentEditingSession,
  ContentDocumentModel,
  DocumentOperation,
  DocumentSelection,
  Rectangle,
} from "@doffi/core";
import { immutable } from "./immutable.js";
import { mountPreview } from "./preview.js";
import type { SharedPreviewHost } from "./shared-preview.js";
import type { DocumentPreviewOptions } from "./preview.js";
import type { DocumentRenderReport } from "@doffi/render";
import type { FontResolution } from "./fonts.js";
import type { PreviewSource } from "./source-index.js";
import {
  annotationPopoverStyles,
  createAnnotationPopover,
  workspaceControls,
} from "./workspace.js";
import { wordPaneStyles } from "./word-pane-chrome.js";
import type { AnnotationPopover } from "./workspace.js";

export type DocumentInteractionMode = "text" | "node" | "region";
export interface DocumentInteractionOptions extends DocumentPreviewOptions {
  readonly sharedPreview?: SharedPreviewHost;
  readonly appearance?: "default" | "workspace";
  readonly annotationTrigger?: "selection" | "command";
  readonly initialSuspended?: boolean;
  readonly onSelectionChange?: (selection: DocumentSelection | undefined) => void;
  readonly onError?: (error: Error) => void;
  readonly onEditAnnotationBody?: (annotationId: string, replyId?: string) => void;
  /** Locate an anchor on the visible editor while the preview is suspended. */
  readonly onFocusAnnotation?: (annotationId: string) => boolean;
}
export interface DocumentInteractionView {
  readonly element: HTMLElement;
  /** Resolves for the currently rendering revision. Read again after a content commit. */
  readonly ready: Promise<void>;
  /** Wait for a visible canvas to measure the current revision. */
  settled(): Promise<DocumentRenderReport>;
  selection(): DocumentSelection | undefined;
  fonts(): readonly FontResolution[];
  layout(): DocumentRenderReport | undefined;
  setMode(mode: DocumentInteractionMode): void;
  setZoom(zoom: number): void;
  fitPage?(mode: WordPageZoomMode): number;
  /** Read-only Word find, heading navigation and statistics. */
  openWordNavigation(action: "find" | "outline" | "wordCount"): void;
  /** Scroll to a physical page in the current paginated view. */
  goToPage(page: number): Promise<void>;
  setShowGridlines?(visible: boolean): void;
  printDocument?(): Document;
  focusAnnotation(annotationId: string): void;
  stepAnnotation?(direction: -1 | 1): void;
  toggleActiveAnnotationResolved?(): void;
  removeActiveAnnotation?(): void;
  startAnnotation(selection?: DocumentSelection): void;
  /** Suspend or resume background preview updates while another surface owns editing. */
  setSuspended?(suspended: boolean): void;
  /** Releases only this view; the supplied session remains owned by the host. */
  dispose(): void;
}

export function manifestAssetsEqual(
  a: ContentDocumentSnapshot["manifest"]["assets"],
  b: ContentDocumentSnapshot["manifest"]["assets"],
): boolean {
  if (a === b) return true;
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) {
    const left = a[i]!;
    const right = b[i]!;
    if (
      left.path !== right.path ||
      left.sha256 !== right.sha256 ||
      left.mimeType !== right.mimeType
    ) {
      return false;
    }
  }
  return true;
}

const statusLabels = {
  open: "待处理",
  resolved: "已处理",
  closed: "已关闭",
  needs_reanchor: "需要重新定位",
};
function anchorLabel(anchor: DeepReadonly<Anchor>, model: ContentDocumentModel): string {
  if (anchor.kind === "cells")
    throw new DocumentError(
      "UnsupportedFeature",
      "Cell anchors require a workbook interaction surface.",
    );
  if (anchor.kind === "text") return anchor.quote;
  if (anchor.kind === "text-set") return anchor.ranges.map((range) => range.quote).join(" … ");
  const nodeLabel = (id: string): string => {
    const node = model.getNode(id);
    if (!node) return "原对象";
    const text =
      node.tagName === "img" ? node.attributes.alt || "图片" : node.text.trim() || "文档对象";
    const characters = Array.from(text);
    return characters.slice(0, 80).join("") + (characters.length > 80 ? "…" : "");
  };
  if (anchor.kind === "node") return "对象：" + nodeLabel(anchor.nodeId);
  if (anchor.kind === "node-set") return "对象：" + anchor.nodeIds.map(nodeLabel).join("、");
  return anchor.nodeIds.length
    ? "正文区域 · 命中 " + anchor.nodeIds.length + " 个对象"
    : "正文空白区域";
}

/** Scriptless document preview plus revision-bound selection and annotation transactions. */
export function mountDocumentInteraction(
  container: HTMLElement,
  session: DocumentEditingSession,
  options: DocumentInteractionOptions = {},
): DocumentInteractionView {
  if (options.sharedPreview && options.sharedPreview.owner !== session)
    throw new DocumentError("InvalidOperation", "A shared preview must belong to this exact editing session.");
  if (session.snapshot().metadata.presentation)
    throw new DocumentError(
      "UnsupportedFeature",
      "Presentation interaction requires its format adapter.",
    );
  const document = container.ownerDocument;
  const element = document.createElement("div");
  element.dataset.wordDockHost = "true";
  const shadow = element.attachShadow({ mode: "open" });
  const style = document.createElement("style");
  style.textContent = wordPaneStyles + `:host{display:block;color:#20252b;font:14px system-ui,sans-serif}*{box-sizing:border-box}button,select,textarea{font:inherit}button,select{padding:6px 10px}button{cursor:pointer}button:disabled{cursor:default}button[aria-pressed=true]{background:#e5efff;border-color:#245aa5}button:focus-visible,select:focus-visible,textarea:focus-visible{outline:2px solid #245aa5;outline-offset:2px}.toolbar{display:flex;flex-wrap:wrap;gap:8px;align-items:center;margin-bottom:12px}.stage{overflow:auto;max-height:70vh;border:1px solid #d5dbe2}.panel{padding:12px 0}.composer[hidden],textarea[hidden]{display:none}.composer{display:flex;flex-wrap:wrap;gap:8px;align-items:center}textarea{display:block;width:100%;min-height:64px;padding:8px}.selection{white-space:pre-wrap;overflow-wrap:anywhere}.card{padding:12px;margin-top:10px;border:1px solid #d5dbe2;border-radius:4px}.card[data-active=true]{outline:2px solid #245aa5}.card p{margin:6px 0;white-space:pre-wrap;overflow-wrap:anywhere}.actions{display:flex;gap:8px;flex-wrap:wrap;margin-top:8px}.error{color:#a00000}.summary{margin:8px 0}h2{font-size:16px;margin:12px 0}`;
  const workspace = options.appearance === "workspace";
  if (workspace)
    style.textContent +=
      workspaceControls +
      annotationPopoverStyles +
      `
    :host{display:block}.toolbar{display:var(--doffi-interaction-controls,flex);gap:5px;margin:0;padding:6px 16px;background:#f8faff;border-bottom:1px solid #e0e6f0}
    .workspace-body{display:grid;grid-template-columns:var(--doffi-interaction-columns,minmax(0,1fr) var(--doffi-annotations-width,240px))}
    .stage{display:var(--doffi-preview-stage,block);border:0;background:#eceef1;height:var(--doffi-canvas-height,calc(100dvh - 282px));max-height:var(--doffi-canvas-height,calc(100dvh - 282px));min-height:360px;min-width:0}
    .panel{display:var(--doffi-annotations-display,block);margin:0;padding:17px 14px;border-left:1px solid #e0e6f0;background:#f9fbfe;height:var(--doffi-canvas-height,calc(100dvh - 282px));max-height:var(--doffi-canvas-height,calc(100dvh - 282px));min-height:360px;overflow:auto}
    .panel h2{margin:0 0 10px;font-size:12px;font-weight:600}.summary{font-size:10px;color:#96a4b9;margin:0 0 15px}
    .selection{font-size:10px;color:#8191aa;max-height:40px;overflow:hidden;line-height:1.7}
    .card{padding:12px;margin-top:10px;border:1px solid #dfe6f1;border-radius:7px;background:white;box-shadow:0 2px 4px #25427504}
    .card p{font-size:12px;line-height:1.7}.card p:first-child{font-size:10px;color:#8197b6;margin:0 0 9px}.card p:nth-child(2){border-left:2px solid #b8cbed;padding-left:8px;color:#8193ae;font-size:10px;max-height:65px;overflow:hidden}
    .actions{gap:4px}.actions button{font-size:10px;padding:4px 6px;border-color:transparent;background:#f0f4fb}
    .empty-annotations{font-size:11px;color:#92a2ba;line-height:1.9;padding:26px 8px;text-align:center}
    @media(max-width:1350px){.workspace-body{grid-template-columns:var(--doffi-interaction-columns,minmax(0,1fr) var(--doffi-annotations-width,220px))}.panel{padding:14px 10px}.toolbar{padding:9px 13px;gap:4px}.toolbar button,.toolbar select{font-size:11px;padding:5px 7px}}
    @media(max-width:800px){.workspace-body{grid-template-columns:minmax(0,1fr)}.panel{border-left:0;border-top:1px solid #e0e6f0;min-height:0;max-height:280px}.stage{height:65vh;max-height:65vh;min-height:330px}.panel{height:auto}}
  `;
  const toolbar = document.createElement("div");
  toolbar.className = "toolbar";
  toolbar.setAttribute("role", "toolbar");
  toolbar.setAttribute("aria-label", "文档交互");
  const shared = options.sharedPreview;
  const stage = shared?.stage ?? document.createElement("div");
  if (!shared) stage.className = "stage";
  const plane = shared?.plane ?? document.createElement("div");
  if (!shared) {
    plane.style.cssText = "position:relative;margin-inline:auto;min-width:0";
    stage.append(plane);
  }
  const panel = document.createElement("section");
  panel.className = "panel";
  panel.setAttribute("aria-label", "文档批注");
  const heading = document.createElement("h2");
  heading.textContent = "批注";
  const summary = document.createElement("p");
  summary.className = "summary";
  summary.setAttribute("aria-label", "会话状态");
  const selectionText = document.createElement("p");
  selectionText.className = "selection";
  selectionText.setAttribute("aria-live", "polite");
  selectionText.setAttribute("aria-label", "当前选择");
  const draft = document.createElement("textarea");
  draft.setAttribute("aria-label", "新批注内容");
  draft.placeholder = "先选择文字、对象或区域，再填写批注";
  const composer = document.createElement("div");
  composer.className = "composer";
  const list = document.createElement("div");
  list.setAttribute("aria-label", "批注列表");
  const error = document.createElement("p");
  error.className = "error";
  error.setAttribute("role", "alert");
  error.hidden = true;
  panel.append(heading, summary, selectionText, draft, composer, list, error);
  if (workspace) {
    const body = document.createElement("div");
    body.className = "workspace-body";
    if (!shared) body.append(stage);
    else body.style.gridTemplateColumns = "minmax(0,1fr)";
    body.append(panel);
    shadow.append(style, toolbar, body);
  } else {
    shadow.append(style, toolbar);
    if (!shared) shadow.append(stage);
    shadow.append(panel);
  }
  container.append(element);

  let disposed = false,
    mode: DocumentInteractionMode = "text",
    zoom = 1;
  let selection: DocumentSelection | undefined, activeAnnotation: string | undefined;
  let nativeDragging = false,
    regionDragging = false;
  let cancelPointerSelection = (): void => {
    nativeDragging = false;
  };
  let source: PreviewSource | undefined,
    layoutKey = "",
    needsVisibleRender = Boolean(options.initialSuspended);
  let preview: ReturnType<typeof mountPreview> | undefined;
  let ready: Promise<void> = Promise.resolve();
  let frameCleanup: (() => void) | undefined;
  let generation = 0,
    updateQueued = false,
    suspended = Boolean(options.initialSuspended),
    needsContentCheckOnResume = false,
    showGridlines = Boolean(options.showGridlines);
  let renderedRevision = -1;
  let renderedContent:
    | {
        readonly html: string;
        readonly styles: ContentDocumentSnapshot["styles"];
        readonly metadata: ContentDocumentSnapshot["metadata"];
        readonly assets: ContentDocumentSnapshot["manifest"]["assets"];
      }
    | undefined;
  let lastPanelSummary = "",
    lastPanelCardsKey = "",
    lastUndoDisabled: boolean | undefined,
    lastRedoDisabled: boolean | undefined;
  const controls = new AbortController();
  let cardControls = new AbortController();
  const editDrafts = new Map<string, { value: string; baseRevision: number }>();
  const modeButtons = new Map<DocumentInteractionMode, HTMLButtonElement>();
  let popover: AnnotationPopover | undefined;
  let popoverContainer: HTMLElement | undefined;
  let newComment: HTMLButtonElement | undefined;
  const commentControls = createWordCommentControls(
    shadow,
    session,
    report,
    options.onEditAnnotationBody,
  );
  const readingControls = createWordReadingControls(shadow, toolbar.nextElementSibling as HTMLElement, session, (anchor, revision) => {
    const snap = session.snapshot();
    if (!source || !preview || needsVisibleRender || revision !== snap.manifest.revision || contentChanged(snap))
      throw new DocumentError("RevisionConflict", "文档已变化，请等待当前预览完成后重新定位。");
    const rect = source.rectangles(anchor)[0];
    if (!rect) throw new DocumentError("AnchorNotFound", "当前预览中无法定位该内容。");
    setSelection(anchor, false);
    const box = stage.getBoundingClientRect();
    stage.scrollTop += preview.element.getBoundingClientRect().top + rect.top * zoom - box.top - 40;
    stage.scrollLeft += preview.element.getBoundingClientRect().left + rect.left * zoom - box.left - 40;
  }, report);

  function showComposer(): void {
    if (options.annotationTrigger !== "command" && selection && !nativeDragging && !regionDragging)
      openComposer();
  }
  function openComposer(): void {
    const inline = suspended || document.defaultView!.getComputedStyle(stage).display === "none";
    draft.hidden = false;
    composer.hidden = false;
    if (inline || !popoverContainer) {
      popover?.close();
      panel.insertBefore(draft, list);
      panel.insertBefore(composer, list);
    } else {
      popoverContainer.insertBefore(draft, popoverContainer.lastElementChild);
      popoverContainer.insertBefore(composer, popoverContainer.lastElementChild);
      popover?.open();
    }
  }

  function report(reason: unknown): void {
    if (disposed) return;
    const value = reason instanceof Error ? reason : new Error("文档交互失败。");
    error.hidden = false;
    error.textContent = value.message;
    options.onError?.(value);
  }
  function attempt(action: () => void): void {
    if (disposed) return;
    error.hidden = true;
    try {
      action();
    } catch (reason) {
      report(reason);
    }
  }
  function button(
    label: string,
    action: () => void,
    parent: HTMLElement,
    signal = controls.signal,
  ): HTMLButtonElement {
    const control = document.createElement("button");
    control.type = "button";
    control.textContent = label;
    control.addEventListener("click", () => attempt(action), { signal });
    parent.append(control);
    return control;
  }
  function commit(
    operations: DocumentOperation[],
    baseRevision = session.snapshot().manifest.revision,
  ): void {
    const { documentId } = session.snapshot().manifest;
    const candidate = session.prepare({ protocolVersion: 1, documentId, baseRevision, operations });
    try {
      session.commit(candidate);
    } catch (reason) {
      session.discard(candidate);
      throw reason;
    }
  }
  function requireSelection(): DocumentSelection {
    const manifest = session.snapshot().manifest;
    if (
      !selection ||
      selection.documentId !== manifest.documentId ||
      selection.baseRevision !== manifest.revision
    )
      throw new DocumentError("RevisionConflict", "选择已过期，请在当前修订重新选择。");
    if (selection.anchor.kind === "region" && selection.anchor.layoutKey !== layoutKey)
      throw new DocumentError("RevisionConflict", "区域布局已变化，请重新框选。");
    return selection;
  }
  function setSelection(anchor: Anchor | undefined, compose = true): void {
    if (!anchor && !selection && selectionText.textContent) return;
    const { documentId, revision } = session.snapshot().manifest;
    const next = anchor ? immutable({ documentId, baseRevision: revision, anchor }) : undefined;
    // Painting a DOM highlight can itself emit selectionchange during native dragging.
    if (selectionText.textContent && JSON.stringify(selection) === JSON.stringify(next)) return;
    if (workspace && JSON.stringify(selection?.anchor) !== JSON.stringify(next?.anchor))
      draft.value = "";
    selection = next;
    selectionText.textContent = selection ? anchorLabel(selection.anchor, session) : "尚未选择";
    add.disabled = !selection;
    clear.disabled = !selection;
    if (newComment) newComment.disabled = !selection;
    if (!selection) {
      popover?.close();
      if (workspace) {
        draft.value = "";
        draft.hidden = true;
        composer.hidden = true;
        panel.insertBefore(draft, list);
        panel.insertBefore(composer, list);
      }
    } else if (compose) showComposer();
    options.onSelectionChange?.(selection);
    highlight();
  }
  function clearSelection(): void {
    cancelPointerSelection();
    preview?.element.contentDocument?.getSelection()?.removeAllRanges();
    setSelection(undefined);
  }
  function setMode(value: DocumentInteractionMode): void {
    if (disposed) return;
    if (!["text", "node", "region"].includes(value))
      throw new DocumentError("InvalidOperation", "未知选择模式。");
    mode = value;
    for (const [key, control] of modeButtons)
      control.setAttribute("aria-pressed", String(key === value));
    if (source && !suspended) {
      if (shared?.projection) shared.projection.setViewStyles(source.root, { "user-select": value === "text" ? "text" : "none" });
      else source.root.style.userSelect = value === "text" ? "text" : "none";
    }
    if (shared && suspended) setSelection(undefined);
    else clearSelection();
  }
  for (const [key, label] of [
    ["text", "文字划选"],
    ["node", "对象选择"],
    ["region", "矩形框选"],
  ] as const)
    modeButtons.set(
      key,
      button(label, () => setMode(key), toolbar),
    );
  for (const [key, control] of modeButtons)
    control.setAttribute("aria-pressed", String(key === "text"));
  modeButtons.get("node")!.title = "Ctrl / Command 加点选可增减对象";
  const zoomSelect = document.createElement("select");
  zoomSelect.setAttribute("aria-label", "预览缩放");
  for (const value of [0.5, 0.75, 1, 1.25, 1.5, 2]) {
    const option = document.createElement("option");
    option.value = String(value);
    option.textContent = value * 100 + "%";
    zoomSelect.append(option);
  }
  zoomSelect.value = "1";
  zoomSelect.addEventListener("change", () => attempt(() => setZoom(Number(zoomSelect.value))), {
    signal: controls.signal,
  });
  toolbar.append(zoomSelect);
  const undo = button(
    "撤销",
    () => {
      session.undo();
    },
    toolbar,
  );
  const redo = button(
    "重做",
    () => {
      session.redo();
    },
    toolbar,
  );
  const add = button(
    "添加批注",
    () => {
      const chosen = requireSelection();
      if (!draft.value.trim()) throw new DocumentError("InvalidOperation", "请填写批注内容。");
      commit(
        [
          {
            op: "addAnnotation",
            annotation: {
              annotationId: "annotation-" + createOpaqueId(),
              documentId: chosen.documentId,
              baseRevision: chosen.baseRevision,
              anchor: structuredClone(chosen.anchor) as Anchor,
              instruction: draft.value,
              status: "open",
            },
          },
        ],
        chosen.baseRevision,
      );
      draft.value = "";
    },
    composer,
  );
  const clear = button("清除选择", clearSelection, composer);
  if (workspace) {
    draft.placeholder = "写下批注或希望修改的内容…";
    const cancel = button(
      "取消",
      () => {
        draft.value = "";
        clearSelection();
      },
      composer,
    );
    cancel.title = "取消批注";
    popover = createAnnotationPopover(shadow, draft, [draft, composer], {
      bounds: () =>
        stage.clientWidth ? stage.getBoundingClientRect() : element.getBoundingClientRect(),
      rect: () => {
        if (!stage.clientWidth) return undefined;
        const rect = selection && source?.rectangles(selection.anchor).at(-1),
          frame = preview?.element.getBoundingClientRect();
        return rect && frame
          ? new DOMRect(
              frame.left + rect.left * zoom,
              frame.top + rect.top * zoom,
              rect.width * zoom,
              rect.height * zoom,
            )
          : undefined;
      },
      quote: () => (selection ? anchorLabel(selection.anchor, session) : ""),
      submit: () => add.click(),
      cancel: () => {
        draft.value = "";
        clearSelection();
      },
    });
    popoverContainer = draft.parentElement!;
    panel.insertBefore(draft, list);
    panel.insertBefore(composer, list);
    draft.hidden = true;
    composer.hidden = true;
    panel.addEventListener("keydown", event => {
      if (event.isComposing || !(draft.contains(event.target as Node) || composer.contains(event.target as Node))) return;
      if (event.key === "Escape") {
        event.preventDefault();
        clearSelection();
      } else if ((event.ctrlKey || event.metaKey) && event.key === "Enter") {
        event.preventDefault();
        add.click();
      }
    }, { signal: controls.signal });
    newComment = button(
      "新建批注",
      () => {
        requireSelection();
        openComposer();
        draft.focus();
      },
      toolbar,
    );
  }

  function panelCardsSignature(snapshot: ContentDocumentSnapshot): string {
    const annotations = snapshot.annotations;
    if (!annotations.length && !editDrafts.size) return "empty";
    let out = "";
    for (const annotation of annotations) {
      const text = annotation.instruction ?? session.getNode(annotation.bodyNodeId!)?.text ?? "";
      const draftState = editDrafts.has(annotation.annotationId) ? "1" : "0";
      const quote = anchorLabel(annotation.anchor, session);
      const replySummary = annotation.replies
        ? annotation.replies
            .map(
              (r) =>
                `${r.replyId}:${r.author?.name ?? ""}:${r.date ?? ""}:${r.bodyNodeId ?? ""}:${r.bodyNodeId ? (session.getNode(r.bodyNodeId)?.text ?? "") : (r.instruction ?? "")}`,
            )
            .join(",")
        : "";
      out += `${annotation.annotationId}\x1f${annotation.status}\x1f${annotation.author?.name ?? ""}\x1f${annotation.date ?? ""}\x1f${annotation.bodyNodeId ?? ""}\x1f${annotation.instruction !== undefined ? "1" : "0"}\x1f${draftState}\x1f${quote}\x1f${JSON.stringify(annotation.anchor)}\x1f${text}\x1f${replySummary}\x1e`;
    }
    return out;
  }

  function updatePanel(force = false): void {
    const snapshot = session.snapshot(),
      history = session.history();
    const nextSummary = workspace
      ? snapshot.annotations.length + " 条批注"
      : "修订 " + snapshot.manifest.revision + " · 批注 " + snapshot.annotations.length;
    if (nextSummary !== lastPanelSummary) {
      lastPanelSummary = nextSummary;
      summary.textContent = nextSummary;
    }
    const nextUndoDisabled = history.undoSteps === 0;
    const nextRedoDisabled = history.redoSteps === 0;
    if (nextUndoDisabled !== lastUndoDisabled) {
      lastUndoDisabled = nextUndoDisabled;
      undo.disabled = nextUndoDisabled;
    }
    if (nextRedoDisabled !== lastRedoDisabled) {
      lastRedoDisabled = nextRedoDisabled;
      redo.disabled = nextRedoDisabled;
    }
    const cardsKey = panelCardsSignature(snapshot);
    if (!force && cardsKey === lastPanelCardsKey) return;
    lastPanelCardsKey = cardsKey;
    const focused = shadow.activeElement as HTMLTextAreaElement | null;
    const focusedId = focused?.dataset.editAnnotation;
    const caret = focusedId
      ? ([focused!.selectionStart, focused!.selectionEnd] as const)
      : undefined;
    cardControls.abort();
    cardControls = new AbortController();
    const cardButton = (
      label: string,
      action: () => void,
      parent: HTMLElement,
    ): HTMLButtonElement => button(label, action, parent, cardControls.signal);
    list.replaceChildren();
    if (workspace && !snapshot.annotations.length) {
      const empty = document.createElement("p");
      empty.className = "empty-annotations";
      empty.textContent = "还没有批注。\n选中文档内容，写下你的想法。";
      list.append(empty);
    }
    for (const id of editDrafts.keys())
      if (!snapshot.annotations.some((annotation) => annotation.annotationId === id))
        editDrafts.delete(id);
    for (const annotation of snapshot.annotations) {
      const card = document.createElement("div");
      card.className = "card";
      card.dataset.annotationId = annotation.annotationId;
      card.dataset.active = String(annotation.annotationId === activeAnnotation);
      const state = document.createElement("p");
      state.textContent = statusLabels[annotation.status];
      const quote = document.createElement("p");
      quote.textContent = anchorLabel(annotation.anchor, session);
      const content = document.createElement("p");
      content.textContent =
        annotation.instruction ?? session.getNode(annotation.bodyNodeId!)?.text ?? "";
      card.append(state, quote, content);
      const actions = document.createElement("div");
      actions.className = "actions";
      const editing = editDrafts.get(annotation.annotationId);
      if (editing) {
        const input = document.createElement("textarea");
        input.value = editing.value;
        input.dataset.editAnnotation = annotation.annotationId;
        input.setAttribute("aria-label", "修改批注内容");
        input.addEventListener(
          "input",
          () => {
            editing.value = input.value;
          },
          { signal: cardControls.signal },
        );
        content.replaceWith(input);
        cardButton(
          "保存批注",
          () => {
            if (!input.value.trim())
              throw new DocumentError("InvalidOperation", "请填写批注内容。");
            commit(
              [
                {
                  op: "updateAnnotation",
                  annotationId: annotation.annotationId,
                  changes: { instruction: input.value },
                },
              ],
              editing.baseRevision,
            );
            editDrafts.delete(annotation.annotationId);
            updatePanel();
          },
          actions,
        );
        cardButton(
          "取消修改",
          () => {
            editDrafts.delete(annotation.annotationId);
            updatePanel();
          },
          actions,
        );
        card.append(actions);
        list.append(card);
        if (focusedId === annotation.annotationId) {
          input.focus();
          if (caret) input.setSelectionRange(...caret);
        }
        continue;
      }
      cardButton("定位", () => focusAnnotation(annotation.annotationId), actions);
      if (annotation.instruction !== undefined) {
        cardButton(
          "修改批注",
          () => {
            editDrafts.set(annotation.annotationId, {
              value: annotation.instruction!,
              baseRevision: session.snapshot().manifest.revision,
            });
            updatePanel();
            [...list.children]
              .find(
                (node) => (node as HTMLElement).dataset.annotationId === annotation.annotationId,
              )
              ?.querySelector("textarea")
              ?.focus();
          },
          actions,
        );
      }
      if (annotation.status !== "needs_reanchor")
        cardButton(
          annotation.status === "open" ? "标为已处理" : "重新打开",
          () => {
            commit([
              {
                op: "updateAnnotation",
                annotationId: annotation.annotationId,
                changes: { status: annotation.status === "open" ? "resolved" : "open" },
              },
            ]);
          },
          actions,
        );
      cardButton(
        "用当前选择重新定位",
        () => {
          const chosen = requireSelection();
          commit(
            [
              {
                op: "updateAnnotation",
                annotationId: annotation.annotationId,
                changes: {
                  anchor: structuredClone(chosen.anchor) as Anchor,
                  status: annotation.status === "resolved" ? "resolved" : "open",
                },
              },
            ],
            chosen.baseRevision,
          );
        },
        actions,
      );
      cardButton(
        "删除批注",
        () => commit([{ op: "removeAnnotation", annotationId: annotation.annotationId }]),
        actions,
      );
      card.append(actions);
      commentControls.append(card, annotation, cardControls.signal);
      list.append(card);
    }
  }

  function highlight(): void {
    for (const card of list.querySelectorAll<HTMLElement>("[data-annotation-id]"))
      card.dataset.active = String(card.dataset.annotationId === activeAnnotation);
    if (suspended) return;
    const frame = preview?.element.contentDocument;
    if (!frame || !source || nativeDragging) return;
    frame.querySelectorAll("[data-sdk-highlight]").forEach((node) => node.remove());
    const current = activeAnnotation
      ? session.getAnnotations().find((item) => item.annotationId === activeAnnotation)
      : undefined;
    const anchors = [
      selection?.anchor,
      current?.status !== "needs_reanchor" ? current?.anchor : undefined,
    ];
    for (const anchor of anchors) {
      if (!anchor) continue;
      if (
        anchor === selection?.anchor &&
        (anchor.kind === "text" || anchor.kind === "text-set") &&
        frame.hasFocus() &&
        frame.getSelection()?.isCollapsed === false
      )
        continue;
      if (anchor.kind === "region" && anchor.layoutKey !== layoutKey) continue;
      for (const rect of source.rectangles(anchor)) {
        if (!rect.width || !rect.height) continue;
        const box = frame.createElement("div");
        box.dataset.sdkHighlight = "";
        box.setAttribute("aria-hidden", "true");
        box.style.cssText = `all:initial!important;position:fixed!important;pointer-events:none!important;box-sizing:border-box!important;z-index:2147483647!important;border:2px solid #245aa5!important;background:rgba(36,90,165,.12)!important;left:${rect.left}px!important;top:${rect.top}px!important;width:${rect.width}px!important;height:${rect.height}px!important;`;
        frame.documentElement.append(box);
      }
    }
  }
  function stepAnnotation(direction: -1 | 1): void {
    if (disposed) return;
    const all = session.getAnnotations();
    if (!all.length) throw new DocumentError("InvalidOperation", "当前文档没有批注。");
    const currentIndex = activeAnnotation
      ? all.findIndex((item) => item.annotationId === activeAnnotation)
      : -1;
    const nextIndex =
      currentIndex < 0
        ? direction > 0
          ? 0
          : all.length - 1
        : (currentIndex + direction + all.length) % all.length;
    const next = all[nextIndex]!;
    activeAnnotation = next.annotationId;
    if (next.status !== "needs_reanchor") focusAnnotation(next.annotationId);
    else highlight();
  }
  function toggleActiveAnnotationResolved(): void {
    if (disposed) return;
    const all = session.getAnnotations();
    if (!all.length) throw new DocumentError("InvalidOperation", "当前文档没有可解决的批注。");
    const target =
      (activeAnnotation ? all.find((item) => item.annotationId === activeAnnotation) : undefined) ??
      all[0]!;
    if (target.status === "needs_reanchor")
      throw new DocumentError("InvalidOperation", "需要重新定位的批注请先重新定位。");
    activeAnnotation = target.annotationId;
    commit([
      {
        op: "updateAnnotation",
        annotationId: target.annotationId,
        changes: { status: target.status === "resolved" ? "open" : "resolved" },
      },
    ]);
  }
  function removeActiveAnnotation(): void {
    if (disposed) return;
    const all = session.getAnnotations();
    if (!all.length) throw new DocumentError("InvalidOperation", "当前文档没有可删除的批注。");
    const target =
      (activeAnnotation ? all.find((item) => item.annotationId === activeAnnotation) : undefined) ??
      all[0]!;
    commit([{ op: "removeAnnotation", annotationId: target.annotationId }]);
    activeAnnotation = undefined;
  }
  function focusAnnotation(annotationId: string): void {
    if (disposed) return;
    const annotation = session.getAnnotations().find((item) => item.annotationId === annotationId);
    if (
      !annotation ||
      annotation.status === "needs_reanchor"
    )
      throw new DocumentError("AnchorNotFound", "批注需要重新定位，请选择新位置后重新定位。");
    activeAnnotation = annotationId;
    if (suspended && options.onFocusAnnotation?.(annotationId)) {
      highlight();
      return;
    }
    const rect = annotation.anchor.kind === "region" && annotation.anchor.layoutKey !== layoutKey
      ? undefined : source?.rectangles(annotation.anchor)[0];
    if (!rect) throw new DocumentError("AnchorNotFound", "当前预览中无法定位该批注。");
    const stageBox = stage.getBoundingClientRect();
    stage.scrollTop +=
      preview!.element.getBoundingClientRect().top + rect.top * zoom - stageBox.top - 40;
    stage.scrollLeft +=
      preview!.element.getBoundingClientRect().left + rect.left * zoom - stageBox.left - 40;
    highlight();
  }
  function setZoom(value: number): void {
    if (disposed) return;
    if (!Number.isFinite(value) || value < 0.25 || value > 4)
      throw new DocumentError("InvalidOperation", "缩放范围为 25% 至 400%。");
    const anchor = shared ? undefined : captureZoomAnchor(stage, plane, zoom);
    zoom = value;
    zoomSelect.querySelector("[data-custom-zoom]")?.remove();
    if (![...zoomSelect.options].some((option) => option.value === String(value))) {
      const option = document.createElement("option");
      option.dataset.customZoom = "";
      option.value = String(value);
      option.textContent = Math.round(value * 100) + "%";
      zoomSelect.append(option);
    }
    zoomSelect.value = String(value);
    resizePlane(anchor);
    highlight();
  }
  function fitPage(mode: WordPageZoomMode): number {
    const metadata = session.snapshot().metadata;
    const setup = preview?.layout().pages[0]?.setup ?? metadata.pageSetup ?? { width: 595.3, height: 841.9 };
    const target = computeWordFitZoom(stage, setup.width, setup.height, mode);
    setZoom(target);
    return target;
  }
  function resizePlane(
    anchor: ZoomAnchor | undefined = shared ? undefined : captureZoomAnchor(stage, plane, zoom),
  ): void {
    if (!preview) return;
    if (shared) { shared.setZoom(zoom); return; }
    // Transform the entire iframe: its viewport, typography and source layout stay unscaled.
    const metadata = session.snapshot().metadata,
      word = metadata.presentation ? undefined : metadata;
    const minimum = word
      ? (Math.max(
          word.pageSetup.width,
          ...word.sections.map((section) => (section.pageSetup ?? word.pageSetup).width),
        ) *
          4) /
          3 +
        48
      : 0;
    const width = Math.max(stage.clientWidth, minimum) + "px";
    if (preview.element.style.width !== width) preview.element.style.width = width;
    preview.element.style.transformOrigin = "0 0";
    preview.element.style.transform = `scale(${zoom})`;
    plane.style.width = preview.element.offsetWidth * zoom + "px";
    plane.style.height = preview.element.offsetHeight * zoom + "px";
    restoreZoomAnchor(stage, plane, zoom, anchor);
  }

  function hasActiveRegion(): boolean {
    if (selection?.anchor.kind === "region") return true;
    return session
      .getAnnotations()
      .some((annotation) => annotation.status !== "needs_reanchor" && annotation.anchor.kind === "region");
  }
  function ensureLayoutKey(): string {
    if (!layoutKey && source) layoutKey = source.layoutKey();
    return layoutKey;
  }

  function invalidateRegions(): void {
    if (!source || disposed) return;
    if (!hasActiveRegion()) {
      layoutKey = "";
      highlight();
      return;
    }
    const next = source.layoutKey();
    layoutKey = next;
    if (selection?.anchor.kind === "region" && selection.anchor.layoutKey !== next)
      setSelection(undefined);
    const outdated = session
      .getAnnotations()
      .filter(
        (annotation) =>
          annotation.status !== "needs_reanchor" &&
          annotation.anchor.kind === "region" &&
          annotation.anchor.layoutKey !== next,
      );
    if (outdated.length)
      commit(
        outdated.map((annotation) => ({
          op: "updateAnnotation" as const,
          annotationId: annotation.annotationId,
          changes: { status: "needs_reanchor" as const },
        })),
      );
    highlight();
  }

  function connect(): void {
    if (suspended) return;
    if (!stage.clientWidth) needsVisibleRender = true;
    const frame = preview!.element.contentDocument!,
      view = frame.defaultView!;
    source = preview!.source()!;
    layoutKey = hasActiveRegion() ? source.layoutKey() : "";
    if (shared?.projection) shared.projection.setViewStyles(source.root, { "user-select": mode === "text" ? "text" : "none" });
    else source.root.style.userSelect = mode === "text" ? "text" : "none";
    const listeners = new AbortController();
    const signal = listeners.signal;
    let hostPointerDown = false;
    document.addEventListener("pointerdown", function hostPointerStarted(event) {
      hostPointerDown = !event.composedPath().includes(preview!.element);
    }, { capture: true, signal });
    function clearHostPointer(): void {
      hostPointerDown = false;
    }
    document.addEventListener("pointerup", function releaseHostPointer() {
      document.defaultView!.setTimeout(clearHostPointer, 0);
    }, { capture: true, signal });
    frame.addEventListener("pointerdown", clearHostPointer, { capture: true, signal });
    frame.addEventListener("keydown", clearHostPointer, { capture: true, signal });
    let drag: { id: number; start: { x: number; y: number } } | undefined;
    let layoutQueued = false;
    const layout = (): void => {
      if (layoutQueued || disposed) return;
      layoutQueued = true;
      queueMicrotask(() => {
        layoutQueued = false;
        if (!signal.aborted) attempt(invalidateRegions);
      });
    };
    bindWordLineSelection(frame, source.root, {
      signal,
      enabled: () => mode === "text" && !disposed,
      ignored: (node) =>
        !!(node.nodeType === 1 ? (node as Element) : node.parentElement)?.closest(
          ".sdk-number-marker,.sdk-page-gap,.sdk-page-story",
        ),
      layout: () => preview?.layout(),
      setup: () => {
        const metadata = session.snapshot().metadata;
        if (metadata.presentation)
          throw new DocumentError("UnsupportedFormat", "Word selection requires Word metadata.");
        return metadata.pageSetup;
      },
      changed: () => selectionChanged(),
    });
    const selectionChanged = (): void => {
      if (mode !== "text") return;
      const selected = view.getSelection();
      // Toolbar and panel focus must not erase the captured revision-bound selection.
      if (!selected?.rangeCount || selected.isCollapsed) {
        if (frame.hasFocus() && !hostPointerDown) setSelection(undefined);
        return;
      }
      attempt(() => {
        try {
          setSelection(source!.textAnchor(selected.getRangeAt(0), session));
        } catch (reason) {
          setSelection(undefined);
          throw reason;
        }
      });
    };
    frame.addEventListener("selectionchange", selectionChanged, { signal });
    frame.addEventListener(
      "pointerup",
      () => {
        if (mode === "text") {
          nativeDragging = false;
          selectionChanged();
          highlight();
          showComposer();
        }
      },
      { signal },
    );
    view.addEventListener(
      "blur",
      () => {
        nativeDragging = false;
        highlight();
      },
      { signal },
    );
    frame.addEventListener(
      "click",
      (event) => {
        if (mode !== "node") return;
        if ((event.target as Node).nodeType !== 1) return;
        const target = (event.target as Element).closest<HTMLElement>("[data-node-id]");
        if (!target || !source!.contains(target)) return;
        event.preventDefault();
        const id = target.dataset.nodeId!;
        const previous = selection?.anchor;
        let ids =
          event.ctrlKey || event.metaKey
            ? previous?.kind === "node"
              ? [previous.nodeId]
              : previous?.kind === "node-set"
                ? [...previous.nodeIds]
                : []
            : [];
        ids = ids.includes(id) ? ids.filter((value) => value !== id) : [...ids, id];
        ids = source!.orderedIds(ids);
        setSelection(
          ids.length === 1
            ? { kind: "node", nodeId: ids[0]! }
            : ids.length
              ? { kind: "node-set", nodeIds: ids }
              : undefined,
        );
      },
      { signal },
    );
    frame.addEventListener(
      "pointerdown",
      (event) => {
        if (mode === "text") {
          activeAnnotation = undefined;
          highlight();
          nativeDragging = true;
          return;
        }
        if (mode !== "region" || event.button !== 0 || !source!.contains(event.target as Node))
          return;
        event.preventDefault();
        frame.getSelection()?.removeAllRanges();
        drag = { id: event.pointerId, start: source!.point(event.clientX, event.clientY) };
        regionDragging = true;
        source!.root.setPointerCapture(event.pointerId);
        setSelection(undefined);
      },
      { signal },
    );
    let pendingMovePoint: { x: number; y: number } | undefined;
    let moveRaf: number | undefined;
    let scrollHighlightRaf: number | undefined;
    const applyRegionDragPoint = (clientX: number, clientY: number): void => {
      if (!drag || !source) return;
      const end = source.point(clientX, clientY),
        start = drag.start;
      const rect: Rectangle = {
        x: Math.min(start.x, end.x),
        y: Math.min(start.y, end.y),
        width: Math.abs(end.x - start.x),
        height: Math.abs(end.y - start.y),
      };
      if (rect.width > 1 && rect.height > 1) setSelection(source.region(rect, ensureLayoutKey()));
    };
    const move = (event: PointerEvent): void => {
      if (!drag || event.pointerId !== drag.id) return;
      pendingMovePoint = { x: event.clientX, y: event.clientY };
      if (moveRaf !== undefined) return;
      moveRaf = document.defaultView!.requestAnimationFrame(() => {
        moveRaf = undefined;
        const point = pendingMovePoint;
        pendingMovePoint = undefined;
        if (point && !signal.aborted) applyRegionDragPoint(point.x, point.y);
      });
    };
    frame.addEventListener("pointermove", move, { signal });
    frame.addEventListener(
      "pointerup",
      (event) => {
        if (!drag || event.pointerId !== drag.id) return;
        if (moveRaf !== undefined) {
          document.defaultView!.cancelAnimationFrame(moveRaf);
          moveRaf = undefined;
        }
        pendingMovePoint = undefined;
        applyRegionDragPoint(event.clientX, event.clientY);
        drag = undefined;
        regionDragging = false;
        source!.root.releasePointerCapture(event.pointerId);
        showComposer();
      },
      { signal },
    );
    frame.addEventListener(
      "pointercancel",
      () => {
        if (moveRaf !== undefined) {
          document.defaultView!.cancelAnimationFrame(moveRaf);
          moveRaf = undefined;
        }
        pendingMovePoint = undefined;
        drag = undefined;
        regionDragging = false;
        nativeDragging = false;
        setSelection(undefined);
      },
      { signal },
    );
    source.root.addEventListener(
      "lostpointercapture",
      () => {
        if (drag) {
          if (moveRaf !== undefined) {
            document.defaultView!.cancelAnimationFrame(moveRaf);
            moveRaf = undefined;
          }
          pendingMovePoint = undefined;
          drag = undefined;
          regionDragging = false;
          setSelection(undefined);
        }
      },
      { signal },
    );
    cancelPointerSelection = () => {
      nativeDragging = false;
      regionDragging = false;
      if (moveRaf !== undefined) {
        document.defaultView!.cancelAnimationFrame(moveRaf);
        moveRaf = undefined;
      }
      pendingMovePoint = undefined;
      const pointer = drag?.id;
      drag = undefined;
      if (pointer !== undefined && source?.root.hasPointerCapture(pointer))
        source.root.releasePointerCapture(pointer);
    };
    const scheduleScrollHighlight = (): void => {
      if (scrollHighlightRaf !== undefined || signal.aborted) return;
      scrollHighlightRaf = document.defaultView!.requestAnimationFrame(() => {
        scrollHighlightRaf = undefined;
        if (!signal.aborted) highlight();
      });
    };
    frame.addEventListener("keydown", keydown, { signal });
    view.addEventListener("scroll", scheduleScrollHighlight, { signal, passive: true });
    view.addEventListener("resize", layout, { signal });
    frame.fonts.addEventListener("loadingdone", layout, { signal });
    let resizeQueued: number | undefined;
    const observer = new ResizeObserver(() => {
      if (resizeQueued !== undefined || signal.aborted) return;
      resizeQueued = document.defaultView!.requestAnimationFrame(() => {
        resizeQueued = undefined;
        if (!signal.aborted) {
          if (!stage.clientWidth) readingControls.dispose();
          if (needsVisibleRender && stage.clientWidth) {
            void settled().catch(report);
            return;
          }
          resizePlane();
          layout();
        }
      });
    });
    observer.observe(source.root);
    observer.observe(preview!.element);
    observer.observe(stage);
    frameCleanup = () => {
      listeners.abort();
      observer.disconnect();
      if (moveRaf !== undefined) document.defaultView!.cancelAnimationFrame(moveRaf);
      if (scrollHighlightRaf !== undefined)
        document.defaultView!.cancelAnimationFrame(scrollHighlightRaf);
      if (resizeQueued !== undefined) document.defaultView!.cancelAnimationFrame(resizeQueued);
    };
    setZoom(zoom);
    applyShowGridlines();
    attempt(invalidateRegions);
  }
  function applyShowGridlines(): void {
    const doc = preview?.element.contentDocument;
    if (!doc) return;
    for (const paper of doc.querySelectorAll<HTMLElement>(".sdk-paper")) {
      if (showGridlines) paper.dataset.sdkGridlines = "true";
      else delete paper.dataset.sdkGridlines;
    }
  }
  function keydown(event: KeyboardEvent): void {
    const target = event.composedPath()[0] as HTMLElement;
    if (target?.matches?.("textarea,input,select")) return;
    if (event.key === "Escape") {
      clearSelection();
      return;
    }
    if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "z") {
      event.preventDefault();
      attempt(() => {
        if (event.shiftKey) session.redo();
        else session.undo();
      });
    }
  }
  shadow.addEventListener("keydown", (event) => keydown(event as KeyboardEvent), {
    signal: controls.signal,
  });
  document.addEventListener(
    "pointerup",
    () => {
      if (!nativeDragging) return;
      nativeDragging = false;
      highlight();
    },
    { signal: controls.signal },
  );

  function captureContent(snapshot: ContentDocumentSnapshot): NonNullable<typeof renderedContent> {
    return {
      html: snapshot.html,
      styles: snapshot.styles,
      metadata: snapshot.metadata,
      assets: snapshot.manifest.assets,
    };
  }
  function contentChanged(snapshot: ContentDocumentSnapshot): boolean {
    if (!renderedContent) return true;
    return (
      snapshot.html !== renderedContent.html ||
      snapshot.styles !== renderedContent.styles ||
      snapshot.metadata !== renderedContent.metadata ||
      !manifestAssetsEqual(snapshot.manifest.assets, renderedContent.assets)
    );
  }
  function render(): void {
    needsVisibleRender = !stage.clientWidth;
    needsContentCheckOnResume = false;
    const current = ++generation;
    frameCleanup?.();
    frameCleanup = undefined;
    if (!shared) preview?.dispose();
    source = undefined;
    nativeDragging = false;
    if (!shared) {
      plane.replaceChildren();
      plane.style.width = "100%";
      plane.style.height = "auto";
    }
    const snap = session.snapshot();
    renderedRevision = snap.manifest.revision;
    renderedContent = captureContent(snap);
    if (shared) {
      shared.acquireMutationLock("interaction");
      if (preview) shared.updateLayoutMode(session);
      preview = shared.preview;
    } else preview = mountPreview(plane, session, { ...options, showGridlines });
    ready = preview.ready.then(() => {
      if (disposed || generation !== current) return;
      connect();
    });
    void ready.catch(report);
  }
  const unsubscribe = session.subscribe((event) => {
    if (event.type === "error" || updateQueued || disposed) return;
    updateQueued = true;
    queueMicrotask(() => {
      updateQueued = false;
      if (disposed) return;
      attempt(() => {
        const snap = session.snapshot();
        if (suspended) {
          if (snap.manifest.revision !== renderedRevision) {
            if (selection) setSelection(undefined);
            renderedRevision = snap.manifest.revision;
            needsContentCheckOnResume = true;
          }
          if (workspace) updatePanel();
          return;
        }
        if (snap.manifest.revision !== renderedRevision) {
          setSelection(undefined);
          renderedRevision = snap.manifest.revision;
          if (contentChanged(snap)) {
            if (stage.clientWidth) render();
            else needsVisibleRender = true;
          }
        }
        updatePanel();
        readingControls.refresh();
        highlight();
      });
    });
  });
  function setSuspended(value: boolean): void {
    if (disposed || suspended === value) return;
    suspended = value;
    if (shared) {
      frameCleanup?.();
      frameCleanup = undefined;
      cancelPointerSelection();
      readingControls.dispose();
      preview?.element.contentDocument?.querySelectorAll("[data-sdk-highlight]").forEach(node => node.remove());
      if (!suspended) {
        const snap = session.snapshot();
        renderedRevision = snap.manifest.revision;
        renderedContent = captureContent(snap);
        needsContentCheckOnResume = false;
        needsVisibleRender = false;
        source = shared.preview.source();
        zoom = shared.zoom;
        updatePanel();
        readingControls.refresh();
        if (source) connect();
      }
      return;
    }
    if (!suspended) {
      attempt(() => {
        const snap = session.snapshot();
        if (snap.manifest.revision !== renderedRevision) {
          if (selection) setSelection(undefined);
          renderedRevision = snap.manifest.revision;
          needsContentCheckOnResume = true;
        }
        if (needsContentCheckOnResume) {
          needsContentCheckOnResume = false;
          if (!needsVisibleRender && contentChanged(snap)) needsVisibleRender = true;
        }
        updatePanel();
        readingControls.refresh();
        if (needsVisibleRender && stage.clientWidth) render();
        else highlight();
      });
    }
  }
  setSelection(undefined);
  updatePanel();
  if (shared) {
    preview = shared.preview;
    const snap = session.snapshot();
    renderedRevision = snap.manifest.revision;
    renderedContent = captureContent(snap);
    needsVisibleRender = false;
    ready = preview.ready.then(() => { if (!disposed && !suspended) connect(); });
    void ready.catch(report);
  } else if (!suspended) render();
  const unsubscribeFonts = shared?.onFontsReady(() => { if (!suspended && !disposed) render(); });
  async function settled(): Promise<DocumentRenderReport> {
    await ready;
    if (disposed || suspended || !stage.clientWidth)
      throw new DocumentError("InvalidOperation", "请在可见的文档画布中等待分页完成。");
    if (needsVisibleRender) {
      render();
      await ready;
    }
    const accepted = preview!,
      result = await accepted.settled();
    if (disposed || preview !== accepted)
      throw new DocumentError("InvalidOperation", "等待中的文档画布已被替换。");
    resizePlane();
    invalidateRegions();
    return result;
  }
  return {
    element,
    get ready() {
      return ready;
    },
    settled,
    selection: () => selection,
    fonts: () => preview?.fonts() ?? [],
    layout: () => (needsVisibleRender ? undefined : preview?.layout()),
    setMode,
    setZoom,
    fitPage,
    openWordNavigation(action) {
      if (disposed) throw new DocumentError("InvalidOperation", "文档视图已释放。");
      if (session.kind !== "document")
        throw new DocumentError("UnsupportedFeature", "该导航入口仅用于 Word 文档。");
      readingControls.open(action);
    },
    async goToPage(page) {
      const report = await settled();
      scrollToWordPage(stage, preview!.element, report, page, zoom);
    },
    setShowGridlines(visible) {
      showGridlines = visible;
      applyShowGridlines();
    },
    printDocument() {
      if (!preview) throw new DocumentError("InvalidOperation", "请等待文档预览就绪。");
      return preview.printDocument();
    },
    focusAnnotation,
    stepAnnotation,
    toggleActiveAnnotationResolved,
    removeActiveAnnotation,
    startAnnotation(chosen) {
      if (chosen) {
        const manifest = session.snapshot().manifest;
        if (chosen.documentId !== manifest.documentId || chosen.baseRevision !== manifest.revision)
          throw new DocumentError("RevisionConflict", "批注选区已过期。");
        setSelection(AnchorSchema.parse(chosen.anchor), false);
      }
      requireSelection();
      openComposer();
      draft.focus();
    },
    setSuspended,
    dispose: () => {
      if (disposed) return;
      disposed = true;
      generation++;
      unsubscribe();
      controls.abort();
      cardControls.abort();
      frameCleanup?.();
      frameCleanup = undefined;
      unsubscribeFonts?.();
      if (!shared) preview?.dispose();
      popover?.dispose();
      preview = undefined;
      cancelPointerSelection = () => {};
      selection = undefined;
      source = undefined;
      editDrafts.clear();
      commentControls.dispose();
      readingControls.dispose();
      list.replaceChildren();
      draft.value = "";
      element.remove();
    },
  };
}
