import { DocumentError } from "@doffi/core";
import type {
  ContentDocumentModel,
  DocumentEditingSession,
  DocumentOperation,
  TransactionPrepareOptions,
  TransactionReceipt,
} from "@doffi/core";
import { createOfficeDialog } from "./office-dialog.js";

const rootIdCache = new WeakMap<object, string>();

const DOCUMENT_KIND_TAG_RE = /<([a-z][a-z0-9-]*)\b([^>]*\bdata-office-kind="document"[^>]*)>/i;
const ARTICLE_TAG_RE = /<article\b([^>]*)>/i;
const NODE_ID_ATTR_RE = /\bdata-node-id="([^"]+)"/;

/**
 * Resolve the root document element's `data-node-id` in O(1) without parsing
 * the entire document HTML via `DOMParser`.
 */
export function getDocumentRootId(
  model: Pick<ContentDocumentModel, "snapshot"> & Partial<Pick<ContentDocumentModel, "getNode">>,
): string {
  const snapshot = model.snapshot();
  const cached = rootIdCache.get(snapshot);
  if (cached) return cached;

  // Fast path 1: walk up from any known section/story root via O(1) getNode().
  if (typeof model.getNode === "function" && !snapshot.metadata.presentation) {
    const seed =
      snapshot.metadata.sections?.[0]?.rootNodeId ??
      snapshot.metadata.word?.stories?.[0]?.rootNodeId;
    if (seed) {
      let current = model.getNode(seed);
      let guard = 0;
      while (current && guard++ < 64) {
        if (current.attributes["data-office-kind"] === "document" || current.tagName === "article") {
          rootIdCache.set(snapshot, current.nodeId);
          return current.nodeId;
        }
        if (!current.parentNodeId) break;
        current = model.getNode(current.parentNodeId);
      }
    }
  }

  // Fast path 2: scan opening root tag in snapshot.html without full DOM construction.
  const html = snapshot.html;
  const docTag = DOCUMENT_KIND_TAG_RE.exec(html);
  const fromDocTag = docTag ? NODE_ID_ATTR_RE.exec(docTag[2]!)?.[1] : undefined;
  if (fromDocTag) {
    rootIdCache.set(snapshot, fromDocTag);
    return fromDocTag;
  }
  const articleTag = ARTICLE_TAG_RE.exec(html);
  const fromArticle = articleTag ? NODE_ID_ATTR_RE.exec(articleTag[1]!)?.[1] : undefined;
  if (fromArticle) {
    rootIdCache.set(snapshot, fromArticle);
    return fromArticle;
  }

  // Fallback for non-standard markup in browser environments.
  if (typeof DOMParser !== "undefined") {
    const parsed = new DOMParser().parseFromString(html, "text/html");
    const root =
      parsed.querySelector<HTMLElement>('[data-office-kind="document"]') ??
      parsed.querySelector<HTMLElement>("article");
    const id = root?.dataset.nodeId;
    if (id) {
      rootIdCache.set(snapshot, id);
      return id;
    }
  }

  throw new DocumentError("InvalidDocument", "文档根节点不存在。");
}

/** Prepare and commit a Word editing transaction atomically, discarding on failure. */
export function commitWordOperations(
  session: DocumentEditingSession,
  operations: readonly DocumentOperation[],
  prepareOptions?: TransactionPrepareOptions,
): TransactionReceipt {
  const snapshot = session.snapshot();
  const candidate = session.prepare(
    {
      protocolVersion: 1,
      documentId: snapshot.manifest.documentId,
      baseRevision: snapshot.manifest.revision,
      operations: [...operations],
    },
    prepareOptions,
  );
  try {
    return session.commit(candidate);
  } catch (reason) {
    try {
      session.discard(candidate);
    } catch {
      /* Candidate may already have been released. */
    }
    throw reason;
  }
}

export function escapeHtml(value: string): string {
  return value
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

export interface WordDialogController {
  showDialog(
    title: string,
    width?: string,
  ): {
    ui: ReturnType<typeof createOfficeDialog>;
    signal: AbortSignal;
    addButton(label: string, run: () => void, primary?: boolean): HTMLButtonElement;
  };
  close(): void;
  readonly activeDialog: ReturnType<typeof createOfficeDialog> | undefined;
}

/** Shared modal dialog lifecycle helper for imperative Word control modules. */
export function createWordDialogHost(
  parent: ShadowRoot,
  before: HTMLElement,
  onError: (error: unknown) => void,
  onBeforeClose?: () => void,
): WordDialogController {
  const document = before.ownerDocument;
  let activeDialog: ReturnType<typeof createOfficeDialog> | undefined;
  let controller: AbortController | undefined;

  const close = (): void => {
    controller?.abort();
    controller = undefined;
    activeDialog?.close();
    activeDialog?.dialog.remove();
    activeDialog = undefined;
    onBeforeClose?.();
  };

  const showDialog = (title: string, width = "480px") => {
    close();
    controller = new AbortController();
    const ui = createOfficeDialog(document, title);
    ui.dialog.style.width = width;
    ui.content.style.minHeight = "0";
    activeDialog = ui;
    parent.insertBefore(ui.dialog, before);
    ui.dialog.addEventListener(
      "cancel",
      (event) => {
        event.preventDefault();
        close();
      },
      { signal: controller.signal },
    );
    const addButton = (label: string, run: () => void, primary = false) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = label;
      if (primary) btn.className = "primary";
      btn.addEventListener(
        "click",
        () => {
          try {
            run();
          } catch (error) {
            ui.error(error);
            onError(error);
          }
        },
        { signal: controller!.signal },
      );
      ui.footer.append(btn);
      return btn;
    };
    return { ui, signal: controller.signal, addButton };
  };

  return {
    showDialog,
    close,
    get activeDialog() {
      return activeDialog;
    },
  };
}

export function makeDialogSelect(
  document: Document,
  labelText: string,
  options: readonly (readonly [string, string])[],
  initial: string,
  ariaLabel: string = labelText,
): { label: HTMLLabelElement; select: HTMLSelectElement } {
  const label = document.createElement("label");
  label.textContent = labelText;
  const select = document.createElement("select");
  select.setAttribute("aria-label", ariaLabel);
  for (const [val, text] of options) {
    const opt = document.createElement("option");
    opt.value = val;
    opt.textContent = text;
    select.append(opt);
  }
  select.value = initial;
  label.append(select);
  return { label, select };
}

export function makeDialogInput(
  document: Document,
  labelText: string,
  value: string,
  type = "text",
  ariaLabel: string = labelText,
): { label: HTMLLabelElement; input: HTMLInputElement } {
  const label = document.createElement("label");
  label.textContent = labelText;
  const input = document.createElement("input");
  input.type = type;
  input.value = value;
  input.setAttribute("aria-label", ariaLabel);
  label.append(input);
  return { label, input };
}

export function makeDialogCheckbox(
  document: Document,
  labelText: string,
  checked: boolean,
  ariaLabel: string = labelText,
): { label: HTMLLabelElement; input: HTMLInputElement } {
  const label = document.createElement("label");
  const input = document.createElement("input");
  input.type = "checkbox";
  input.checked = checked;
  input.setAttribute("aria-label", ariaLabel);
  label.append(input, labelText);
  return { label, input };
}
