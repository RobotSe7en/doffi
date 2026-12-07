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

const TAG_NAME_RE = /^([a-z][a-z0-9-]*)\b/i;
const OFFICE_DOC_KIND_RE = /\bdata-office-kind\s*=\s*(?:"document"|'document')/i;
const NODE_ID_ATTR_RE = /\bdata-node-id\s*=\s*(?:"([^"]+)"|'([^']+)')/;

function findTagEnd(html: string, start: number): number {
  let quote = "";
  for (let i = start; i < html.length; i++) {
    const ch = html[i]!;
    if (quote) {
      if (ch === quote) quote = "";
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ">") {
      return i;
    }
  }
  return -1;
}

/**
 * Scan opening HTML tags in prefix order while skipping comments, `<head>`,
 * `<style>`, and `<script>` blocks so fake markup inside comments or CSS
 * cannot shadow the true document root node.
 */
function scanDocumentRootTagId(html: string): string | undefined {
  let articleFallback: string | undefined;
  let pos = 0;
  while (pos < html.length) {
    const lt = html.indexOf("<", pos);
    if (lt === -1) break;
    if (html.startsWith("<!--", lt)) {
      const end = html.indexOf("-->", lt + 4);
      if (end === -1) break;
      pos = end + 3;
      continue;
    }
    if (html[lt + 1] === "/" || html[lt + 1] === "!" || html[lt + 1] === "?") {
      const end = html.indexOf(">", lt + 2);
      if (end === -1) break;
      pos = end + 1;
      continue;
    }
    const gt = findTagEnd(html, lt + 1);
    if (gt === -1) break;
    const rawTag = html.slice(lt + 1, gt);
    const nameMatch = TAG_NAME_RE.exec(rawTag);
    const tagName = nameMatch?.[1]?.toLowerCase();
    if (tagName === "head" || tagName === "style" || tagName === "script") {
      if (!rawTag.endsWith("/")) {
        const lower = html.toLowerCase();
        const closeIdx = lower.indexOf("</" + tagName, gt + 1);
        if (closeIdx === -1) break;
        const closeEnd = html.indexOf(">", closeIdx + 2 + tagName.length);
        pos = closeEnd === -1 ? html.length : closeEnd + 1;
        continue;
      }
      pos = gt + 1;
      continue;
    }
    const attrs = rawTag.slice(nameMatch ? nameMatch[0].length : 0);
    if (OFFICE_DOC_KIND_RE.test(attrs)) {
      const idMatch = NODE_ID_ATTR_RE.exec(attrs);
      const id = idMatch?.[1] ?? idMatch?.[2];
      if (id) return id;
    } else if (!articleFallback && tagName === "article") {
      const idMatch = NODE_ID_ATTR_RE.exec(attrs);
      const id = idMatch?.[1] ?? idMatch?.[2];
      if (id) articleFallback = id;
    }
    pos = gt + 1;
  }
  return articleFallback;
}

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

  // Fast path 2: scan opening root tag outside comments/head/style without full DOM construction.
  const html = snapshot.html;
  const scanned = scanDocumentRootTagId(html);
  if (scanned) {
    rootIdCache.set(snapshot, scanned);
    return scanned;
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

/**
 * Build operations to update paragraph outline level and style while creating
 * any missing built-in Heading1..9 style on demand.
 */
export function buildWordOutlineLevelOperations(
  session: DocumentEditingSession,
  nodeIds: readonly string[],
  level: number | null,
): DocumentOperation[] {
  const targetStyleId =
    level !== null && level <= 5
      ? "Heading" + (level + 1)
      : level === null
        ? "Normal"
        : undefined;
  const snapshot = session.snapshot();
  const known = targetStyleId
    ? snapshot.metadata.word?.styles.find((style) => style.styleId === targetStyleId)
    : undefined;
  const heading = targetStyleId ? /^Heading([1-9])$/.exec(targetStyleId) : null;
  const operations: DocumentOperation[] = [];
  if (heading && !known) {
    const accent1 = snapshot.metadata.word?.theme?.colors?.accent1
      ? "#" + snapshot.metadata.word.theme.colors.accent1
      : "#2f5496";
    operations.push({
      op: "setWordStyle",
      nodeId: getDocumentRootId(session),
      style: {
        styleId: targetStyleId!,
        name: "标题 " + heading[1],
        kind: "paragraph",
        cssClass: "word-user-" + targetStyleId!.toLowerCase(),
        outlineLevel: Number(heading[1]) - 1,
      },
      paragraphProperties: {
        "margin-top": "12pt",
        "margin-bottom": "6pt",
        "break-after": "avoid",
      },
      runProperties: {
        "font-size": Math.max(11, 20 - Number(heading[1]) * 2) + "pt",
        "font-weight": "700",
        color: Number(heading[1]) <= 4 ? accent1 : "#222222",
      },
    });
  }
  const applyStyle =
    targetStyleId !== undefined &&
    (known?.kind === "paragraph" || (heading !== null && !known));
  for (const nodeId of nodeIds) {
    operations.push({
      op: "setWordParagraph",
      nodeId,
      outlineLevel: level,
      ...(applyStyle ? { styleId: targetStyleId } : {}),
    });
  }
  return operations;
}
