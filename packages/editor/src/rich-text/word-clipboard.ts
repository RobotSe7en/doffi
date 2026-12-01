import { createOpaqueId, DocumentError } from "@doffi/core";
import type {
  ContentDocumentModel,
  DocumentEditingSession,
  DocumentOperation,
  TransactionPrepareOptions,
} from "@doffi/core";
import {
  copyWordClipboardFormat as copyClipboardFormat,
  sourceSelectionText,
  stripClipboardIdentities,
} from "@doffi/render";
import type { WordPasteMode } from "../clipboard-command.js";
import type { WordMultiSelection } from "../word-multi-selection.js";
import { commitWordOperations } from "../word-dialog-kit.js";
import {
  copyClipboardImages,
  pasteClipboardImages,
  WORD_CLIPBOARD_BYTES,
} from "./clipboard-images.js";
import { pasteClipboardFormat } from "./clipboard-format.js";
import { mergeClipboardResources } from "./clipboard-resources.js";
import { copyClipboardObjects } from "./clipboard-objects.js";
import { blockSelector, offsetAt, sourceText } from "./dom.js";
import type { SelectionBookmark } from "./dom.js";
import type { SourceProjection } from "./projection.js";

export interface WordClipboardHost {
  readonly document: Document;
  readonly session: DocumentEditingSession;
  readonly multiSelection: WordMultiSelection;
  getRoot(): HTMLElement | undefined;
  getFrame(): Document | undefined;
  getRevision(): number;
  isComposing(): boolean;
  getProjection(): SourceProjection;
  viewModel(): ContentDocumentModel;
  selectedRange(): Range | undefined;
  selectedDrawingNodeIds(): readonly string[];
  insertImage(file: File): Promise<void>;
  ensureBodyEditable(): void;
  clearLivePreviewIfActive(): void;
  setCommitting(value: boolean): void;
  refresh(selection?: SelectionBookmark): void;
  mutate(
    range: Range,
    action: () => void,
    split?: boolean,
    resources?: TransactionPrepareOptions,
    prefix?: readonly DocumentOperation[],
  ): void;
  paragraphBreak(range: Range): void;
  deleteRange(range: Range): void;
  select(node: Node, offset: number): void;
  onError(reason: unknown): void;
}

export interface WordClipboardController {
  paste(event: ClipboardEvent): void;
  copy(event: ClipboardEvent, cut: boolean): void;
  setPendingPasteMode(mode: WordPasteMode | undefined): void;
  clearPendingCut(): void;
}

const MERGE_STRIP_PROPS = [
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
] as const;

export function createWordClipboardHandler(host: WordClipboardHost): WordClipboardController {
  const { document, session, multiSelection } = host;
  let pendingPasteMode: WordPasteMode | undefined;
  let pendingCut: { token: string; cutId: string; revision: number; html: string } | undefined;

  function clipboardRange(range: Range): {
    start: HTMLElement;
    end: HTMLElement;
    from: number;
    to: number;
    expectedText: string;
  } {
    const root = host.getRoot();
    const projection = host.getProjection();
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
    const root = host.getRoot();
    if (!event.clipboardData || host.isComposing() || !root) return;
    host.clearLivePreviewIfActive();
    try {
      host.ensureBodyEditable();
    } catch (reason) {
      host.onError(reason);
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
      void host.insertImage(image).catch((reason) => host.onError(reason));
      return;
    }
    const projection = host.getProjection();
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
            for (const prop of MERGE_STRIP_PROPS) el.style.removeProperty(prop);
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
      const currentSnapshot = session.snapshot();
      const cutId =
        pendingCut &&
        pendingCut.revision === currentSnapshot.manifest.revision &&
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
            documentId: currentSnapshot.manifest.documentId,
            baseRevision: host.getRevision(),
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
      const range = host.selectedRange();
      if (!range) return;
      const receiving = currentSnapshot.metadata.word ? clipboardRange(range) : undefined;
      const start = receiving?.start,
        end = receiving?.end;
      if (
        format.semantics ||
        cutId ||
        (currentSnapshot.metadata.word && start && end && start !== end) ||
        (block &&
          start &&
          end &&
          currentSnapshot.metadata.word &&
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
            word.revisions.some((rev) => {
              if (rev.kind !== "insert" || rev.author !== author) return false;
              const node = start.querySelector<HTMLElement>(
                '[data-node-id="' + CSS.escape(rev.nodeId) + '"]',
              );
              if (!node) return false;
              const begin = offsetAt(start, node, 0, projection.ignored);
              return from >= begin && to <= begin + session.getNode(rev.nodeId)!.text.length;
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
            [...snapshot.html.matchAll(/data-node-id="([^"]+)"/g)].map((match) => match[1]!),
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
        host.setCommitting(true);
        try {
          session.commit(candidate);
          pendingCut = undefined;
        } catch (error) {
          session.discard(candidate);
          throw error;
        } finally {
          host.setCommitting(false);
        }
        host.refresh({ anchor: landing, focus: landing });
        return;
      }
      if (currentSnapshot.metadata.word?.trackChanges && !block) {
        const startEl = (
            range.startContainer.nodeType === 1
              ? (range.startContainer as Element)
              : range.startContainer.parentElement
          )?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6"),
          endEl = (
            range.endContainer.nodeType === 1
              ? (range.endContainer as Element)
              : range.endContainer.parentElement
          )?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
        if (!startEl || startEl !== endEl)
          throw new DocumentError("UnsupportedFeature", "记录修订的行内粘贴需要限定在同一段落。");
        const from = offsetAt(startEl, range.startContainer, range.startOffset, projection.ignored),
          to = offsetAt(startEl, range.endContainer, range.endOffset, projection.ignored),
          nodeId = startEl.dataset.nodeId!,
          snapshot = session.snapshot(),
          word = snapshot.metadata.word!,
          author = word.trackingAuthor ?? "",
          fold = word.revisions.some((rev) => {
            if (rev.kind !== "insert" || rev.author !== author) return false;
            const node = startEl.querySelector<HTMLElement>(
              '[data-node-id="' + CSS.escape(rev.nodeId) + '"]',
            );
            if (!node) return false;
            const begin = offsetAt(startEl, node, 0, projection.ignored);
            return from >= begin && to <= begin + session.getNode(rev.nodeId)!.text.length;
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
        host.setCommitting(true);
        try {
          session.commit(candidate);
        } catch (error) {
          session.discard(candidate);
          throw error;
        } finally {
          host.setCommitting(false);
        }
        host.refresh(selection);
        return;
      }
      host.mutate(
        range,
        () => {
          if (block) {
            host.paragraphBreak(range);
            const current = host.selectedRange()!,
              parent =
                current.startContainer.nodeType === 1
                  ? (current.startContainer as Element)
                  : current.startContainer.parentElement!;
            const paragraph = parent.closest(blockSelector);
            if (!paragraph)
              throw new DocumentError("UnsupportedFeature", "当前位置不支持区块粘贴。");
            const last = template.content.lastChild!;
            paragraph.before(template.content);
            host.select(last, last.childNodes.length);
          } else {
            const last = template.content.lastChild;
            host.deleteRange(range);
            range.insertNode(template.content);
            if (last)
              host.select(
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
      host.onError(reason);
    }
  }

  function copy(event: ClipboardEvent, cut: boolean): void {
    const root = host.getRoot();
    const frame = host.getFrame();
    if (!root || !frame || !event.clipboardData) return;
    event.preventDefault();
    if (host.isComposing()) return;
    host.clearLivePreviewIfActive();
    if (multiSelection.size > 0) {
      const combined = multiSelection.plainText(session);
      if (combined) {
        event.clipboardData.setData("text/plain", combined);
        if (cut) {
          const ops = multiSelection.batchDeleteOps(session);
          if (ops.length) {
            commitWordOperations(session, ops);
            multiSelection.clear();
          }
        }
        return;
      }
    }
    const projection = host.getProjection();
    const range = host.selectedRange();
    const objects =
      !range || range.collapsed
        ? copyClipboardObjects(session, host.selectedDrawingNodeIds(), frame)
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
      const model = host.viewModel();
      copyClipboardImages(source, model);
      copyClipboardFormat(
        source,
        model,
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
      host.onError(reason);
      return;
    }
    stripClipboardIdentities(source);
    pendingCut = undefined;
    if (cut && session.snapshot().metadata.word) {
      try {
        const objectIds = objects ? host.selectedDrawingNodeIds() : undefined;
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
          host.setCommitting(true);
          try {
            session.commit(candidate);
          } catch (reason) {
            session.discard(candidate);
            throw reason;
          } finally {
            host.setCommitting(false);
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
          host.refresh();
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
        host.setCommitting(true);
        try {
          session.commit(candidate);
        } catch (reason) {
          session.discard(candidate);
          throw reason;
        } finally {
          host.setCommitting(false);
        }
        const marker = source.firstElementChild ?? source.appendChild(frame.createElement("span"));
        marker.setAttribute("data-doffi-word-cut", token);
        pendingCut = {
          token,
          cutId,
          revision: session.snapshot().manifest.revision,
          html: source.innerHTML,
        };
        host.refresh({ anchor: landing, focus: landing });
      } catch (reason) {
        host.onError(reason);
        return;
      }
    } else if (cut)
      host.mutate(range!, () => {
        host.deleteRange(range!);
        host.select(range!.startContainer, range!.startOffset);
      });
    event.clipboardData.setData("text/html", source.innerHTML);
    event.clipboardData.setData("text/plain", sourceSelectionText(source));
  }

  return {
    paste,
    copy,
    setPendingPasteMode(mode) {
      pendingPasteMode = mode;
    },
    clearPendingCut() {
      pendingCut = undefined;
    },
  };
}
