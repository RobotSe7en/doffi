import {
  hasUnloadedWordWebFonts,
  loadWordWebFonts,
  resolveWordWebFontPreview,
} from "@doffi/render";
import type { WordWebFont } from "@doffi/render";
import { bookmark, restoreBookmark } from "./dom.js";
import type { SelectionBookmark } from "./dom.js";
import type { SourceProjection } from "./projection.js";
import type { WordMultiSelection } from "../word-multi-selection.js";

interface LivePreviewTextWrap {
  readonly originalText: Text;
  readonly originalData: string;
  readonly wrapper: HTMLSpanElement;
  readonly leadingText: Text | undefined;
  readonly trailingText: Text | undefined;
}

export interface WordLivePreviewHost {
  readonly document: Document;
  readonly wordWebFonts?: readonly WordWebFont[];
  readonly multiSelection: WordMultiSelection;
  getFrame(): Document | undefined;
  getRoot(): HTMLElement | undefined;
  getProjection(): SourceProjection;
  getSavedSelection(): SelectionBookmark | undefined;
  selectedRange(): Range | undefined;
  selectedParagraphs(focus?: boolean): HTMLElement[];
  isDisposed(): boolean;
  hasPendingLocalReflow(): boolean;
  pauseMeasurement(paused: boolean): void;
}

export interface WordLivePreviewController {
  apply(
    properties: Readonly<Record<string, string>> | null,
    scope?: "run" | "paragraph" | "theme",
    themeColors?: Readonly<Record<string, string | undefined>>,
  ): void;
  clear(): void;
  isActive(): boolean;
  isMeasurementPaused(): boolean;
  hasWraps(): boolean;
  isSelectionSuppressed(): boolean;
  withPreviewDisabled<T>(run: () => T): T;
  dispose(): void;
}

const FONT_ROLES = ["ascii", "hAnsi", "eastAsia", "cs"] as const;
const THEME_ALIASES: Readonly<Record<string, string>> = {
  dk1: "tx1",
  lt1: "bg1",
  dk2: "tx2",
  lt2: "bg2",
};

export function createWordLivePreview(host: WordLivePreviewHost): WordLivePreviewController {
  let styleEl: HTMLStyleElement | undefined;
  let scope: "run" | "paragraph" | "theme" | undefined;
  let measurementPaused = false;
  let wraps: LivePreviewTextWrap[] = [];
  let originalSelection:
    | {
        readonly anchorNode: Node;
        readonly anchorOffset: number;
        readonly focusNode: Node;
        readonly focusOffset: number;
      }
    | undefined;
  let savedBookmark: SelectionBookmark | undefined;
  let suppressSelectionChange = false;
  let suppressTimer: number | undefined;
  let suppressTimerView: Window | null = null;
  let fontTimer: number | undefined;
  let fontGeneration = 0;

  const clearSuppressTimer = (): void => {
    if (suppressTimer !== undefined) {
      suppressTimerView?.clearTimeout(suppressTimer);
      suppressTimer = undefined;
      suppressTimerView = null;
    }
  };

  const suppressPreviewSelectionEvent = (): void => {
    clearSuppressTimer();
    suppressSelectionChange = true;
    const view = host.getFrame()?.defaultView ?? host.document.defaultView;
    if (view) {
      suppressTimerView = view;
      suppressTimer = view.setTimeout(() => {
        suppressTimer = undefined;
        suppressTimerView = null;
        suppressSelectionChange = false;
      }, 0);
    } else {
      suppressSelectionChange = false;
    }
  };

  const unwrapRuns = (): void => {
    if (!wraps.length) {
      originalSelection = undefined;
      savedBookmark = undefined;
      return;
    }
    const activeWraps = wraps;
    wraps = [];
    const origSel = originalSelection;
    const origBookmark = savedBookmark;
    originalSelection = undefined;
    savedBookmark = undefined;
    suppressSelectionChange = true;
    for (let i = activeWraps.length - 1; i >= 0; i--) {
      const item = activeWraps[i]!;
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
    const frame = host.getFrame();
    const root = host.getRoot();
    const projection = host.getProjection();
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

  const ensureRunWraps = (): boolean => {
    if (wraps.length > 0) return true;
    const frame = host.getFrame();
    const root = host.getRoot();
    if (!frame || !root) return false;
    const projection = host.getProjection();
    let range = host.selectedRange();
    const hostSaved = host.getSavedSelection();
    if (!range && hostSaved) {
      suppressSelectionChange = true;
      restoreBookmark(root, hostSaved, projection.ignored);
      suppressPreviewSelectionEvent();
      range = host.selectedRange();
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
        !root.contains(text) ||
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
    originalSelection =
      sel?.anchorNode && sel.focusNode
        ? {
            anchorNode: sel.anchorNode,
            anchorOffset: sel.anchorOffset,
            focusNode: sel.focusNode,
            focusOffset: sel.focusOffset,
          }
        : undefined;
    savedBookmark = bookmark(root, projection.ignored, { includePath: true }) ?? hostSaved;
    suppressSelectionChange = true;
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
      wraps.push({ originalText: text, originalData, wrapper, leadingText, trailingText });
    }
    if (sel && wraps.length) {
      const first = wraps[0]!.originalText;
      const last = wraps.at(-1)!.originalText;
      try {
        if (isBackward) sel.setBaseAndExtent(last, last.data.length, first, 0);
        else sel.setBaseAndExtent(first, 0, last, last.data.length);
      } catch {
        /* Keep visual preview even if selection endpoints cannot be set. */
      }
    }
    suppressPreviewSelectionEvent();
    return wraps.length > 0;
  };

  const clear = (): void => {
    fontGeneration++;
    if (fontTimer !== undefined) {
      host.document.defaultView?.clearTimeout(fontTimer);
      fontTimer = undefined;
    }
    styleEl?.remove();
    styleEl = undefined;
    scope = undefined;
    unwrapRuns();
    if (measurementPaused) {
      measurementPaused = false;
      if (!host.hasPendingLocalReflow()) host.pauseMeasurement(false);
    }
  };

  const apply = (
    properties: Readonly<Record<string, string>> | null,
    nextScope: "run" | "paragraph" | "theme" = "run",
    themeColors?: Readonly<Record<string, string | undefined>>,
  ): void => {
    const frame = host.getFrame();
    const root = host.getRoot();
    if (!frame || !root || !properties) {
      clear();
      return;
    }
    if (scope && scope !== nextScope) {
      clear();
    }
    fontGeneration++;
    if (fontTimer !== undefined) {
      host.document.defaultView?.clearTimeout(fontTimer);
      fontTimer = undefined;
    }
    const effectiveProperties: Record<string, string> = { ...properties };
    if (effectiveProperties["font-family"] && host.wordWebFonts?.length) {
      const resolved = resolveWordWebFontPreview(
        host.wordWebFonts,
        effectiveProperties["font-family"],
      );
      effectiveProperties["font-family"] = resolved.stack;
      for (const role of FONT_ROLES) {
        if (effectiveProperties["--word-font-" + role] !== undefined) {
          effectiveProperties["--word-font-" + role] = resolved.stack;
        }
      }
      if (resolved.faces.length && hasUnloadedWordWebFonts(frame, resolved.faces)) {
        const expectedGen = fontGeneration;
        const targetFrame = frame;
        const facesToLoad = resolved.faces;
        fontTimer = host.document.defaultView?.setTimeout(() => {
          fontTimer = undefined;
          if (host.isDisposed() || expectedGen !== fontGeneration) return;
          void loadWordWebFonts(targetFrame, facesToLoad).catch(() => {});
        }, 50);
      }
    }
    const rules: string[] = [];
    if (nextScope === "theme") {
      if (themeColors) {
        const vars = Object.entries(themeColors)
          .filter((entry): entry is [string, string] => Boolean(entry[1]))
          .flatMap(([k, hex]) => {
            const val = "#" + hex.replace(/^#/, "");
            const alias = THEME_ALIASES[k];
            return [
              `--office-theme-${k}:${val}!important`,
              ...(alias ? [`--office-theme-${alias}:${val}!important`] : []),
            ];
          });
        if (vars.length) rules.push(`[data-office-kind="document"]{${vars.join(";")}}`);
      }
      const decls = Object.entries(effectiveProperties)
        .map(([k, v]) => `${k}:${v}!important`)
        .join(";");
      if (decls) rules.push(`h1,h2,h3,p{${decls}}`);
    } else if (nextScope === "run" && !host.multiSelection.size) {
      if (!ensureRunWraps()) {
        clear();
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
      const activeParas = host
        .selectedParagraphs(false)
        .map((p) => p.dataset.nodeId)
        .filter((id): id is string => Boolean(id));
      const hostSaved = host.getSavedSelection();
      const fallbackId =
        !activeParas.length && hostSaved?.anchor.nodeId
          ? root
              .querySelector<HTMLElement>(`[data-node-id="${CSS.escape(hostSaved.anchor.nodeId)}"]`)
              ?.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6,li")?.dataset.nodeId
          : undefined;
      const targetIds = host.multiSelection.size
        ? [...new Set(host.multiSelection.ranges().map((r) => r.nodeId))]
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
      clear();
      return;
    }
    if (!measurementPaused) {
      measurementPaused = true;
      host.pauseMeasurement(true);
    }
    if (!styleEl || !styleEl.isConnected) {
      const style = frame.createElement("style");
      style.dataset.sdkLivePreview = "true";
      frame.head.append(style);
      styleEl = style;
    }
    scope = nextScope;
    styleEl.textContent = rules.join("\n");
  };

  return {
    apply,
    clear,
    isActive: () => Boolean(styleEl || wraps.length),
    isMeasurementPaused: () => measurementPaused,
    hasWraps: () => wraps.length > 0,
    isSelectionSuppressed: () => suppressSelectionChange,
    withPreviewDisabled<T>(run: () => T): T {
      const had = Boolean(styleEl && !styleEl.disabled);
      if (had && styleEl) styleEl.disabled = true;
      try {
        return run();
      } finally {
        if (had && styleEl) styleEl.disabled = false;
      }
    },
    dispose(): void {
      clear();
      clearSuppressTimer();
      suppressSelectionChange = false;
    },
  };
}
