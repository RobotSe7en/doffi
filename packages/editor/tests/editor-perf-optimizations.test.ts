import {
  createDocumentSession,
  createWordDocument,
  createWorkbook,
  openDocument,
} from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";
import { afterEach, describe, expect, test, vi } from "vitest";
import { readTextFormat } from "../src/text-format-state.js";
import { bookmark, restoreBookmark } from "../src/rich-text/dom.js";
import { createWordFindPanel, MAX_WORD_FIND_RENDER_ITEMS, WORD_FIND_DEBOUNCE_MS } from "../src/rich-text/word-find-panel.js";
import { manifestAssetsEqual } from "../src/interaction.js";
import { getDocumentRootId } from "../src/word-dialog-kit.js";
import { buildWordTableGrid, locateWordCellGrid } from "../src/table-grid.js";
import { ensureOfficeStyle } from "../src/react-office/style-inject.js";
import { captureFormatPainterSnapshot } from "../src/react-office/ribbon-types.js";
import { WorkbookSystemClipboard } from "../src/workbook/system-clipboard.js";
import { createEditorCommands } from "../src/commands.js";
import { createWorkbookAuxiliaryPanels } from "../src/workbook/editor-shared.js";
import type { WorkbookControlsHost } from "../src/workbook/controls-host.js";
import type { WorkbookEditorUi } from "../src/workbook/editor-ui.js";

// Lightweight pure-Node DOM harness matching what Vitest runs without jsdom.
class FakeNode {
  nodeType: number;
  textContent: string | null = null;
  parentElement: FakeElement | null = null;
  parentNode: FakeNode | null = null;
  childNodes: FakeNode[] = [];
  ownerDocument!: FakeDocument;

  constructor(nodeType: number) {
    this.nodeType = nodeType;
  }

  get firstChild(): FakeNode | null {
    return this.childNodes[0] ?? null;
  }

  get lastChild(): FakeNode | null {
    return this.childNodes[this.childNodes.length - 1] ?? null;
  }

  get previousSibling(): FakeNode | null {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx > 0 ? this.parentNode.childNodes[idx - 1]! : null;
  }

  get nextSibling(): FakeNode | null {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx >= 0 && idx + 1 < this.parentNode.childNodes.length
      ? this.parentNode.childNodes[idx + 1]!
      : null;
  }

  contains(other: FakeNode | null): boolean {
    for (let cur = other; cur; cur = cur.parentNode) {
      if (cur === this) return true;
    }
    return false;
  }

  get isConnected(): boolean {
    for (let cur: FakeNode | null = this; cur; cur = cur.parentNode) {
      if (cur === this.ownerDocument.root || cur === this.ownerDocument.head) return true;
    }
    return false;
  }
}

class FakeText extends FakeNode {
  constructor(text: string, ownerDocument: FakeDocument) {
    super(3);
    this.textContent = text;
    this.ownerDocument = ownerDocument;
  }
}

class FakeElement extends FakeNode {
  tagName: string;
  localName: string;
  attributes = new Map<string, string>();
  dataset: Record<string, string> = {};
  className = "";
  type = "";
  value = "";
  placeholder = "";
  checked = false;
  disabled = false;
  hidden = false;
  readOnly = false;
  maxLength = 0;
  open = false;
  scrollTop = 0;
  scrollLeft = 0;
  onSiblingScan?: () => void;
  listeners = new Map<string, Array<{ fn: (event: unknown) => void; signal?: AbortSignal }>>();
  classList = {
    toggle: (_cls: string, _force?: boolean) => {},
    add: (..._cls: string[]) => {},
    remove: (..._cls: string[]) => {},
    contains: (_cls: string) => false,
  };
  style: Record<string, string> & {
    cssText: string;
    setProperty(k: string, v: string): void;
    getPropertyValue(k: string): string;
  };

  constructor(tagName: string, ownerDocument: FakeDocument) {
    super(1);
    this.localName = tagName.toLowerCase();
    this.tagName = tagName.toUpperCase();
    this.ownerDocument = ownerDocument;
    const props = new Map<string, string>();
    const self = this;
    this.style = {
      cssText: "",
      setProperty(k: string, v: string) {
        props.set(k, v);
        (self.style as Record<string, string>)[k] = v;
      },
      getPropertyValue(k: string) {
        return props.get(k) ?? (self.style as Record<string, string>)[k] ?? "";
      },
    } as FakeElement["style"];
  }

  get firstElementChild(): FakeElement | null {
    for (const child of this.childNodes) {
      if (child instanceof FakeElement) return child;
    }
    return null;
  }

  get nextElementSibling(): FakeElement | null {
    this.onSiblingScan?.();
    let cur = this.nextSibling;
    while (cur && !(cur instanceof FakeElement)) cur = cur.nextSibling;
    return (cur as FakeElement | null) ?? null;
  }

  get previousElementSibling(): FakeElement | null {
    this.onSiblingScan?.();
    let cur = this.previousSibling;
    while (cur && !(cur instanceof FakeElement)) cur = cur.previousSibling;
    return (cur as FakeElement | null) ?? null;
  }

  get children(): FakeElement[] {
    this.onSiblingScan?.();
    return this.childNodes.filter((n): n is FakeElement => n instanceof FakeElement);
  }

  setAttribute(name: string, value: string): void {
    this.attributes.set(name, value);
    if (name.startsWith("data-")) {
      const camel = name
        .slice(5)
        .replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
      this.dataset[camel] = value;
    }
  }

  getAttribute(name: string): string | null {
    return this.attributes.get(name) ?? null;
  }

  hasAttribute(name: string): boolean {
    return this.attributes.has(name);
  }

  removeAttribute(name: string): void {
    this.attributes.delete(name);
    if (name.startsWith("data-")) {
      const camel = name
        .slice(5)
        .replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
      delete this.dataset[camel];
    }
  }

  append(...nodes: Array<FakeNode | string>): void {
    for (const entry of nodes) {
      const node = typeof entry === "string" ? new FakeText(entry, this.ownerDocument) : entry;
      this.removeChildNode(node);
      node.parentNode = this;
      node.parentElement = this;
      this.childNodes.push(node);
    }
  }

  appendChild<T extends FakeNode>(node: T): T {
    this.append(node);
    return node;
  }

  prepend(...nodes: Array<FakeNode | string>): void {
    for (let i = nodes.length - 1; i >= 0; i--) {
      const entry = nodes[i]!;
      const node = typeof entry === "string" ? new FakeText(entry, this.ownerDocument) : entry;
      this.removeChildNode(node);
      node.parentNode = this;
      node.parentElement = this;
      this.childNodes.unshift(node);
    }
  }

  insertBefore(node: FakeNode, before: FakeNode | null): FakeNode {
    this.removeChildNode(node);
    node.parentNode = this;
    node.parentElement = this;
    if (!before) {
      this.childNodes.push(node);
      return node;
    }
    const idx = this.childNodes.indexOf(before);
    if (idx === -1) this.childNodes.push(node);
    else this.childNodes.splice(idx, 0, node);
    return node;
  }

  replaceChildren(...nodes: Array<FakeNode | string>): void {
    for (const child of this.childNodes) {
      child.parentNode = null;
      child.parentElement = null;
    }
    this.childNodes.length = 0;
    this.append(...nodes);
  }

  remove(): void {
    if (this.parentNode && this.parentNode instanceof FakeElement) {
      this.parentNode.removeChildNode(this);
    }
  }

  private removeChildNode(node: FakeNode): void {
    if (node.parentNode && node.parentNode instanceof FakeElement) {
      const list = node.parentNode.childNodes;
      const idx = list.indexOf(node);
      if (idx !== -1) list.splice(idx, 1);
    }
    node.parentNode = null;
    node.parentElement = null;
  }

  matches(selector: string): boolean {
    const parts = selector.split(",").map((s) => s.trim());
    return parts.some((part) => {
      if (part === this.localName) return true;
      const attrMatch = /^\[([a-z0-9-]+)(?:="([^"]*)")?\]$/i.exec(part);
      if (attrMatch) {
        const val = this.getAttribute(attrMatch[1]!);
        return attrMatch[2] === undefined ? val !== null : val === attrMatch[2];
      }
      const styleAttrMatch = /^style\[data-doffi-style="([^"]+)"\]$/.exec(part);
      if (styleAttrMatch) {
        return this.localName === "style" && this.getAttribute("data-doffi-style") === styleAttrMatch[1];
      }
      return false;
    });
  }

  closest<T extends Element = Element>(selector: string): T | null {
    for (let cur: FakeElement | null = this; cur; cur = cur.parentElement) {
      if (cur.matches(selector)) return cur as unknown as T;
    }
    return null;
  }

  querySelector<T extends Element = Element>(selector: string): T | null {
    for (const child of this.childNodes) {
      if (!(child instanceof FakeElement)) continue;
      if (child.matches(selector)) return child as unknown as T;
      const found = child.querySelector<T>(selector);
      if (found) return found;
    }
    return null;
  }

  querySelectorAll<T extends Element = Element>(selector: string): T[] {
    const matches: T[] = [];
    const walk = (el: FakeElement) => {
      for (const child of el.childNodes) {
        if (!(child instanceof FakeElement)) continue;
        if (child.matches(selector)) matches.push(child as unknown as T);
        walk(child);
      }
    };
    walk(this);
    return matches;
  }

  getRootNode(): FakeNode {
    let cur: FakeNode = this;
    while (cur.parentNode) cur = cur.parentNode;
    return cur;
  }

  addEventListener(type: string, fn: (event: unknown) => void, options?: { signal?: AbortSignal }): void {
    const list = this.listeners.get(type) ?? [];
    list.push({ fn, ...(options?.signal ? { signal: options.signal } : {}) });
    this.listeners.set(type, list);
  }

  dispatchEvent(type: string, event: Record<string, unknown> = {}): void {
    for (const entry of [...(this.listeners.get(type) ?? [])]) {
      if (entry.signal?.aborted) continue;
      entry.fn({ type, target: this, currentTarget: this, preventDefault() {}, ...event });
    }
  }

  focus(): void {}
  select(): void {}
  scrollIntoView(): void {}
}

class FakeRange {
  startContainer: FakeNode;
  startOffset: number;
  endContainer: FakeNode;
  endOffset: number;
  doc: FakeDocument;

  constructor(doc: FakeDocument, startContainer: FakeNode, startOffset: number, endContainer: FakeNode, endOffset: number) {
    this.doc = doc;
    this.startContainer = startContainer;
    this.startOffset = startOffset;
    this.endContainer = endContainer;
    this.endOffset = endOffset;
  }

  get collapsed(): boolean {
    return this.startContainer === this.endContainer && this.startOffset === this.endOffset;
  }

  get commonAncestorContainer(): FakeNode {
    const ancestors = new Set<FakeNode>();
    for (let cur: FakeNode | null = this.startContainer; cur; cur = cur.parentNode) {
      ancestors.add(cur);
    }
    for (let cur: FakeNode | null = this.endContainer; cur; cur = cur.parentNode) {
      if (ancestors.has(cur)) return cur;
    }
    return this.doc.root;
  }

  setStart(node: FakeNode, offset: number): void {
    this.startContainer = node;
    this.startOffset = offset;
  }

  setEnd(node: FakeNode, offset: number): void {
    this.endContainer = node;
    this.endOffset = offset;
  }

  selectNodeContents(node: FakeNode): void {
    this.startContainer = node;
    this.startOffset = 0;
    this.endContainer = node;
    this.endOffset = node.nodeType === 3 ? (node.textContent?.length ?? 0) : node.childNodes.length;
  }

  intersectsNode(node: FakeNode): boolean {
    const ordered = this.doc.order();
    const startIdx = ordered.indexOf(this.startContainer);
    const endIdx = ordered.indexOf(this.endContainer);
    const nodeIdx = ordered.indexOf(node);
    return nodeIdx >= startIdx && nodeIdx <= endIdx;
  }

  compareBoundaryPoints(how: number, other: FakeRange): number {
    const ordered = this.doc.order();
    const pos = (c: FakeNode, off: number) => ordered.indexOf(c) * 10_000 + off;
    const a =
      how === 0 || how === 3
        ? pos(this.startContainer, this.startOffset)
        : pos(this.endContainer, this.endOffset);
    const b =
      how === 0 || how === 1
        ? pos(other.startContainer, other.startOffset)
        : pos(other.endContainer, other.endOffset);
    return a === b ? 0 : a < b ? -1 : 1;
  }
}

class FakeDocument {
  root!: FakeElement;
  head!: FakeElement;
  selectionState: {
    anchorNode: FakeNode | null;
    anchorOffset: number;
    focusNode: FakeNode | null;
    focusOffset: number;
    isCollapsed: boolean;
    ranges: FakeRange[];
    removeAllRanges(): void;
    addRange(range: FakeRange): void;
    setBaseAndExtent(a: FakeNode, ao: number, f: FakeNode, fo: number): void;
  };
  defaultView: {
    getComputedStyle(el: FakeElement): CSSStyleDeclaration;
    setTimeout: typeof setTimeout;
    clearTimeout: typeof clearTimeout;
    HTMLInputElement: { [Symbol.hasInstance](value: unknown): boolean };
  };

  constructor(computedStyleOf: (el: FakeElement) => Record<string, string>) {
    this.root = new FakeElement("article", this);
    this.head = new FakeElement("head", this);
    const state = {
      anchorNode: null as FakeNode | null,
      anchorOffset: 0,
      focusNode: null as FakeNode | null,
      focusOffset: 0,
      isCollapsed: true,
      ranges: [] as FakeRange[],
      removeAllRanges() {
        state.ranges.length = 0;
      },
      addRange(range: FakeRange) {
        state.ranges.push(range);
        state.anchorNode = range.startContainer;
        state.anchorOffset = range.startOffset;
        state.focusNode = range.endContainer;
        state.focusOffset = range.endOffset;
        state.isCollapsed = range.collapsed;
      },
      setBaseAndExtent(a: FakeNode, ao: number, f: FakeNode, fo: number) {
        state.anchorNode = a;
        state.anchorOffset = ao;
        state.focusNode = f;
        state.focusOffset = fo;
        state.isCollapsed = a === f && ao === fo;
      },
    };
    this.selectionState = state;
    this.defaultView = {
      setTimeout,
      clearTimeout,
      HTMLInputElement: {
        [Symbol.hasInstance]: (value: unknown) =>
          value instanceof FakeElement && value.localName === "input",
      },
      getComputedStyle(el: FakeElement): CSSStyleDeclaration {
        const raw = computedStyleOf(el);
        return {
          ...raw,
          getPropertyValue(prop: string): string {
            return raw[prop] ?? "";
          },
        } as unknown as CSSStyleDeclaration;
      },
    };
  }

  createElement(tag: string): FakeElement {
    return new FakeElement(tag, this);
  }

  createTextNode(text: string): FakeText {
    return new FakeText(text, this);
  }

  createRange(): FakeRange {
    return new FakeRange(this, this.root, 0, this.root, 0);
  }

  createTreeWalker(ancestor: FakeNode, whatToShow: number): { nextNode(): FakeNode | null } {
    const nodes: FakeNode[] = [];
    const walk = (node: FakeNode) => {
      if ((whatToShow === 4 && node.nodeType === 3) || whatToShow !== 4) {
        if (node !== ancestor) nodes.push(node);
      }
      for (const child of node.childNodes) walk(child);
    };
    walk(ancestor);
    let idx = 0;
    return { nextNode: () => nodes[idx++] ?? null };
  }

  getSelection() {
    return this.selectionState;
  }

  order(): FakeNode[] {
    const out: FakeNode[] = [];
    const walk = (n: FakeNode) => {
      out.push(n);
      for (const c of n.childNodes) walk(c);
    };
    walk(this.root);
    return out;
  }
}

afterEach(() => {
  vi.useRealTimers();
});

describe("editor performance and correctness optimizations", () => {
  test("readTextFormat deduplicates text runs in same span and hoists paragraph computed style", () => {
    const styleCalls = new Map<FakeElement, number>();
    const doc = new FakeDocument((el) => {
      styleCalls.set(el, (styleCalls.get(el) ?? 0) + 1);
      if (el.localName === "span") {
        return {
          fontWeight: el.dataset.weight ?? "400",
          fontStyle: "normal",
          textDecorationLine: el.dataset.deco ?? "none",
          verticalAlign: "baseline",
          backgroundColor: "transparent",
          fontSize: "16px",
          fontFamily: "SimSun",
          color: "rgb(0, 0, 0)",
          textAlign: "left",
        };
      }
      return {
        fontWeight: "400",
        fontStyle: "normal",
        textDecorationLine: "none",
        verticalAlign: "baseline",
        backgroundColor: "transparent",
        fontSize: "16px",
        fontFamily: "SimSun",
        color: "rgb(0, 0, 0)",
        textAlign: "left",
        "line-height": "1.5",
      };
    });

    const p = doc.createElement("p");
    p.setAttribute("data-word-style", "BodyText");
    const span = doc.createElement("span");
    span.setAttribute("data-weight", "700");
    span.setAttribute("data-deco", "underline");
    const t1 = doc.createTextNode("Hello ");
    const t2 = doc.createTextNode("World");
    const t3 = doc.createTextNode("!");
    span.append(t1, t2, t3);
    p.append(span);
    doc.root.append(p);

    const range = doc.createRange();
    range.setStart(t1, 0);
    range.setEnd(t3, 1);

    const result = readTextFormat(
      doc.root as unknown as HTMLElement,
      range as unknown as Range,
    );

    expect(result.enabled).toBe(true);
    expect(result.hasSelection).toBe(true);
    expect(result.bold).toBe(true);
    expect(result.underline).toBe(true);
    expect(result.paragraphStyleId).toBe("BodyText");
    expect(result.paragraphProperties?.["line-height"]).toBe("1.5");
    // Deduplicated to 1 getComputedStyle per element + 1 for the paragraph (not 30x for 30 props!).
    expect(styleCalls.get(span)).toBe(1);
    expect(styleCalls.get(p)).toBe(1);
    expect(styleCalls.get(doc.root)).toBe(1);
  });

  test("readTextFormat fast-paths collapsed caret typing overrides and returns mixed Ctrl+A properties accurately", () => {
    const doc = new FakeDocument((el) => ({
      fontWeight: el.dataset.weight ?? "400",
      fontStyle: el.dataset.italic ?? "normal",
      textDecorationLine: el.dataset.deco ?? "none",
      verticalAlign: "baseline",
      backgroundColor: "transparent",
      fontSize: el.dataset.size ?? "16px",
      fontFamily: "SimSun",
      color: "rgb(0, 0, 0)",
      textAlign: el.dataset.align ?? "left",
    }));

    const p1 = doc.createElement("p");
    const s1 = doc.createElement("span");
    s1.setAttribute("data-weight", "700");
    s1.setAttribute("data-italic", "italic");
    s1.setAttribute("data-deco", "underline line-through");
    s1.setAttribute("data-size", "24px");
    s1.setAttribute("data-align", "center");
    const t1 = doc.createTextNode("Heading");
    s1.append(t1);
    p1.append(s1);

    const p2 = doc.createElement("p");
    const s2 = doc.createElement("span");
    s2.setAttribute("data-weight", "400");
    s2.setAttribute("data-italic", "normal");
    s2.setAttribute("data-deco", "none");
    s2.setAttribute("data-size", "12px");
    s2.setAttribute("data-align", "left");
    const t2 = doc.createTextNode("Body");
    s2.append(t2);
    p2.append(s2);
    doc.root.append(p1, p2);

    const collapsed = doc.createRange();
    collapsed.setStart(t2, 2);
    collapsed.setEnd(t2, 2);
    const caretState = readTextFormat(
      doc.root as unknown as HTMLElement,
      collapsed as unknown as Range,
      new Map([
        ["font-weight", "bold"],
        ["font-size", "14"],
        ["text-decoration", "underline"],
      ]),
    );
    expect(caretState.hasSelection).toBe(false);
    expect(caretState.bold).toBe(true);
    expect(caretState.fontSize).toBe(14);
    expect(caretState.underline).toBe(true);

    const all = doc.createRange();
    all.setStart(t1, 0);
    all.setEnd(t2, 4);
    const mixed = readTextFormat(doc.root as unknown as HTMLElement, all as unknown as Range);
    expect(mixed.hasSelection).toBe(true);
    expect(mixed.bold).toBeUndefined();
    expect(mixed.italic).toBeUndefined();
    expect(mixed.underline).toBeUndefined();
    expect(mixed.strikethrough).toBeUndefined();
    expect(mixed.fontSize).toBeUndefined();
    expect(mixed.alignment).toBeUndefined();
  });

  test("bookmark skips full sibling walk on fast path, preserves path on includePath, and avoids duplicate nodeId splits", () => {
    const originalCss = globalThis.CSS;
    Object.defineProperty(globalThis, "CSS", {
      configurable: true,
      value: { escape: (s: string) => s },
    });
    try {
      const doc = new FakeDocument(() => ({}));
      let earlierSiblingScans = 0;

      const p0 = doc.createElement("p");
      p0.setAttribute("data-node-id", "p-0");
      p0.onSiblingScan = () => {
        earlierSiblingScans++;
      };
      const p1 = doc.createElement("p");
      p1.setAttribute("data-node-id", "p-1");
      p1.onSiblingScan = () => {
        earlierSiblingScans++;
      };
      const p2 = doc.createElement("p");
      p2.setAttribute("data-node-id", "p-2");
      const t2 = doc.createTextNode("Hello world");
      p2.append(t2);
      doc.root.append(p0, p1, p2);

      doc.selectionState.anchorNode = t2;
      doc.selectionState.anchorOffset = 5;
      doc.selectionState.focusNode = t2;
      doc.selectionState.focusOffset = 5;
      doc.selectionState.isCollapsed = true;

      const bm = bookmark(doc.root as unknown as HTMLElement, () => false);
      expect(bm).toBeDefined();
      expect(bm!.anchor).toBe(bm!.focus);
      expect(bm!.anchor.nodeId).toBe("p-2");
      expect(bm!.anchor.path).toEqual([]);
      expect(bm!.anchor.offset).toBe(5);
      // Earlier siblings were not traversed at all.
      expect(earlierSiblingScans).toBe(0);

      // includePath retains structural fallback path so restoreBookmark still targets p2 if nodeId is gone.
      const bmWithPath = bookmark(doc.root as unknown as HTMLElement, () => false, {
        includePath: true,
      });
      expect(bmWithPath!.anchor.nodeId).toBe("p-2");
      expect(bmWithPath!.anchor.path).toEqual([2]);
      p2.removeAttribute("data-node-id");
      doc.selectionState.setBaseAndExtent(doc.root, 0, doc.root, 0);
      restoreBookmark(doc.root as unknown as HTMLElement, bmWithPath, () => false);
      expect(doc.selectionState.anchorNode).toBe(t2);
      expect(doc.selectionState.anchorOffset).toBe(5);

      // Duplicate data-node-id (both adjacent p-1 and non-adjacent p-0) falls back to structural path.
      p2.setAttribute("data-node-id", "p-1");
      const adjacentSplit = bookmark(doc.root as unknown as HTMLElement, () => false, {
        includePath: true,
      });
      expect(adjacentSplit!.anchor.nodeId).toBeUndefined();
      expect(adjacentSplit!.anchor.path).toEqual([2]);

      p2.setAttribute("data-node-id", "p-0");
      const nonAdjacentSplit = bookmark(doc.root as unknown as HTMLElement, () => false, {
        includePath: true,
      });
      expect(nonAdjacentSplit!.anchor.nodeId).toBeUndefined();
      expect(nonAdjacentSplit!.anchor.path).toEqual([2]);
      doc.selectionState.setBaseAndExtent(doc.root, 0, doc.root, 0);
      restoreBookmark(doc.root as unknown as HTMLElement, nonAdjacentSplit, () => false);
      expect(doc.selectionState.anchorNode).toBe(t2);
      expect(doc.selectionState.anchorOffset).toBe(5);

      // Fallback path computation when data-node-id is absent computes ordinals cleanly.
      const wrapper = doc.createElement("div");
      const ignoredPrev = doc.createElement("span");
      ignoredPrev.setAttribute("data-ignore", "1");
      const realPrev = doc.createElement("p");
      const targetP = doc.createElement("p");
      const t3 = doc.createTextNode("abc");
      targetP.append(t3);
      wrapper.append(ignoredPrev, realPrev, targetP);
      doc.root.append(wrapper);

      doc.selectionState.anchorNode = t3;
      doc.selectionState.anchorOffset = 2;
      doc.selectionState.focusNode = t3;
      doc.selectionState.focusOffset = 2;
      doc.selectionState.isCollapsed = true;

      const bmNoId = bookmark(
        doc.root as unknown as HTMLElement,
        (n) => n instanceof FakeElement && n.hasAttribute("data-ignore"),
      );
      expect(bmNoId!.anchor.nodeId).toBeUndefined();
      expect(bmNoId!.anchor.path).toEqual([3, 1]);
      expect(bmNoId!.anchor.offset).toBe(2);
    } finally {
      Object.defineProperty(globalThis, "CSS", { configurable: true, value: originalCss });
    }
  });

  test("getDocumentRootId resolves root in O(1), ignores comments/head/style, and caches per snapshot", () => {
    const model = openDocument(createWordDocument({ documentId: "root-id-test" }), {
      kind: "document",
    });
    const rootId = getDocumentRootId(model);
    expect(rootId.length).toBeGreaterThan(0);
    // Repeat call hits snapshot cache.
    expect(getDocumentRootId(model)).toBe(rootId);

    // Snapshot-only fallback ignores fake attributes inside comments, <head>, and <style>.
    const stubModel = {
      snapshot: () =>
        ({
          html:
            '<!-- <article data-office-kind="document" data-node-id="fake-comment"></article> -->' +
            '<head><style>/* <article data-node-id="fake-style" data-office-kind="document"> */</style></head>' +
            '<body><article data-node-id="doc-root-42" data-office-kind="document"><p>Hi</p></article></body>',
          metadata: {},
        }) as unknown as ReturnType<ContentDocumentModel["snapshot"]>,
    };
    expect(getDocumentRootId(stubModel)).toBe("doc-root-42");

    expect(() =>
      getDocumentRootId({
        snapshot: () =>
          ({ html: "<section>No root</section>", metadata: {} }) as unknown as ReturnType<
            ContentDocumentModel["snapshot"]
          >,
      }),
    ).toThrowError(/文档根节点不存在/);
  });

  test("buildWordTableGrid and locateWordCellGrid resolve rowspan and colspan offsets", () => {
    const nodes = new Map<string, ReturnType<ContentDocumentModel["getNode"]>>([
      ["tbl", { nodeId: "tbl", parentNodeId: "doc", tagName: "table", attributes: {}, styles: {}, text: "", childNodeIds: ["tbody"] }],
      ["tbody", { nodeId: "tbody", parentNodeId: "tbl", tagName: "tbody", attributes: {}, styles: {}, text: "", childNodeIds: ["r0", "r1"] }],
      ["r0", { nodeId: "r0", parentNodeId: "tbody", tagName: "tr", attributes: {}, styles: {}, text: "", childNodeIds: ["c00", "c01"] }],
      ["r1", { nodeId: "r1", parentNodeId: "tbody", tagName: "tr", attributes: {}, styles: {}, text: "", childNodeIds: ["c11"] }],
      ["c00", { nodeId: "c00", parentNodeId: "r0", tagName: "td", attributes: { rowspan: "2" }, styles: {}, text: "", childNodeIds: [] }],
      ["c01", { nodeId: "c01", parentNodeId: "r0", tagName: "td", attributes: { colspan: "2" }, styles: {}, text: "", childNodeIds: [] }],
      ["c11", { nodeId: "c11", parentNodeId: "r1", tagName: "td", attributes: {}, styles: {}, text: "", childNodeIds: [] }],
    ]);
    const stubModel: Pick<ContentDocumentModel, "getNode"> = {
      getNode: (id) => nodes.get(id),
    };
    const grid = buildWordTableGrid(stubModel, "tbl");
    expect(grid?.rowIds).toEqual(["r0", "r1"]);
    expect(locateWordCellGrid(stubModel, "tbl", "c00")).toEqual({ row: 0, column: 0, rows: 2, columns: 1 });
    expect(locateWordCellGrid(stubModel, "tbl", "c01")).toEqual({ row: 0, column: 1, rows: 1, columns: 2 });
    expect(locateWordCellGrid(stubModel, "tbl", "c11")).toEqual({ row: 1, column: 1, rows: 1, columns: 1 });
  });

  test("createWordFindPanel debounces search, caps rendered buttons at 200, caches Next/Prev, and aborts on close", () => {
    vi.useFakeTimers();
    const doc = new FakeDocument(() => ({}));
    const shadow = doc.createElement("div");
    const stage = doc.createElement("div");
    shadow.append(stage);

    const model = openDocument(createWordDocument({ documentId: "find-panel-test" }), {
      kind: "document",
    });
    const session = createDocumentSession(model);
    const snap0 = session.snapshot();
    const pId = snap0.metadata.sections[0]!.rootNodeId;
    const pNode = session.getNode(pId);
    const firstParaId = pNode?.childNodeIds[0] ?? pId;
    const repeated = Array.from({ length: 240 }, () => "needle").join(" ");
    const cand = session.prepare({
      protocolVersion: 1,
      documentId: snap0.manifest.documentId,
      baseRevision: snap0.manifest.revision,
      operations: [{ op: "replaceText", nodeId: firstParaId, from: 0, to: 0, expectedText: "", text: repeated }],
    });
    session.commit(cand);

    const focusSpy = vi.fn();
    let rootElement = doc.createElement("div");
    rootElement.setAttribute("data-node-id", firstParaId);
    const textLeaf = doc.createTextNode(repeated);
    rootElement.append(textLeaf);
    doc.root.append(rootElement);
    // Stub CSS.escape in Node if not present.
    const originalCss = globalThis.CSS;
    Object.defineProperty(globalThis, "CSS", {
      configurable: true,
      value: { escape: (s: string) => s },
    });

    try {
      const panel = createWordFindPanel({
        document: doc as unknown as Document,
        shadow: shadow as unknown as HTMLElement,
        stage: stage as unknown as HTMLElement,
        session,
        getPreviewElement: () => doc.createElement("iframe") as unknown as HTMLIFrameElement,
        getRoot: () => doc.root as unknown as HTMLElement,
        getFrame: () => doc as unknown as Document,
        getProjection: () => ({ ignored: () => false }) as never,
        getRevisionDisplay: () => "all",
        getZoom: () => 1,
        getLayout: () => ({ pages: [] }) as never,
        setSavedSelection: focusSpy,
        notifyFormat: () => {},
        ensureBodyEditable: () => {},
        openOutlineView: () => {},
        onError: (err) => {
          throw err;
        },
      });

      panel.open("find");
      const queryInput = shadow.querySelector<FakeElement>('[aria-label="查找内容"]')!;
      queryInput.value = "nee";
      queryInput.dispatchEvent("input");
      queryInput.value = "need";
      queryInput.dispatchEvent("input");
      queryInput.value = "needle";
      queryInput.dispatchEvent("input");

      // Before debounce expires, no results rendered yet.
      const countButtons = (): number => {
        let total = 0;
        const count = (el: FakeElement) => {
          if (el.localName === "button" && el.className === "word-style-item") total++;
          for (const c of el.childNodes) if (c instanceof FakeElement) count(c);
        };
        count(shadow);
        return total;
      };
      expect(countButtons()).toBe(0);

      vi.advanceTimersByTime(WORD_FIND_DEBOUNCE_MS + 10);
      expect(countButtons()).toBe(MAX_WORD_FIND_RENDER_ITEMS);

      // Clicking Next navigates without clearing/rebuilding results and records selection.
      queryInput.dispatchEvent("keydown", { key: "Enter" });
      expect(focusSpy).toHaveBeenCalledTimes(1);

      panel.close();
      // Subsequent input after close is ignored because signal is aborted.
      queryInput.dispatchEvent("input");
      vi.advanceTimersByTime(WORD_FIND_DEBOUNCE_MS + 10);
      expect(shadow.childNodes.length).toBe(1);
    } finally {
      Object.defineProperty(globalThis, "CSS", { configurable: true, value: originalCss });
      session.dispose();
    }
  });

  test("WorkbookSystemClipboard debounces rapid moves and flushes immediately on settled()", async () => {
    vi.useFakeTimers();
    const read = vi.fn(async (selection) => ({
      text: JSON.stringify(selection.anchor),
      html: "",
      fragment: undefined,
    }));
    const clipboard = new WorkbookSystemClipboard(read as never, 80);
    const makeSel = (row: number) => ({
      documentId: "wb",
      baseRevision: 0,
      anchor: { kind: "cells" as const, sheetId: "sheet-1", ranges: [{ from: { row, column: 0 }, to: { row, column: 0 } }] },
    });

    clipboard.prepare(makeSel(0));
    clipboard.prepare(makeSel(1));
    clipboard.prepare(makeSel(2));
    expect(read).not.toHaveBeenCalled();

    // settled() flushes pending debounce immediately rather than forcing 80ms waits.
    await clipboard.settled();
    expect(read).toHaveBeenCalledTimes(1);
    expect(clipboard.data(makeSel(2)).text).toContain('"row":2');

    // Duplicate selection does not schedule a second read.
    clipboard.prepare(makeSel(2));
    await vi.advanceTimersByTimeAsync(100);
    expect(read).toHaveBeenCalledTimes(1);

    // Calling data() within the debounce window immediately triggers the pending read instead of waiting.
    clipboard.prepare(makeSel(3));
    expect(read).toHaveBeenCalledTimes(1);
    expect(() => clipboard.data(makeSel(3))).toThrowError(/剪贴板内容正在准备/);
    await Promise.resolve();
    expect(read).toHaveBeenCalledTimes(2);
    await clipboard.settled();
    expect(clipboard.data(makeSel(3)).text).toContain('"row":3');

    clipboard.dispose();
  });

  test("ensureOfficeStyle deduplicates style injection and re-injects if removed", () => {
    const doc = new FakeDocument(() => ({}));
    const target = doc.createElement("div");
    doc.root.append(target);

    ensureOfficeStyle(target as unknown as HTMLElement, "office-ribbon", ".a{}");
    ensureOfficeStyle(target as unknown as HTMLElement, "office-ribbon", ".a{}");
    ensureOfficeStyle(target as unknown as HTMLElement, "office-chrome", ".b{}");

    let styles = doc.head.childNodes.filter(
      (n): n is FakeElement => n instanceof FakeElement && n.localName === "style",
    );
    expect(styles.length).toBe(2);
    expect(styles.map((s) => s.getAttribute("data-doffi-style"))).toEqual([
      "office-ribbon",
      "office-chrome",
    ]);

    // Removing the injected <style> causes ensureOfficeStyle to re-inject cleanly.
    styles[0]!.remove();
    ensureOfficeStyle(target as unknown as HTMLElement, "office-ribbon", ".a{}");
    styles = doc.head.childNodes.filter(
      (n): n is FakeElement => n instanceof FakeElement && n.localName === "style",
    );
    expect(styles.length).toBe(2);
  });

  test("manifestAssetsEqual compares asset descriptors by value across manifest re-parses", () => {
    const base = [
      { path: "assets/img1.png", sha256: "abc", mimeType: "image/png" },
    ];
    expect(manifestAssetsEqual(base, [{ path: "assets/img1.png", sha256: "abc", mimeType: "image/png" }])).toBe(true);
    expect(manifestAssetsEqual(base, [])).toBe(false);
    expect(manifestAssetsEqual(base, [{ path: "assets/img1.png", sha256: "def", mimeType: "image/png" }])).toBe(false);
  });

  test("createWorkbookAuxiliaryPanels skips refreshing closed details panels until opened", () => {
    const doc = new FakeDocument(() => ({}));
    const parent = doc.createElement("div");
    const abort = new AbortController();
    const wbSnap = openDocument(createWorkbook({ documentId: "wb-panels" }), {
      kind: "workbook",
    }).snapshot();
    const host: WorkbookControlsHost = {
      snapshot: () => wbSnap,
      selection: () => undefined,
      idle: () => true,
      perform: async () => undefined,
      run: () => {},
      signal: abort.signal,
    };

    const group = createWorkbookAuxiliaryPanels(
      doc as unknown as Document,
      parent as unknown as ParentNode,
      host,
    );
    expect(group.entries.length).toBe(9);

    const refreshSpies = group.entries.map((entry) => vi.spyOn(entry, "refresh"));
    group.refresh(false);
    // All 9 panels are closed initially, so refresh(false) triggers 0 rebuilds.
    for (const spy of refreshSpies) expect(spy).not.toHaveBeenCalled();

    // Registering commands and opening "names" flushes that panel cleanly.
    const commands = createEditorCommands(() => true);
    const uiMock = {
      element: doc.createElement("div"),
      find: Object.assign(doc.createElement("input"), { disabled: false }),
      format: {
        element: doc.createElement("details"),
        open: () => {},
      },
    } as unknown as WorkbookEditorUi;
    group.registerCommands(commands, uiMock, () => ({ enabled: false }), () => true);

    void commands.executeCommand("names");
    const namesIndex = group.entries.findIndex((e) => e.id === "names");
    expect(refreshSpies[namesIndex]).toHaveBeenCalledTimes(1);
    abort.abort();
  });

  test("captureFormatPainterSnapshot captures shared run and paragraph formatting properties", () => {
    const snap = captureFormatPainterSnapshot({
      enabled: true,
      bold: true,
      italic: true,
      underline: true,
      strikethrough: false,
      fontSize: 12,
      fontFamily: "SimSun",
      color: "rgb(255, 0, 0)",
      backgroundColor: "rgba(0, 0, 0, 0)",
      characterProperties: {
        "--word-underline-style": "wave",
        "--word-dstrike": "1",
      },
      paragraphProperties: {
        "text-align": "center",
        "line-height": "1.5",
        unrelated: "ignored",
      },
    });
    expect(snap.run).toMatchObject({
      "font-weight": "700",
      "font-style": "italic",
      "text-decoration-line": "underline",
      "font-size": "12pt",
      "font-family": "SimSun",
      color: "rgb(255, 0, 0)",
      "--word-underline-style": "wave",
      "--word-dstrike": "1",
    });
    expect(snap.run["background-color"]).toBeUndefined();
    expect(snap.paragraph).toEqual({
      "text-align": "center",
      "line-height": "1.5",
    });
  });
});
