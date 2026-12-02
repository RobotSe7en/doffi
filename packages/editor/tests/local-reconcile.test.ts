import { afterEach, beforeEach, describe, expect, test, vi } from "vitest";
import { createDocumentSession, createWordDocument, openDocument } from "@doffi/core";
import type { ContentDocumentModel, ContentDocumentSnapshot, DocumentEditingSession, DocumentOperation } from "@doffi/core";
import { tryLocalSubscriptionUpdate, tryPatchSingleParagraph } from "../src/rich-text/local-reconcile.js";
import type { LocalReconcileContext } from "../src/rich-text/local-reconcile.js";

// Pure-Node DOM harness, following editor-perf-optimizations.test.ts.
class FakeText {
  readonly nodeType = 3;
  parentElement: FakeElement | null = null;
  constructor(public textContent: string, readonly ownerDocument: FakeDocument) {}
  get parentNode(): FakeElement | null { return this.parentElement; }
  get nextSibling(): FakeChild | null {
    const siblings = this.parentElement!.childNodes;
    return siblings[siblings.indexOf(this) + 1] ?? null;
  }
}
type FakeChild = FakeText | FakeElement;
class FakeElement {
  readonly nodeType = 1;
  parentElement: FakeElement | null = null;
  childNodes: FakeChild[] = [];
  private attrs = new Map<string, string>();
  constructor(readonly localName: string, readonly ownerDocument: FakeDocument) {}
  get tagName(): string { return this.localName.toUpperCase(); }
  get parentNode(): FakeElement | null { return this.parentElement; }
  get children(): FakeElement[] { return this.childNodes.filter((node): node is FakeElement => node instanceof FakeElement); }
  get firstChild(): FakeChild | null { return this.childNodes[0] ?? null; }
  get firstElementChild(): FakeElement | null { return this.children[0] ?? null; }
  get nextSibling(): FakeChild | null {
    const siblings = this.parentElement!.childNodes;
    return siblings[siblings.indexOf(this) + 1] ?? null;
  }
  get nextElementSibling(): FakeElement | null {
    let node = this.parentElement ? this.nextSibling : null;
    while (node && !(node instanceof FakeElement)) node = node.nextSibling;
    return node;
  }
  get attributes(): Array<{ name: string; value: string }> { return [...this.attrs].map(([name, value]) => ({ name, value })); }
  get dataset(): Record<string, string> {
    return Object.fromEntries([...this.attrs].filter(([key]) => key.startsWith("data-")).map(([key, value]) =>
      [key.slice(5).replace(/-([a-z])/g, (_, c: string) => c.toUpperCase()), value]));
  }
  get style() {
    const properties = () => new Map((this.attrs.get("style") ?? "").split(";").filter(Boolean).map(part => {
      const colon = part.indexOf(":");
      return [part.slice(0, colon).trim(), part.slice(colon + 1).trim()];
    }));
    return {
      getPropertyValue: (name: string) => properties().get(name) ?? "",
      getPropertyPriority: (_name: string) => "",
      setProperty: (name: string, value: string, _priority?: string) => {
        const values = properties(); values.set(name, value);
        this.setAttribute("style", [...values].map(([k, v]) => `${k}:${v}`).join(";"));
      },
    };
  }
  get textContent(): string { return this.childNodes.map(node => node.textContent).join(""); }
  get outerHTML(): string {
    const attrs = [...this.attrs].map(([key, value]) => ` ${key}="${value.replaceAll('"', "&quot;")}"`).join("");
    return `<${this.localName}${attrs}>${this.childNodes.map(node => node instanceof FakeElement ? node.outerHTML : node.textContent).join("")}</${this.localName}>`;
  }
  get isConnected(): boolean { return this.ownerDocument.body.contains(this); }
  setAttribute(name: string, value: string): void { this.attrs.set(name, value); }
  getAttribute(name: string): string | null { return this.attrs.get(name) ?? null; }
  hasAttribute(name: string): boolean { return this.attrs.has(name); }
  removeAttribute(name: string): void { this.attrs.delete(name); }
  contains(node: FakeChild): boolean {
    for (let cur: FakeChild | null = node; cur; cur = cur.parentElement) if (cur === this) return true;
    return false;
  }
  matches(selector: string): boolean {
    return selector.split(",").some(part => {
      if (part === "*" || part === this.localName) return true;
      if (part.startsWith(".")) return (this.getAttribute("class") ?? "").split(/\s+/).includes(part.slice(1));
      const attr = /^\[([^=\]]+)(?:="([^"]*)")?\]$/.exec(part);
      return Boolean(attr && (attr[2] === undefined ? this.hasAttribute(attr[1]!) : this.getAttribute(attr[1]!) === attr[2]));
    });
  }
  closest(selector: string): FakeElement | null {
    for (let cur: FakeElement | null = this; cur; cur = cur.parentElement) if (cur.matches(selector)) return cur;
    return null;
  }
  querySelectorAll(selector: string): FakeElement[] {
    return this.children.flatMap(child => [...(child.matches(selector) ? [child] : []), ...child.querySelectorAll(selector)]);
  }
  querySelector(selector: string): FakeElement | null { return this.querySelectorAll(selector)[0] ?? null; }
  append(...nodes: FakeChild[]): void { for (const node of nodes) this.insertBefore(node, null); }
  prepend(node: FakeChild): void { this.insertBefore(node, this.firstChild); }
  insertBefore(node: FakeChild, following: FakeChild | null): void {
    if (node === following) return;
    if (node.parentElement) {
      const children = node.parentElement.childNodes;
      children.splice(children.indexOf(node), 1);
    }
    node.parentElement = this;
    this.childNodes.splice(following ? this.childNodes.indexOf(following) : this.childNodes.length, 0, node);
  }
  remove(): void {
    this.parentElement!.childNodes.splice(this.parentElement!.childNodes.indexOf(this), 1);
    this.parentElement = null;
  }
  replaceChildren(...nodes: FakeChild[]): void {
    for (const child of this.childNodes) child.parentElement = null;
    this.childNodes = [];
    this.append(...nodes);
  }
  replaceWith(node: FakeElement): void {
    this.parentElement!.insertBefore(node, this);
    this.remove();
  }
}
class FakeDocument {
  readonly body = new FakeElement("body", this);
  readonly setBaseAndExtent = vi.fn();
  getSelection() { return { setBaseAndExtent: this.setBaseAndExtent }; }
  importNode<T extends FakeChild>(node: T, deep: boolean): T {
    if (node instanceof FakeText) return new FakeText(node.textContent, this) as T;
    const result = new FakeElement(node.localName, this);
    for (const { name, value } of node.attributes) result.setAttribute(name, value);
    if (deep) result.append(...node.childNodes.map(child => this.importNode(child, true)));
    return result as T;
  }
}
class FakeDOMParser {
  parseFromString(html: string): FakeDocument {
    const document = new FakeDocument(), stack = [document.body];
    for (const token of html.match(/<[^>]*>|[^<]+/g) ?? []) {
      if (/^<!/.test(token)) continue;
      if (/^<\//.test(token)) { if (stack.length > 1) stack.pop(); continue; }
      if (!token.startsWith("<")) {
        stack.at(-1)!.append(new FakeText(token, document)); continue;
      }
      const tag = /^<([\w-]+)/.exec(token)![1]!, element = new FakeElement(tag, document);
      for (const match of token.matchAll(/([\w-]+)="([^"]*)"/g)) element.setAttribute(match[1]!, match[2]!.replaceAll("&quot;", '"'));
      stack.at(-1)!.append(element);
      if (!/^(br|img|meta|link|hr|input)$/.test(tag)) stack.push(element);
    }
    return document;
  }
}

const asElement = (node: FakeElement): HTMLElement => node as unknown as HTMLElement;
function modelFor(snapshot: ContentDocumentSnapshot): ContentDocumentModel {
  const doc = new FakeDOMParser().parseFromString(snapshot.html);
  const elements = new Map(doc.body.querySelectorAll("[data-node-id]").map(element => [element.dataset.nodeId!, element]));
  return {
    kind: "document", snapshot: () => snapshot,
    getNode: id => {
      const element = elements.get(id);
      return element ? {
        nodeId: id, tagName: element.localName, attributes: Object.fromEntries(element.attributes.map(attr => [attr.name, attr.value])),
        parentNodeId: element.parentElement?.dataset.nodeId ?? null,
        childNodeIds: element.children.map(child => child.dataset.nodeId!), text: element.textContent, html: element.outerHTML,
      } : undefined;
    },
    serialize: () => { throw new Error("Reconciliation must not serialize a package."); },
  };
}
const base = openDocument(createWordDocument({ documentId: "local-reconcile" }), { kind: "document" }).snapshot();
function snapshot(inner: string): ContentDocumentSnapshot {
  return { ...base, html: `<article data-node-id="root"><section data-node-id="section">${inner}</section></article>` };
}
function harness(previous: ContentDocumentSnapshot, tables = false) {
  const doc = new FakeDOMParser().parseFromString(previous.html);
  const root = doc.body.querySelector("article")!;
  const originals = new WeakMap<FakeElement, FakeElement>();
  for (const node of [root, ...root.querySelectorAll("[data-node-id]")]) originals.set(node, doc.importNode(node, false));
  const capture = vi.fn((block: HTMLElement, parsed: HTMLElement) => {
    originals.set(block as unknown as FakeElement, doc.importNode(parsed as unknown as FakeElement, false));
  });
  const composeParagraph = vi.fn((block: HTMLElement) => {
    expect((block as unknown as FakeElement).isConnected).toBe(true);
  }), composeTable = vi.fn((table: HTMLTableElement) => {
    expect((table as unknown as FakeElement).isConnected).toBe(true);
  }), beforeHeight = vi.fn(() => 20), scheduleReflow = vi.fn(), refresh = vi.fn();
  let rendered = previous;
  const context = (next: ContentDocumentSnapshot): LocalReconcileContext => ({
    root: asElement(root), frame: doc as unknown as Document, model: modelFor(next), previous: rendered, next,
    projection: {
      shell: block => originals.get(block as unknown as FakeElement) as unknown as Element,
      capture,
      ignored: node => Boolean((node as unknown as FakeChild).parentElement?.closest(".sdk-number-marker")) ||
        (node instanceof FakeElement && node.matches(".sdk-number-marker,.sdk-page-gap")),
    },
    selection: undefined, composeParagraph, ...(tables ? { composeTable } : {}), beforeHeight, scheduleReflow,
  });
  return {
    root, doc, capture, composeParagraph, composeTable, beforeHeight, scheduleReflow, refresh, context,
    update(next: ContentDocumentSnapshot, ids: readonly string[]) {
      const patched = tryLocalSubscriptionUpdate(context(next), ids);
      if (patched) rendered = next; else refresh();
      return patched;
    },
    ids: (parent = root.querySelector("section")!) => parent.children.map(child => child.dataset.nodeId),
  };
}
const p = (id: string, text = id) => `<p data-node-id="${id}">${text}</p>`;
beforeEach(() => {
  vi.stubGlobal("DOMParser", FakeDOMParser);
  vi.stubGlobal("CSS", { escape: (id: string) => id });
});
afterEach(() => vi.unstubAllGlobals());

describe("local paragraph reconciliation", () => {
  test.each(["p", "h1", "h2", "h3", "h4", "h5", "h6"])("patches authored attributes and styles on %s and captures after composition", tag => {
    const h = harness(snapshot(`<${tag} data-node-id="a" style="text-align:left" class="old" dir="ltr" lang="en">old</${tag}>`));
    const block = h.root.querySelector(tag)!;
    const next = snapshot(`<${tag} data-node-id="a" style="text-align:center;margin-top:12pt" class="new" data-word-style="Heading1" data-word-outline-level="0" dir="rtl" lang="zh-CN">new</${tag}>`);
    const selection = { anchor: { nodeId: "a", path: [], offset: 2 }, focus: { nodeId: "a", path: [], offset: 2 } };
    expect(tryPatchSingleParagraph({ ...h.context(next), selection }, asElement(block))).toBe(true);
    expect(h.root.querySelector(tag)).toBe(block);
    expect(Object.fromEntries(block.attributes.map(attr => [attr.name, attr.value]))).toEqual(modelFor(next).getNode("a")!.attributes);
    expect(block.textContent).toBe("new");
    expect(h.composeParagraph).toHaveBeenCalledWith(block, expect.any(FakeElement));
    expect(h.capture).toHaveBeenCalledWith(block, expect.any(FakeElement));
    expect(h.capture.mock.invocationCallOrder[0]).toBeGreaterThan(h.composeParagraph.mock.invocationCallOrder[0]!);
    expect(h.doc.setBaseAndExtent).toHaveBeenCalledWith(block.firstChild, 2, block.firstChild, 2);
    expect(h.scheduleReflow).toHaveBeenCalledWith(block, -1);
    expect(h.refresh).not.toHaveBeenCalled();
    const cleared = snapshot(`<${tag} data-node-id="a">new</${tag}>`);
    expect(tryPatchSingleParagraph(h.context(cleared), asElement(block))).toBe(true);
    expect(block.attributes).toEqual([{ name: "data-node-id", value: "a" }]);
  });

  test.each([1, 32])("patches %i changed paragraphs without refresh", count => {
    const h = harness(snapshot(Array.from({ length: count }, (_, i) => p(`p${i}`)).join("")));
    expect(h.update(snapshot(Array.from({ length: count }, (_, i) => `<p data-node-id="p${i}" style="text-align:center">updated</p>`).join("")),
      ["root", "section", ...Array.from({ length: count }, (_, i) => `p${i}`)])).toBe(true);
    expect(h.capture).toHaveBeenCalledTimes(count);
    expect(h.scheduleReflow).toHaveBeenCalledTimes(count);
    expect(h.refresh).not.toHaveBeenCalled();
  });

  test("retains the numbered paragraph's marker, projection styles and exact text bookmark", () => {
    const h = harness(snapshot('<p data-node-id="a" data-word-numbering="list" data-word-level="0">old</p>'));
    const block = h.root.querySelector("p")!, marker = new FakeElement("span", h.doc);
    marker.setAttribute("class", "sdk-number-marker"); marker.setAttribute("data-sdk-number-text", "1.");
    block.prepend(marker); block.setAttribute("style", "position:relative;text-indent:24px");
    const next = snapshot('<p data-node-id="a" data-word-numbering="list" data-word-level="0">new</p>');
    expect(h.update(next, ["a", "section", "root"])).toBe(true);
    expect(block.firstChild).toBe(marker);
    expect(marker.getAttribute("data-sdk-number-text")).toBe("1.");
    expect(block.style.getPropertyValue("text-indent")).toBe("24px");
    expect(h.capture).toHaveBeenCalledWith(block, expect.any(FakeElement));
    expect(h.update(snapshot('<p data-node-id="a" data-word-numbering="list" data-word-level="1">next</p>'), ["a"])).toBe(false);
  });

  test("patches mapped text annotations but rejects count, status and reanchor changes", () => {
    const previous = snapshot(p("a", "old"));
    const annotation = { annotationId: "comment", documentId: base.manifest.documentId, baseRevision: 0,
      status: "open" as const, instruction: "Review", anchor: { kind: "text" as const, nodeId: "a", from: 0, to: 3, quote: "old" } };
    const annotated = { ...previous, annotations: [annotation] };
    const next = { ...snapshot(p("a", "new text")), annotations: [{ ...annotation, baseRevision: 1,
      anchor: { ...annotation.anchor, to: 8, quote: "new text" } }] };
    const h = harness(annotated);
    expect(h.update(next, ["a", "section", "root"])).toBe(true);
    expect(h.refresh).not.toHaveBeenCalled();
    for (const annotations of [[], [{ ...next.annotations[0]!, status: "resolved" as const }],
      [{ ...next.annotations[0]!, status: "needs_reanchor" as const }]]) {
      const fresh = harness(annotated);
      expect(tryLocalSubscriptionUpdate(fresh.context({ ...next, annotations }), ["a"])).toBe(false);
      expect(fresh.capture).not.toHaveBeenCalled();
    }
    const invalid = { ...annotation, status: "needs_reanchor" as const };
    const fresh = harness({ ...previous, annotations: [invalid] });
    expect(tryLocalSubscriptionUpdate(fresh.context({ ...next, annotations: [invalid] }), ["a"])).toBe(false);
  });

  test("patches a real session's annotated text and paragraph formatting", () => {
    const session = createDocumentSession(openDocument(createWordDocument({ documentId: "commented-text" }), { kind: "document" }));
    const sectionId = session.snapshot().metadata.sections![0]!.rootNodeId;
    commit(session, [{ op: "reconcileFragment", nodeId: sectionId, html: "<p><span>old</span></p>", textEdits: [] }]);
    const paragraph = session.getNode(sectionId)!.childNodeIds[0]!, span = session.getNode(paragraph)!.childNodeIds[0]!;
    commit(session, [{ op: "addAnnotation", annotation: {
      annotationId: "comment", documentId: session.snapshot().manifest.documentId, baseRevision: session.snapshot().manifest.revision,
      status: "open", instruction: "Review", anchor: { kind: "text", nodeId: span, from: 1, to: 3, quote: "ld" },
    } }]);
    const h = harness(session.snapshot());
    const annotationEvents: number[] = [];
    const unsubscribe = session.subscribe(event => {
      if (event.type === "documentChanged") {
        h.update(session.snapshot(), event.affectedNodeIds);
      } else if (event.type === "annotationChanged") {
        expect(h.context(session.snapshot()).previous).toBe(session.snapshot());
        annotationEvents.push(event.revision);
      }
    });
    try {
      commit(session, [{ op: "replaceText", nodeId: span, from: 0, to: 0, expectedText: "", text: "n" }]);
      commit(session, [{ op: "setWordParagraph", nodeId: paragraph, properties: { "text-align": "center" } }]);
      expect(session.snapshot().annotations[0]!.status).toBe("open");
      expect(h.refresh).not.toHaveBeenCalled();
      expect(h.root.querySelector(`[data-node-id="${paragraph}"]`)!.style.getPropertyValue("text-align")).toBe("center");
      expect(h.root.querySelector(`[data-node-id="${span}"]`)!.textContent).toBe("nold");
      expect(session.snapshot().annotations[0]!.anchor).toMatchObject({ from: 2, to: 4, quote: "ld" });
      expect(annotationEvents).toHaveLength(2);
      expect(h.capture).toHaveBeenCalledTimes(2);
      expect(h.refresh).not.toHaveBeenCalled();
    } finally { unsubscribe(); session.dispose(); }
  });
});

function commit(session: DocumentEditingSession, operations: DocumentOperation[]): void {
  const snapshot = session.snapshot();
  session.commit(session.prepare({ protocolVersion: 1, documentId: snapshot.manifest.documentId, baseRevision: snapshot.manifest.revision, operations }));
}

describe("same-parent sibling reconciliation", () => {
  test("handles real insertFragment/removeNode/undo/redo events in exact sibling order", () => {
    const session = createDocumentSession(openDocument(createWordDocument({ documentId: "sibling-events" }), { kind: "document" }));
    const sectionId = session.snapshot().metadata.sections![0]!.rootNodeId;
    commit(session, [{ op: "reconcileFragment", nodeId: sectionId, html: "<p>A</p><p>B</p><p>C</p>", textEdits: [] }]);
    const [a, b, c] = session.getNode(sectionId)!.childNodeIds;
    const h = harness(session.snapshot()), originalA = h.root.querySelector(`[data-node-id="${a}"]`);
    const unsubscribe = session.subscribe(event => {
      if (event.type === "documentChanged") h.update(session.snapshot(), event.affectedNodeIds);
    });
    try {
      commit(session, [{ op: "insertFragment", nodeId: b!, position: "before", html: "<p>inserted</p>" }]);
      const inserted = session.getNode(sectionId)!.childNodeIds[1]!;
      expect(h.ids()).toEqual([a, inserted, b, c]);
      session.undo(); expect(h.ids()).toEqual([a, b, c]);
      session.redo(); expect(h.ids()).toEqual([a, inserted, b, c]);
      commit(session, [{ op: "removeNode", nodeId: b! }]);
      expect(h.ids()).toEqual([a, inserted, c]);
      session.undo(); expect(h.ids()).toEqual([a, inserted, b, c]);
      session.redo(); expect(h.ids()).toEqual([a, inserted, c]);
      expect(h.root.querySelector(`[data-node-id="${a}"]`)).toBe(originalA);
      expect(h.capture.mock.invocationCallOrder.every((order, index) => order > h.composeParagraph.mock.invocationCallOrder[index]!)).toBe(true);
      expect(h.refresh).not.toHaveBeenCalled();
    } finally { unsubscribe(); session.dispose(); }
  });

  test("handles reconcileFragment Enter split and Backspace merge with undo and redo", () => {
    const session = createDocumentSession(openDocument(createWordDocument({ documentId: "split-merge" }), { kind: "document" }));
    const sectionId = session.snapshot().metadata.sections![0]!.rootNodeId;
    commit(session, [{ op: "reconcileFragment", nodeId: sectionId, html: "<p>AB</p><p>tail</p>", textEdits: [] }]);
    const [a, tail] = session.getNode(sectionId)!.childNodeIds;
    const h = harness(session.snapshot());
    const unsubscribe = session.subscribe(event => {
      if (event.type === "documentChanged") h.update(session.snapshot(), event.affectedNodeIds);
    });
    try {
      commit(session, [{ op: "reconcileFragment", nodeId: sectionId,
        html: p(a!, "A") + "<p>B</p>" + p(tail!, "tail"), textEdits: [{ nodeId: a!, from: 1, to: 2, expectedText: "B", text: "" }] }]);
      const split = session.getNode(sectionId)!.childNodeIds[1]!;
      expect(h.ids()).toEqual([a, split, tail]);
      expect(h.root.querySelector(`[data-node-id="${a}"]`)!.textContent).toBe("A");
      session.undo(); expect(h.ids()).toEqual([a, tail]);
      expect(h.root.querySelector(`[data-node-id="${a}"]`)!.textContent).toBe("AB");
      session.redo(); expect(h.ids()).toEqual([a, split, tail]);
      commit(session, [
        { op: "removeNode", nodeId: split },
        { op: "reconcileFragment", nodeId: a!, html: "AB",
          textEdits: [{ nodeId: a!, from: 1, to: 1, expectedText: "", text: "B" }] },
      ]);
      expect(h.ids()).toEqual([a, tail]);
      session.undo(); expect(h.ids()).toEqual([a, split, tail]);
      session.redo(); expect(h.ids()).toEqual([a, tail]);
      expect(h.refresh).not.toHaveBeenCalled();
      expect(h.composeParagraph.mock.calls.length).toBe(h.capture.mock.calls.length);
    } finally { unsubscribe(); session.dispose(); }
  });

  test.each(["td", "th"])("inserts blocks inside an existing %s without replacing the table", tag => {
    const table = (inner: string) => `<table data-node-id="table"><tbody data-node-id="tbody"><tr data-node-id="row"><${tag} data-node-id="cell">${inner}</${tag}></tr></tbody></table>`;
    const h = harness(snapshot(table(p("a") + p("c")))), cell = h.root.querySelector(tag)!;
    expect(h.update(snapshot(table(p("a") + p("b") + p("c"))), ["root", "section", "table", "tbody", "row", "cell", "b"])).toBe(true);
    expect(h.ids(cell)).toEqual(["a", "b", "c"]);
    expect(h.root.querySelector(tag)).toBe(cell);
    expect(h.capture).toHaveBeenCalledTimes(1);
    expect(h.refresh).not.toHaveBeenCalled();
  });

  test("inserts at beginning and end around an unchanged table", () => {
    const table = '<table data-node-id="table"></table>';
    const h = harness(snapshot(p("a") + table + p("c"))), existingTable = h.root.querySelector("table");
    const insert = vi.spyOn(h.root.querySelector("section")!, "insertBefore");
    expect(h.update(snapshot(p("first") + p("a") + table + p("middle") + p("c") + p("last")), ["section", "root", "first", "middle", "last"])).toBe(true);
    expect(h.ids()).toEqual(["first", "a", "table", "middle", "c", "last"]);
    expect(h.root.querySelector("table")).toBe(existingTable);
    expect(insert.mock.calls.map(([block]) => (block as FakeElement).dataset.nodeId).sort()).toEqual(["first", "last", "middle"]);
    expect(h.capture).toHaveBeenCalledTimes(3);
  });

  test("restores the same paragraph bookmark after inserting a preceding sibling", () => {
    const h = harness(snapshot(p("a") + p("c", "text"))), block = h.root.querySelector('[data-node-id="c"]')!;
    const point = { nodeId: "c", path: [0, 1], offset: 2 };
    expect(tryLocalSubscriptionUpdate({ ...h.context(snapshot(p("a") + p("b") + p("c", "text"))),
      selection: { anchor: point, focus: point } }, ["b", "section", "root"])).toBe(true);
    expect(h.doc.setBaseAndExtent).toHaveBeenCalledWith(block.firstChild, 2, block.firstChild, 2);
  });
});

describe("unsafe changes fall back before DOM mutation", () => {
  test.each([
    ['<table data-node-id="table"></table>', ["table", "section", "root"]],
    ['<section data-node-id="new-section"></section>', ["new-section", "section", "root"]],
    ['<p data-node-id="a"><span data-node-id="drawing" data-word-drawing="d"></span></p>', ["a", "drawing", "section", "root"]],
    ['<p data-node-id="a"><span data-node-id="field" data-word-field="f">1</span></p>', ["a", "field", "section", "root"]],
    ['<p data-node-id="a"><ins data-node-id="revision">new</ins></p>', ["a", "revision", "section", "root"]],
    ['<p data-node-id="a" style="--word-underline-style:wave">new</p>', ["a", "section", "root"]],
    ['<p data-node-id="a"><span class="sdk-number-marker"><img data-node-id="image"></span></p>', ["a", "image", "section", "root"]],
  ] as const)("rejects unsafe structure %s", (html, ids) => {
    const h = harness(snapshot(p("a"))), before = h.root.outerHTML;
    expect(tryLocalSubscriptionUpdate(h.context(snapshot(html)), ids)).toBe(false);
    expect(h.root.outerHTML).toBe(before);
    expect(h.capture).not.toHaveBeenCalled();
    expect(h.composeParagraph).not.toHaveBeenCalled();
    expect(h.scheduleReflow).not.toHaveBeenCalled();
  });

  test("rejects changed parent attributes, metadata, styles, numbering and over 32 blocks", () => {
    const previous = snapshot(p("a"));
    const cases = [
      { ...snapshot(p("a", "new")), html: snapshot(p("a", "new")).html.replace('<section ', '<section lang="en" ') },
      { ...snapshot(p("a", "new")), metadata: { ...base.metadata, title: "changed" } },
      { ...snapshot(p("a", "new")), styles: [] },
      snapshot('<p data-node-id="a" data-word-numbering="new">new</p>'),
      snapshot(Array.from({ length: 33 }, (_, i) => p(`p${i}`)).join("")),
    ];
    for (const next of cases) {
      const h = harness(previous);
      expect(tryLocalSubscriptionUpdate(h.context(next), ["a", "section", "root", ...Array.from({ length: 33 }, (_, i) => `p${i}`)].filter(id => id === "a" || id === "section" || id === "root" || next.html.includes(`"${id}"`)))).toBe(false);
      expect(h.root.outerHTML).toContain(p("a"));
      expect(h.capture).not.toHaveBeenCalled();
    }
  });

  test("preflights every block before patching any of them", () => {
    const h = harness(snapshot(p("a") + p("b")));
    expect(tryLocalSubscriptionUpdate(h.context(snapshot(p("a", "new") + '<p data-node-id="b"><span data-word-field="f">1</span></p>')), ["a", "b", "section", "root"])).toBe(false);
    expect(h.root.querySelector('[data-node-id="a"]')!.textContent).toBe("a");
    expect(h.capture).not.toHaveBeenCalled();
  });

  test("rejects a table attribute change alongside a safe paragraph patch", () => {
    const h = harness(snapshot(p("a") + '<table data-node-id="table"></table>'));
    expect(tryLocalSubscriptionUpdate(h.context(snapshot(p("a", "new") + '<table data-node-id="table" style="width:20pt"></table>')),
      ["a", "table", "section", "root"])).toBe(false);
    expect(h.root.querySelector("p")!.textContent).toBe("a");
    expect(h.capture).not.toHaveBeenCalled();
  });

  test("rejects sibling structural changes across parent containers", () => {
    const previous = { ...base, html: `<article data-node-id="root"><section data-node-id="s1">${p("a")}</section><section data-node-id="s2">${p("b")}</section></article>` };
    const next = { ...previous, html: previous.html.replace(p("a"), p("a") + p("c")).replace(p("b"), p("b") + p("d")) };
    const h = harness(previous);
    expect(tryLocalSubscriptionUpdate(h.context(next), ["root", "s1", "s2", "c", "d"])).toBe(false);
    expect(h.capture).not.toHaveBeenCalled();
  });
});

describe("local Word table reconciliation", () => {
  function tableSession(insert = true) {
    // Keep structural-edit fixtures separate from native TableGrid CSS coverage.
    const files = new Map(createWordDocument({ documentId: "local-table" }));
    const metadata = JSON.parse(new TextDecoder().decode(files.get("metadata.json")!)) as ContentDocumentSnapshot["metadata"];
    files.set("metadata.json", new TextEncoder().encode(JSON.stringify({ ...metadata,
      word: { ...metadata.word!, styles: metadata.word!.styles.filter(style => style.styleId !== "TableGrid") },
    })));
    let session = createDocumentSession(openDocument(files, { kind: "document" }));
    const sectionId = session.snapshot().metadata.sections![0]!.rootNodeId;
    commit(session, [{ op: "reconcileFragment", nodeId: sectionId, html: "<p>before</p><p>after</p>", textEdits: [] }]);
    const first = session.getNode(sectionId)!.childNodeIds[0]!;
    if (insert) commit(session, [{ op: "insertWordTable", nodeId: first, position: "after", rows: 2, columns: 2 }]);
    else {
      // Pre-existing context classes let a native insertion satisfy the strict
      // equal-styles contract, including its Undo/Redo snapshots.
      const manifest = session.snapshot().manifest;
      const candidate = session.prepare({ protocolVersion: 1, documentId: manifest.documentId, baseRevision: manifest.revision,
        operations: [{ op: "insertWordTable", nodeId: first, position: "after", rows: 2, columns: 2 }] });
      const seeded = new Map(session.serialize());
      for (const sheet of candidate.preview.styles) seeded.set(sheet.path, new TextEncoder().encode(sheet.css));
      session.discard(candidate); session.dispose();
      session = createDocumentSession(openDocument(seeded, { kind: "document" }));
    }
    return { session, sectionId, first };
  }

  test("inserts a native table and applies Undo/Redo at the exact sibling position without refresh", () => {
    const { session, first, sectionId } = tableSession(false), h = harness(session.snapshot(), true);
    const section = h.root.querySelector("section")!, originalFirst = section.firstElementChild;
    const gap = new FakeElement("div", h.doc); gap.setAttribute("class", "sdk-page-gap");
    section.insertBefore(gap, section.children[1]!);
    const unsubscribe = session.subscribe(event => {
      if (event.type === "documentChanged") h.update(session.snapshot(), event.affectedNodeIds);
    });
    try {
      commit(session, [{ op: "insertWordTable", nodeId: first, position: "after", rows: 2, columns: 2 }]);
      const tableId = session.getNode(sectionId)!.childNodeIds[1]!;
      const sourceIds = () => h.ids().filter(id => id !== undefined);
      expect(sourceIds()).toEqual(session.getNode(sectionId)!.childNodeIds);
      expect(h.root.querySelector("table")!.dataset.nodeId).toBe(tableId);
      expect(h.doc.setBaseAndExtent).toHaveBeenCalled();
      expect(section.firstElementChild).toBe(originalFirst);
      session.undo();
      expect(h.root.querySelector("table")).toBeNull();
      expect(sourceIds()).toEqual(session.getNode(sectionId)!.childNodeIds);
      session.redo();
      expect(h.root.querySelector("table")!.dataset.nodeId).toBe(tableId);
      expect(sourceIds()).toEqual(session.getNode(sectionId)!.childNodeIds);
      expect(h.composeTable).toHaveBeenCalledTimes(2);
      expect(h.capture).toHaveBeenCalledTimes(2);
      expect(h.scheduleReflow.mock.calls.map(([, height]) => height)).toEqual([-1, -1, -1]);
      expect(h.refresh).not.toHaveBeenCalled();
    } finally { unsubscribe(); session.dispose(); }
  });

  test.each(["column", "row"])("composes and captures %s resize, preserving the measured height through Undo/Redo", axis => {
    const { session, first } = tableSession(), h = harness(session.snapshot(), true);
    const tableId = session.snapshot().metadata.word!.tables[0]!.nodeId;
    const oldTable = h.root.querySelector("table")!, firstParagraph = h.root.querySelector(`[data-node-id="${first}"]`)!;
    const point = { nodeId: first, path: [], offset: 2 };
    h.beforeHeight.mockReturnValue(76);
    const unsubscribe = session.subscribe(event => {
      if (event.type !== "documentChanged") return;
      const next = session.snapshot();
      const patched = tryLocalSubscriptionUpdate({ ...h.context(next), previous: previousSnapshot,
        selection: { anchor: point, focus: point } }, event.affectedNodeIds);
      expect(patched).toBe(true);
      previousSnapshot = next;
    });
    let previousSnapshot = session.snapshot();
    try {
      commit(session, [{ op: "editWordTable", nodeId: tableId, change: axis === "column"
        ? { kind: "resize", grid: [180, 288] } : { kind: "resize", rowIndex: 0, rowHeight: 36 } }]);
      const updated = h.root.querySelector("table")!;
      expect(updated).not.toBe(oldTable);
      expect(h.beforeHeight).toHaveBeenCalledWith(oldTable);
      expect(h.scheduleReflow).toHaveBeenLastCalledWith(updated, 76);
      expect(h.doc.setBaseAndExtent).toHaveBeenLastCalledWith(firstParagraph.firstChild, 2, firstParagraph.firstChild, 2);
      session.undo(); session.redo();
      expect(h.composeTable).toHaveBeenCalledTimes(3);
      expect(h.capture).toHaveBeenCalledTimes(3);
      expect(h.capture.mock.invocationCallOrder.every((order, i) => order > h.composeTable.mock.invocationCallOrder[i]!)).toBe(true);
      expect(h.scheduleReflow.mock.calls.map(([, height]) => height)).toEqual([76, 76, 76]);
      expect(h.refresh).not.toHaveBeenCalled();
    } finally { unsubscribe(); session.dispose(); }
  });

  const simple = (attrs = "", contents = p("cell-p", "cell")) =>
    `<table data-node-id="table" ${attrs}><tbody data-node-id="body"><tr data-node-id="row"><td data-node-id="cell">${contents}</td></tr></tbody></table>`;
  test.each([
    simple('style="--word-table-floating:1"'),
    simple('class="word-table-floating"'),
    simple().replace('<td ', '<td rowspan="2" '),
    simple().replace('<td ', '<td data-word-v-merge="restart" '),
    simple("", '<span data-word-field="f">field</span>'),
    simple("", '<span style="--word-underline-style:wave">decorated</span>'),
    simple("", '<table data-node-id="nested"></table>'),
    simple("", '<span class="sdk-number-marker">1.</span>'),
    simple("", '<td data-word-grid-gap="true"></td>'),
  ])("rejects unsafe tables before mutation: %s", html => {
    const h = harness(snapshot(html), true), before = h.root.outerHTML;
    expect(h.update(snapshot(html.replace('data-node-id="table"', 'data-node-id="table" lang="en"')), ["root", "section", "table"])).toBe(false);
    expect(h.root.outerHTML).toBe(before);
    expect(h.composeTable).not.toHaveBeenCalled();
    expect(h.capture).not.toHaveBeenCalled();
  });

  test("rejects table annotations and unrelated metadata, styles, section or paragraph edits", () => {
    const previous = snapshot(p("before") + simple() + '<table data-node-id="other"></table>');
    const next = snapshot(p("before") + simple('style="width:200pt"') + '<table data-node-id="other"></table>');
    const annotation = { annotationId: "table-comment", documentId: base.manifest.documentId, baseRevision: 0,
      status: "open" as const, instruction: "Review", anchor: { kind: "node" as const, nodeId: "table" } };
    const h = harness({ ...previous, annotations: [annotation] }, true);
    expect(h.update({ ...next, annotations: [annotation] }, ["table", "section", "root"])).toBe(false);
    expect(h.capture).not.toHaveBeenCalled();
    const cases: ContentDocumentSnapshot[] = [
      { ...next, metadata: { ...next.metadata, title: "changed" } },
      { ...next, styles: [] },
      { ...next, styles: next.styles.map(sheet => ({ ...sheet, path: "other.css" })) },
      { ...next, styles: next.styles.map(sheet => ({ ...sheet, css: sheet.css + "\np{color:red}" })) },
      { ...next, styles: next.styles.map(sheet => ({ ...sheet, css: sheet.css + "\n.wt-edit-1 p{color:red}" })) },
      { ...next, styles: next.styles.map(sheet => ({ ...sheet, css: "p{color:red}\n" + sheet.css })) },
      { ...next, metadata: { ...previous.metadata, pageSetup: previous.metadata.pageSetup,
        word: { ...previous.metadata.word!, tables: [{ nodeId: "other", grid: [100] }] } } } as ContentDocumentSnapshot,
      { ...next, metadata: { ...previous.metadata, pageSetup: previous.metadata.pageSetup,
        word: { ...previous.metadata.word!, tables: [{ nodeId: "table", grid: [100], continuationFormats: [{ row: 1, column: 0 }] }] } } } as ContentDocumentSnapshot,
      { ...next, html: next.html.replace('<section ', '<section lang="en" ') },
      { ...next, html: next.html.replace(p("before"), p("before", "changed")) },
    ];
    for (const [index, after] of cases.entries()) {
      const fresh = harness(previous, true), before = fresh.root.outerHTML;
      expect(fresh.update(after, ["table", "section", "root", ...(index === cases.length - 1 ? ["before"] : [])])).toBe(false);
      expect(fresh.root.outerHTML).toBe(before);
      expect(fresh.refresh).toHaveBeenCalledOnce();
      expect(fresh.capture).not.toHaveBeenCalled();
    }
  });

  test("inserts native TableGrid tables locally when generated CSS rules are appended, including Undo/Redo", () => {
    const session = createDocumentSession(openDocument(createWordDocument({ documentId: "table-style-change" }), { kind: "document" }));
    const paragraphId = session.getNode(session.snapshot().metadata.sections![0]!.rootNodeId)!.childNodeIds[0]!;
    const h = harness(session.snapshot(), true), before = session.snapshot();
    commit(session, [{ op: "insertWordTable", nodeId: paragraphId, position: "after", rows: 2, columns: 2 }]);
    const tableId = session.snapshot().metadata.word!.tables[0]!.nodeId;
    expect(session.snapshot().styles).not.toEqual(before.styles);
    const affected = ["document-root", "main-story", "section-root-1", tableId];
    expect(h.update(session.snapshot(), affected)).toBe(true);
    expect(h.root.querySelector("table")!.dataset.nodeId).toBe(tableId);
    expect(h.refresh).not.toHaveBeenCalled();
    expect(h.composeTable).toHaveBeenCalledOnce();
    session.undo();
    expect(h.update(session.snapshot(), affected)).toBe(true);
    expect(h.root.querySelector("table")).toBeNull();
    session.redo();
    expect(h.update(session.snapshot(), affected)).toBe(true);
    expect(h.root.querySelector("table")!.dataset.nodeId).toBe(tableId);
    expect(h.composeTable).toHaveBeenCalledTimes(2);
    expect(h.refresh).not.toHaveBeenCalled();
    session.dispose();
  });
});
