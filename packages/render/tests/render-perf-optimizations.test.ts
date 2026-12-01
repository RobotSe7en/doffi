import { describe, expect, it, vi } from "vitest";
import { openContentFixture as openDocument } from "../../../tests/content-fixture.js";
import { FontProbeCache } from "../src/font-probe-cache.js";
import { parseFastCssColor } from "../src/drawing/color.js";
import { PresentationInheritance } from "../src/presentation/inheritance.js";
import { createPrintDocument } from "../src/print.js";
import { PreviewSource } from "../src/source-index.js";
import { DEFAULT_RENDER_LIMITS } from "../src/contracts.js";
import type { RenderedPage } from "../src/contracts.js";

class FakeStyleDeclaration {
  private readonly props = new Map<string, { value: string; priority: string }>();
  constructor(private readonly onChange?: () => void) {}
  get cssText(): string {
    return [...this.props.entries()]
      .map(([k, { value, priority }]) => `${k}:${value}${priority ? " !" + priority : ""}`)
      .join(";");
  }
  set cssText(text: string) {
    this.props.clear();
    for (const part of text.split(";")) {
      const idx = part.indexOf(":");
      if (idx < 0) continue;
      const name = part.slice(0, idx).trim().toLowerCase();
      let value = part.slice(idx + 1).trim();
      let priority = "";
      if (/!important$/i.test(value)) {
        priority = "important";
        value = value.replace(/\s*!important$/i, "").trim();
      }
      if (name && value) this.props.set(name, { value, priority });
    }
    this.onChange?.();
  }
  get fontSize(): string {
    return this.getPropertyValue("font-size");
  }
  set fontSize(v: string) {
    this.setProperty("font-size", v);
  }
  get color(): string {
    return this.getPropertyValue("color");
  }
  set color(v: string) {
    this.setProperty("color", v);
  }
  get lineHeight(): string {
    return this.getPropertyValue("line-height");
  }
  set lineHeight(v: string) {
    this.setProperty("line-height", v);
  }
  get position(): string {
    return this.getPropertyValue("position") || "static";
  }
  set position(v: string) {
    this.setProperty("position", v);
  }
  get float(): string {
    return this.getPropertyValue("float") || "none";
  }
  get transform(): string {
    return this.getPropertyValue("transform") || "none";
  }
  get display(): string {
    return this.getPropertyValue("display") || "block";
  }
  set display(v: string) {
    this.setProperty("display", v);
  }
  get visibility(): string {
    return this.getPropertyValue("visibility") || "visible";
  }
  set visibility(v: string) {
    this.setProperty("visibility", v);
  }
  get marginTop(): string {
    return this.getPropertyValue("margin-top") || "0px";
  }
  set marginTop(v: string) {
    this.setProperty("margin-top", v);
  }
  get marginBottom(): string {
    return this.getPropertyValue("margin-bottom") || "0px";
  }
  set marginBottom(v: string) {
    this.setProperty("margin-bottom", v);
  }
  get left(): string {
    return this.getPropertyValue("left");
  }
  set left(v: string) {
    this.setProperty("left", v);
  }
  get top(): string {
    return this.getPropertyValue("top");
  }
  set top(v: string) {
    this.setProperty("top", v);
  }
  get zIndex(): string {
    return this.getPropertyValue("z-index");
  }
  set zIndex(v: string) {
    this.setProperty("z-index", v);
  }
  get width(): string {
    return this.getPropertyValue("width");
  }
  set width(v: string) {
    this.setProperty("width", v);
  }
  get height(): string {
    return this.getPropertyValue("height");
  }
  set height(v: string) {
    this.setProperty("height", v);
  }
  get borderTopWidth(): string {
    return this.getPropertyValue("border-top-width") || "0px";
  }
  get borderBottomWidth(): string {
    return this.getPropertyValue("border-bottom-width") || "0px";
  }
  get paddingTop(): string {
    return this.getPropertyValue("padding-top") || "0px";
  }
  get paddingBottom(): string {
    return this.getPropertyValue("padding-bottom") || "0px";
  }
  get counterReset(): string {
    return this.getPropertyValue("counter-reset") || "none";
  }
  get counterIncrement(): string {
    return this.getPropertyValue("counter-increment") || "none";
  }
  get background(): string {
    return this.getPropertyValue("background");
  }
  getPropertyValue(name: string): string {
    return this.props.get(name.toLowerCase())?.value ?? "";
  }
  getPropertyPriority(name: string): string {
    return this.props.get(name.toLowerCase())?.priority ?? "";
  }
  setProperty(name: string, value: string, priority = ""): void {
    const key = name.toLowerCase();
    if (value === "") this.props.delete(key);
    else this.props.set(key, { value, priority });
    this.onChange?.();
  }
  removeProperty(name: string): string {
    const prev = this.getPropertyValue(name);
    this.props.delete(name.toLowerCase());
    this.onChange?.();
    return prev;
  }
  [Symbol.iterator](): IterableIterator<string> {
    return this.props.keys();
  }
}

class FakeNode {
  parentNode: FakeElement | null = null;
  readonly childNodes: FakeNode[] = [];
  constructor(
    public readonly nodeType: number,
    public ownerDocument: FakeDocument,
  ) {}
  get parentElement(): FakeElement | null {
    return this.parentNode;
  }
  get isConnected(): boolean {
    let cur: FakeNode | null = this;
    while (cur.parentNode) cur = cur.parentNode;
    return cur === this.ownerDocument.documentElement;
  }
  remove(): void {
    if (!this.parentNode) return;
    const idx = this.parentNode.childNodes.indexOf(this);
    if (idx >= 0) this.parentNode.childNodes.splice(idx, 1);
    this.parentNode = null;
  }
}

class FakeText extends FakeNode {
  constructor(
    public data: string,
    ownerDocument: FakeDocument,
  ) {
    super(3, ownerDocument);
  }
  get nodeValue(): string {
    return this.data;
  }
  set nodeValue(v: string) {
    this.data = v;
  }
  get textContent(): string {
    return this.data;
  }
  get length(): number {
    return this.data.length;
  }
}

function camelToDataAttr(prop: string): string {
  return "data-" + prop.replace(/[A-Z]/g, (m) => "-" + m.toLowerCase());
}

function dataAttrToCamel(attr: string): string {
  return attr.slice(5).replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
}

class FakeElement extends FakeNode {
  readonly localName: string;
  readonly tagName: string;
  private readonly attrs = new Map<string, string>();
  readonly style: FakeStyleDeclaration;
  rect = { left: 0, top: 0, right: 100, bottom: 20, width: 100, height: 20 };
  clientRects: DOMRect[] | null = null;
  sheet: { cssRules: { cssText: string }[]; insertRule(css: string, idx?: number): number; deleteRule(idx: number): void } | null = null;
  readonly classList: {
    contains: (token: string) => boolean;
    add: (token: string) => void;
    remove: (token: string) => void;
  };
  readonly dataset: Record<string, string | undefined>;
  constructor(tag: string, ownerDocument: FakeDocument) {
    super(1, ownerDocument);
    this.localName = tag.toLowerCase();
    this.tagName = tag.toUpperCase();
    this.style = new FakeStyleDeclaration(() => {
      const css = this.style.cssText;
      if (css) this.attrs.set("style", css);
      else this.attrs.delete("style");
    });
    if (this.localName === "style") {
      const rules: { cssText: string }[] = [];
      this.sheet = {
        get cssRules() {
          return rules;
        },
        insertRule(css: string, idx = 0): number {
          rules.splice(idx, 0, { cssText: css });
          return idx;
        },
        deleteRule(idx: number): void {
          rules.splice(idx, 1);
        },
      };
    }
    this.classList = {
      contains: (token) => this.className.split(/\s+/).includes(token),
      add: (token) => {
        const set = new Set(this.className.split(/\s+/).filter(Boolean));
        set.add(token);
        this.className = [...set].join(" ");
      },
      remove: (token) => {
        this.className = this.className
          .split(/\s+/)
          .filter((t) => t && t !== token)
          .join(" ");
      },
    };
    this.dataset = new Proxy({} as Record<string, string | undefined>, {
      get: (_t, prop: string) => this.attrs.get(camelToDataAttr(prop)),
      set: (_t, prop: string, val: string | undefined) => {
        if (val === undefined) this.attrs.delete(camelToDataAttr(prop));
        else this.attrs.set(camelToDataAttr(prop), String(val));
        return true;
      },
      deleteProperty: (_t, prop: string) => {
        this.attrs.delete(camelToDataAttr(prop));
        return true;
      },
      ownKeys: () =>
        [...this.attrs.keys()]
          .filter((k) => k.startsWith("data-"))
          .map(dataAttrToCamel),
      getOwnPropertyDescriptor: (_t, prop: string) =>
        this.attrs.has(camelToDataAttr(prop))
          ? { enumerable: true, configurable: true, value: this.attrs.get(camelToDataAttr(prop)) }
          : undefined,
    });
  }
  get id(): string {
    return this.attrs.get("id") ?? "";
  }
  set id(v: string) {
    this.attrs.set("id", v);
  }
  get className(): string {
    return this.attrs.get("class") ?? "";
  }
  set className(v: string) {
    if (v) this.attrs.set("class", v);
    else this.attrs.delete("class");
  }
  get children(): FakeElement[] {
    return this.childNodes.filter((n): n is FakeElement => n instanceof FakeElement);
  }
  get textContent(): string {
    return this.childNodes.map((c) => (c instanceof FakeText ? c.data : (c as FakeElement).textContent)).join("");
  }
  set textContent(v: string) {
    this.replaceChildren();
    if (v) this.append(this.ownerDocument.createTextNode(v));
  }
  hasAttribute(name: string): boolean {
    return this.attrs.has(name.toLowerCase());
  }
  getAttribute(name: string): string | null {
    return this.attrs.get(name.toLowerCase()) ?? null;
  }
  setAttribute(name: string, value: string): void {
    const key = name.toLowerCase();
    if (key === "style") this.style.cssText = value;
    else this.attrs.set(key, String(value));
  }
  removeAttribute(name: string): void {
    const key = name.toLowerCase();
    if (key === "style") this.style.cssText = "";
    else this.attrs.delete(key);
  }
  append(...nodes: FakeNode[]): void {
    for (const node of nodes) {
      node.remove();
      node.parentNode = this;
      node.ownerDocument = this.ownerDocument;
      this.childNodes.push(node);
    }
  }
  replaceChildren(...nodes: FakeNode[]): void {
    for (const child of [...this.childNodes]) child.parentNode = null;
    this.childNodes.length = 0;
    this.append(...nodes);
  }
  replaceWith(...nodes: FakeNode[]): void {
    const parent = this.parentNode;
    if (!parent) return;
    const idx = parent.childNodes.indexOf(this);
    parent.childNodes.splice(idx, 1);
    this.parentNode = null;
    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i]!;
      node.remove();
      node.parentNode = parent;
      node.ownerDocument = parent.ownerDocument;
      parent.childNodes.splice(idx + i, 0, node);
    }
  }
  contains(node: FakeNode | null): boolean {
    for (let cur: FakeNode | null = node; cur; cur = cur.parentNode) {
      if (cur === this) return true;
    }
    return false;
  }
  matches(selector: string): boolean {
    for (const part of selector.split(",")) {
      const s = part.trim();
      if (!s) continue;
      if (matchSimpleCompound(this, s)) return true;
    }
    return false;
  }
  closest(selector: string): FakeElement | null {
    for (let cur: FakeElement | null = this; cur; cur = cur.parentNode) {
      if (cur.matches(selector)) return cur;
    }
    return null;
  }
  querySelector(selector: string): FakeElement | null {
    return this.querySelectorAll(selector)[0] ?? null;
  }
  querySelectorAll(selector: string): FakeElement[] {
    const out: FakeElement[] = [];
    const visit = (node: FakeElement): void => {
      for (const child of node.children) {
        if (matchSelectorList(child, selector, this)) out.push(child);
        visit(child);
      }
    };
    visit(this);
    return out;
  }
  getBoundingClientRect(): DOMRect {
    this.ownerDocument.rectReads++;
    return { ...this.rect, x: this.rect.left, y: this.rect.top, toJSON: () => ({}) } as DOMRect;
  }
  getClientRects(): DOMRect[] {
    this.ownerDocument.rectReads++;
    if (this.clientRects) return this.clientRects;
    return [this.getBoundingClientRect()];
  }
  cloneInto(targetDoc: FakeDocument, deep: boolean): FakeElement {
    const clone = targetDoc.createElement(this.localName);
    for (const [k, v] of this.attrs) {
      if (k !== "style") clone.setAttribute(k, v);
    }
    clone.style.cssText = this.style.cssText;
    clone.rect = { ...this.rect };
    clone.clientRects = this.clientRects;
    if (deep) {
      for (const child of this.childNodes) {
        if (child instanceof FakeText) clone.append(targetDoc.createTextNode(child.data));
        else if (child instanceof FakeElement) clone.append(child.cloneInto(targetDoc, true));
      }
    }
    return clone;
  }
}

function matchSimpleCompound(el: FakeElement, s: string): boolean {
  if (s === "*") return true;
  let rest = s;
  const tagMatch = /^[a-z0-9_-]+/i.exec(rest);
  if (tagMatch) {
    if (el.localName !== tagMatch[0]!.toLowerCase()) return false;
    rest = rest.slice(tagMatch[0]!.length);
  }
  while (rest.length) {
    if (rest.startsWith(".")) {
      const m = /^\.([a-zA-Z0-9_-]+)/.exec(rest)!;
      if (!el.classList.contains(m[1]!)) return false;
      rest = rest.slice(m[0].length);
    } else if (rest.startsWith("[")) {
      const m = /^\[([a-zA-Z0-9_-]+)(?:=(?:"([^"]*)"|([^\]]*)))?\]/.exec(rest)!;
      const attr = m[1]!.toLowerCase();
      if (!el.hasAttribute(attr)) return false;
      const expected = m[2] ?? m[3];
      if (expected !== undefined && el.getAttribute(attr) !== expected) return false;
      rest = rest.slice(m[0].length);
    } else {
      return false;
    }
  }
  return true;
}

function matchSelectorList(el: FakeElement, selectorList: string, scope: FakeElement): boolean {
  for (const raw of selectorList.split(",")) {
    const sel = raw.trim();
    if (!sel) continue;
    const parts = sel.split(/\s+/);
    const tail = parts.at(-1)!;
    if (!matchSimpleCompound(el, tail)) continue;
    if (parts.length === 1) return true;
    const head = parts[0]!;
    let anc = el.parentNode;
    while (anc && anc !== scope) {
      if (matchSimpleCompound(anc, head)) return true;
      anc = anc.parentNode;
    }
  }
  return false;
}

class FakeDocument {
  styleReads = 0;
  rectReads = 0;
  readonly documentElement: FakeElement;
  readonly implementation: { createHTMLDocument: (title: string) => FakeDocument };
  readonly defaultView: {
    getComputedStyle: (el: FakeElement) => CSSStyleDeclaration;
  };
  constructor(private readonly styleResolver?: (el: FakeElement, base: FakeStyleDeclaration) => FakeStyleDeclaration) {
    this.documentElement = new FakeElement("html", this);
    const head = new FakeElement("head", this);
    const body = new FakeElement("body", this);
    this.documentElement.append(head, body);
    this.implementation = {
      createHTMLDocument: () => new FakeDocument(),
    };
    this.defaultView = {
      getComputedStyle: (el: FakeElement) => {
        this.styleReads++;
        const computed = new FakeStyleDeclaration();
        const cascade: FakeElement[] = [];
        for (let cur: FakeElement | null = el; cur; cur = cur.parentNode) cascade.push(cur);
        cascade.reverse();
        for (const item of cascade) {
          for (const key of item.style) {
            if (["font-family", "font-size", "color", "line-height", "visibility", "display"].includes(key) || key.startsWith("--office-")) {
              computed.setProperty(key, item.style.getPropertyValue(key));
            }
          }
          if (this.styleResolver) {
            const resolved = this.styleResolver(item, computed);
            for (const key of resolved) computed.setProperty(key, resolved.getPropertyValue(key));
          }
        }
        return computed as unknown as CSSStyleDeclaration;
      },
    };
  }
  get head(): FakeElement {
    return this.documentElement.querySelector("head")!;
  }
  get body(): FakeElement {
    return this.documentElement.querySelector("body")!;
  }
  createElement(tag: string): FakeElement {
    return new FakeElement(tag, this);
  }
  createTextNode(text: string): FakeText {
    return new FakeText(text, this);
  }
  createRange(): Range {
    let startNode: FakeNode | null = null;
    let endNode: FakeNode | null = null;
    const range = {
      collapsed: false,
      startOffset: 0,
      endOffset: 0,
      setStart(node: FakeNode, offset: number) {
        startNode = node;
        range.startOffset = offset;
      },
      setEnd(node: FakeNode, offset: number) {
        endNode = node;
        range.endOffset = offset;
      },
      selectNode(node: FakeNode) {
        startNode = endNode = node;
      },
      selectNodeContents(node: FakeNode) {
        startNode = endNode = node;
      },
      intersectsNode(node: FakeNode) {
        return startNode === node || endNode === node;
      },
      getClientRects() {
        const owner = startNode instanceof FakeElement ? startNode : startNode?.parentElement;
        return owner ? owner.getClientRects() : [];
      },
    };
    return range as unknown as Range;
  }
  querySelector(selector: string): FakeElement | null {
    return this.documentElement.querySelector(selector);
  }
  querySelectorAll(selector: string): FakeElement[] {
    return this.documentElement.querySelectorAll(selector);
  }
  importNode(node: FakeNode, deep: boolean): FakeNode {
    if (node instanceof FakeText) return this.createTextNode(node.data);
    return (node as FakeElement).cloneInto(this, deep);
  }
}

describe("PreviewSource optimization invariants", () => {
  it("binary-searches tokens in setFieldView/rectangles and intersects range before visibility checks", () => {
    const paragraphsHtml = Array.from(
      { length: 200 },
      (_, i) => `<p data-node-id="p-${i}">${i === 151 ? "😀!" : `Item ${i}`}</p>`,
    ).join("");
    const files = new Map<string, Uint8Array>([
      [
        "manifest.json",
        new TextEncoder().encode(
          JSON.stringify({
            format: "doffi",
            formatVersion: 1,
            documentId: "source-index-opt",
            revision: 0,
            kind: "document",
            entrypoint: "content.html",
            styles: ["styles.css"],
            metadata: "metadata.json",
            annotations: "annotations.json",
            assets: [],
          }),
        ),
      ],
      [
        "content.html",
        new TextEncoder().encode(
          `<!doctype html><html><head><meta charset="utf-8"><title>Test</title><link rel="stylesheet" href="styles.css"></head><body><article data-office-kind="document" data-node-id="doc"><div data-office-story="main" data-node-id="main">${paragraphsHtml}</div></article></body></html>`,
        ),
      ],
      ["styles.css", new TextEncoder().encode("")],
      [
        "metadata.json",
        new TextEncoder().encode(
          JSON.stringify({
            title: "Test",
            locale: "zh-CN",
            pageSetup: { unit: "pt", width: 595, height: 842, margins: { top: 72, right: 72, bottom: 72, left: 72 } },
            sections: [{ sectionId: "s1", rootNodeId: "main" }],
          }),
        ),
      ],
      ["annotations.json", new TextEncoder().encode("[]")],
    ]);
    const model = openDocument(files);
    const doc = new FakeDocument();
    const article = doc.createElement("article");
    article.dataset.officeKind = "document";
    article.dataset.nodeId = "doc";
    const main = doc.createElement("div");
    main.dataset.officeStory = "main";
    main.dataset.nodeId = "main";
    article.append(main);
    doc.body.append(article);

    for (let i = 0; i < 200; i++) {
      const p = doc.createElement("p");
      p.dataset.nodeId = `p-${i}`;
      p.append(doc.createTextNode(i === 151 ? "😀!" : `Item ${i}`));
      main.append(p);
    }

    const source = new PreviewSource(doc as unknown as Document, model);
    expect(source.tokens).toHaveLength(200);

    // 1. setFieldView binary search maps only p-150 token to fieldDisplay
    const fieldDisplay = doc.createElement("span");
    const targetP = source.elements.get("p-150")!.element;
    fieldDisplay.parentNode = targetP as unknown as FakeElement;
    source.setFieldView("p-150", fieldDisplay as unknown as HTMLElement);
    const p150Text = (source.elements.get("p-150")!.element as unknown as FakeElement).childNodes[0]!;
    const fieldRange = doc.createRange();
    fieldRange.selectNodeContents(fieldDisplay as unknown as Node);
    (fieldRange as unknown as { startContainer: unknown; endContainer: unknown }).startContainer = p150Text;
    (fieldRange as unknown as { endContainer: unknown }).endContainer = p150Text;
    expect(source.textAnchor(fieldRange, model)).toEqual({
      kind: "text",
      nodeId: "p-150",
      from: 0,
      to: 8,
      quote: "Item 150",
    });

    // 2. textAnchor checks range.intersectsNode BEFORE visible() -> O(1) style/rect reads across 200 tokens
    doc.styleReads = 0;
    doc.rectReads = 0;
    const p180Text = (source.elements.get("p-180")!.element as unknown as FakeElement).childNodes[0]!;
    const selectionRange = doc.createRange();
    selectionRange.setStart(p180Text as unknown as Node, 0);
    selectionRange.setEnd(p180Text as unknown as Node, 4);
    (selectionRange as unknown as { startContainer: unknown; endContainer: unknown }).startContainer = p180Text;
    (selectionRange as unknown as { endContainer: unknown }).endContainer = p180Text;
    const anchor = source.textAnchor(selectionRange, model);
    expect(anchor).toEqual({ kind: "text", nodeId: "p-180", from: 0, to: 4, quote: "Item" });
    expect(doc.styleReads).toBeLessThanOrEqual(2);
    expect(doc.rectReads).toBeLessThanOrEqual(2);

    // 3. rectangles() binary searches tokens for a single paragraph anchor -> O(1) reads
    doc.styleReads = 0;
    doc.rectReads = 0;
    const rects = source.rectangles({ kind: "text", nodeId: "p-180", from: 0, to: 4, quote: "Item" });
    expect(rects).toHaveLength(1);
    expect(doc.styleReads).toBeLessThanOrEqual(2);

    // 4. UTF-16 surrogate split still fails via @doffi/core isDocumentTextBoundary
    const p151Text = (source.elements.get("p-151")!.element as unknown as FakeElement).childNodes[0]!;
    const badRange = doc.createRange();
    badRange.setStart(p151Text as unknown as Node, 1);
    badRange.setEnd(p151Text as unknown as Node, 2);
    (badRange as unknown as { startContainer: unknown; endContainer: unknown }).startContainer = p151Text;
    (badRange as unknown as { endContainer: unknown }).endContainer = p151Text;
    expect(() => source.textAnchor(badRange, model)).toThrowError(
      expect.objectContaining({ code: "InvalidOperation" }),
    );
  });
});

describe("PresentationInheritance rule leak, deduplication, and memoization fixes", () => {
  it("deletes temporary probe CSS rules, deduplicates identical rules, and memoizes repeated prototypes", () => {
    const classRules = new Map<string, Record<string, string>>([
      ["title-style", { color: "#112233", "font-size": "24pt", "font-family": "Calibri" }],
      ["accent-box", { "--office-fill-color": "#445566" }],
    ]);
    let sheetEl!: FakeElement;
    const doc = new FakeDocument((el) => {
      const style = new FakeStyleDeclaration();
      for (const cls of el.className.split(/\s+/).filter(Boolean)) {
        const decl = classRules.get(cls);
        if (decl) for (const [k, v] of Object.entries(decl)) style.setProperty(k, v);
      }
      const keyAttr = el.getAttribute("data-sdk-style-key");
      if (keyAttr && sheetEl?.sheet) {
        const tokens = keyAttr.split(/\s+/);
        for (const rule of sheetEl.sheet.cssRules) {
          const m = /^([a-z0-9]+):where\(\[data-sdk-style-key~="([^"]+)"\]\)\{(.*)\}$/.exec(rule.cssText);
          if (m && m[1] === el.localName && tokens.includes(m[2]!)) {
            const temp = new FakeStyleDeclaration();
            temp.cssText = m[3]!;
            for (const prop of temp) style.setProperty(prop, temp.getPropertyValue(prop));
          }
        }
      }
      return style;
    });
    const inheritance = new PresentationInheritance(
      doc as unknown as Document,
      ".title-style{color:#112233;font-size:24pt}",
      100,
    );
    sheetEl = doc.head.querySelector("style")!;
    const slide = doc.createElement("section");
    doc.body.append(slide);

    const proto = doc.createElement("p");
    proto.className = "title-style";

    const paragraphs = Array.from({ length: 12 }, () => {
      const p = doc.createElement("p");
      slide.append(p);
      return p;
    });

    // Apply across 12 identical paragraphs
    for (const p of paragraphs) {
      inheritance.apply(p as unknown as HTMLElement, [proto as unknown as HTMLElement]);
    }
    const rulesAfterFirstBatch = sheetEl.sheet!.cssRules.length;
    // Zero probe rules leaked + identical rules deduplicated to ONE stylesheet rule
    expect(rulesAfterFirstBatch).toBe(1);
    expect(sheetEl.sheet!.cssRules.some((r) => r.cssText.includes("__probe__"))).toBe(false);
    expect(slide.querySelectorAll("[data-sdk-probe]")).toHaveLength(0);
    // All 12 paragraphs share the exact same deduplicated style key
    const firstKey = paragraphs[0]!.dataset.sdkStyleKey;
    expect(firstKey).toBeTruthy();
    expect(paragraphs.every((p) => p.dataset.sdkStyleKey === firstKey)).toBe(true);
    // Memoization kept computed style reads to a single prototype pass (+ inheritedLeading check)
    expect(doc.styleReads).toBeLessThanOrEqual(4);

    // Applying a later override appends in cascade order after the inherited rule
    inheritance.apply(paragraphs[0] as unknown as HTMLElement, [], new Map([["color", "#ffffff"]]));
    expect(sheetEl.sheet!.cssRules).toHaveLength(2);
    expect(
      doc.defaultView.getComputedStyle(paragraphs[0]!).color,
    ).toBe("#ffffff");
  });
});

describe("Word createPrintDocument multi-page pruning", () => {
  it("prunes out-of-band flow blocks and auxiliary nodes while preserving spacer geometry and respecting structural CSS", () => {
    const buildHarness = (extraCss = "") => {
      const doc = new FakeDocument();
      const style = doc.createElement("style");
      style.setAttribute("data-sdk-source-styles", "");
      style.textContent = `.sdk-auxiliary,.sdk-story-label{display:none}${extraCss}`;
      doc.head.append(style);

      const article = doc.createElement("article");
      article.dataset.officeKind = "document";
      article.dataset.nodeId = "doc";
      article.rect = { left: 0, top: 0, right: 600, bottom: 2400, width: 600, height: 2400 };
      doc.body.append(article);

      const auxWrap = doc.createElement("div");
      for (let i = 0; i < 40; i++) {
        const h = doc.createElement("h2");
        h.className = "sdk-story-label";
        h.style.display = "none";
        const aux = doc.createElement("div");
        aux.className = "sdk-auxiliary";
        aux.style.display = "none";
        aux.append(doc.createElement("span"), doc.createElement("span"));
        auxWrap.append(h, aux);
      }

      const main = doc.createElement("div");
      main.dataset.officeStory = "main";
      main.dataset.nodeId = "main";
      main.rect = { left: 0, top: 0, right: 600, bottom: 2400, width: 600, height: 2400 };
      article.append(main, auxWrap);

      const group = doc.createElement("div");
      group.className = "sdk-page-group";
      group.rect = { left: 0, top: 0, right: 600, bottom: 2400, width: 600, height: 2400 };
      const flow = doc.createElement("div");
      flow.className = "sdk-page-flow";
      flow.style.display = "flow-root";
      flow.rect = { left: 0, top: 0, right: 600, bottom: 2400, width: 600, height: 2400 };
      group.append(flow);
      main.append(group);

      const layer = doc.createElement("div");
      layer.className = "sdk-page-layer";
      const front = doc.createElement("div");
      front.className = "sdk-page-border-layer";
      doc.body.append(layer, front);

      const pages: RenderedPage[] = [];
      // 4 pages, each 400px tall (300pt), 10 blocks per page (40px each) with nested spans
      for (let p = 0; p < 4; p++) {
        const pageId = `page-${p + 1}`;
        const yPt = p * 300;
        pages.push({
          pageId,
          index: p,
          sectionId: "s1",
          number: p + 1,
          label: String(p + 1),
          rect: { x: 0, y: yPt, width: 450, height: 300 },
          setup: { unit: "pt", width: 450, height: 300, margins: { top: 0, right: 0, bottom: 0, left: 0 } },
          blank: false,
        });
        const paper = doc.createElement("div");
        paper.className = "sdk-paper";
        paper.dataset.pageId = pageId;
        paper.style.cssText = "background:white";
        layer.append(paper);

        for (let b = 0; b < 10; b++) {
          const idx = p * 10 + b;
          const block = doc.createElement("p");
          block.dataset.nodeId = `p-${idx}`;
          block.rect = { left: 0, top: idx * 40, right: 500, bottom: idx * 40 + 40, width: 500, height: 40 };
          block.append(doc.createElement("span"), doc.createElement("span"), doc.createElement("span"));
          flow.append(block);
        }
      }
      return { doc, main, pages };
    };

    const { doc, main, pages } = buildHarness();
    // Unpruned clone of ~290 source nodes * 4 pages (~1,160 nodes) would blow maxPrintNodes=500;
    // Pruned 4-page projection stays comfortably below 500 nodes.
    const printed = createPrintDocument(
      doc as unknown as Document,
      main as unknown as HTMLElement,
      pages,
      { ...DEFAULT_RENDER_LIMITS, maxPrintNodes: 500 },
    ) as unknown as FakeDocument;

    const printPages = printed.body.querySelectorAll(".sdk-print-page");
    expect(printPages).toHaveLength(4);
    expect(printed.querySelectorAll(".sdk-auxiliary")).toHaveLength(0);

    // Page 3 (minY ~ 784, maxY ~ 1216) drops page-1 blocks via exact spacer and omits page-4 trailing blocks
    const page3Flow = printPages[2]!.querySelector(".sdk-page-flow")!;
    expect(page3Flow.querySelector('[data-node-id="p-0"]')).toBeNull();
    expect(page3Flow.querySelector('[data-node-id="p-39"]')).toBeNull();
    expect(page3Flow.querySelector('[data-node-id="p-25"]')).not.toBeNull();
    expect(page3Flow.children[0]!.style.height).toBe("760px");

    // Structural CSS (:nth-child) automatically disables block pruning to preserve selector indices
    const structural = buildHarness("p:nth-child(2){color:red}");
    expect(() =>
      createPrintDocument(
        structural.doc as unknown as Document,
        structural.main as unknown as HTMLElement,
        structural.pages,
        { ...DEFAULT_RENDER_LIMITS, maxPrintNodes: 500 },
      ),
    ).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    const unprunedPage3 = createPrintDocument(
      structural.doc as unknown as Document,
      structural.main as unknown as HTMLElement,
      structural.pages,
      { ...DEFAULT_RENDER_LIMITS, maxPrintNodes: 5000 },
    ) as unknown as FakeDocument;
    const unprunedPage3Flow = unprunedPage3.body.querySelectorAll(".sdk-print-page")[2]!.querySelector(".sdk-page-flow")!;
    expect(unprunedPage3Flow.querySelector('[data-node-id="p-0"]')).not.toBeNull();
    expect(unprunedPage3Flow.querySelector('[data-node-id="p-39"]')).not.toBeNull();
  });
});

describe("parseFastCssColor & FontProbeCache.watch", () => {
  it("parses #hex and rgb()/rgba() cleanly on the fast path while preserving canvas fallback", () => {
    expect(parseFastCssColor("#abc")).toEqual({ r: 170, g: 187, b: 204, a: 1 });
    expect(parseFastCssColor("#112233")).toEqual({ r: 17, g: 34, b: 51, a: 1 });
    expect(parseFastCssColor("#11223380")?.a).toBeCloseTo(128 / 255, 6);
    expect(parseFastCssColor("rgb(10, 20, 30)")).toEqual({ r: 10, g: 20, b: 30, a: 1 });
    expect(parseFastCssColor("rgba(10, 20, 30, 0.25)")).toEqual({ r: 10, g: 20, b: 30, a: 0.25 });
    expect(parseFastCssColor("rebeccapurple")).toBeUndefined();
    expect(parseFastCssColor("rgb(10.5, 20, 30)")).toBeUndefined();
  });

  it("watches FontFaceSet without allocating strings when unchanged and invalidates on status or descriptor mutation", () => {
    const face = { family: "Serif", weight: "400", style: "normal", status: "loaded" } as FontFace;
    const fontSet = Object.assign(new Set<FontFace>([face]), { status: "loaded" }) as unknown as FontFaceSet;
    const cache = new FontProbeCache();
    const s1 = cache.watch(fontSet);
    const s2 = cache.watch(fontSet);
    expect(s2.epoch).toBe(s1.epoch);
    face.weight = "700";
    const s3 = cache.watch(fontSet);
    expect(s3.epoch).toBeGreaterThan(s2.epoch);
    vi.restoreAllMocks();
  });
});
