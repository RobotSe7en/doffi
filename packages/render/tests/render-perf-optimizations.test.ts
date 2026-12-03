import { describe, expect, it, vi } from "vitest";
import { openContentFixture as openDocument } from "../../../tests/content-fixture.js";
import { createWordDocument } from "@doffi/core";
import { FontProbeCache } from "../src/font-probe-cache.js";
import { parseFastCssColor, parseStrictCssColor } from "../src/drawing/color.js";
import { PresentationInheritance } from "../src/presentation/inheritance.js";
import { createPrintDocument } from "../src/print.js";
import { PreviewSource } from "../src/source-index.js";
import { detectUnitlessLineHeight } from "../src/typography-shared.js";
import { wordPunctuationLayout } from "../src/word-punctuation.js";
import { markViewNode } from "../src/view-nodes.js";
import { PageVirtualizer } from "../src/page-virtualizer.js";
import { DEFAULT_RENDER_LIMITS } from "../src/contracts.js";
import { pageFlow } from "../src/flow.js";
import type { RenderedPage } from "../src/contracts.js";
import { SourceProjection } from "../src/projection.js";
import { composeWordTableProperties } from "../src/word-table-properties.js";
import { composeWordTableSpacing } from "../src/word-table-spacing.js";
import { composeWordRowSpacing } from "../src/word-row-spacing.js";
import { composeWordRowHeights } from "../src/word-row-heights.js";
import { composeWordTableBidi } from "../src/word-table-bidi.js";
import { composeWordTableIndent } from "../src/word-table-indent.js";
import { composeWordRowExceptions } from "../src/word-row-exceptions.js";
import { composeWordTableLayout } from "../src/word-table-layout.js";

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
  get cssFloat(): string {
    return this.float;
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
  get overflowX(): string {
    return this.getPropertyValue("overflow-x") || this.getPropertyValue("overflow") || "visible";
  }
  get overflowY(): string {
    return this.getPropertyValue("overflow-y") || this.getPropertyValue("overflow") || "visible";
  }
  get boxSizing(): string {
    return this.getPropertyValue("box-sizing") || "content-box";
  }
  set boxSizing(v: string) {
    this.setProperty("box-sizing", v);
  }
  get minHeight(): string {
    return this.getPropertyValue("min-height") || "";
  }
  set minHeight(v: string) {
    this.setProperty("min-height", v);
  }
  get whiteSpace(): string {
    return this.getPropertyValue("white-space") || "normal";
  }
  set whiteSpace(v: string) {
    this.setProperty("white-space", v);
  }
  get inlineSize(): string {
    return this.getPropertyValue("inline-size");
  }
  set inlineSize(v: string) {
    this.setProperty("inline-size", v);
  }
  get textIndent(): string {
    return this.getPropertyValue("text-indent") || "0px";
  }
  set textIndent(v: string) {
    this.setProperty("text-indent", v);
  }
  get marginInlineStart(): string {
    return this.getPropertyValue("margin-inline-start");
  }
  set marginInlineStart(v: string) {
    this.setProperty("margin-inline-start", v);
  }
  get marginInlineEnd(): string {
    return this.getPropertyValue("margin-inline-end");
  }
  set marginInlineEnd(v: string) {
    this.setProperty("margin-inline-end", v);
  }
  get marginBlockStart(): string {
    return this.getPropertyValue("margin-block-start");
  }
  set marginBlockStart(v: string) {
    this.setProperty("margin-block-start", v);
  }
  get marginBlockEnd(): string {
    return this.getPropertyValue("margin-block-end");
  }
  set marginBlockEnd(v: string) {
    this.setProperty("margin-block-end", v);
  }
  get fontVariantEastAsian(): string {
    return this.getPropertyValue("font-variant-east-asian") || "normal";
  }
  set fontVariantEastAsian(v: string) {
    this.setProperty("font-variant-east-asian", v);
  }
  get writingMode(): string {
    return this.getPropertyValue("writing-mode") || "horizontal-tb";
  }
  get columnCount(): string {
    return this.getPropertyValue("column-count") || "auto";
  }
  get columnWidth(): string {
    return this.getPropertyValue("column-width") || "auto";
  }
  get direction(): string {
    return this.getPropertyValue("direction") || "ltr";
  }
  set direction(v: string) {
    this.setProperty("direction", v);
  }
  get tableLayout(): string {
    return this.getPropertyValue("table-layout") || "auto";
  }
  set tableLayout(v: string) {
    this.setProperty("table-layout", v);
  }
  get borderCollapse(): string {
    return this.getPropertyValue("border-collapse") || "separate";
  }
  set borderCollapse(v: string) {
    this.setProperty("border-collapse", v);
  }
  get borderSpacing(): string {
    return this.getPropertyValue("border-spacing") || "0px";
  }
  set borderSpacing(v: string) {
    this.setProperty("border-spacing", v);
  }
  get marginLeft(): string {
    return this.getPropertyValue("margin-left");
  }
  set marginLeft(v: string) {
    this.setProperty("margin-left", v);
  }
  get marginRight(): string {
    return this.getPropertyValue("margin-right");
  }
  set marginRight(v: string) {
    this.setProperty("margin-right", v);
  }
  get textAlign(): string {
    return this.getPropertyValue("text-align") || "start";
  }
  set textAlign(v: string) {
    this.setProperty("text-align", v);
  }
  get paddingInlineEnd(): string {
    return this.getPropertyValue("padding-inline-end") || "0px";
  }
  get borderInlineEndWidth(): string {
    return this.getPropertyValue("border-inline-end-width") || "0px";
  }
  get letterSpacing(): string {
    return this.getPropertyValue("letter-spacing") || "normal";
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
  get previousSibling(): FakeNode | null {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx > 0 ? this.parentNode.childNodes[idx - 1]! : null;
  }
  get nextSibling(): FakeNode | null {
    if (!this.parentNode) return null;
    const idx = this.parentNode.childNodes.indexOf(this);
    return idx >= 0 && idx + 1 < this.parentNode.childNodes.length ? this.parentNode.childNodes[idx + 1]! : null;
  }
  before(...nodes: FakeNode[]): void {
    const parent = this.parentNode;
    if (!parent) return;
    const idx = parent.childNodes.indexOf(this);
    if (idx < 0) return;
    for (let i = 0; i < nodes.length; i++) {
      const node = nodes[i]!;
      node.remove();
      node.parentNode = parent;
      node.ownerDocument = parent.ownerDocument;
      parent.childNodes.splice(idx + i, 0, node);
    }
  }
  after(...nodes: FakeNode[]): void {
    const parent = this.parentNode, before = this.nextSibling;
    if (parent) for (const node of nodes) parent.insertBefore(node, before);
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
  splitText(offset: number): FakeText {
    const tail = this.ownerDocument.createTextNode(this.data.slice(offset));
    this.data = this.data.slice(0, offset);
    if (this.parentNode) {
      const idx = this.parentNode.childNodes.indexOf(this);
      if (idx >= 0) {
        tail.parentNode = this.parentNode;
        this.parentNode.childNodes.splice(idx + 1, 0, tail);
      }
    }
    return tail;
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
  get attributes(): { name: string; value: string }[] {
    return [...this.attrs].map(([name, value]) => ({ name, value }));
  }
  set className(v: string) {
    if (v) this.attrs.set("class", v);
    else this.attrs.delete("class");
  }
  get children(): FakeElement[] {
    return this.childNodes.filter((n): n is FakeElement => n instanceof FakeElement);
  }
  get lastElementChild(): FakeElement | null {
    return this.children.at(-1) ?? null;
  }
  get rows(): FakeElement[] {
    return this.querySelectorAll("tr").filter(row => row.closest("table") === this);
  }
  get cells(): FakeElement[] {
    return this.children.filter(cell => cell.matches("td,th"));
  }
  get colSpan(): number {
    return Number(this.getAttribute("colspan") ?? 1);
  }
  get rowSpan(): number {
    return Number(this.getAttribute("rowspan") ?? 1);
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
  insertBefore(node: FakeNode, before: FakeNode | null): void {
    node.remove();
    node.parentNode = this;
    node.ownerDocument = this.ownerDocument;
    this.childNodes.splice(before ? this.childNodes.indexOf(before) : this.childNodes.length, 0, node);
  }
  prepend(...nodes: FakeNode[]): void {
    const before = this.childNodes[0] ?? null;
    for (const node of nodes) this.insertBefore(node, before);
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
  cloneNode(deep = false): FakeElement { return this.cloneInto(this.ownerDocument, deep); }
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
      const m = /^\[([a-zA-Z0-9_-]+)(?:(\*?=)(?:"([^"]*)"|'([^']*)'|([^\]]*)))?\]/.exec(rest)!;
      const attr = m[1]!.toLowerCase();
      if (!el.hasAttribute(attr)) return false;
      const op = m[2];
      const expected = m[3] ?? m[4] ?? m[5];
      if (op && expected !== undefined) {
        const actual = el.getAttribute(attr) ?? "";
        if (op === "*=" ? !actual.includes(expected) : actual !== expected) return false;
      }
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
    if (sel.startsWith(":scope > ")) {
      const parts = sel.slice(":scope > ".length).split(/\s*>\s*/);
      let current: FakeElement | null = el;
      for (const part of parts.reverse()) {
        if (!current || !matchSimpleCompound(current, part)) {
          current = null;
          break;
        }
        current = current.parentNode;
      }
      if (current === scope) return true;
      continue;
    }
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
            if (item === el || ["font-family", "font-size", "color", "line-height", "visibility", "direction"].includes(key) || key.startsWith("--office-")) {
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
  getElementsByTagName(tag: string): FakeElement[] {
    return tag === "*" ? [this.documentElement, ...this.documentElement.querySelectorAll("*")] : this.documentElement.querySelectorAll(tag.toLowerCase());
  }
  createTreeWalker(root: FakeNode, whatToShow: number): { nextNode(): FakeNode | null } {
    const nodes: FakeNode[] = [];
    const visit = (cur: FakeNode): void => {
      for (const child of cur.childNodes) {
        if (whatToShow === 4) {
          if (child.nodeType === 3) nodes.push(child);
        } else {
          nodes.push(child);
        }
        if (child.childNodes.length) visit(child);
      }
    };
    visit(root);
    let idx = 0;
    return { nextNode: () => (idx < nodes.length ? nodes[idx++]! : null) };
  }
  importNode(node: FakeNode, deep: boolean): FakeNode {
    if (node instanceof FakeText) return this.createTextNode(node.data);
    return (node as FakeElement).cloneInto(this, deep);
  }
}

function fakeHtml(node: FakeNode): string {
  if (node instanceof FakeText) return node.data;
  const element = node as FakeElement;
  return `<${element.localName}${element.attributes.map(({ name, value }) => ` ${name}="${value}"`).join("")}>${element.childNodes.map(fakeHtml).join("")}</${element.localName}>`;
}

describe("field display pagination", () => {
  function fixture(entries: number, offset = 0, css = "display:block", tag = "span", blockRows = false) {
    const document = new FakeDocument((_element, computed) =>
      Object.assign(computed, { breakInside: "auto", breakBefore: "auto", breakAfter: "auto" }));
    const flow = document.createElement("div"), paragraph = document.createElement("p"),
      display = document.createElement(tag), intro = document.createElement("span");
    intro.style.height = offset + "px";
    display.className = "sdk-field-display";
    display.style.cssText = css;
    if (blockRows) {
      display.className += " sdk-field-lines";
      for (let index = 0; index < entries; index++) {
        const row = document.createElement("div");
        row.className = "sdk-field-line";
        row.textContent = "Entry\n";
        display.append(row);
      }
    } else display.textContent = "Entry\n".repeat(entries);
    paragraph.style.lineHeight = "20px";
    paragraph.append(display);
    flow.append(intro, paragraph);
    document.body.append(flow);
    // Deterministic line geometry follows split text and inserted page spacers.
    const height = (node: FakeNode): number => node instanceof FakeText
      ? node.data.split("\n").filter(Boolean).length * 20
      : parseFloat((node as FakeElement).style.height) || node.childNodes.reduce((sum, child) => sum + height(child), 0);
    const top = (node: FakeNode): number => node === flow ? 0 : top(node.parentNode!) +
      node.parentNode!.childNodes.slice(0, node.parentNode!.childNodes.indexOf(node)).reduce((sum, child) => sum + height(child), 0);
    const rect = (y: number, h: number): DOMRect => ({
      x: 0, y, left: 0, top: y, right: 100, bottom: y + h, width: 100, height: h,
      toJSON: () => ({}),
    });
    const measure = (element: FakeElement) => {
      vi.spyOn(element, "getBoundingClientRect").mockImplementation(() => rect(top(element), height(element)));
      return element;
    };
    for (const element of [flow, paragraph, display, intro, ...display.children]) measure(element);
    const createElement = document.createElement.bind(document);
    vi.spyOn(document, "createElement").mockImplementation(tag => measure(createElement(tag)));
    const rangeReads = vi.fn();
    vi.spyOn(document, "createRange").mockImplementation(() => {
      let node: FakeText, start = 0;
      return {
        selectNodeContents(next: FakeText) { node = next; start = 0; },
        setStart(next: FakeText, offset: number) { node = next; start = offset; },
        setEnd() {},
        getClientRects: () => { rangeReads(); return Array.from({ length: height(node) / 20 }, (_, index) => rect(top(node) + index * 20, 20)); },
        getBoundingClientRect: () => rect(top(node) + (node.data.slice(0, start).split("\n").length - 1) * 20, 20),
      } as unknown as Range;
    });
    const paginator = pageFlow(document as unknown as Document, flow as unknown as HTMLElement,
      100, 120, { ...DEFAULT_RENDER_LIMITS, maxPages: blockRows ? 200 : 8 });
    return { flow, paragraph, display, paginator, document, rangeReads };
  }

  it("paginates 662 block rows with one box read per row and zero inline range scans", () => {
    const { paragraph, display, paginator, rangeReads } = fixture(662, 0, "display:block", "span", true);
    const rows = [...display.children];
    for (const row of rows) vi.mocked(row.getBoundingClientRect).mockClear();
    paginator.layout(paragraph as unknown as HTMLElement);
    expect(paginator.count).toBe(133);
    expect(display.querySelectorAll(".sdk-page-gap")).toHaveLength(132);
    expect(rangeReads).not.toHaveBeenCalled();
    for (const row of rows) expect(row.getBoundingClientRect).toHaveBeenCalledTimes(1);
    expect(display.querySelectorAll(".sdk-page-gap").every(gap => gap.parentNode === display)).toBe(true);
    paginator.reset();
    paginator.layout(paragraph as unknown as HTMLElement);
    expect(paginator.count).toBe(133);
  });

  it("splits a tall single-column TOC display across pages within the page budget", () => {
    const { flow, paragraph, display, paginator } = fixture(30);
    expect(() => paginator.layout(paragraph as unknown as HTMLElement)).not.toThrow();
    expect(paginator.count).toBe(6);
    expect(display.getBoundingClientRect().top).toBe(0);
    expect(flow.querySelectorAll(".sdk-page-gap")).toHaveLength(5);
    expect(display.querySelectorAll(".sdk-page-gap").map(gap => gap.style.height))
      .toEqual(Array(5).fill("20px"));
    expect(display.textContent).toBe("Entry\n".repeat(30));
    for (let index = 0; index < 6; index++) expect(paginator.bottom(index)).toBe(100);
    paginator.reset();
    expect(display.querySelectorAll(".sdk-page-gap")).toHaveLength(0);
    paginator.layout(paragraph as unknown as HTMLElement);
    expect(paginator.count).toBe(6);
  });

  it.each([
    { css: "display:block;column-count:2", tag: "span" },
    { css: "display:inline-block", tag: "span" },
    { css: "display:block", tag: "ruby" },
  ])("keeps multi-column and atomic field displays indivisible ($tag, $css)", ({ css, tag }) => {
    const { flow, paragraph, display, paginator } = fixture(4, 60, css, tag);
    paginator.layout(paragraph as unknown as HTMLElement);
    expect(paginator.count).toBe(2);
    expect(display.getBoundingClientRect().top).toBe(120);
    expect(flow.querySelectorAll(".sdk-page-gap")).toHaveLength(1);
    expect(display.querySelectorAll(".sdk-page-gap")).toHaveLength(0);
  });
});

function scopedTableFixture() {
  const document = new FakeDocument();
  const element = (tag: string, id: string, css = "", ...children: FakeNode[]) => {
    const node = document.createElement(tag);
    node.dataset.nodeId = id;
    node.style.cssText = css;
    node.append(...children);
    return node;
  };
  const makeTable = (id: string) => element("table", id,
    "width:180pt;table-layout:auto;border-collapse:collapse;--word-table-cell-spacing:2pt;--word-table-indent-origin:native;margin-left:12pt;--word-table-bidi:1",
    element("tbody", `${id}-body`, "",
      element("tr", `${id}-row`, "height:18pt;--word-row-height-rule:exact;--word-row-cell-spacing:4pt;--word-row-alignment:center",
        element("td", `${id}-a`, "padding-left:4px;padding-right:6px;padding-top:1px;padding-bottom:2px",
          element("p", `${id}-text`, "", document.createTextNode("Text"))),
        element("td", `${id}-b`, "--word-cell-hide-mark:1;padding-bottom:2px",
          element("h2", `${id}-blank`), element("p", `${id}-hidden`)),
      ),
    ),
  );
  const target = makeTable("target"), other = makeTable("other");
  const main = element("div", "main", "", target, other);
  main.dataset.officeStory = "main";
  const article = element("article", "doc", "", main);
  article.dataset.officeKind = "document";
  document.body.append(article);
  const files = new Map(createWordDocument({ documentId: "scoped-tables" }));
  const metadata = JSON.parse(new TextDecoder().decode(files.get("metadata.json")!));
  metadata.sections = [{ sectionId: "s1", rootNodeId: "main" }];
  metadata.word.stories = [{ storyId: "main", kind: "main", rootNodeId: "main" }];
  metadata.word.compatibilityMode = 12;
  metadata.word.tables = [target, other].map(table => ({ nodeId: table.dataset.nodeId, grid: [90, 90] }));
  files.set("metadata.json", new TextEncoder().encode(JSON.stringify(metadata)));
  files.set("content.html", new TextEncoder().encode(`<!doctype html><html><head><meta charset="utf-8"><title>Tables</title><link rel="stylesheet" href="styles.css"></head><body>${fakeHtml(article)}</body></html>`));
  const model = openDocument(files);
  // The source width must win over a stale display projection.
  target.style.width = other.style.width = "auto";
  return { document, target, other, model, files };
}

describe("scoped table composition", () => {
  type Model = ReturnType<typeof openDocument>;
  const helpers = [
    { name: "table properties", compose: composeWordTableProperties,
      verify: (table: FakeElement) => expect(table.style.width).toBe("180pt") },
    { name: "table spacing", compose: composeWordTableSpacing,
      verify: (table: FakeElement) => expect(table.style.borderSpacing).toBe("2pt") },
    { name: "row spacing", compose: (document: Document, model: Model, scope?: HTMLTableElement) => composeWordRowSpacing(document, model, DEFAULT_RENDER_LIMITS, scope),
      verify: (table: FakeElement) => expect(table.querySelectorAll(".sdk-word-row-spacing-content")).toHaveLength(2) },
    { name: "row heights", compose: composeWordRowHeights,
      verify: (table: FakeElement) => expect(table.rows[0]!.style.height).toBe("26px") },
    { name: "table bidi", compose: composeWordTableBidi,
      verify: (table: FakeElement) => {
        expect(table.style.direction).toBe("rtl");
        expect(table.dataset.sdkWordTableBidi).toBe("true");
      } },
    { name: "table indent", compose: composeWordTableIndent,
      verify: (table: FakeElement) => expect(table.style.marginLeft).toBe("8px") },
    { name: "row exceptions", compose: (document: Document, model: Model, scope?: HTMLTableElement) => composeWordRowExceptions(document, model, DEFAULT_RENDER_LIMITS, scope),
      verify: (table: FakeElement) => expect(table.querySelectorAll(".sdk-word-row-exception-content")).toHaveLength(2) },
    { name: "table layout", compose: (document: Document, model: Model, scope?: HTMLTableElement) => composeWordTableLayout(document, DEFAULT_RENDER_LIMITS, model, scope),
      verify: (table: FakeElement) => {
        expect(table.querySelectorAll(".sdk-word-row-clip")).toHaveLength(2);
        expect(table.querySelector("colgroup")!.children).toHaveLength(2);
      } },
  ];

  it.each(helpers)("$name composes only the target without document queries", ({ name, compose, verify }) => {
    const { document, model, target, other } = scopedTableFixture();
    const before = fakeHtml(other);
    const query = vi.spyOn(document, "querySelectorAll").mockImplementation(selector => {
      throw new Error(`Unexpected document query: ${selector}`);
    });
    const scopeQuery = vi.spyOn(target, "querySelectorAll");
    compose(document as unknown as Document, model, target as unknown as HTMLTableElement);
    expect(query).not.toHaveBeenCalled();
    if (["row spacing", "row exceptions", "table layout"].includes(name))
      expect(scopeQuery).toHaveBeenCalledWith("*");
    verify(target);
    expect(fakeHtml(other)).toBe(before);
  });

  it.each(helpers)("$name retains whole-document composition when scope is omitted", ({ compose, verify }) => {
    const { document, model, target, other } = scopedTableFixture();
    compose(document as unknown as Document, model);
    verify(target);
    verify(other);
  });

  it("updates grid-gap views only inside the scoped table", () => {
    const { document, model, target, other } = scopedTableFixture();
    const gaps = [target, other].map(table => {
      const gap = document.createElement("td");
      gap.dataset.wordGridGap = "before";
      table.rows[0]!.prepend(gap);
      return gap;
    });
    const query = vi.spyOn(document, "querySelectorAll");
    composeWordTableLayout(document as unknown as Document, DEFAULT_RENDER_LIMITS, model, target as unknown as HTMLTableElement);
    expect(gaps[0]!.style.width).toBe("90pt");
    expect(gaps[0]!.getAttribute("aria-hidden")).toBe("true");
    expect(gaps[1]!.style.cssText).toBe("");
    expect(gaps[1]!.hasAttribute("aria-hidden")).toBe(false);
    expect(query).not.toHaveBeenCalled();
  });

  it.each(["row spacing", "row exceptions", "table layout"])("%s enforces the scoped node budget", name => {
    const { document, model, target } = scopedTableFixture();
    const limits = { ...DEFAULT_RENDER_LIMITS, maxNodes: target.querySelectorAll("*").length };
    const frame = document as unknown as Document, table = target as unknown as HTMLTableElement;
    const compose = name === "row spacing" ? () => composeWordRowSpacing(frame, model, limits, table)
      : name === "row exceptions" ? () => composeWordRowExceptions(frame, model, limits, table)
      : () => composeWordTableLayout(frame, limits, model, table);
    expect(compose).toThrow(/node budget/);
  });
});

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

  it("keys inheritance memoization by non-data attrs, non-exact data-node-id, inline delimiters, data-office-kind presence, and :empty/:has()", () => {
    let sheetEl!: FakeElement;
    const doc = new FakeDocument((el) => {
      const style = new FakeStyleDeclaration();
      if (el.localName === "span") {
        let langOwner: FakeElement | null = el;
        while (langOwner && !langOwner.hasAttribute("lang")) langOwner = langOwner.parentNode;
        if (langOwner?.getAttribute("lang") === "zh") style.setProperty("color", "#111111");
        if (langOwner?.getAttribute("lang") === "en") style.setProperty("color", "#222222");
        if (el.parentNode?.getAttribute("data-node-id")?.startsWith("slide-a")) {
          style.setProperty("font-size", "20pt");
        }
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

    // 1. Non-data [lang] and non-exact [data-node-id^="slide-"] distinguish ancestor contexts
    const css = '[lang="zh"] span{color:#111111}[lang="en"] span{color:#222222}[data-node-id^="slide-a"] span{font-size:20pt}';
    const inh = new PresentationInheritance(doc as unknown as Document, css, 100);
    sheetEl = doc.head.querySelector("style")!;

    const zhBox = doc.createElement("div");
    zhBox.setAttribute("lang", "zh");
    zhBox.setAttribute("data-node-id", "slide-a1");
    const enBox = doc.createElement("div");
    enBox.setAttribute("lang", "en");
    enBox.setAttribute("data-node-id", "slide-b1");
    // Pipe delimiter in inline style must not collide ancestorContextKey segments
    zhBox.setAttribute("style", "--office-a:foo|bar");
    enBox.setAttribute("style", "--office-a:foo|bar");
    doc.body.append(zhBox, enBox);

    const protoPlain = doc.createElement("span");
    const protoEmptyKind = doc.createElement("span");
    protoEmptyKind.setAttribute("data-office-kind", "");

    const s1 = doc.createElement("span");
    zhBox.append(s1);
    const s2 = doc.createElement("span");
    enBox.append(s2);
    inh.apply(s1 as unknown as HTMLElement, [protoPlain as unknown as HTMLElement]);
    inh.apply(s2 as unknown as HTMLElement, [protoPlain as unknown as HTMLElement]);

    expect(doc.defaultView.getComputedStyle(s1).color).toBe("#111111");
    expect(doc.defaultView.getComputedStyle(s2).color).toBe("#222222");
    expect(doc.defaultView.getComputedStyle(s1).fontSize).toBe("20pt");
    expect(s1.dataset.sdkStyleKey).not.toBe(s2.dataset.sdkStyleKey);

    // 2. data-office-kind missing vs "" produce distinct proto cache keys when matched
    const docKind = new FakeDocument((el) => {
      const s = new FakeStyleDeclaration();
      if (el.hasAttribute("data-office-kind")) s.setProperty("color", "#334455");
      return s;
    });
    const inhKind = new PresentationInheritance(docKind as unknown as Document, '[data-office-kind]{color:#334455}', 100);
    const holder = docKind.createElement("div");
    docKind.body.append(holder);
    const k1 = docKind.createElement("span");
    const k2 = docKind.createElement("span");
    holder.append(k1, k2);
    const pMissing = docKind.createElement("span");
    const pPresentEmpty = docKind.createElement("span");
    pPresentEmpty.setAttribute("data-office-kind", "");
    inhKind.apply(k1 as unknown as HTMLElement, [pMissing as unknown as HTMLElement]);
    inhKind.apply(k2 as unknown as HTMLElement, [pPresentEmpty as unknown as HTMLElement]);
    expect(k1.dataset.sdkStyleKey).toBeUndefined();
    expect(k2.dataset.sdkStyleKey).toBe("1");

    // 3. :empty / :has(...) disable memoization so every object resolves freshly
    const docEmpty = new FakeDocument();
    const inhEmpty = new PresentationInheritance(docEmpty as unknown as Document, "div:empty, p:has(span){color:#123456}", 100);
    const eHost = docEmpty.createElement("div");
    docEmpty.body.append(eHost);
    const e1 = docEmpty.createElement("p");
    const e2 = docEmpty.createElement("p");
    eHost.append(e1, e2);
    const ep = docEmpty.createElement("p");
    inhEmpty.apply(e1 as unknown as HTMLElement, [ep as unknown as HTMLElement]);
    const readsAfter1 = docEmpty.styleReads;
    inhEmpty.apply(e2 as unknown as HTMLElement, [ep as unknown as HTMLElement]);
    expect(docEmpty.styleReads).toBeGreaterThan(readsAfter1);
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

  it("keeps block pruning active with CSSOM space-formatted layoutStyle & data-sdk-frame-style, handles sibling/body CSS, margin collapse, tail height, and descendant floats", () => {
    const buildCustom = (opts: {
      cssomSpaces?: boolean;
      extraUserCss?: string;
      bodyCss?: string;
      boxSizing?: "border-box" | "content-box";
    }) => {
      const doc = new FakeDocument();
      // Tagged SDK layout style via CSSOM with Chrome spaces + :last-child rule
      const layoutStyle = doc.createElement("style");
      layoutStyle.setAttribute("data-sdk-layout-style", "");
      if (opts.cssomSpaces) {
        layoutStyle.sheet!.insertRule(".sdk-page-group { position: relative; }", 0);
        layoutStyle.sheet!.insertRule(".sdk-page-group:last-child { margin-bottom: 0px; }", 1);
      } else {
        layoutStyle.sheet!.insertRule(".sdk-page-group{position:relative}.sdk-page-group:last-child{margin-bottom:0}", 0);
      }
      const frameStyle = doc.createElement("style");
      frameStyle.setAttribute("data-sdk-frame-style", "");
      frameStyle.textContent = ".sdk-section+.sdk-section{margin-top:16px}p:has(ins){border:0}";
      const userStyle = doc.createElement("style");
      userStyle.setAttribute("data-sdk-source-styles", "");
      userStyle.textContent = opts.extraUserCss ?? "";
      doc.head.append(layoutStyle, frameStyle, userStyle);

      const article = doc.createElement("article");
      article.dataset.officeKind = "document";
      article.dataset.nodeId = "doc";
      article.rect = { left: 0, top: 0, right: 600, bottom: 2000, width: 600, height: 2000 };
      doc.body.append(article);

      const main = doc.createElement("div");
      main.dataset.officeStory = "main";
      main.dataset.nodeId = "main";
      main.rect = { left: 0, top: 0, right: 600, bottom: 2000, width: 600, height: 2000 };
      article.append(main);

      if (opts.bodyCss) {
        const bodyStyle = doc.createElement("style");
        bodyStyle.textContent = opts.bodyCss;
        main.append(bodyStyle);
      }

      const group = doc.createElement("div");
      group.className = "sdk-page-group";
      group.rect = { left: 0, top: 0, right: 600, bottom: 2000, width: 600, height: 2000 };
      const flow = doc.createElement("div");
      flow.className = "sdk-page-flow";
      flow.style.cssText = `display:flow-root;padding-top:10px;padding-bottom:10px;border-top-width:2px;border-bottom-width:2px;box-sizing:${opts.boxSizing ?? "border-box"}`;
      flow.rect = { left: 0, top: 0, right: 600, bottom: 2000, width: 600, height: 2000 };
      group.append(flow);
      main.append(group);

      const pages: RenderedPage[] = [
        { pageId: "p1", index: 0, sectionId: "s1", number: 1, label: "1", rect: { x: 0, y: 0, width: 450, height: 300 }, setup: { unit: "pt", width: 450, height: 300, margins: { top: 0, right: 0, bottom: 0, left: 0 } }, blank: false },
        { pageId: "p2", index: 1, sectionId: "s1", number: 2, label: "2", rect: { x: 0, y: 600, width: 450, height: 300 }, setup: { unit: "pt", width: 450, height: 300, margins: { top: 0, right: 0, bottom: 0, left: 0 } }, blank: false },
      ];
      return { doc, main, flow, pages };
    };

    // A. Space-formatted CSSOM layoutStyle + draft frameStyle + declaration calc(10px + 20px) KEEP pruning enabled
    const withCalc = buildCustom({
      cssomSpaces: true,
      extraUserCss: 'p{width:calc(10px + 20px);content:"p+p"}',
      boxSizing: "border-box",
    });
    const b1 = withCalc.doc.createElement("p");
    b1.dataset.nodeId = "b1";
    b1.rect = { left: 0, top: 12, right: 500, bottom: 400, width: 500, height: 388 };
    // Margin-collapsing wrapper div (margin-top:0, inner p margin-top:40px -> rect.top=840 -> spacer must be 840 - 40 - 12 = 788!)
    const wrap = withCalc.doc.createElement("div");
    wrap.dataset.nodeId = "wrap";
    wrap.rect = { left: 0, top: 840, right: 500, bottom: 960, width: 500, height: 120 };
    const innerP = withCalc.doc.createElement("p");
    innerP.style.marginTop = "40px";
    innerP.rect = { left: 0, top: 840, right: 500, bottom: 960, width: 500, height: 120 };
    innerP.append(withCalc.doc.createTextNode("Page 2 text"));
    wrap.append(innerP);
    const tail = withCalc.doc.createElement("p");
    tail.dataset.nodeId = "tail";
    tail.rect = { left: 0, top: 1500, right: 500, bottom: 1800, width: 500, height: 300 };
    withCalc.flow.append(b1, wrap, tail);

    const printed = createPrintDocument(
      withCalc.doc as unknown as Document,
      withCalc.main as unknown as HTMLElement,
      withCalc.pages,
      { ...DEFAULT_RENDER_LIMITS, maxPrintNodes: 500 },
    ) as unknown as FakeDocument;
    const p2Flow = printed.body.querySelectorAll(".sdk-print-page")[1]!.querySelector(".sdk-page-flow")!;
    expect(p2Flow.querySelector('[data-node-id="b1"]')).toBeNull();
    expect(p2Flow.querySelector('[data-node-id="tail"]')).toBeNull();
    expect(p2Flow.querySelector('[data-node-id="wrap"]')).not.toBeNull();
    // contentTop = 0 + borderTop(2) + paddingTop(10) = 12; 840 - 40 - 12 = 788px (NOT 828px!)
    expect(p2Flow.children[0]!.style.height).toBe("788px");
    // Trailing child dropped -> border-box min-height preserves 2000px
    expect(p2Flow.style.minHeight).toBe("2000px");

    // Same for content-box -> minHeight preserves contentHeight (2000 - 24 = 1976px)
    const contentBoxCase = buildCustom({ cssomSpaces: true, boxSizing: "content-box" });
    const cb1 = contentBoxCase.doc.createElement("p");
    cb1.rect = { left: 0, top: 12, right: 500, bottom: 900, width: 500, height: 888 };
    const cb2 = contentBoxCase.doc.createElement("p");
    cb2.rect = { left: 0, top: 1500, right: 500, bottom: 1800, width: 500, height: 300 };
    contentBoxCase.flow.append(cb1, cb2);
    const cbPrinted = createPrintDocument(
      contentBoxCase.doc as unknown as Document,
      contentBoxCase.main as unknown as HTMLElement,
      contentBoxCase.pages,
      DEFAULT_RENDER_LIMITS,
    ) as unknown as FakeDocument;
    expect(cbPrinted.body.querySelectorAll(".sdk-print-page")[0]!.querySelector(".sdk-page-flow")!.style.minHeight).toBe("1976px");

    // Self-collapsing empty block at firstKeep uses the following non-self-collapsing child's rect.top as anchorTop
    const selfCollapseCase = buildCustom({ cssomSpaces: true, boxSizing: "content-box" });
    selfCollapseCase.flow.style.cssText = "display:flow-root;padding:0;border:0";
    selfCollapseCase.pages[1] = {
      pageId: "p2",
      index: 1,
      sectionId: "s1",
      number: 2,
      label: "2",
      rect: { x: 0, y: 98.25, width: 450, height: 150 },
      setup: { unit: "pt", width: 450, height: 150, margins: { top: 0, right: 0, bottom: 0, left: 0 } },
      blank: false,
    };
    const sc0 = selfCollapseCase.doc.createElement("p");
    sc0.dataset.nodeId = "sc0";
    sc0.style.marginBottom = "10px";
    sc0.rect = { left: 0, top: 0, right: 500, bottom: 100, width: 500, height: 100 };
    const sc1 = selfCollapseCase.doc.createElement("div");
    sc1.dataset.nodeId = "sc1";
    sc1.style.cssText = "margin-top:20px;margin-bottom:30px";
    sc1.rect = { left: 0, top: 120, right: 500, bottom: 120, width: 500, height: 0 };
    const sc2 = selfCollapseCase.doc.createElement("p");
    sc2.dataset.nodeId = "sc2";
    sc2.style.marginTop = "40px";
    sc2.rect = { left: 0, top: 140, right: 500, bottom: 190, width: 500, height: 50 };
    sc2.append(selfCollapseCase.doc.createTextNode("After empty"));
    selfCollapseCase.flow.append(sc0, sc1, sc2);
    const scPrinted = createPrintDocument(
      selfCollapseCase.doc as unknown as Document,
      selfCollapseCase.main as unknown as HTMLElement,
      selfCollapseCase.pages,
      DEFAULT_RENDER_LIMITS,
    ) as unknown as FakeDocument;
    const scFlow = scPrinted.body.querySelectorAll(".sdk-print-page")[1]!.querySelector(".sdk-page-flow")!;
    expect(scFlow.querySelector('[data-node-id="sc0"]')).toBeNull();
    expect(scFlow.querySelector('[data-node-id="sc1"]')).not.toBeNull();
    expect(scFlow.querySelector('[data-node-id="sc2"]')).not.toBeNull();
    // c2.rect.top (140) - max(20, 30, 40) = 100px spacer (so c2 lands at 100 + 40 = 140, not 120)
    expect(scFlow.children[0]!.style.height).toBe("100px");

    // B. Descendant float inside <p> on page 1 stays pinned even if <p>'s rect ends before minY
    const floatCase = buildCustom({ cssomSpaces: true });
    const fp1 = floatCase.doc.createElement("p");
    fp1.dataset.nodeId = "float-host";
    fp1.rect = { left: 0, top: 12, right: 500, bottom: 80, width: 500, height: 68 };
    const dropSpan = floatCase.doc.createElement("span");
    dropSpan.setAttribute("style", "float:left");
    fp1.append(dropSpan);
    const fp2 = floatCase.doc.createElement("p");
    fp2.dataset.nodeId = "p2-only";
    fp2.rect = { left: 0, top: 820, right: 500, bottom: 900, width: 500, height: 80 };
    floatCase.flow.append(fp1, fp2);
    const floatPrinted = createPrintDocument(
      floatCase.doc as unknown as Document,
      floatCase.main as unknown as HTMLElement,
      floatCase.pages,
      DEFAULT_RENDER_LIMITS,
    ) as unknown as FakeDocument;
    expect(floatPrinted.body.querySelectorAll(".sdk-print-page")[1]!.querySelector('[data-node-id="float-host"]')).not.toBeNull();

    // C. Spaceless sibling combinators (p+p / h1~p), counter declarations, and body <style> disable block pruning
    for (const opts of [
      { extraUserCss: "p+p{margin-top:8px}" },
      { extraUserCss: "h1~p{color:blue}" },
      { extraUserCss: "li::before{counter-increment:step;content:counter(step)}" },
      { bodyCss: "p+p{color:green}" },
    ]) {
      const dis = buildCustom({ cssomSpaces: true, ...opts });
      const d1 = dis.doc.createElement("p");
      d1.dataset.nodeId = "early";
      d1.rect = { left: 0, top: 12, right: 500, bottom: 100, width: 500, height: 88 };
      const d2 = dis.doc.createElement("p");
      d2.dataset.nodeId = "late";
      d2.rect = { left: 0, top: 820, right: 500, bottom: 900, width: 500, height: 80 };
      dis.flow.append(d1, d2);
      const disOut = createPrintDocument(
        dis.doc as unknown as Document,
        dis.main as unknown as HTMLElement,
        dis.pages,
        DEFAULT_RENDER_LIMITS,
      ) as unknown as FakeDocument;
      expect(disOut.body.querySelectorAll(".sdk-print-page")[1]!.querySelector('[data-node-id="early"]')).not.toBeNull();
    }
  });
});

it("local paragraph/table composition syncs source styles, settled keeps pages detached, and printing materializes all pages", async () => {
  const setup = { unit: "pt", width: 600, height: 800,
    margins: { top: 72, right: 72, bottom: 72, left: 72 } } as const;
  const pages: RenderedPage[] = Array.from({ length: 60 }, (_, index) => ({
    pageId: `page-${index + 1}`, index, sectionId: "s1", number: index + 1, label: String(index + 1),
    rect: { x: 0, y: index * 818, width: 600, height: 800 }, setup, blank: false,
  }));
  const content = '<article data-office-kind="document" data-node-id="doc"><div data-office-story="main" data-node-id="main"><p data-node-id="p">Text</p></div></article>';
  const files = new Map(Object.entries({
    "manifest.json": JSON.stringify({ format: "doffi", formatVersion: 1, documentId: "settled-window",
      revision: 0, kind: "document", entrypoint: "content.html", styles: ["styles.css"],
      metadata: "metadata.json", annotations: "annotations.json", assets: [] }),
    "metadata.json": JSON.stringify({ title: "Test", locale: "zh-CN", pageSetup: setup,
      sections: [{ sectionId: "s1", rootNodeId: "main" }] }),
    "content.html": `<!doctype html><html><head><meta charset="utf-8"><title>Test</title><link rel="stylesheet" href="styles.css"></head><body>${content}</body></html>`,
    "styles.css": "", "annotations.json": "[]",
  }).map(([path, value]) => [path, new TextEncoder().encode(value)]));
  const frames: FrameRequestCallback[] = [];
  const makeDocument = () => {
    const doc = new FakeDocument(), article = doc.createElement("article"), main = doc.createElement("div"), p = doc.createElement("p");
    article.dataset.officeKind = "document"; article.dataset.nodeId = "doc";
    main.dataset.officeStory = "main"; main.dataset.nodeId = "main";
    p.dataset.nodeId = "p"; p.textContent = "Text";
    main.append(p); article.append(main); doc.body.append(article);
    Object.assign(doc.defaultView, { HTMLElement: FakeElement });
    return Object.assign(doc, {
      fonts: Object.assign(new Set(), { status: "loaded", ready: Promise.resolve() }), images: [],
      hasFocus: () => false, addEventListener() {}, removeEventListener() {},
    });
  };
  let parsed = makeDocument();
  vi.stubGlobal("DOMParser", class { parseFromString() { parsed = makeDocument(); return parsed; } });
  vi.stubGlobal("CSS", { escape: (value: string) => value });
  vi.stubGlobal("ResizeObserver", class { observe() {} disconnect() {} });
  const host = makeDocument();
  Object.assign(host.defaultView, {
    requestAnimationFrame(callback: FrameRequestCallback) { frames.push(callback); return frames.length; },
    cancelAnimationFrame() {},
  });
  let load: () => void;
  vi.doMock("../src/preview-host.js", async importOriginal => ({
    ...await importOriginal<typeof import("../src/preview-host.js")>(),
    createPreviewIframe: () => Object.assign(host.createElement("iframe"), {
      contentDocument: parsed, clientWidth: 800, clientHeight: 600,
      addEventListener(type: string, callback: () => void) { if (type === "load") load = callback; },
      removeEventListener() {},
    }),
  }));
  const scopedFonts = vi.fn(() => []);
  vi.doMock("../src/fonts.js", () => ({
    collectDocumentFontNames: () => new Set(), hasUnloadedWordWebFonts: () => false,
    resolvePreviewDefaultFont: (_doc: Document, stack: string) => stack,
    resolvePreviewFonts: () => [], resolvePreviewFontsInScope: scopedFonts, loadWordWebFonts: async () => new Map(),
  }));
  let frame!: FakeDocument;
  const materializeAll = vi.fn();
  const measure = vi.fn();
  vi.doMock("../src/pagination.js", () => ({
    paginate: (document: FakeDocument) => {
      frame = document;
      const virtualizer = new PageVirtualizer(pages, () => {
        const paper = document.createElement("div"); paper.className = "sdk-paper";
        return { attach: () => document.body.append(paper), detach: () => paper.remove() };
      });
      materializeAll.mockImplementation(() => virtualizer.materializeAll());
      return {
        measure: measure.mockImplementation(() => { virtualizer.syncViewport(); return pages; }),
        materializeAll, syncViewport: () => virtualizer.syncViewport(), dispose: () => virtualizer.dispose(),
        hasStories: false, hasStoryFloats: false, diagnostics: [], storyDiagnostics: () => [],
        nodePages: () => ({}), contentBottom: () => 0,
      };
    },
  }));
  const print = vi.fn(() => {
    expect(frame.querySelectorAll(".sdk-paper")).toHaveLength(60);
    return makeDocument();
  });
  vi.doMock("../src/print.js", () => ({ createPrintDocument: print }));
  let view: ReturnType<typeof import("../src/preview.js")["mountPreview"]> | undefined;
  try {
    const { mountPreview } = await import("../src/preview.js");
    view = mountPreview(host.body as unknown as HTMLElement, openDocument(files));
    const tables = scopedTableFixture();
    const rawTable = tables.target.cloneNode(true);
    rawTable.style.width = "180pt";
    const manifest = JSON.parse(new TextDecoder().decode(tables.files.get("manifest.json")!));
    manifest.revision = 1;
    tables.files.set("manifest.json", new TextEncoder().encode(JSON.stringify(manifest)));
    const metadata = JSON.parse(new TextDecoder().decode(tables.files.get("metadata.json")!));
    metadata.word.tables[0].grid = [120, 60];
    tables.files.set("metadata.json", new TextEncoder().encode(JSON.stringify(metadata)));
    const nextCss = '[data-node-id="target"] { table-layout: fixed !important; border-color: #123456; }';
    tables.files.set("styles.css", new TextEncoder().encode(nextCss));
    const previousColumns = markViewNode(tables.document.createElement("colgroup") as unknown as Element) as unknown as FakeElement;
    for (const width of [90, 90]) {
      const column = tables.document.createElement("col");
      column.style.width = width + "pt";
      previousColumns.append(column);
    }
    tables.target.prepend(previousColumns);
    const next = openDocument(tables.files);
    const composeTable = () => view!.composeTable!(
      tables.target as unknown as HTMLTableElement,
      rawTable as unknown as HTMLTableElement,
      next,
    );
    composeTable();
    expect(view.layout().revision).toBe(0);
    load!();
    await view.ready;
    expect(frame!.querySelectorAll(".sdk-paper")).toHaveLength(9);
    await view.settled();
    await view.settled();
    while (frames.length) frames.shift()!(0);
    expect(frame!.querySelectorAll(".sdk-paper")).toHaveLength(9);
    expect(materializeAll).not.toHaveBeenCalled();
    // A locally inserted table composes against the next source without
    // enumerating the document or touching an unrelated source table.
    const main = frame!.querySelector('[data-node-id="main"]')!;
    main.append(tables.target, tables.other);
    const createElement = frame!.createElement.bind(frame!);
    frame!.createElement = tag => tag === "canvas"
      ? Object.assign(createElement(tag), { getContext: () => null }) : createElement(tag);
    const otherBefore = fakeHtml(tables.other);
    const sourceStyles = frame.head.querySelector("style[data-sdk-source-styles]")!;
    expect(sourceStyles.textContent).toBe("");
    const query = vi.spyOn(frame!, "querySelectorAll").mockImplementation(selector => {
      throw new Error(`Unexpected document query: ${selector}`);
    });
    const capture = vi.spyOn(SourceProjection.prototype, "capture");
    const continuation = vi.spyOn(await import("../src/word-continuation-cells.js"), "composeWordContinuationCells");
    const floating = vi.spyOn(await import("../src/word-floating-tables.js"), "composeWordFloatingTables");
    const measured = measure.mock.calls.length;
    composeTable();
    expect(query).not.toHaveBeenCalled();
    expect(measure).toHaveBeenCalledTimes(measured);
    expect(continuation).not.toHaveBeenCalled();
    expect(floating).not.toHaveBeenCalled();
    expect(scopedFonts).toHaveBeenCalledWith(frame, tables.target,
      "[data-node-id],[data-sdk-word-script-view]", expect.any(FontProbeCache), undefined);
    expect(capture).toHaveBeenCalledWith(tables.target, rawTable);
    expect(view.layout().revision).toBe(1);
    expect(tables.target.querySelectorAll(":scope > colgroup")).toHaveLength(1);
    expect(previousColumns.parentNode).toBeNull();
    expect(tables.target.querySelectorAll(":scope > colgroup > col").map(column => column.style.width))
      .toEqual(["120pt", "60pt"]);
    expect(frame.head.querySelector("style[data-sdk-source-styles]")).toBe(sourceStyles);
    expect(sourceStyles.textContent).toBe(next.snapshot().styles[0]!.css);
    expect(fakeHtml(tables.other)).toBe(otherBefore);
    expect(tables.target.querySelectorAll(".sdk-word-row-spacing-content")).toHaveLength(2);
    expect(tables.target.querySelectorAll(".sdk-word-row-exception-content")).toHaveLength(2);
    expect(tables.target.querySelectorAll(".sdk-word-row-clip")).toHaveLength(2);
    expect(tables.target.querySelector('[data-node-id="target-blank"]')!.querySelector("br")).not.toBeNull();
    const hidden = tables.target.querySelector('[data-node-id="target-hidden"]')!;
    expect(hidden.querySelector("br")).toBeNull();
    expect(hidden.style.minHeight).toBe("0");
    expect(hidden.style.lineHeight).toBe("0");
    // Local paragraph reconciliation publishes changed and added source styles.
    const paragraph = tables.target.querySelector('[data-node-id="target-text"]')!;
    const rawParagraph = paragraph.cloneNode(true);
    const styleWrite = vi.spyOn(sourceStyles, "textContent", "set");
    const paragraphCss = nextCss + '\n.wr-heading2 { font-size: 24pt; }\n.word-user-1 { color: #456789; }';
    const composeParagraph = () => {
      const next = openDocument(tables.files);
      view!.composeParagraph!(paragraph as unknown as HTMLElement, rawParagraph as unknown as HTMLElement, next);
      return next.snapshot();
    };
    tables.files.set("styles.css", new TextEncoder().encode(paragraphCss));
    const paragraphSnapshot = composeParagraph();
    expect(frame.head.querySelector("style[data-sdk-source-styles]")).toBe(sourceStyles);
    expect(sourceStyles.textContent).toBe(paragraphSnapshot.styles[0]!.css);
    expect(styleWrite).toHaveBeenCalledOnce();
    expect(capture).toHaveBeenLastCalledWith(paragraph, rawParagraph);
    expect(scopedFonts).toHaveBeenLastCalledWith(frame, paragraph,
      "[data-node-id],[data-sdk-word-script-view]", expect.any(FontProbeCache), undefined);
    manifest.styles.push("paragraph.css");
    manifest.revision = 2;
    const addedCss = ".word-user-2 { font-weight: 700; }";
    tables.files.set("manifest.json", new TextEncoder().encode(JSON.stringify(manifest)));
    tables.files.set("paragraph.css", new TextEncoder().encode(addedCss));
    const html = new TextDecoder().decode(tables.files.get("content.html")!);
    tables.files.set("content.html", new TextEncoder().encode(html.replace("</head>", '<link rel="stylesheet" href="paragraph.css"></head>')));
    const addedStylesSnapshot = composeParagraph();
    expect(sourceStyles.textContent).toBe(addedStylesSnapshot.styles.map(item => item.css).join("\n"));
    expect(styleWrite).toHaveBeenCalledTimes(2);
    expect(view.layout().revision).toBe(2);
    composeParagraph();
    expect(styleWrite).toHaveBeenCalledTimes(2);
    expect(query).not.toHaveBeenCalled();
    expect(measure).toHaveBeenCalledTimes(measured);
    expect(fakeHtml(tables.other)).toBe(otherBefore);
    styleWrite.mockRestore();
    query.mockRestore();
    capture.mockRestore();
    continuation.mockRestore();
    floating.mockRestore();
    await view.settled();
    expect(measure).toHaveBeenCalledTimes(measured + 1);
    tables.target.remove();
    scopedFonts.mockClear();
    composeTable();
    expect(scopedFonts).not.toHaveBeenCalled();
    view.printDocument();
    expect(print).toHaveBeenCalledOnce();
    expect(materializeAll).toHaveBeenCalledOnce();
    expect(frame!.querySelectorAll(".sdk-paper")).toHaveLength(9);
    view.dispose();
    main.append(tables.target);
    composeTable();
    expect(scopedFonts).not.toHaveBeenCalled();
  } finally {
    view?.dispose();
    for (const path of ["../src/preview-host.js", "../src/fonts.js", "../src/pagination.js", "../src/print.js"])
      vi.doUnmock(path);
    vi.unstubAllGlobals();
  }
});

describe("hanging-only punctuation probes", () => {
  function fixture(word: Parameters<typeof wordPunctuationLayout>[1] = {} as Parameters<typeof wordPunctuationLayout>[1]) {
    const doc = new FakeDocument(), root = doc.createElement("div");
    doc.body.append(root);
    const starts = new Map<FakeElement, number[]>(), movedFrom = new Map<FakeElement, number>();
    const read = vi.fn();
    doc.createRange = () => {
      let node: FakeText, offset = 0;
      return {
        setStart(text: FakeText, start: number) { node = text; offset = start; },
        setEnd() {},
        getBoundingClientRect() {
          read();
          const paragraph = node.parentElement!.closest("p")!;
          let index = offset, found = false;
          const visit = (current: FakeNode): void => {
            if (current === node) { found = true; return; }
            if (current instanceof FakeText) index += current.length;
            else for (const child of current.childNodes) { if (found) break; visit(child); }
          };
          visit(paragraph);
          const lines = starts.get(paragraph)!,
            line = lines.filter(start => start <= index).length - 1,
            hanging = paragraph.querySelectorAll(".sdk-word-punctuation").find(span => span.style.inlineSize === "0px");
          const top = hanging && index >= (movedFrom.get(paragraph) ?? Infinity) &&
            index <= paragraph.textContent.indexOf(hanging.textContent, movedFrom.get(paragraph))
            ? Math.max(0, line - 1) * 20 : line * 20;
          return paragraph.style.writingMode.startsWith("vertical")
            ? { top: index * 10, bottom: index * 10 + 10, left: -top, right: -top + 20, width: 20, height: 10 }
            : { top, bottom: top + 20, left: index * 10, right: index * 10 + 10, width: 10, height: 20 };
        },
      } as unknown as Range;
    };
    const paragraph = (text: string, lineStarts = [0], moveFrom = Infinity) => {
      const p = doc.createElement("p");
      p.style.fontSize = "16px";
      p.style.lineHeight = "20px";
      p.rect.height = lineStarts.length * 20;
      p.rect.bottom = p.rect.height;
      p.append(doc.createTextNode(text));
      root.append(p); starts.set(p, lineStarts); movedFrom.set(p, moveFrom);
      return p;
    };
    const layout = wordPunctuationLayout(doc as unknown as Document, word,
      new Set(), DEFAULT_RENDER_LIMITS, true);
    return { doc, root, paragraph, read, layout };
  }

  it("creates no spans or character probes for single-line hanging-only paragraphs", () => {
    const { root, paragraph, read, layout } = fixture();
    paragraph("中文。内容，末尾！");
    layout.measure(root as unknown as HTMLElement);
    expect(root.querySelectorAll(".sdk-word-punctuation")).toHaveLength(0);
    expect(read).not.toHaveBeenCalled();
  });

  it("does not wrap first-line or mid-line punctuation in multiline paragraphs", () => {
    const { root, paragraph, layout } = fixture();
    paragraph("中文。内容。末段", [0, 3]);
    layout.measure(root as unknown as HTMLElement);
    expect(root.querySelectorAll(".sdk-word-punctuation")).toHaveLength(0);
  });

  it.each([false, true])("hangs real line-start punctuation across a text-node boundary: %s", split => {
    const { doc, root, paragraph, layout } = fixture();
    const p = paragraph("中文。后", [0, 2], 2);
    if (split) {
      const run = doc.createElement("span");
      run.append((p.childNodes[0] as FakeText).splitText(2));
      p.append(run);
    }
    layout.measure(root as unknown as HTMLElement);
    const spans = p.querySelectorAll(".sdk-word-punctuation");
    expect(spans).toHaveLength(1);
    expect(spans[0]!.textContent).toBe("。");
    expect(spans[0]!.style.inlineSize).toBe("0px");
    layout.reset();
    expect(p.textContent).toBe("中文。后");
    expect(p.querySelectorAll(".sdk-word-punctuation")).toHaveLength(0);
  });

  it("finds hanging candidates behind a non-breakable token and verifies their final geometry", () => {
    const { root, paragraph, layout } = fixture();
    const accepted = paragraph("中文AB。后", [0, 2], 2), rejected = paragraph("中文。后", [0, 2]);
    layout.measure(root as unknown as HTMLElement);
    expect(accepted.querySelector(".sdk-word-punctuation")!.style.inlineSize).toBe("0px");
    expect(rejected.querySelector(".sdk-word-punctuation")!.style.inlineSize).toBe("");
  });

  it("preserves grapheme boundaries and locale-specific hang sets", () => {
    const { root, paragraph, layout } = fixture();
    const variation = paragraph("中😀。\ufe00后", [0, 3], 3), japanese = paragraph("中文！后", [0, 2], 2);
    japanese.setAttribute("lang", "ja-JP");
    layout.measure(root as unknown as HTMLElement);
    expect(variation.querySelector(".sdk-word-punctuation")!.textContent).toBe("。\ufe00");
    expect(variation.querySelector(".sdk-word-punctuation")!.style.inlineSize).toBe("0px");
    expect(japanese.querySelectorAll(".sdk-word-punctuation")).toHaveLength(0);
    layout.reset();
    expect(variation.textContent).toBe("中😀。\ufe00后");
  });

  it("measures hanging punctuation in vertical text even with a short physical height", () => {
    const { root, paragraph, layout } = fixture();
    const p = paragraph("中文。后", [0, 2], 2);
    p.style.setProperty("writing-mode", "vertical-rl");
    p.rect.height = 10;
    layout.measure(root as unknown as HTMLElement);
    expect(p.querySelector(".sdk-word-punctuation")!.style.inlineSize).toBe("0px");
  });

  it("retains proportional Japanese kana spacing without paragraph justification", () => {
    const { root, paragraph, layout } = fixture({
      typography: { characterSpacingControl: "compressPunctuationAndJapaneseKana" },
    } as Parameters<typeof wordPunctuationLayout>[1]);
    const p = paragraph("あ。い");
    layout.measure(root as unknown as HTMLElement);
    expect(p.querySelectorAll(".sdk-word-punctuation").filter(span =>
      span.style.fontVariantEastAsian === "proportional-width").map(span => span.textContent)).toEqual(["あ", "い"]);
  });

  it("skips hidden, autospace and removed view content and breaks adjacency at atoms", () => {
    const { doc, root, paragraph, layout } = fixture();
    const p = paragraph("中文", [0, 2]);
    for (const mode of ["display", "visibility", "autospace", "remove", "atom"]) {
      const run = doc.createElement("span");
      run.textContent = "。";
      if (mode === "display") run.style.display = "none";
      if (mode === "visibility") run.style.visibility = "hidden";
      if (mode === "autospace") run.setAttribute("data-sdk-word-autospace", "");
      if (mode === "remove") markViewNode(run as unknown as HTMLElement, "remove");
      if (mode === "atom") run.setAttribute("data-word-drawing", "");
      p.append(run);
    }
    p.append(doc.createTextNode("。后"));
    layout.measure(root as unknown as HTMLElement);
    expect(p.querySelectorAll(".sdk-word-punctuation")).toHaveLength(0);
  });
});

describe("parseFastCssColor, parseStrictCssColor, detectUnitlessLineHeight, and wordPunctuationLayout BFC float safety", () => {
  it("parses #hex and rgb()/rgba() cleanly while rejecting malformed trailing-dot numbers", () => {
    expect(parseFastCssColor("#abc")).toEqual({ r: 170, g: 187, b: 204, a: 1 });
    expect(parseFastCssColor("#112233")).toEqual({ r: 17, g: 34, b: 51, a: 1 });
    expect(parseFastCssColor("#11223380")?.a).toBeCloseTo(128 / 255, 6);
    expect(parseFastCssColor("rgb(10, 20, 30)")).toEqual({ r: 10, g: 20, b: 30, a: 1 });
    expect(parseFastCssColor("rgba(10, 20, 30, 0.25)")).toEqual({ r: 10, g: 20, b: 30, a: 0.25 });
    expect(parseFastCssColor("rgba(10, 20, 30, .5)")).toEqual({ r: 10, g: 20, b: 30, a: 0.5 });
    expect(parseFastCssColor("rebeccapurple")).toBeUndefined();
    expect(parseFastCssColor("rgb(10.5, 20, 30)")).toBeUndefined();
    expect(parseFastCssColor("rgb(10., 20, 30)")).toBeUndefined();
    expect(parseFastCssColor("rgba(10, 20, 30, 1.)")).toBeUndefined();

    // parseStrictCssColor falls through to canvas sentinel and rejects trailing-dot colors
    let sentinel = "#010203";
    const fakeDoc = {
      createElement: () => ({
        getContext: () => ({
          set fillStyle(val: string) {
            if (val.startsWith("#")) sentinel = val;
          },
          get fillStyle() {
            return sentinel;
          },
        }),
      }),
    } as unknown as Document;
    expect(() => parseStrictCssColor(fakeDoc, "rgb(10., 20, 30)")).toThrowError(
      expect.objectContaining({ code: "InvalidDocument" }),
    );
    expect(() => parseStrictCssColor(fakeDoc, "rgba(10, 20, 30, 1.)")).toThrowError(
      expect.objectContaining({ code: "InvalidDocument" }),
    );
  });

  it("handles raw unitless getComputedStyle().lineHeight strings without computedStyleMap", () => {
    const doc = new FakeDocument();
    const p = doc.createElement("p");
    p.style.fontSize = "16px";
    p.style.lineHeight = "1.5";
    expect(detectUnitlessLineHeight(p as unknown as HTMLElement, doc.defaultView as unknown as Window)).toBe(1.5);
  });

  it.each([
    ["child", "inline"],
    ["sibling", "inline"],
    ["child", "stylesheet"],
    ["sibling", "stylesheet"],
  ])("keeps %s floats from %s styles sequential while batching positioned markers and inline objects", (floatPlacement, floatSource) => {
    const doc = new FakeDocument((element, css) => {
      if (floatSource === "stylesheet" && element.classList.contains("test-float")) css.setProperty("float", "left");
      return css;
    });
    const style = doc.createElement("style");
    style.textContent = ".sdk-number-marker { position: absolute; left: 0; }" +
      (floatSource === "stylesheet" ? ".test-float { float: left; }" : "");
    doc.head.append(style);
    const events: string[] = [];
    const origCreateRange = doc.createRange.bind(doc);
    doc.createRange = () => {
      const base = origCreateRange() as unknown as Record<string, unknown>;
      let currentOwner: FakeElement | null = null;
      let startOffset = 0;
      let currentNode: FakeNode | null = null;
      const lineRect = () => {
        const isSecondLine =
          currentOwner?.localName === "span" ||
          (currentNode instanceof FakeText && (currentNode.data === "。" || startOffset >= 2));
        return isSecondLine
          ? { left: 0, right: 20, top: 20, bottom: 40, width: 20, height: 20, x: 0, y: 20, toJSON: () => ({}) }
          : { left: 0, right: 100, top: 0, bottom: 20, width: 100, height: 20, x: 0, y: 0, toJSON: () => ({}) };
      };
      return {
        ...base,
        setStart(node: FakeNode, offset: number) {
          (base.setStart as (n: FakeNode, o: number) => void)(node, offset);
          currentNode = node;
          startOffset = offset;
          currentOwner = node instanceof FakeElement ? node : node.parentElement;
        },
        setEnd(node: FakeNode, offset: number) {
          (base.setEnd as (n: FakeNode, o: number) => void)(node, offset);
        },
        getBoundingClientRect() {
          const p = currentOwner?.closest("p");
          if (p) events.push(`${p.dataset.nodeId}:read`);
          return lineRect();
        },
        getClientRects() {
          const p = currentOwner?.closest("p");
          if (p) events.push(`${p.dataset.nodeId}:read`);
          return [lineRect()];
        },
      } as unknown as Range;
    };

    const root = doc.createElement("div");
    doc.body.append(root);

    // A real float couples every paragraph in its BFC, whether it is a child or sibling.
    const bfcWithFloat = doc.createElement("section");
    bfcWithFloat.style.display = "flow-root";
    const p0 = doc.createElement("p");
    p0.dataset.nodeId = "float-p0";
    p0.style.fontSize = "12px";
    p0.style.textAlign = "justify";
    const obj = doc.createElement("span");
    obj.setAttribute("data-sdk-word-object", "obj-1");
    obj.className = "test-float";
    if (floatSource === "inline") obj.setAttribute("style", "float:left");
    if (floatPlacement === "child") p0.append(obj);
    else bfcWithFloat.append(obj);
    p0.append(doc.createTextNode("中文字。"));
    const wrapP = (id: string) => {
      const p = doc.createElement("p");
      p.dataset.nodeId = id;
      p.style.fontSize = "12px";
      p.style.textAlign = "justify";
      const origSet = p.style.setProperty.bind(p.style);
      p.style.setProperty = (k: string, v: string, pri?: string) => {
        if (k === "text-align" && v === "start" && pri === "important") events.push(`${id}:write`);
        origSet(k, v, pri);
      };
      p.append(doc.createTextNode("中文字。"));
      return p;
    };
    const origSetP0 = p0.style.setProperty.bind(p0.style);
    p0.style.setProperty = (k: string, v: string, pri?: string) => {
      if (k === "text-align" && v === "start" && pri === "important") events.push("float-p0:write");
      origSetP0(k, v, pri);
    };
    bfcWithFloat.append(p0, wrapP("float-p1"), wrapP("float-p2"), wrapP("float-p3"), wrapP("float-p4"));

    // Positioned list markers and non-floating inline drawings allow batching.
    const bfcClean = doc.createElement("section");
    bfcClean.style.display = "flow-root";
    for (let i = 0; i < 4; i++) {
      const p = wrapP(`clean-p${i}`);
      const marker = doc.createElement("span");
      marker.className = "sdk-number-marker";
      marker.setAttribute("style", "position:absolute;left:0");
      const inline = doc.createElement("span");
      inline.setAttribute("data-sdk-word-object", `inline-${i}`);
      inline.setAttribute("style", "position:relative;display:inline-block");
      p.prepend(marker, inline);
      bfcClean.append(p);
    }

    root.append(bfcWithFloat, bfcClean);

    const layout = wordPunctuationLayout(
      doc as unknown as Document,
      { typography: { characterSpacingControl: "compressPunctuation" } } as unknown as Parameters<typeof wordPunctuationLayout>[1],
      new Set(),
      DEFAULT_RENDER_LIMITS,
      true,
    );
    layout.measure(root as unknown as HTMLElement, false);

    // Clean BFC paragraphs batched together: all text-align writes fire in one wave with zero interleaved reads
    const cleanEvents = events.filter((e) => e.startsWith("clean-"));
    const firstCleanWrite = cleanEvents.findIndex((e) => e.endsWith(":write"));
    const lastCleanWrite = cleanEvents.reduce((acc, e, idx) => (e.endsWith(":write") ? idx : acc), -1);
    expect(firstCleanWrite).toBeGreaterThan(-1);
    expect(lastCleanWrite - firstCleanWrite).toBe(3);
    expect(cleanEvents.slice(firstCleanWrite, lastCleanWrite + 1).every((e) => e.endsWith(":write"))).toBe(true);
    expect(cleanEvents.slice(lastCleanWrite + 1).some((e) => e.endsWith(":read"))).toBe(true);

    // Float-coupled BFC paragraphs stayed sequential in strict document order (p0 write+read before p1 write+read, etc.)
    const floatEvents = events.filter((e) => e.startsWith("float-"));
    for (let i = 0; i < 4; i++) {
      const curLastRead = floatEvents.reduce((acc, e, idx) => (e === `float-p${i}:read` ? idx : acc), -1);
      const nextWrite = floatEvents.indexOf(`float-p${i + 1}:write`);
      expect(curLastRead).toBeGreaterThan(-1);
      expect(nextWrite).toBeGreaterThan(curLastRead);
    }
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
