import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { ContentDocumentMetadata, ContentDocumentModel } from "@doffi/core";
import { DEFAULT_RENDER_LIMITS } from "../src/contracts.js";
import type { RenderedPage } from "../src/contracts.js";
import { PageVirtualizer, pageWindow } from "../src/page-virtualizer.js";
import { mapNodePages, paginate } from "../src/pagination.js";
import { pageFlow } from "../src/flow.js";
import { PreviewSource } from "../src/source-index.js";
import { layoutFields } from "../src/fields.js";

const setup = { unit: "pt" as const, width: 600, height: 800,
  margins: { top: 72, bottom: 72, left: 72, right: 72 } };
const pitch = 818;
const pixels = (pt: number) => pt / .75;
const box = (top: number, height: number, width = 100): DOMRect => ({
  x: 0, y: top, left: 0, right: width, top, bottom: top + height, height, width,
  toJSON: () => ({}),
});
function pages(count: number): RenderedPage[] {
  return Array.from({ length: count }, (_, index) => ({
    pageId: `page-${index + 1}`, index, sectionId: "section", number: index + 1,
    label: String(index + 1), rect: { x: 0, y: index * pitch, width: 600, height: 800 },
    setup, blank: false,
  }));
}

beforeEach(() => vi.stubGlobal("DOMRect", class {
  constructor(x: number, y: number, width: number, height: number) {
    Object.assign(this, box(y, height, width), { x, left: x, right: x + width });
  }
}));
afterEach(() => vi.unstubAllGlobals());

describe("decorative page windows", () => {
  it("keeps twelve pages eager and starts larger documents with pages 0 through 8", () => {
    expect(pageWindow(12, 10, 11)).toEqual({ start: 0, end: 11 });
    expect(pageWindow(13)).toEqual({ start: 0, end: 8 });
    expect(pageWindow(600, 100, 104)).toEqual({ start: 96, end: 108 });
    expect(pageWindow(60, 58, 59)).toEqual({ start: 54, end: 59 });
  });

  it.each([60, 600])("mounts overscan and evicts distant chrome across %i pages", count => {
    const attached = new Set<number>(), created = new Map<number, number>();
    const afterMount = vi.fn();
    const virtualizer = new PageVirtualizer(pages(count), index => {
      created.set(index, (created.get(index) ?? 0) + 1);
      return { attach: () => { attached.add(index); }, detach: () => { attached.delete(index); } };
    }, afterMount);
    virtualizer.syncViewport();
    expect([...attached]).toEqual(Array.from({ length: 9 }, (_, i) => i));
    expect(created.size).toBe(9);
    virtualizer.syncViewport(20 * pitch + 80, 23 * pitch + 100);
    expect([...attached]).toEqual(Array.from({ length: 12 }, (_, i) => i + 16));
    expect(attached.has(0)).toBe(false);
    virtualizer.syncViewport();
    expect([...attached]).toEqual(Array.from({ length: 9 }, (_, i) => i));
    expect(created.get(0)).toBe(1);
    expect(afterMount).toHaveBeenCalledTimes(2);
    virtualizer.dispose();
    expect(attached.size).toBe(0);
  });

  it("materializes every page synchronously and resumes a bounded viewport without recreating chrome", () => {
    const attached = new Set<number>(), create = vi.fn((index: number) => ({
      attach: () => { attached.add(index); }, detach: () => { attached.delete(index); },
    }));
    const virtualizer = new PageVirtualizer(pages(60), create);
    virtualizer.syncViewport();
    virtualizer.materializeAll();
    expect(attached.size).toBe(60);
    virtualizer.materializeAll();
    expect(create).toHaveBeenCalledTimes(60);
    virtualizer.syncViewport(40 * pitch, 42 * pitch);
    expect(attached.size).toBe(10);
    expect(Math.min(...attached)).toBe(36);
    expect(Math.max(...attached)).toBe(45);
    expect(create).toHaveBeenCalledTimes(60);
  });

  it("uses actual page bands for mixed section sizes, blank pages and gutters", () => {
    const geometry = pages(60);
    geometry[1] = { ...geometry[1]!, blank: true };
    geometry[2] = { ...geometry[2]!, rect: { ...geometry[2]!.rect, height: 400 } };
    for (let i = 3; i < geometry.length; i++)
      geometry[i] = { ...geometry[i]!, rect: { ...geometry[i]!.rect, y: geometry[i]!.rect.y - 400 } };
    const attached = new Set<number>();
    const virtualizer = new PageVirtualizer(geometry, index => ({
      attach: () => { attached.add(index); }, detach: () => { attached.delete(index); },
    }));
    virtualizer.syncViewport(geometry[20]!.rect.y + 10, geometry[21]!.rect.y + 10);
    expect([...attached]).toEqual(Array.from({ length: 10 }, (_, i) => i + 16));
    virtualizer.syncViewport(geometry.at(-1)!.rect.y + 900, geometry.at(-1)!.rect.y + 1200);
    expect([...attached]).toEqual([55, 56, 57, 58, 59]);
  });
});

// Geometry is deterministic: source paragraphs already occupy their measured
// page bands. Chrome uses real pagination, source indexing and DOM ownership.
class LayoutElement {
  readonly nodeType = 1;
  readonly dataset: Record<string, string> = {};
  readonly childNodes: (LayoutElement | LayoutText)[] = [];
  parentElement: LayoutElement | null = null;
  className = "";
  contentEditable = "inherit";
  private text = "";
  readonly attributes = new Map<string, string>();
  readonly style: CSSStyleDeclaration;
  rect: DOMRect | undefined;
  rects: DOMRect[] | undefined;
  readonly getClientRects = vi.fn(() => this.rects ?? [this.getBoundingClientRect()]);
  readonly classList = {
    contains: (name: string) => this.className.split(" ").includes(name),
    add: (name: string) => { this.className += " " + name; },
    remove: (name: string) => { this.className = this.className.split(" ").filter(c => c !== name).join(" "); },
  };
  constructor(readonly localName: string, readonly ownerDocument: LayoutDocument) {
    const values = new Map<string, string>();
    const key = (name: string) => name.replace(/[A-Z]/g, c => "-" + c.toLowerCase());
    this.style = new Proxy({
      getPropertyValue: (name: string) => values.get(name) ?? "",
      getPropertyPriority: () => "",
      setProperty: (name: string, value: string) => { values.set(name, value); },
      removeProperty: (name: string) => { values.delete(name); },
    }, {
      get(target, name: string) { return name in target ? target[name as keyof typeof target] : values.get(key(name)) ?? ""; },
      set(_target, name: string, value: string) {
        if (name === "cssText") {
          for (const rule of value.split(";")) {
            const colon = rule.indexOf(":");
            if (colon >= 0) values.set(rule.slice(0, colon).trim(), rule.slice(colon + 1).trim());
          }
        } else values.set(key(name), value);
        return true;
      },
    }) as unknown as CSSStyleDeclaration;
  }
  get tagName() { return this.localName.toUpperCase(); }
  get parentNode() { return this.parentElement; }
  get children(): LayoutElement[] { return this.childNodes.filter(n => n.nodeType === 1) as LayoutElement[]; }
  get textContent(): string { return this.text + this.childNodes.map(n => n.textContent).join(""); }
  set textContent(value: string) { this.text = value; this.childNodes.length = 0; }
  get isConnected(): boolean { return this === this.ownerDocument.documentElement || !!this.parentElement?.isConnected; }
  get nextElementSibling(): LayoutElement | null {
    const siblings = this.parentElement!.children;
    return siblings[siblings.indexOf(this) + 1] ?? null;
  }
  get scrollHeight() { return this.closest(".sdk-paper")?.dataset.pageId === "page-60" ? 100 : 20; }
  setAttribute(name: string, value: string) { this.attributes.set(name, value); }
  getAttribute(name: string): string | null {
    if (name.startsWith("data-")) {
      const key = name.slice(5).replace(/-([a-z])/g, (_, c: string) => c.toUpperCase());
      return this.dataset[key] ?? null;
    }
    return this.attributes.get(name) ?? null;
  }
  hasAttribute(name: string) { return this.getAttribute(name) !== null; }
  matches(selector: string): boolean {
    return selector.split(",").some(part => {
      const chunks = part.trim().split(/\s*>\s*/);
      const simple = chunks.pop()!;
      const attrs = [...simple.matchAll(/\[([^=\]]+)(?:="([^"]*)")?\]/g)];
      const classes = [...simple.matchAll(/\.([\w-]+)/g)];
      const tag = /^[\w-]+/.exec(simple)?.[0];
      return (!tag || this.localName === tag) &&
        attrs.every(([, name, value]) => value === undefined ? this.hasAttribute(name!) : this.getAttribute(name!) === value) &&
        classes.every(([, name]) => this.classList.contains(name!)) &&
        (chunks.length === 0 || !!this.parentElement?.matches(chunks.join(" > ")));
    });
  }
  querySelectorAll(selector: string): LayoutElement[] {
    return this.children.flatMap(child => [
      ...(child.matches(selector) ? [child] : []), ...child.querySelectorAll(selector),
    ]);
  }
  querySelector(selector: string) { return this.querySelectorAll(selector)[0] ?? null; }
  closest(selector: string): LayoutElement | null { return this.matches(selector) ? this : this.parentElement?.closest(selector) ?? null; }
  contains(node: LayoutElement | LayoutText | null): boolean {
    return !!node && (node === this || this.childNodes.some(child => child === node || child.nodeType === 1 && (child as LayoutElement).contains(node)));
  }
  append(...nodes: (LayoutElement | LayoutText)[]) {
    for (const node of nodes) { node.remove(); node.parentElement = this; this.childNodes.push(node); }
  }
  replaceChildren(...nodes: LayoutElement[]) { for (const node of [...this.childNodes]) node.remove(); this.append(...nodes); }
  before(node: LayoutElement) { this.parentElement!.insertBefore(node, this); }
  after(node: LayoutElement) {
    const parent = this.parentElement!;
    node.remove(); node.parentElement = parent;
    parent.childNodes.splice(parent.childNodes.indexOf(this) + 1, 0, node);
  }
  insertBefore(node: LayoutElement, before: LayoutElement | LayoutText | null) {
    node.remove(); node.parentElement = this;
    this.childNodes.splice(before ? this.childNodes.indexOf(before) : this.childNodes.length, 0, node);
  }
  remove() {
    if (this.parentElement) {
      this.parentElement.childNodes.splice(this.parentElement.childNodes.indexOf(this), 1);
      this.parentElement = null;
    }
  }
  cloneNode(deep = false): LayoutElement {
    const clone = new LayoutElement(this.localName, this.ownerDocument);
    Object.assign(clone.dataset, this.dataset);
    clone.className = this.className;
    clone.text = this.text;
    clone.rect = this.rect;
    if (deep) clone.append(...this.childNodes.map(n => n.cloneNode(true)));
    return clone;
  }
  getBoundingClientRect(): DOMRect {
    if (this.rect) return this.rect;
    if (this.classList.contains("sdk-page-flow")) return box(96, 100);
    return box(0, 100, 800);
  }
}
class LayoutText {
  readonly nodeType = 3;
  readonly childNodes: [] = [];
  parentElement: LayoutElement | null = null;
  constructor(readonly textContent: string) {}
  get nodeValue() { return this.textContent; }
  get isConnected() { return !!this.parentElement?.isConnected; }
  cloneNode(_deep = false) { return new LayoutText(this.textContent); }
  remove() {
    if (this.parentElement) {
      this.parentElement.childNodes.splice(this.parentElement.childNodes.indexOf(this), 1);
      this.parentElement = null;
    }
  }
}
class LayoutDocument {
  readonly documentElement = new LayoutElement("html", this);
  readonly head = new LayoutElement("head", this);
  readonly body = new LayoutElement("body", this);
  readonly reads = new Map<LayoutElement, number>();
  readonly defaultView = { getComputedStyle: (element: LayoutElement) => {
    this.reads.set(element, (this.reads.get(element) ?? 0) + 1);
    return new Proxy(element.style, { get(target, name: string) {
      const defaults: Record<string, string> = {
        display: element.localName === "span" ? "inline" : "block", visibility: "visible",
        breakInside: "auto", breakBefore: "auto", breakAfter: "auto", pageBreakInside: "auto",
        writingMode: "horizontal-tb", lineHeight: "20px", fontSize: "16px", cssFloat: "none",
        position: "static", textAlign: "start", fontVariantEastAsian: "normal",
      };
      return target[name as keyof CSSStyleDeclaration] || defaults[name] || "";
    } });
  } };
  constructor() { this.documentElement.append(this.head, this.body); }
  createElement(name: string) { return new LayoutElement(name, this); }
  querySelector(selector: string) { return this.documentElement.querySelector(selector); }
  querySelectorAll(selector: string) { return this.documentElement.querySelectorAll(selector); }
  getElementsByTagName(name: string) { return this.querySelectorAll(name); }
  createRange(): Range {
    let node: LayoutElement | LayoutText;
    return {
      selectNodeContents: (next: typeof node) => { node = next; },
      selectNode: (next: typeof node) => { node = next; },
      setStart: (next: typeof node) => { node = next; }, setEnd() {},
      getClientRects: () => (node.nodeType === 1 ? node as LayoutElement : node.parentElement!).getClientRects(),
    } as unknown as Range;
  }
  createTreeWalker(root: LayoutElement) {
    const text: LayoutText[] = [];
    const visit = (node: LayoutElement | LayoutText) => {
      if (node.nodeType === 3) text.push(node as LayoutText);
      else for (const child of (node as LayoutElement).childNodes) visit(child);
    };
    visit(root);
    let index = 0;
    return { nextNode: () => text[index++] ?? null };
  }
}

function fixture(count = 60, chrome = false) {
  const document = new LayoutDocument(), article = document.createElement("article"), root = document.createElement("div");
  article.dataset.officeKind = "document"; article.dataset.nodeId = "doc";
  root.dataset.nodeId = "main"; root.dataset.officeStory = "main";
  root.rect = box(0, pixels(count * pitch), 800);
  article.append(root); document.body.append(article);
  const paragraphs: LayoutElement[] = [];
  for (let i = 0; i < count; i++) {
    const paragraph = document.createElement("p"), run = document.createElement("span");
    paragraph.dataset.nodeId = `p-${i}`; run.dataset.nodeId = `run-${i}`;
    paragraph.rect = box(pixels(i * pitch + 80), 20);
    run.rect = box(paragraph.rect.top + 2, 15);
    run.append(new LayoutText("Text")); paragraph.append(run); root.append(paragraph); paragraphs.push(paragraph);
  }
  const header = document.createElement("div");
  header.dataset.nodeId = "header"; header.dataset.officeStory = "header";
  header.className = "sdk-auxiliary";
  if (chrome) { header.append(new LayoutText("Header")); article.append(header); }
  const metadata = {
    pageSetup: setup,
    sections: [{ sectionId: "section", rootNodeId: "main", ...(chrome ? {
      headers: { default: "header-story" }, lineNumbers: { restart: "continuous" },
      pageBorders: { zOrder: "front", top: { style: "single", color: "000000", width: 1 } },
    } : {}) }],
    word: { stories: [{ storyId: "main-story", rootNodeId: "main", kind: "main" },
      ...(chrome ? [{ storyId: "header-story", rootNodeId: "header", kind: "header" }] : [])],
      drawings: [], fields: [], styles: [], bookmarks: [], hyperlinks: [] },
  } as unknown as ContentDocumentMetadata;
  const model = { snapshot: () => ({ metadata }) } as unknown as ContentDocumentModel;
  const source = new PreviewSource(document as unknown as Document, model);
  return { document, root, paragraphs, source, metadata, header };
}

describe("pagination chrome integration", () => {
  it.each([12, 60])("retains the source DOM and exact geometry while virtualizing %i pages", count => {
    vi.stubGlobal("CSS", { escape: (value: string) => value });
    const { document, source, root, paragraphs, metadata } = fixture(count, true);
    const sourceNodes = [...root.querySelectorAll("[data-node-id]")];
    const pagination = paginate(document as unknown as Document, source, metadata,
      { ...DEFAULT_RENDER_LIMITS, maxPages: 600 });
    const measured = pagination.measure();
    expect(measured).toEqual(pages(count).map(page => ({
      ...page, rect: { ...page.rect, y: expect.closeTo(page.rect.y, 8) },
    })));
    expect(document.querySelectorAll(".sdk-paper")).toHaveLength(count <= 12 ? count : 9);
    const paper = document.querySelector(".sdk-paper")!;
    expect(document.querySelectorAll("[data-sdk-page-border]")).toHaveLength(count <= 12 ? count : 9);
    const bottom = pagination.contentBottom(count - 1);
    pagination.materializeAll();
    expect(document.querySelectorAll(".sdk-paper")).toHaveLength(count);
    expect(document.querySelectorAll(".sdk-page-story")).toHaveLength(count);
    expect(document.querySelectorAll(".sdk-line-number").map(n => n.textContent)).toEqual(
      Array.from({ length: count }, (_, i) => String(i + 1)),
    );
    pagination.syncViewport(40 * pitch, 42 * pitch);
    expect(document.querySelectorAll(".sdk-paper")).toHaveLength(count <= 12 ? count : 10);
    expect(pagination.contentBottom(count - 1)).toBe(bottom);
    expect(root.querySelectorAll("[data-node-id]")).toEqual(sourceNodes);
    expect(paragraphs.every(p => p.closest(".sdk-page-flow") !== null)).toBe(true);
    pagination.syncViewport();
    expect(document.querySelector(".sdk-paper")).toBe(paper);
    if (count > 12) {
      expect(pagination.storyDiagnostics()).toEqual([]);
      expect(document.querySelectorAll(".sdk-page-story")).toHaveLength(9);
      pagination.syncViewport(59 * pitch, 60 * pitch);
      expect(pagination.storyDiagnostics()).toEqual([expect.objectContaining({ code: "ContentOverflow", nodeId: "header" })]);
      expect(document.querySelectorAll(".sdk-page-story")).toHaveLength(5);
    }
    pagination.dispose();
    expect(document.querySelectorAll(".sdk-paper")).toHaveLength(0);
  });

  it.each([60, 600])("keeps offscreen pages detached during repeated interactive measurement of %i pages", count => {
    vi.stubGlobal("CSS", { escape: (value: string) => value });
    const { document, source, metadata } = fixture(count, true);
    const eager = vi.spyOn(PageVirtualizer.prototype, "materializeAll");
    const pagination = paginate(document as unknown as Document, source, metadata,
      { ...DEFAULT_RENDER_LIMITS, maxPages: 1024, maxNodes: 300_000 });
    expect(pagination.hasStories).toBe(true);
    expect(pagination.hasStoryFloats).toBe(false);
    for (let pass = 0; pass < 2; pass++) {
      expect(pagination.measure()).toHaveLength(count);
      pagination.storyDiagnostics();
      expect(document.querySelectorAll(".sdk-paper")).toHaveLength(9);
    }
    expect(eager).not.toHaveBeenCalled();
    eager.mockRestore();
    pagination.dispose();
  });

  it("evaluates repeated PAGE fields when scrolling to newly materialized stories", () => {
    vi.stubGlobal("CSS", { escape: (value: string) => value });
    const { document, source, metadata, header } = fixture(60, true);
    const paragraph = document.createElement("p"), field = document.createElement("span");
    paragraph.dataset.nodeId = "header-paragraph";
    field.dataset.nodeId = "header-page-field";
    paragraph.append(field); header.replaceChildren(paragraph);
    metadata.word!.fields.push({ nodeId: "header-page-field", instruction: " PAGE ", resultState: "cached" });
    source.reindex();
    const fields = layoutFields(document as unknown as Document, source, metadata.word, metadata);
    const repeat = vi.spyOn(fields, "repeat");
    const pagination = paginate(document as unknown as Document, source, metadata,
      DEFAULT_RENDER_LIMITS, undefined, undefined, undefined, pages => fields.repeat(pages));
    const current = pagination.measure();
    fields.evaluate(current, pagination.nodePages(current));
    expect(document.querySelector('.sdk-paper[data-page-id="page-1"]')!
      .querySelector(".sdk-field-display")!.textContent).toBe("1");
    repeat.mockClear();
    pagination.syncViewport(40 * pitch, 42 * pitch);
    expect(repeat).toHaveBeenCalledOnce();
    expect(document.querySelector('.sdk-paper[data-page-id="page-41"]')!
      .querySelector(".sdk-field-display")!.textContent).toBe("41");
    expect(document.querySelectorAll(".sdk-paper")).toHaveLength(10);
    pagination.dispose();
  });
});

describe("block-first source page pruning", () => {
  it("matches per-node mapping and avoids inline rect reads in single-page paragraphs", () => {
    const { source, paragraphs } = fixture(60);
    const ids = [...source.elements.keys()], current = pages(60);
    const eager = vi.spyOn(source, "singlePageElements").mockReturnValue({ pageIds: new Map(), rectangles: new Map() });
    const expected = mapNodePages(source, ids, current, new Set());
    eager.mockRestore();
    for (const p of paragraphs) p.children[0]!.getClientRects.mockClear();
    expect(mapNodePages(source, ids, current, new Set())).toEqual(expected);
    expect(paragraphs.every(p => p.children[0]!.getClientRects.mock.calls.length === 0)).toBe(true);
  });

  it("falls back for multi-page blocks, drawings, blank pages and band-edge contact", () => {
    const { source, paragraphs } = fixture(6), current = pages(6);
    const p0 = paragraphs[0]!, p1 = paragraphs[1]!, p2 = paragraphs[2]!;
    p0.rect = box(pixels(80), pixels(pitch + 50));
    p0.children[0]!.rects = [box(pixels(80), 15), box(pixels(pitch + 80), 15)];
    const drawing = p1.children[0]!;
    drawing.dataset.wordDrawing = "shape";
    drawing.rects = [box(pixels(pitch + 10), 15)];
    current[2] = { ...current[2]!, blank: true };
    p2.rect = box(pixels(2 * pitch + 80), 20);
    paragraphs[3]!.rect = box(pixels(3 * pitch + 72) + .1, 20);
    const eager = vi.spyOn(source, "singlePageElements").mockReturnValue({ pageIds: new Map(), rectangles: new Map() });
    const expected = mapNodePages(source, source.elements.keys(), current, new Set(["run-1"]));
    eager.mockRestore();
    const result = mapNodePages(source, source.elements.keys(), current, new Set(["run-1"]));
    expect(result).toEqual(expected);
    expect(result["p-0"]).toEqual(["page-1", "page-2"]);
    expect(result["run-1"]).toEqual(["page-2"]);
    expect(result["p-2"]).toEqual([]);
    expect(drawing.getClientRects.mock.calls.length).toBeGreaterThan(0);
    expect(paragraphs[3]!.children[0]!.getClientRects.mock.calls.length).toBeGreaterThan(0);
  });

  it("reuses pruned paragraph bounds when measuring a spanning cell ancestor", () => {
    const { document, source, root, paragraphs } = fixture(2);
    const cell = document.createElement("td"); cell.dataset.nodeId = "cell";
    cell.append(...paragraphs); root.append(cell); source.reindex();
    const current = pages(2), ids = source.elements.keys();
    const result = mapNodePages(source, ids, current, new Set());
    expect(result.cell).toEqual(["page-1", "page-2"]);
    expect(paragraphs.every(p => p.children[0]!.getClientRects.mock.calls.length === 0)).toBe(true);
  });

  it("prunes an entire contained table before measuring its rows and paragraphs", () => {
    const { document, source, root, paragraphs } = fixture(1);
    const table = document.createElement("table"), row = document.createElement("tr"), cell = document.createElement("td");
    table.dataset.nodeId = "table"; row.dataset.nodeId = "row"; cell.dataset.nodeId = "cell";
    table.rect = row.rect = cell.rect = paragraphs[0]!.rect;
    cell.append(...paragraphs); row.append(cell); table.append(row); root.append(table); source.reindex();
    const eager = vi.spyOn(source, "singlePageElements").mockReturnValue({ pageIds: new Map(), rectangles: new Map() });
    const expected = mapNodePages(source, source.elements.keys(), pages(1), new Set());
    eager.mockRestore();
    const rowBounds = vi.spyOn(row, "getBoundingClientRect"), paragraphBounds = vi.spyOn(paragraphs[0]!, "getBoundingClientRect");
    paragraphs[0]!.children[0]!.getClientRects.mockClear();
    expect(mapNodePages(source, source.elements.keys(), pages(1), new Set())).toEqual(expected);
    expect(rowBounds).not.toHaveBeenCalled();
    expect(paragraphBounds).not.toHaveBeenCalled();
    expect(paragraphs[0]!.children[0]!.getClientRects).not.toHaveBeenCalled();
  });

  it("keeps repeated source instances on their independent rectangle path", () => {
    const { document, root, source, paragraphs } = fixture(2);
    const clone = paragraphs[0]!.cloneNode(true);
    clone.rect = box(pixels(pitch + 80), 20);
    clone.children[0]!.rect = box(pixels(pitch + 80), 15);
    root.append(clone); source.registerInstances(clone as unknown as HTMLElement);
    expect(mapNodePages(source, ["p-0", "run-0"], pages(2), new Set())["p-0"]).toEqual(["page-1", "page-2"]);
    expect(document.reads.size).toBeGreaterThan(0);
  });
});

it("reads each simple flow block's style once and skips inline range geometry", () => {
  const { document, paragraphs } = fixture(1), flow = document.createElement("div");
  flow.className = "sdk-page-flow"; document.body.append(flow); flow.append(paragraphs[0]!);
  const paginator = pageFlow(document as unknown as Document, flow as unknown as HTMLElement,
    pixels(656), pixels(pitch), DEFAULT_RENDER_LIMITS);
  const origin = vi.spyOn(flow, "getBoundingClientRect"), scans = vi.spyOn(paragraphs[0]!, "querySelector");
  paginator.layout(flow as unknown as HTMLElement);
  expect(document.reads.get(paragraphs[0]!)).toBe(1);
  expect(paragraphs[0]!.children[0]!.getClientRects).not.toHaveBeenCalled();
  expect(paginator.count).toBe(1);
  expect(origin).toHaveBeenCalledOnce();
  expect(scans.mock.calls.some(([selector]) => selector.includes("data-word-break=page"))).toBe(false);
  paginator.reset();
  origin.mockClear();
  flow.rect = box(196, 100);
  paragraphs[0]!.rect = box(206, 20);
  paginator.layout(flow as unknown as HTMLElement);
  expect(origin).toHaveBeenCalledOnce();
  expect(paginator.pageAt(paragraphs[0]! as unknown as HTMLElement)).toBe(0);
});
