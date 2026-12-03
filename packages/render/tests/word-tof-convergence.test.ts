import { describe, expect, it } from "vitest";
import type { WordMetadata } from "@doffi/core";
import type { RenderedPage } from "../src/contracts.js";
import { layoutFields } from "../src/fields.js";
import type { PreviewSource } from "../src/source-index.js";

// Field projection needs text ownership and selectors; page geometry is fixed.
class FieldText {
  readonly nodeType = 3;
  readonly childNodes = [];
  parentElement: FieldElement | null = null;
  constructor(readonly nodeValue: string) {}
  get textContent() { return this.nodeValue; }
}
class FieldElement {
  readonly nodeType = 1;
  readonly dataset: Record<string, string> = {};
  readonly style = { fontFamily: "", setProperty() {} };
  readonly childNodes: (FieldElement | FieldText)[] = [];
  parentElement: FieldElement | null = null;
  className = "";
  contentEditable = "inherit";
  constructor(readonly localName: string) {}
  get textContent(): string { return this.childNodes.map(node => node.textContent).join(""); }
  set textContent(value: string) { this.replaceChildren(new FieldText(value)); }
  append(...nodes: (FieldElement | FieldText)[]) {
    for (const node of nodes) {
      if (node.parentElement)
        node.parentElement.childNodes.splice(node.parentElement.childNodes.indexOf(node), 1);
      node.parentElement = this;
      this.childNodes.push(node);
    }
  }
  replaceChildren(...nodes: (FieldElement | FieldText)[]) {
    for (const node of this.childNodes) node.parentElement = null;
    this.childNodes.length = 0;
    this.append(...nodes);
  }
  setAttribute(_name: string, _value: string) {}
  replaceChild(next: FieldElement | FieldText, old: FieldElement | FieldText) {
    const index = this.childNodes.indexOf(old);
    old.parentElement = null;
    next.parentElement = this;
    this.childNodes[index] = next;
  }
  removeChild(node: FieldElement | FieldText) {
    this.childNodes.splice(this.childNodes.indexOf(node), 1);
    node.parentElement = null;
  }
  remove() { this.parentElement?.removeChild(this); }
  matches(selector: string): boolean {
    return selector.split(",").some(part => {
      const tag = /^[a-z][a-z0-9]*/.exec(part)?.[0];
      const attrs = [...part.matchAll(/\[data-([^=\]]+)(?:="([^"]*)")?\]/g)];
      const classes = [...part.matchAll(/\.([\w-]+)/g)];
      return (!tag || tag === this.localName) && attrs.every(([, attr, value]) => {
        const key = attr!.replace(/-([a-z])/g, (_, ch: string) => ch.toUpperCase());
        return value === undefined ? this.dataset[key] !== undefined : this.dataset[key] === value;
      }) && classes.every(([, name]) => this.className.split(" ").includes(name!));
    });
  }
  querySelectorAll(selector: string): FieldElement[] {
    return this.childNodes.flatMap(node => node instanceof FieldElement
      ? [...(node.matches(selector) ? [node] : []), ...node.querySelectorAll(selector)] : []);
  }
  querySelector(selector: string) { return this.querySelectorAll(selector)[0] ?? null; }
  closest() { return null; }
}

const pages: RenderedPage[] = [{
  pageId: "page-1", index: 0, sectionId: "section", number: 1, label: "1", blank: false,
  rect: { x: 0, y: 0, width: 600, height: 800 },
  setup: { unit: "pt", width: 600, height: 800, margins: { top: 72, bottom: 72, left: 72, right: 72 } },
}];

function fixture(tag: string) {
  const root = new FieldElement("div"), paragraph = new FieldElement(tag);
  paragraph.dataset.nodeId = "paragraph";
  root.append(paragraph);
  const definitions: WordMetadata["fields"] = [];
  const field = (id: string, instruction: string, cached: string) => {
    const host = new FieldElement("span"), result = new FieldElement("span");
    host.dataset.nodeId = id;
    result.dataset.nodeId = id + "-result";
    result.dataset.wordFieldResult = id;
    result.textContent = cached;
    host.append(result); paragraph.append(host);
    definitions.push({ nodeId: id, instruction, resultState: "cached", resultNodeIds: [id + "-result"] });
  };
  const layout = () => {
    const elements = new Map([root, ...root.querySelectorAll("[data-node-id]")]
      .map((element, index) => [element.dataset.nodeId, { element, from: index, to: index + 1 }]));
    const source = { root, elements, setFieldView() {} } as unknown as PreviewSource;
    const document = {
      defaultView: {},
      createElement: (name: string) => new FieldElement(name),
      // These fixtures contain no drawing text, papers or repeated table headers.
      querySelectorAll: () => [],
    } as unknown as Document;
    const word = { fields: definitions, styles: [], bookmarks: [], hyperlinks: [] } as unknown as WordMetadata;
    return layoutFields(document, source, word);
  };
  return { root, paragraph, field, layout };
}

describe("TOF and TOC source text convergence", () => {
  it.each(["TOF \\c 表", "TOC \\c 表"])("converges in two passes for SEQ and %s in the same caption", instruction => {
    const { paragraph, field, layout } = fixture("p");
    paragraph.append(new FieldText("表 "));
    field("seq", "SEQ 表", "1");
    paragraph.append(new FieldText(" 销售额 "));
    field("tof", instruction, "旧表目录");
    field("toc", 'TOC \\o "1-3"', "旧目录");
    const fields = layout();
    const first = fields.evaluate(pages, { paragraph: ["page-1"] });
    expect(fields.changed).toBe(true);
    const second = fields.evaluate(pages, { paragraph: ["page-1"] });
    expect(fields.changed).toBe(false);
    expect(second).toEqual(first);
    expect(second.find(result => result.fieldNodeId === "tof")!.value).toBe("表 1 销售额\t1");
    expect(paragraph.querySelectorAll(".sdk-field-display").map(node => node.textContent))
      .toEqual(["1", "表 1 销售额\t1", ""]);
  });

  it("excludes every TOC/TOF identity and cached result from a heading containing its own TOC", () => {
    const { paragraph, field, layout } = fixture("h1");
    paragraph.append(new FieldText("第一章 概览 "));
    field("toc", 'TOC \\o "1-3"', "旧目录");
    field("tof", "TOF \\c 表", "旧表目录");
    // Result-only and derived containers can appear without the field host.
    for (const [attribute, id] of [
      ["sdkFieldNodeId", "tof"], ["wordFieldResult", "toc"],
    ]) {
      const result = new FieldElement("span");
      result.dataset[attribute!] = id!;
      result.textContent = "不应进入目录";
      paragraph.append(result);
    }
    const fields = layout();
    const first = fields.evaluate(pages, { paragraph: ["page-1"] });
    expect(fields.changed).toBe(true);
    const second = fields.evaluate(pages, { paragraph: ["page-1"] });
    expect(fields.changed).toBe(false);
    expect(second).toEqual(first);
    expect(second.find(result => result.fieldNodeId === "toc")!.value).toBe("第一章 概览\t1");
  });
});


describe("directory line projection", () => {
  it("keeps 662 TOC rows and label/script nodes when only page numbers change", () => {
    const { root, paragraph, field, layout } = fixture("p");
    for (let index = 0; index < 662; index++) {
      const heading = new FieldElement("h1");
      heading.dataset.nodeId = `heading-${index}`;
      heading.textContent = `第${index}章 目录标题😀`;
      root.append(heading);
    }
    field("toc", 'TOC \\o "1-3"', "目录");
    const fields = layout();
    const mapping = Object.fromEntries(Array.from({ length: 662 }, (_, index) => [`heading-${index}`, ["page-1"]]));
    fields.evaluate(pages, mapping);
    const rows = paragraph.querySelectorAll(".sdk-field-line");
    const labels = rows.map(row => row.querySelector(".sdk-field-line-label"));
    const scripts = labels.map(label => label!.childNodes[0]);
    const pageNodes = rows.map(row => row.querySelector(".sdk-field-line-page")!.childNodes[0]);
    (pageNodes[661] as FieldElement).style.fontFamily = "Resolved Native Face";
    expect(rows).toHaveLength(662);
    expect(fields.fontsChanged).toBe(true);
    const nextPages = [...pages, { ...pages[0]!, pageId: "page-2", index: 1, number: 2, label: "2" }];
    fields.evaluate(nextPages, { ...mapping, "heading-661": ["page-2"] });
    expect(fields.changed).toBe(true);
    expect(fields.fontsChanged).toBe(false);
    const after = paragraph.querySelectorAll(".sdk-field-line");
    after.forEach((row, index) => {
      expect(row).toBe(rows[index]);
      expect(row.querySelector(".sdk-field-line-label")).toBe(labels[index]);
      expect(labels[index]!.childNodes[0]).toBe(scripts[index]);
      expect(row.querySelector(".sdk-field-line-page")!.childNodes[0]).toBe(pageNodes[index]);
    });
    expect(after[661]!.querySelector(".sdk-field-line-page")!.textContent).toBe("2");
    expect((pageNodes[661] as FieldElement).style.fontFamily).toBe("Resolved Native Face");
    fields.evaluate(nextPages, { ...mapping, "heading-661": ["page-2"] });
    expect(fields.changed).toBe(false);
  });
});
