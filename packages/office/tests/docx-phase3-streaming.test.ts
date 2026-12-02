import { describe, expect, test, vi } from "vitest";
import { strFromU8 } from "fflate";
import { parseFragment } from "parse5";
import type { DefaultTreeAdapterTypes as HtmlTree } from "parse5";
import {
  DEFAULT_DOCUMENT_READ_LIMITS,
  DocumentError,
  SourceStyleResolver,
  openDocument,
} from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";
import { exportDocx, importDocx } from "@doffi/office";
import {
  cellProperties,
  paragraphProperties,
  rowHeightProperties,
  rowProperties,
  runProperties,
} from "../src/export/properties.js";
import { element, parseSource } from "../src/export/source.js";
import type { SourceNode } from "../src/export/source.js";
import { measureXmlChunk, orderedProperties } from "../src/export/xml.js";
import { escapeHtml } from "../src/ooxml/html-utils.js";
import { body, mutateDocx, wordNamespace } from "./regression-fixtures.js";

// Observe the importer-to-core boundary before core normalizes the HTML.
const captured = vi.hoisted(() => ({ html: "" }));
vi.mock("@doffi/core", async (importOriginal) => {
  const core = await importOriginal<typeof import("@doffi/core")>();
  return {
    ...core,
    openDocument: (...args: Parameters<typeof core.openDocument>) => {
      if (!captured.html && args[0] instanceof Map) {
        const bytes = args[0].get("content.html");
        if (bytes) captured.html = new TextDecoder().decode(bytes);
      }
      return core.openDocument(...args);
    },
  };
});

function streamingFixture(): Uint8Array {
  const paragraph = (text: string) =>
    '<w:p><w:pPr><w:jc w:val="center"/><w:ind w:left="400"/></w:pPr>' +
    '<w:r><w:rPr><w:b/><w:color w:val="123456"/></w:rPr><w:t>' + text +
    "</w:t></w:r></w:p>";
  const table = (text: string, fill: string, height: number) =>
    '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4000"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    [0, 1].map((row) =>
      '<w:tr><w:trPr><w:trHeight w:val="' + height + '" w:hRule="atLeast"/>' +
      (row === 0 ? "<w:tblHeader/>" : "") + "</w:trPr>" +
      [0, 1].map((col) =>
        '<w:tc><w:tcPr><w:tcW w:type="dxa" w:w="2000"/><w:shd w:fill="' + fill +
        '"/><w:vAlign w:val="center"/></w:tcPr>' +
        paragraph(text + row + col) + paragraph("Repeated") + "</w:tc>",
      ).join("") + "</w:tr>",
    ).join("") + "</w:tbl>";
  return mutateDocx("03-images.docx", {
    "word/document.xml": (source) => {
      const image = source.match(/<w:r><w:drawing>[\s\S]*?<\/w:drawing><\/w:r>/)![0]
        .replace('descr="测试图片"', 'descr="A &amp; &lt; &gt; &quot;"');
      return body(source,
        '<w:p><w:bookmarkStart w:id="0" w:name="target"/>' +
        '<w:commentRangeStart w:id="0"/><w:r><w:t>A &amp; &lt; &gt; &quot;</w:t></w:r>' +
        '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
        '<w:hyperlink w:anchor="target"><w:r><w:rPr><w:b/><w:i/></w:rPr>' +
        '<w:t>Nested é中文😀</w:t><w:br/><w:t>After break</w:t></w:r></w:hyperlink>' +
        image + '<w:bookmarkEnd w:id="0"/></w:p>' +
        paragraph("Repeated") + paragraph("Repeated") +
        '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
        '<w:r><w:t>List item</w:t></w:r></w:p>' +
        table("First", "FFFF00", 300) + table("Second", "00FFFF", 420) +
        paragraph("Tail"),
      );
    },
    "word/comments.xml": () =>
      '<w:comments xmlns:w="' + wordNamespace + '">' +
      '<w:comment w:id="0" w:author="Reviewer" w:date="2026-01-01T08:00:00Z">' +
      '<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Review &amp; &lt; &gt; &quot;</w:t>' +
      "</w:r></w:p></w:comment></w:comments>",
    "word/_rels/document.xml.rels": (source) => source.replace("</Relationships>",
      '<Relationship Id="phase3Comments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'),
    "[Content_Types].xml": (source) => source.replace("</Types>",
      '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'),
  });
}

// Retain the old serializer as an independent reference for the entire HTML tree.
const legacyEscape = (text: string): string => text.replace(/&/g, "&amp;")
  .replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;")
  .replace(/\r/g, "&#13;");
function legacySerialize(node: HtmlTree.Node): string {
  if (node.nodeName === "#text" && "value" in node) return legacyEscape(node.value);
  if (!("childNodes" in node)) return "";
  // The HTML parser inserts tbody; it is not part of the importer's source tree.
  if (!("tagName" in node) || !node.sourceCodeLocation)
    return node.childNodes.map(legacySerialize).join("");
  return "<" + node.tagName + node.attrs
    .map(({ name, value }) => " " + name + '="' + legacyEscape(value) + '"').join("") + ">" +
    (["img", "br"].includes(node.tagName) ? "" : node.childNodes.map(legacySerialize).join("") +
      "</" + node.tagName + ">");
}

function observedCss(values: Record<string, string>, frozen: boolean) {
  let reads = 0;
  const css: Record<string, string> = {};
  for (const [key, value] of Object.entries(values))
    Object.defineProperty(css, key, { enumerable: true, get: () => { reads++; return value; } });
  return { css: frozen ? Object.freeze(css) : css, reads: () => reads };
}

describe("DOCX Phase 3 streaming serialization", () => {
  test("preserves exact legacy HTML escaping, attribute order, nested runs, voids, tables and lists", () => {
    captured.html = "";
    const files = importDocx(streamingFixture(), { documentId: "phase3", unsupportedContent: "reject" });
    const html = strFromU8(files.get("content.html")!);
    const tree = parseSource(html, DEFAULT_DOCUMENT_READ_LIMITS);
    const prefix = '<!doctype html><html><head><meta charset="utf-8">' +
      '<link rel="stylesheet" href="styles.css"></head><body>';
    const suffix = "</body></html>";
    const fragment = parseFragment(captured.html.slice(prefix.length, -suffix.length),
      { sourceCodeLocationInfo: true });
    expect(captured.html).toBe(prefix + legacySerialize(fragment) + suffix);
    expect(captured.html).toContain('A &amp; &lt; &gt; &quot;</span>');
    expect(captured.html).toContain('<img data-node-id="n19" data-word-drawing="image" ' +
      'src="assets/image-1.png" alt="A &amp; &lt; &gt; &quot;" style="">');
    expect(captured.html).toContain('<span data-node-id="n13" ' +
      'style="font-weight:bold;font-style:italic" class="word-default-run" data-word-run="true">');
    expect(html).toContain('A &amp; &lt; &gt; "</span>');
    expect(tree.elements.filter((node) => node.tag === "table")).toHaveLength(2);
    expect(tree.elements.some((node) => node.attrs["data-word-numbering"])).toBe(true);
    expect(tree.elements.some((node) => node.tag === "span" && node.parent?.tag === "span")).toBe(true);
    expect(html).toMatch(/<br\b[^>]*>/);
    expect(html).toMatch(/<img\b[^>]*>/);
    expect(html).not.toMatch(/<\/(?:br|img)>/);
    for (const text of ["Plain é中文😀", '& < > "\r', "&&<<>>\"\""])
      expect(escapeHtml(text)).toBe(legacyEscape(text));
  });

  test.each([
    ["", 0, 0],
    ["ASCII", 5, 0],
    ["éñ", 4, 0],
    ["中文", 6, 0],
    ["😀𠀀", 8, 0],
    ["Aé中😀", 10, 0],
    ["\ud800x\udc00", 7, 0],
    ["<w:p>é中😀<w:r/></w:p>", 26, 2],
    ['<?xml version="1.0"?><!--x--><!DOCTYPE x><w:p><w:r/></w:p><', 59, 3],
    ["< <\n<", 5, 3],
  ])("measures UTF-8 and opening elements for %j", (source, bytes, nodes) => {
    expect(measureXmlChunk(source)).toEqual({ bytes, nodes });
    expect(bytes).toBe(new TextEncoder().encode(source).length);
    expect(nodes).toBe((source.match(/<(?![!?/])/g) ?? []).length);
  });

  test("orders multiple properties and validates empty, singleton and balanced properties", () => {
    for (const source of ["", " \n", "<w:b/>", '<w:b w:val="1"></w:b>',
      '<w14:glow w14:rad="20"/>'])
      expect(orderedProperties("rPr", source)).toBe(source);
    const nested = '<w:tabs><w:tab w:val="left" w:pos="40"/></w:tabs>';
    expect(orderedProperties("pPr", nested)).toBe(nested);
    expect(orderedProperties("rPr", '<w:color w:val="123456"/><w:i/><w:b/>'))
      .toBe('<w:b/><w:i/><w:color w:val="123456"/>');
    expect(orderedProperties("pPr", '<w:jc w:val="center"/>' + nested + "<w:keepNext/>"))
      .toBe('<w:keepNext/>' + nested + '<w:jc w:val="center"/>');
    for (const source of ["<w:invalid/>", "<x:b/>", "<w:b>", "</w:b>", "<w:b",
      "<w:b></w:i>", "<w:b/><w:invalid/>", "<w:b></w:b></w:b>"])
      expect(() => orderedProperties("rPr", source)).toThrow(DocumentError);
  });
});

describe("frozen CSS property caches", () => {
  const builders = [
    ["run", runProperties, { "font-weight": "bold" }, '<w:b w:val="1"/>'],
    ["paragraph", paragraphProperties, { "text-align": "center" }, '<w:jc w:val="center"/>'],
    ["cell", cellProperties, { "vertical-align": "middle" }, '<w:vAlign w:val="center"/>'],
    ["row", rowProperties, { height: "12pt" }, '<w:trHeight w:val="240" w:hRule="atLeast"/>'],
    ["row height", rowHeightProperties, { height: "12pt" }, '<w:trHeight w:val="240" w:hRule="atLeast"/>'],
  ] as const;

  test.each(builders)("%s reuses frozen inputs and leaves mutable inputs uncached", (_name, build, css, expected) => {
    const frozen = observedCss(css, true);
    expect(build(frozen.css)).toBe(expected);
    const firstReads = frozen.reads();
    expect(firstReads).toBeGreaterThan(0);
    for (let i = 0; i < 3; i++) expect(build(frozen.css)).toBe(expected);
    expect(frozen.reads()).toBe(firstReads);
    const mutable = observedCss(css, false);
    expect(build(mutable.css)).toBe(expected);
    const mutableReads = mutable.reads();
    expect(build(mutable.css)).toBe(expected);
    expect(mutable.reads()).toBeGreaterThan(mutableReads);
    expect(build(Object.freeze({}))).toBe("");
    expect(build(Object.freeze({ ...css }))).toBe(expected);
  });

  test("keys runs by inherited identity, style mode and every font role", () => {
    const css = Object.freeze({ "font-family": '"A & B"', "font-weight": "bold" });
    const normal = Object.freeze({ "font-weight": "normal" });
    const bold = Object.freeze({ "font-weight": "bold" });
    for (const inherited of [normal, bold])
      for (const style of [false, true])
        for (const role of [undefined, "ascii", "hAnsi", "eastAsia", "cs"]) {
          const expected = runProperties({ ...css }, { ...inherited }, style, role);
          expect(runProperties(css, inherited, style, role)).toBe(expected);
          expect(runProperties(css, inherited, style, role)).toBe(expected);
          if (role) expect(expected).toContain('<w:rFonts w:' + role + '="A &amp; B"/>');
        }
    expect(runProperties(css, bold, true, "ascii")).not.toContain("<w:b");
    expect(runProperties(css, normal, true, "ascii")).toContain('<w:b w:val="1"/>');
    expect(runProperties(css, bold, false, "ascii")).toContain('<w:b w:val="1"/>');
    const mutableInherited = { "font-weight": "normal" };
    expect(runProperties(css, mutableInherited, true)).toContain("<w:b");
    mutableInherited["font-weight"] = "bold";
    expect(runProperties(css, mutableInherited, true)).not.toContain("<w:b");
    const mutable = { "font-weight": "bold" };
    expect(runProperties(mutable, normal)).toBe('<w:b w:val="1"/>');
    mutable["font-weight"] = "normal";
    expect(runProperties(mutable, normal)).toBe('<w:b w:val="0"/>');
  });

  test("keeps widths, cell styles and row styles separate and observes subsequent mutations", () => {
    const paragraph = Object.freeze({ "margin-left": "10%" });
    for (const width of [200, 400, 200, 468])
      expect(paragraphProperties(paragraph, width))
        .toBe('<w:ind w:left="' + width * 2 + '"/>');
    const mutableParagraph = { "margin-left": "10%" };
    expect(paragraphProperties(mutableParagraph, 200)).toBe('<w:ind w:left="400"/>');
    mutableParagraph["margin-left"] = "20%";
    expect(paragraphProperties(mutableParagraph, 200)).toBe('<w:ind w:left="800"/>');
    for (const build of [cellProperties, rowProperties, rowHeightProperties]) {
      const first = { height: "12pt", "vertical-align": "middle" };
      const second = { height: "20pt", "vertical-align": "bottom" };
      const expectedFirst = build({ ...first });
      const expectedSecond = build({ ...second });
      expect(expectedFirst).not.toBe(expectedSecond);
      expect(build(Object.freeze({ ...first }))).toBe(expectedFirst);
      expect(build(Object.freeze({ ...second }))).toBe(expectedSecond);
      expect(build(first)).toBe(expectedFirst);
      Object.assign(first, second);
      expect(build(first)).toBe(expectedSecond);
    }
  });
});

function semantics(model: ContentDocumentModel) {
  const snapshot = model.snapshot();
  const tree = parseSource(snapshot.html, DEFAULT_DOCUMENT_READ_LIMITS);
  const resolver = new SourceStyleResolver(snapshot.styles.map((sheet) => sheet.css),
    DEFAULT_DOCUMENT_READ_LIMITS);
  const formatting = (node: SourceNode, keys: readonly string[]) => {
    const css = resolver.get(element(node) ? node : node.parent);
    return Object.fromEntries(keys.map((key) => [
      key,
      key === "margin-left" ? parseFloat(css[key]!) : css[key],
    ]));
  };
  const textStyleKeys = ["font-family", "font-size", "font-weight", "font-style", "color"];
  const textStyles = (node: SourceNode): unknown[] => element(node)
    ? node.children.flatMap(textStyles)
    : node.text.split("").map((character) => ({ character, ...formatting(node, textStyleKeys) }));
  return {
    text: snapshot.metadata.word!.stories.filter((story) => story.kind === "main")
      .map((story) => model.getNode(story.rootNodeId)!.text),
    textStyles: textStyles(tree.root),
    paragraphs: tree.elements.filter((node) => node.tag === "p").map((node) => ({
      text: model.getNode(node.attrs["data-node-id"]!)!.text,
      ...formatting(node, ["text-align", "margin-left"]),
    })),
    grids: snapshot.metadata.word!.tables.map((table) => table.grid),
    cells: tree.elements.filter((node) => node.tag === "td" || node.tag === "th").map((node) => ({
      text: model.getNode(node.attrs["data-node-id"]!)!.text,
      ...formatting(node, ["width", "background-color", "vertical-align"]),
    })),
    rows: tree.elements.filter((node) => node.tag === "tr").map((node) =>
      formatting(node, ["height", "--word-row-height-rule", "--word-row-repeat-header"])),
    comments: snapshot.annotations.map((annotation) => ({
      author: annotation.author,
      status: annotation.status,
      text: model.getNode(annotation.bodyNodeId!)!.text,
      quote: annotation.anchor.kind === "text-set"
        ? annotation.anchor.ranges.map((range) => range.quote).join("")
        : annotation.anchor.kind === "text" ? annotation.anchor.quote : undefined,
    })),
  };
}

test("round-trips repeated and distinct paragraph/table styles, text, images, lists and comments", () => {
  let source = openDocument(importDocx(streamingFixture(), {
    documentId: "phase3-roundtrip", unsupportedContent: "reject",
  }), { kind: "document" });
  const expected = semantics(source);
  expect(expected.grids).toHaveLength(2);
  expect(expected.cells).toHaveLength(8);
  expect(expected.comments).toHaveLength(1);
  expect(expected.comments[0]!.quote).toBe('A & < > "');
  for (let i = 0; i < 2; i++) {
    const exported = exportDocx(source);
    expect(exported.report.unexportedAnnotations).toEqual([]);
    source = openDocument(importDocx(exported.bytes, {
      documentId: "phase3-roundtrip", unsupportedContent: "reject",
    }), { kind: "document" });
    expect(semantics(source)).toEqual(expected);
    expect(source.snapshot().manifest.assets).toHaveLength(1);
  }
});
