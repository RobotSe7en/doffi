import { checkTiming } from "../../performance/shared/timing-budget.js";
import { afterAll, beforeAll, describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { resolve } from "node:path";
import { build } from "vite";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";
import type { WordMetadata, WordDocumentMetadata, WordNodeView, WordKernelSession } from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx, readDocumentZip } from "@doffi/office";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { importDocx } from "../../../packages/office/src/docx-import.js";
import { formatWordDatePicture, evaluateWordTableFormulaFromNode } from "../../../packages/render/src/word-table-formulas.js";
import { applyWordFieldSwitches, evaluateIfOrCompare, evaluateSymbolField, formatNumericPicture, evaluateCitationField, evaluateBibliographyField, parseXeInstruction, formatIndexField, parseTaInstruction, formatToaField } from "../../../packages/render/src/word-fields-eval.js";
import { buildWordV3CitationOrder, evaluateWordV3FieldInstruction } from "../../../packages/render/src/word-v3/field-eval.js";
import * as render from "@doffi/render";
import { WordV3Fields } from "../../../packages/editor/src/word-v3/fields.js";
import { WordLayoutIndex } from "../../../packages/render/src/word-v3/layout-index.js";
import { wordV3NodePage } from "../../../packages/render/src/word-v3/page-projection.js";
import { createMacosWordBrowser } from "../macos-1to1/word-browser.js";
import { wordStoreData } from "../shared/word-browser-harness.mjs";
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const enc = new TextEncoder(), dec = new TextDecoder();
const escape = (text: string): string => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const run = (text: string): string => '<w:r><w:t xml:space="preserve">' + escape(text) + '</w:t></w:r>';
const paragraph = (text: string, properties = ""): string => '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>' + properties + '</w:pPr>' + run(text) + '</w:p>';
const simple = (instruction: string, result = "OLD-CACHE"): string => `<w:fldSimple w:instr="${escape(instruction)}">${run(result)}</w:fldSimple>`;
const begin = (instruction: string): string => '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText xml:space="preserve">' + escape(instruction) + '</w:instrText></w:r>';
const separate = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>', end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const complex = (instruction: string, result: string): string => begin(instruction) + separate + result + end;
const section = (headers = ""): string => '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="8400" w:h="7200"/><w:pgMar w:top="1000" w:right="720" w:bottom="1000" w:left="720" w:header="240" w:footer="240"/>' + headers + '</w:sectPr>';
function fixture(body: string, extras: Record<string, string> = {}): Uint8Array {
  const parts = new Map(readDocumentZip(new Uint8Array(readFileSync(new URL("../../../examples/docx/01-text-numbering.docx", import.meta.url)))));
  parts.set("word/document.xml", enc.encode(dec.decode(parts.get("word/document.xml")!).replace(/<w:body>[\s\S]*<\/w:body>/, '<w:body>' + body + '</w:body>')));
  parts.set("word/styles.xml", enc.encode(`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:rPr><w:rFonts w:ascii="Liberation Serif" w:hAnsi="Liberation Serif"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`));
  for (const [path, xml] of Object.entries(extras)) parts.set(path, enc.encode(xml));
  for (const [path, type] of Object.keys(extras).filter(path => /^word\/(?:header|footer)\d+\.xml$/.test(path)).map(path => [path, path.includes("header") ? "header" : "footer"])) {
    parts.set("word/_rels/document.xml.rels", enc.encode(dec.decode(parts.get("word/_rels/document.xml.rels")!).replace("</Relationships>", `<Relationship Id="${path!.slice(5, -4)}" Type="${R}/${type}" Target="${path!.slice(5)}"/></Relationships>`)));
    parts.set("[Content_Types].xml", enc.encode(dec.decode(parts.get("[Content_Types].xml")!).replace("</Types>", `<Override PartName="/${path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type}+xml"/></Types>`)));
  }
  return writeOpcZip(parts);
}
function empty(id = "word-field-test"): InMemoryChunkStore { return new InMemoryChunkStore({ formatVersion: 2, documentId: id, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); }
async function imported(bytes: Uint8Array, blocksPerChunk = 2, tableRowsPerChunk = 128): Promise<InMemoryChunkStore> { const store = empty(); await importDocxToChunkedPackage(bytes, store, { documentId: "word-field-test", blocksPerChunk, tableRowsPerChunk, unsupportedContent: "reject" }); return store; }
const word = { ...openDocument(createWordDocumentSource({ documentId: "field-pure" }), { kind: "document" }).snapshot().metadata.word!, bibliography: { style: "APA", sources: [{ tag: "Ref2026", sourceType: "Book", title: "Document Semantics", authors: [{ first: "Ada", last: "Lovelace" }], year: "2026", publisher: "Example Press" }] } } as unknown as WordMetadata;
function cell(nodeId: string, text: string, attrs: Record<string, string> = {}): WordNodeView { return { nodeId, kind: "cell", tagName: "td", attributes: attrs, properties: {}, children: [], text }; }
function table(matrix: readonly (readonly WordNodeView[])[]): WordNodeView { return { nodeId: "table", kind: "table", tagName: "table", attributes: {}, properties: {}, children: matrix.map((children, index) => ({ nodeId: "row" + index, kind: "row", tagName: "tr", attributes: {}, properties: {}, children })) }; }

describe("Word v3 bounded pure field evaluation", () => {
  it("formats Chinese and ISO DATE/TIME without depending on the machine locale", () => {
    const date = new Date(2026, 11, 7, 13, 4, 5);
    expect(formatWordDatePicture(date, 'DATE \\@ "yyyy年M月d日"', false)).toBe("2026年12月7日");
    expect(formatWordDatePicture(date, 'DATE \\@ "yyyy-MM-dd"', false)).toBe("2026-12-07");
    expect(formatWordDatePicture(date, 'TIME \\@ "HH:mm:ss"', true)).toBe("13:04:05");
    expect(formatWordDatePicture(date, 'TIME \\@ "hh:mm AM/PM"', true)).toBe("01:04 PM");
    expect(evaluateWordV3FieldInstruction('DATE \\@ "yyyy-MM-dd"', { now: date })).toBe("2026-12-07"); expect(evaluateWordV3FieldInstruction('DATE \\@ "MMMM" \\* Upper', { now: date })).toBe("DECEMBER"); expect(evaluateWordV3FieldInstruction('TIME \\@ "hh:mm am/pm" \\* Upper', { now: date })).toBe("01:04 PM");
  });
  it("applies numeric, casing and numbering switches with bounded numeric precision", () => {
    expect(formatNumericPicture(1234.5, "#,##0.00")).toBe("1,234.50"); expect(formatNumericPicture(-12, "0.00;(0.00)")).toBe("(12.00)");
    expect(applyWordFieldSwitches("12", 'QUOTE 12 \\# "0.00"')).toBe("12.00"); expect(applyWordFieldSwitches("word fields", "QUOTE text \\* Caps")).toBe("Word Fields");
    expect(applyWordFieldSwitches("14", "PAGE \\* ROMAN")).toBe("XIV"); expect(applyWordFieldSwitches("27", "PAGE \\* alphabetic")).toBe("aa");
    expect(formatNumericPicture(1, "0." + "0".repeat(1000)).length).toBeLessThanOrEqual(102);
  });
  it("evaluates numeric/string/wildcard IF and COMPARE and rejects invalid SYMBOL scalars", () => {
    expect(evaluateIfOrCompare('IF 10 > 2 "大" "小"', false)).toBe("大"); expect(evaluateIfOrCompare('IF "Document" = "Doc*" "yes" "no"', false)).toBe("yes"); expect(evaluateIfOrCompare("COMPARE 2 >= 3", true)).toBe("0"); expect(evaluateIfOrCompare('IF 1 = 2 "yes" \\* Upper', false)).toBe("");
    expect(evaluateSymbolField("SYMBOL 0x1F600")).toBe("😀"); expect(evaluateSymbolField("SYMBOL 55357")).toBe(""); expect(evaluateSymbolField("SYMBOL 1114112")).toBe("");
    expect(evaluateWordV3FieldInstruction('IF { COMPARE 3 > 2 } = 1 "YES" "NO"')).toBe("YES"); expect(evaluateWordV3FieldInstruction('IF { DOCPROPERTY Subject } = "multiple words" "YES" "NO"', { word: { ...word, properties: { subject: "multiple words" } } })).toBe("YES");
    const withinBudget = Array.from({ length: 7 }).reduce<string>(instruction => 'QUOTE { ' + instruction + ' }', 'QUOTE "deep"'); expect(evaluateWordV3FieldInstruction(withinBudget)).toBe("deep");
    const deep = Array.from({ length: 10 }).reduce<string>(instruction => 'QUOTE { ' + instruction + ' }', 'QUOTE "deep"');
    expect(evaluateWordV3FieldInstruction(deep)).toBeUndefined();
  });
  it("resolves current document properties and sequence values without introducing another source", () => {
    const metadata = { ...openDocument(createWordDocumentSource({ documentId: "field-properties" }), { kind: "document" }).snapshot().metadata, title: "Current Title", word: { ...word, properties: { creator: "Current Author", subject: "Current Subject", keywords: "current keywords" } } } as unknown as WordDocumentMetadata;
    for (const [instruction, expected] of [["TITLE", "Current Title"], ["AUTHOR", "Current Author"], ["LASTSAVEDBY", "Current Author"], ["SUBJECT", "Current Subject"], ["KEYWORDS", "current keywords"], ["DOCPROPERTY Title", "Current Title"], ["DOCPROPERTY Creator", "Current Author"]]) expect(evaluateWordV3FieldInstruction(instruction!, { metadata })).toBe(expected);
    expect(evaluateWordV3FieldInstruction("SEQ Figure", { fieldId: "seq", seqValues: new Map([["seq", 8]]) })).toBe("8");
    expect(evaluateWordV3FieldInstruction("SEQ Figure \\h", { fieldId: "seq", seqValues: new Map([["seq", 8]]) })).toBe("");
  });
  it("treats prototype property names as unresolved and matches adversarial wildcards without backtracking regexes", () => {
    for (const name of ["toString", "constructor"]) expect(evaluateWordV3FieldInstruction("DOCPROPERTY " + name)).toBeUndefined();
    const start = performance.now();
    expect(evaluateWordV3FieldInstruction(`IF "${"a".repeat(20000)}" = "${"*a".repeat(1000)}*b" "yes" "no"`)).toBe("no");
    checkTiming("Word wildcard evaluation", performance.now() - start, 100);
    expect(evaluateIfOrCompare('IF "AbCd" = "a?C*" "yes" "no"', false)).toBe("yes");
    expect(evaluateIfOrCompare('IF "abc" = "a?" "yes" "no"', false)).toBe("no");
  });
  it("builds citation order lazily once even for multiple nested operands", () => {
    const fields = [{ nodeId: "citation", instruction: "CITATION Ref2026", resultState: "cached" as const }]; let builds = 0;
    const context = { word, fields, get citationOrder() { builds++; return buildWordV3CitationOrder(fields); } };
    expect(evaluateWordV3FieldInstruction('IF 1 = 1 "yes" "no"', context)).toBe("yes"); expect(builds).toBe(0);
    expect(evaluateWordV3FieldInstruction('IF "{ CITATION Ref2026 }" = "{ CITATION Ref2026 }" "same" "different"', context)).toBe("same"); expect(builds).toBe(1);
  });
  it("reduces large MIN/MAX ranges without expanding them onto the call stack", () => {
    const rows = Array.from({ length: 150000 }, (_, index) => [cell("large" + index, String(index - 75000))]), full = table([...rows, [cell("large-result", "cache")]]);
    expect(evaluateWordTableFormulaFromNode("=MIN(A1:A150000)", full, "large-result")).toBe("-75000");
    expect(evaluateWordTableFormulaFromNode("=MAX(A1:A150000)", full, "large-result")).toBe("74999");
  });
  it("formats citations, bibliographies, XE/INDEX and TA/TOA from plain data", () => {
    expect(evaluateCitationField("CITATION Ref2026", word, new Map())).toContain("Lovelace"); expect(evaluateBibliographyField(word, ["Ref2026"])).toContain("Document Semantics");
    expect(evaluateWordV3FieldInstruction("CITATION Ref2026", { word })).toContain("2026"); expect(evaluateWordV3FieldInstruction("BIBLIOGRAPHY", { word })).toContain("Example Press");
    const xe = parseXeInstruction('XE "Alpha:Beta" \\b \\i')!; expect(xe).toMatchObject({ main: "Alpha", sub: "Beta", bold: true, italic: true });
    expect(formatIndexField([1, 2, 3].map(pageNumber => ({ ...xe, pageNumber, pageLabel: String(pageNumber) })), 'INDEX \\e ", " \\g "–"')).toBe("Alpha\n    Beta, 1–3");
    const ta = parseTaInstruction('TA \\l "Example v Case" \\s "Example" \\c 1')!; expect(ta).toMatchObject({ category: 1, longCitation: "Example v Case", shortCitation: "Example" });
    expect(formatToaField([1, 2].map(pageNumber => ({ ...ta, pageNumber, pageLabel: String(pageNumber) })), "TOA \\c 1 \\h")).toBe("案例\nExample v Case\t1, 2");
  });
  it("uses complete logical table matrices for SUM(ABOVE), A1 arithmetic, merged cells and numeric pictures", () => {
    const target = cell("sum", "cache"), full = table([[cell("a", "0.1"), cell("b", "2")], [cell("c", "0.2"), cell("d", "3")], [target, cell("f", "4")]]);
    expect(evaluateWordTableFormulaFromNode("=SUM(ABOVE)", full, "sum")).toBe("0.3"); expect(evaluateWordTableFormulaFromNode("=A1+B2", full, "sum")).toBe("3.1");
    expect(evaluateWordV3FieldInstruction('=SUM(ABOVE) \\# "0%"', { tableNode: full, cellNodeId: "sum" })).toBe("30%");
    const merged = table([[cell("m", "2", { rowspan: "2" }), cell("n", "3")], [cell("o", "4")], [target, cell("p", "5")]]);
    expect(evaluateWordTableFormulaFromNode("=SUM(ABOVE)", merged, "sum")).toBe("2");
    expect(evaluateWordTableFormulaFromNode("=1/0", full, "sum")).toBe("!错误");
    expect(() => evaluateWordTableFormulaFromNode("=SUM(ABOVE)", table([[cell("budget", "1", { colspan: "10001" })]]), "budget")).toThrow(/budget/);
  });
  it.each(["INDEX", "TOA", "BIBLIOGRAPHY"])("returns no directory lines for an empty formatted %s result", async instruction => {
    const store = await imported(fixture('<w:p>' + simple(instruction) + '</w:p>' + section())), session = createWordKernelSession({ actorId: "empty-formatted", store, clientOptions: { inlineFallback: true } }); await session.open();
    const key = instruction === "INDEX" ? "formatIndexField" : instruction === "TOA" ? "formatToaField" : "evaluateBibliographyField", format = vi.spyOn(render, key).mockReturnValue("");
    try {
      const layout = new WordLayoutIndex(session.getStyles().word), canvas = { layout, measureAll: async () => {}, measurePool: { get: () => undefined } } as unknown as import("@doffi/render").VirtualizedWordCanvas;
      const fields = new WordV3Fields(session, canvas, work => work());
      const candidate = vi.spyOn(fields as unknown as { runIsolatedRefresh(options: { proposed: readonly unknown[] }): Promise<readonly unknown[]> }, "runIsolatedRefresh").mockImplementation(async options => options.proposed);
      const field = session.getChunk("s0.c0")!.records.find(record => record.field === "fields")!.value as unknown as WordMetadata["fields"][number];
      expect(await fields.refreshDirectoryField(field.nodeId)).toEqual([]); expect(format).toHaveBeenCalled(); expect(candidate).toHaveBeenCalledOnce();
    } finally { format.mockRestore(); await session.dispose(); }
  });
  it("counts section pages and resolves inline targets through their outer block without scanning shared chunks", () => {
    const shared = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "field-index" }), { kind: "document" })).styles.word, section0 = shared.metadata.sections[0]!;
    const index = new WordLayoutIndex({ ...shared, metadata: { ...shared.metadata, sections: [section0, { ...section0, sectionId: "s1", rootNodeId: "s1" }] }, chunks: [0, 1, 2].map(i => ({ ...shared.chunks[0]!, chunkId: "c" + i, sectionIndex: i < 2 ? 0 : 1, topNodeIds: ["p" + i] })) });
    for (const [id, pages] of [["c0", 2], ["c1", 3], ["c2", 4]] as const) index.updateChunkMetrics(id, { estimated: false, heightPx: index.pitchForChunk(id) * pages, pageCount: pages, blocks: [{ blockId: "p" + id.slice(1), relTopPx: 20, heightPx: 20, startPage: pages - 1, endPage: pages - 1, splitOffsets: [] }] });
    expect(index.sectionPageCount(0)).toBe(5); expect(index.sectionPageCount(1)).toBe(4); expect(wordV3NodePage(index, "c1", "inline-bookmark", "p1")).toBe(4);
    Object.defineProperty(index.shared.chunks, Symbol.iterator, { value() { throw new Error("Unexpected section rescan"); } });
    expect(index.sectionPageCount(0)).toBe(5); expect(index.sectionPageCount(1)).toBe(4);
  });
});

describe("Word v3 measured field integration", () => {
let harness: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => {
  harness = await createMacosWordBrowser();
  const built = await build({ configFile: false, logLevel: "error", build: { write: false, target: "es2019", minify: false, lib: { entry: resolve("packages/render/src/word-v3/page-dom.ts"), name: "FieldPages", formats: ["iife"] } } });
  const result = Array.isArray(built) ? built[0]! : built; if (!("output" in result)) throw new Error("Unexpected fields test watcher."); const bundle = result.output.find(item => item.type === "chunk"); if (!bundle || bundle.type !== "chunk") throw new Error("Missing fields browser bundle."); await harness.page.addScriptTag({ content: bundle.code });
});
afterAll(async () => { await harness?.close(); });
const formulaTable = (rows: number): string => '<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>' + Array.from({ length: rows }, (_, index) => '<w:tr><w:tc>' + (index === rows - 1 ? '<w:p>' + simple('=SUM(ABOVE) \\# "0%"') + '</w:p>' : paragraph(index === 0 ? "0.1" : index === 1 ? "0.2" : "0")) + '</w:tc></w:tr>').join("") + '</w:tbl>';

describe("Word v3 fields on the shared browser canvas", () => {
  it("evaluates ordinary composed DOM tables with the same merged-cell and picture semantics", async () => {
    const result = await harness.page.evaluate(() => {
      const w = window as unknown as Record<string, any>, table = document.createElement("table"); table.innerHTML = '<tr><td rowspan="2">0.1</td><td>2</td></tr><tr><td>3</td></tr><tr><td><span id="sum">cache</span></td><td>4</td></tr>'; document.body.append(table);
      try { const field = table.querySelector<HTMLElement>("#sum")!; return { above: w.wordV3.evaluateWordTableFormula('=SUM(ABOVE) \\# "0%"', field), arithmetic: w.wordV3.evaluateWordTableFormula("=A1+B2", field) }; } finally { table.remove(); }
    }); expect(result).toEqual({ above: "10%", arithmetic: "3.1" });
  });
  it.each([false, true])("updates table formulas in readonly preview, editing and undo, including row-sliced tables: %s", async sliced => {
    const store = await imported(fixture(paragraph("前文") + formulaTable(sliced ? 40 : 3) + section()), 2, sliced ? 16 : 128);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "formula", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }) as WordKernelSession; await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (e: Error) => errors.push(e.message) }) as import("../../../packages/editor/src/word-v3/editor.js").WordEditorController;
      try {
        await editor.ready; await editor.canvas.measureAll(); await editor.refresh();
        const views = editor.canvas.layout.chunkIds.map(id => session.getChunk(id)!), field = views.flatMap(v => v.records).find(r => r.field === "fields" && String((r.value as Record<string, unknown>).instruction).startsWith("="))!.value as unknown as WordMetadata["fields"][number];
        const fieldBlock = views.flatMap(v => [...v.nodes.values()]).find(n => n.runs?.some(run => run.path.some(path => path.attributes["data-word-field"] || path.attributes["data-word-field-result"] === field.nodeId) || run.embed?.source.attributes["data-node-id"] === field.nodeId))!;
        const chunkId = session.getStyles().word.nodeChunks[fieldBlock.nodeId]!; await editor.canvas.jumpToNode(fieldBlock.nodeId, chunkId); await editor.refresh();
        const read = (): string => { const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId]; return ids.map(id => [...editor.canvas.stage.querySelectorAll<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]')].map(n => n.textContent ?? "").join("")).join(""); };
        const before = read(), source = views.flatMap(v => [...v.nodes.values()]).find(n => n.kind === "paragraph" && n.text === "0.1")!;
        w.__wordV3DigestCalls = 0; editor.setMode("edit"); await session.replaceText(source.nodeId, 0, 3, "0.4"); await editor.refresh(); await editor.canvas.measureAll(); await editor.canvas.jumpToNode(fieldBlock.nodeId, chunkId); await editor.refresh(); const after = read();
        await session.undo(); await editor.refresh(); await editor.canvas.measureAll(); await editor.canvas.jumpToNode(fieldBlock.nodeId, chunkId); await editor.refresh(); const undone = read();
        return { before, after, undone, errors, digest: w.__wordV3DigestCalls, sliced: session.getStyles().word.chunks.some(v => !!v.tableRows) };
      } finally { await editor.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result.errors).toEqual([]); expect(result.before).toBe("30%"); expect(result.after).toBe("60%"); expect(result.undone).toBe("30%"); expect(result.digest).toBe(0); expect(result.sliced).toBe(sliced);
  });

  it("skips off-page STYLEREF and safely retains unresolved prototype PAGEREF caches", async () => {
    const body = '<w:p>' + simple("DOCPROPERTY toString", "PROP1") + simple("DOCPROPERTY constructor", "PROP2") + simple("PAGEREF toString", "PAGE1") + simple("PAGEREF constructor", "PAGE2") + '</w:p><w:p><w:pPr><w:pageBreakBefore/></w:pPr>' + simple("STYLEREF Heading1", "OTHER") + '</w:p>' + section();
    const store = await imported(fixture(body), 16);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "page-filter", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
      const canvas = w.wordV3.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordV3Fonts });
      try {
        await canvas.ready; await canvas.measureAll();
        const painter = new w.FieldPages.WordPagePainter(session, canvas.layout, canvas.measurePool); let styleReads = 0;
        painter.styleReference = () => { styleReads++; throw new Error("Off-page STYLEREF evaluated"); };
        const band = canvas.layout.page(0), painted = await painter.page(document, band); painter.fields(painted.element, band);
        const text = painted.element.textContent; painted.dispose(); painter.dispose(); return { styleReads, text };
      } finally { canvas.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result.styleReads).toBe(0); expect(result.text).toContain("PROP1PROP2PAGE1PAGE2");
  });
  it("paints the shared negative-reset and repeat-before-reset SEQ semantics across chunk boundaries", async () => {
    const instructions = ["SEQ Fig \\r -1", "SEQ Fig \\r 5 \\c", "SEQ Fig", "SEQ Fig"], store = await imported(fixture(instructions.map(instruction => '<w:p>' + simple(instruction) + '</w:p>').join("") + section()), 1);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "shared-seq", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
      const canvas = w.wordV3.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordV3Fonts });
      try {
        await canvas.ready; await canvas.measureAll();
        const text = (node: any): string => node.children.map((child: any) => typeof child === "string" ? child : text(child)).join("");
        return canvas.layout.chunkIds.map((id: string) => canvas.measurePool.get(id).fragments.map((fragment: any) => text(fragment.data)).join(""));
      } finally { canvas.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result).toEqual(["-1", "-1", "0", "1"]);
  });
  it("reevaluates a late SEQ in a reused suffix when an earlier chunk changes its live start value", async () => {
    const body = Array.from({ length: 18 }, (_, index) => index === 0 || index === 17 ? '<w:p>' + run("Figure ") + simple("SEQ Figure", index ? "2" : "1") + run(" caption " + index) + '</w:p>' : paragraph("Ordinary flow paragraph " + index)).join("");
    const store = await imported(fixture(body + section()), 9);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "suffix-seq", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }) as WordKernelSession; await session.open();
      const index = new w.wordV3.WordLayoutIndex(session.getStyles().word) as WordLayoutIndex;
      const pool = new w.wordV3.OffscreenMeasurePool(document.getElementById("host"), session, index, { fonts: w.wordV3Fonts, reuseUnchangedSuffix: true, onMeasured: (result: { chunkId: string; metrics: import("../../../packages/render/src/word-v3/layout-index.js").WordChunkMetrics }) => index.updateChunkMetrics(result.chunkId, result.metrics) }) as import("../../../packages/render/src/word-v3/measure-pool.js").OffscreenMeasurePool;
      try {
        await pool.measureAll(); const firstId = index.chunkIds[0]!, lastId = index.chunkIds[1]!, first = session.getChunk(firstId)!.blocks[0]!, field = session.getChunk(lastId)!.records.filter(record => record.field === "fields").map(record => record.value as unknown as WordMetadata["fields"][number]).find(field => /^\s*SEQ\b/.test(field.instruction))!;
        const ids = new Set(field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId]);
        const fieldText = (): string => {
          const text = (node: import("../../../packages/render/src/word-v3/chunk-dom.js").WordDomData): string => node.children.map(child => typeof child === "string" ? child : text(child)).join("");
          const find = (node: import("../../../packages/render/src/word-v3/chunk-dom.js").WordDomData): string | undefined => { if (ids.has(node.attrs["data-node-id"] ?? "")) return text(node); for (const child of node.children) if (typeof child !== "string") { const found = find(child); if (found !== undefined) return found; } return undefined; };
          return pool.get(lastId)!.fragments.map(fragment => find(fragment.data)).find(value => value !== undefined) ?? "";
        };
        const before = fieldText(), indexedStart = index.descriptor(lastId).seqStart!.Figure; w.__wordV3DigestCalls = 0;
        await session.insertField(first.nodeId, 0, "SEQ Figure", "0"); const liveStart = session.getStyles().word.chunks.find(chunk => chunk.chunkId === lastId)!.seqStart!.Figure;
        pool.invalidate([firstId, lastId]); await pool.measureAll(); const after = fieldText();
        await session.undo(); pool.invalidate([firstId, lastId]); await pool.measureAll();
        return { before, after, undone: fieldText(), indexedStart, retainedIndexedStart: index.descriptor(lastId).seqStart!.Figure, liveStart, digest: w.__wordV3DigestCalls, secondChunkBlocks: session.getChunk(lastId)!.blocks.length };
      } finally { pool.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result.before).toBe("2"); expect(result.after).toBe("3"); expect(result.undone).toBe("2"); expect(result.indexedStart).toBe(1); expect(result.retainedIndexedStart).toBe(1); expect(result.liveStart).toBe(2); expect(result.secondChunkBlocks).toBe(9); expect(result.digest).toBe(0);
  });

  it("evaluates multi-run PAGE, section totals and nested header/footer fields on every page", async () => {
    const refs = '<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>', setup = section(refs);
    const nested = begin(" IF ") + simple("PAGE", "old-page") + '<w:r><w:instrText> = </w:instrText></w:r>' + simple("NUMPAGES", "old-total") + '<w:r><w:instrText> "LAST" "MORE" </w:instrText></w:r>' + separate + run("old-nested-A") + run("old-nested-B") + end;
    const header = `<w:hdr xmlns:w="${W}" xmlns:r="${R}"><w:p>${run("P=")}${complex(" PAGE ", run("old-A") + run("old-B"))}${run("/N=")}${simple("NUMPAGES")}${run("/S=")}${simple("SECTION")}${run("/SP=")}${simple("SECTIONPAGES")}${run("/IF=")}${nested}${run("/TITLE=")}${simple("TITLE")}${run("/AUTHOR=")}${simple("AUTHOR")}${run("/DATE=")}${simple('DATE \\@ "yyyy-MM-dd"')}${run("/TIME=")}${simple('TIME \\@ "HH:mm"')}</w:p></w:hdr>`;
    const footer = `<w:ftr xmlns:w="${W}"><w:p>${run("Heading=")}${simple('STYLEREF "Heading 1"')}${run("/Subject=")}${simple("DOCPROPERTY Subject")}</w:p></w:ftr>`;
    const body = paragraph("First heading", '<w:pStyle w:val="Heading1"/>') + paragraph("First section second page", '<w:pageBreakBefore/>' + setup) + paragraph("Second heading", '<w:pStyle w:val="Heading1"/>') + paragraph("Second section second page", '<w:pageBreakBefore/>') + setup;
    const bytes = fixture(body, { "word/header1.xml": header, "word/footer1.xml": footer });
    const parts = new Map(readDocumentZip(bytes)); parts.set("docProps/core.xml", enc.encode('<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Field Title</dc:title><dc:creator>Field Author</dc:creator><dc:subject>Field Subject</dc:subject></cp:coreProperties>')); parts.set("_rels/.rels", enc.encode(dec.decode(parts.get("_rels/.rels")!).replace("</Relationships>", '<Relationship Id="core" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>'))); parts.set("[Content_Types].xml", enc.encode(dec.decode(parts.get("[Content_Types].xml")!).replace("</Types>", '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>')));
    const store = await imported(writeOpcZip(parts), 2);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "headers", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }) as WordKernelSession; await session.open();
      const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "readonly", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (e: Error) => errors.push(e.message) }) as import("../../../packages/editor/src/word-v3/editor.js").WordEditorController;
      try {
        await editor.ready; await editor.canvas.measureAll();
        const headerStory = session.getStyles().word.metadata.word!.stories.find(story => story.kind === "header")!, descriptors = session.getStyles().word.chunks.filter(chunk => chunk.storyIds.includes(headerStory.storyId));
        const storyViews = await session.ensureChunksLoaded(descriptors.map(chunk => chunk.chunkId)), assets = new Map(Object.values(session.getStyles().word.assets).map(asset => [asset.path, asset.sha256]));
        const fields = session.loadedChunkIds.flatMap(id => session.getChunk(id)!.records).filter(record => record.field === "fields").map(record => record.value as unknown as WordMetadata["fields"][number]);
        const ids = fields.find(field => field.instruction.trim() === "PAGE" && (field.resultNodeIds?.length ?? 0) > 1)!.resultNodeIds!;
        const originalStory = (): HTMLElement => {
          const root = document.createElement("div"); root.dataset.wordStoryChunks = descriptors.map(chunk => chunk.chunkId).join(" ");
          for (const view of storyViews) for (const block of view.blocks) if (block.nodeId === headerStory.rootNodeId) root.append(w.wordV3.instantiateWordNode(document, block, assets));
          return root;
        };
        const resultOwners = [...new Set(fields.flatMap(field => field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId]))];
        const sourceIdentities = (scope: HTMLElement): { ownerId: string; spans: string[][] }[] => resultOwners.flatMap(ownerId => {
          const owner = scope.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(ownerId) + '"]');
          return owner ? [{ ownerId, spans: [...owner.querySelectorAll<HTMLElement>("[data-word-source-node]")].map(span => [span.dataset.wordSourceNode ?? "", span.dataset.wordFrom ?? "", span.dataset.wordTo ?? ""]) }] : [];
        });
        const rows: { page: number; section: number; sectionCount: number; header: string; footer: string; multiRun: string[]; identitiesBefore: ReturnType<typeof sourceIdentities>; identitiesAfter: ReturnType<typeof sourceIdentities>; paintedIdentities: ReturnType<typeof sourceIdentities>; emptyRunSourceSpans: number[] }[] = [];
        const painter = new w.FieldPages.WordPagePainter(session, editor.canvas.layout, editor.canvas.measurePool) as import("../../../packages/render/src/word-v3/page-dom.js").WordPagePainter;
        for (let page = 0; page < editor.canvas.layout.pageCount(); page++) {
          const band = editor.canvas.layout.page(page), raw = originalStory(), identitiesBefore = sourceIdentities(raw);
          painter.fields(raw, band);
          const identitiesAfter = sourceIdentities(raw), painted = await painter.page(document, band); editor.canvas.stage.append(painted.element);
          rows.push({ page, section: band.sectionIndex + 1, sectionCount: editor.canvas.layout.sectionPageCount(band.sectionIndex), header: painted.element.querySelector<HTMLElement>('[data-office-story="header"]')?.innerText ?? "", footer: painted.element.querySelector<HTMLElement>('[data-office-story="footer"]')?.innerText ?? "", multiRun: ids.map(id => painted.element.querySelector('[data-node-id="' + CSS.escape(id) + '"]')?.textContent ?? ""), identitiesBefore, identitiesAfter, paintedIdentities: sourceIdentities(painted.element.querySelector<HTMLElement>('[data-office-story="header"]')!), emptyRunSourceSpans: ids.slice(1).map(id => raw.querySelector('[data-node-id="' + CSS.escape(id) + '"]')!.querySelectorAll("[data-word-source-node]").length) });
          painted.dispose();
        }
        painter.dispose(); return { rows, errors };
      } finally { await editor.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result.errors).toEqual([]); expect(result.rows).toHaveLength(4);
    for (const row of result.rows) { expect(row.header).toContain(`P=${row.page + 1}/N=4/S=${row.section}/SP=${row.sectionCount}/IF=${row.page === 3 ? "LAST" : "MORE"}`); expect(row.header).toContain("/TITLE=Field Title/AUTHOR=Field Author/DATE="); expect(row.header).toMatch(/\/DATE=\d{4}-\d{2}-\d{2}\/TIME=\d{2}:\d{2}/); expect(row.header).not.toContain("old-"); expect(row.multiRun).toEqual([String(row.page + 1), ""]); expect(row.identitiesBefore.reduce((count, owner) => count + owner.spans.length, 0)).toBeGreaterThan(0); expect(row.identitiesAfter).toEqual(row.identitiesBefore); expect(row.paintedIdentities).toEqual(row.identitiesBefore); expect(row.emptyRunSourceSpans.every(count => count > 0)).toBe(true); expect(row.footer).toContain("Heading=" + (row.section === 1 ? "First heading" : "Second heading")); expect(row.footer).toContain("/Subject=Field Subject"); }
  });

  it("resolves a PAGEREF inline bookmark in a later cold chunk using its top-level block and zero cold reads", async () => {
    const paragraphs = Array.from({ length: 60 }, (_, index) => index === 0 ? '<w:p>' + simple("PAGEREF ColdMark") + run(" FIRST") + '</w:p>' : index === 59 ? '<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:bookmarkStart w:id="1" w:name="ColdMark"/>' + run("COLD TARGET") + '<w:bookmarkEnd w:id="1"/></w:p>' : paragraph("BODY " + index, '<w:pageBreakBefore/>')).join("");
    const store = await imported(fixture(paragraphs + section()), 2);
    const result = await harness.page.evaluate(async data => {
      const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), reads: string[] = [], originalRead = store.readChunk.bind(store); store.readChunk = async (id: string) => { reads.push(id); return originalRead(id); };
      const session = w.wordV3.createWordKernelSession({ actorId: "cold-fields", store, clientOptions: { inlineFallback: true } }) as WordKernelSession; await session.open(); const canvas = w.wordV3.mountVirtualizedWordCanvas(document.getElementById("host"), session, { background: false, fonts: w.wordV3Fonts }) as import("../../../packages/render/src/word-v3/virtualized-canvas.js").VirtualizedWordCanvas;
      try { await canvas.ready; const target = session.getStyles().word.bookmarkTargets!.ColdMark!, field = session.loadedChunkIds.flatMap(id => session.getChunk(id)!.records).filter(record => record.field === "fields").map(record => record.value as unknown as WordMetadata["fields"][number]).find(f => f.instruction.trim().startsWith("PAGEREF"))!; const coldBefore = !session.getChunk(target.chunkId); for (const id of canvas.layout.chunkIds) { const descriptor = canvas.layout.descriptor(id), pitch = canvas.layout.pitchForChunk(id); canvas.layout.updateChunkMetrics(id, { estimated: false, heightPx: pitch * descriptor.topNodeIds.length, pageCount: descriptor.topNodeIds.length, blocks: descriptor.topNodeIds.map((blockId, index) => ({ blockId, relTopPx: index * pitch, heightPx: 20, startPage: index, endPage: index, splitOffsets: [] })) }); } const band = canvas.layout.page(0), painter = new w.FieldPages.WordPagePainter(session, canvas.layout, canvas.measurePool) as import("../../../packages/render/src/word-v3/page-dom.js").WordPagePainter, painted = await painter.page(document, band), before = reads.length; w.__wordV3DigestCalls = 0; painter.fields(painted.element, band); const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId], text = ids.map(id => painted.element.querySelector('[data-node-id="' + CSS.escape(id) + '"]')?.textContent ?? "").join(""); const result = { coldBefore, coldAfter: !session.getChunk(target.chunkId), reads: reads.slice(before), text, expected: String(w.wordV3.wordV3NodePage(canvas.layout, target.chunkId, target.startNodeId, target.blockNodeId) + 1), digest: w.__wordV3DigestCalls }; painted.dispose(); painter.dispose(); return result; } finally { canvas.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
    }, await wordStoreData(store));
    expect(result.coldBefore).toBe(true); expect(result.coldAfter).toBe(true); expect(result.reads).toEqual([]); expect(result.text).toBe("60"); expect(result.text).toBe(result.expected); expect(result.digest).toBe(0);
  });
});

function directoryFixture(): Uint8Array {
  const directories = ['TOC \\c "Figure"', 'INDEX \\e ", "', 'TOA \\c 1 \\h', 'BIBLIOGRAPHY'];
  const directory = (instruction: string, index: number): string => '<w:p>' + run("PREFIX" + index) + begin(instruction) + separate + run("OLD-DIRECTORY-A" + index) + simple("PAGEREF OldBookmark", "OLD-NESTED" + index) + '</w:p><w:p>' + run("OLD-DIRECTORY-B" + index) + end + run("SUFFIX" + index) + '</w:p>';
  const body = directories.map(directory).join("") + '<w:p><w:bookmarkStart w:id="1" w:name="OldBookmark"/>' + run("图 ") + simple("SEQ Figure", "OLD-SEQ") + run(" 普通段落题注甲") + '<w:bookmarkEnd w:id="1"/></w:p>'
    + '<w:p>' + run("图 ") + simple("SEQ Figure", "OLD-SEQ") + run(" 普通段落题注乙") + '</w:p>'
    + '<w:p>' + run("索引上下文") + simple('XE "Alpha:Beta"', "") + '</w:p>'
    + '<w:p>' + run("引文上下文") + simple('TA \\l "Example v Case" \\s "Example" \\c 1', "") + '</w:p>'
    + '<w:p>' + run("引用 ") + simple("CITATION Ref2026") + '</w:p>' + section();
  const bytes = fixture(body), parts = new Map(readDocumentZip(bytes));
  parts.set("customXml/bibliography.xml", enc.encode('<b:Sources xmlns:b="http://schemas.openxmlformats.org/officeDocument/2006/bibliography" SelectedStyle="APA" StyleName="APA"><b:Source><b:Tag>Ref2026</b:Tag><b:SourceType>Book</b:SourceType><b:Title>Document Semantics</b:Title><b:Author><b:Author><b:NameList><b:Person><b:First>Ada</b:First><b:Last>Lovelace</b:Last></b:Person></b:NameList></b:Author></b:Author><b:Year>2026</b:Year><b:Publisher>Example Press</b:Publisher></b:Source></b:Sources>'));
  parts.set("word/_rels/document.xml.rels", enc.encode(dec.decode(parts.get("word/_rels/document.xml.rels")!).replace("</Relationships>", `<Relationship Id="bibliography" Type="${R}/customXml" Target="../customXml/bibliography.xml"/></Relationships>`)));
  parts.set("[Content_Types].xml", enc.encode(dec.decode(parts.get("[Content_Types].xml")!).replace("</Types>", '<Override PartName="/customXml/bibliography.xml" ContentType="application/xml"/></Types>')));
  return writeOpcZip(parts);
}
async function restoreBrowserStore(data: { manifest: string; styles: { tokens: import("@doffi/core").ChunkStyleTokens; themeCss: string }; chunks: [string, string, number][]; assets: [string, string][] }): Promise<InMemoryChunkStore> {
  const store = new InMemoryChunkStore(new Uint8Array(Buffer.from(data.manifest, "base64"))); await store.writeStyles(data.styles.tokens, data.styles.themeCss);
  for (const [id, bytes, clock] of data.chunks) await store.commitChunkSnapshot(id, new Uint8Array(Buffer.from(bytes, "base64")), clock);
  for (const [bytes, mimeType] of data.assets) await store.putAsset(new Uint8Array(Buffer.from(bytes, "base64")), mimeType);
  return store;
}
it("refreshes TOF/INDEX/TOA/BIBLIOGRAPHY through isolated measured candidates, one transaction and native reopen", async () => {
  const store = await imported(directoryFixture(), 2);
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "directories", store, clientOptions: { inlineFallback: true } }) as WordKernelSession; await session.open();
    const errors: string[] = [], editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (e: Error) => errors.push(e.message) }) as import("../../../packages/editor/src/word-v3/editor.js").WordEditorController;
    try {
      await editor.ready; await editor.canvas.measureAll(); await editor.refresh();
      const definitions = session.loadedChunkIds.flatMap(id => session.getChunk(id)!.records).filter(record => record.field === "fields").map(record => record.value as unknown as WordMetadata["fields"][number]), ids = definitions.filter(field => /^(?:TOC|INDEX|TOA|BIBLIOGRAPHY)\b/.test(field.instruction.trim())).map(field => field.nodeId);
      const source = (): string => JSON.stringify(editor.canvas.layout.chunkIds.map(id => w.wordV3.wordChunkHtml(session.getChunk(id))));
      const rows: { kind: string; texts: string[]; undo: boolean; redo: boolean; notifications: number }[] = [];
      for (const id of ids) {
        const field = definitions.find(field => field.nodeId === id)!, before = source(); let notifications = 0; const off = session.subscribe(() => notifications++);
        const lines = await editor.fields.refreshDirectoryField(id); await editor.refresh(); off(); const after = source();
        await session.undo(); await editor.refresh(); const undo = source() === before; await session.redo(); await editor.refresh();
        rows.push({ kind: field.instruction.trim().split(/\s/)[0]!, texts: lines.map(line => line.text), undo, redo: source() === after, notifications });
      }
      await session.flush();
      const base64 = (bytes: Uint8Array): string => btoa(Array.from(bytes, byte => String.fromCharCode(byte)).join(""));
      const manifest = await store.readManifest(), decoded = w.wordV3.decodeChunkManifest(manifest), styles = await store.readStyles(), chunks: [string, string, number][] = [], assets: [string, string][] = [];
      for (const [id, info] of Object.entries(decoded.chunkIndex) as [string, { compactedClock?: number }][]) chunks.push([id, base64((await store.readChunk(id)).snapshot), info.compactedClock ?? 0]);
      for (const [sha, info] of Object.entries(decoded.assetIndex) as [string, { byteLength: number; mimeType: string }][]) assets.push([base64(await store.readRange(sha, 0, info.byteLength)), info.mimeType]);
      return { rows, errors, data: { manifest: base64(manifest), styles, chunks, assets } };
    } finally { await editor.dispose(); await session.dispose(); document.getElementById("host")!.replaceChildren(); }
  }, await wordStoreData(store));
  expect(result.errors).toEqual([]); expect(result.rows).toHaveLength(4); for (const row of result.rows) { expect(row.notifications).toBe(1); expect(row.undo).toBe(true); expect(row.redo).toBe(true); }
  expect(result.rows[0]!.texts).toEqual(["图 1 普通段落题注甲", "图 2 普通段落题注乙"]); expect(result.rows[1]!.texts.join("\n")).toContain("Beta"); expect(result.rows[2]!.texts.join("\n")).toContain("Example v Case"); expect(result.rows[3]!.texts.join("\n")).toContain("Document Semantics");
  let bytes = (await exportChunkedPackageToDocx(await restoreBrowserStore(result.data))).bytes;
  for (let pass = 0; pass < 2; pass++) {
    const reopened = openDocument(importDocx(bytes, { documentId: "directories-reopen", unsupportedContent: "reject" }), { kind: "document" }), snap = reopened.snapshot();
    expect(snap.metadata.word!.fields.filter(field => field.instruction.includes("PAGEREF OldBookmark"))).toHaveLength(0);
    for (const value of ["普通段落题注甲", "普通段落题注乙", "Beta", "Example v Case", "Document Semantics", "PREFIX0", "SUFFIX0", "PREFIX3", "SUFFIX3"]) expect(snap.html).toContain(value);
    expect(snap.html).not.toContain("OLD-DIRECTORY"); expect(snap.html).not.toContain("OLD-NESTED");
    bytes = (await exportChunkedPackageToDocx(await imported(bytes, 2))).bytes;
  }
});

it("propagates SEQ starts across unloaded chunks after insertion and history without reading cold content", async () => {
  const bytes = fixture(Array.from({ length: 6 }, (_, index) => '<w:p>' + run("Figure ") + simple("SEQ Figure", String(index + 1)) + run(" caption " + index) + '</w:p>').join("") + section()), store = await imported(bytes, 1), session = createWordKernelSession({ store, actorId: "seq-test", clientOptions: { inlineFallback: true } });
  await session.open();
  try {
    const descriptors = session.getStyles().word.chunks.filter(chunk => chunk.sectionIndex !== undefined), first = session.getChunk(descriptors[0]!.chunkId)!.blocks[0]!, last = descriptors[descriptors.length - 1]!, initial = last.seqStart!.Figure;
    expect(initial).toBe(5); expect(session.getChunk(last.chunkId)).toBeUndefined();
    let reads = 0; const read = store.readChunk.bind(store); store.readChunk = async id => { reads++; return read(id); };
    await session.insertField(first.nodeId, 0, "SEQ Figure", "0"); expect(session.getStyles().word.chunks.find(chunk => chunk.chunkId === last.chunkId)!.seqStart!.Figure).toBe(6); expect(reads).toBe(0);
    await session.undo(); expect(session.getStyles().word.chunks.find(chunk => chunk.chunkId === last.chunkId)!.seqStart!.Figure).toBe(5); await session.redo(); expect(session.getStyles().word.chunks.find(chunk => chunk.chunkId === last.chunkId)!.seqStart!.Figure).toBe(6); expect(reads).toBe(0);
    await session.flush(); const again = createWordKernelSession({ store, actorId: "seq-reopen", clientOptions: { inlineFallback: true } }); await again.open(); try { expect(again.getStyles().word.chunks.find(chunk => chunk.chunkId === last.chunkId)!.seqStart!.Figure).toBe(6); } finally { await again.dispose(); }
  } finally { await session.dispose(); }
});

});
