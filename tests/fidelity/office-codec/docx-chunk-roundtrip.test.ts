import { importDocx } from "../../../packages/office/src/docx-import.js";
import { exportDocx } from "../../../packages/office/src/docx-export.js";
import { tinyPng } from "../shared/tiny-png.js";
import { readFileSync } from "node:fs";
import { describe, expect, it, vi } from "vitest";
import { createWordKernelSession, InMemoryChunkStore } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../../packages/office/src/index.js";
import { wordNativeContentFixture } from "../shared/word-native-content-fixture.js";
function store(id: string): InMemoryChunkStore {
  return new InMemoryChunkStore({ formatVersion: 2, documentId: id, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
}
const fixtures = ["01-text-numbering.docx", "02-table-merges.docx", "03-images.docx", "04-styles-sections.docx", "05-long-page-break.docx", "06-links-tabs.docx", "07-fields.docx", "08-comments-revisions.docx", "09-chinese-fonts.docx"];
describe("Word native chunk boundary", () => {
  it.each(fixtures)("preserves native semantics through chunking: %s", async (name) => {
    const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/" + name, import.meta.url))), id = "chunks-" + name, source = openDocument(importDocx(exportDocx(openDocument(importDocx(bytes, { documentId: id }), { kind: "document" })).bytes, { documentId: id }), { kind: "document" }), target = store(id);
    await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 2 });
    const output = await exportChunkedPackageToDocx(target), reopened = openDocument(importDocx(output.bytes, { documentId: id }), { kind: "document" });
    const originals = [...source.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)].map(m => source.getNode(m[1]!)!).filter(n => ["p", "h1", "h2", "h3", "h4", "h5", "h6"].includes(n.tagName));
    const actual = [...reopened.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)].map(m => reopened.getNode(m[1]!)!).filter(n => ["p", "h1", "h2", "h3", "h4", "h5", "h6"].includes(n.tagName));
    expect(actual.map(n => n.text)).toEqual(originals.map(n => n.text));
    expect(reopened.snapshot().metadata.sections).toHaveLength(source.snapshot().metadata.sections!.length);
    expect(reopened.snapshot().metadata.word?.styles.map(s => s.styleId)).toEqual(source.snapshot().metadata.word?.styles.map(s => s.styleId));
    expect(reopened.snapshot().metadata.word?.revisions.map(r => [r.kind, r.author])).toEqual(source.snapshot().metadata.word?.revisions.map(r => [r.kind, r.author]));
    expect(reopened.snapshot().annotations.map(a => a.status)).toEqual(source.snapshot().annotations.map(a => a.status));
  });
  it("edits a chunk through the client while keeping compatible native residues", async () => {
    const bytes = wordNativeContentFixture(true), target = store("native-chunks");
    await importDocxToChunkedPackage(bytes, target, { documentId: "native-chunks", blocksPerChunk: 2 });
    const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), paragraph = [...views[0]!.nodes.values()].find(n => n.text !== undefined)!;
    await session.insertText(paragraph.nodeId, 0, "新增ABC𠀀");
    await session.flush();
    const output = await exportChunkedPackageToDocx(target), model = openDocument(importDocx(output.bytes, { documentId: "native-chunks" }), { kind: "document" });
    expect([...model.snapshot().html.matchAll(/data-node-id="([^"]+)"/g)].some(m => model.getNode(m[1]!)?.text.includes("新增ABC𠀀"))).toBe(true);
    expect(model.snapshot().metadata.word!.nativeContent!.fragments.length).toBeGreaterThan(0);
    await session.dispose();
  });
});
import { strFromU8, unzipSync } from "fflate";
import { rowGapFixture } from "../shared/row-gap-fixture.js";
import { rowExceptionFixture } from "../shared/row-exception-fixture.js";
import { body, mutateDocx, styles as nativeStyles } from "../shared/regression-fixtures.js";
it.each(["gaps", "exceptions"])("preserves complex native table semantics after local dimension edits: %s", async (kind) => {
  const bytes = kind === "gaps" ? rowGapFixture() : rowExceptionFixture(3, true), id = "table-" + kind, target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 1 });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
  await session.open();
  const styles = session.getStyles();
  await session.ensureChunksLoaded(styles.word.chunks.map(c => c.chunkId));
  const table = session.loadedChunkIds.flatMap(id => [...session.getChunk(id)!.nodes.values()]).find(n => n.kind === "table")!;
  await session.setTableColumnWidths(table.nodeId, (table.properties.grid as number[]).map(w => w + 2));
  const rows = table.children.flatMap(n => n.kind === "row" ? [n] : n.children.filter(c => c.kind === "row"));
  await session.setTableRowHeight(rows[0]!.nodeId, 35, "exact");
  await session.flush();
  const result = await exportChunkedPackageToDocx(target), xml = strFromU8(unzipSync(result.bytes)["word/document.xml"]!);
  expect(xml).toContain('w:hRule="exact"');
  if (kind === "gaps") {
    expect(xml).toContain("<w:gridBefore");
    expect(xml).toContain("<w:gridAfter");
  }
  else
    expect(xml.match(/<w:tblPrEx>/g)).toHaveLength(3);
  const model = openDocument(importDocx(result.bytes, { documentId: id }), { kind: "document" });
  expect(model.snapshot().metadata.word!.tables[0]!.grid).toEqual((table.properties.grid as number[]).map(w => w + 2));
  await session.dispose();
});
function revisionFixture(): Uint8Array {
  return mutateDocx("01-text-numbering.docx", { "word/styles.xml": () => nativeStyles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>'), "word/document.xml": source => body(source, '<w:p><w:pPr><w:jc w:val="center"/><w:pPrChange w:id="8" w:author="甲"><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr><w:r><w:rPr><w:b/><w:rPrChange w:id="9" w:author="甲"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr><w:t>文字漢𠀀</w:t></w:r></w:p><w:p><w:ins w:id="10" w:author="甲"><w:r><w:t>插入</w:t></w:r></w:ins><w:del w:id="11" w:author="乙"><w:r><w:delText>删除</w:delText></w:r></w:del></w:p>') });
}
it.each(["accept", "reject"] as const)("reviews native insert/delete/format revisions with chunk-local operations: %s", async (decision) => {
  const bytes = revisionFixture(), id = "review-" + decision, target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 1 });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
  await session.open();
  await session.reviewRevisions("all", decision);
  await session.flush();
  const output = await exportChunkedPackageToDocx(target), model = openDocument(importDocx(output.bytes, { documentId: id }), { kind: "document" }), xml = strFromU8(unzipSync(output.bytes)["word/document.xml"]!);
  expect(model.snapshot().metadata.word!.revisions).toHaveLength(0);
  expect(xml).toContain(decision === "accept" ? "插入" : "删除");
  expect(xml).not.toContain(decision === "accept" ? "删除" : "插入");
  expect(xml).toContain(decision === "accept" ? 'w:val="center"' : 'w:val="right"');
  if (decision === "reject") {
    expect(xml).toContain("<w:i");
    expect(xml).not.toContain("<w:b/>");
  }
  await session.dispose();
});
it("exports split paragraphs, new fields and edited tables through the existing native exporter", async () => {
  const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/09-chinese-fonts.docx", import.meta.url))), target = store("edits");
  await importDocxToChunkedPackage(bytes, target, { documentId: "edits", blocksPerChunk: 2 });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), p = [...views[0]!.nodes.values()].find(n => (n.text?.length ?? 0) > 4)!;
  const second = await session.splitParagraph(p.nodeId, 2);
  await session.setParagraphStyle(second, "Heading6");
  await session.formatText(second, 0, 2, { ascii: '"Arial"', hAnsi: '"Times New Roman"', eastAsia: '"FandolFang"', cs: '"Noto Sans"' });
  await session.insertField(second, 0, " TOC ", "目录");
  await session.insertPageBreak(second, 1);
  const table = await session.insertTable(second, 2, 2);
  await session.insertTableRow(table, 1);
  await session.insertTableColumn(table, 1);
  await session.mergeTableCells(table, 0, 0, 1, 1);
  await session.splitTableCell(session.getChunk(views[0]!.chunkId)!.nodes.get(table)!.children[0]!.children[0]!.nodeId);
  await session.deleteTableRow(table, 1);
  await session.deleteTableColumn(table, 1);
  await session.flush();
  const output = await exportChunkedPackageToDocx(target), model = openDocument(importDocx(output.bytes, { documentId: "edits" }), { kind: "document" }), xml = strFromU8(unzipSync(output.bytes)["word/document.xml"]!);
  expect(model.snapshot().metadata.word!.styles.some(s => s.styleId === "Heading6" && s.outlineLevel === 5)).toBe(true);
  expect(model.snapshot().metadata.word!.tables).toHaveLength(1);
  expect(model.snapshot().metadata.word!.fields.some(f => f.instruction.includes("TOC"))).toBe(true);
  for (const role of ["ascii", "hAnsi", "eastAsia", "cs"])
    expect(xml).toContain(`w:${role}=`);
  await session.dispose();
});
import { crossSectionRangesFixture } from "../shared/regression-fixtures.js";
it("preserves fields, bookmarks and comment ranges spanning sections and story chunks", async () => {
  const bytes = crossSectionRangesFixture(), id = "cross-stories", target = store(id), control = openDocument(importDocx(exportDocx(openDocument(importDocx(bytes, { documentId: id }), { kind: "document" })).bytes, { documentId: id }), { kind: "document" });
  await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 1 });
  const result = await exportChunkedPackageToDocx(target), actual = openDocument(importDocx(result.bytes, { documentId: id }), { kind: "document" });
  expect(actual.snapshot().annotations.map(a => [a.status, "instruction" in a ? a.instruction : actual.getNode(a.bodyNodeId!)?.text])).toEqual(control.snapshot().annotations.map(a => [a.status, "instruction" in a ? a.instruction : control.getNode(a.bodyNodeId!)?.text]));
  expect(actual.snapshot().metadata.word!.fields.map(f => f.instruction)).toEqual(control.snapshot().metadata.word!.fields.map(f => f.instruction));
  expect(actual.snapshot().metadata.word!.bookmarks.map(b => b.name)).toEqual(control.snapshot().metadata.word!.bookmarks.map(b => b.name));
});
it("clears authored character formats and exports the exact font-role changes", async () => {
  const bytes = revisionFixture(), id = "clear-format", target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), p = [...views[0]!.nodes.values()].find(n => (n.text?.length ?? 0) > 4)!;
  await session.reviewRevisions("all", "accept");
  await session.formatText(p.nodeId, 0, p.text!.length, "clear");
  await session.flush();
  const output = await exportChunkedPackageToDocx(target), xml = strFromU8(unzipSync(output.bytes)["word/document.xml"]!);
  expect(xml).not.toContain("<w:b/>");
  expect(xml).not.toContain('<w:b w:val="1"');
  expect(() => openDocument(importDocx(output.bytes, { documentId: id }), { kind: "document" })).not.toThrow();
  await session.dispose();
});
it("edits imported merged table geometry and reopens its current native grid", async () => {
  const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/02-table-merges.docx", import.meta.url))), id = "imported-grid", target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 1, tableRowsPerChunk: 1 });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
  await session.open();
  await session.ensureChunksLoaded(session.getStyles().word.chunks.map(c => c.chunkId));
  const table = session.loadedChunkIds.flatMap(id => [...session.getChunk(id)!.nodes.values()]).find(n => n.kind === "table")!, merged = [...session.getChunk(session.getStyles().word.nodeChunks[table.nodeId]!)!.nodes.values()].find(n => n.kind === "cell" && Number(n.attributes.colspan ?? 1) > 1)!;
  await session.splitTableCell(merged.nodeId);
  await session.insertTableRow(table.nodeId, 1);
  await session.insertTableColumn(table.nodeId, 1);
  await session.deleteTableRow(table.nodeId, 1);
  await session.deleteTableColumn(table.nodeId, 1);
  await session.flush();
  const output = await exportChunkedPackageToDocx(target), model = openDocument(importDocx(output.bytes, { documentId: id }), { kind: "document" });
  expect(model.snapshot().metadata.word!.tables[0]!.grid).toHaveLength(3);
  await session.dispose();
});
it.each(["cellIns", "cellDel", "rowIns", "rowDel"])("reviews native %s through the shared Word grid boundary", async (kind) => {
  const cell = (text: string, mark = false) => `<w:tc><w:tcPr>${mark ? `<w:${kind} w:id="0" w:author="A"/>` : ""}</w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`, bytes = mutateDocx("01-text-numbering.docx", { "word/styles.xml": () => nativeStyles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>'), "word/document.xml": source => body(source, `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="1440"/>'.repeat(3)}</w:tblGrid><w:tr>${kind.startsWith("row") ? `<w:trPr><w:${kind === "rowIns" ? "ins" : "del"} w:id="0" w:author="A"/></w:trPr>` : ""}${["A", "B", "C"].map((s, i) => cell(s, kind.startsWith("cell") && i === 1)).join("")}</w:tr><w:tr>${["D", "E", "F"].map(s => cell(s)).join("")}</w:tr></w:tbl><w:p/>`) });
  for (const decision of ["accept", "reject"] as const) {
    const id = `structural-${kind}-${decision}`, target = store(id);
    await importDocxToChunkedPackage(bytes, target, { documentId: id, blocksPerChunk: 1 });
    const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    await session.reviewRevisions("all", decision);
    await session.flush();
    const output = await exportChunkedPackageToDocx(target), model = openDocument(importDocx(output.bytes, { documentId: id }), { kind: "document" });
    expect(model.snapshot().metadata.word!.revisions).toHaveLength(0);
    await session.undo();
    await session.flush();
    const undone = openDocument(importDocx((await exportChunkedPackageToDocx(target)).bytes, { documentId: id }), { kind: "document" });
    expect(undone.snapshot().metadata.word!.revisions.length).toBeGreaterThan(0);
    await session.dispose();
  }
});
it("exports only referenced CAS media, including after a locally inserted image is deleted", async () => {
  const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url))), id = "media-ranges", target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), p = [...views[0]!.nodes.values()].find(n => n.text !== undefined)!;
  const unused = await session.insertImage(p.nodeId, 0, tinyPng(), "image/png");
  await session.deleteText(p.nodeId, 0, 1);
  await session.flush();
  const reads = vi.spyOn(target, "readRange"), result = await exportChunkedPackageToDocx(target);
  expect(reads.mock.calls.some(call => call[0] === unused)).toBe(false);
  expect(() => openDocument(importDocx(result.bytes, { documentId: id }), { kind: "document" })).not.toThrow();
  await session.dispose();
});
it("splits a run with unknown native properties without duplicate residual identities", async () => {
  const bytes = mutateDocx("01-text-numbering.docx", { "word/document.xml": source => body(source.replace("<w:document ", '<w:document xmlns:x="urn:doffi:doffi-word-native" '), '<w:p><w:r><w:rPr><x:custom x:flag="keep"/><x:second x:flag="keep2"/></w:rPr><w:t>ABCDEFG</w:t></w:r></w:p>') }), id = "native-split", target = store(id);
  await importDocxToChunkedPackage(bytes, target, { documentId: id });
  const session = createWordKernelSession({ actorId: "human/opaque", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), p = [...views[0]!.nodes.values()].find(n => n.text === "ABCDEFG")!;
  await session.splitParagraph(p.nodeId, 3);
  await session.flush();
  const result = await exportChunkedPackageToDocx(target), reopened = openDocument(importDocx(result.bytes, { documentId: id }), { kind: "document" });
  expect(reopened.snapshot().metadata.word!.nativeContent!.fragments.length).toBeGreaterThanOrEqual(2);
  expect(strFromU8(unzipSync(result.bytes)["word/document.xml"]!).match(/flag="keep"/g)?.length).toBeGreaterThanOrEqual(2);
  expect(strFromU8(unzipSync(result.bytes)["word/document.xml"]!).match(/flag="keep2"/g)?.length).toBeGreaterThanOrEqual(2);
  await session.dispose();
});
it("exports a new image and text directly from tail OpLogs without a snapshot flush", async () => {
  const bytes = new Uint8Array(readFileSync(new URL("../../../examples/docx/03-images.docx", import.meta.url))), id = "live-oplog", target = store(id), original = openDocument(importDocx(bytes, { documentId: id }), { kind: "document" }), asset = original.snapshot().manifest.assets.find(a => a.mimeType === "image/png")!, image = original.getAsset!(asset.path, 1024 * 1024)!;
  await importDocxToChunkedPackage(bytes, target, { documentId: id });
  const session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), views = await session.open(), p = [...views[0]!.nodes.values()].find(n => n.text !== undefined)!;
  await session.insertText(p.nodeId, 0, "OpLog");
  await session.insertImage(p.nodeId, 0, image, "image/png");
  const result = await exportChunkedPackageToDocx(target), reopened = openDocument(importDocx(result.bytes, { documentId: id }), { kind: "document" });
  expect(reopened.snapshot().html).toContain("OpLog");
  expect((reopened.snapshot().html.match(/<img /g) ?? []).length).toBeGreaterThan((original.snapshot().html.match(/<img /g) ?? []).length);
  await session.dispose();
});
