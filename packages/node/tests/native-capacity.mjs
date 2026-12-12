// One process per format for a separate RSS high-water mark. With no path,
// use the original Word file, the XLSX capacity fixture or the 500-slide deck.
// With a path, also render the Office-edited acceptance file to PDF and PNG.
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import {
  emptyChunkPackage,
  exportChunkedPackageToOffice,
  importOfficeToChunkedPackage,
  readDocumentOutline,
  renderToPdfPng,
} from "@doffi/node";
import { resolveLocalBrowserOptions } from "../../../scripts/playwright.mjs";

const [kind, sample] = process.argv.slice(2);
const type = { docx: "document", xlsx: "workbook", pptx: "presentation" }[kind];
assert.ok(type);
async function source() {
  if (sample) return readFile(sample);
  if (kind === "docx") return readFile(process.env.DOFFI_STRESS_DOCX);
  if (kind === "xlsx") return readFile(".cache/stage4-8/native-500000.xlsx");
  const { presentationV3Fixture } =
    await import("../../editor/tests/presentation-v3-harness.mjs");
  const { store } = await presentationV3Fixture(500, true);
  return (await exportChunkedPackageToOffice(store)).bytes;
}
const input = await source();
const options = {
  kind,
  documentId: "capacity-" + kind,
  docx: { unsupportedContent: "reject" },
  pptx: { mode: "strict" },
};
const store = emptyChunkPackage(type, options.documentId);
const start = performance.now();
const imported = await importOfficeToChunkedPackage(input, store, options);
const loaded = performance.now();
let reads = 0;
const read = store.readChunk.bind(store);
store.readChunk = (id) => {
  reads++;
  return read(id);
};
const outline = await readDocumentOutline(store);
const indexed = performance.now();
assert.equal(reads, 0);
assert.equal(outline.kind, type);
assert.ok(outline.chunks.length);
if (!sample && kind === "xlsx") assert.equal(imported.cells, 10_000_000);
if (!sample && kind === "pptx") assert.equal(outline.slides.length, 500);
const exported = await exportChunkedPackageToOffice(store);
const saved = performance.now();
const target = emptyChunkPackage(type, options.documentId);
const reopened = await importOfficeToChunkedPackage(
  exported.bytes,
  target,
  options,
);
const verified = performance.now();
const after = await readDocumentOutline(target);
if (kind === "xlsx") assert.equal(reopened.cells, imported.cells);
if (kind === "pptx") assert.equal(after.slides.length, outline.slides.length);
if (kind === "docx")
  assert.equal(after.sections.length, outline.sections.length);

const report = {
  kind,
  input: input.length,
  output: exported.bytes.length,
  importMs: loaded - start,
  outlineMs: indexed - loaded,
  exportMs: saved - indexed,
  strictReopenMs: verified - saved,
  chunks: outline.chunks.length,
  nodePeakBytes: process.resourceUsage().maxRSS * 1024,
};
if (sample) {
  for (const format of ["pdf", "png"]) {
    const lifecycle = [];
    const result = await renderToPdfPng(store, {
      ...resolveLocalBrowserOptions(),
      format,
      ...(format === "png" ? { pageIndex: kind === "pptx" ? 1 : 0 } : {}),
      onLifecycle: (event) => lifecycle.push(event),
    });
    assert.deepEqual(lifecycle, [
      "browser-open",
      "context-open",
      "context-close",
      "browser-close",
    ]);
    if (format === "pdf") {
      assert.equal(
        Buffer.from(result.bytes.subarray(0, 5)).toString(),
        "%PDF-",
      );
      assert.ok(result.report.pages.length);
      report.pages = result.report.pages.length;
    } else
      assert.deepEqual(
        [...result.bytes.subarray(0, 8)],
        [137, 80, 78, 71, 13, 10, 26, 10],
      );
    report[format] = result.bytes.length;
  }
}
console.log(JSON.stringify(report));
