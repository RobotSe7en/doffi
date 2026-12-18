// One process per format for a separate RSS high-water mark. With no path,
// use the original Word file, the XLSX capacity fixture or the 500-slide deck.
// With a path, also render the Office-edited acceptance file to PDF and PNG.
import assert from "node:assert/strict";
import { Worker } from "node:worker_threads";
import { once } from "node:events";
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
    await import("../../fidelity/shared/presentation-v3-harness.mjs");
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
// The native codec blocks this event loop. Sample process RSS from a separate
// test thread so short-lived allocations count within their own phase.
const phases = ["import", "outline", "export", "strictReopen"];
const phase = new Int32Array(new SharedArrayBuffer(4));
const probe = new Worker(`
  const { parentPort, workerData } = require("node:worker_threads");
  const rss = [0, 0, 0, 0], count = [0, 0, 0, 0];
  const timer = setInterval(() => {
    const index = Atomics.load(workerData, 0);
    if (index === rss.length) {
      clearInterval(timer);
      parentPort.postMessage({ rss, count });
      return;
    }
    rss[index] = Math.max(rss[index], process.memoryUsage.rss());
    count[index]++;
  }, 5);
  parentPort.postMessage("ready");
`, { eval: true, workerData: phase });
await once(probe, "message");
probe.unref();
const start = performance.now();
const imported = await importOfficeToChunkedPackage(input, store, options);
const loaded = performance.now();
Atomics.store(phase, 0, 1);
let reads = 0;
const read = store.readChunk.bind(store);
store.readChunk = (id) => {
  reads++;
  return read(id);
};
const outline = await readDocumentOutline(store);
const indexed = performance.now();
Atomics.store(phase, 0, 2);
assert.equal(reads, 0);
assert.equal(outline.kind, type);
assert.ok(outline.chunks.length);
if (!sample && kind === "xlsx") assert.equal(imported.cells, 10_000_000);
if (!sample && kind === "pptx") assert.equal(outline.slides.length, 500);
const exported = await exportChunkedPackageToOffice(store);
const saved = performance.now();
Atomics.store(phase, 0, 3);
const target = emptyChunkPackage(type, options.documentId);
const reopened = await importOfficeToChunkedPackage(
  exported.bytes,
  target,
  options,
);
const verified = performance.now();
probe.ref();
const result = once(probe, "message");
Atomics.store(phase, 0, phases.length);
const [sampled] = await result;
const after = await readDocumentOutline(target);
if (kind === "xlsx") assert.equal(reopened.cells, imported.cells);
if (kind === "pptx") assert.equal(after.slides.length, outline.slides.length);
if (kind === "docx")
  assert.equal(after.sections.length, outline.sections.length);

const report = {
  kind,
  sampled,
  rssPeakByPhase: Object.fromEntries(phases.map((name, i) => [name, sampled.rss[i]])),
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
