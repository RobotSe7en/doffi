// Default output is stdout + .cache only. Tracked acceptance text is opt-in.
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { cpus } from "node:os";
import { basename, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../packages/office/tests/docx-v3-complete-fixture.ts";
import { createWordV3EditorBrowser, measureWordV3Editor } from "./phase2-3-word-editor-benchmark.mjs";
import { wordStoreData } from "./word-v3-browser-harness.mjs";
const root = fileURLToPath(new URL("../", import.meta.url));
const defaultStress = "/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx";
async function imported(bytes, documentId) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId, blocksPerChunk: 20, tableRowsPerChunk: 32 }); return store;
}
export async function measureWordV3Complete(harness, store, source) {
  await harness.page.evaluate(async data => { window.completeStore = await window.wordV3Store(data); }, await wordStoreData(store));
  return harness.page.evaluate(async source => {
    const { createWordKernelSession } = window.wordV3, errors = [];
    window.__wordV3DigestCalls = 0;
    const start = performance.now(), session = createWordKernelSession({ actorId: "phase24-human", store: window.completeStore, clientOptions: { inlineFallback: true } });
    await session.open();
    const editor = window.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: window.wordV3Fonts }, onError: error => errors.push(String(error?.stack ?? error)) });
    let peakDom = 0; const sample = () => { peakDom = Math.max(peakDom, editor.canvas.element.shadowRoot.querySelectorAll("*").length + 1); };
    const observer = new MutationObserver(sample); observer.observe(editor.canvas.element.shadowRoot, { childList: true, subtree: true });
    try {
      await editor.ready; const coldMs = performance.now() - start; sample(); await editor.canvas.measureAll();
      const headings = session.readOutline(), fields = session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "fields").map(record => record.value) ?? []);
      const toc = fields.find(field => /^\s*TOC\b/i.test(field.instruction));
      if (!toc) throw new Error("The complex source must include a native TOC field.");
      const beforeToc = performance.now(), entries = await editor.fields.refreshToc(toc.nodeId); await editor.idle(); const tocMs = performance.now() - beforeToc;
      const first = headings[0]; if (!first) throw new Error("The complex source needs headings.");
      await editor.canvas.jumpToNode(first.nodeId, first.chunkId); await editor.idle();
      editor.selection.set({ chunkId: first.chunkId, nodeId: first.nodeId, offset: 0 }, { chunkId: first.chunkId, nodeId: first.nodeId, offset: 2 });
      const commentId = await editor.annotations.create("永久锚点验收"), originalAnchor = session.getAnnotations().find(value => value.annotationId === commentId).anchor;
      const replyId = await editor.annotations.reply(commentId, "线程回复验收");
      await session.insertText(first.nodeId, 0, "前".repeat(2000)); await session.deleteText(first.nodeId, 0, 1900); await editor.idle();
      await editor.canvas.jumpToPage(editor.canvas.layout.pageCount() - 1); await editor.canvas.syncViewport();
      await editor.annotations.open(commentId); await editor.idle();
      const comment = session.getAnnotations().find(value => value.annotationId === commentId), reply = session.getAnnotations().find(value => value.annotationId === replyId);
      const anchorsStable = JSON.stringify(comment.anchor) === JSON.stringify(originalAnchor) && comment.range?.from === 100 && comment.range?.to === 102;
      const threadVisible = reply.replyTo === commentId && !!editor.canvas.element.shadowRoot.querySelector('[data-word-v3-annotation-message="' + replyId + '"]');
      await editor.run(() => session.resolveAnnotation(commentId));
      const resolved = session.getAnnotations().find(value => value.annotationId === commentId).status === "resolved";
      const revisions = new Set(session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "revisions").map(record => record.value.revisionId ?? record.value.nodeId) ?? []));
      const beforeReview = performance.now(); await editor.commands.reviewRevisions("all", "accept"); await editor.idle(); const revisionsMs = performance.now() - beforeReview;
      const revisionCount = revisions.size, revisionRecordsAfter = session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "revisions") ?? []).length;
      const physicalPages = editor.canvas.layout.pageCount(), digestCalls = window.__wordV3DigestCalls; sample();
      const synthetic = source.startsWith("synthetic"), limits = { coldMs: 1500, tocMs: 1000, revisionsMs: 300, peakDom: 8000 };
      const result = { source, coldMs, tocMs, revisionsMs, tocEntries: entries.length, revisionCount, revisionRecordsAfter, physicalPages, anchorsStable, threadVisible, resolved, peakDom, digestCalls, errors, limits };
      result.passed = coldMs < limits.coldMs && tocMs < limits.tocMs && revisionsMs < limits.revisionsMs && peakDom < limits.peakDom && digestCalls === 0 && anchorsStable && threadVisible && resolved && revisionRecordsAfter === 0 && !errors.length && (!synthetic || entries.length >= 662 && revisionCount >= 220 && physicalPages >= 1500 && physicalPages <= 2000);
      return result;
    } finally { observer.disconnect(); await editor.dispose(); await session.dispose(); }
  }, source);
}
async function main() {
  const directory = resolve(root, ".cache/v3-phase2-4"); await mkdir(directory, { recursive: true });
  const sources = [{ name: "synthetic-complex-1760-pages", store: await imported(completeDocxV3Fixture({ headings: 662, revisions: 220, tableRows: 180, pages: 1760 }), "phase24-synthetic") }];
  const stress = process.env.DOFFI_STRESS_DOCX ?? defaultStress;
  if (existsSync(stress)) sources.push({ name: basename(stress), store: await imported(new Uint8Array(await readFile(stress)), "phase24-real") });
  else if (process.env.DOFFI_STRESS_DOCX) throw new Error("Explicit DOFFI_STRESS_DOCX is unavailable: " + stress);
  const results = []; let browserVersion;
  for (const source of sources) {
    const harness = await createWordV3EditorBrowser();
    try {
      browserVersion = harness.browser.version();
      const complete = await measureWordV3Complete(harness, source.store, source.name);
      const editor = await measureWordV3Editor(harness, source.store, source.name);
      results.push({ source: source.name, complete, editor, passed: complete.passed && editor.passed });
    } catch (error) { results.push({ source: source.name, passed: false, error: String(error?.stack ?? error) }); }
    finally { await harness.close(); }
  }
  const report = { measuredAt: new Date().toISOString(), runtime: process.version, cpu: cpus()[0]?.model, browserVersion, realOriginalMeasured: sources.length > 1,
    compatibility: "Chromium only; no OS IME, exact Chrome109/Firefox115 or native Office runtime claim", results, passed: results.every(result => result.passed) };
  await writeFile(resolve(directory, "metrics.json"), JSON.stringify(report, null, 2) + "\n");
  if (process.env.DOFFI_UPDATE_ACCEPTANCE === "1") {
    const path = resolve(root, "docs/v3-phase2-4-acceptance.md"), text = await readFile(path, "utf8"), marker = "<!-- phase2-4-measurements -->";
    const prefix = text.split(new RegExp("^" + marker + "$", "m"))[0];
    await writeFile(path, prefix.trimEnd() + "\n\n" + marker + "\n\n```json\n" + JSON.stringify(report, null, 2) + "\n```\n");
  }
  console.log(JSON.stringify(report, null, 2)); if (!report.passed) process.exitCode = 1;
}
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) await main();
