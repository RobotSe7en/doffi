// pnpm build:packages first. The original is never copied into the repository.
import { readFile, writeFile, readdir } from "node:fs/promises";
import { basename } from "node:path";
import { cpus } from "node:os";
import { createHash } from "node:crypto";
import { createWordDocument, createWordChunkPlan, openDocument, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { createWordV3Browser, wordStoreData, startWordV3MeasureTrace } from "./word-v3-browser-harness.mjs";
const encoder = new TextEncoder(), decoder = new TextDecoder();
const reportPath = process.env.DOFFI_WORD_V3_REPORT;
let previousReport;
if (reportPath) { try { previousReport = JSON.parse(await readFile(reportPath, "utf8")); } catch (error) { if (error.code !== "ENOENT") throw error; } }
const runtimeFiles = [...(await readdir("packages/render/src/word-v3")).filter(name => name.endsWith(".ts")).map(name => "packages/render/src/word-v3/" + name), "packages/render/src/word-numbering.ts", "packages/render/src/word-font-probe.ts", "packages/render/src/word-paragraph-marks.ts", "packages/core/src/chunk-package/schema.ts"].sort();
const runtimeHash = createHash("sha256");
for (const path of runtimeFiles) { runtimeHash.update(path + "\0"); runtimeHash.update(await readFile(path)); }
const runtimeSource = { files: runtimeFiles, sha256: runtimeHash.digest("hex") };
const benchmarkFiles = ["scripts/phase2-2-word-virtualization-benchmark.mjs", "scripts/word-v3-browser-harness.mjs"], benchmarkHash = createHash("sha256");
for (const path of benchmarkFiles) { benchmarkHash.update(path + "\0"); benchmarkHash.update(await readFile(path)); }
const benchmarkSource = { files: benchmarkFiles, sha256: benchmarkHash.digest("hex") };
async function synthetic() {
  const files = new Map(createWordDocument({ documentId: "word-v3-2000" }));
  files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: 2000 }, (_, i) => `<p data-node-id="p${i}" class="word-normal" style="break-before:page"><span data-node-id="r${i}">中文 ABC 第 ${i + 1} 页</span></p>`).join(""))));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 20 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return store;
}
const sources = [{ name: "synthetic-2000-pages", store: await synthetic() }];
const path = process.env.DOFFI_STRESS_DOCX;
if (path) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "word-v3-stress", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  const original = new Uint8Array(await readFile(path));
  await importDocxToChunkedPackage(original, store, { documentId: "word-v3-stress", blocksPerChunk: 20 });
  sources.push({ name: basename(path), store, originalBytes: original.length, originalSha256: createHash("sha256").update(original).digest("hex") });
}
const results = []; let fontEvidence, chromiumVersion;
for (const source of sources) {
  const harness = await createWordV3Browser();
  fontEvidence = harness.fontEvidence; chromiumVersion = await harness.browser.version();
  try {
    if (process.env.DOFFI_WORD_V3_DEBUG) harness.page.on("console", m => console.error(source.name, m.text()));
    const data = await wordStoreData(source.store);
    await harness.page.evaluate(async data => { window.preparedWordV3Store = await window.wordV3Store(data); }, data);
    const stopCalibration = await startWordV3MeasureTrace(harness.browser);
    await harness.page.evaluate(() => { performance.mark("doffi-word-v3-unit-start"); const start = performance.now(); while (performance.now() - start < 20) { /* known synchronous occupancy */ } performance.mark("doffi-word-v3-unit-end"); performance.clearMarks(); });
    const traceCalibration = await stopCalibration();
    if (traceCalibration.maxMeasureTaskMs < 18) throw new Error("Trace failed its 20 ms synchronous calibration.");
    const profiler = process.env.DOFFI_WORD_V3_PROFILE ? await harness.page.context().newCDPSession(harness.page) : undefined;
    if (profiler) { await profiler.send("Profiler.enable"); await profiler.send("Profiler.start"); }
    const stopTrace = await startWordV3MeasureTrace(harness.browser);
    const result = await harness.page.evaluate(async ({ name, fullMeasureLimitMs, debug }) => {
      const { createWordKernelSession, mountVirtualizedWordCanvas } = window.wordV3;
      const store = window.preparedWordV3Store, reads = [], media = [], slices = [], errors = [];
      const read = store.readChunk.bind(store), range = store.readRange.bind(store);
      store.readChunk = async id => { reads.push(id); return read(id); }; store.readRange = async (...args) => { media.push(args[0]); return range(...args); };
      const session = createWordKernelSession({ actorId: "benchmark", store, clientOptions: { inlineFallback: true } });
      window.__wordV3DigestCalls = 0;
      const start = performance.now(); await session.open();
      const canvas = mountVirtualizedWordCanvas(document.getElementById("host"), session, { fonts: window.wordV3Fonts, background: false, onUnitStart: () => { performance.mark("doffi-word-v3-unit-start"); performance.clearMarks("doffi-word-v3-unit-start"); }, onUnitEnd: () => { performance.mark("doffi-word-v3-unit-end"); performance.clearMarks("doffi-word-v3-unit-end"); }, onSlice: ms => slices.push(ms), onError: e => errors.push(e.message) });
      let peakDom = 0, peakRendererDom = 0, peakMeasureDom = 0;
      const rendererDom = () => canvas.element.shadowRoot.querySelectorAll("*").length + 1;
      const sample = () => {
        peakDom = Math.max(peakDom, canvas.stage.querySelectorAll("*").length);
        peakRendererDom = Math.max(peakRendererDom, rendererDom());
        peakMeasureDom = Math.max(peakMeasureDom, canvas.measurePool.element.querySelectorAll("*").length);
      };
      const observer = new MutationObserver(sample); observer.observe(canvas.element.shadowRoot, { childList: true, subtree: true });
      await canvas.ready; sample();
      const firstScreenMs = performance.now() - start, coldReads = [...reads], coldMediaReads = media.length; if (debug) console.debug("ready", firstScreenMs);
      const counts = { initial: canvas.stage.querySelectorAll("*").length }, connectedCounts = { initial: rendererDom() };
      const ids = canvas.layout.chunkIds, last = ids[ids.length - 1], middle = ids[Math.floor(ids.length / 2)];
      const middleNode = canvas.layout.descriptor(middle).topNodeIds[0];
      await canvas.jumpToNode(middleNode, middle); const coldMiddleDom = canvas.stage.querySelectorAll("*").length;
      const jumpStart = performance.now();
      await canvas.jumpToNode(canvas.layout.descriptor(last).topNodeIds[canvas.layout.descriptor(last).topNodeIds.length - 1], last);
      const jumpTailMs = performance.now() - jumpStart; const coldTailDom = canvas.stage.querySelectorAll("*").length;
      if (debug) console.debug("tail", jumpTailMs);
      const coldJumpPageCountEstimated = canvas.layout.pageCount();
      const coldTailOrdinalExact = canvas.layout.chunkIds.every(id => !canvas.layout.getChunk(id).estimated);
      const fullStart = performance.now(); await canvas.measureAll(); const fullMeasureMs = performance.now() - fullStart;
      if (debug) console.debug("full", fullMeasureMs);
      const pageCount = canvas.layout.pageCount();
      const middlePage = Math.floor(pageCount / 2);
      for (const page of [0, 1, 2, 3, 4, 5, 20, 100, middlePage - 2, middlePage - 1, middlePage]) {
        canvas.element.scrollTop = canvas.layout.scrollTopForPage(Math.max(0, Math.min(page, pageCount - 1)));
        canvas.element.dispatchEvent(new Event("scroll"));
        await new Promise(resolve => requestAnimationFrame(resolve)); await canvas.syncViewport(); sample();
      }
      counts.middle = canvas.stage.querySelectorAll("*").length; connectedCounts.middle = rendererDom();
      const warmJumpStart = performance.now(); await canvas.jumpToPage(pageCount - 1); const warmPageJumpTailMs = performance.now() - warmJumpStart;
      counts.tail = canvas.stage.querySelectorAll("*").length; connectedCounts.tail = rendererDom(); sample();
      const target = [...session.getChunk(last).nodes.values()].find(n => n.runs && !n.properties.continuationOf);
      const beforeEditReads = reads.length;
      if (target) { await session.insertText({ chunkId: last, nodeId: target.nodeId }, 0, "测"); await canvas.invalidateChunks([last]); }
      const editColdReads = reads.length - beforeEditReads;
      observer.disconnect();
      const fontSummary = new Map();
      for (const font of canvas.fontResolutions()) {
        const key = font.requestedFamily + "\u0000" + font.selectedFamily, previous = fontSummary.get(key);
        fontSummary.set(key, { requestedFamily: font.requestedFamily, selectedFamily: font.selectedFamily, substituted: font.substituted, glyphAuditComplete: font.glyphAuditComplete && (previous?.glyphAuditComplete ?? true), missingCharacterCount: Math.max(previous?.missingCharacterCount ?? 0, font.missingCharacters.length) });
      }
      const assetDigestCalls = window.__wordV3DigestCalls, maxSliceWallMs = Math.max(0, ...slices), pool = canvas.measurePool.element, stage = canvas.stage;
      canvas.dispose(); const disposed = { live: stage.childNodes.length, offscreen: pool.childNodes.length }; await session.dispose();
      return { name, firstScreenMs, coldReads, coldMediaReads, counts, connectedCounts, coldJumpCounts: { middle: coldMiddleDom, tail: coldTailDom }, peakDom, peakRendererDom, peakMeasureDom, jumpTailMs, warmPageJumpTailMs, jumpMode: "estimated scroll positions the target block/outline immediately; ordered background measurement converges exact global page ordinals", coldJumpPageCountEstimated, coldTailOrdinalExact, pageCount, fullMeasureMs, maxSliceWallMs, sliceCount: slices.length, assetDigestCalls, editColdReads, disposed, errors, fonts: [...fontSummary.values()],
        thresholds: { firstScreenMs: 150, peakDom: 8000, peakRendererDom: 8000, jumpTailMs: 200, warmPageJumpTailMs: 200, fullMeasureMs: fullMeasureLimitMs, maxMeasureTaskMs: 16, assetDigestCalls: 0, coldMediaReads: 0, editColdReads: 0 },
        passed: firstScreenMs < 150 && peakDom < 8000 && peakRendererDom < 8000 && jumpTailMs < 200 && warmPageJumpTailMs < 200 && fullMeasureMs < fullMeasureLimitMs && editColdReads === 0 && assetDigestCalls === 0 && coldMediaReads === 0 && disposed.live === 0 && disposed.offscreen === 0 && errors.length === 0,
      };
    }, { name: source.name, fullMeasureLimitMs: source.originalBytes ? 20000 : 4000, debug: Boolean(process.env.DOFFI_WORD_V3_DEBUG) });
    if (profiler) { const { profile } = await profiler.send("Profiler.stop"); await writeFile(".cache/" + source.name + ".cpuprofile.json", JSON.stringify(profile)); await profiler.detach(); }
    const trace = await stopTrace(); result.passed = result.passed && trace.maxMeasureTaskMs <= 16;
    const evidence = { ...result, trace, traceCalibration, ...(source.originalBytes ? { originalBytes: source.originalBytes, originalSha256: source.originalSha256 } : {}) };
    results.push(evidence); console.log(JSON.stringify(evidence, null, 2));
  } finally { await harness.close(); }
}
const report = { runtime: process.version, runtimeSource, benchmarkSource, browser: "Chromium (Playwright; local executable or pinned shell)", chromiumVersion, platform: process.platform, architecture: process.arch, cpu: cpus()[0]?.model, fonts: fontEvidence, measuredAt: new Date().toISOString(), sources: results, realOriginalMeasured: Boolean(path), passed: Boolean(path) && results.every(r => r.passed) };
if (previousReport) {
  report.baseline = previousReport.baseline ?? previousReport;
  if (previousReport.baseline) { const { baseline, previousRuns, ...sample } = previousReport; report.previousRuns = [...(previousRuns ?? []), sample]; }
}
if (reportPath) await writeFile(reportPath, JSON.stringify(report, null, 2) + "\n");
if (!report.passed) process.exitCode = 1;
