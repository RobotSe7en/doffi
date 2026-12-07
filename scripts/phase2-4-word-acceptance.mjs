// Default output is stdout + .cache only. Tracked acceptance text is opt-in.
import { existsSync } from "node:fs";
import { mkdir, readFile, writeFile, rm } from "node:fs/promises";
import { createRequire } from "node:module";
import { cpus } from "node:os";
import { basename, resolve } from "node:path";
import { build } from "vite";
import { fileURLToPath, pathToFileURL } from "node:url";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../packages/office/tests/docx-v3-complete-fixture.ts";
import { createWordV3EditorBrowser, measureWordV3Editor } from "./phase2-3-word-editor-benchmark.mjs";
import { wordStoreData } from "./word-v3-browser-harness.mjs";
const root = fileURLToPath(new URL("../", import.meta.url));
const defaultStress = "/Users/danny/.gemini/antigravity/brain/4a4512f0-8dc4-43b2-be06-f095a3903f0e/scratch/stress-600p.docx";
/** Explicit development-only source mirror. Normal final acceptance uses the
 * merged package graph; the mirror never changes controlled Core files. */
export async function createWordV3AcceptanceBrowser() {
  const harness = await createWordV3EditorBrowser(), mirror = process.env.DOFFI_WORD_V3_STAGED_CORE;
  const directory = resolve(root, ".cache/phase2-4-core-" + process.pid + "-" + Math.random().toString(36).slice(2));
  try {
    await mkdir(directory, { recursive: true });
    const entry = resolve(directory, "entry.ts");
    await writeFile(entry, `import * as core from "@doffi/core";import * as render from ${JSON.stringify(resolve(root, "packages/render/src/word-v3/index.ts"))};import * as editor from ${JSON.stringify(resolve(root, "packages/editor/src/word-v3/index.ts"))};import * as office from "@doffi/office";Object.assign(window,{wordV3:{...window.wordV3,...core,...render},WordV3Editor:editor,wordV3Office:office});`);
    let instrumented = false;
    await build({ configFile: false, logLevel: "error", resolve: { alias: { "@doffi/core": mirror ? resolve(mirror, "index.ts") : resolve(root, "packages/core/src/index.ts"), "@doffi/office": resolve(root, "packages/office/src/index.ts"), "@doffi/render": resolve(root, "packages/render/src/index.ts") } }, plugins: [{ name: "staged-word-digest", transform(code, id) { if (/[/\\]document[/\\]assets\.(?:ts|js)$/.test(id) && /export function assetDigest\(/.test(code)) { instrumented = true; return code.replace(/(export function assetDigest\([^)]*\)[^{]*\{)/, "$1 globalThis.__wordV3DigestCalls=(globalThis.__wordV3DigestCalls||0)+1;"); } return null; } }], build: { target: "es2019", minify: false, outDir: resolve(directory, "dist"), lib: { entry, formats: ["iife"], name: "WordV3Staged", fileName: () => "staged.js" } } });
    if (!instrumented) throw new Error("The actual assetDigest implementation was not instrumented.");
    await harness.page.addScriptTag({ content: await readFile(resolve(directory, "dist/staged.js"), "utf8") });
    const calibration = await harness.page.evaluate(() => { const before = window.__wordV3DigestCalls ?? 0; window.wordV3.createAssetDescriptor("assets/probe.json", "application/json", new Uint8Array([123, 125])); return window.__wordV3DigestCalls - before; });
    if (calibration !== 1) throw new Error("The actual assetDigest probe did not observe exactly one boundary hash.");
    return { ...harness, async close() { await harness.close(); await rm(directory, { recursive: true, force: true }); } };
  } catch (error) { await harness.close(); await rm(directory, { recursive: true, force: true }); throw error; }
}
async function imported(bytes, documentId) {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(bytes, store, { documentId, blocksPerChunk: 20, tableRowsPerChunk: 32 }); return store;
}
export async function measureWordV3Complete(harness, store, source, options = {}) {
  await harness.page.evaluate(async data => { window.completeStore = await window.wordV3Store(data); }, await wordStoreData(store));
  return harness.page.evaluate(async ({ source, requiresToc }) => {
    const { createWordKernelSession } = window.wordV3, errors = [];
    window.__wordV3DigestCalls = 0;
    const start = performance.now(), session = createWordKernelSession({ actorId: "phase24-human", store: window.completeStore, clientOptions: { inlineFallback: true } });
    await session.open();
    const editor = window.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: window.wordV3Fonts }, onError: error => errors.push(String(error?.stack ?? error)) });
    let peakDom = 0; const sample = () => { peakDom = Math.max(peakDom, editor.canvas.element.shadowRoot.querySelectorAll("*").length + 1); };
    const observer = new MutationObserver(sample); observer.observe(editor.canvas.element.shadowRoot, { childList: true, subtree: true });
    try {
      await editor.ready; const coldMs = performance.now() - start; sample(); await editor.canvas.measureAll();
      const headings = session.readOutline(), fields = [...session.getStyles().word.metadata.word.fields, ...session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "fields").map(record => record.value) ?? [])];
      const toc = fields.find(field => /^\s*TOC\b/i.test(field.instruction));
      if (!toc && requiresToc) throw new Error("The complex source must include a native TOC field.");
      const beforeToc = performance.now(), entries = toc ? await editor.fields.refreshToc(toc.nodeId) : []; await editor.idle(); const tocMs = toc ? performance.now() - beforeToc : null;
      const first = headings.find(heading => heading.title.length >= 2); if (!first) throw new Error("The complex source needs headings.");
      await editor.canvas.jumpToNode(first.nodeId, first.chunkId); await editor.idle();
      const beforeNode = session.getChunk(first.chunkId).nodes.get(first.nodeId), beforeText = beforeNode.text;
      if (typeof beforeText !== "string") throw new Error("Style/merge timing needs a text heading.");
      const beforeStyle = performance.now(); await editor.commands.setParagraphStyle(first.nodeId, "正文"); await editor.idle(); const styleMs = performance.now() - beforeStyle;
      if (!await editor.commands.undo()) throw new Error("Style timing must restore the original heading through undo.");
      await editor.idle();
      const restoredStyle = session.getChunk(first.chunkId).nodes.get(first.nodeId), styleRestored = restoredStyle.tagName === beforeNode.tagName && restoredStyle.attributes["data-word-style"] === beforeNode.attributes["data-word-style"];
      const splitNodeId = await editor.run(() => session.splitParagraph(first.nodeId, 2)); await editor.idle();
      const beforeMerge = performance.now(); await editor.run(() => session.mergeParagraphs(first.nodeId, splitNodeId)); await editor.idle(); const mergeMs = performance.now() - beforeMerge;
      const mergeTextRestored = session.getChunk(first.chunkId).nodes.get(first.nodeId).text === beforeText;
      editor.selection.set({ chunkId: first.chunkId, nodeId: first.nodeId, offset: 0 }, { chunkId: first.chunkId, nodeId: first.nodeId, offset: [...first.title].slice(0, 2).join("").length });
      const commentId = await editor.annotations.create("永久锚点验收"), originalAnchor = session.getAnnotations().find(value => value.annotationId === commentId).anchor;
      const replyId = await editor.annotations.reply(commentId, "线程回复验收");
      await session.insertText(first.nodeId, 0, "前".repeat(2000)); await session.deleteText(first.nodeId, 0, 1900); await editor.idle();
      await editor.canvas.jumpToPage(editor.canvas.layout.pageCount() - 1); await editor.canvas.syncViewport();
      await editor.annotations.open(commentId); await editor.idle();
      const comment = session.getAnnotations().find(value => value.annotationId === commentId), reply = session.getAnnotations().find(value => value.annotationId === replyId);
      const anchorsStable = JSON.stringify(comment.anchor) === JSON.stringify(originalAnchor) && comment.range?.from === 100 && comment.range?.to === 100 + [...first.title].slice(0, 2).join("").length;
      const threadVisible = reply.replyTo === commentId && !!editor.canvas.element.shadowRoot.querySelector('[data-word-v3-annotation-message="' + replyId + '"]');
      await editor.run(() => session.resolveAnnotation(commentId));
      const resolved = session.getAnnotations().find(value => value.annotationId === commentId).status === "resolved";
      const revisions = new Set(session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "revisions").map(record => record.value.revisionId ?? record.value.nodeId) ?? []));
      const beforeReview = performance.now(); await editor.commands.reviewRevisions("all", "accept"); await editor.idle(); const revisionsMs = performance.now() - beforeReview;
      const revisionCount = revisions.size, revisionRecordsAfter = session.loadedChunkIds.flatMap(id => session.getChunk(id)?.records.filter(record => record.field === "revisions") ?? []).length;
      const physicalPages = editor.canvas.layout.pageCount(), digestCalls = window.__wordV3DigestCalls; sample();
      const synthetic = source.startsWith("synthetic"), limits = { coldMs: 1500, tocMs: 1000, styleMs: 50, mergeMs: 50, revisionsMs: 300, peakDom: 8000 };
      const result = { source, coldMs, tocMs, tocApplicable: !!toc, styleMs, mergeMs, styleRestored, mergeTextRestored, revisionsMs, tocEntries: entries.length, revisionCount, revisionRecordsAfter, physicalPages, anchorsStable, threadVisible, resolved, peakDom, digestCalls, errors, limits };
      result.passed = coldMs < limits.coldMs && (tocMs === null ? !requiresToc : tocMs < limits.tocMs) && styleMs < limits.styleMs && mergeMs < limits.mergeMs && styleRestored && mergeTextRestored && revisionsMs < limits.revisionsMs && peakDom < limits.peakDom && digestCalls === 0 && anchorsStable && threadVisible && resolved && revisionRecordsAfter === 0 && !errors.length && (!synthetic || entries.length >= 662 && revisionCount >= 220 && physicalPages >= 1500 && physicalPages <= 2000);
      return result;
    } finally { observer.disconnect(); await editor.dispose(); await session.dispose(); }
  }, { source, requiresToc: options.requiresToc ?? true });
}
async function main() {
  const directory = resolve(root, ".cache/v3-phase2-4"); await mkdir(directory, { recursive: true });
  const sources = [{ name: "synthetic-complex-1760-pages", store: await imported(completeDocxV3Fixture({ headings: 662, revisions: 220, tableRows: 180, pages: 1760, complexToc: true, images: true, preface: true }), "phase24-synthetic"), requiresToc: true, variant: "native complex begin/end TOC with nested PAGEREF caches" }];
  const stress = process.env.DOFFI_STRESS_DOCX ?? defaultStress;
  if (existsSync(stress)) {
    const originalBytes = new Uint8Array(await readFile(stress)), originalStore = await imported(originalBytes, "phase24-real");
    sources.push({ name: basename(stress), store: originalStore, requiresToc: false, variant: "unmodified original; no native TOC is assumed" });
    const session = createWordKernelSession({ actorId: "toc-fixture", store: originalStore, clientOptions: { inlineFallback: true } }); await session.open();
    const headings = session.readOutline(); await session.dispose();
    const { unzipSync, zipSync, strFromU8, strToU8 } = createRequire(new URL("../packages/office/package.json", import.meta.url))("fflate"), files = unzipSync(originalBytes), escape = value => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const rows = headings.map((heading, index) => '<w:r><w:t>' + escape(heading.title) + '</w:t></w:r><w:fldSimple w:instr=" PAGEREF _V3' + index + ' "><w:r><w:t>0</w:t></w:r></w:fldSimple>');
    if (!rows.length) throw new Error("The real TOC variant needs source headings.");
    const tocXml = '<w:p><w:r><w:t>Word v3 正文压力验收（TOC内存变体）</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> TOC \\o "1-3" \\h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' + rows[0] + '</w:p>' + rows.slice(1).map(row => '<w:p>' + row + '</w:p>').join('') + '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    files["word/document.xml"] = strToU8(strFromU8(files["word/document.xml"]).replace(/<w:body(?:\s[^>]*)?>/, match => match + tocXml));
    sources.push({ name: basename(stress) + ":in-memory-native-TOC-variant", store: await imported(zipSync(files), "phase24-real-toc"), requiresToc: true, variant: "explicit authorized in-memory native TOC insertion and plain preface; original file remains untouched", originalHeadingCount: headings.length });
  }
  else if (process.env.DOFFI_STRESS_DOCX) throw new Error("Explicit DOFFI_STRESS_DOCX is unavailable: " + stress);
  const results = []; let browserVersion;
  for (const source of sources) {
    const harness = await createWordV3AcceptanceBrowser();
    try {
      browserVersion = harness.browser.version();
      const complete = await measureWordV3Complete(harness, source.store, source.name, { requiresToc: source.requiresToc });
      const editor = await measureWordV3Editor(harness, source.store, source.name);
      results.push({ source: source.name, variant: source.variant, ...(source.originalHeadingCount === undefined ? {} : { originalHeadingCount: source.originalHeadingCount }), complete, editor, passed: complete.passed && editor.passed });
    } catch (error) { results.push({ source: source.name, passed: false, error: String(error?.stack ?? error) }); }
    finally { await harness.close(); }
  }
  const report = { measuredAt: new Date().toISOString(), runtime: process.version, cpu: cpus()[0]?.model, browserVersion, realOriginalMeasured: sources.length > 1, stagedCore: !!process.env.DOFFI_WORD_V3_STAGED_CORE,
    compatibility: "Chromium only; no OS IME, exact Chrome109/Firefox115 or native Office runtime claim", results, passed: results.every(result => result.passed) };
  await writeFile(resolve(directory, "metrics.json"), JSON.stringify(report, null, 2) + "\n");
  if (process.env.DOFFI_UPDATE_ACCEPTANCE === "1") {
    const path = resolve(root, "docs/v3-phase2-4-acceptance.md"), text = await readFile(path, "utf8"), marker = "<!-- phase2-4-measurements -->", endMarker = "<!-- /phase2-4-measurements -->";
    const start = new RegExp("^" + marker + "$", "m").exec(text), end = new RegExp("^" + endMarker + "$", "m").exec(text);
    if (!start || !end || end.index <= start.index) throw new Error("The acceptance document needs bounded measurement markers.");
    await writeFile(path, text.slice(0, start.index + marker.length) + "\n\n```json\n" + JSON.stringify(report, null, 2) + "\n```\n\n" + text.slice(end.index));
  }
  console.log(JSON.stringify(report, null, 2)); if (!report.passed) process.exitCode = 1;
}
if (process.argv[1] && import.meta.url === pathToFileURL(resolve(process.argv[1])).href) await main();
