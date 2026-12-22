import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
// Shared by the Phase 2.2 benchmark and real Chromium integration tests.
import { build } from "vite";
import { chromium } from "@playwright/test";
import { createServer } from "node:http";
import { mkdir, readFile, writeFile, rm } from "node:fs/promises";
import { existsSync } from "node:fs";
import { resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { decodeChunkManifest } from "@doffi/core";
const root = fileURLToPath(new URL("../../../", import.meta.url));
export async function wordStoreData(store) {
  const manifest = await store.readManifest(), decoded = decodeChunkManifest(manifest), styles = await store.readStyles();
  const chunks = await Promise.all(Object.keys(decoded.chunkIndex).map(async id => [id, Buffer.from((await store.readChunk(id)).snapshot).toString("base64"), decoded.chunkIndex[id].compactedClock ?? 0]));
  const assets = await Promise.all(Object.entries(decoded.assetIndex).map(async ([sha, info]) => [Buffer.from(await store.readRange(sha, 0, info.byteLength)).toString("base64"), info.mimeType]));
  return { manifest: Buffer.from(manifest).toString("base64"), styles, chunks, assets };
}
export async function createWordV3Browser() {
  const dir = resolve(root, ".cache/phase2-2-browser-" + process.pid + "-" + Math.random().toString(36).slice(2));
  await mkdir(dir, { recursive: true });
  const entry = resolve(dir, "entry.ts");
  await writeFile(entry, `import * as sdk from ${JSON.stringify(resolve(root, "packages/core/src/index.ts"))}; import * as source from ${JSON.stringify(resolve(root, "packages/core/src/internal.ts"))}; const core = { ...sdk, ...source };\nimport * as render from ${JSON.stringify(resolve(root, "packages/render/src/word-v3/index.ts"))};\nimport * as dom from ${JSON.stringify(resolve(root, "packages/render/src/word-v3/chunk-dom.ts"))};\nimport * as measure from ${JSON.stringify(resolve(root, "packages/render/src/word-v3/measure-pool.ts"))};\nObject.assign(window,{wordV3:{...core,...render,...dom,...measure}});`);
  let instrumented = false;
  await build({ configFile: false, logLevel: "error", plugins: [{ name: "word-v3-digest-counter", transform(code, id) {
    if (/[/\\]document[/\\]assets\.(?:ts|js)$/.test(id) && /export function assetDigest\(/.test(code)) {
      instrumented = true;
      return code.replace(/(export function assetDigest\([^)]*\)[^{]*\{)/, "$1 globalThis.__wordV3DigestCalls = (globalThis.__wordV3DigestCalls || 0) + 1;");
    }
    return null;
  } }], build: { target: "es2019", minify: false, outDir: resolve(dir, "dist"), lib: { entry, formats: ["iife"], name: "WordV3Test", fileName: () => "test.js" } } });
  if (!instrumented) throw new Error("The real assetDigest function was not instrumented.");
  const script = await readFile(resolve(dir, "dist/test.js"));
  const fontPaths = [], fontDefinitions = [], fontEvidence = [];
  const fallbackAliases = {
    "Doffi Serif SC": ["宋体", "SimSun", "Noto Serif CJK SC"],
    "Doffi Sans SC": ["黑体", "SimHei", "Microsoft YaHei", "Calibri", "Liberation Serif", "Noto Sans CJK SC"],
    "Doffi Fangsong SC": ["仿宋", "FangSong"], "Doffi Kai SC": ["楷体", "KaiTi"],
  };
  for (const [base, local] of [["apps/playground/src/assets/word-fonts", false], ["fonts/local", true]]) {
    const manifestPath = resolve(root, base, "sources.json"); if (!existsSync(manifestPath)) continue;
    const manifest = JSON.parse(await readFile(manifestPath, "utf8"));
    for (const font of manifest.fonts) {
      if (!/^[A-Za-z0-9._-]+\.(?:woff2?|[ot]tf)$/.test(font.file)) throw new Error("Invalid local font path.");
      const path = resolve(root, base, font.file); if (!existsSync(path)) continue;
      const index = fontPaths.push(path) - 1;
      fontDefinitions.push({ family: font.family, aliases: font.aliases ?? fallbackAliases[font.family] ?? [], weight: font.weight ?? "400", style: local ? font.style ?? "normal" : "normal", equivalentAliases: local, fallbackOnly: !local, route: "/font/" + index });
      fontEvidence.push({ family: font.family, file: base + "/" + font.file, sha256: font.sha256, local, version: font.version, source: font.source ?? manifest.source, license: font.license, weight: font.weight ?? "400", style: local ? font.style ?? "normal" : "normal" });
    }
  }
  const server = createServer((request, response) => {
    if (/^\/font\/\d+$/.test(request.url ?? "")) {
      const path = fontPaths[Number(request.url.slice(6))];
      if (!path) { response.statusCode = 404; response.end(); return; }
      response.setHeader("Content-Type", path.endsWith("woff2") ? "font/woff2" : "font/woff");
      void readFile(path).then(bytes => response.end(bytes), () => { response.statusCode = 500; response.end(); }); return;
    }
    response.setHeader("Content-Type", request.url === "/test.js" ? "text/javascript; charset=utf-8" : "text/html; charset=utf-8");
    response.end(request.url === "/test.js" ? script : '<!doctype html><meta charset="utf-8"><div id="host" style="height:700px;width:1000px"></div><script src="/test.js"></script>');
  });
  await new Promise((yes, no) => { server.once("error", no); server.listen(0, "127.0.0.1", yes); });
  const executablePath = resolveLocalBrowserExecutable();
  let browser;
  try {
    browser = await chromium.launch({ headless: true, ...(executablePath ? { executablePath } : {}) });
    const page = await browser.newPage({ viewport: { width: 1280, height: 900 } });
    await page.goto("http://127.0.0.1:" + server.address().port);
    await page.evaluate(fontDefinitions => {
      window.wordV3Fonts = fontDefinitions.map(({ route, ...definition }) => ({ ...definition, load: () => fetch(route).then(r => r.arrayBuffer()) }));
      window.wordV3Store = async data => {
        const { InMemoryChunkStore } = window.wordV3, bytes = value => Uint8Array.from(atob(value), c => c.charCodeAt(0));
        const store = new InMemoryChunkStore(bytes(data.manifest));
        await store.writeStyles(data.styles.tokens, data.styles.themeCss);
        for (const [id, raw, clock] of data.chunks) await store.commitChunkSnapshot(id, bytes(raw), clock);
        for (const [raw, mime] of data.assets) await store.putAsset(bytes(raw), mime);
        return store;
      };
    }, fontDefinitions);
    return { page, browser, fontEvidence, async close() { await browser.close(); await new Promise(r => server.close(r)); await rm(dir, { recursive: true, force: true }); } };
  } catch (error) { await browser?.close(); await new Promise(r => server.close(r)); await rm(dir, { recursive: true, force: true }); throw error; }
}

/** Trace complete renderer tasks intersecting a pool unit. A task's wall time
 * is actual main-thread occupancy; asynchronous font/network waits between
 * tasks do not inflate it. Whole intersecting tasks are kept conservatively. */
export async function startWordV3MeasureTrace(browser) {
  const client = await browser.newBrowserCDPSession(), tasks = [], marks = [], rendererThreads = new Set();
  client.on("Tracing.dataCollected", ({ value }) => {
    for (const event of value) {
      const key = event.pid + ":" + event.tid;
      if (event.name === "thread_name" && event.args?.name === "CrRendererMain") rendererThreads.add(key);
      if (event.name === "ThreadControllerImpl::RunTask" && event.ph === "X" && event.dur > 0) tasks.push({ key, start: event.ts, end: event.ts + event.dur, duration: event.dur });
      if (event.name === "doffi-word-v3-unit-start" || event.name === "doffi-word-v3-unit-end") marks.push({ key, time: event.ts, start: event.name.endsWith("start") });
    }
  });
  const complete = new Promise(resolve => client.once("Tracing.tracingComplete", resolve));
  await client.send("Tracing.start", { categories: "toplevel,blink.user_timing", transferMode: "ReportEvents" });
  return async () => {
    await client.send("Tracing.end"); await complete; await client.detach();
    const open = new Map(), intervals = new Map();
    for (const mark of marks.sort((a, b) => a.time - b.time)) {
      if (!rendererThreads.has(mark.key)) continue;
      if (mark.start) open.set(mark.key, mark.time);
      else if (open.has(mark.key)) {
        const ranges = intervals.get(mark.key) ?? []; ranges.push({ start: open.get(mark.key), end: mark.time }); intervals.set(mark.key, ranges); open.delete(mark.key);
      }
    }
    let maxMeasureTaskMs = 0, measuredTasks = 0; const intersectingTasks = [];
    for (const task of tasks) {
      const ranges = intervals.get(task.key); if (!ranges) continue;
      let low = 0, high = ranges.length;
      while (low < high) { const middle = (low + high) >>> 1; if (ranges[middle].end < task.start) low = middle + 1; else high = middle; }
      if (ranges[low] && ranges[low].start <= task.end) { maxMeasureTaskMs = Math.max(maxMeasureTaskMs, task.duration / 1000); measuredTasks++; intersectingTasks.push(task); }
    }
    if (!measuredTasks) throw new Error("No renderer measurement task was captured; refusing a zero-duration result.");
    return { maxMeasureTaskMs, measuredTasks, longestTasks: intersectingTasks.sort((a,b)=>b.duration-a.duration).slice(0,10), measuredUnits: [...intervals.values()].reduce((n, ranges) => n + ranges.length, 0), scope: "whole CrRendererMain RunTask events intersecting a measure-pool unit; includes kernel reads and font callbacks, excludes asynchronous waiting" };
  };
}
