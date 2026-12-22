// Run with the production Playground build. Word reads the private original
// in place. The edited download lives only in Playwright's temporary store.
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { readFile, stat } from "node:fs/promises";
import { promisify } from "node:util";
import { preview } from "vite";
import { chromium } from "@playwright/test";
import {
  InMemoryChunkStore,
  createWordKernelSession,
  createPresentationKernelSession,
} from "@doffi/core";
import {
  exportChunkedPackageToPptx,
  importDocxToChunkedPackage,
  importPptxToChunkedPackage,
} from "@doffi/office";
import { resolveLocalBrowserOptions } from "../../../scripts/playwright.mjs";
import { presentationFixture } from "../../fidelity/shared/presentation-harness.mjs";

const kind = process.argv[2];
assert.ok(["word", "presentation"].includes(kind));
const isWord = kind === "word",
  ext = isWord ? "DOCX" : "PPTX",
  token = "DoffiRealEdit8";
const errors = [],
  report = { kind, errors, checkpoints: [] };
const stamp = () => performance.now();
const before = stamp();
let file;
if (isWord) {
  file = process.env.DOFFI_STRESS_DOCX;
  assert.ok(file, "Provide the original DOFFI_STRESS_DOCX in place.");
  report.inputBytes = (await stat(file)).size;
} else {
  const { store } = await presentationFixture(500, true);
  const { bytes } = await exportChunkedPackageToPptx(store);
  file = {
    name: "native-500.pptx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    buffer: Buffer.from(bytes),
  };
  report.inputBytes = bytes.length;
  report.sourceGenerationMs = stamp() - before;
}
const server = await preview({
  root: "apps/playground",
  configFile: false,
  preview: { host: "127.0.0.1", port: 0, open: false },
});
const browser = await chromium.launch({
  headless: true,
  ...resolveLocalBrowserOptions(),
});
const cdp = await browser.newBrowserCDPSession();
const page = await browser.newPage({
  viewport: { width: 1500, height: 940 },
  acceptDownloads: true,
});
const renderer = await page.context().newCDPSession(page);
page.setDefaultTimeout(120000);
page.on("pageerror", (error) => errors.push(error.message));
let sampling = false,
  peak = 0,
  count = 0,
  phase = "start";
const peaks = {}, rendererPeaks = {};
async function sample() {
  if (sampling) return;
  sampling = true;
  const label = phase;
  try {
    const { processInfo } = await cdp.send("SystemInfo.getProcessInfo");
    const ids = processInfo.map((p) => p.id).filter((id) => id > 0);
    const { stdout } = await promisify(execFile)("ps", [
      "-o",
      "pid=,rss=",
      "-p",
      ids.join(","),
    ]);
    // Dedicated Workers share renderer processes with the document. Report
    // process RSS (including Worker heaps), not a fictitious per-thread RSS.
    const rendererIds = new Set(processInfo.filter(p => p.type === "renderer").map(p => p.id));
    let rss = 0, renderers = 0;
    for (const row of stdout.trim().split("\n")) {
      const [pid, kib] = row.trim().split(/\s+/).map(Number);
      rss += kib * 1024;
      if (rendererIds.has(pid)) renderers += kib * 1024;
    }
    rendererPeaks[label] = Math.max(rendererPeaks[label] ?? 0, renderers);
    peak = Math.max(peak, rss);
    peaks[label] = Math.max(peaks[label] ?? 0, rss);
    count++;
  } finally {
    sampling = false;
  }
}
const timer = setInterval(
  () => void sample().catch((e) => errors.push(e.message)),
  200,
);
async function checkpoint(label) {
  phase = label;
  await page.evaluate(name => window.nativeMarks.push([name, performance.now()]), label);
  const { usedSize, backingStorageSize } = await renderer.send(
    "Runtime.getHeapUsage",
  );
  report.checkpoints.push({
    label,
    usedSize,
    backingStorageSize,
    node: process.memoryUsage(),
  });
}
async function wordEdit() {
  await page.locator("[data-doffi-word-canvas]").evaluate((host) => {
    const root = host.shadowRoot,
      stage = root.querySelector('[role="textbox"]');
    const walker = document.createTreeWalker(
      stage.querySelector(".doffi-word-body"),
      NodeFilter.SHOW_TEXT,
    );
    let node;
    while ((node = walker.nextNode())) {
      if (
        node.textContent.trim() &&
        node.parentElement.closest("[data-word-source-node]") &&
        !node.parentElement.closest('[contenteditable="false"]')
      )
        break;
    }
    if (!node) throw new Error("No editable Word body text.");
    stage.focus();
    const range = document.createRange();
    range.setStart(node, 0);
    range.collapse(true);
    const selection = root.getSelection();
    selection.removeAllRanges();
    selection.addRange(range);
    document.dispatchEvent(new Event("selectionchange"));
  });
  await page.keyboard.insertText(token);
  await page.waitForFunction(
    (value) =>
      document
        .querySelector("[data-doffi-word-canvas]")
        ?.shadowRoot?.textContent.includes(value),
    token,
  );
}
async function slideEdit() {
  await page
    .locator('.doffi-presentation-stage [data-presentation-object="text"]')
    .first()
    .dblclick();
  await page.locator('[data-presentation-editing="true"]').fill(token);
  await page.keyboard.press("Escape");
  await page
    .locator(".doffi-presentation-stage")
    .getByText(token, { exact: true })
    .first()
    .waitFor();
}
async function strictReopen(bytes) {
  const documentId = "native-reopen";
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId,
    kind: isWord ? "document" : "presentation",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  const start = stamp();
  const { manifest } = isWord
    ? await importDocxToChunkedPackage(bytes, store, {
        documentId,
        unsupportedContent: "reject",
      })
    : await importPptxToChunkedPackage(bytes, store, {
        documentId,
        mode: "strict",
      });
  report.strictDecodeMs = stamp() - start;
  report.outputChunks = Object.keys(manifest.chunkIndex).length;
  const session = (
    isWord ? createWordKernelSession : createPresentationKernelSession
  )({
    actorId: "verify-native",
    store,
    clientOptions: { inlineFallback: true },
  });
  try {
    await session.open();
    const chunkId = isWord
      ? session
          .getStyles()
          .word.chunks.find((c) => c.sectionIndex !== undefined).chunkId
      : session.getSlides()[0].chunkId;
    if (!isWord) assert.equal(session.getSlides().length, 500);
    await session.ensureChunksLoaded([chunkId]);
    const view = isWord ? session.getChunk(chunkId) : session.getSlide(chunkId);
    assert.ok(
      [...view.nodes.values()].some((n) => n.text?.includes(token)),
      "The first native editing target did not retain its text.",
    );
    report.strictReopenAndVerifyMs = stamp() - start;
    report.checkedChunk = chunkId;
    report.strictReopened = true;
  } finally {
    await session.dispose();
  }
}
try {
  await page.addInitScript(() => {
    window.nativeTasks = [];
    window.nativeMarks = [];
    window.nativeCodecs = [];
    const observe = entries => window.nativeTasks.push(...entries.getEntries().map(t => [t.startTime, t.duration]));
    new PerformanceObserver(observe).observe({ type: "longtask" });
    // Record host storage time from Worker request receipt to the host reply.
    window.Worker = class extends Worker {
      constructor(...args) {
        super(...args);
        this.addEventListener("message", ({ data }) => {
          if (this.codec && data.kind === "store") this.pending.set(data.id, [data.method, performance.now()]);
        });
      }
      postMessage(data, ...args) {
        if (["doffi/docx/1", "doffi/pptx/1"].includes(data?.protocol)) {
          if (data.kind === "import" || data.kind === "export") {
            this.pending = new Map();
            this.codec = { protocol: data.protocol, kind: data.kind, start: performance.now(), methods: {} };
            window.nativeCodecs.push(this.codec);
          } else if (data.kind === "reply") {
            const [method, start] = this.pending.get(data.id);
            this.pending.delete(data.id);
            const duration = performance.now() - start;
            const stats = this.codec.methods[method] ??= { count: 0, totalMs: 0, longestMs: 0 };
            stats.count++;
            stats.totalMs += duration;
            stats.longestMs = Math.max(stats.longestMs, duration);
          }
        }
        return super.postMessage(data, ...args);
      }
      terminate() {
        if (this.codec) {
          this.codec.elapsedMs = performance.now() - this.codec.start;
          this.codec.pending = this.pending.size;
        }
        return super.terminate();
      }
    };
  });
  await page.goto(server.resolvedUrls.local[0]);
  await checkpoint("open");
  const start = stamp();
  await page.locator('input[type="file"]').first().setInputFiles(file);
  await page.waitForFunction((word) => {
    if (document.querySelector('[role="alert"]')) return true;
    if (!document.querySelector('header button[aria-label="返回首页"]:enabled'))
      return false;
    return word
      ? document
          .querySelector("[data-doffi-word-canvas]")
          ?.shadowRoot?.querySelector(
            '[role="textbox"][contenteditable="true"] .doffi-word-body [data-word-source-node]',
          )
      : document
          .querySelector(".doffi-presentation-stage")
          ?.shadowRoot?.querySelector('[data-presentation-object="text"]');
  }, isWord);
  assert.deepEqual(await page.getByRole("alert").allTextContents(), []);
  report.openToEditableMs = stamp() - start;
  await checkpoint("edit");
  const input = stamp();
  if (isWord) await wordEdit();
  else await slideEdit();
  report.firstInputMs = stamp() - input;
  await checkpoint("save");
  const save = stamp();
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "下载 " + ext, exact: true }).click();
  const result = await download;
  const path = await result.path();
  report.saveMs = stamp() - save;
  const bytes = await readFile(path);
  report.savedBytes = bytes.length;
  await checkpoint("strict");
  await strictReopen(bytes);
  await checkpoint("done");
  report.longTasks = await page.evaluate(() => Object.fromEntries(
    window.nativeMarks.map(([name, start], i) => [name, window.nativeTasks
      .filter(([t]) => t >= start && t < (window.nativeMarks[i + 1]?.[1] ?? Infinity))
      .map(([, duration]) => duration)]),
  ));
  report.longestMs = Math.max(0, ...Object.values(report.longTasks).flat());
  report.codecs = await page.evaluate(() => window.nativeCodecs);
  assert.deepEqual(report.codecs.map(c => c.kind), ["import", "export"]);
  for (const codec of report.codecs) {
    assert.equal(codec.protocol, isWord ? "doffi/docx/1" : "doffi/pptx/1");
    assert.equal(codec.pending, 0);
    assert.ok(codec.elapsedMs > 0);
  }
  assert.ok(report.codecs[0].methods.commitChunkSnapshot.count > 0);
  assert.ok(report.codecs[1].methods.readChunk.count > 0);
  assert.ok(peak > 0 && count > 0);
  assert.deepEqual(errors, []);
} catch (error) {
  report.alert = await page.getByRole("alert").allTextContents();
  throw error;
} finally {
  clearInterval(timer);
  console.log(
    JSON.stringify({
      ...report,
      browser: browser.version(),
      rssSumPeak: peak,
      rssPeakByPhase: peaks,
      rendererRssPeakByPhase: rendererPeaks,
      rssSamples: count,
      nodeProcessHighWaterMarkBytes: process.resourceUsage().maxRSS * 1024,
    }),
  );
  await browser.close();
  await server.close();
}
