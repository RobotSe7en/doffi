/** Test-only extended run, separate from the official Word timing gates.
 * After build:packages, run node packages/editor/tests/word-v3-long-session.ts.
 * --smoke checks instrumentation on 90 pages and never emits a 3000-page result.
 */
import assert from "node:assert/strict";
import { createWordV3AcceptanceBrowser } from "../../../scripts/phase2-4-word-acceptance.mjs";
import { syntheticWordV3EditorStore } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

const smoke = process.argv.includes("--smoke"),
  pages = smoke ? 90 : 3000;
const data = await wordStoreData(await syntheticWordV3EditorStore(pages));
const browser = await createWordV3AcceptanceBrowser(),
  { page } = browser;
const errors: string[] = [];
page.on("pageerror", (e: Error) => errors.push(e.message));
const samples: Record<string, unknown>[] = [];
const input: number[] = [],
  undo: number[] = [],
  redo: number[] = [],
  browse: number[] = [],
  switchView: number[] = [];
const summary = (values: number[]) => {
  const sorted = [...values].sort((a, b) => a - b);
  return {
    count: values.length,
    maxMs: sorted.at(-1),
    p95Ms: sorted[Math.ceil(0.95 * sorted.length) - 1],
    rawMs: values,
  };
};
let heapPeakBytes = 0;
try {
  const cdp = await page.context().newCDPSession(page);
  const checkpoint = async (label: string) => {
    const memory = await cdp.send("Runtime.getHeapUsage");
    heapPeakBytes = Math.max(heapPeakBytes, memory.usedSize);
    const activity = await page.evaluate(() => (window as any).wordProbe.sample());
    samples.push({
      label,
      ...activity,
      mainHeapBytes: memory.usedSize,
      backingStorageBytes: memory.backingStorageSize,
    });
    return activity;
  };
  await page.evaluate(async (source) => {
    const w = window as any,
      store = await w.wordV3Store(source);
    const reads = new Set<string>(),
      read = store.readChunk.bind(store);
    let peakDom = 0,
      peakLoaded = 0,
      peakPaint = 0,
      readCount = 0,
      eventAt = 0;
    const issues: string[] = [];
    store.readChunk = (id: string) => {
      readCount++;
      reads.add(id);
      return read(id);
    };
    w.__wordV3DigestCalls = 0;
    const at = performance.now(),
      session = w.wordV3.createWordKernelSession({
        actorId: "word-long-session",
        store,
        clientOptions: { inlineFallback: true },
      });
    await session.open();
    const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), {
      session,
      mode: "edit",
      canvas: { background: false, fonts: w.wordV3Fonts },
      onError: (e: Error) => issues.push(e.message),
    });
    const { canvas } = editor,
      stage: HTMLElement = canvas.stage,
      root = stage.getRootNode() as ShadowRoot & { getSelection(): Selection };
    const count = () => {
      peakDom = Math.max(peakDom, root.querySelectorAll("*").length + 1);
      peakLoaded = Math.max(peakLoaded, session.loadedChunkIds.length);
      peakPaint = Math.max(peakPaint, canvas.measurePool.measuredChunkIds.length);
    };
    const observer = new MutationObserver(count);
    observer.observe(root, { childList: true, subtree: true });
    await editor.ready;
    const coldMs = performance.now() - at;
    stage.addEventListener(
      "beforeinput",
      () => {
        eventAt = performance.now();
      },
      { capture: true },
    );
    const wait = async () => {
      await editor.idle();
      await session.idle();
    };
    const focus = (nodeId: string, chunkId: string) => {
      const boundary = w.WordV3Editor.wordV3DomBoundary(stage, { chunkId, nodeId, offset: 0 });
      if (!boundary) throw new Error("Missing native input boundary on " + nodeId);
      stage.focus({ preventScroll: true });
      const range = document.createRange(),
        selection = root.getSelection();
      range.setStart(boundary.node, boundary.offset);
      range.collapse(true);
      selection.removeAllRanges();
      selection.addRange(range);
      if (!editor.input.capture()) throw new Error("Cannot place caret at " + nodeId);
      eventAt = 0;
      return session.getChunk(chunkId).nodes.get(nodeId).text;
    };
    w.wordProbe = {
      sample: () => {
        count();
        return {
          coldMs,
          elapsedMs: performance.now() - at,
          mode: stage.dataset.wordLayoutMode,
          readCount,
          uniqueReads: reads.size,
          chunks: canvas.layout.chunkIds.length,
          resident: session.loadedChunkIds.length,
          paint: canvas.measurePool.measuredChunkIds.length,
          peakLoaded,
          peakPaint,
          peakDom,
          pages: canvas.layout.pageCount(),
          digestCalls: w.__wordV3DigestCalls,
          issues,
        };
      },
      visit: async (pageIndex: number, editing: boolean) => {
        const nodeId = "p" + pageIndex,
          chunkId = session.getStyles().word.nodeChunks[nodeId];
        const start = performance.now();
        await canvas.jumpToNode(nodeId, chunkId);
        await wait();
        for (let tick = 0; tick < 60 && !stage.querySelector('[data-word-source-node="' + nodeId + '"]'); tick++) {
          await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
          await canvas.syncViewport();
          await wait();
        }
        if (!stage.querySelector('[data-word-source-node="' + nodeId + '"]'))
          throw new Error(
            "Missing mounted page " +
              (pageIndex + 1) +
              " in " +
              stage.dataset.wordLayoutMode +
              " " +
              JSON.stringify({
                window: canvas.window(),
                top: canvas.element.scrollTop,
                target: canvas.layout.scrollTopForBlock(chunkId, nodeId),
                paint: canvas.measurePool.measuredChunkIds,
                errors: issues,
              }),
          );
        const ms = performance.now() - start;
        return { ms, nodeId, chunkId, prior: editing ? focus(nodeId, chunkId) : undefined };
      },
      verify: async (nodeId: string, chunkId: string, prior: string) => {
        await wait();
        if (!eventAt) throw new Error("Missing beforeinput");
        const inputMs = performance.now() - eventAt;
        const check = (expected: string) => {
          if (session.getChunk(chunkId)?.nodes.get(nodeId)?.text !== expected)
            throw new Error("Unexpected paragraph text on " + nodeId);
        };
        check("测" + prior);
        const t = performance.now();
        if (!(await editor.commands.undo())) throw new Error("Undo failed");
        await wait();
        const undoMs = performance.now() - t;
        check(prior);
        const r = performance.now();
        if (!(await editor.commands.redo())) throw new Error("Redo failed");
        await wait();
        const redoMs = performance.now() - r;
        check("测" + prior);
        return { inputMs, undoMs, redoMs };
      },
      switchView: async (mode: string) => {
        const start = performance.now();
        await editor.setLayoutMode(mode);
        await wait();
        if (stage.dataset.wordLayoutMode !== mode) throw new Error("View transition failed");
        return performance.now() - start;
      },
      close: async () => {
        observer.disconnect();
        await editor.dispose();
        await session.dispose();
      },
    };
  }, data);
  const cold = await checkpoint("cold");
  const visit = async (index: number, editing = false) => {
    const target = await page.evaluate(([i, edit]) => (window as any).wordProbe.visit(i, edit), [
      index,
      editing,
    ] as const);
    browse.push(target.ms);
    if (editing) {
      await page.keyboard.insertText("测");
      const elapsed = await page.evaluate(
        ({ nodeId, chunkId, prior }) => (window as any).wordProbe.verify(nodeId, chunkId, prior),
        target,
      );
      input.push(elapsed.inputMs);
      undo.push(elapsed.undoMs);
      redo.push(elapsed.redoMs);
    }
  };
  // Every body chunk is visited in sequence. Editing every tenth chunk keeps
  // changed content and history live while clean pages cycle through the cache.
  for (let index = 0; index < pages; index += 20) {
    await visit(index, index % (smoke ? 40 : 200) === 0);
    await visit(Math.min(index + 19, pages - 1));
    if (index % (smoke ? 20 : 100) === 0) await checkpoint("visit-" + (index + 1));
  }
  const full = await checkpoint("all-chunks-visited");
  for (const mode of ["continuous", "draft", "pages", "draft", "continuous", "pages"]) {
    switchView.push(await page.evaluate((mode) => (window as any).wordProbe.switchView(mode), mode));
    await checkpoint("view-" + mode);
    for (const index of [pages - 1, Math.floor(pages / 2), 0]) await visit(index, index === 0);
    await checkpoint("revisit-" + mode);
  }
  const end = await checkpoint("end");
  await page.evaluate(() => (window as any).wordProbe.close());
  console.log(
    JSON.stringify({
      source: smoke ? "smoke-90" : "synthetic-3000",
      memoryScope: "Chromium main isolate Runtime.getHeapUsage, sampled after navigation and mode transitions",
      coldMs: cold.coldMs,
      physicalPages: full.pages,
      heapPeakBytes,
      peakDom: end.peakDom,
      peakLoaded: end.peakLoaded,
      peakPaint: end.peakPaint,
      digestCalls: end.digestCalls,
      readCount: end.readCount,
      errors,
      latency: {
        input: summary(input),
        undo: summary(undo),
        redo: summary(redo),
        browse: summary(browse),
        switchView: summary(switchView),
      },
      samples,
    }),
  );
  assert.deepEqual(errors, []);
  assert.deepEqual(end.issues, []);
  assert.equal(full.pages, pages);
  assert.equal(full.uniqueReads, full.chunks);
  assert.ok(cold.uniqueReads < cold.chunks);
  assert.ok(end.peakDom < 8000);
  assert.equal(end.digestCalls, 0);
  assert.equal(input.length, undo.length);
  assert.equal(input.length, redo.length);
  if (!smoke) assert.ok(end.peakLoaded < end.chunks, "The whole source became resident");
} catch (error) {
  console.error(
    JSON.stringify({
      source: smoke ? "smoke-90" : "synthetic-3000",
      samples,
      errors,
      input,
      undo,
      redo,
      browse,
      switchView,
    }),
  );
  throw error;
} finally {
  await browser.close();
}
