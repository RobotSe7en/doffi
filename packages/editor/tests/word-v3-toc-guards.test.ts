import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../../office/tests/docx-v3-complete-fixture.js";
import { createWordV3AcceptanceBrowser } from "../../../scripts/phase2-4-word-acceptance.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

let harness: Awaited<ReturnType<typeof createWordV3AcceptanceBrowser>>;
let data: Awaited<ReturnType<typeof wordStoreData>>;
beforeAll(async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "toc-guards", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(completeDocxV3Fixture({ headings: 12, revisions: 0, tableRows: 2, complexToc: true, tocRows: 6, preface: true }), store, { documentId: "toc-guards", blocksPerChunk: 4 });
  data = await wordStoreData(store); harness = await createWordV3AcceptanceBrowser();
}, 120000);
afterAll(async () => { await harness?.close(); });

it.each(["source", "styles", "allocation"])("cleans a rejected %s candidate and permits a fresh exact refresh", async cause => {
  const result = await harness.page.evaluate(async ({ data, cause }) => {
    const w = window as unknown as Record<string, any>, session = w.wordV3.createWordKernelSession({ actorId: "toc-guards", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } }); await session.open();
    const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    const canvas = editor.canvas, root = canvas.element.shadowRoot, initialListeners = session.changeListeners.size;
    const fields = [...session.getStyles().word.metadata.word.fields, ...session.loadedChunkIds.flatMap((id: string) => session.getChunk(id).records.filter((r: any) => r.field === "fields").map((r: any) => r.value))], field = fields.find((value: any) => /^\s*TOC\b/i.test(value.instruction)), target = session.readOutline().slice(-1)[0];
    const prototype = w.wordV3.OffscreenMeasurePool.prototype, measure = prototype.measureAll, refresh = session.refreshTocField.bind(session), reserve = canvas.reserveMeasurementSpace.bind(canvas), adopt = canvas.adoptMeasurements.bind(canvas), create = document.createElement;
    let injected = false, adoptedOnStaleStyles: boolean | undefined, firstEntries = 0, code: string | undefined, message: string | undefined;
    if (cause === "source") prototype.measureAll = async function () {
      if (this !== canvas.measurePool && !injected) { injected = true; await session.insertText(target.nodeId, 0, "并发"); }
      return measure.call(this);
    };
    if (cause === "styles") {
      adoptedOnStaleStyles = false;
      canvas.adoptMeasurements = (...args: unknown[]) => { if (injected) adoptedOnStaleStyles = true; return adopt(...args); };
      session.refreshTocField = async (...args: unknown[]) => { const out = await refresh(...args); if (!injected) { injected = true; await session.setParagraphStyle(target.nodeId, "Heading6"); } return out; };
    }
    if (cause === "allocation") canvas.reserveMeasurementSpace = () => {
      const lease = reserve();
      document.createElement = (() => { document.createElement = create; injected = true; throw new Error("candidate host allocation failed"); }) as typeof document.createElement;
      return lease;
    };
    try { const refreshed = await editor.fields.refreshToc(field.nodeId); firstEntries = refreshed.length; }
    catch (error) { code = (error as { code?: string }).code; message = (error as Error).message; }
    finally { prototype.measureAll = measure; session.refreshTocField = refresh; canvas.reserveMeasurementSpace = reserve; canvas.adoptMeasurements = adopt; document.createElement = create; }
    await editor.idle();
    const clean = { reservations: canvas.measureReservations, pools: root.querySelectorAll("[data-word-measure-pool]").length, listeners: session.changeListeners.size - initialListeners };
    const entries = await editor.fields.refreshToc(field.nodeId); await editor.idle();
    const exact = entries.every((entry: any) => { const heading = session.readOutline().find((value: any) => value.nodeId === entry.targetNodeId); return entry.pageLabel === w.wordV3.wordV3PageLabel(session, canvas.layout, w.wordV3.wordV3NodePage(canvas.layout, heading.chunkId, heading.nodeId)); });
    const preserved = cause === "source" ? session.getChunk(target.chunkId).nodes.get(target.nodeId).text.startsWith("并发") : cause !== "styles" || session.getChunk(target.chunkId).nodes.get(target.nodeId).attributes["data-word-style"] === "Heading6";
    const out = { injected, code, message, adoptedOnStaleStyles, firstEntries, clean, exact, preserved, entries: entries.length, outline: session.readOutline().filter((value: any) => value.level <= 3).length };
    await editor.dispose(); await session.dispose(); return out;
  }, { data, cause });
  expect(result.injected).toBe(true); expect(result.clean).toEqual({ reservations: 0, pools: 1, listeners: 0 });
  if (cause === "allocation") expect(result.message).toBe("candidate host allocation failed");
  else if (cause === "styles") { expect(result.code).toBeUndefined(); expect(result.adoptedOnStaleStyles).toBe(false); expect(result.firstEntries).toBeGreaterThan(0); }
  else expect(result.code).toBe("RevisionConflict");
  expect(result.exact).toBe(true); expect(result.preserved).toBe(true); expect(result.entries).toBe(result.outline);
}, 20000);

it("repaginates unchanged TOC body units at a new inset with the same fragments as a cold measurement", async () => {
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>;
    const session = w.wordV3.createWordKernelSession({ actorId: "toc-reflow", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } });
    await session.open();
    const editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), {
      session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts },
    });
    try {
      await editor.ready;
      const canvas = editor.canvas;
      await canvas.measureAll();
      const live = canvas.measurePool, ids: string[] = canvas.layout.chunkIds;
      const id = ids.find((id, index) => index > 0 && live.reflowUnits.get(session.getChunk(id))?.size);
      if (!id) throw new Error("No body measurement was captured");
      const previous = ids[ids.indexOf(id) - 1]!, baseline = live.get(id);
      const measure = async (seed: boolean) => {
        const layout = new w.wordV3.WordLayoutIndex(session.getStyles().word);
        for (const key of ids) {
          const metrics = canvas.layout.getChunk(key);
          layout.updateChunkMetrics(key, key === previous ? { ...metrics, heightPx: metrics.heightPx + 37 } : metrics);
        }
        const pool = new w.wordV3.OffscreenMeasurePool(canvas.element.shadowRoot, session, layout, {
          fonts: canvas.options.fonts, captureTocLabels: ["toc"], reuseUnchangedSuffix: true,
        });
        try {
          if (seed) pool.seedMeasuredChunk(baseline, live);
          const measured = await pool.request(id, "viewport");
          const copied = !!pool.reflowUnits.get(session.getChunk(id))?.size;
          pool.invalidate([id]);
          return { measured, copied, invalidated: !pool.reflowUnits.has(session.getChunk(id)) };
        } finally { pool.dispose(); }
      };
      const reused = await measure(true), cold = await measure(false);
      return {
        changed: reused.measured.metrics.startInsetPx !== baseline.metrics.startInsetPx,
        copied: reused.copied, invalidated: reused.invalidated, coldCopied: cold.copied,
        actual: reused.measured, expected: cold.measured,
      };
    } finally { await editor.dispose(); await session.dispose(); }
  }, data);
  expect(result).toMatchObject({ changed: true, copied: true, invalidated: true, coldCopied: false });
  expect(result.actual).toEqual(result.expected);
});
