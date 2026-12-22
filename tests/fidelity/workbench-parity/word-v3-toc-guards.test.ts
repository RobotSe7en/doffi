import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { importDocxToChunkedPackage, readDocumentZip } from "@doffi/office";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";
import { createWordV3AcceptanceBrowser } from "../../performance/stress/word-acceptance.mjs";
import { wordStoreData } from "../shared/word-browser-harness.mjs";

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
    const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts } }); await editor.ready; await editor.canvas.measureAll(); await editor.idle();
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
    const editor = w.WordEditorController.mountWordEditor(document.getElementById("host"), {
      session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts },
    });
    try {
      await editor.ready;
      const canvas = editor.canvas;
      await canvas.measureAll();
      const live = canvas.measurePool, ids: string[] = canvas.layout.chunkIds;
      const id = ids.find((id, index) => index > 0 && live.reflowStats(id).units);
      if (!id) throw new Error("No body measurement was captured");
      const previous = ids[ids.indexOf(id) - 1]!, baseline = live.get(id);
      const measure = async (seed: boolean) => {
        const layout = new w.wordV3.WordLayoutIndex(session.getStyles().word);
        for (const key of ids) {
          const metrics = canvas.layout.getChunk(key);
          layout.updateChunkMetrics(key, key === previous ? { ...metrics, heightPx: metrics.heightPx + 37 } : metrics);
        }
        const pool = new w.wordV3.OffscreenMeasurePool(canvas.element.shadowRoot, session, layout, {
          fonts: canvas.options.fonts, reuseReflowUnits: true, interactiveSweep: true, reuseUnchangedSuffix: true,
        });
        try {
          if (seed) pool.seedMeasuredChunk(baseline, live);
          const measured = await pool.request(id, "viewport");
          const { hits, units, bytes } = pool.reflowStats(id);
          pool.invalidate([id]);
          return { measured, hits, copied: units > 0 && bytes > 0, invalidated: pool.reflowStats().bytes === 0 && pool.reflowStats(id).units === 0 };
        } finally { pool.dispose(); }
      };
      const reused = await measure(true), cold = await measure(false);
      return {
        changed: reused.measured.metrics.startInsetPx !== baseline.metrics.startInsetPx,
        hit: reused.hits > 0, copied: reused.copied, invalidated: reused.invalidated, coldCopied: cold.copied,
        actual: reused.measured, expected: cold.measured,
      };
    } finally { await editor.dispose(); await session.dispose(); }
  }, data);
  expect(result).toMatchObject({ changed: true, hit: true, copied: true, invalidated: true, coldCopied: false });
  expect(result.actual).toEqual(result.expected);
});

async function reflowFixture() {
  const files = new Map(readDocumentZip(completeDocxV3Fixture({ headings: 1, tableRows: 1 })));
  const paragraph = (text: string, properties = "", run = "") =>
    `<w:p><w:pPr>${properties}</w:pPr><w:r><w:rPr>${run}</w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  // Four 54 px lines leave 40 px on the 256 px page. Both insets must
  // move the first 46 px scaled line to the next page, so the following
  // paragraph is reused as an unchanged suffix on every platform.
  const leadSpacing = '<w:spacing w:line="810" w:lineRule="exact"/>';
  const body = '<w:p><w:pPr>' + leadSpacing + '</w:pPr><w:fldSimple w:instr=" TOC "><w:r><w:t>目录</w:t></w:r></w:fldSimple></w:p>' + paragraph("前言", leadSpacing) +
    paragraph("先命中的正文", leadSpacing) + paragraph("普通段落", leadSpacing) +
    paragraph("Scaled 中文 ".repeat(40), '<w:spacing w:line="690" w:lineRule="exact"/>', '<w:w w:val="75"/>') + paragraph("字宽之后") +
    paragraph("随表标题", "<w:keepNext/>") +
    '<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
    '<w:tr><w:trPr><w:trHeight w:hRule="exact" w:val="180"/></w:trPr><w:tc>' + paragraph("固定行高裁切文字".repeat(4)) +
    '</w:tc></w:tr></w:tbl>' + paragraph("最后一块") + paragraph("结束") +
    '<w:sectPr><w:pgSz w:w="4800" w:h="4800"/><w:pgMar w:top="480" w:right="480" w:bottom="480" w:left="480" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>';
  const xml = new TextDecoder().decode(files.get("word/document.xml"));
  files.set("word/document.xml", new TextEncoder().encode(xml.replace(/<w:body>[\s\S]*<\/w:body>/, "<w:body>" + body + "</w:body>")));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "reflow", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(writeOpcZip(files), store, { documentId: "reflow", blocksPerChunk: 2 });
  return wordStoreData(store);
}

it("restores scaled runs across pages, then cold measures a keep-next exact table in the same scope", async () => {
  const result = await harness.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, api = w.wordV3;
    const session = api.createWordKernelSession({ actorId: "reflow", store: await w.wordV3Store(data), clientOptions: { inlineFallback: true } });
    await session.open();
    const host = document.createElement("div");
    document.body.append(host);
    const root = host.attachShadow({ mode: "open" });
    const layout = new api.WordLayoutIndex(session.getStyles().word);
    const options = { fonts: w.wordV3Fonts, interactiveSweep: true, reuseUnchangedSuffix: true };
    const live = new api.OffscreenMeasurePool(root, session, layout, { ...options, onMeasured: (r: any) => layout.updateChunkMetrics(r.chunkId, r.metrics) });
    try {
      await live.measureAll();
      const [lead, plain, scaled, table, last] = layout.chunkIds;
      const compare = async (seed: boolean) => {
        const index = new api.WordLayoutIndex(session.getStyles().word);
        for (const id of layout.chunkIds) {
          const metrics = layout.getChunk(id);
          index.updateChunkMetrics(id, id === lead ? { ...metrics, heightPx: metrics.heightPx + 37 } : metrics);
        }
        const pool = new api.OffscreenMeasurePool(root, session, index, { ...options, reuseReflowUnits: true });
        try {
          const measured = [], hits = [];
          for (const id of [plain, scaled, table]) {
            if (seed) pool.seedMeasuredChunk(live.get(id), live);
            measured.push(await pool.request(id, "viewport"));
            hits.push(pool.reflowStats().hits);
          }
          pool.invalidate([scaled]);
          return { measured, hits, remaining: pool.reflowStats().bytes };
        } finally { pool.dispose(); }
      };
      const reused = await compare(true), cold = await compare(false);
      const bytes = (id?: string) => live.reflowStats(id).bytes;
      const initial = bytes(), first = bytes(plain), second = bytes(scaled), tail = bytes(last), probe = bytes(table);
      live.clearStyleCaches([plain]);
      const partial = { total: bytes(), first: bytes(plain), second: bytes(scaled) };
      live.invalidate([scaled]);
      const invalidated = bytes();
      // Remove suffix history as well so both calls reach DOM composition.
      live.clearStyleCaches([last]);
      live.invalidate([plain, last]);
      Object.defineProperty(document.fonts, "status", { configurable: true, value: "loading" });
      try { await live.request(last, "viewport"); } finally { Reflect.deleteProperty(document.fonts, "status"); }
      const loading = bytes(last);
      live.clearStyleCaches([last]);
      live.invalidate([last]);
      await live.request(last, "viewport");
      const loaded = bytes(last);
      live.clearStyleCaches();
      return { reused, cold, initial, first, second, tail, probe, partial, invalidated, loading, loaded, cleared: bytes() };
    } finally { live.dispose(); host.remove(); await session.dispose(); }
  }, await reflowFixture());
  expect(result.reused.hits).toEqual([1, 2, 2]);
  expect(result.cold.hits).toEqual([0, 0, 0]);
  expect(result.reused.measured).toEqual(result.cold.measured);
  const [, scaled, table] = result.reused.measured;
  expect(scaled.metrics.blocks[0].endPage).toBeGreaterThan(scaled.metrics.blocks[0].startPage);
  expect(JSON.stringify(scaled.fragments)).toContain("sdk-word-run-width");
  expect(JSON.stringify(table.fragments)).toContain("sdk-word-row-clip");
  expect(result.probe).toBe(0);
  expect(result.reused.remaining).toBe(result.first);
  expect(result.first).toBeGreaterThan(0);
  expect(result.second).toBeGreaterThan(0);
  expect(result.partial).toEqual({ total: result.initial - result.first, first: 0, second: result.second });
  expect(result.invalidated).toBe(result.initial - result.first - result.second);
  expect(result.loading).toBe(0);
  expect(result.loaded).toBeGreaterThan(0);
  expect(result.loaded).toBe(result.tail);
  expect(result.cleared).toBe(0);
}, 20000);

it("uses the current scope theme even when the first document proxy had none", async () => {
  const result = await harness.page.evaluate(() => {
    const api = (window as any).wordV3, host = document.createElement("div");
    const scoped = api.scopedWordDocument(document, host);
    const read = () => [scoped.head, scoped].map(node => [
      node.querySelector("style")?.id, [...node.querySelectorAll("style")].map(style => style.id),
    ]);
    try {
      const first = document.createElement("style"), second = document.createElement("style");
      first.id = "first"; second.id = "second";
      api.scopedWordDocument(document, host, first);
      const a = read();
      api.scopedWordDocument(document, host, second);
      return [a, read()];
    } finally { api.releaseWordChunkScope(host); }
  });
  expect(result).toEqual(["first", "second"].map(id => [[id, [id]], [id, [id]]]));
});
