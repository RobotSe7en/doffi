import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../office/src/docx-chunk-codec.js";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";
import { createMacosWordBrowser } from "../../../tests/office-parity-v3/word-browser.js";
import { macosCenteredObjectFixture, centerWrapText } from "../../../tests/office-parity-v3/word-center-wrap-fixture.js";
import { strFromU8, strToU8, unzipSync, zipSync } from "../../../tests/office-parity-v3/word-zip.js";
import { macosWordDocx, wordParagraph, wordRun } from "../../../tests/office-parity-v3/word-showcase-fixture.js";

let browser: Awaited<ReturnType<typeof createMacosWordBrowser>>;
beforeAll(async () => { browser = await createMacosWordBrowser(); });
afterAll(async () => { await browser?.close(); });
const empty = (id: string) => new InMemoryChunkStore({ formatVersion: 2, documentId: id, kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
async function captureCurrentStore(): Promise<InMemoryChunkStore> {
  const data = await browser.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, { session, store } = w.wrapParity; await session.flush();
    const manifest = await store.readManifest(), decoded = w.wordV3.decodeChunkManifest(manifest), styles = await store.readStyles();
    const chunks = await Promise.all(Object.keys(decoded.chunkIndex).map(async chunkId => { const value = await store.readChunk(chunkId); return { chunkId, snapshot: value.snapshot ? Array.from(value.snapshot as Uint8Array) : undefined, opLog: value.opLog ? Array.from(value.opLog as Uint8Array) : undefined, clock: decoded.chunkIndex[chunkId].compactedClock ?? 0 }; }));
    const assets = await Promise.all(Object.entries(decoded.assetIndex).map(async ([sha, raw]) => { const info = raw as { byteLength: number; mimeType: string }; return { bytes: Array.from(await store.readRange(sha, 0, info.byteLength) as Uint8Array), mimeType: info.mimeType }; }));
    return { manifest: Array.from(manifest as Uint8Array), styles, chunks, assets };
  });
  const store = new InMemoryChunkStore(Uint8Array.from(data.manifest)); await store.writeStyles(data.styles.tokens, data.styles.themeCss);
  for (const chunk of data.chunks) { if (chunk.snapshot) await store.commitChunkSnapshot(chunk.chunkId, Uint8Array.from(chunk.snapshot), chunk.clock); if (chunk.opLog) await store.writeChunkDelta(chunk.chunkId, Uint8Array.from(chunk.opLog)); }
  for (const asset of data.assets) await store.putAsset(Uint8Array.from(asset.bytes), asset.mimeType);
  return store;
}

it.each((["drawing", "table", "image"] as const).flatMap(kind => (["pages", "draft"] as const).map(mode => ({ kind, mode }))))("MAC-WORD-WRAP current $kind / $mode preserves two-sided line geometry, source, input, copy, stability, native reopens and physical print", async ({ kind, mode }) => {
  const store = empty("mac-wrap"); await importDocxToChunkedPackage(macosCenteredObjectFixture(kind), store, { documentId: "mac-wrap", unsupportedContent: "reject", blocksPerChunk: 1, tableRowsPerChunk: 1 });
  await browser.page.evaluate(async ({ data, mode, kind, text }) => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "mac-wrap", store, clientOptions: { inlineFallback: true } }); await session.open(); await session.ensureChunksLoaded(session.getStyles().word.chunks.map((chunk: any) => chunk.chunkId));
    const errors: string[] = [], editor = w.WordV3Editor.mountWordV3Editor(document.getElementById("host"), { session, mode: "edit", canvas: { background: false, fonts: w.wordV3Fonts }, onError: (error: Error) => errors.push(error.message) }); await editor.ready; await editor.canvas.measureAll(); await editor.idle();
    const physicalPages = editor.canvas.layout.pageCount(); if (mode === "draft") { await editor.setLayoutMode("draft"); await editor.canvas.measureAll(); await editor.idle(); }
    const source = () => JSON.stringify({ styles: session.getStyles(), chunks: session.loadedChunkIds.map((chunkId: string) => [chunkId, session.getChunk(chunkId).blocks.map((node: any) => w.wordV3.wordNodeHtml(node))]) });
    const paragraph = session.loadedChunkIds.flatMap((chunkId: string) => session.getChunk(chunkId).blocks.map((node: any) => ({ chunkId, node }))).find((item: any) => item.node.text?.includes(text.slice(0, 4))), before = source();
    w.wrapParity = { store, session, editor, errors, physicalPages, source, before, paragraph, kind, mode, text };
  }, { data: await wordStoreData(store), kind, mode, text: centerWrapText });
  try {
    const initial = await browser.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, state = w.wrapParity, { editor, kind, paragraph, text } = state;
      const inspect = (scope: ParentNode) => {
        const object = [...scope.querySelectorAll<HTMLElement>(kind === "table" ? ".sdk-word-floating-table>table" : "[data-sdk-word-object]")].find(node => getComputedStyle(node).visibility === "visible" && node.getBoundingClientRect().width > 0); if (!object) throw new Error("Missing visible centered " + kind);
        const box = object.getBoundingClientRect(), rects: DOMRect[] = [];
        for (const p of scope.querySelectorAll("p")) { if (p.closest(".sdk-word-floating-table,[data-sdk-word-object],.sdk-page-story")) continue; const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); for (let node = walker.nextNode(); node; node = walker.nextNode()) { if (node.parentElement?.closest("[data-sdk-word-object]")) continue; const range = document.createRange(); range.selectNodeContents(node); for (const rect of range.getClientRects()) if (rect.bottom > box.top + 1 && rect.top < box.bottom - 1 && rect.width > .5) rects.push(rect); } }
        const left = rects.filter(rect => rect.right <= box.left + 1), right = rects.filter(rect => rect.left >= box.right - 1);
        return { exclusions: scope.querySelectorAll(".sdk-word-center-exclusion").length, left: left.length > 0, right: right.length > 0, overlap: rects.some(rect => rect.right > box.left + 1 && rect.left < box.right - 1), sameLine: left.some(a => right.some(b => Math.abs(a.top - b.top) < 2)) };
      };
      state.inspect = inspect; const geometry = inspect(editor.canvas.stage), pages = editor.canvas.layout.pageCount(); const stable: number[] = [];
      for (let index = 0; index < 3; index++) { await editor.canvas.syncViewport(); await editor.idle(); stable.push(editor.canvas.layout.pageCount()); }
      const band = editor.canvas.layout.page(0), body = editor.canvas.stage.querySelector(".word-v3-body"), prefix = paragraph.node.text.indexOf(text.slice(0, 4));
      editor.selection.set({ chunkId: paragraph.chunkId, nodeId: paragraph.node.nodeId, offset: prefix + 1 }); editor.input.restore();
      return { geometry, pages, physicalPages: state.physicalPages, stable, sameSource: state.source() === state.before, margins: band.setup.margins, bodyLeft: parseFloat(body.style.left), draftWidth: band.rect.width, viewportWidth: editor.canvas.element.clientWidth };
    });
    expect(initial.geometry).toMatchObject({ left: true, right: true, overlap: false, sameLine: true }); expect(initial.geometry.exclusions).toBeGreaterThan(0); expect(initial.sameSource).toBe(true); expect(initial.stable).toEqual([initial.pages, initial.pages, initial.pages]); expect(initial.physicalPages).toBeGreaterThan(1);
    if (mode === "pages") expect(initial.pages).toBeGreaterThan(1); else { expect(initial.margins).toEqual({ top: 0, right: 0, bottom: 0, left: 0 }); expect(initial.bodyLeft).toBe(0); expect(initial.draftWidth).toBe(initial.viewportWidth); }
    await browser.page.keyboard.insertText("输入");
    const edited = await browser.page.evaluate(async () => { const state = (window as any).wrapParity; await state.editor.idle(); const text = state.session.getChunk(state.paragraph.chunkId).nodes.get(state.paragraph.node.nodeId).text; const result = { typed: text.includes("输入"), exactText: text.replace("输入", "") === state.paragraph.node.text, cleanSource: !state.source().includes("sdk-word-center-exclusion") }; await state.editor.commands.undo(); await state.editor.idle(); return { ...result, undoExact: state.source() === state.before }; });
    expect(edited).toEqual({ typed: true, exactText: true, cleanSource: true, undoExact: true });
    const result = await browser.page.evaluate(async () => {
      const w = window as unknown as Record<string, any>, state = w.wrapParity, { editor, session, text, kind } = state;
      const p = [...editor.canvas.stage.querySelectorAll(".word-v3-body p")].find((node: any) => node.textContent?.includes(text.slice(0, 4))), walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), texts: Text[] = [];
      for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent && !node.parentElement?.closest("[data-sdk-word-object],[data-word-native-object]") && getComputedStyle(node.parentElement!).visibility === "visible") texts.push(node as Text);
      const range = document.createRange(); range.setStart(texts[0]!, 0); let remaining = text.length * 2;
      for (const node of texts) { if (remaining <= node.length) { range.setEnd(node, remaining); break; } remaining -= node.length; }
      const selection = editor.canvas.stage.getRootNode().getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); editor.input.capture();
      const data = new DataTransfer(), event = new ClipboardEvent("copy", { bubbles: true, cancelable: true, clipboardData: data }); p.dispatchEvent(event); const copied = data.getData("text/plain"); selection.removeAllRanges(); editor.pins.release("focus");
      let moved: unknown = undefined;
      if (kind === "table") { const table = session.loadedChunkIds.flatMap((chunkId: string) => session.getChunk(chunkId).blocks).find((node: any) => node.kind === "table"); await session.formatNode(table.nodeId, { "--word-table-position-x-align": "none", "--word-table-position-x": "120pt" }); await editor.idle(); await editor.canvas.syncViewport(); moved = state.inspect(editor.canvas.stage); await editor.commands.undo(); await editor.idle(); }
      const print = await w.wordV3.renderWordV3Print(session, { fonts: w.wordV3Fonts }), printExclusions = print.pages.reduce((sum: number, page: HTMLElement) => sum + page.querySelectorAll(".sdk-word-center-exclusion").length, 0), printPages = print.pages.length; print.dispose();
      return { copied, moved, printExclusions, printPages, physicalPages: state.physicalPages, undoExact: state.source() === state.before, errors: state.errors };
    });
    expect(result.copied).toBe(centerWrapText.repeat(2)); if (kind === "table") expect(result.moved).toMatchObject({ left: true, right: true, overlap: false }); expect(result.printExclusions).toBeGreaterThan(0); expect(result.printPages).toBe(result.physicalPages); expect(result.undoExact).toBe(true); expect(result.errors).toEqual([]);
    let current = await captureCurrentStore();
    for (let pass = 0; pass < 2; pass++) { const bytes = (await exportChunkedPackageToDocx(current)).bytes, reopened = empty("mac-wrap-native-" + pass); await importDocxToChunkedPackage(bytes, reopened, { documentId: "mac-wrap-native-" + pass, unsupportedContent: "reject" }); const next = createWordKernelSession({ actorId: "mac-wrap-native", store: reopened, clientOptions: { inlineFallback: true } }); await next.open(); try { await next.ensureChunksLoaded(next.getStyles().word.chunks.map(chunk => chunk.chunkId)); const paragraphs = next.loadedChunkIds.flatMap(chunkId => [...next.getChunk(chunkId)!.nodes.values()]).filter(node => node.text?.includes(centerWrapText.slice(0, 4))); expect(paragraphs.some(node => node.text!.includes(centerWrapText.repeat(36)))).toBe(true); } finally { await next.dispose(); } current = reopened; }
  } finally { await browser.page.evaluate(async () => { const { editor, session } = (window as any).wrapParity; await editor.dispose(); await session.dispose(); }); }
}, 60000);

it("MAC-WORD-WRAP cold adjacent table context uses no copied rows, invalidates all owners on position edits, and leaves unrelated chunks cold", async () => {
  const parts = unzipSync(macosCenteredObjectFixture("table")); parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:sectPr>", '<w:p><w:r><w:t>REMOTE</w:t></w:r></w:p>'.repeat(6) + '<w:sectPr>'));
  const store = empty("mac-wrap-cold"); await importDocxToChunkedPackage(zipSync(parts), store, { documentId: "mac-wrap-cold", unsupportedContent: "reject", blocksPerChunk: 1, tableRowsPerChunk: 1 });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "wrap-cold", store, clientOptions: { inlineFallback: true } }); await session.open();
    const descriptors = session.getStyles().word.chunks.filter((chunk: any) => chunk.sectionIndex !== undefined), tableId = descriptors[1].chunkId, bodyId = descriptors[2].chunkId, reads: string[] = [], read = store.readChunk.bind(store); store.readChunk = (id: string) => { reads.push(id); return read(id); };
    const host = document.createElement("div"); document.body.append(host); const index = new w.wordV3.WordLayoutIndex(session.getStyles().word), pool = new w.wordV3.OffscreenMeasurePool(host, session, index, { fonts: w.wordV3Fonts, onMeasured: (value: any) => index.updateChunkMetrics(value.chunkId, value.metrics) });
    let peakRows = 0, peakNodes = 0; const observer = new MutationObserver(() => { peakRows = Math.max(peakRows, host.querySelectorAll("tr").length); peakNodes = Math.max(peakNodes, host.querySelectorAll("*").length); }); observer.observe(host, { childList: true, subtree: true });
    const count = (node: any, match: (node: any) => boolean): number => typeof node === "string" ? 0 : Number(Boolean(match(node))) + node.children.reduce((total: number, child: any) => total + count(child, match), 0);
    try {
      const first = await pool.request(bodyId, "viewport"), contexts = pool.floatingTableContexts.get(bodyId); if (!contexts?.length) throw new Error("Missing cold initial floating-table context."); const left = contexts[0].leftPx, table = session.getChunk(tableId).blocks.find((node: any) => node.kind === "table"), before = w.wordV3.wordNodeHtml(table);
      const ownTables = pool.get(tableId).fragments.reduce((sum: number, fragment: any) => sum + count(fragment.data, node => node.tag === "table"), 0), copiedTables = first.fragments.reduce((sum: number, fragment: any) => sum + count(fragment.data, node => node.tag === "table"), 0), exclusions = first.fragments.reduce((sum: number, fragment: any) => sum + count(fragment.data, node => node.attrs.class?.includes("sdk-word-center-exclusion")), 0), rowless = contexts.every((context: any) => context.node.children.length === 0);
      await session.formatNode({ chunkId: tableId, nodeId: table.nodeId }, { "--word-table-position-x-align": "none", "--word-table-position-x": "120pt" }); const affected = pool.invalidate([tableId]); await pool.request(bodyId, "viewport"); const movedContexts = pool.floatingTableContexts.get(bodyId); if (!movedContexts?.length) throw new Error("Missing moved context"); const moved = movedContexts[0].leftPx;
      await session.undo(); const undoAffected = pool.invalidate([tableId]); await pool.request(bodyId, "viewport");
      if (!pool.floatingTableContexts.get(bodyId)?.length) throw new Error("Missing undo context");
      return { ownTables, copiedTables, exclusions, rowless, affected: affected.includes(bodyId), undoAffected: undoAffected.includes(bodyId), moved: Math.abs(moved - left), undoLeft: Math.abs(pool.floatingTableContexts.get(bodyId)[0].leftPx - left), undoSource: w.wordV3.wordNodeHtml(session.getChunk(tableId).nodes.get(table.nodeId)) === before, reads: [...new Set(reads)].sort(), expectedReads: [tableId, bodyId].sort(), peakRows, peakNodes, empty: pool.element.childNodes.length };
    } finally { observer.disconnect(); pool.dispose(); host.remove(); await session.dispose(); }
  }, await wordStoreData(store));
  expect(result.ownTables).toBe(1); expect(result.copiedTables).toBe(0); expect(result.rowless).toBe(true); expect(result.exclusions).toBeGreaterThan(0);
  expect(result.affected).toBe(true); expect(result.undoAffected).toBe(true); expect(result.moved).toBeGreaterThan(1); expect(result.undoLeft).toBeLessThan(1 / 64); expect(result.undoSource).toBe(true);
  expect(result.reads).toEqual(result.expectedReads); expect(result.peakRows).toBeLessThanOrEqual(1); expect(result.peakNodes).toBeLessThan(8000); expect(result.empty).toBe(0);
}, 60000);

it("MAC-WORD-WRAP discovers a new table formatted as floating after SDK store reopen without a prior flush", async () => {
  const store = empty("mac-wrap-new-table"); await importDocxToChunkedPackage(macosWordDocx(wordParagraph(wordRun("FIRST")) + wordParagraph(wordRun("ANCHOR")) + wordParagraph(wordRun(centerWrapText.repeat(36)))), store, { documentId: "mac-wrap-new-table", blocksPerChunk: 1 });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), source = w.wordV3.createWordKernelSession({ actorId: "wrap-create", store, clientOptions: { inlineFallback: true } }); await source.open();
    const descriptors = source.getStyles().word.chunks, owner = descriptors[1], body = descriptors[2], initiallyFalse = owner.mayHaveTables === false;
    const tableId = await source.insertTable({ chunkId: owner.chunkId, nodeId: owner.topNodeIds[0] }, 1, 1); await source.setTableColumnWidths({ chunkId: owner.chunkId, nodeId: tableId }, [120]);
    const row = source.getChunk(owner.chunkId).nodes.get(tableId).children[0]; await source.setTableRowHeight({ chunkId: owner.chunkId, nodeId: row.nodeId }, 70, "exact");
    await source.formatNode({ chunkId: owner.chunkId, nodeId: tableId }, { "--word-table-floating": "1", "--word-table-position-h-anchor": "text", "--word-table-position-v-anchor": "text", "--word-table-position-x-align": "center", "--word-table-position-y": ".05pt", "--word-table-position-left-distance": "6pt", "--word-table-position-right-distance": "6pt", width: "120pt" });
    await source.dispose();
    const session = w.wordV3.createWordKernelSession({ actorId: "wrap-new-table-reopen", store, clientOptions: { inlineFallback: true } }); await session.open();
    const cold = !session.getChunk(owner.chunkId), hint = session.getStyles().word.chunks.find((chunk: any) => chunk.chunkId === owner.chunkId).mayHaveTables, host = document.createElement("div"); document.body.append(host);
    const index = new w.wordV3.WordLayoutIndex(session.getStyles().word), pool = new w.wordV3.OffscreenMeasurePool(host, session, index, { fonts: w.wordV3Fonts, onMeasured: (value: any) => index.updateChunkMetrics(value.chunkId, value.metrics) });
    const count = (node: any): number => typeof node === "string" ? 0 : Number(Boolean(node.attrs.class?.includes("sdk-word-center-exclusion"))) + node.children.reduce((sum: number, child: any) => sum + count(child), 0);
    try { const measured = await pool.request(body.chunkId, "viewport"); return { initiallyFalse, cold, hint, exclusions: measured.fragments.reduce((sum: number, fragment: any) => sum + count(fragment.data), 0), source: session.getChunk(owner.chunkId).nodes.get(tableId).attributes.style }; }
    finally { pool.dispose(); host.remove(); await session.dispose(); }
  }, await wordStoreData(store));
  expect(result.initiallyFalse).toBe(true); expect(result.cold).toBe(true); expect(result.hint).toBe(true); expect(result.exclusions).toBeGreaterThan(0); expect(result.source).toContain("--word-table-floating:1");
}, 60000);

it("MAC-WORD-WRAP projects current native-table grid and style flags while retaining the imported native record", async () => {
  const parts = unzipSync(macosCenteredObjectFixture("table")); parts["word/document.xml"] = strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:tblPr>", '<w:tblPr><w:tblLook w:val="04A0"/><w:tblStyleRowBandSize w:val="2"/><w:tblStyleColBandSize w:val="3"/>'));
  const store = empty("mac-wrap-current-grid"); await importDocxToChunkedPackage(zipSync(parts), store, { documentId: "mac-wrap-current-grid", blocksPerChunk: 1 });
  const result = await browser.page.evaluate(async data => {
    const w = window as unknown as Record<string, any>, store = await w.wordV3Store(data), session = w.wordV3.createWordKernelSession({ actorId: "wrap-current-grid", store, clientOptions: { inlineFallback: true } }); await session.open();
    const descriptor = session.getStyles().word.chunks.find((chunk: any) => chunk.mayHaveTables); await session.ensureChunksLoaded([descriptor.chunkId]);
    const original = session.getChunk(descriptor.chunkId), table = original.blocks.find((node: any) => node.kind === "table"), record = original.records.find((item: any) => item.field === "tables" && item.value.nodeId === table.nodeId).value;
    await session.setTableColumnWidths({ chunkId: descriptor.chunkId, nodeId: table.nodeId }, [156]); await session.setTableStyleOptions({ chunkId: descriptor.chunkId, nodeId: table.nodeId }, { lastRow: true, bandedCols: true });
    const view = session.getChunk(descriptor.chunkId), current = view.nodes.get(table.nodeId), before = w.wordV3.wordNodeHtml(current), host = document.createElement("div"); document.body.append(host);
    const dom = await w.wordV3.createWordChunkDom(document, host, view, session.getStyles(), descriptor, { limits: { maxNodes: 8000, maxText: 1000000, maxPages: 1000 }, fonts: w.wordV3Fonts });
    try { return { record, projected: dom.metadata.word.tables.find((item: any) => item.nodeId === table.nodeId), currentMask: current.properties.lookMask, unchangedRecord: JSON.stringify(view.records.find((item: any) => item.field === "tables" && item.value.nodeId === table.nodeId).value) === JSON.stringify(record), unchangedSource: w.wordV3.wordNodeHtml(session.getChunk(descriptor.chunkId).nodes.get(table.nodeId)) === before, floating: dom.floatingTables.active }; }
    finally { dom.dispose(); host.remove(); await session.dispose(); }
  }, await wordStoreData(store));
  expect(result.record.grid).toEqual([120]); expect(result.record.lookMask).toBe(0x4a0); expect(result.currentMask).toBe(0xe0);
  expect(result.projected).toEqual({ ...result.record, grid: [156], lookMask: 0xe0, rowBandSize: 2, columnBandSize: 3 }); expect(result.unchangedRecord).toBe(true); expect(result.unchangedSource).toBe(true); expect(result.floating).toBe(true);
}, 60000);
