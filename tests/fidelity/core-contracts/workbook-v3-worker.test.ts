import { expect, it } from "vitest";
import { Worker } from "node:worker_threads";
import { createWorkbookKernelSession, ColumnarWorkbookStore, InMemoryWorkbookChunkStore, encodeWorkbookTile } from "../../../packages/core/src/workbook/columnar/index.js";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";
it("runs actual tile edits, typed filter/sort and transferable viewport on a Worker", async () => {
    const shared = { sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: 10, columnCount: 20, tileIds: ["s1.t0.0"] }], strings: [""], styles: [null], dateSystem: "1900" as const }, engine = new ColumnarWorkbookStore(shared);
    engine.setCell("s1", 0, 0, { value: 5 });
    engine.setCell("s1", 1, 0, { value: 2 });
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "worker", kind: "workbook", outline: [], chunkIndex: { "s1.t0.0": { snapshotPath: "chunks/s1.t0.0.snap.bin" } }, assetIndex: {}, versionVector: {} });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared } }, "");
    await store.commitChunkSnapshot("s1.t0.0", encodeWorkbookTile(engine.tiles.get("s1.t0.0")!), 0);
    const script = `const {parentPort}=require('node:worker_threads');import(${JSON.stringify(new URL("../../../packages/core/dist/workbook/columnar/worker.js", import.meta.url).href)}).then(({createWorkbookSessionWorkerServer})=>{const listeners=new Map();createWorkbookSessionWorkerServer({postMessage:(message,transfer)=>parentPort.postMessage(message,transfer),addEventListener:(_,listener)=>{const fn=data=>listener({data});listeners.set(listener,fn);parentPort.on('message',fn);},removeEventListener:(_,listener)=>parentPort.off('message',listeners.get(listener))});});`, worker = new Worker(script, { eval: true }), listeners = new Map<Function, (data: unknown) => void>();
    let transferred = 0;
    const deltaLengths: number[] = [];
    const summaries: (Record<string, unknown> | undefined)[] = [];
    const endpoint: KernelMessageEndpoint = { postMessage(message, transfer) { transferred += transfer?.length ?? 0; worker.postMessage(message, transfer as ArrayBuffer[]); }, addEventListener(_, listener) { const fn = (data: unknown) => {
        const event = data as { event?: string; value?: unknown[] };
        if (event.event === "suggestions") deltaLengths.push(event.value!.length);
        const response = data as { kind?: string; value?: { summary?: Record<string, unknown> } };
        if (response.kind === "response") summaries.push(response.value?.summary);
        listener({ data });
    }; listeners.set(listener, fn); worker.on("message", fn); }, removeEventListener(_, listener) {
            const fn = listeners.get(listener);
            if (fn)
                worker.off("message", fn);
        }, terminate() { void worker.terminate(); } };
    const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { createWorker: () => endpoint } });
    try {
        await session.open();
        expect(session.loadedChunkIds).toEqual(["s1.t0.0"]);
        expect(Object.keys(summaries[summaries.length - 1]!).sort()).toEqual(["canRedo", "canUndo", "loaded", "manifest", "styles", "suggestions"]);
        expect((await session.querySheetAxisMetrics("s1")).totalHeight).toBe(200);
        expect((await session.resolveAxisWindow("s1", 40, 64, 128, 60)).rows).toEqual([2, 3, 4]);
        expect(await session.queryAxisPosition("s1", 9, 19)).toEqual({ top: 180, left: 1216, height: 20, width: 64 });
        const projection = await session.querySemanticSlice({ targets: [
            { kind: "cells", sheetId: "s1", chunkId: "s1.t0.0", row: 1, column: 0, rows: 1, columns: 1 },
            { kind: "definition", chunkId: "s1.t0.0", definition: "style", id: "0" },
        ] });
        expect(projection.chunks[0]!.properties).toEqual({ "1.0": { cell: { sheetId: "s1", row: 1, column: 0, cell: await session.getCell("s1", 1, 0) } }, "0": { style: null } });
        await expect(session.querySemanticSlice({ targets: [{ kind: "cells", sheetId: "s1", chunkId: "s1.t0.0", row: 0, column: 0, rows: 10000, columns: 10 }] })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        const manifest = session.getManifest(), styles = session.getStyles(), loaded = session.loadedChunkIds;
        await session.setCell("s1", 0, 1, { value: null, formula: "=A1+2" });
        expect((await session.getCell("s1", 0, 1)).value).toBe(7);
        expect(summaries.slice(-2)).toEqual([{ canUndo: true }, undefined]);
        expect(session.canUndo).toBe(true); expect(session.canRedo).toBe(false);
        expect(session.getManifest()).toBe(manifest);
        expect(session.getStyles()).toBe(styles);
        expect(session.loadedChunkIds).toBe(loaded);
        const order = await session.sortRows("s1", 0, 0, 2);
        expect([...order]).toEqual([1, 0]);
        const mask = await session.filterRows("s1", 0, { operator: "gt", value: 3 });
        expect(mask[0]! & 2).toBe(2);
        const viewport = await session.projectViewport({ sheetId: "s1", row: 0, column: 0, rows: 10, columns: 20 });
        expect(viewport.frame).toBeInstanceOf(Uint8Array);
        expect(viewport.transferables[0]).toBe(viewport.frame.buffer);
        expect(transferred).toBeGreaterThan(0);
        await session.undo();
        expect((await session.readFilterState("s1"))?.state.autoFilter).toBe(null);
        await session.undo();
        expect((await session.getCell("s1", 0, 1)).value).toBe(null);
        const suggestion = { clock: 10, chunkId: "s1.t0.0", branchId: "sug:r" as const, actorKind: "agent" as const, agentRunId: "r", payload: { kind: "map-set" as const, nodeId: "2.0", key: "cell", value: { sheetId: "s1", row: 2, column: 0, cell: { value: 8 } } } };
        await session.applyRemoteOps([{ ...suggestion, opId: { actor: "agent", seq: 1 } }]);
        expect(session.suggestions().map(op => op.opId.seq)).toEqual([1]);
        expect(Object.keys(summaries[summaries.length - 1]!)).toEqual(["suggestions"]);
        await session.applyRemoteOps([
            { clock: 11, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", opId: { actor: "reviewer", seq: 1 }, payload: { kind: "suggestion-status", branchId: "sug:r", hunkIds: ["agent:1"], status: "rejected" } },
            { ...suggestion, clock: 12, opId: { actor: "agent", seq: 2 } },
        ]);
        // Equal suggestion count still needs the changed hunk identities.
        expect(session.suggestions().map(op => op.opId.seq)).toEqual([2]);
        expect(Object.keys(summaries[summaries.length - 1]!)).toEqual(["suggestions"]);
        await session.rejectBranch("sug:r");
        expect(session.suggestions()).toEqual([]);
        await session.applyRemoteOps(Array.from({ length: 64 }, (_, i) => ({ ...suggestion, clock: i + 21, opId: { actor: "agent", seq: i + 3 } })));
        await session.applyRemoteOps([{ ...suggestion, clock: 85, opId: { actor: "agent", seq: 67 } }]);
        expect(session.suggestions()).toHaveLength(65);
        expect(deltaLengths.slice(-2)).toEqual([64, 1]);
        await session.rejectBranch("sug:r");
        expect(session.suggestions()).toEqual([]);
        await session.getCell("s1", 0, 0);
        expect(summaries[summaries.length - 1]).toBeUndefined();
        await session.flush();
        expect(Object.keys(summaries[summaries.length - 1]!).sort()).toEqual(["manifest", "styles"]);
        expect(session.getManifest()).not.toBe(manifest);
        expect(session.getStyles()).not.toBe(styles);
        expect(session.loadedChunkIds).toBe(loaded);
        const persisted = await store.readStyles(), beforeUndo=session.canUndo;
        await session.setLayoutMetrics(8.7,24);
        expect((await session.queryAxisPosition("s1",9,19)).height).toBe(24);
        expect(session.canUndo).toBe(beforeUndo);expect(await store.readStyles()).toEqual(persisted);
        await expect(session.setLayoutMetrics(Number.NaN,24)).rejects.toThrow("Nonfinite Workbook RPC scalar");
        await expect(session.setLayoutMetrics(-1,24)).rejects.toThrow("Invalid workbook font metrics");
        await session.setLayoutMetrics(7,0);
        expect((await session.queryAxisPosition("s1",9,19)).height).toBe(20);
    }
    finally {
        await session.dispose();
    }
});
it("loads eighty Tiles through actual Worker storage RPC in deduplicated batches of sixteen", async () => {
    const ids = Array.from({ length: 80 }, (_, i) => `s1.t${i}.0`), shared = { sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: 80 * 256, columnCount: 1, tileIds: ids }], strings: [""], styles: [null], dateSystem: "1900" as const }, engine = new ColumnarWorkbookStore(shared), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "worker-eighty", kind: "workbook", outline: [], chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared } }, "");
    for (let row = 0; row < 80; row++) {
        engine.setCell("s1", row * 256, 0, { value: row });
        await store.commitChunkSnapshot(ids[row]!, encodeWorkbookTile(engine.tiles.get(ids[row]!)!), 0);
    }
    const read = store.readChunk.bind(store);
    let active = 0, peak = 0, reads = 0;
    store.readChunk = async (id) => {
        active++;
        reads++;
        peak = Math.max(peak, active);
        try {
            await new Promise(resolve => setTimeout(resolve, 1));
            return await read(id);
        }
        finally {
            active--;
        }
    };
    const script = `const {parentPort}=require('node:worker_threads');let snapshotCopies=0;const originalSlice=Uint8Array.prototype.slice;Uint8Array.prototype.slice=function(...args){if(this[0]===68&&this[1]===87&&this[2]===84&&this[3]===50)snapshotCopies++;return originalSlice.apply(this,args);};parentPort.on('message',m=>{if(m==='snapshotCopies')parentPort.postMessage({snapshotCopies});});import(${JSON.stringify(new URL("../../../packages/core/dist/workbook/columnar/worker.js", import.meta.url).href)}).then(({createWorkbookSessionWorkerServer})=>{const listeners=new Map();createWorkbookSessionWorkerServer({postMessage:(m,t)=>parentPort.postMessage(m,t),addEventListener:(_,fn)=>{const f=data=>fn({data});listeners.set(fn,f);parentPort.on('message',f);},removeEventListener:(_,fn)=>parentPort.off('message',listeners.get(fn))});});`, worker = new Worker(script, { eval: true }), listeners = new Map<Function, (data: unknown) => void>(), endpoint: KernelMessageEndpoint = { postMessage: (message, transfer) => worker.postMessage(message, transfer as ArrayBuffer[]), addEventListener(_, listener) { const fn = (data: unknown) => listener({ data }); listeners.set(listener, fn); worker.on("message", fn); }, removeEventListener(_, listener) {
            const fn = listeners.get(listener);
            if (fn)
                worker.off("message", fn);
        }, terminate() { void worker.terminate(); } };
    const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { createWorker: () => endpoint } });
    try {
        await session.open();
        expect(reads).toBe(1);
        await session.ensureChunksLoaded([...ids, ids[2]!, ids[79]!]);
        expect(session.loadedChunkIds).toHaveLength(80);
        expect(reads).toBe(80);
        expect(peak).toBeGreaterThan(1);
        expect(peak).toBeLessThanOrEqual(16);
        expect((await session.getCell("s1", 79 * 256, 0)).value).toBe(79);
        const copies = await new Promise<number>(resolve => {
            const listener = (data: { snapshotCopies?: number }) => {
                if (data.snapshotCopies !== undefined) { worker.off("message", listener); resolve(data.snapshotCopies); }
            };
            worker.on("message", listener);
            worker.postMessage("snapshotCopies");
        });
        expect(copies).toBe(0);
    }
    finally {
        await session.dispose();
    }
});
it("runs daily appearance, named styles, packed fill/clear, visibility and cancellation on the real Worker", async () => {
  const shared = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 1000, columnCount: 20, tileIds: ["s.t0.0"] }], strings: [""], styles: [null], numberFormats: [{ formatId: "num-0", builtinId: 0 }], dateSystem: "1900" as const }, engine = new ColumnarWorkbookStore(shared); engine.setCell("s", 0, 0, { value: 2 });
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "daily-worker", kind: "workbook", outline: [], chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" } }, assetIndex: {}, versionVector: {} }); await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared } }, ""); await store.commitChunkSnapshot("s.t0.0", encodeWorkbookTile(engine.tiles.get("s.t0.0")!), 0);
  const script = `const {parentPort}=require('node:worker_threads');import(${JSON.stringify(new URL("../../../packages/core/dist/workbook/columnar/worker.js", import.meta.url).href)}).then(({createWorkbookSessionWorkerServer})=>{const listeners=new Map();createWorkbookSessionWorkerServer({postMessage:(message,transfer)=>parentPort.postMessage(message,transfer),addEventListener:(_,listener)=>{const fn=data=>listener({data});listeners.set(listener,fn);parentPort.on('message',fn);},removeEventListener:(_,listener)=>parentPort.off('message',listeners.get(listener))});});`, worker = new Worker(script, { eval: true }), listeners = new Map<Function, (value: unknown) => void>(), endpoint: KernelMessageEndpoint = { postMessage: (message, transfer) => worker.postMessage(message, transfer as ArrayBuffer[]), addEventListener(_, listener) { const fn = (data: unknown) => listener({ data }); listeners.set(listener, fn); worker.on("message", fn); }, removeEventListener(_, listener) { const fn = listeners.get(listener); if (fn) worker.off("message", fn); }, terminate() { void worker.terminate(); } }, session = createWorkbookKernelSession({ actorId: "worker-daily", store, clientOptions: { createWorker: () => endpoint } });
  try {
    await session.open(); const range = { sheetId: "s", from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }; await session.formatRanges([range], { color: "#123456" }); expect((await session.getCell("s", 0, 0)).styleId).toBe(1);
    const apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: false }; await session.defineNamedCellStyle({ styleId: "named", cssClass: "named", numberFormatId: "num-0", apply }, { color: "#334455" }, { name: { name: "Named", styleId: "named", hidden: false, customBuiltin: false } }); expect(session.getStyles().themeCss).toContain("#334455"); await session.defineNamedCellStyle({ styleId: "named", cssClass: "named", numberFormatId: "num-0", apply }, { color: "#ff0000" }); expect(session.getStyles().themeCss).toContain("#ff0000");
    await session.fillRange("s", range, { from: { row: 0, column: 0 }, to: { row: 99, column: 19 } }, { mode: "copy", axis: "row", format: "source" }); expect((await session.getCell("s", 99, 19)).value).toBe(2); await session.clearRanges([{ ...range, to: { row: 99, column: 19 } }], "contents"); expect((await session.getCell("s", 99, 19)).value).toBeNull(); await session.undo(); expect((await session.getCell("s", 99, 19)).value).toBe(2);
    const revision = session.previewRevision, controller = new AbortController(), pending = session.fillRange("s", range, { from: { row: 0, column: 0 }, to: { row: 999, column: 19 } }, { mode: "copy", axis: "row", format: "source" }, controller.signal); setTimeout(() => controller.abort(), 5); await expect(pending).rejects.toMatchObject({ code: "OperationCancelled" }); await session.getCell("s", 0, 0); expect(session.previewRevision).toBe(revision);
    await expect(session.formatRanges([{ ...range, to: { row: 99, column: 19 } }], { color: "#334455" })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    const copy = await session.copySheet("s", "Copy"); await session.setSheetVisibility(copy, "hidden"); expect((session.getStyles().workbook.sheets.find(sheet => sheet.sheetId === copy)!.metadata as any).visibility).toBe("hidden");
  } finally { await session.dispose(); }
});
