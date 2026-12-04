import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, InMemoryWorkbookChunkStore, encodeWorkbookTile, WorkbookFormulaBridge, StyleTable } from "../src/workbook-v3/index.js";
import type { WorkbookV3SharedData } from "../src/workbook-v3/index.js";
import * as digest from "../src/document/assets.js";
import * as codec from "../src/workbook-v3/codec.js";
import { InMemorySyncRelay } from "../src/chunk-package/memory-store.js";
import { encodeSyncFrame, decodeSyncFrame } from "../src/chunk-package/sync-codec.js";
async function fixture() {
    const shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 600, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }], strings: [""], styles: [null], dateSystem: "1900" }, engine = new ColumnarWorkbookStore(shared);
    engine.setCell("s", 0, 0, { value: 1 });
    engine.setCell("s", 300, 0, { value: 2 });
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "regression", kind: "workbook", outline: [], chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" }, "s.t1.0": { snapshotPath: "chunks/s.t1.0.snap.bin" } }, assetIndex: {}, versionVector: {} });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared as never } }, "");
    for (const [id, tile] of engine.tiles)
        await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
    return store;
}
it("cold load decodes once with no encode or digest; new Tile edits survive reopen", async () => { const store = await fixture(), sha = vi.spyOn(digest, "assetDigest"), encode = vi.spyOn(codec, "encodeWorkbookTile"), decode = vi.spyOn(codec, "decodeWorkbookTile"), session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await session.open(); decode.mockClear(); await session.ensureChunksLoaded(["s.t1.0"]); expect(decode).toHaveBeenCalledTimes(1); expect(encode).not.toHaveBeenCalled(); expect(sha).not.toHaveBeenCalled(); await session.setCell("s", 1, 40, { value: "new tile" }); expect(sha).not.toHaveBeenCalled(); await session.flush(); expect(sha).toHaveBeenCalledTimes(1); await session.dispose(); const next = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await next.open(); expect((await next.getCell("s", 1, 40)).value).toBe("new tile"); expect(next.getStyles().workbook.sheets[0]!.tileIds).toContain("s.t0.1"); await next.dispose(); vi.restoreAllMocks(); });
it("replays persisted formulas with fresh dependent caches", async () => { const store = await fixture(), first = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await first.open(); await first.setCell("s", 0, 1, { value: null, formula: "=A301*3" }); await first.setCell("s", 300, 0, { value: 5 }); await first.flush(); await first.dispose(); const second = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await second.open(); expect((await second.getCell("s", 0, 1)).value).toBe(15); await second.dispose(); });
it("uses topological results through a chain deeper than the scalar recursion limit", () => {
    const count = 200, shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: count + 1, columnCount: 1, tileIds: ["s.t0.0"] }], strings: [""], styles: [null], dateSystem: "1900" }, store = new ColumnarWorkbookStore(shared), bridge = new WorkbookFormulaBridge(store);
    store.setCell("s", 0, 0, { value: 1 });
    for (let row = 1; row <= count; row++) {
        const formula = `=A${row}+1`;
        store.setCell("s", row, 0, { value: null, formula });
        bridge.register({ sheetId: "s", row, column: 0 }, formula);
    }
    bridge.recalculate([{ sheetId: "s", row: 0, column: 0 }]);
    expect(store.getCell("s", count, 0).value).toBe(count + 1);
    bridge.dispose();
});
it("initializes hidden/fixed axes and measures automatic rows using unhidden column widths", () => { const shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 10, columnCount: 5, tileIds: [], metadata: { defaultColumnWidth: 8, defaultColumnWidthUnit: "baseCharacters", rowDimensions: [{ from: 1, to: 1, heightPt: 30 }, { from: 2, to: 2, hidden: true }], columnDimensions: [{ from: 1, to: 1, width: 10, hidden: true }], defaultRowHeightCustom: false } as never }], strings: [""], styles: [null], dateSystem: "1900" }, store = new ColumnarWorkbookStore(shared, 7); expect(store.rowHeights.get("s")!.get(1)).toBe(40); expect(store.rowHeights.get("s")!.get(2)).toBe(0); expect(store.hiddenRows.get("s")!.get(2)).toBe(true); expect(store.columnWidths.get("s")!.get(0)).toBe(61); expect(store.columnWidths.get("s")!.get(1)).toBe(0); expect(store.measurementColumnWidths.get("s")!.get(1)).toBe(70); store.setMeasuredRowHeight("s", 0, 55); store.setMeasuredRowHeight("s", 1, 55); expect(store.rowHeights.get("s")!.get(0)).toBe(55); expect(store.rowHeights.get("s")!.get(1)).toBe(40); });
it("answers an up-to-date handshake without resending operation history", async () => { const relay = new InMemorySyncRelay(), ta = relay.createTransport(), tb = relay.createTransport(), send = vi.spyOn(ta, "sendSyncFrame"), a = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "a", store: await fixture(), transport: ta }), b = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "b", store: await fixture(), transport: tb }); await a.open(); await b.open(); await a.setCell("s", 0, 0, { value: 3 }); await new Promise(resolve => setTimeout(resolve, 10)); send.mockClear(); tb.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: { a: 1 } })); await new Promise(resolve => setTimeout(resolve, 10)); expect(send.mock.calls.map(([frame]) => decodeSyncFrame(frame)).filter(frame => frame.kind === "opBatch")).toEqual([]); await a.dispose(); await b.dispose(); });
it("rejects invalid formula batches before replacing earlier valid cell values", async () => { const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store: await fixture() }); await session.open(); const base = { clock: 1, chunkId: "s.t0.0", branchId: "main" as const, actorKind: "human" as const }; await expect(session.applyRemoteOps([{ ...base, opId: { actor: "r", seq: 1 }, payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s", row: 0, column: 0, cell: { value: 99 } } } }, { ...base, clock: 2, opId: { actor: "r", seq: 2 }, payload: { kind: "map-set", nodeId: "0.1", key: "cell", value: { sheetId: "s", row: 0, column: 1, cell: { value: null, formula: "=SUM(" } } } }])).rejects.toThrow(); expect((await session.getCell("s", 0, 0)).value).toBe(1); await session.dispose(); });
it("owns and freezes deduplicated style values across host mutations", () => { const input = { font: { name: "宋体", bold: true }, colors: ["red"] }, styles = new StyleTable(), id = styles.intern(input); input.font.name = "mutated"; input.colors[0] = "blue"; expect(styles.get(id)).toEqual({ font: { name: "宋体", bold: true }, colors: ["red"] }); expect(styles.intern({ colors: ["red"], font: { bold: true, name: "宋体" } })).toBe(id); const stored = styles.get(id) as {
    font: {
        name: string;
    };
}; expect(() => { stored.font.name = "bad"; }).toThrow(); expect(styles.snapshot()[id]).toBe(stored); });
