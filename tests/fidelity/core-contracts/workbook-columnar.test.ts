import { describe, expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, CellValueType, BitSet, FenwickTree, createColumnarTile, encodeWorkbookTile, decodeWorkbookTile, WorkbookFormulaBridge, InMemoryWorkbookChunkStore, createWorkbookKernelSession } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookSharedData, WorkbookPackageStore } from "../../../packages/core/src/workbook/columnar/index.js";
import { InMemorySyncRelay } from "../../../packages/core/src/chunk-package/memory-store.js";
import * as assets from "../../../packages/core/src/document/assets.js";
const shared = (count = 600): WorkbookSharedData => ({ sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: count, columnCount: 20, tileIds: ["s1.t0.0", "s1.t1.0", "s1.t2.0"] }], strings: [""], styles: [null], dateSystem: "1900" });
async function fixture(): Promise<WorkbookPackageStore> {
    const data = shared(), source = new ColumnarWorkbookStore(data);
    source.setCell("s1", 0, 0, { value: 2 });
    source.setCell("s1", 300, 0, { value: 3 });
    source.setCell("s1", 599, 0, { value: 4 });
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "test", kind: "workbook", outline: [], chunkIndex: Object.fromEntries([...source.tiles.keys()].map(id => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...data, strings: source.strings.snapshot() } as never } }, "");
    for (const [id, tile] of source.tiles)
        await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
    return store;
}
describe("sparse typed workbook", () => {
    it("allocates no blank tile and uses column-major planes with optional formula caches", () => { const store = new ColumnarWorkbookStore(shared()); store.setCell("s1", 5, 2, { value: null }); expect(store.tiles.size).toBe(0); store.setCell("s1", 5, 2, { value: "中文𠀀" }); const tile = store.tiles.get("s1.t0.0")!; expect(tile.types[517]).toBe(CellValueType.String); expect(tile.formulaAstIds).toBeUndefined(); store.setCell("s1", 5, 3, { value: 2, formula: "=A1+1" }); expect(tile.formulaAstIds).toBeInstanceOf(Uint32Array); expect(store.getCell("s1", 5, 2).value).toBe("中文𠀀"); });
    it("encodes raw planes and rejects malformed types, NaN, bounds and unknown metadata", () => { const tile = createColumnarTile(0, 0), bytes = encodeWorkbookTile(tile), decoded = decodeWorkbookTile(bytes); expect(decoded.numbers).toBeInstanceOf(Float64Array); bytes[32] = 5; expect(decoded.types[0]).toBe(0); expect(() => decodeWorkbookTile(bytes)).toThrow(); const bad = encodeWorkbookTile(tile); new DataView(bad.buffer).setFloat64(32 + 8192, NaN, true); expect(() => decodeWorkbookTile(bad)).toThrow(); expect(() => decodeWorkbookTile(bad.subarray(0, 100))).toThrow(); });
    it("keeps million-row visibility at 125KB and maps variable/zero axis sizes", () => { expect(new BitSet(1000000).words.byteLength).toBe(125000); const tree = new FenwickTree(10, 20); tree.set(1, 0); tree.set(3, 40); expect(tree.prefix(4)).toBe(80); expect(tree.indexAt(20)).toBe(2); expect(tree.indexAt(79)).toBe(3); expect(tree.indexAt(80)).toBe(4); });
    it("sorts stable permutations, filters typed data and returns a transferable viewport", () => {
        const store = new ColumnarWorkbookStore(shared(5));
        for (const [row, value] of [4, 2, 2, 1, 3].entries())
            store.setCell("s1", row, 0, { value });
        expect([...store.sortRows("s1", 0)]).toEqual([3, 1, 2, 4, 0]);
        expect(store.filterRows("s1", 0, v => typeof v === "number" && v > 2).get(1)).toBe(true);
        const projection = store.projectViewport({ sheetId: "s1", row: 0, column: 0, rows: 5, columns: 2 });
        expect(projection.transferables).toEqual([projection.frame.buffer]);
        expect(new DataView(projection.frame.buffer).getFloat64(40, true)).toBe(4);
    });
    it("reuses first-party formula dependencies and 1900 date/locale formatting", () => { const store = new ColumnarWorkbookStore(shared()), bridge = new WorkbookFormulaBridge(store); store.setCell("s1", 0, 0, { value: 5 }); store.setCell("s1", 0, 1, { value: null, formula: "=SUM(A1:A2)+1" }); bridge.register({ sheetId: "s1", row: 0, column: 1 }, "=SUM(A1:A2)+1"); bridge.recalculate([{ sheetId: "s1", row: 0, column: 0 }]); expect(store.getCell("s1", 0, 1).value).toBe(6); expect(bridge.formatter.format(60, { code: "yyyy-mm-dd" })).toMatchObject({ kind: "parts" }); bridge.dispose(); });
    it("opens one tile, edits cold formula dependencies, undo/reopens and never hashes hot paths", async () => { const store = await fixture(), read = vi.spyOn(store, "readChunk"), sha = vi.spyOn(assets, "assetDigest"), session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await session.open(); expect(read.mock.calls.map(c => c[0])).toEqual(["s1.t0.0"]); await session.setCell("s1", 0, 1, { value: null, formula: "=A301+1" }); expect((await session.getCell("s1", 0, 1)).value).toBe(4); await session.setCell("s1", 300, 0, { value: 8 }); expect((await session.getCell("s1", 0, 1)).value).toBe(9); await session.undo(); expect((await session.getCell("s1", 300, 0)).value).toBe(3); await session.redo(); expect((await session.getCell("s1", 300, 0)).value).toBe(8); await session.projectViewport({ sheetId: "s1", row: 0, column: 0, rows: 50, columns: 20 }); expect(sha).not.toHaveBeenCalled(); await session.flush(); await session.dispose(); const reopened = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await reopened.open(); expect((await reopened.getCell("s1", 0, 1)).formula).toBe("=A301+1"); await reopened.dispose(); sha.mockRestore(); });
    it("synchronizes review decisions and preserves later human cell edits during undo/revert", async () => { const relay = new InMemorySyncRelay(), a = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "a", store: await fixture(), transport: relay.createTransport(), allowDirectCommit: true }), b = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "b", store: await fixture(), transport: relay.createTransport(), allowDirectCommit: true }), agent = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "agent", actorKind: "agent", store: await fixture(), transport: relay.createTransport(), allowDirectCommit: true }); await a.open(); await b.open(); await agent.open(); await agent.setCell("s1", 0, 0, { value: 11 }, { agentRunId: "run" }); await new Promise(resolve => setTimeout(resolve, 10)); expect(a.suggestions()).toHaveLength(1); await a.acceptBranch("sug:run"); await new Promise(resolve => setTimeout(resolve, 10)); expect(b.suggestions()).toHaveLength(0); expect((await b.getCell("s1", 0, 0)).value).toBe(11); await b.setCell("s1", 0, 0, { value: 12 }); await new Promise(resolve => setTimeout(resolve, 10)); await a.undo(); expect((await a.getCell("s1", 0, 0)).value).toBe(12); await agent.setCell("s1", 1, 0, { value: 9 }, { branchId: "main", agentRunId: "direct" }); await new Promise(resolve => setTimeout(resolve, 10)); await a.revertAgentRun("direct"); expect((await a.getCell("s1", 1, 0)).value).toBe(null); await Promise.all([a.dispose(), b.dispose(), agent.dispose()]); });
    it("validates the entire remote batch before modifying any cell", async () => { const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store: await fixture() }); await session.open(); await expect(session.applyRemoteOps([{ opId: { actor: "r", seq: 1 }, clock: 1, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s1", row: 0, column: 0, cell: { value: 99 } } } }, { opId: { actor: "r", seq: 2 }, clock: 2, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "0.1", key: "cell", value: { sheetId: "s1", row: 0, column: 1, cell: {} as never } } }])).rejects.toThrow(); expect((await session.getCell("s1", 0, 0)).value).toBe(2); await session.dispose(); });
});
it("rejects invalid error payloads and unknown styles before allocating or partially editing tiles", async () => {
    const store = new ColumnarWorkbookStore(shared());
    for (const cell of [{ value: 123, error: true }, { value: "bad-error", error: true }, { value: null, error: true }, { value: 1, styleId: 5 }]) expect(() => store.setCell("s1", 0, 0, cell)).toThrow();
    expect(store.tiles.size).toBe(0);
    store.setCell("s1", 0, 0, { value: "#REF!", error: true }); expect(store.getCell("s1", 0, 0)).toEqual({ value: "#REF!", error: true });
    const session = createWorkbookKernelSession({ actorId: "validation", store: await fixture(), clientOptions: { inlineFallback: true } }); await session.open();
    const envelope = { clock: 1, chunkId: "s1.t0.0", branchId: "main" as const, actorKind: "human" as const };
    await expect(session.applyRemoteOps([
      { ...envelope, opId: { actor: "r", seq: 1 }, payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s1", row: 0, column: 0, cell: { value: 99 } } } },
      { ...envelope, clock: 2, opId: { actor: "r", seq: 2 }, payload: { kind: "map-set", nodeId: "0.1", key: "cell", value: { sheetId: "s1", row: 0, column: 1, cell: { value: 2, styleId: 1000 } } } },
    ])).rejects.toThrow(); expect((await session.getCell("s1", 0, 0)).value).toBe(2); await session.dispose();
});

it("Wave 0 commits a cross-tile branch in one calculation, notification, batch and undo step", async () => {
    const sendSyncFrame = vi.fn(), session = createWorkbookKernelSession({ actorId: "human", store: await fixture(),
        clientOptions: { inlineFallback: true }, transport: { connect: async () => {}, disconnect() {}, sendSyncFrame,
            sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} } });
    await session.open();
    const ops = [0, 300, 599].map((row, i) => ({ branchId: "sug:many" as const, agentRunId: "many", actorKind: "agent" as const,
        opId: { actor: "robot", seq: i + 1 }, clock: i + 2, chunkId: "s1.t" + i + ".0",
        payload: { kind: "map-set" as const, nodeId: row + ".0", key: "cell", value: { sheetId: "s1", row, column: 0, cell: { value: 20 + i } } } }));
    await session.applyRemoteOps(ops);
    const change = vi.fn(), calc = vi.spyOn(WorkbookFormulaBridge.prototype, "recalculate");
    session.onChange(change); sendSyncFrame.mockClear();
    const values = () => Promise.all([0, 300, 599].map(row => session.getCell("s1", row, 0).then(cell => cell.value)));
    await session.acceptBranch("sug:many");
    expect([calc, change, sendSyncFrame].map(spy => spy.mock.calls.length)).toEqual([1, 1, 1]);
    expect(await values()).toEqual([20, 21, 22]);
    expect(session.suggestions()).toEqual([]);
    await session.undo(); expect(await values()).toEqual([2, 3, 4]); expect(session.canUndo).toBe(false);
    await session.redo(); expect(await values()).toEqual([20, 21, 22]);
    await session.applyRemoteOps(ops.map((op, i) => ({ ...op, opId: { actor: "robot", seq: 4 + i }, clock: 50 + i })));
    change.mockClear(); sendSyncFrame.mockClear(); calc.mockClear();
    await session.rejectBranch("sug:many");
    expect([calc, change, sendSyncFrame].map(spy => spy.mock.calls.length)).toEqual([1, 1, 1]);
    await session.undo(); expect(session.suggestions()).toHaveLength(3);
    await session.redo(); expect(session.suggestions()).toHaveLength(0);
    calc.mockRestore(); await session.dispose();
});
