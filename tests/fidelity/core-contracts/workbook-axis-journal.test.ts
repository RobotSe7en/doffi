import { expect, it } from "vitest";
import { encodeOpLogFrame } from "../../../packages/core/src/chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
import type { KernelValue, OpEnvelope } from "../../../packages/core/src/kernel/types.js";
import {
    ColumnarWorkbookStore, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore,
    type WorkbookSharedData,
} from "../../../packages/core/src/workbook/columnar/index.js";

const range = (row: number, column: number) => ({ sheetId: "s", from: { row: 0, column: 0 }, to: { row, column } });
const sheet = (rowCount: number, columnCount: number) => ({ sheetId: "s", name: "Source", rowCount, columnCount, tileIds: [] });
function source(rows = 4, columns = 2, extra: Partial<WorkbookSharedData> = {}) {
    return new ColumnarWorkbookStore({ sheets: [sheet(rows, columns)], styles: [null, { color: "#123456" }],
        strings: [""], dateSystem: "1900", ...extra });
}
async function open(store: InMemoryWorkbookChunkStore, actorId: string, ops: OpEnvelope[] = []) {
    const session = createWorkbookKernelSession({ store, actorId, clientOptions: { inlineFallback: true },
        onLocalOperations: batch => ops.push(...batch) });
    await session.open();
    return session;
}
async function fixture(engine: ColumnarWorkbookStore, actorId = "writer") {
    const ids = [...engine.tiles.keys()], ops: OpEnvelope[] = [];
    const store = new InMemoryWorkbookChunkStore({
        formatVersion: 2, documentId: "axis", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
        chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: "chunks/" + id + ".snap.bin" }])),
    });
    const sheets = engine.shared.sheets.map(s => ({ ...s, tileIds: ids.filter(id => id.startsWith(s.sheetId + ".")) }));
    const data = { ...engine.shared, sheets, strings: engine.strings.snapshot() };
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: data as unknown as KernelValue,
    } }, "");
    for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
    return { store, ops, s: await open(store, actorId, ops) };
}

it.each(["sort", "insert", "delete"])("undoes a physical write and its underlying %s in either direction", async kind => {
    const engine = source();
    engine.setCell("s", 0, 0, { value: 4272 });
    engine.setCell("s", 1, 0, { value: 4273 });
    const { s, store } = await fixture(engine);
    const values = async () => [(await s.getCell("s", 0, 0)).value, (await s.getCell("s", 1, 0)).value];
    try {
        if (kind === "sort") await s.sortRange(range(1, 0), 0, true);
        else if (kind === "insert") await s.insertRows("s", 0);
        else await s.deleteRows("s", 0);
        const shifted = kind === "sort" ? [4273, 4272] : kind === "insert" ? [null, 4272] : [4273, null];
        expect(await values()).toEqual(shifted);
        await s.setCell("s", 0, 0, { value: 777 });
        await s.undo();
        expect(await values()).toEqual(shifted);
        await s.undo();
        expect(await values()).toEqual([4272, 4273]);
        await s.redo();
        expect(await values()).toEqual(shifted);
        await s.redo();
        expect(await values()).toEqual([777, shifted[1]]);
        await s.undo(); await s.undo(); await s.flush();
        const reader = await open(store, "reader");
        try { expect((await reader.getCell("s", 0, 0)).value).toBe(4272); } finally { await reader.dispose(); }
    } finally { await s.dispose(); }
});

it("reopens a historical 5000-row fill after deleting the last row", async () => {
    const engine = source(5000, 8);
    for (let column = 0; column < 8; column++) engine.setCell("s", 0, column, { value: column + 1, styleId: 1 });
    const { s, store } = await fixture(engine);
    try {
        await s.fillRange("s", range(0, 7), range(4999, 7), { mode: "copy", axis: "row", format: "source" });
        await s.deleteRows("s", 4999); await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect(reader.getStyles().workbook.sheets[0]!.rowCount).toBe(4999);
        for (const row of [0, 255, 256, 4998]) for (let column = 0; column < 8; column++)
            expect(await reader.getCell("s", row, column)).toMatchObject({ value: column + 1, styleId: 1 });
    } finally { await reader.dispose(); }
});

it("keeps the physical predecessor and rejects late writes after a peer undoes a sort", async () => {
    const engine = source();
    engine.setCell("s", 1, 0, { value: 4273 });
    const { s, ops } = await fixture(engine), { s: peer } = await fixture(engine, "peer");
    try {
        await s.setCell("s", 0, 0, { value: 4272 });
        await s.sortRange(range(1, 0), 0, true);
        await s.setCell("s", 0, 0, { value: 777 });
        await s.setCell("s", 0, 0, { value: 888 });
        await s.undo(); await s.undo(); await s.undo();
        const frame = decodeSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: ops }));
        if (frame.kind !== "opBatch") throw new Error("Missing operations");
        for (const i of [0, 1, 5, 6, 2, 3, 4, 5]) await peer.applyRemoteOps([frame.operations[i]!]);
        expect((await peer.getCell("s", 0, 0)).value).toBe(4272);
        await s.undo();
        expect((await s.getCell("s", 0, 0)).value).toBeNull();
    } finally { await s.dispose(); await peer.dispose(); }
});

it("round-trips forty X-17 catalog versions under both decoding budgets", async () => {
    const formulaIndex = Array.from({ length: 10000 }, (_, row) => ({
        sheetId: "s", row, column: 19, expression: row ? "=T" + row + "+B" + (row + 1) : "=A1+B1",
    }));
    const engine = source(50000, 20, { formulaIndex });
    for (let row = 0; row < 50000; row++) for (let column = 0; column < 20; column++)
        engine.setCell("s", row, column, column === 19 && row < 10000 ?
            { value: row + 1, formula: formulaIndex[row]!.expression } : { value: row * 20 + column });
    const { s, store, ops } = await fixture(engine);
    try {
        for (let i = 0; i < 5; i++) {
            await s.insertRows("s", 2); await s.deleteRows("s", 2);
            await s.insertColumns("s", 1); await s.deleteColumns("s", 1);
        }
        expect((await s.getCell("s", 49999, 19)).value).toBe(999999);
        for (let i = 0; i < 20; i++) await s.undo();
        expect(s.canUndo).toBe(false);
        await s.flush();
        expect(ops).toHaveLength(40);
        expect(decodeSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: ops })).kind).toBe("opBatch");
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect(reader.getStyles().workbook.formulaIndex).toEqual(formulaIndex);
        expect((await reader.getCell("s", 9999, 19)).formula).toBe("=T9999+B10000");
        expect((await reader.getCell("s", 49999, 19)).value).toBe(999999);
    } finally { await reader.dispose(); }
}, 120000);

it("follows a cold source across both tile boundaries and keeps a clear between two shifts", async () => {
    const engine = source(256, 32);
    engine.setCell("s", 255, 31, { value: 41, styleId: 1 });
    engine.setCell("s", 255, 30, { value: 42 });
    const { s, store } = await fixture(engine);
    try {
        await s.insertColumns("s", 31, 1, { formatSource: "after" });
        expect(await s.getCell("s", 255, 31)).toEqual({ value: null, styleId: 1 });
        expect(await s.getCell("s", 255, 32)).toEqual({ value: 41, styleId: 1 });
        await s.setCell("s", 255, 30, { value: null });
        await s.insertRows("s", 1);
        expect(s.getStyles().workbook.sheets[0]!.tileIds).toContain("s.t1.1");
        expect(await s.getCell("s", 256, 32)).toEqual({ value: 41, styleId: 1 });
        expect((await s.getCell("s", 256, 30)).value).toBeNull();
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect((await reader.getCell("s", 256, 30)).value).toBeNull();
        expect(await reader.getCell("s", 256, 32)).toEqual({ value: 41, styleId: 1 });
        await reader.deleteRows("s", 1);
        await reader.deleteColumns("s", 31);
        expect(await reader.getCell("s", 255, 31)).toEqual({ value: 41, styleId: 1 });
        await reader.ensureChunksLoaded(["s.t1.1"]);
        expect([...reader.changedRangeTileIds()]).toContain("s.t1.1");
        expect(reader.store.getCell("s", 256, 32).value).toBeNull();
    } finally { await reader.dispose(); }
});

it("binds shifts to the winning catalog on duplicate, late and compensating delivery", async () => {
    const engine = source(300, 33);
    engine.setCell("s", 255, 31, { value: 9 });
    const a = await fixture(engine, "a"), z = await fixture(engine, "z");
    try {
        await a.s.insertRows("s", 0);
        await z.s.insertColumns("s", 0);
        await a.s.applyRemoteOps(z.ops);
        await z.s.applyRemoteOps(a.ops);
        for (const peer of [z.s, a.s]) {
            expect(peer.getStyles().workbook.sheets[0]).toMatchObject({ rowCount: 300, columnCount: 34 });
            expect((await peer.getCell("s", 255, 32)).value).toBe(9);
            expect((await peer.getCell("s", 256, 31)).value).toBeNull();
        }
        await z.s.undo(); await z.s.redo(); await z.s.insertRows("s", 0);
        await a.s.applyRemoteOps([z.ops[3]!, z.ops[1]!, z.ops[2]!, z.ops[0]!]);
        await a.s.flush();
        const reader = await open(a.store, "reader");
        try {
            expect((await reader.getCell("s", 256, 32)).value).toBe(9);
            expect((await reader.getCell("s", 255, 32)).value).toBeNull();
        } finally { await reader.dispose(); }
    } finally { await a.s.dispose(); await z.s.dispose(); }
});

it("preserves #REF! after delete and reinsert with zero net movement, including names and other sheets", async () => {
    const formulaIndex = [{ sheetId: "s", row: 0, column: 0, expression: "=B2" },
        { sheetId: "s", row: 2, column: 0, expression: "=B2" },
        { sheetId: "other", row: 0, column: 0, expression: "=Source!B2" }];
    const engine = source(4, 2, { formulaIndex, sheets: [sheet(4, 2), { ...sheet(4, 2), sheetId: "other", name: "Other" }],
        definedNames: [{ nameId: "n", name: "Seed", expression: "=Source!B2", origin: { row: 0, column: 0 } }] });
    for (const f of formulaIndex) engine.setCell(f.sheetId, f.row, f.column, { formula: f.expression, value: 42 });
    engine.setCell("s", 1, 1, { value: 42 });
    const { s, store } = await fixture(engine);
    try {
        await s.deleteRows("s", 1); await s.insertRows("s", 1);
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        for (const f of formulaIndex) expect(await reader.getCell(f.sheetId, f.row, f.column))
            .toMatchObject({ value: "#REF!", formula: "=#REF!", error: true });
        expect(reader.getStyles().workbook.definedNames).toMatchObject([{ expression: "=#REF!" }]);
    } finally { await reader.dispose(); }
});

it.each(["sort", "axis"])("keeps historical %s preimages across confirmed Node compaction", async kind => {
    const { compactChunkSnapshot } = await import("../../../packages/node/src/chunked/compaction.js");
    const engine = source(257, 2, { sheets: [sheet(257, 2), { ...sheet(2, 2), sheetId: "other", name: "Other" }] });
    engine.setCell("other", 0, 0, { value: 1 });
    engine.setCell("s", 0, 0, { value: 1 });
    engine.setCell("s", 256, 0, { value: 90 });
    const { s, store } = await fixture(engine);
    try {
        if (kind === "sort") await s.sortRange(range(256, 0), 0, true);
        else await s.deleteRows("s", 0, 256);
        await s.setCell("s", 256, 0, { value: 77 });
        await s.setCell("other", 0, 0, { value: 22 });
        await s.flush();
        const result = await compactChunkSnapshot(store, s.getManifest().versionVector);
        expect(result.chunks.find(chunk => chunk.chunkId === "other.t0.0")?.retainedOperations).toBe(0);
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect((await reader.getCell("other", 0, 0)).value).toBe(22);
        expect((await reader.getCell("s", 0, 0)).value).toBe(90);
        expect((await reader.getCell("s", 256, 0)).value).toBe(77);
    } finally { await reader.dispose(); }
});

it("sorts after merge compensation on an unflushed sheet with four axis shifts", async () => {
    const { s } = await fixture(source(100, 20));
    try {
        const sheetId = await s.addSheet("New");
        await s.setCells([4, 1, 2, 3].map((value, i) => ({ sheetId, row: 10 + (i >>> 1), column: i % 2, cell: { value } })));
        await s.insertRows(sheetId, 10); await s.undo(); await s.redo(); await s.deleteRows(sheetId, 10);
        await s.insertColumns(sheetId, 0); await s.deleteColumns(sheetId, 0);
        const area = { sheetId, from: { row: 10, column: 0 }, to: { row: 11, column: 1 } };
        await s.mergeCells(area, { coveredContent: "clear" }); await s.undo(); await s.redo();
        await s.unmergeCells(area); await s.undo(); await s.undo();
        expect((await s.getCell(sheetId, 11, 0)).value).toBe(2);
        await s.sortRange(area, 0);
        expect((await s.getCell(sheetId, 10, 0)).value).toBe(2);
    } finally { await s.dispose(); }
});

it("reprojects a resident destination on a late physical source before its winning axis", async () => {
    const engine = source(256, 32);
    engine.setCell("s", 255, 31, { value: 7, styleId: 1 });
    const { s, ops } = await fixture(engine), { s: peer, store } = await fixture(engine, "peer");
    try {
        await s.setCell("s", 255, 31, { value: 42 });
        await s.insertRows("s", 1);
        await s.insertColumns("s", 1);
        await peer.applyRemoteOps([ops[2]!]);
        expect((await peer.getCell("s", 256, 32)).value).toBe(7);
        await peer.applyRemoteOps([ops[0]!, ops[1]!, ops[0]!]);
        expect((await peer.getCell("s", 256, 32)).value).toBe(42);
        expect((await peer.getCell("s", 255, 31)).value).toBeNull();
        await peer.flush();
        const reader = await open(store, "reader");
        try { expect((await reader.getCell("s", 256, 32)).value).toBe(42); } finally { await reader.dispose(); }
    } finally { await s.dispose(); await peer.dispose(); }
});

it("reopens fill, replace and sort around a rename, two shifts and a smaller final extent", async () => {
    const engine = source(300, 2);
    engine.setCell("s", 0, 0, { value: "abc", styleId: 1 });
    engine.setCell("s", 0, 1, { value: 1 });
    engine.setCell("s", 299, 1, { value: 2 });
    const { s, store } = await fixture(engine);
    try {
        await s.fillRange("s", range(0, 0), range(299, 0), { axis: "row", format: "source", mode: "copy" });
        await s.insertColumns("s", 1);
        expect(await s.replaceAll(range(299, 0), { text: "abc" }, "filled")).toBe(300);
        await s.setCell("s", 299, 0, { value: "last" });
        await s.sortRange(range(299, 2), 2, true);
        await s.renameSheet("s", "Renamed");
        await s.deleteRows("s", 280, 20);
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect(reader.getStyles().workbook.sheets[0]!.name).toBe("Renamed");
        expect((await reader.getCell("s", 0, 0)).value).toBe("last");
        expect(await reader.getCell("s", 279, 0)).toEqual({ value: "filled", styleId: 1 });
        expect((await reader.getCell("s", 0, 2)).value).toBe(2);
    } finally { await reader.dispose(); }
});

it("applies multiple accepted axis suggestions in order under one catalog receipt", async () => {
    const engine = source(256, 32);
    engine.setCell("s", 255, 31, { value: 7 });
    const { s, store } = await fixture(engine);
    try {
        for (const axis of ["row", "column"] as const)
            await s.proposeStructure({ kind: "axis", sheetId: "s", axis, action: "insert", count: 1, index: 0 }, { agentRunId: "move" });
        await s.acceptBranch("sug:move");
        expect((await s.getCell("s", 256, 32)).value).toBe(7);
        await s.undo();
        expect((await s.getCell("s", 255, 31)).value).toBe(7);
        await s.redo(); await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try { expect((await reader.getCell("s", 256, 32)).value).toBe(7); } finally { await reader.dispose(); }
});

it("redoes the original physical layer below a later sort and shift", async () => {
    const { s, store } = await fixture(source());
    try {
        await s.setCells([4272, 4273].map((value, row) => ({ sheetId: "s", row, column: 0, cell: { value } })));
        await s.sortRange(range(1, 0), 0, true);
        await s.insertRows("s", 0);
        await s.setCell("s", 1, 0, { value: 777 });
        for (let i = 0; i < 4; i++) await s.undo();
        expect((await s.getCell("s", 0, 0)).value).toBeNull();
        await s.redo(); await s.redo();
        expect((await s.getCell("s", 0, 0)).value).toBe(4273);
        await s.redo();
        expect((await s.getCell("s", 0, 0)).value).toBeNull();
        expect((await s.getCell("s", 1, 0)).value).toBe(4273);
        await s.redo(); await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect((await reader.getCell("s", 1, 0)).value).toBe(777);
        expect((await reader.getCell("s", 2, 0)).value).toBe(4272);
    } finally { await reader.dispose(); }
});

it("persists a cold unflushed source even when the last shift was undone without a viewport read", async () => {
    const { s, store } = await fixture(source(800, 40));
    try {
        await s.setCell("s", 700, 39, { value: 65 });
        await s.insertRows("s", 1, 256);
        await s.undo();
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open(store, "reader");
    try {
        expect((await reader.getCell("s", 700, 39)).value).toBe(65);
        expect((await reader.getCell("s", 956, 39)).value).toBeNull();
    } finally { await reader.dispose(); }
});

it("reads a saved pre-context fill within the sheet's former extent", async () => {
    const engine = source(4999, 8, { axisEdits: [{ sheetId: "s", axis: "row", action: "delete", index: 4999, count: 1 }] });
    engine.setCell("s", 0, 0, { value: 123, styleId: 1 });
    const { store, s } = await fixture(engine);
    await s.dispose();
    const styles = await store.readStyles(), chunkId = "s.t0.0";
    const data = { ...engine.shared, sheets: [{ ...sheet(4999, 8), tileIds: [chunkId] }], rangeChunks: [chunkId] };
    await store.writeStyles({ ...styles.tokens, workbook: { ...styles.tokens.workbook!, data: data as unknown as KernelValue } }, "");
    await store.writeChunkDelta(chunkId, encodeOpLogFrame([{ chunkId, clock: 1, opId: { actor: "old", seq: 1 },
        branchId: "main", actorKind: "human", payload: { kind: "map-set", key: "range", nodeId: "s", value: {
            kind: "fill", source: range(0, 0), range: range(4999, 0), seeds: [{ value: 123, styleId: 1 }],
            options: { axis: "row", format: "source", mode: "copy" },
        } } }]));
    const reader = await open(store, "reader");
    try { expect(await reader.getCell("s", 4998, 0)).toEqual({ value: 123, styleId: 1 }); } finally { await reader.dispose(); }
});
