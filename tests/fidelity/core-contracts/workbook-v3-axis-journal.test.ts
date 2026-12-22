import { expect, it } from "vitest";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
import type { KernelValue, OpEnvelope } from "../../../packages/core/src/kernel/types.js";
import {
    ColumnarWorkbookStore, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore,
    type WorkbookV3SharedData,
} from "../../../packages/core/src/workbook-v3/index.js";

const range = (row: number, column: number) => ({ sheetId: "s", from: { row: 0, column: 0 }, to: { row, column } });
const sheet = (rowCount: number, columnCount: number) => ({ sheetId: "s", name: "Source", rowCount, columnCount, tileIds: [] });
function source(rows = 4, columns = 2, extra: Partial<WorkbookV3SharedData> = {}) {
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
