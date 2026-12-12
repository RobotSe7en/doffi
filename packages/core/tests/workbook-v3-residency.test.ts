import { expect, it } from "vitest";
import {
    CellValueType, createColumnarTile, createWorkbookKernelSession, encodeWorkbookTile,
    InMemoryWorkbookChunkStore, tileOffset, workbookTileId,
} from "../src/workbook-v3/index.js";

async function sheets(rows: number) {
    const ids = Array.from({ length: Math.ceil(rows / 256) }, (_, r) => workbookTileId("s", r, 0));
    const base = new InMemoryWorkbookChunkStore({
        formatVersion: 2, documentId: "resident", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
        chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: "chunks/" + id + ".snap.bin" }])),
    });
    await base.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: [{ sheetId: "s", name: "Sheet", rowCount: rows, columnCount: 20, tileIds: ids }],
            strings: [""], styles: [null], dateSystem: "1900",
        },
    } }, "");
    // Generate a real 20-column backing snapshot on demand. The adapter owns
    // its bytes and can reproduce an evicted tile without a second 272MB cache.
    const read = base.readChunk.bind(base);
    let reads = 0;
    base.readChunk = async id => {
        reads++;
        const persisted = await read(id);
        if (persisted.snapshot) return persisted;
        const tile = createColumnarTile(Number(id.split(".")[1]!.slice(1)), 0);
        for (let c = 0; c < 20; c++)
            for (let r = 0; r < 256 && tile.tileRow * 256 + r < rows; r++) {
                const at = tileOffset(r, c);
                tile.types[at] = CellValueType.Number;
                tile.numbers[at] = (tile.tileRow * 256 + r) * 20 + c;
            }
        return { snapshot: encodeWorkbookTile(tile) };
    };
    return { store: base, ids, get reads() { return reads; } };
}

it("bounds clean snapshots throughout a complete 500,000 x 20 scan", async () => {
    const source = await sheets(500000);
    const session = createWorkbookKernelSession({ store: source.store, actorId: "reader", maxResidentTiles: 8, clientOptions: { inlineFallback: true } });
    try {
        await session.open();
        let peak = 0;
        for (const id of source.ids) {
            await session.ensureChunksLoaded([id]);
            peak = Math.max(peak, session.store.tiles.size);
        }
        expect(source.reads).toBe(1954);
        expect(peak).toBe(8);
        expect(await session.getCell("s", 499999, 19)).toEqual({ value: 9999999 });
        await session.ensureChunksLoaded(source.ids.slice(0, 16));
        expect(session.loadedChunkIds).toEqual(source.ids.slice(0, 16));
        session.releaseCleanTiles();
        expect(session.loadedChunkIds).toEqual([]);
        expect(await session.getCell("s", 499999, 19)).toEqual({ value: 9999999 });
        expect(source.reads).toBe(1954 + 16 + 1);
    } finally { await session.dispose(); }
});

it("preserves edits, formula cache offsets and dependencies when replacing an equally sized resident set", async () => {
    const { store, ids } = await sheets(1024);
    const session = createWorkbookKernelSession({ store, actorId: "human", maxResidentTiles: 1, clientOptions: { inlineFallback: true } });
    try {
        await session.open();
        await session.setCell("s", 256, 2, { value: null, formula: "=A1+2" });
        session.releaseCleanTiles();
        expect(session.loadedChunkIds).toEqual([ids[1]]);
        expect([...session.changedTileCells(ids[1]!)]).toEqual([512]);
        await session.setCell("s", 0, 0, { value: 47 });
        await session.getCell("s", 513, 3);
        await session.getCell("s", 800, 3);
        session.releaseCleanTiles();
        expect([...session.changedTileCells(ids[0]!)]).toEqual([0]);
        expect((await session.getCell("s", 256, 2)).value).toBe(49);
        expect(() => [...session.changedTileCells(ids[2]!)]).toThrow(/Load the tile/);
        await session.undo();
        expect((await session.getCell("s", 256, 2)).value).toBe(2);
    } finally { await session.dispose(); }
});
