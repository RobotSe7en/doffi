import { decodeSyncFrame, encodeSyncFrame } from "../src/chunk-package/sync-codec.js";
import type { OpEnvelope } from "../src/kernel/types.js";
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

const block = (rows: number, columns = 20) => ({ sheetId: "s", from: { row: 0, column: 0 }, to: { row: rows - 1, column: columns - 1 } });
const inline = { inlineFallback: true } as const;

it("sorts all 10 million cells with one row permutation, one compact undo and streamed redo", async () => {
    const source = await sheets(500000), peerSource = await sheets(500000);
    const frames: Uint8Array[] = [];
    const human = createWorkbookKernelSession({ store: source.store, actorId: "human", maxResidentTiles: 12, clientOptions: inline,
        onLocalOperations: operations => frames.push(encodeSyncFrame({ kind: "opBatch", operations })) });
    const peer = createWorkbookKernelSession({ store: peerSource.store, actorId: "peer", maxResidentTiles: 12, clientOptions: inline });
    try {
        await Promise.all([human.open(), peer.open()]);
        const sync = async () => {
            const event = decodeSyncFrame(frames[frames.length - 1]!);
            if (event.kind !== "opBatch") throw new Error("Expected op batch.");
            expect(event.operations).toHaveLength(1);
            await peer.applyRemoteOps(event.operations);
            await peer.applyRemoteOps(event.operations);
        };
        await human.sortRange(block(500000), [{ column: 0, descending: true }, { column: 1 }]);
        expect(frames).toHaveLength(1);
        expect(frames[0]!.length).toBeLessThan(2_100_000);
        expect(human.loadedChunkIds.length).toBeLessThanOrEqual(12);
        expect([...human.changedRangeTileIds()]).toHaveLength(1954);
        await sync();
        expect((await human.getCell("s", 0, 19)).value).toBe(9999999);
        expect((await peer.getCell("s", 499999, 19)).value).toBe(19);
        expect([...human.changedTileCells("s.t0.0")]).toHaveLength(5120);
        await human.undo();
        await sync();
        expect(frames[1]!.length).toBeLessThan(1024);
        expect((await human.getCell("s", 499999, 19)).value).toBe(9999999);
        expect((await peer.getCell("s", 0, 19)).value).toBe(19);
        expect(human.canUndo).toBe(false);
        await human.redo();
        await sync();
        expect((await peer.getCell("s", 1234, 5)).value).toBe((499999 - 1234) * 20 + 5);
        expect(frames[2]!.length).toBeLessThan(1024);
        human.releaseCleanTiles();
        expect(human.loadedChunkIds.length).toBeLessThanOrEqual(1);
    } finally { await human.dispose(); await peer.dispose(); }
}, 120000);

it("persists a chain of fill, literal replacement and sort with an unrelated later edit", async () => {
    const { store, ids } = await sheets(6000);
    for (const id of ids) await store.commitChunkSnapshot(id, (await store.readChunk(id)).snapshot!, 0);
    const frames: OpEnvelope[][] = [];
    const human = createWorkbookKernelSession({ store, actorId: "human", maxResidentTiles: 2, clientOptions: inline, onLocalOperations: ops => frames.push([...ops]) });
    const peer = createWorkbookKernelSession({ store, actorId: "reader", maxResidentTiles: 2, clientOptions: inline });
    try {
        await human.open();
        await human.setCell("s", 0, 0, { value: "費用+Tax" });
        await human.fillRange("s", block(1, 1), block(6000, 18), { axis: "row", mode: "copy", format: "source" });
        const first = await human.findCells(block(6000), { text: "+tax" }, { limit: 3 });
        expect([...first.coordinates]).toEqual([0, 0, 1, 0, 2, 0]);
        const next = await human.findCells(block(6000), { text: "+tax" }, { limit: 2, start: first.next! });
        expect([...next.coordinates]).toEqual([3, 0, 4, 0]);
        expect(await human.replaceAll(block(6000), { text: "+tax" }, "$1")).toBe(108000);
        expect(frames.map(ops => ops.length)).toEqual([1, 1, 1]);
        expect((await human.getCell("s", 5000, 12)).value).toBe("費用$1");
        await human.undo();
        expect((await human.getCell("s", 5000, 12)).value).toBe("費用+Tax");
        await human.redo();
        await human.sortRange(block(6000), 19, true);
        await human.setCell("s", 0, 0, { value: "later" });
        await human.flush();
        await peer.open();
        expect((await peer.getCell("s", 0, 0)).value).toBe("later");
        expect((await peer.getCell("s", 0, 19)).value).toBe(119999);
        expect((await peer.getCell("s", 5999, 0)).value).toBe("費用$1");
        expect((await peer.getCell("s", 5999, 19)).value).toBe(19);
        expect((await peer.getCell("s", 2048, 7)).value).toBe("費用$1");
    } finally { await human.dispose(); await peer.dispose(); }
});

it("allows independent foreground input, rejects interfering writes and cancels before publication", async () => {
    const { store } = await sheets(100000);
    const human = createWorkbookKernelSession({ store, actorId: "human", maxResidentTiles: 8, clientOptions: inline });
    try {
        await human.open();
        const read = store.readChunk.bind(store);
        for (const mode of ["independent", "conflict", "abort"]) {
            const controller = new AbortController();
            const latch = () => {
                let resolve!: () => void;
                const promise = new Promise<void>(done => { resolve = done; });
                return { resolve, promise };
            };
            const entered = latch(), release = latch();
            store.readChunk = async id => {
                if (id === "s.t21.0") { entered.resolve(); await release.promise; }
                return read(id);
            };
            human.releaseCleanTiles();
            const work = human.sortRange(block(100000, 5), 1, mode === "independent", controller.signal);
            await Promise.race([entered.promise, work]);
            await human.projectViewport({ sheetId: "s", row: 90000, column: 0, rows: 10, columns: 5 });
            await human.setCell("s", 90000, mode === "conflict" ? 3 : 18, { value: mode });
            if (mode === "abort") controller.abort();
            release.resolve();
            if (mode === "independent") await work;
            else await expect(work).rejects.toMatchObject({ code: mode === "abort" ? "OperationCancelled" : "RevisionConflict" });
            expect((await human.getCell("s", 90000, mode === "conflict" ? 3 : 18)).value).toBe(mode);
            expect((await human.getCell("s", 0, 1)).value).toBe(1999981);
        }
    } finally { await human.dispose(); }
}, 30000);
