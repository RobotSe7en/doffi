import { Worker } from "node:worker_threads";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
import type { OpEnvelope } from "../../../packages/core/src/kernel/types.js";
import { expect, it } from "vitest";
import {
    CellValueType, createColumnarTile, createWorkbookKernelSession, encodeWorkbookTile,
    InMemoryWorkbookChunkStore, tileOffset, workbookTileId,
} from "../../../packages/core/src/workbook/columnar/index.js";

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

it("keeps Worker viewport and input responsive during half-million-row operations and bounds Worker allocations", async () => {
    const { store } = await sheets(500000);
    const styles = await store.readStyles(), workbook = styles.tokens.workbook!;
    const selection = block(500000, 19);
    const rule = {
        ruleId: "bar", sheetId: "s", ranges: [{ from: selection.from, to: selection.to }], origin: selection.from,
        priority: 2, showValue: true, stopIfTrue: false, dialect: "legacy", kind: "dataBar", minLength: 10, maxLength: 90,
        fillClass: "fill", gradient: false, border: false, direction: "context", axisPosition: "none",
        negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true,
        thresholds: [{ gte: true, type: "min" }, { gte: true, type: "percentile", value: 50 }],
    };
    await store.writeStyles({ ...styles.tokens, workbook: { ...workbook, data: { ...workbook.data as object, visualRules: [rule] } } }, styles.themeCss + ".fill{--office-scale-color:#123456}");
    const script = [
        "const {parentPort}=require('node:worker_threads');",
        "let peak=0; setInterval(()=>{const {heapUsed,external}=process.memoryUsage();",
        "if(heapUsed+external>peak){peak=heapUsed+external;parentPort.postMessage({peak});}},5);",
        "import(" + JSON.stringify(new URL("../../../packages/core/dist/workbook/columnar/worker.js", import.meta.url).href) + ").then(({createWorkbookSessionWorkerServer})=>{",
        "const listeners=new Map();createWorkbookSessionWorkerServer({postMessage:(m,t)=>parentPort.postMessage(m,t),",
        "addEventListener:(_,fn)=>{const f=data=>fn({data});listeners.set(fn,f);parentPort.on('message',f);},",
        "removeEventListener:(_,fn)=>parentPort.off('message',listeners.get(fn))});});",
    ].join("");
    const worker = new Worker(script, { eval: true }), listeners = new Map<Function, (data: unknown) => void>();
    let peak = 0;
    const endpoint: KernelMessageEndpoint = {
        postMessage: (message, transfer) => worker.postMessage(message, transfer as ArrayBuffer[]),
        addEventListener(_, listener) {
            const fn = (data: unknown) => {
                const { peak: measurement } = data as { peak?: number };
                if (measurement) peak = measurement;
                else listener({ data });
            };
            listeners.set(listener, fn);
            worker.on("message", fn);
        },
        removeEventListener(_, listener) { const fn = listeners.get(listener); if (fn) worker.off("message", fn); },
        terminate() { void worker.terminate(); },
    };
    const session = createWorkbookKernelSession({ store, actorId: "human", maxResidentTiles: 12, clientOptions: { createWorker: () => endpoint, requestTimeoutMs: 60000 } });
    const observations: { name: string; foreground: number; duration: number; peak: number; responses: number }[] = [];
    try {
        await session.open();
        let cursor = 0;
        const run = async <T>(name: string, start: () => Promise<T>): Promise<T> => {
            let finished = false, foreground = 0, responses = 0;
            const before = performance.now();
            const background = start().finally(() => { finished = true; });
            do {
                const row = (cursor++ * 4913) % 499960, t = performance.now();
                const frame = await session.projectViewport({ sheetId: "s", row, rows: 25, column: 0, columns: 20 });
                expect(frame.frame.byteLength).toBeGreaterThan(0);
                const value = name + "." + cursor;
                await session.setCell("s", 99, 19, { value });
                expect((await session.getCell("s", 99, 19)).value).toBe(value);
                if (!finished) responses++;
                foreground = Math.max(foreground, performance.now() - t);
                await new Promise(resolve => setTimeout(resolve, 16));
            } while (!finished);
            const result = await background;
            observations.push({ name, foreground, duration: performance.now() - before, peak, responses });
            expect(responses).toBeGreaterThan(0);
            expect(session.loadedChunkIds.length).toBeLessThanOrEqual(13);
            return result;
        };
        const visual = await run("rules", () => session.readVisualRules("s", [{ row: 0, column: 0 }]));
        expect(visual.rules[0]).toMatchObject({ minimum: 0, maximum: 4999999 });
        const page = await run("find", () => session.findCells(selection, { text: "9999998", wholeCell: true }));
        expect([...page.coordinates]).toEqual([499999, 18]);
        expect(await run("replace", () => session.replaceAll(selection, { text: "9999998", wholeCell: true }, "123"))).toBe(1);
        expect((await session.getCell("s", 499999, 18)).value).toBe(123);
        const hidden = await run("filter", () => session.filterRows("s", 0, { operator: "gt", value: 25 }));
        expect(hidden[0]! & 2).toBe(2);
        await session.clearFilter("s");
        await run("sort", () => session.sortRange(selection, [{ column: 0, descending: true }, { column: 1 }]));
        expect((await session.getCell("s", 0, 18)).value).toBe(123);
        const controller = new AbortController(), revision = session.previewRevision;
        const cancelled = session.replaceAll(selection, { text: "9" }, "8", controller.signal);
        setTimeout(() => controller.abort(), 10);
        await expect(cancelled).rejects.toMatchObject({ code: "OperationCancelled" });
        await session.getCell("s", 0, 0);
        expect(session.previewRevision).toBe(revision);
        console.info("Workbook Worker 500000 × 20, 5 ms heapUsed + external (bytes)", observations);
        expect(peak).toBeGreaterThan(0);
        expect(peak).toBeLessThan(350_000_000);
    } finally { await session.dispose(); }
}, 120000);

it("prepares dependent formulas outside the write queue and retains a newer foreground edit in the staged tile", async () => {
    const source = await sheets(8192);
    const session = createWorkbookKernelSession({ store: source.store, actorId: "concurrent", maxResidentTiles: 4, clientOptions: inline });
    let release!: () => void;
    const hold = new Promise<void>(resolve => { release = resolve; });
    try {
        await session.open();
        await session.setCell("s", 5, 19, { value: null, formula: "=A6+1" });
        const read = source.store.readChunk.bind(source.store);
        let arrived!: () => void;
        const entered = new Promise<void>(resolve => { arrived = resolve; });
        source.store.readChunk = async id => {
            if (id === "s.t0.0") { arrived(); await hold; }
            return read(id);
        };
        const work = session.sortRange(block(8192, 19), 0, true);
        await Promise.race([entered, work.then(() => { throw new Error("Expected a cold formula projection."); })]);
        expect((await session.getCell("s", 5, 19)).value).toBe(101);
        await session.setCell("s", 99, 19, { value: "outside" });
        expect((await session.getCell("s", 99, 19)).value).toBe("outside");
        release();
        await work;
        expect((await session.getCell("s", 99, 19)).value).toBe("outside");
        expect((await session.getCell("s", 5, 19)).value).toBe((8191 - 5) * 20 + 1);
        await session.undo();
        expect((await session.getCell("s", 5, 19)).value).toBe(101);
        expect((await session.getCell("s", 99, 19)).value).toBe("outside");
    } finally { release(); await session.dispose(); }
});
