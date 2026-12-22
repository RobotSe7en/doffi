import { expect, it } from "vitest";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "../../../packages/core/src/workbook/columnar/index.js";
import type { OpEnvelope } from "../../../packages/core/src/kernel/types.js";

const range = (sheetId: string) => ({ sheetId, from: { row: 0, column: 0 }, to: { row: 1048575, column: 16383 } });
async function emptyBook() {
    const store = new InMemoryWorkbookChunkStore({
        formatVersion: 2, documentId: "search", kind: "workbook", outline: [], assetIndex: {}, versionVector: {}, chunkIndex: {},
    });
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: ["a", "b"].map(sheetId => ({ sheetId, name: "Sheet" + sheetId, rowCount: 1048576, columnCount: 16384, tileIds: [] })),
            strings: [""], styles: [null], dateSystem: "1900",
        },
    } }, "");
    return store;
}
it("finds cold sparse tiles and replaces two full sheets atomically with one compact undo", async () => {
    const store = await emptyBook();
    const frames: OpEnvelope[][] = [];
    const open = async (actorId: string) => {
        const session = createWorkbookKernelSession({ store, actorId, clientOptions: { inlineFallback: true }, onLocalOperations: ops => frames.push([...ops]) });
        await session.open();
        return session;
    };
    const setup = await open("writer");
    await setup.setCells([
        { sheetId: "a", row: 0, column: 1, cell: { value: "needle" } },
        { sheetId: "a", row: 1048575, column: 16383, cell: { value: "NEEDLE" } },
        { sheetId: "b", row: 6000, column: 100, cell: { value: "needle!" } },
        { sheetId: "b", row: 6001, column: 100, cell: { value: null, formula: "=1+2" } },
    ]);
    await setup.flush();
    await setup.dispose();
    const session = await open("reader");
    try {
        const before = session.loadedChunkIds;
        const first = await session.findCells(range("a"), { text: "needle" }, { limit: 1, includeValues: true });
        expect(first.values).toEqual(["needle"]);
        const second = await session.findCells(range("a"), { text: "needle" }, { start: first.next!, includeValues: true });
        expect(second.values).toEqual(["NEEDLE"]);
        expect(Array.from(second.coordinates)).toEqual([1048575, 16383]);
        expect((await session.findCells(range("a"), { text: "needle", matchCase: true })).coordinates.length).toBe(2);
        expect((await session.findCells(range("b"), { text: "needle", wholeCell: true })).coordinates.length).toBe(0);
        expect((await session.findCells(range("b"), { text: "+2", in: "formulas" }, { includeValues: true })).values).toEqual(["=1+2"]);
        expect(session.loadedChunkIds).toEqual(before);
        frames.length = 0;
        const cancelled = new AbortController();
        cancelled.abort();
        await expect(session.replaceAll([range("a"), range("b")], { text: "needle" }, "ok", cancelled.signal)).rejects.toMatchObject({ code: "OperationCancelled" });
        await expect(session.replaceAll([range("a"), range("b")], { text: "+2", in: "formulas" }, "+(")).rejects.toThrow();
        expect(frames).toEqual([]);
        expect(await session.replaceAll([range("a"), range("b")], { text: "needle" }, "$1")).toBe(3);
        expect(frames).toHaveLength(1);
        expect(JSON.stringify(frames).length).toBeLessThan(8192);
        expect((await session.getCell("a", 1048575, 16383)).value).toBe("$1");
        expect((await session.getCell("b", 6000, 100)).value).toBe("$1!");
        await session.undo();
        expect((await session.getCell("a", 1048575, 16383)).value).toBe("NEEDLE");
        expect((await session.getCell("b", 6000, 100)).value).toBe("needle!");
        await session.redo();
        await session.flush();
    } finally { await session.dispose(); }
    const reopened = await open("fresh");
    try {
        expect((await reopened.getCell("a", 0, 1)).value).toBe("$1");
        expect((await reopened.getCell("b", 6000, 100)).value).toBe("$1!");
    } finally { await reopened.dispose(); }
});
