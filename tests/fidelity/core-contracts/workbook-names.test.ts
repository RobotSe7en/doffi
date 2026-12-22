import { expect, it } from "vitest";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "../../../packages/core/src/workbook/columnar/index.js";

it("resolves local name shadows, rewrites only bound references, and recalculates after undo and reopen", async () => {
    const store = new InMemoryWorkbookChunkStore();
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: ["a", "b"].map(sheetId => ({ sheetId, name: "Sheet" + sheetId, rowCount: 700, columnCount: 20, tileIds: [] })),
            strings: [""], styles: [null], dateSystem: "1900",
        },
    } }, "");
    const open = async () => {
        const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } });
        await session.open();
        return session;
    };
    const s = await open();
    const origin = { row: 0, column: 0 };
    const global = await s.editDefinedName({ kind: "define", definition: { name: "Price", expression: "=3", origin } });
    const local = await s.editDefinedName({ kind: "define", definition: { name: "Price", expression: "=7", origin, sheetId: "b" } });
    await s.setCells(["a", "b"].map(sheetId => ({ sheetId, row: 610, column: 2, cell: { value: null, formula: "=Price*2" } })));
    const read = (sheetId: string) => s.getCell(sheetId, 610, 2);
    expect((await read("a")).value).toBe(6);
    expect((await read("b")).value).toBe(14);
    await expect(s.editDefinedName({ kind: "define", definition: { name: "price", expression: "=1", origin } })).rejects.toThrow();
    await expect(s.editDefinedName({ kind: "define", definition: { name: "A1", expression: "=1", origin } })).rejects.toThrow();
    await s.editDefinedName({ kind: "define", definition: { nameId: global!, name: "Amount", expression: "=9", origin } });
    expect((await read("a")).formula).toContain("Amount");
    expect((await read("b")).formula).toBe("=Price*2");
    expect((await read("a")).value).toBe(18);
    await s.undo();
    expect((await read("a")).value).toBe(6);
    await s.editDefinedName({ kind: "delete", nameId: local! });
    expect((await read("b")).value).toBe(6);
    await s.undo();
    expect((await read("b")).value).toBe(14);
    expect(await s.recalculate("b")).toBe(1);
    expect(await s.recalculate()).toBe(2);
    await s.flush(); await s.dispose();
    const next = await open();
    expect((await next.getCell("a", 610, 2)).value).toBe(6);
    expect((await next.getCell("b", 610, 2)).value).toBe(14);
    await next.dispose();
});
