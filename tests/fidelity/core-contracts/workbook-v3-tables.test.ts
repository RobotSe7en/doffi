import { expect, it, vi } from "vitest";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore, workbookV3SheetMetadata } from "../../../packages/core/src/workbook/columnar/index.js";
import type { OpEnvelope } from "../../../packages/core/src/kernel/types.js";

const at = (row: number, column: number) => ({ row, column });
const area = (row: number, column: number, endRow: number, endColumn: number) => ({ from: at(row, column), to: at(endRow, endColumn) });
const edits = [
    { index: 0, name: "Units" }, { index: 1, name: "Price" },
    { index: 2, name: "Cost", calculatedFormula: "=[@Units]*[@Price]", totalFunction: "sum" as const },
];
async function fixture() {
    const store = new InMemoryWorkbookChunkStore(), operations: OpEnvelope[][] = [];
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: [{ sheetId: "s", name: "Sheet", rowCount: 500000, columnCount: 32, tileIds: [] }],
            strings: [""], styles: [null], dateSystem: "1900",
        },
    } }, "");
    const open = async () => {
        const s = createWorkbookKernelSession({ actorId: "human", store, maxResidentTiles: 4, clientOptions: { inlineFallback: true },
            onLocalOperations: batch => operations.push(batch.slice()) });
        await s.open();
        return s;
    };
    const s = await open();
    await s.setCells([1, 2, 3].flatMap(row => [0, 1].map(column => ({
        sheetId: "s", row, column, cell: { value: column === 0 ? row : 10 },
    }))));
    const table = () => workbookV3SheetMetadata(s.getStyles().workbook.sheets[0]!).tables?.[0];
    const value = (row: number, column: number) => s.getCell("s", row, column).then(cell => cell.value);
    return { s, store, open, operations, table, value };
}

it("creates calculated columns, propagates header renames and table extension, and converts bound references", async () => {
    const { s, table, value } = await fixture();
    const tableId = (await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits }))!;
    expect(table()?.tableId).toBe(tableId);
    expect([await value(1, 2), await value(3, 2)]).toEqual([10, 30]);
    await s.setCell("s", 2, 5, { value: null, formula: "=SUM(Budget[Cost])" });
    expect(await value(2, 5)).toBe(60);
    await s.setCell("s", 4, 0, { value: 8 });
    expect(table()?.range.to.row).toBe(4);
    await s.setCell("s", 4, 1, { value: 5 });
    expect(await value(4, 2)).toBe(40);
    expect(await value(2, 5)).toBe(100);
    await s.editTable("s", { kind: "update", tableId, name: "Forecast", columns: [{ index: 2, name: "Amount" }], totals: true });
    expect((await s.getCell("s", 2, 5)).formula).toContain("Forecast[Amount]");
    expect((await s.getCell("s", 5, 2)).formula).toContain("SUBTOTAL");
    expect(await value(5, 2)).toBe(100);
    await s.editTable("s", { kind: "convert", tableId });
    expect(table()).toBeUndefined();
    expect((await s.getCell("s", 2, 5)).formula).toContain("$C$2:$C$5");
    expect(await value(2, 5)).toBe(100);
    await s.undo();
    expect(table()?.name).toBe("Forecast");
    await s.undo();
    expect(table()?.name).toBe("Budget");
    expect(await value(5, 2)).toBeNull();
    await s.dispose();
});

it("shifts calculated columns with row edits, rejects merge overlap, and approves only current table versions", async () => {
    const { s, table, value } = await fixture();
    const tableId = (await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits }))!;
    await expect(s.mergeCells({ sheetId: "s", ...area(1, 1, 1, 2) }, { coveredContent: "clear" })).rejects.toThrow();
    await s.insertRows("s", 2, 1);
    expect(table()?.range.to.row).toBe(4);
    await s.setCell("s", 2, 0, { value: 6 });
    await s.setCell("s", 2, 1, { value: 7 });
    expect(await value(2, 2)).toBe(42);
    const version = s.getStyles().workbook.sheets[0]!.tableVersions?.[tableId]!;
    await s.proposeStructure({ kind: "table", sheetId: "s", edit: { kind: "update", tableId, version, rowStripes: false } },
        { branchId: "sug:table", agentRunId: "table" });
    await s.setCell("s", 8000, 31, { value: "outside" });
    await s.acceptBranch("sug:table");
    expect(table()?.rowStripes).toBe(false);
    await expect(s.editTable("s", { kind: "update", tableId, version, name: "Outdated" })).rejects.toThrow();
    await s.revertAgentRun("table");
    expect(table()?.rowStripes).toBe(true);
    expect(await value(8000, 31)).toBe("outside");
    await s.dispose();
});

it("commits a half-million-row formula template in one bounded operation group and reopens a cold calculated cell", async () => {
    const { s, store, open, operations, table, value } = await fixture();
    await s.setCell("s", 499999, 0, { value: 25 });
    const read = vi.spyOn(store, "readChunk");
    const range = area(0, 0, 499999, 1);
    const prior = operations.length;
    await s.editTable("s", { kind: "create", range, name: "Rates", columns: [
        { index: 0, name: "Rate" }, { index: 1, name: "Double", calculatedFormula: "=A2*2" },
    ] });
    expect(operations.length).toBe(prior + 1);
    expect(operations.at(-1)!.length).toBeLessThan(10);
    expect(operations.at(-1)!.some(item => item.payload.kind === "map-set" && item.payload.key === "range")).toBe(true);
    expect(read.mock.calls.length).toBeLessThan(12);
    expect(await value(499999, 1)).toBe(50);
    await s.undo();
    expect(table()).toBeUndefined();
    expect(await value(499999, 1)).toBeNull();
    await s.redo();
    expect(await value(499999, 1)).toBe(50);
    await s.flush(); await s.dispose();
    const next = await open();
    expect((await next.getCell("s", 499999, 1)).value).toBe(50);
    await next.dispose();
});

it("replays promoted headers, inserted columns and calculated seeds above the axis projection", async () => {
    const { s, table, value, open } = await fixture();
    try {
        await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits });
        await s.insertRows("s", 2);
        await s.undo(); await s.redo();
        expect((await s.getCell("s", 2, 2)).formula).toBe("=([[#This Row],[Units]]*[[#This Row],[Price]])");
        await s.setCell("s", 2, 0, { value: 8 }); await s.setCell("s", 2, 1, { value: 5 });
        expect(await value(2, 2)).toBe(40);
        await s.insertColumns("s", 1);
        await s.undo(); await s.redo();
        expect(await value(0, 1)).toBe("Column1");
        expect(await value(2, 3)).toBe(40);
        await s.deleteColumns("s", 1);
        await s.setCell("s", 2, 5, { value: null, formula: "=SUM(Budget[Cost])" });
        await s.deleteColumns("s", 2);
        expect((await s.getCell("s", 2, 4)).formula).toContain("#REF!");
        await s.undo();
        expect(await value(2, 5)).toBe(100);
        await s.deleteRows("s", 0);
        await s.undo(); await s.redo();
        expect(table()?.columns.map(c => c.name)).toEqual(["1", "10", "102"]);
        expect(await value(0, 1)).toBe("10");
        await s.flush();
        const other = await open();
        try { expect((await other.getCell("s", 0, 1)).value).toBe("10"); } finally { await other.dispose(); }
    } finally { await s.dispose(); }
});
