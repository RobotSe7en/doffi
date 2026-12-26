import { storedHeader } from "../shared/workbook-header.js";
import { it, expect } from "vitest";
import { createWorkbookKernelSession, workbookSheetMetadata } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookAutoFilter, WorkbookTable } from "../../../packages/core/src/contracts/workbook.js";

const range = { from: { row: 0, column: 0 }, to: { row: 512, column: 35 } };
const values = (column: number, ...items: string[]): WorkbookAutoFilter["columns"][number] => ({
    column, hiddenButton: false, showButton: true, criterion: { kind: "values", blank: false, values: items, dates: [] },
});
async function fixture() {
    const table = {
        tableId: "table-1", name: "Costs", header: true, totals: false, totalsPreviouslyShown: false,
        range: { from: { row: 0, column: 34 }, to: { row: 512, column: 35 } },
        columns: ["Key", "Count"].map((name, i) => ({ columnId: "col-" + i, name, totalFunction: "none" })),
        rowStripes: true, columnStripes: false, showFirstColumn: false, showLastColumn: false,
    } satisfies WorkbookTable;
    const { store, strings, tileIds } = await storedHeader("s", table);
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: [{ sheetId: "s", name: "Sheet", rowCount: 513, columnCount: 36, tileIds, metadata: { defaultColumnWidth: 8.43, tables: [table] } }],
            strings, styles: [null, { numberFormatId: "percent" }], dateSystem: "1900", numberFormats: [{ formatId: "percent", builtinId: 9 }],
        },
    } }, "");
    const open = async () => {
        const s = createWorkbookKernelSession({ actorId: "human", store, maxResidentTiles: 1, clientOptions: { inlineFallback: true } });
        await s.open();
        return s;
    };
    const session = await open();
    await session.setCells([1, 2, 300, 512].flatMap(row => [
        { sheetId: "s", row, column: 0, cell: { value: row === 1 ? .35 : .2, styleId: 1 } },
        { sheetId: "s", row, column: 34, cell: { value: row === 2 ? "no" : "OK" } },
        { sheetId: "s", row, column: 35, cell: { value: row } },
    ]));
    return { session, open, table };
}
it("combines displayed values with another column, re-applies and persists visibility without loading all tiles", async () => {
    const { session, open } = await fixture();
    const hidden = (row: number) => session.store.filteredRows.get("s")!.get(row);
    await session.applyFilter("s", { range, columns: [values(0, "20%"), values(34, "ok")] });
    expect([0, 1, 2, 300, 512].map(hidden)).toEqual([false, true, true, false, false]);
    expect((await session.queryAxisPosition("s", 1, 1)).height).toBe(0);
    await session.applyFilter("s", { range, columns: [{ ...values(35), criterion: { kind: "top", count: 1, percent: false, top: true } }] });
    expect([0, 1, 2, 300, 512].map(hidden)).toEqual([false, true, true, true, false]);
    await session.setCell("s", 2, 35, { value: 1000 });
    await session.reapplyFilter("s");
    expect([0, 1, 2, 300, 512].map(hidden)).toEqual([false, true, false, true, true]);
    await session.flush(); await session.dispose();
    const reopened = await open();
    expect(reopened.store.filteredRows.get("s")!.get(512)).toBe(true);
    await reopened.clearFilter("s");
    expect(reopened.store.filteredRows.get("s")!.words.some(Boolean)).toBe(false);
    await reopened.dispose();
});
it("retains worksheet criteria while changing a table filter and restores both metadata and geometry on undo", async () => {
    const { session, table } = await fixture();
    const hidden = (row: number) => session.store.filteredRows.get("s")!.get(row);
    await session.applyFilter("s", { range: { ...range, to: { row: 512, column: 0 } }, columns: [values(0, "20%")] });
    await session.applyFilter("s", { range: table.range, columns: [values(34, "ok")] }, table.tableId);
    const state = () => workbookSheetMetadata(session.getStyles().workbook.sheets[0]!).tables![0]!.autoFilter;
    expect(state()?.columns[0]!.column).toBe(34);
    expect([1, 2, 512].map(hidden)).toEqual([true, true, false]);
    await session.undo();
    expect(state()).toBeUndefined();
    expect([1, 2, 512].map(hidden)).toEqual([true, false, false]);
    await session.redo();
    expect([1, 2, 512].map(hidden)).toEqual([true, true, false]);
    await session.applyFilter("s", null, table.tableId);
    expect([1, 2, 512].map(hidden)).toEqual([true, false, false]);
    await session.dispose();
});
