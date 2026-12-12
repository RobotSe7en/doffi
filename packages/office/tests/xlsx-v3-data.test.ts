import { readFileSync } from "node:fs";
import { it, expect } from "vitest";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, workbookV3SheetMetadata } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../src/xlsx-v3/codec.js";

async function open(input: string | Uint8Array) {
    const bytes = typeof input === "string" ? new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + input + ".xlsx", import.meta.url))) : input;
    const store = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes, store, { documentId: "workbook-v3" });
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const sheet = () => session.getStyles().workbook.sheets[0]!;
    const metadata = () => workbookV3SheetMetadata(sheet());
    const save = async () => {
        await session.flush();
        await session.dispose();
        return (await exportChunkedPackageToXlsx(store)).bytes;
    };
    return { session, sheetId: sheet().sheetId, metadata, save };
}
it("round trips table criteria on the table part and leaves the totals row visible", async () => {
    const book = await open("05-native-table");
    const table = book.metadata().tables![0]!;
    const filter = { range: table.autoFilter!.range, columns: [{ column: 0, hiddenButton: false, showButton: true,
        criterion: { kind: "values" as const, values: ["乙"], blank: false, dates: [] } }] };
    await book.session.applyFilter(book.sheetId, filter, table.tableId);
    const reopened = await open(await book.save());
    expect(reopened.metadata().tables![0]!.autoFilter).toEqual(filter);
    expect(reopened.metadata().autoFilter).toBeUndefined();
    const heights = await Promise.all([0, 1, 2, 3, 5].map(async row => (await reopened.session.queryAxisPosition(reopened.sheetId, row, 0)).height > 0));
    expect(heights).toEqual([true, false, true, false, true]);
    await reopened.session.dispose();
});
it("persists a sheet-local name and its recalculated formula after native reopen", async () => {
    const book = await open("04-formulas-names");
    const point = { row: 1, column: 1 }, { sheetId } = book;
    const nameId = await book.session.editDefinedName({ kind: "define", definition: {
        name: "LocalPrice", sheetId, expression: "=2", origin: point,
    } });
    await book.session.setCell(sheetId, point.row, point.column, { formula: "=LocalPrice+4", value: null });
    await book.session.editDefinedName({ kind: "define", definition: {
        nameId: nameId!, name: "CurrentPrice", sheetId, expression: "=8", origin: point,
    } });
    const reopened = await open(await book.save());
    const cell = await reopened.session.getCell(reopened.sheetId, point.row, point.column);
    expect(cell.formula).toContain("CurrentPrice");
    expect(cell.value).toBe(12);
    await reopened.session.dispose();
});

it("persists cell and drawing destinations independently, including edits and deletion", async () => {
    const book = await open("08-images-shapes");
    const links = async (target: Awaited<ReturnType<typeof open>>) => {
        const { workbookLinkAt } = await import("@doffi/core");
        const shared = target.session.getStyles().workbook;
        const { objects } = shared.nativeMetadata as unknown as import("@doffi/core").WorkbookMetadata;
        const nodeId = objects!.find(item => item.sheetId === target.sheetId)!.nodeId;
        return { nodeId, cell: workbookLinkAt(shared, target.sheetId, { row: 0, column: 0 }),
            object: workbookLinkAt(shared, target.sheetId, { nodeId }) };
    };
    const range = { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } };
    const { nodeId } = await links(book);
    await book.session.editHyperlink(book.sheetId, { kind: "cell", range, link: {
        url: "https://example.org/?a=5&b=10", tooltip: "Sales & accounting", display: "Budget",
    } });
    await book.session.editHyperlink(book.sheetId, { kind: "object", nodeId, link: { location: "A1", tooltip: "Header" } });
    const reopened = await open(await book.save());
    const first = await links(reopened);
    expect(first.cell).toMatchObject({ url: "https://example.org/?a=5&b=10", tooltip: "Sales & accounting", display: "Budget" });
    expect(first.object).toMatchObject({ location: "A1", tooltip: "Header" });
    await reopened.session.editHyperlink(reopened.sheetId, { kind: "cell", range, link: { location: "B2" } });
    await reopened.session.editHyperlink(reopened.sheetId, { kind: "object", nodeId: first.nodeId });
    const edited = await open(await reopened.save());
    expect((await links(edited)).cell).toMatchObject({ location: "B2" });
    expect((await links(edited)).object).toBeUndefined();
    await edited.session.clearRanges([{ ...range, sheetId: edited.sheetId }], { hyperlinks: true });
    const cleared = await open(await edited.save());
    expect((await links(cleared)).cell).toBeUndefined();
    await cleared.session.dispose();
});

it("adds, styles, renames and removes a native intelligent table and its calculated column", async () => {
    const source = await open("01-values-text");
    const { sheetId, session } = source;
    const range = { from: { row: 0, column: 0 }, to: { row: 3, column: 1 } };
    await session.setCells([1, 2].map(row => ({ sheetId, row, column: 0, cell: { value: row * 3 } })));
    await session.editTable(sheetId, { kind: "create", name: "Sales", range, totals: true,
        columns: [{ index: 0, name: "Income" }, { index: 1, name: "Double", calculatedFormula: "=[@Income]*2", totalFunction: "sum" }],
        style: { kind: "builtin", name: "TableStyleDark5" }, rowStripes: false, showFirstColumn: true });
    const reopened = await open(await source.save());
    const table = reopened.metadata().tables![0]!;
    expect(table).toMatchObject({ name: "Sales", range, totals: true, showFirstColumn: true, rowStripes: false, style: { name: "TableStyleDark5" } });
    expect(table.columns[1]?.calculatedFormula).toContain("Income");
    expect((await reopened.session.getCell(reopened.sheetId, 3, 1)).value).toBe(18);
    await reopened.session.editTable(reopened.sheetId, { kind: "update", tableId: table.tableId, name: "NetSales", columnStripes: true });
    const updated = await open(await reopened.save());
    expect(updated.metadata().tables![0]).toMatchObject({ name: "NetSales", columnStripes: true });
    await updated.session.clearRanges([{ sheetId: updated.sheetId, ...range }], { tables: true });
    const final = await open(await updated.save());
    expect(final.metadata().tables).toHaveLength(0);
    expect((await final.session.getCell(final.sheetId, 2, 1)).value).toBe(12);
    await final.session.dispose();
});
