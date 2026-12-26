import { storedHeader } from "../shared/workbook-header.js";
import { expect, it } from "vitest";
import { createWorkbookKernelSession, workbookSheetMetadata } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookTable } from "../../../packages/core/src/contracts/workbook.js";

const point = (row: number, column: number) => ({ row, column });
const region = (row: number, column: number, lastRow = row, lastColumn = column) => ({ from: point(row, column), to: point(lastRow, lastColumn) });
const a = (row: number, column: number, lastRow = row, lastColumn = column) => ({ sheetId: "a", ...region(row, column, lastRow, lastColumn) });
async function fixture() {
    const table = {
        tableId: "test-table", name: "Costs", header: true, totals: false, totalsPreviouslyShown: false,
        range: region(0, 0, 3, 1), columns: ["Price", "Count"].map((name, i) => ({ columnId: "col-" + i, name, totalFunction: "none" })),
        rowStripes: true, columnStripes: false, showFirstColumn: false, showLastColumn: false,
    } satisfies WorkbookTable;
    const metadata = {
        defaultColumnWidth: 8.43, tables: [table], merges: [region(3, 2, 3, 3)],
        hyperlinks: [{ range: region(0, 2), url: "https://example.org/" }],
        conditionalRules: [{ kind: "expression", ruleId: "c", priority: 1, stopIfTrue: false, ranges: [region(0, 0, 2, 2)], origin: point(0, 0), expression: "=A1>1" }],
        dataValidations: [{ kind: "custom", ruleId: "v", ranges: [region(1, 0, 2, 2)], origin: point(1, 0), expression: "=A2>0",
            allowBlank: true, showErrorMessage: true, showInputMessage: false, errorStyle: "stop", errorTitle: "", error: "", promptTitle: "", prompt: "" }],
    };
    const { store, strings, tileIds } = await storedHeader("a", table);
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: {
            sheets: [{ sheetId: "a", name: "Alpha", rowCount: 900, columnCount: 42, tileIds, metadata },
                { sheetId: "b", name: "Beta", rowCount: 900, columnCount: 42, tileIds: [] }],
            strings, styles: [null, { css: "color:#f00000" }], dateSystem: "1900",
        },
    } }, "");
    const open = async () => {
        const s = createWorkbookKernelSession({ actorId: "human", store, maxResidentTiles: 2, clientOptions: { inlineFallback: true } });
        await s.open();
        return s;
    };
    const s = await open();
    await s.setCells([
        { sheetId: "a", ...point(0, 0), cell: { value: "Price" } },
        { sheetId: "a", ...point(0, 1), cell: { value: "Count" } },
        { sheetId: "a", ...point(1, 0), cell: { value: 5, styleId: 1 } },
        { sheetId: "a", ...point(1, 1), cell: { value: null, formula: "=A2*2" } },
    ]);
    await s.editComment("a", { kind: "add", format: "modern", text: "thread", author: "Editor", range: region(2, 1) });
    return { open, s };
}

it("moves all selected parts as a single action and reopens independent clipboard identities", async () => {
    const { open, s } = await fixture();
    await s.editDefinedName({ kind: "define", definition: { name: "Amount", origin: point(0, 0), expression: "=Alpha!$A$2" } });
    await s.setCell("a", 1, 2, { value: null, formula: "=Amount*10" });
    const paste = { sheetId: "b", ...point(512, 32) };
    const original = s.getStyles().workbook.sheets[0]!;
    await s.pasteRange(a(0, 0, 3, 3), paste, { names: true });
    const sheet = () => s.getStyles().workbook.sheets[1]!;
    const info = workbookSheetMetadata(sheet());
    expect(info.tables?.[0]?.range).toEqual(region(512, 32, 515, 33));
    expect(info.tables?.[0]?.name).toBe("Costs_2");
    expect(info.conditionalRules?.[0]).toMatchObject({ expression: "=(AG513>1)" });
    expect(info.dataValidations?.[0]).toMatchObject({ expression: "=(AG514>0)" });
    expect(info.hyperlinks?.[0]?.range).toEqual(region(512, 34));
    expect(info.merges).toEqual([region(515, 34, 515, 35)]);
    expect(sheet().commentThreads?.[0]?.id).not.toBe(original.commentThreads?.[0]?.id);
    expect(sheet().commentThreads?.[0]?.range).toEqual(region(514, 33));
    expect(await s.getCell("b", 513, 33)).toMatchObject({ formula: "=(AG514*2)", value: 10 });
    expect(await s.getCell("b", 513, 34)).toMatchObject({ formula: "=(Amount_2*10)", value: 50 });
    await s.undo();
    expect((await s.getCell("b", 513, 33)).value).toBeNull();
    expect(sheet().commentThreads?.length ?? 0).toBe(0);
    expect(workbookSheetMetadata(sheet()).tables).toBeUndefined();
    await s.redo(); await s.flush(); await s.dispose();
    const next = await open();
    expect((await next.getCell("b", 513, 34)).value).toBe(50);
    expect(workbookSheetMetadata(next.getStyles().workbook.sheets[1]!).tables?.[0]?.name).toBe("Costs_2");
    await next.dispose();
});

it("supports values, formats, skip blank and moved external references with one undo", async () => {
    const { s } = await fixture();
    const source = a(1, 0, 1, 2), dest = { sheetId: "b", ...point(4, 0) };
    const copied = await s.copyRangeCells(source);
    await s.setCell("b", 4, 2, { value: 99 });
    await s.pasteRange(source, dest, { mode: "values", skipBlanks: true }, copied);
    expect((await s.getCell("b", 4, 1)).value).toBe(10);
    expect((await s.getCell("b", 4, 1)).formula).toBeUndefined();
    expect((await s.getCell("b", 4, 2)).value).toBe(99);
    await s.pasteRange(source, dest, { mode: "formats" });
    expect(await s.getCell("b", 4, 0)).toMatchObject({ value: 5, styleId: 1 });
    await s.setCell("a", 810, 31, { value: null, formula: "=$A$2+1" });
    await s.cutRange(source, { sheetId: "a", ...point(6, 4) });
    expect(await s.getCell("a", 810, 31)).toMatchObject({ formula: "=($E$7+1)", value: 6 });
    expect((await s.getCell("a", 1, 0)).value).toBeNull();
    await s.undo();
    expect((await s.getCell("a", 810, 31)).formula).toBe("=$A$2+1");
    expect((await s.getCell("a", 1, 0)).value).toBe(5);
    await s.dispose();
});

it("subtracts partial regions, clears only selected categories and restores whole tables", async () => {
    const { s } = await fixture();
    const read = () => workbookSheetMetadata(s.getStyles().workbook.sheets[0]!);
    await s.clearRanges([a(1, 1)], { conditional: true, validations: true, tables: true });
    expect(read().conditionalRules?.[0]?.ranges).toHaveLength(4);
    expect(read().dataValidations?.[0]?.ranges).toHaveLength(3);
    expect(read().tables).toHaveLength(1);
    await s.clearRanges([a(0, 0, 3, 2)], { tables: true, comments: true, hyperlinks: true });
    expect(read().tables).toHaveLength(0);
    expect(read().hyperlinks).toHaveLength(0);
    expect(s.getStyles().workbook.sheets[0]!.commentThreads).toHaveLength(0);
    expect((await s.getCell("a", 1, 0)).value).toBe(5);
    await s.undo();
    expect(read().tables).toHaveLength(1);
    expect(s.getStyles().workbook.sheets[0]!.commentThreads).toHaveLength(1);
    await s.undo();
    expect(read().conditionalRules?.[0]?.ranges).toEqual([region(0, 0, 2, 2)]);
    await s.dispose();
});

it("rebases link suggestions and rejects unsafe or conflicting destinations", async () => {
    const { s } = await fixture();
    const read = () => workbookSheetMetadata(s.getStyles().workbook.sheets[1]!).hyperlinks;
    await expect(s.editHyperlink("b", { kind: "cell", range: region(4, 0), link: { url: "javascript:alert(1)" } })).rejects.toThrow();
    await s.proposeStructure({ kind: "hyperlink", sheetId: "b", edit: {
        kind: "cell", range: region(4, 0), previous: null, link: { location: "Alpha!B2" },
    } }, { branchId: "sug:links", agentRunId: "links" });
    await s.insertRows("b", 2, 3);
    await s.acceptBranch("sug:links");
    expect(read()).toEqual([{ range: region(7, 0), location: "Alpha!B2" }]);
    await expect(s.editHyperlink("b", { kind: "cell", range: region(7, 0), previous: null, link: { location: "Alpha!B1" } })).rejects.toThrow();
    await s.insertColumns("a", 0);
    expect(read()?.[0]?.location).toBe("'Alpha'!C2");
    await s.undo();
    expect(read()?.[0]?.location).toBe("Alpha!B2");
    await s.dispose();
});
