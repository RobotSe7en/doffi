import { expect, it, vi } from "vitest";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore, workbookSheetMetadata } from "../../../packages/core/src/workbook/columnar/index.js";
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
    const open = async (actorId = "human") => {
        const s = createWorkbookKernelSession({ actorId, store, maxResidentTiles: 4, clientOptions: { inlineFallback: true },
            onLocalOperations: batch => operations.push(batch.slice()) });
        await s.open();
        return s;
    };
    const s = await open();
    await s.setCells([1, 2, 3].flatMap(row => [0, 1].map(column => ({
        sheetId: "s", row, column, cell: { value: column === 0 ? row : 10 },
    }))));
    const table = () => workbookSheetMetadata(s.getStyles().workbook.sheets[0]!).tables?.[0];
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

it("rewrites calculated references without refilling constant or blank exceptions", async () => {
    const { s, value, table } = await fixture();
    try {
        const tableId = (await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits }))!;
        await s.setCell("s", 2, 2, { value: 99 });
        await s.setCell("s", 3, 2, { value: null });
        await s.setCells(["Count", "Rate"].map((value, column) => ({ sheetId: "s", row: 0, column, cell: { value } })));
        expect([await value(1, 2), await value(2, 2), await value(3, 2)]).toEqual([10, 99, null]);
        expect((await s.getCell("s", 1, 2)).formula).toBe(table()!.columns[2]!.calculatedFormula);
        await s.editTable("s", { kind: "update", tableId, columns: [{ index: 2, calculatedFormula: "=[@Count]+[@Rate]" }] });
        expect([await value(2, 2), await value(3, 2)]).toEqual([12, 13]);
    } finally { await s.dispose(); }
});

it("rejects the whole pending suggestion when a rebased cell has become a table header", async () => {
    const { s, open, value, operations } = await fixture();
    try {
        await s.setCell("s", 0, 0, { value: "Units" });
        await s.setCells([
            { sheetId: "s", row: 2, column: 0, cell: { value: 88 } },
            { sheetId: "s", row: 0, column: 0, cell: { value: "Other" } },
        ], { branchId: "sug:old" });
        await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0) });
        const count = operations.length;
        await expect(s.acceptBranch("sug:old")).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(operations).toHaveLength(count);
        expect(s.suggestions("sug:old")).toHaveLength(2);
        expect([await value(0, 0), await value(2, 0)]).toEqual(["Units", 2]);
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open();
    try { expect((await reader.getCell("s", 0, 0)).value).toBe("Units"); } finally { await reader.dispose(); }
});

it("rejects a concurrent winning freeze catalog that would roll back a renamed header without its cell", async () => {
    const { s, open, table, operations } = await fixture();
    await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits });
    await s.flush();
    const peer = await open("z-peer"), observer = await open("observer");
    try {
        await s.setCell("s", 0, 0, { value: "Count" });
        const rename = operations.at(-1)!;
        await peer.setFreeze("s", 1, 0);
        const freeze = operations.at(-1)!;
        expect(freeze[0]!.clock).toBe(rename[0]!.clock);
        await expect(observer.applyRemoteOps([...rename, ...freeze])).rejects.toMatchObject({ code: "RevisionConflict" });
        await observer.applyRemoteOps(rename);
        expect((await observer.getCell("s", 0, 0)).value).toBe("Count");
        await expect(s.applyRemoteOps(freeze)).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(workbookSheetMetadata(s.getStyles().workbook.sheets[0]!).frozen.rows).toBe(0);
        expect(table()!.columns[0]!.name).toBe("Count");
        await expect(peer.applyRemoteOps(rename)).rejects.toMatchObject({ code: "InvalidOperation" });
        expect((await peer.getCell("s", 0, 0)).value).toBe("Units");
        await s.flush();
    } finally { await observer.dispose(); await peer.dispose(); await s.dispose(); }
    const reader = await open();
    try { expect((await reader.getCell("s", 0, 0)).value).toBe("Count"); } finally { await reader.dispose(); }
});

it("binds calculated and total formulas to the table at B2 during a header swap", async () => {
    const { s, table, value } = await fixture();
    try {
        await s.setCell("s", 2, 2, { value: 4 });
        await s.editTable("s", { kind: "create", name: "Budget", range: area(1, 1, 4, 3), totals: true,
            columns: [...edits.slice(0, 2), { ...edits[2]!, totalFunction: "custom", totalFormula: "=SUM([Units])" }] });
        await s.setCells(["Price", "Units"].map((value, i) => ({ sheetId: "s", row: 1, column: i + 1, cell: { value } })));
        const cost = table()!.columns[2]!;
        expect(cost.calculatedFormula).toMatch(/Price.*Units/);
        expect(cost.totalFormula).toBe("=SUM([Price])");
        expect((await s.getCell("s", 2, 3)).formula).toBe(cost.calculatedFormula);
        expect([await value(2, 3), await value(4, 3)]).toEqual([40, 20]);
    } finally { await s.dispose(); }
});

it("keeps bare table references workbook-scoped only where the renamed table is shadowed", async () => {
    const { s, open } = await fixture();
    try {
        const tableId = (await s.editTable("s", { kind: "create", name: "Budget", range: area(0, 0, 3, 2), columns: edits }))!;
        const other = await s.addSheet("Other");
        await s.editDefinedName({ kind: "define", definition: { name: "Sales", sheetId: other, expression: "=42", origin: at(0, 0) } });
        for (const id of ["s", other]) await s.setCell(id, 0, 6, { value: null, formula: "=SUM(Budget)" });
        await s.editTable("s", { kind: "update", tableId, name: "Sales" });
        expect(await s.getCell(other, 0, 6)).toMatchObject({ formula: "=SUM([0]!Sales)", value: 96 });
        expect(await s.getCell("s", 0, 6)).toMatchObject({ formula: "=SUM(Sales)", value: 96 });
        await s.flush();
        const reader = await open();
        try { expect((await reader.getCell(other, 0, 6)).value).toBe(96); } finally { await reader.dispose(); }
    } finally { await s.dispose(); }
});

it("admits newly claimed headers only when the receiving replica retains matching constant text", async () => {
    const { s, open, operations } = await fixture();
    await s.setCell("s", 0, 0, { value: "Units" });
    await s.flush();
    const peer = await open("peer"), observer = await open("observer");
    try {
        await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0) });
        const create = operations.at(-1)!;
        await peer.setCell("s", 0, 0, { value: "Other" });
        await expect(peer.applyRemoteOps(create)).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(workbookSheetMetadata(peer.getStyles().workbook.sheets[0]!).tables).toBeUndefined();
        expect((await peer.getCell("s", 0, 0)).value).toBe("Other");
        await observer.applyRemoteOps(create);
        expect(workbookSheetMetadata(observer.getStyles().workbook.sheets[0]!).tables?.[0]?.columns[0]?.name).toBe("Units");
    } finally { await peer.dispose(); await observer.dispose(); await s.dispose(); }
});

it("turns a matching cached header formula into text and can restore the formula on undo", async () => {
    const { s, open } = await fixture();
    try {
        await s.setCell("s", 0, 0, { value: null, formula: '="Units"' });
        await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0) });
        expect(await s.getCell("s", 0, 0)).toEqual({ value: "Units" });
        await s.undo();
        expect((await s.getCell("s", 0, 0)).formula).toBe('="Units"');
        await s.redo();
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open();
    try { expect(await reader.getCell("s", 0, 0)).toEqual({ value: "Units" }); } finally { await reader.dispose(); }
});

it("receives a delayed pre-table draft and checks header ownership only on acceptance", async () => {
    const { s, open, operations, value } = await fixture();
    await s.setCell("s", 0, 0, { value: "Units" });
    await s.flush();
    const peer = await open("peer");
    try {
        await peer.setCell("s", 0, 0, { value: "Other" }, { branchId: "sug:delayed" });
        const draft = operations.at(-1)!;
        await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0) });
        await s.applyRemoteOps(draft);
        expect(s.suggestions("sug:delayed")).toHaveLength(1);
        await expect(s.acceptBranch("sug:delayed")).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(await value(0, 0)).toBe("Units");
    } finally { await peer.dispose(); await s.dispose(); }
});

it("rewrites hidden custom totals before showing them again", async () => {
    const { s, table, value } = await fixture();
    try {
        const tableId = (await s.editTable("s", { kind: "create", range: area(0, 0, 4, 0), totals: true, name: "Sales",
            columns: [{ index: 0, name: "Units", totalFunction: "custom", totalFormula: "=SUM(Sales[Units])" }] }))!;
        await s.editTable("s", { kind: "update", tableId, totals: false });
        await s.setCell("s", 0, 0, { value: "Count" });
        expect(table()!.columns[0]!.totalFormula).toContain("Sales[Count]");
        await s.editTable("s", { kind: "update", tableId, totals: true });
        expect(await value(4, 0)).toBe(6);
    } finally { await s.dispose(); }
});

it("keeps cold calculated rows bound across a rename, history and reopen without refilling exceptions", async () => {
    const { s, open, operations, value } = await fixture();
    try {
        await s.flush();
        await s.setCells([499999, 400000, 300000].map(row => ({ sheetId: "s", row, column: 0, cell: { value: 25 } })));
        await s.editTable("s", { kind: "create", range: area(300, 0, 499999, 1), name: "Rates", columns: [
            { index: 0, name: "Rate" }, { index: 1, name: "Double", calculatedFormula: "=[@Rate]*2" },
        ] });
        await s.setCell("s", 302, 1, { value: 99 });
        await s.setCell("s", 303, 1, { value: null });
        await s.setCell("s", 300, 0, { value: "Price" });
        expect(operations.at(-1)!.length).toBeLessThan(10);
        expect(await s.getCell("s", 499999, 1)).toMatchObject({ value: 50, formula: expect.stringContaining("Price") });
        await s.undo();
        expect(await s.getCell("s", 400000, 1)).toMatchObject({ value: 50, formula: expect.stringContaining("Rate") });
        expect((await s.getCell("s", 499999, 1)).formula).toContain("Rate");
        await s.redo();
        expect((await s.getCell("s", 400000, 1)).formula).toContain("Price");
        expect([await value(302, 1), await value(303, 1)]).toEqual([99, null]);
        await s.flush();
    } finally { await s.dispose(); }
    const next = await open();
    try {
        expect(await next.getCell("s", 300000, 1)).toMatchObject({ value: 50, formula: expect.stringContaining("Price") });
        expect((await next.getCell("s", 302, 1)).value).toBe(99);
        expect((await next.getCell("s", 303, 1)).value).toBeNull();
    } finally { await next.dispose(); }
});

it("restores a reclaimed header on undo and returns the peer text on redo", async () => {
    for (const release of ["convert", "insert"]) {
        const { s, open, operations, value, table } = await fixture();
        const tableId = (await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0), columns: [edits[0]!] }))!;
        if (release === "convert") await s.editTable("s", { kind: "convert", tableId });
        else await s.insertRows("s", 0);
        await s.flush();
        const peer = await open("peer");
        try {
            for (const text of ["Other", "Latest"]) {
                await peer.setCell("s", 0, 0, { value: text });
                await s.applyRemoteOps(operations.at(-1)!);
                await s.undo();
                expect(table()?.columns[0]?.name).toBe("Units");
                expect.soft(await value(0, 0), release).toBe("Units");
                await peer.applyRemoteOps(operations.at(-1)!);
                await s.redo();
                expect.soft(await value(0, 0), release).toBe(text);
                await peer.applyRemoteOps(operations.at(-1)!);
            }
            await s.undo();
            await s.flush();
        } finally { await peer.dispose(); await s.dispose(); }
        const reader = await open();
        try { expect(await reader.getCell("s", 0, 0)).toEqual({ value: "Units" }); } finally { await reader.dispose(); }
    }
});

it("keeps the last compact formula on released rows across resize, replacement, undo and reopen", async () => {
    const { s, open } = await fixture();
    const columns = (factor: number) => [{ index: 1, calculatedFormula: "=A2*" + factor }];
    try {
        const tableId = (await s.editTable("s", { kind: "create", range: area(0, 0, 4999, 1), columns: columns(1) }))!;
        await s.editTable("s", { kind: "update", tableId, columns: columns(2) });
        await s.editTable("s", { kind: "update", tableId, range: area(0, 0, 9, 1) });
        await s.editTable("s", { kind: "update", tableId, columns: columns(3) });
        expect((await s.getCell("s", 4999, 1)).formula).toBe("=(A5000*2)");
        expect((await s.getCell("s", 1, 1)).formula).toBe("=A2*3");
        expect((await s.getCell("s", 9, 1)).formula).toBe("=(A10*3)");
        await s.undo();
        expect((await s.getCell("s", 9, 1)).formula).toBe("=(A10*2)");
        await s.redo();
        await s.editTable("s", { kind: "update", tableId, range: area(0, 0, 4, 1) });
        await s.flush();
    } finally { await s.dispose(); }
    const reader = await open();
    try {
        expect((await reader.getCell("s", 4999, 1)).formula).toBe("=(A5000*2)");
        expect((await reader.getCell("s", 9, 1)).formula).toBe("=(A10*3)");
    } finally { await reader.dispose(); }
});

it("keeps a renamed structured reference on cold calculated rows released by a shrink", async () => {
    const { s, open, operations, table } = await fixture();
    try {
        // One existing formula per remaining tile keeps the SUM inputs resident during creation.
        await s.setCells(Array.from({ length: 19 }, (_, i) => ({
            sheetId: "s", row: (i + 1) * 256, column: 1, cell: { value: null, formula: "=1" },
        })));
        const tableId = (await s.editTable("s", { kind: "create", name: "Rates", range: area(0, 0, 4999, 1), columns: [
            { index: 0, name: "Rate" }, { index: 1, name: "Total", calculatedFormula: "=SUM(Rates[Rate])" },
        ] }))!;
        await s.setCell("s", 0, 0, { value: "Price" });
        expect(operations.at(-1)!.length).toBeLessThan(10);
        await s.editTable("s", { kind: "update", tableId, range: area(0, 0, 9, 1) });
        expect(operations.at(-1)).toHaveLength(1);
        await s.flush();
        const reader = await open("reader");
        try { expect((await reader.getCell("s", 4999, 1)).formula).toBe("=SUM(Rates[Price])"); }
        finally { await reader.dispose(); }
        await s.undo();
        expect(table()!.range.to.row).toBe(4999);
        expect((await s.getCell("s", 4999, 1)).formula).toBe("=SUM(Rates[Price])");
        await s.redo();
        expect(table()!.range.to.row).toBe(9);
        expect((await s.getCell("s", 4999, 1)).formula).toBe("=SUM(Rates[Price])");
    } finally { await s.dispose(); }
});

it("keeps renamed structured references on leading-edge and combined table/column shrinks", async () => {
    for (const mode of ["leading", "combined"] as const) {
        const { s, open } = await fixture();
        try {
            await s.setCells(Array.from({ length: 19 }, (_, i) => ({
                sheetId: "s", row: (i + 1) * 256, column: 1, cell: { value: null, formula: "=1" },
            })));
            const tableId = (await s.editTable("s", { kind: "create", name: "Rates", range: area(0, 0, 4999, 1), columns: [
                { index: 0, name: "Rate" }, { index: 1, name: "Total", calculatedFormula: "=SUM(Rates[Rate])" },
            ] }))!;
            if (mode === "leading") {
                await s.setCell("s", 0, 0, { value: "Price" });
                await s.editTable("s", { kind: "update", tableId, range: area(4990, 0, 4999, 1) });
            } else {
                await s.editTable("s", { kind: "update", tableId, name: "Tariffs", columns: [{ index: 0, name: "Price" }] });
                await s.editTable("s", { kind: "update", tableId, range: area(0, 0, 9, 1) });
            }
            await s.flush();
        } finally { await s.dispose(); }
        const reader = await open(mode);
        try {
            if (mode === "leading") {
                expect((await reader.getCell("s", 2999, 1)).formula).toBe("=SUM(Rates[Price])");
                expect((await reader.getCell("s", 4991, 1)).formula).toBe("=SUM(Rates[Price])");
            } else {
                expect((await reader.getCell("s", 4999, 1)).formula).toBe("=SUM(Tariffs[Price])");
                expect((await reader.getCell("s", 1, 1)).formula).toBe("=SUM(Tariffs[Price])");
            }
        } finally { await reader.dispose(); }
    }
});

it("projects a replacement insertion at the same index after undo and rename in one catch-up frame", async () => {
    const { s, open, operations } = await fixture();
    await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0), columns: [edits[0]!] });
    await s.insertRows("s", 0);
    await s.flush();
    const peer = await open("peer");
    try {
        await s.undo();
        await s.setCell("s", 0, 0, { value: "Count" });
        await s.insertRows("s", 0);
        await peer.applyRemoteOps(operations.slice(-3).flat());
        expect((await peer.getCell("s", 1, 0)).value).toBe("Count");
        await peer.flush();
    } finally { await s.dispose(); await peer.dispose(); }
    const reader = await open();
    try { expect((await reader.getCell("s", 1, 0)).value).toBe("Count"); } finally { await reader.dispose(); }
});

it("accepts a header rename followed by an axis shift in one catch-up frame", async () => {
    const { s, open, operations } = await fixture();
    await s.editTable("s", { kind: "create", range: area(0, 0, 3, 0), columns: [edits[0]!] });
    await s.setCell("s", 0, 2, { value: "Price" });
    await s.flush();
    const peer = await open("peer"), conflict = await open("z-peer");
    try {
        await conflict.setCell("s", 0, 2, { value: "Tax" });
        await conflict.setCell("s", 0, 2, { value: "Other" });
        await s.formatRanges([{ sheetId: "s", ...area(0, 2, 0, 2) }], { color: "#123456" });
        await s.setCells([{ sheetId: "s", ...at(0, 0), cell: { value: "Count" } },
            { sheetId: "s", ...at(0, 3), cell: { value: "Frame only" } }]);
        await s.insertRows("s", 0);
        await s.editTable("s", { kind: "create", range: area(1, 2, 4, 2) });
        const frame = operations.slice(-4).flat();
        await peer.applyRemoteOps(frame);
        expect((await peer.getCell("s", 1, 0)).value).toBe("Count");
        expect(await peer.getCell("s", 1, 2)).toMatchObject({ value: "Price", styleId: 1 });
        await expect(conflict.applyRemoteOps(frame)).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(conflict.store.strings.snapshot()).not.toContain("Frame only");
        await peer.flush();
    } finally { await s.dispose(); await peer.dispose(); await conflict.dispose(); }
    const reader = await open();
    try { expect((await reader.getCell("s", 1, 0)).value).toBe("Count"); } finally { await reader.dispose(); }
});
