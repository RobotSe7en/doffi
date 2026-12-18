import { readFileSync } from "node:fs";
import { exportChunkedPackageToXlsx, importXlsxToChunkedPackage, readDocumentZip, writeDocumentZip } from "@doffi/office";
import { expect, it, vi } from "vitest";
import * as scalar from "../../../packages/core/src/workbook/scalar.js";
import {
    ColumnarWorkbookStore, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore,
    tileOffset, WorkbookFormulaBridge, type WorkbookV3SharedData, writeTileCell,
} from "../../../packages/core/src/workbook-v3/index.js";
import { RangeTask } from "../../../packages/core/src/workbook-v3/range-task.js";
import type { KernelValue } from "../../../packages/core/src/kernel/types.js";

const at = (row: number, sheetId = "s") => ({ sheetId, row, column: 0 });
const task = () => new RangeTask([], undefined, () => {});
type Formula = ReturnType<typeof at> & { expression: string };
const chain = Array.from({ length: 299 }, (_, row) => ({ ...at(row + 1), expression: "=A" + (row + 1) + "+1" }));
function source(formulaIndex: Formula[], rowCount = 300) {
    const data: WorkbookV3SharedData = {
        sheets: ["s", "other"].map(sheetId => ({ sheetId, name: sheetId === "s" ? "Source" : "Other",
            rowCount, columnCount: 2, tileIds: [] })),
        formulaIndex, strings: [""], styles: [null], dateSystem: "1900",
    };
    const store = new ColumnarWorkbookStore(data);
    store.setCell("s", 0, 0, { value: 1 });
    for (const { sheetId, row, expression } of formulaIndex)
        store.setCell(sheetId, row, 0, { value: null, formula: expression });
    return store;
}

it.each([256, 299])("warms the full upstream chain at row index %i without publishing an extra cell or tile", row => {
    const store = source(chain), bridge = new WorkbookFormulaBridge(store);
    try {
        const expected = chain.slice(row - 1).map(item => at(item.row));
        expect(bridge.recalculate([at(row)])).toEqual(expected);
        expect(bridge.changedCells()).toEqual(expected);
        expect(bridge.tileChanges("s.t0.0")).toBeUndefined();
        expect(bridge.tileChanges("s.t1.0")?.size).toBe(expected.length);
        expect(bridge.results().map(item => item.result?.value)).toEqual(expected.map(item => item.row + 1));
        expect(store.getCell("s", row - 1, 0).value).toBeNull();
        expect(store.getCell("s", 299, 0).value).toBe(300);
    } finally { bridge.dispose(); }
});

it("prepares a middle slice and a rewritten private chain without leaking either into the live graph", async () => {
    const store = source(chain), bridge = new WorkbookFormulaBridge(store);
    try {
        const updates = await bridge.prepareRange(new Map(), [at(261), at(255), at(261)], task());
        expect(updates.map(item => item.result?.value)).toEqual([262, 256]);
        expect(bridge.results()).toEqual([]);
        expect(bridge.changedCells()).toEqual([]);
        expect(bridge.recalculate([at(0)])).toHaveLength(299);

        // Replace only the first tile. The new first formula points down a
        // reversed chain ending at a previously unoccupied formula coordinate.
        const tile = structuredClone(store.tiles.get("s.t0.0")!);
        for (let row = 0; row < 255; row++)
            writeTileCell(tile, tileOffset(row, 0), { value: null, formula: "=A" + (row + 2) + "+2" }, store.strings);
        writeTileCell(tile, tileOffset(255, 0), { value: null, formula: "=B1" }, store.strings);
        writeTileCell(tile, tileOffset(0, 1), { value: null, formula: "=99" }, store.strings);
        const projected = await bridge.prepareRange(new Map([["s.t0.0", tile]]), [at(0), at(299)], task());
        expect(projected.map(item => item.result?.value)).toEqual([609, 143]);
        expect(bridge.formulaIndex()).toEqual(chain);
        expect(store.getCell("s", 299, 0).value).toBe(300);
    } finally { bridge.dispose(); }
});

it("reports an actual 300-cell cycle, evicts old results and still short-circuits inactive IF branches", async () => {
    const store = source(chain), bridge = new WorkbookFormulaBridge(store);
    const create = scalar.createWorkbookScalarKernel, reasons: string[] = [];
    const spy = vi.spyOn(scalar, "createWorkbookScalarKernel").mockImplementation((...args) => {
        const kernel = create(...args);
        return { ...kernel, evaluateExpression(...args) {
            const result = kernel.evaluateExpression(...args);
            if (result.kind === "unavailable") reasons.push(result.reason);
            return result;
        } };
    });
    try {
        expect(bridge.recalculate([at(0)])).toHaveLength(299);
        const setRoot = (formula: string) => {
            store.setCell("s", 0, 0, { value: null, formula });
            bridge.register(at(0), formula);
        };
        setRoot("=A300+1");
        expect(bridge.recalculate([at(0)])).toEqual([]);
        expect(reasons).toEqual(Array(300).fill("circular-reference"));
        expect(store.getCell("s", 299, 0).value).toBeNull();
        expect(bridge.results()).toEqual([]);
        const stale = { at: at(299), expression: "=A299+1", result: { value: 300, error: false } };
        bridge.restoreResults([stale]);
        const updates = await bridge.prepareRange(new Map(), [at(299)], task());
        expect(updates).toEqual([{ at: at(299), expression: stale.expression }]);
        bridge.publishRange(updates);
        expect(store.getCell("s", 299, 0).value).toBeNull();
        expect(bridge.results()).toEqual([]);
        setRoot("=IF(FALSE,A300,10)");
        expect(bridge.recalculate([at(0)])).toHaveLength(300);
        expect(store.getCell("s", 299, 0).value).toBe(309);
    } finally { spy.mockRestore(); bridge.dispose(); }
});

it("preserves typed errors on a cache hit and ignores volatile results including their dependents", async () => {
    const formulas = ["=1/0", "=A1+1", "=TODAY()", "=A3+1", "=A4+1", "=B1", "=A6+1"]
        .map((expression, row) => ({ ...at(row), expression }));
    const store = source(formulas), bridge = new WorkbookFormulaBridge(store);
    try {
        bridge.recalculate([at(0)]);
        expect(bridge.recalculate([at(1)])).toEqual([at(1)]);
        expect(store.getCell("s", 1, 0)).toMatchObject({ value: "#DIV/0!", error: true });
        bridge.restoreResults([2, 3].map(row => ({ at: at(row), expression: formulas[row]!.expression, result: { value: 5, error: false } })));
        expect(bridge.recalculate([at(4)])).toEqual([]);
        const prepared = await bridge.prepareRange(new Map(), [at(4), at(5), at(6)], task());
        expect(prepared.map(entry => entry.result)).toEqual([undefined, { value: 0, error: false }, { value: 1, error: false }]);
    } finally { bridge.dispose(); }
});

async function open(engine: ColumnarWorkbookStore, calculatedResults: WorkbookV3SharedData["calculatedResults"] = []) {
    const ids = [...engine.tiles.keys()];
    const store = new InMemoryWorkbookChunkStore({
        formatVersion: 2, documentId: "chain", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
        chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: "chunks/" + id + ".snap.bin" }])),
    });
    const sheets = engine.shared.sheets.map(sheet => ({ ...sheet, tileIds: ids.filter(id => id.startsWith(sheet.sheetId + ".")) }));
    const data = { ...engine.shared, sheets, strings: engine.strings.snapshot(), calculatedResults };
    await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
        format: "doffi-workbook-chunks", version: 1, data: data as unknown as KernelValue,
    } }, "");
    for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
    const session = createWorkbookKernelSession({ actorId: "reader", store, clientOptions: { inlineFallback: true } });
    await session.open();
    return session;
}

it("tracks only the 44 affected formula cells through an A257 edit, undo and redo", async () => {
    const session = await open(source(chain));
    try {
        await session.setCell("s", 256, 0, { value: null, formula: "=A256*2" });
        const tail = async () => (await session.getCell("s", 299, 0)).value;
        expect(await tail()).toBe(555);
        expect(await session.readCalculatedCells()).toHaveLength(44);
        expect([...session.changedTileCells("s.t0.0")]).toEqual([]);
        expect([...session.changedTileCells("s.t1.0")]).toHaveLength(44);
        await session.undo();
        expect(await tail()).toBe(300);
        await session.redo();
        expect(await tail()).toBe(555);
    } finally { await session.dispose(); }
});

it("recalculates just the requested sheet and leaves every warmed upstream tile evictable", async () => {
    const session = await open(source([...chain, { ...at(0, "other"), expression: "=Source!A300+10" }]));
    try {
        expect(await session.recalculate("other")).toBe(1);
        expect((await session.getCell("other", 0, 0)).value).toBe(310);
        expect(await session.readCalculatedCells()).toEqual([at(0, "other")]);
        expect([...session.changedTileCells("s.t0.0")]).toEqual([]);
        expect([...session.changedTileCells("s.t1.0")]).toEqual([]);
        session.releaseCleanTiles();
        expect(session.loadedChunkIds).toEqual(["other.t0.0"]);
        expect(await session.recalculate()).toBe(300);
    } finally { await session.dispose(); }
});

it("forces a reverse dependency chain once across 128-cell batches despite stale restored caches", async () => {
    const formulas = chain.map(({ row }) => ({ ...at(row - 1), expression: "=A" + (row + 1) + "+1" }));
    const engine = source(formulas);
    engine.setCell("s", 299, 0, { value: 1 });
    const session = await open(engine, formulas.map(({ row, expression }) => ({ at: at(row), expression, result: { value: -1, error: false } })));
    const create = scalar.createWorkbookScalarKernel, evaluated: number[] = [];
    const spy = vi.spyOn(scalar, "createWorkbookScalarKernel").mockImplementation((...args) => {
        const kernel = create(...args);
        return { ...kernel, evaluateExpression(...args) {
            evaluated.push(args[1].row);
            return kernel.evaluateExpression(...args);
        } };
    });
    try {
        expect(await session.recalculate()).toBe(299);
        expect(evaluated).toEqual(formulas.map(({ row }) => row).reverse());
        expect((await session.getCell("s", 0, 0)).value).toBe(300);
        expect((await session.getCell("s", 128, 0)).value).toBe(172);
    } finally { spy.mockRestore(); await session.dispose(); }
});

it("retains an already resident upstream tile while loading more than 64 dependency tiles", async () => {
    const engine = source([{ ...at(0, "other"), expression: "=SUM(Source!A1:A16641)" }], 16641);
    for (let i = 1; i <= 65; i++) engine.setCell("s", i * 256, 0, { value: 1 });
    const session = await open(engine);
    try {
        expect(session.loadedChunkIds).toEqual(["s.t0.0"]);
        expect(await session.recalculate("other")).toBe(1);
        expect((await session.getCell("other", 0, 0)).value).toBe(66);
    } finally { await session.dispose(); }
});

it("sorts 5,500 × 20 native cells with a 1,000-formula chain and reopens every rewritten formula and value", async () => {
    const fixture = readFileSync(new URL("../../../examples/xlsx/15-ten-thousand-rows.xlsx", import.meta.url));
    const files = new Map(readDocumentZip(fixture)), part = "xl/worksheets/sheet1.xml";
    const rows: string[] = [];
    // The last thousand formulas move in reverse order to T1001:T2000.
    // All formula caches in the source are deliberately wrong.
    for (let row = 1; row <= 5500; row++) {
        const sortKey = (6500 - row) % 5500 + 1;
        let cells = `<c r="A${row}"><v>${sortKey}</v></c>`;
        for (let col = 1; col < 19; col++)
            cells += `<c r="${String.fromCharCode(65 + col)}${row}"><v>${row * 20 + col}</v></c>`;
        const formula = row > 4500 ? `T${row - 1}+1` : `A${row}*2`;
        rows.push(`<row r="${row}">${cells}<c r="T${row}"><f>${formula}</f><v>-1</v></c></row>`);
    }
    const xml = new TextDecoder().decode(files.get(part)!);
    files.set(part, new TextEncoder().encode(xml.replace(/<sheetData>.*?<\/sheetData>/s, "<sheetData>" + rows.join("") + "</sheetData>")));
    const original = new InMemoryWorkbookChunkStore(), reopened = new InMemoryWorkbookChunkStore();
    const options = { documentId: "workbook-v3" };
    const imported = await importXlsxToChunkedPackage(writeDocumentZip(files, { container: "opc" }), original, options);
    expect(imported).toMatchObject({ cells: 110000, formulas: 5500 });
    const session = createWorkbookKernelSession({ store: original, actorId: "sort", clientOptions: { inlineFallback: true } });
    await session.open();
    try {
        const sheetId = session.getStyles().workbook.sheets[0]!.sheetId;
        await session.sortRange({ sheetId, from: { row: 0, column: 0 }, to: { row: 5499, column: 19 } }, 0);
        expect((await session.getCell(sheetId, 1999, 19)).value).toBe(3000);
        await session.flush();
    } finally { await session.dispose(); }
    const { bytes } = await exportChunkedPackageToXlsx(original);
    expect(await importXlsxToChunkedPackage(bytes, reopened, options)).toMatchObject({ cells: 110000, formulas: 5500 });
    const reader = createWorkbookKernelSession({ store: reopened, actorId: "verify", clientOptions: { inlineFallback: true } });
    await reader.open();
    try {
        const sheetId = reader.getStyles().workbook.sheets[0]!.sheetId;
        for (let row = 1; row <= 5500; row++) {
            const chained = row > 1000 && row <= 2000;
            expect((await reader.getCell(sheetId, row - 1, 0)).value).toBe(row);
            expect(await reader.getCell(sheetId, row - 1, 19)).toMatchObject({
                formula: chained ? `=(T${row - 1}+1)` : `=(A${row}*2)`,
                value: chained ? 1000 + row : 2 * row,
            });
        }
    } finally { await reader.dispose(); }
});

it("previews missing formula caches across sheets without publishing edits or replacing native caches", async () => {
    const engine = source([...chain, { ...at(0, "other"), expression: "=Source!A300+10" },
        { ...at(1, "other"), expression: "=1/0" }, { ...at(2, "other"), expression: "=11+2" }]);
    engine.setCell("other", 2, 0, { value: 0, formula: "=11+2" });
    const session = await open(engine);
    try {
        const query = { sheetId: "other", row: 0, column: 0, rows: 3, columns: 1 };
        const { frame } = await session.projectViewport(query);
        const view = new DataView(frame.buffer, frame.byteOffset, frame.byteLength);
        expect(view.getFloat64(40, true)).toBe(310);
        expect(frame[56]).toBe(4);
        expect(JSON.parse(new TextDecoder().decode(frame.subarray(104)))).toEqual(["#DIV/0!"]);
        expect(frame[80]).toBe(1);
        expect(view.getFloat64(88, true)).toBe(0);
        expect(await session.readCalculatedCells()).toEqual([]);
        expect((await session.getCell("other", 0, 0)).value).toBeNull();
        expect([...session.changedTileCells("other.t0.0")]).toEqual([]);
    } finally { await session.dispose(); }
});
