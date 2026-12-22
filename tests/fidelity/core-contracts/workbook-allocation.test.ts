import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, WorkbookFormulaBridge, createWorkbookKernelSession, encodeWorkbookTile } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookSharedData, WorkbookPackageStore } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookAutoFilter } from "../../../packages/core/src/contracts/workbook.js";
import * as discovery from "../../../packages/core/src/workbook/expression-dependencies.js";
import * as scalar from "../../../packages/core/src/workbook/scalar.js";
import { encodeChunkManifest } from "../../../packages/core/src/chunk-package/codec.js";
import { markTransferredWorkbookSnapshot } from "../../../packages/core/src/workbook/columnar/snapshot-ownership.js";
import { decodeWorkbookTile } from "../../../packages/core/src/workbook/columnar/codec.js";

const shared = (): WorkbookSharedData => ({ dateSystem: "1900", sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 512, columnCount: 5, tileIds: ["s.t0.0", "s.t1.0"] }], strings: [""], styles: [null] });
const at = (row: number, column: number) => ({ sheetId: "s", row, column });
function filter(column: number): WorkbookAutoFilter {
    return { range: { from: { row: 0, column: 0 }, to: { row: 2, column: 4 } }, columns: [{ column, hiddenButton: false, showButton: true, criterion: { kind: "custom", and: false, tests: [{ operator: "greaterThan", value: "1" }] } }] };
}
it("reuses ordinary formula dependencies and scalar chunk descriptors across revisions and filters", () => {
    const data = shared(), formulas = Array.from({ length: 128 }, (_, row) => ({ ...at(row, 1), expression: `=A${row + 1}+1` }));
    const store = new ColumnarWorkbookStore({ ...data, formulaIndex: formulas });
    for (const formula of formulas) {
        store.setCell("s", formula.row, 0, { value: formula.row });
        store.setCell("s", formula.row, 1, { value: formula.row + 1, formula: formula.expression });
    }
    const bridge = new WorkbookFormulaBridge(store), dependency = vi.spyOn(discovery, "workbookExpressionDependencies"), evaluator = vi.spyOn(scalar, "createWorkbookScalarKernel");
    try {
        expect(bridge.templates.size).toBe(1);
        const original = bridge.model.snapshot();
        for (const state of [filter(0), null, filter(2)]) {
            bridge.updateAutoFilter("s", state);
            store.revision++;
            expect(bridge.recalculateFilterChanges()).toEqual([]);
            expect(bridge.requiredAreas([at(0, 0)]).some(area => area.from.column === 1)).toBe(true);
        }
        expect(dependency).not.toHaveBeenCalled();
        expect(evaluator).not.toHaveBeenCalled();
        const updated = bridge.model.snapshot();
        expect(updated.manifest.revision).toBeGreaterThan(original.manifest.revision);
        expect(updated.manifest.chunks).toBe(original.manifest.chunks);
        store.setCell("s", 300, 0, { value: 5 });
        const loaded = bridge.model.snapshot();
        expect(loaded.manifest.chunks).toHaveLength(2);
        expect(loaded.manifest.chunks[0]).toBe(original.manifest.chunks[0]);
        // A changed/deleted formula must still replace/remove its old edges.
        store.setCell("s", 0, 1, { value: null, formula: "=C1+2" });
        bridge.register(at(0, 1), "=C1+2");
        store.setCell("s", 0, 2, { value: 9 });
        bridge.recalculate([at(0, 2)]);
        expect(store.getCell("s", 0, 1).value).toBe(11);
        expect(bridge.requiredAreas([at(0, 0)])).toEqual([]);
        store.setCell("s", 0, 1, { value: 100 });
        bridge.register(at(0, 1));
        expect(bridge.recalculate([at(0, 2)])).toEqual([]);
        expect(store.getCell("s", 0, 1).value).toBe(100);
    }
    finally { bridge.dispose(); vi.restoreAllMocks(); }
});
it("updates only visibility-dependent references, including defined names, after filter criteria move", () => {
    const store = new ColumnarWorkbookStore({ ...shared(), definedNames: [{ nameId: "total", name: "FilteredTotal", origin: { row: 0, column: 0 }, expression: "=SUBTOTAL(9,Sheet1!$A$2:$A$3)" }, { nameId: "aggregate", name: "FilteredAggregate", origin: { row: 0, column: 0 }, expression: "=AGGREGATE(9,5,Sheet1!$A$2:$A$3)" }] as never });
    for (const [row, a, c] of [[1, 1, 3], [2, 3, 1]]) {
        store.setCell("s", row!, 0, { value: a! });
        store.setCell("s", row!, 2, { value: c! });
    }
    const expressions = ["=SUBTOTAL(9,A2:A3)", "=FilteredTotal", "=AGGREGATE(9,5,A2:A3)", "=FilteredAggregate"];
    expressions.forEach((formula, row) => store.setCell("s", row, 3, { value: null, formula }));
    const bridge = new WorkbookFormulaBridge(store);
    expressions.forEach((formula, row) => bridge.register(at(row, 3), formula));
    bridge.recalculate([at(0, 3), at(1, 3)]);
    expect(store.getCell("s", 0, 3).value).toBe(4);
    expect(store.getCell("s", 1, 3).value).toBe(4);
    const dependency = vi.spyOn(discovery, "workbookExpressionDependencies"), recalculate = vi.spyOn(bridge, "recalculate");
    try {
        bridge.updateAutoFilter("s", filter(0));
        bridge.recalculateFilterChanges();
        expect(dependency).toHaveBeenCalledTimes(4);
        expect(recalculate.mock.calls[recalculate.mock.calls.length - 1]![0]).toEqual(expressions.map((_, row) => at(row, 3)));
        expect(store.getCell("s", 0, 3).value).toBe(3);
        expect(store.getCell("s", 1, 3).value).toBe(3);
        dependency.mockClear();
        bridge.updateAutoFilter("s", filter(2));
        bridge.recalculateFilterChanges();
        expect(dependency).toHaveBeenCalledTimes(4);
        expect(recalculate.mock.calls[recalculate.mock.calls.length - 1]![0]).toEqual(expressions.map((_, row) => at(row, 3)));
        expect(store.getCell("s", 0, 3).value).toBe(1);
        expect(store.getCell("s", 1, 3).value).toBe(1);
        // New criterion column C is now an input to direct and named SUBTOTAL.
        expect(bridge.requiredAreas([at(1, 2)]).filter(area => area.from.column === 3)).toHaveLength(2);
        store.setCell("s", 1, 2, { value: 0 });
        bridge.recalculate([at(1, 2)]);
        expect(store.getCell("s", 0, 3).value).toBe(0);
        expect(store.getCell("s", 1, 3).value).toBe(0);
        bridge.updateAutoFilter("s", null);
        bridge.recalculateFilterChanges();
        expect(store.getCell("s", 0, 3).value).toBe(4);
        expect(store.getCell("s", 1, 3).value).toBe(4);
        // AGGREGATE remains unavailable in the reused first-party evaluator;
        // recognizing its visibility dependency must not invent a cached result.
        expect(store.getCell("s", 2, 3).value).toBe(null);
        expect(store.getCell("s", 3, 3).value).toBe(null);
    }
    finally { bridge.dispose(); vi.restoreAllMocks(); }
});
it("adopts a transferred full snapshot once while ordinary and partial frames remain isolated", () => {
    const engine = new ColumnarWorkbookStore(shared());
    engine.setCell("s", 0, 0, { value: 7 });
    const bytes = encodeWorkbookTile(engine.tiles.get("s.t0.0")!);
    const copied = decodeWorkbookTile(bytes);
    expect(copied.numbers.buffer).not.toBe(bytes.buffer);
    markTransferredWorkbookSnapshot(bytes);
    const adopted = decodeWorkbookTile(bytes);
    expect(adopted.numbers.buffer).toBe(bytes.buffer);
    expect(decodeWorkbookTile(bytes).numbers.buffer).not.toBe(bytes.buffer);
    const larger = new Uint8Array(bytes.length + 8);
    larger.set(bytes, 8);
    const partial = larger.subarray(8);
    markTransferredWorkbookSnapshot(partial);
    expect(decodeWorkbookTile(partial).numbers.buffer).not.toBe(larger.buffer);
    const bad = bytes.slice();
    new DataView(bad.buffer).setFloat64(32 + 8192, NaN, true);
    markTransferredWorkbookSnapshot(bad);
    expect(() => decodeWorkbookTile(bad)).toThrow("Invalid tile plane value");
});
it("isolates inline session planes from a mutable host snapshot", async () => {
    const data = shared(), engine = new ColumnarWorkbookStore(data);
    engine.setCell("s", 0, 0, { value: 7 });
    const bytes = encodeWorkbookTile(engine.tiles.get("s.t0.0")!);
    const host = { readManifest: async () => encodeChunkManifest({ formatVersion: 2, documentId: "owned", kind: "workbook", outline: [], chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" } }, assetIndex: {}, versionVector: {} }), readStyles: async () => ({ tokens: { colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data } }, themeCss: "" }), readChunk: async () => ({ snapshot: bytes }) } as unknown as WorkbookPackageStore;
    const session = createWorkbookKernelSession({ actorId: "h", store: host, clientOptions: { inlineFallback: true } });
    await session.open();
    new DataView(bytes.buffer).setFloat64(32 + 8192, 99, true);
    expect((await session.getCell("s", 0, 0)).value).toBe(7);
    await session.setCell("s", 0, 0, { value: 11 });
    expect(new DataView(bytes.buffer).getFloat64(32 + 8192, true)).toBe(99);
    await session.dispose();
});
