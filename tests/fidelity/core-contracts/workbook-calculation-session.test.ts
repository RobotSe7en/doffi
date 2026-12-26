import { expect, it, vi } from "vitest";
import { createWorkbookReadView, prepareWorkbookChartCalculation, readWorkbookRules } from "../../../packages/core/src/internal.js";
import { DEFAULT_WORKBOOK_RULE_LIMITS } from "../../../packages/core/src/workbook/rule-reader.js";
import {
  ColumnarWorkbookStore, WorkbookFormulaEngine, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore,
  type WorkbookCell, type WorkbookSharedData, type WorkbookNativeVisualRule,
} from "../../../packages/core/src/workbook/columnar/index.js";
import { RangeTask } from "../../../packages/core/src/workbook/columnar/range-task.js";
import type { KernelValue } from "../../../packages/core/src/kernel/types.js";
import * as scalar from "../../../packages/core/src/workbook/scalar.js";

const origin = { row: 0, column: 0 };
const at = (row = 0, column = 0) => ({ sheetId: "s", row, column });
const range = { from: origin, to: { row: 2, column: 0 } };
const filter = { range, columns: [{ column: 0, hiddenButton: false, showButton: true,
  criterion: { kind: "values" as const, blank: false, dates: [], values: ["keep"] } }] };
const formula = (expression: string, value: WorkbookCell["value"] = null) => ({ formula: expression, value });
type Entry = [row: number, column: number, cell: WorkbookCell];

async function fixture(cells: Entry[], metadata = {}, visualRules?: WorkbookNativeVisualRule[]) {
  const data: WorkbookSharedData = {
    sheets: [{ sheetId: "s", name: "Source", rowCount: 40000, columnCount: 96, tileIds: [],
      metadata: { defaultColumnWidth: 8.43, rowDimensions: [], columnDimensions: [], ...metadata } }],
    dateSystem: "1900", strings: [""], styles: [null, { cssClass: "cell-default" }],
    ...(visualRules ? { visualRules } : {}),
    formulaIndex: cells.flatMap(([row, column, cell]) => cell.formula ? [{ ...at(row, column), expression: cell.formula }] : []),
  };
  const engine = new ColumnarWorkbookStore(data);
  for (const [row, column, cell] of cells) engine.setCell("s", row, column, cell);
  const ids = [...engine.tiles.keys()];
  const store = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId: "reading", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
    chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: "chunks/" + id + ".snap.bin" }])),
  });
  const shared = { ...data, sheets: [{ ...data.sheets[0]!, tileIds: ids }], strings: engine.strings.snapshot() };
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
    format: "doffi-workbook-chunks", version: 1, data: shared as unknown as KernelValue,
  } }, ".low{color:red}.high{color:green}.fill{--office-scale-color:#123456}");
  for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  const session = createWorkbookKernelSession({ actorId: "user", store, maxResidentTiles: 1, clientOptions: { inlineFallback: true } });
  await session.open();
  return { session, store };
}

const inputs: Entry[] = [[0, 0, { value: "Key" }], [1, 0, { value: "keep" }], [2, 0, { value: "omit" }],
  [1, 32, { value: 10 }], [2, 32, { value: 20 }], [0, 1, formula("=SUBTOTAL(9,AG2:AG3)")],
  [0, 2, formula("=SUBTOTAL(109,AG2:AG3)")], [0, 3, formula("=C1+1")]];

it("admits cold subtotal inputs before publishing filter state, history or changes", async () => {
  const { session, store } = await fixture(inputs);
  const changed = vi.fn();
  session.onChange(changed);
  try {
    const read = store.readChunk.bind(store);
    const spy = vi.spyOn(store, "readChunk").mockImplementation(async id => {
      if (id === "s.t0.1") throw new Error("cannot read AG");
      return read(id);
    });
    await expect(session.applyFilter("s", filter)).rejects.toThrow("cannot read AG");
    expect(session.canUndo).toBe(false);
    expect(changed).not.toHaveBeenCalled();
    expect(await session.readFilterState("s")).toBeUndefined();
    expect(session.store.filteredRows.get("s")!.get(2)).toBe(false);
    spy.mockRestore();
    await session.applyFilter("s", filter);
    expect(session.store.getCell("s", 0, 3).value).toBe(11);
    expect(changed).toHaveBeenCalledTimes(1);
  } finally { vi.restoreAllMocks(); await session.dispose(); }
});

it("publishes manual and table visibility changes to subtotals and dependents through undo and redo", async () => {
  const { session } = await fixture(inputs, { tables: [{ tableId: "sales", name: "Sales", range, header: true, totals: false,
    totalsPreviouslyShown: false, columns: [{ columnId: "key", name: "Key", totalFunction: "none" }],
    rowStripes: true, columnStripes: false, showFirstColumn: false, showLastColumn: false }] });
  const values = () => [1, 2, 3].map(column => {
    const cell = createWorkbookReadView(session.store).getCell("s", 0, column)!;
    expect(cell.formula?.cacheState).toBe("valid");
    return cell.value.type === "number" ? cell.value.value : undefined;
  });
  try {
    await session.recalculate();
    expect(values()).toEqual([30, 30, 31]);
    await session.setAxisHidden("s", "row", [1], true);
    expect(values()).toEqual([30, 20, 21]);
    await session.undo(); expect(values()).toEqual([30, 30, 31]);
    await session.redo(); expect(values()).toEqual([30, 20, 21]);
    await session.applyFilter("s", filter, "sales");
    expect(values()).toEqual([10, 0, 1]);
    await session.undo(); expect(values()).toEqual([30, 20, 21]);
    await session.redo(); expect(values()).toEqual([10, 0, 1]);
  } finally { await session.dispose(); }
});

it("loads transitive dependencies of conditional rules and validation candidates", async () => {
  const { session } = await fixture([[0, 0, { value: 4 }], [0, 32, formula("=BM1")], [0, 64, { value: 42 }]], {
    conditionalRules: [{ kind: "expression", ruleId: "color", priority: 1, origin, ranges: [range], expression: "=AG1=42", stopIfTrue: false }],
    dataValidations: [{ kind: "custom", ruleId: "allowed", origin, ranges: [range], expression: "=A1=AG1", allowBlank: false,
      errorTitle: "", error: "", promptTitle: "", prompt: "", errorStyle: "stop", showInputMessage: true, showErrorMessage: true }],
  });
  try {
    expect((await session.readConditionalRules("s", [origin])).cells[0]!.conditional[0]!.state).toBe("match");
    session.releaseCleanTiles();
    expect((await session.validateCellInput("s", 0, 0, { value: 42 }))?.state).toBe("valid");
  } finally { await session.dispose(); }
});

it("does not visit unrelated cold downstream formulas while refreshing native chart data", async () => {
  const { session } = await fixture([[0, 0, formula("=2")], [0, 1, formula("=A1+BM1", 77)], [0, 64, { value: 40 }]]);
  const chart = prepareWorkbookChartCalculation(session.store);
  try {
    const { locations } = chart.plan([{ sheetId: "s", from: origin, to: origin }]);
    const { calculatedCells, view } = chart.calculate(locations);
    expect(calculatedCells).toEqual([at()]);
    expect(view.getCell("s", 0, 0)?.value).toEqual({ type: "number", value: 2 });
    expect(view.getCell("s", 0, 1)?.value).toEqual({ type: "number", value: 77 });
    expect(session.loadedChunkIds).toEqual(["s.t0.0"]);
  } finally { chart.dispose(); await session.dispose(); }
});

it("includes the effective filter and its formula inputs in native chart admission", async () => {
  const { session } = await fixture([[0, 0, formula("=SUBTOTAL(9,B2:B3)")], [1, 1, { value: 3 }], [2, 1, { value: 4 }],
    [1, 32, formula("=BM2")], [1, 64, { value: "keep" }], [2, 32, { value: "omit" }]]);
  const autoFilter = { range: { from: origin, to: { row: 2, column: 32 } }, columns: [{ ...filter.columns[0]!, column: 32 }] };
  const chart = prepareWorkbookChartCalculation(session.store, new Map([["s", { autoFilter }]]));
  try {
    const { required, locations } = chart.plan([{ sheetId: "s", from: origin, to: origin }]);
    expect(required.some(area => area.from.column === 64)).toBe(true);
    expect(locations).toContainEqual(at(1, 32));
    await session.ensureChunksLoaded(["s.t0.0", "s.t0.1", "s.t0.2"]);
    expect(chart.calculate(locations).view.getCell("s", 0, 0)?.value).toEqual({ type: "number", value: 3 });
  } finally { chart.dispose(); await session.dispose(); }
});

it("reloads the current visual eligibility inputs after eviction without reading outside the rule", async () => {
  const { session } = await fixture([[0, 0, formula("=AG1")], [0, 32, { value: 12 }], [1, 0, { value: 90 }],
    [0, 64, { value: 42 }]], {}, [{
    ruleId: "arrows", sheetId: "s", ranges: [range], origin, priority: 1, showValue: true, stopIfTrue: false,
    dialect: "legacy", kind: "iconSet", iconSet: "3Arrows", percent: true, reverse: false,
    thresholds: [0, 33, 67].map(value => ({ type: "percent", gte: true, value })),
  }]);
  try {
    const first = await session.readVisualRules("s", [origin]);
    expect(first.cells).toEqual([{ ...origin, ruleIds: ["arrows"] }]);
    session.releaseCleanTiles();
    const second = await session.readVisualRules("s", [origin, { row: 0, column: 64 }]);
    expect(second).toEqual(first);
    expect(session.loadedChunkIds).not.toContain("s.t0.2");
  } finally { await session.dispose(); }
});

it("uses current formulas for streamed session data bars, thresholds and eligibility without publishing", async () => {
  const ranges = [{ from: origin, to: { row: 39999, column: 0 } }];
  const { session } = await fixture([[0, 0, formula("=90", 10)], [1, 0, formula('="hidden"', 55)], [39999, 0, { value: 60 }]], {
    conditionalRules: [{ ruleId: "scale", kind: "colorScale", ranges, origin, priority: 2, stopIfTrue: false,
      stops: [{ kind: "min", cssClass: "low" }, { kind: "max", cssClass: "high" }] }],
  }, [{
    ruleId: "bar", sheetId: "s", ranges, origin, priority: 1, showValue: true, stopIfTrue: false,
    dialect: "legacy", kind: "dataBar", minLength: 10, maxLength: 90, fillClass: "fill", gradient: false, border: false,
    direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true,
    thresholds: [{ gte: true, type: "min" }, { gte: true, type: "formula", expression: "=A1+100" }],
  }]);
  try {
    const result = await session.readVisualRules("s", [origin, { row: 1, column: 0 }]);
    expect(result.rules[0]).toMatchObject({ minimum: 60, maximum: 190 });
    expect(result.cells).toEqual([{ ...origin, ruleIds: ["bar"] }]);
    const colors = await session.readConditionalRules("s", [{ row: 39999, column: 0 }]);
    expect(colors.cells[0]!.conditional[0]).toMatchObject({ state: "match", scale: { fromStop: 0, toStop: 0 } });
    expect((await session.getCell("s", 0, 0)).value).toBe(10);
    expect(await session.readCalculatedCells()).toEqual([]);
  } finally { await session.dispose(); }
});

it.each([[4, { value: 44 }], [32, { value: 44 }], [32, formula("=AG1")]] as const)(
  "allows only independent input during streaming when column %i changes to %j", async (column, edit) => {
  const { session, store } = await fixture([[0, 0, formula("=AG1", 10)], [0, 32, { value: 12 }], [39999, 0, { value: 90 }]], {}, [{
    ruleId: "arrows", sheetId: "s", ranges: [{ from: origin, to: { row: 39999, column: 0 } }], origin,
    priority: 1, showValue: true, stopIfTrue: false, dialect: "legacy", kind: "iconSet", iconSet: "3Arrows", percent: true, reverse: false,
    thresholds: [0, 50, 75].map(value => ({ type: "percent", gte: true, value })),
  }]);
  const read = store.readChunk.bind(store);
  let written = false;
  const spy = vi.spyOn(store, "readChunk").mockImplementation(async id => {
    if (!written && id === "s.t156.0") {
      written = true;
      await session.setCell("s", 0, column, edit);
    }
    return read(id);
  });
  try {
    const result = session.readVisualRules("s", [origin]);
    if (column === 32) await expect(result).rejects.toMatchObject({ code: "RevisionConflict" });
    else expect((await result).rules[0]).toMatchObject({ cuts: [{ value: 51 }, { value: 70.5 }] });
    expect(written).toBe(true);
  } finally { spy.mockRestore(); await session.dispose(); }
});

it("filters formula criteria by current inputs and keeps the same rows as SUBTOTAL after reload", async () => {
  const { session } = await fixture([[0, 0, formula("=SUBTOTAL(9,B2:B3)")], [1, 1, { value: 3 }], [2, 1, { value: 4 }],
    [1, 32, formula("=BM2")], [1, 64, { value: "keep" }], [2, 32, { value: "omit" }]]);
  try {
    await session.applyFilter("s", { range: { from: origin, to: { row: 2, column: 32 } }, columns: [{ ...filter.columns[0]!, column: 32 }] });
    const hidden = session.store.filteredRows.get("s")!;
    expect((await session.getCell("s", 0, 0)).value).toBe(3);
    expect([hidden.get(1), hidden.get(2)]).toEqual([false, true]);
    session.releaseCleanTiles();
    await session.ensureChunksLoaded(["s.t0.1"]);
    expect(hidden.get(1)).toBe(false);
    await session.filterRows("s", 32, { operator: "eq", value: "keep" });
    expect([hidden.get(1), hidden.get(2)]).toEqual([false, true]);
    await session.setCell("s", 1, 64, { value: "omit" });
    expect(hidden.get(1)).toBe(true);
    expect((await session.getCell("s", 0, 0)).value).toBe(0);
  } finally { await session.dispose(); }
});

it("applies a remote filter and a disjoint write in one batch using the current formula criteria", async () => {
  const { session } = await fixture([[0, 0, { value: "header" }], [1, 0, formula("=AG2")], [2, 0, formula("=AG3", "keep")],
    [1, 32, { value: "keep" }], [2, 32, { value: "omit" }]]);
  const op = { actorKind: "human", branchId: "main", chunkId: "s.t0.0" } as const;
  try {
    await session.applyRemoteOps([
      { ...op, opId: { actor: "remote", seq: 1 }, clock: 1, payload: { kind: "map-set", key: "filter", nodeId: "s", value: { sheetId: "s", state: { autoFilter: filter } } } },
      { ...op, opId: { actor: "remote", seq: 2 }, clock: 2, payload: { kind: "map-set", key: "cell", nodeId: "0.1", value: { ...at(0, 1), cell: { value: 42 } } } },
    ]);
    const hidden = session.store.filteredRows.get("s")!;
    expect([hidden.get(1), hidden.get(2)]).toEqual([false, true]);
    expect((await session.getCell("s", 0, 1)).value).toBe(42);
  } finally { await session.dispose(); }
});

it("admits the winning remote filter before committing a reversed batch", async () => {
  const { session, store } = await fixture([[0, 0, { value: "header" }], [1, 32, { value: "keep" }], [2, 32, { value: "omit" }]]);
  const winning = { range: { from: origin, to: { row: 2, column: 32 } }, columns: [{ ...filter.columns[0]!, column: 32 }] };
  const op = { actorKind: "human", branchId: "main", chunkId: "s.t0.0" } as const;
  const batch = [winning, filter].map((autoFilter, i) => ({
    ...op, opId: { actor: "remote", seq: 2 - i }, clock: 9 - i,
    payload: { kind: "map-set" as const, key: "filter", nodeId: "s", value: { sheetId: "s", state: { autoFilter } } },
  }));
  const changed = vi.fn();
  session.onChange(changed);
  const read = store.readChunk.bind(store);
  const spy = vi.spyOn(store, "readChunk").mockImplementation(async id => {
    if (id === "s.t0.1") throw new Error("cannot read AG");
    return read(id);
  });
  try {
    await expect(session.applyRemoteOps(batch)).rejects.toThrow("cannot read AG");
    expect(changed).not.toHaveBeenCalled();
    expect(await session.readFilterState("s")).toBeUndefined();
    spy.mockRestore();
    await session.applyRemoteOps(batch);
    expect(await session.readFilterState("s")).toMatchObject({ clock: 9, state: { autoFilter: winning } });
    const hidden = session.store.filteredRows.get("s")!;
    expect([hidden.get(1), hidden.get(2)]).toEqual([false, true]);
  } finally { spy.mockRestore(); await session.dispose(); }
});

it("uses current formula results for aggregate filter thresholds and their comparisons", async () => {
  const { session } = await fixture([[0, 0, { value: "header" }], [1, 0, formula("=AG2", -2)], [1, 32, { value: 55 }], [2, 0, { value: 20 }]]);
  try {
    await session.applyFilter("s", { range, columns: [{ ...filter.columns[0]!, criterion: { kind: "top", count: 1, top: true, percent: false } }] });
    const hidden = session.store.filteredRows.get("s")!;
    expect([hidden.get(1), hidden.get(2)]).toEqual([false, true]);
    expect(await session.readCalculatedCells()).toEqual([]);
  } finally { await session.dispose(); }
});

it("admits a color-scale stop at its fixed origin with its upstream formula inputs", async () => {
  const { session } = await fixture([[0, 0, { value: 0 }], [299, 0, { value: 5 }], [0, 32, formula("=BM1")], [0, 64, { value: 2 }]], {
    conditionalRules: [{ ruleId: "scale", kind: "colorScale", ranges: [{ from: origin, to: { row: 299, column: 0 } }], origin,
      priority: 1, stopIfTrue: false, stops: [{ kind: "formula", expression: "=AG1", cssClass: "low" }, { kind: "number", value: 8, cssClass: "high" }] }],
  });
  try {
    const result = await session.readConditionalRules("s", [{ row: 299, column: 0 }]);
    expect(result.cells[0]!.conditional[0]).toMatchObject({ state: "match", scale: { fromStop: 0, toStop: 1, ratio: 0.5 } });
  } finally { await session.dispose(); }
});

const bars = (lastRow: number): Extract<WorkbookNativeVisualRule, { kind: "dataBar" }> => ({
  ruleId: "bar", sheetId: "s", ranges: [{ from: origin, to: { row: lastRow, column: 0 } }], origin, priority: 1,
  showValue: true, stopIfTrue: false, dialect: "legacy", kind: "dataBar", minLength: 10, maxLength: 90, fillClass: "fill",
  gradient: false, border: false, direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true,
  negativeBarBorderColorSameAsPositive: true, thresholds: [{ gte: true, type: "min" }, { gte: true, type: "max" }],
});

it("retains stopIfTrue dependencies through visual threshold admission", async () => {
  const { session, store } = await fixture([[0, 0, { value: 10 }], [0, 32, { value: 1 }], [0, 64, { value: 20 }]], {
    conditionalRules: [{ ruleId: "stop", kind: "expression", origin, priority: 1, ranges: [range], expression: "=AG1>0", stopIfTrue: true }],
  }, [{ ...bars(2), priority: 2, thresholds: [{ type: "num", value: 0, gte: true }, { type: "formula", expression: "=AG1+BM1", gte: true }] }]);
  const read = store.readChunk.bind(store);
  let edited = false;
  const spy = vi.spyOn(store, "readChunk").mockImplementation(async id => {
    if (!edited && id === "s.t0.2") {
      edited = true;
      await session.setCell("s", 0, 32, { value: 0 });
    }
    return read(id);
  });
  try {
    await expect(session.readVisualRules("s", [origin])).rejects.toMatchObject({ code: "RevisionConflict" });
    expect(edited).toBe(true);
    const result = await session.readVisualRules("s", [origin]);
    expect(result.cells).toEqual([{ ...origin, ruleIds: ["bar"] }]);
    expect(result.rules[0]).toMatchObject({ maximum: 20 });
  } finally { spy.mockRestore(); await session.dispose(); }
});

it("binds visual evaluation after admitting a cold persisted delta", async () => {
  const { session: writer, store } = await fixture([[0, 0, { value: 1 }], [299, 0, { value: 2 }]], {}, [bars(299)]);
  try {
    await writer.setCell("s", 299, 0, { value: 42 });
    await writer.flush();
  } finally { await writer.dispose(); }
  const session = createWorkbookKernelSession({ actorId: "reader", store, clientOptions: { inlineFallback: true } });
  try {
    await session.open();
    expect(session.loadedChunkIds).toEqual(["s.t0.0"]);
    const result = await session.readVisualRules("s", [origin]);
    expect(result.rules[0]).toMatchObject({ minimum: 1, maximum: 42 });
  } finally { await session.dispose(); }
});

it("readmits a cached bar's full sample when another bar replays a cold delta", async () => {
  const ag1 = { row: 0, column: 32 };
  const { session: writer, store } = await fixture([[0, 0, { value: 1 }], [299, 0, { value: 42 }],
    [0, 32, { value: 3 }], [1, 32, { value: 4 }]], {}, [bars(299), {
      ...bars(1), ruleId: "cold", priority: 2, origin: ag1, ranges: [{ from: ag1, to: { row: 1, column: 32 } }],
    }]);
  try {
    await writer.setCell("s", 1, 32, { value: 99 });
    await writer.flush();
  } finally { await writer.dispose(); }
  const session = createWorkbookKernelSession({ actorId: "reader", store, maxResidentTiles: 1, clientOptions: { inlineFallback: true } });
  try {
    await session.open();
    expect((await session.readVisualRules("s", [origin])).rules[0]).toMatchObject({ minimum: 1, maximum: 42 });
    session.releaseCleanTiles();
    expect(session.loadedChunkIds).toEqual([]);
    const result = await session.readVisualRules("s", [origin, ag1]);
    expect(result.issues).toEqual([]);
    expect(result.rules).toMatchObject([{ ruleId: "bar", maximum: 42 }, { ruleId: "cold", maximum: 99 }]);
    expect(result.cells).toEqual([{ ...origin, ruleIds: ["bar"] }, { ...ag1, ruleIds: ["cold"] }]);
  } finally { await session.dispose(); }
});

it("resolves long formula chains privately for streamed samples and eligible points", async () => {
  const last = { row: 299, column: 0 };
  const { session } = await fixture([[0, 0, { value: 1 }], ...Array.from({ length: 299 },
    (_, i): Entry => [i + 1, 0, formula("=A" + (i + 1) + "+1", -1)])], {
    conditionalRules: [{ ruleId: "scale", kind: "colorScale", ranges: [{ from: origin, to: { row: 39999, column: 0 } }], origin,
      priority: 2, stopIfTrue: false, stops: [{ kind: "min", cssClass: "low" }, { kind: "max", cssClass: "high" }] }],
  }, [bars(39999)]);
  try {
    const result = await session.readVisualRules("s", [last]);
    expect(result.rules[0]).toMatchObject({ minimum: 1, maximum: 300 });
    expect(result.cells).toEqual([{ ...last, ruleIds: ["bar"] }]);
    const colors = await session.readConditionalRules("s", [last]);
    expect(colors.cells[0]!.conditional[0]).toMatchObject({ state: "match", scale: { fromStop: 1, toStop: 1 } });
    expect(await session.readCalculatedCells()).toEqual([]);
    expect((await session.getCell("s", 299, 0)).value).toBe(-1);
  } finally { await session.dispose(); }
});

const sumInputs = () => Array.from({ length: 5000 }, (_, row): Entry => [row, 1, { value: 1 }]);

it("keeps a smaller visual read usable after a combined request exceeds its allowance", async () => {
  const next = { row: 27, column: 0 };
  const { session } = await fixture([...sumInputs(), [0, 0, { value: 0 }], [27, 0, { value: 0 }],
    ...Array.from({ length: 51 }, (_, i): Entry => [i < 26 ? i + 1 : i + 2, 0, formula("=SUM($B$1:$B$5000)")])],
    {}, [bars(26), { ...bars(52), ruleId: "second", priority: 2, origin: next, ranges: [{ from: next, to: { row: 52, column: 0 } }] }]);
  try {
    await expect.soft(session.readVisualRules("s", [origin, next])).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    const result = await session.readVisualRules("s", [next]);
    expect(result.issues).toEqual([]);
    expect(result.rules).toMatchObject([{ ruleId: "second", minimum: 0, maximum: 5000 }]);
    expect(result.cells).toEqual([{ ...next, ruleIds: ["second"] }]);
  } finally { await session.dispose(); }
});

it("charges samples, thresholds and active visual expressions against one request allowance", async () => {
  const points = Array.from({ length: 51 }, (_, row) => ({ row, column: 0 }));
  const { session } = await fixture([...sumInputs(), ...points.map(({ row }): Entry => [row, 0, { value: row }])],
    {}, [{ ...bars(50), dialect: "x14", activeFormula: "=SUM($B$1:$B$5000)>0",
      thresholds: [{ type: "min", gte: true }, { type: "formula", expression: "=SUM($B$1:$B$5000)", gte: true }] }]);
  try {
    // The first 49 expressions and threshold read 250,000 inputs together,
    // before the 51 numeric samples. Even a cache hit cannot cover 51 expressions.
    await expect(session.readVisualRules("s", points.slice(0, 49))).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    await expect(session.readVisualRules("s", points)).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    expect((await session.readVisualRules("s", [origin])).cells).toEqual([{ ...origin, ruleIds: ["bar"] }]);
  } finally { await session.dispose(); }
});

it("charges repeated private formula inputs to the aggregate rule budget", async () => {
  const points = Array.from({ length: 51 }, (_, i) => ({ row: i < 25 ? i : i + 256, column: 0 }));
  const { session } = await fixture([
    ...sumInputs(),
    ...points.map(({ row }): Entry => [row, 0, formula("=SUM($B$1:$B$5000)")]),
  ], {}, [bars(39999)]);
  try {
    const small = await session.readConditionalRules("s", points.slice(0, 2));
    expect(small.readCells).toBe(10002);
    expect(small.steps).toBeGreaterThan(10000);
    await expect(session.readConditionalRules("s", points)).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    await expect(session.readVisualRules("s", [origin])).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    expect(await session.readCalculatedCells()).toEqual([]);
  } finally { await session.dispose(); }
});

it("charges private calculation to the caller's step and text limits", async () => {
  const { session } = await fixture([[0, 0, formula("=LEN(B1)")], [0, 1, { value: "x".repeat(200) }]]);
  const engine = new WorkbookFormulaEngine(session.store);
  try {
    const request = { ...DEFAULT_WORKBOOK_RULE_LIMITS, documentId: engine.capture().documentId, revision: session.store.revision,
      sheetId: "s", coordinates: [origin], includeCurrent: true };
    const full = await readWorkbookRules(engine.currentValues(), request);
    expect(full.cells[0]!.current).toMatchObject({ kind: "value", value: { type: "number", value: 200 } });
    for (const limit of [{ maxSteps: full.steps - 1 }, { maxCodeUnits: 100 }])
      await expect(readWorkbookRules(engine.currentValues(), { ...request, ...limit })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  } finally { engine.dispose(); await session.dispose(); }
});

it("validates literal and formula replacements against a private 300-cell chain", async () => {
  const b1 = { row: 0, column: 1 };
  const { session } = await fixture([[0, 0, { value: 1 }], [0, 1, formula("=1", 1)],
    ...Array.from({ length: 299 }, (_, i): Entry => [i + 1, 0, formula("=A" + (i + 1) + "+1", -1)])], {
    dataValidations: [{ kind: "custom", ruleId: "allowed", origin: b1, ranges: [{ from: b1, to: b1 }], expression: "=B1>A300", allowBlank: false,
      errorTitle: "", error: "", promptTitle: "", prompt: "", errorStyle: "stop", showInputMessage: true, showErrorMessage: true }],
  });
  try {
    expect(await session.validateCellInput("s", 0, 1, { value: 301 })).toMatchObject({ state: "valid" });
    expect(await session.validateCellInput("s", 0, 1, { value: 299 })).toMatchObject({ state: "invalid" });
    expect(await session.validateCellInput("s", 0, 1, formula("=A300+1"))).toMatchObject({ state: "valid" });
    expect((await session.getCell("s", 0, 1)).formula).toBe("=1");
    expect(await session.readCalculatedCells()).toEqual([]);
  } finally { await session.dispose(); }
});

it("recomputes published dependents against a candidate without changing the live result", async () => {
  const { session } = await fixture([[0, 0, { value: 1 }], [0, 1, formula("=A1+1")]], {
    dataValidations: [{ kind: "custom", ruleId: "allowed", origin, ranges: [range], expression: "=B1=10", allowBlank: false,
      errorTitle: "", error: "", promptTitle: "", prompt: "", errorStyle: "stop", showInputMessage: true, showErrorMessage: true }],
  });
  try {
    await session.recalculate();
    expect((await session.getCell("s", 0, 1)).value).toBe(2);
    expect(await session.validateCellInput("s", 0, 0, { value: 9 })).toMatchObject({ state: "valid" });
    expect(await session.validateCellInput("s", 0, 0, formula("=3*3"))).toMatchObject({ state: "valid" });
    expect((await session.getCell("s", 0, 1)).value).toBe(2);
    expect(createWorkbookReadView(session.store).getCell("s", 0, 1)?.formula?.cacheState).toBe("valid");
  } finally { await session.dispose(); }
});

it("rejects a rule response when the source changes during the last asynchronous step", async () => {
  const store = new ColumnarWorkbookStore({ dateSystem: "1900", strings: [""], styles: [null],
    sheets: [{ sheetId: "s", name: "Source", rowCount: 1, columnCount: 1, tileIds: [] }] });
  const view = createWorkbookReadView(store);
  const result = readWorkbookRules(view, { ...DEFAULT_WORKBOOK_RULE_LIMITS, documentId: view.documentId, revision: view.revision,
    sheetId: "s", coordinates: [origin], includeCurrent: true });
  store.setCell("s", 0, 0, { value: 1 });
  await expect(result).rejects.toMatchObject({ code: "RevisionConflict" });
});

it("restages a range across an unrelated foreground write after 128 formula evaluations", async () => {
  const { session } = await fixture([[0, 0, { value: 5 }], [1, 0, { value: 2 }],
    ...Array.from({ length: 160 }, (_, row): Entry => [row, 1, formula("=A1+1")])]);
  let count = 0, interleaved = false;
  const create = scalar.createWorkbookScalarKernel, checkpoint = RangeTask.prototype.checkpoint;
  vi.spyOn(scalar, "createWorkbookScalarKernel").mockImplementation((...args) => {
    const kernel = create(...args);
    return { ...kernel, evaluateExpression(...args) { count++; return kernel.evaluateExpression(...args); } };
  });
  vi.spyOn(RangeTask.prototype, "checkpoint").mockImplementation(async function (this: RangeTask) {
    if (count >= 128 && !interleaved) {
      interleaved = true;
      await session.setCell("s", 0, 3, { value: 11 });
    }
    await checkpoint.call(this);
  });
  try {
    await session.sortRange({ sheetId: "s", from: origin, to: { row: 1, column: 0 } }, 0);
    expect(interleaved).toBe(true);
    expect((await session.getCell("s", 159, 1)).value).toBe(3);
    expect((await session.getCell("s", 0, 3)).value).toBe(11);
  } finally { vi.restoreAllMocks(); await session.dispose(); }
});

it("does not publish a staged subtotal over a later filter change", async () => {
  const { session } = await fixture([[1, 0, { value: 2 }], [2, 0, { value: 1 }],
    [1, 1, { value: "keep" }], [2, 1, { value: "omit" }], [0, 2, formula("=SUBTOTAL(9,A2:A3)", 3)]]);
  const prepare = WorkbookFormulaEngine.prototype.prepareRange;
  const spy = vi.spyOn(WorkbookFormulaEngine.prototype, "prepareRange").mockImplementationOnce(async function (this: WorkbookFormulaEngine, ...args) {
    const draft = await prepare.apply(this, args);
    await session.applyFilter("s", { range: { from: origin, to: { row: 2, column: 1 } }, columns: [{ ...filter.columns[0]!, column: 1 }] });
    expect((await session.getCell("s", 0, 2)).value).toBe(2);
    return draft;
  });
  try {
    await session.sortRange({ sheetId: "s", from: { row: 1, column: 0 }, to: { row: 2, column: 0 } }, 0);
    expect((await session.getCell("s", 0, 2)).value).toBe(1);
    expect((await session.getCell("s", 1, 0)).value).toBe(1);
  } finally { spy.mockRestore(); await session.dispose(); }
});

it("keeps styled blanks in print layout but excludes them from current COUNTA", async () => {
  const { store, session } = await fixture([[0, 0, { value: 2 }], [1, 0, { value: null, styleId: 1 }],
    [0, 1, formula("=COUNTA(A1:A2)", 99)]]);
  await session.dispose();
  const { createWorkbookReadSession, createWorkbookCalculator } = await import("@doffi/core/internal");
  const { captureWorkbookPrintSource } = await import("../../../packages/render/src/workbook/print-source.js");
  const reader = createWorkbookReadSession(store);
  await reader.open();
  const { view } = await captureWorkbookPrintSource(reader, store, new AbortController().signal);
  const calculator = createWorkbookCalculator(view);
  try {
    expect([...view.displayCells({ sheetId: "s", ...range })]).toHaveLength(2);
    expect(calculator.calculateSync().cells[0]).toMatchObject({ state: "valid", value: { type: "number", value: 1 } });
  } finally { calculator.dispose(); await reader.dispose(); }
});

it("keeps staged dependencies through unrelated viewport eviction without restaging the sort", async () => {
  const { session } = await fixture([[0, 0, { value: 5 }], [1, 0, { value: 2 }], [800, 0, { value: 9 }], [9900, 0, { value: 7 }],
    ...Array.from({ length: 160 }, (_, row): Entry => [row, 1, formula("=A1+A801")])]);
  let count = 0, interleaved = false;
  const create = scalar.createWorkbookScalarKernel, checkpoint = RangeTask.prototype.checkpoint;
  const prepare = vi.spyOn(WorkbookFormulaEngine.prototype, "prepareRange");
  vi.spyOn(scalar, "createWorkbookScalarKernel").mockImplementation((...args) => {
    const kernel = create(...args);
    return { ...kernel, evaluateExpression(...args) { count++; return kernel.evaluateExpression(...args); } };
  });
  vi.spyOn(RangeTask.prototype, "checkpoint").mockImplementation(async function (this: RangeTask) {
    if (count >= 128 && !interleaved) {
      interleaved = true;
      await session.getCell("s", 9900, 0);
      expect(session.store.tiles.has("s.t3.0")).toBe(false);
    }
    await checkpoint.call(this);
  });
  try {
    await session.sortRange({ sheetId: "s", from: origin, to: { row: 1, column: 0 } }, 0);
    expect(interleaved).toBe(true);
    expect(prepare).toHaveBeenCalledTimes(1);
    expect((await session.getCell("s", 159, 1)).value).toBe(11);
  } finally { vi.restoreAllMocks(); await session.dispose(); }
});

it("skips calculation when a filter slice contains no formulas in a mixed tile", async () => {
  const { session } = await fixture([[0, 0, { value: "Key" }], [1, 0, { value: "keep" }], [2, 0, { value: "omit" }],
    [1, 2, formula("=42")]]);
  const values = vi.spyOn(WorkbookFormulaEngine.prototype, "currentValues");
  try {
    await session.applyFilter("s", filter);
    expect(session.store.filteredRows.get("s")!.get(2)).toBe(true);
    expect(values).not.toHaveBeenCalled();
  } finally { values.mockRestore(); await session.dispose(); }
});

it("evaluates a chained filter column once across tiles and threshold passes without publishing", async () => {
  const { session } = await fixture([[0, 0, { value: 1 }], ...Array.from({ length: 600 },
    (_, i): Entry => [i + 1, 0, formula("=A" + (i + 1) + "+1", -1)])]);
  const create = scalar.createWorkbookScalarKernel;
  let count = 0;
  const spy = vi.spyOn(scalar, "createWorkbookScalarKernel").mockImplementation((...args) => {
    const kernel = create(...args);
    return { ...kernel, evaluateExpression(...args) { count++; return kernel.evaluateExpression(...args); } };
  });
  try {
    await session.applyFilter("s", { range: { from: origin, to: { row: 600, column: 0 } },
      columns: [{ ...filter.columns[0]!, criterion: { kind: "top", count: 1, top: true, percent: false } }] });
    const hidden = session.store.filteredRows.get("s")!;
    expect([hidden.get(599), hidden.get(600)]).toEqual([true, false]);
    expect(count).toBe(600);
    expect(await session.readCalculatedCells()).toEqual([]);
    expect((await session.getCell("s", 600, 0)).value).toBe(-1);
  } finally { spy.mockRestore(); await session.dispose(); }
});
