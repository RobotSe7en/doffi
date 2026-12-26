import { expect, it, vi } from "vitest";
import { createWorkbookCachedEvaluator, createWorkbookCalculator, createWorkbookReadView } from "../../../packages/core/src/internal.js";
import { createWorkbookResolvedValues } from "../../../packages/core/src/workbook/calculated-evaluator.js";
import {
  ColumnarWorkbookStore, WorkbookFormulaEngine, WorkbookVisualRuleEngine, encodeWorkbookTile,
  InMemoryWorkbookChunkStore, type WorkbookSharedData,
} from "../../../packages/core/src/workbook/columnar/index.js";
import { createWorkbookKernelSession, createWorkbookReadSession } from "../../../packages/core/src/workbook/columnar/workbook-session.js";
import { rangeStatistics } from "../../../packages/core/src/workbook/columnar/range-statistics.js";
import { RangeTask, scanTiles } from "../../../packages/core/src/workbook/columnar/range-task.js";
import type { KernelValue } from "../../../packages/core/src/kernel/types.js";

const at = (row: number) => ({ sheetId: "s", row, column: 0 });
const shared: WorkbookSharedData = {
  sheets: [{ sheetId: "s", name: "Source", rowCount: 40000, columnCount: 3, tileIds: ["s.t0.0"] }],
  dateSystem: "1900", styles: [null], strings: [""],
};

it("distinguishes falsy imports, absent results, published blanks and invalidations including same-expression rewrites", () => {
  const store = new ColumnarWorkbookStore(shared);
  const saved = [0, false, "", "#REF!", null, 53] as const;
  saved.forEach((value, row) => store.setCell("s", row, 0, { formula: "=9", value, error: row === 3 }));
  const engine = new WorkbookFormulaEngine(store);
  try {
    engine.registerTile("s", "s.t0.0");
    const initial = engine.capture();
    const state = (row: number) => engine.capture().getCell("s", row, 0)!.formula!.cacheState;
    expect(saved.map((_, row) => state(row))).toEqual(["imported", "imported", "imported", "imported", "unavailable", "imported"]);
    const cached = createWorkbookCachedEvaluator(initial);
    try {
      for (const [row, type] of ["number", "boolean", "text", "error"].entries())
        expect(cached.cell(at(row))).toMatchObject({ kind: "value", value: { type, value: saved[row] } });
      expect(cached.cell(at(4))).toMatchObject({ kind: "unavailable" });
    } finally { cached.dispose(); }
    engine.restoreResults([{ at: at(4), expression: "=9", result: { value: null, error: false } }]);
    expect(() => initial.getCell("s", 4, 0)).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
    expect(state(4)).toBe("valid");
    const blank = createWorkbookCachedEvaluator(engine.capture());
    try { expect(blank.cell(at(4))).toMatchObject({ kind: "value", value: { type: "blank" } }); }
    finally { blank.dispose(); }
    engine.publishRange([{ at: at(4), expression: "=9" }]);
    expect(engine.tileChanges("s.t0.0")!.has(4)).toBe(true);
    expect(state(4)).toBe("stale");
    engine.register(at(5), "=9");
    expect(state(5)).toBe("stale");
    expect(store.getCell("s", 5, 0).value).toBe(53);
    const stale = createWorkbookCachedEvaluator(engine.capture());
    try { expect(stale.cell(at(5))).toMatchObject({ kind: "unavailable", reason: "calculation-required" }); }
    finally { stale.dispose(); }
    const reopened = new WorkbookFormulaEngine(store);
    try {
      reopened.registerTile("s", "s.t0.0");
      reopened.restoreResults(engine.savedResults());
      expect(reopened.capture().getCell("s", 5, 0)!.formula!.cacheState).toBe("stale");
    } finally { reopened.dispose(); }
    engine.recalculate([at(5)]);
    expect(state(5)).toBe("valid");
    store.setCell("s", 5, 0, { formula: "=A6", value: 53 });
    expect(state(5)).toBe("stale");
    engine.register(at(5), "=A6");
    engine.recalculate([at(5)]);
    expect(state(5)).toBe("stale");
  } finally { engine.dispose(); }
});

it("keeps saved values intact while loading edited tiles and projecting a viewport with missing results", async () => {
  const store = new ColumnarWorkbookStore(shared);
  store.setCell("s", 0, 0, { value: 81, formula: "=7" });
  store.setCell("s", 1, 0, { value: null, formula: "=3" });
  store.setCell("s", 2, 0, { value: null, formula: "=4" });
  const tile = store.tiles.get("s.t0.0")!;
  tile.clocks.set(0, { actor: "writer", seq: 1, clock: 1 });
  const input = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId: "reading", kind: "workbook", outline: [], assetIndex: {}, versionVector: { writer: 1 },
    chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" } },
  });
  const data = { ...shared, strings: store.strings.snapshot(),
    formulaIndex: ["=7", "=3", "=4"].map((expression, row) => ({ ...at(row), expression })),
    calculatedResults: [{ at: at(2), expression: "=4", result: { value: 4, error: false } }],
  };
  await input.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
    format: "doffi-workbook-chunks", version: 1, data: data as unknown as KernelValue,
  } }, "");
  await input.commitChunkSnapshot("s.t0.0", encodeWorkbookTile(tile), 0);
  const session = createWorkbookReadSession(input);
  const recalculate = vi.spyOn(WorkbookFormulaEngine.prototype, "recalculate");
  const prepare = vi.spyOn(WorkbookFormulaEngine.prototype, "prepareRecalculation");
  try {
    await session.open();
    await session.projectViewport({ ...at(0), rows: 3, columns: 1 });
    const view = createWorkbookReadView(session.store);
    expect(view.getCell("s", 0, 0)).toMatchObject({ value: { value: 81 }, formula: { cacheState: "imported" } });
    expect(view.getCell("s", 1, 0)!.formula!.cacheState).toBe("unavailable");
    expect(view.getCell("s", 2, 0)).toMatchObject({ value: { value: 4 }, formula: { cacheState: "valid" } });
    expect(recalculate).not.toHaveBeenCalled();
    expect(prepare).not.toHaveBeenCalled();
  } finally { recalculate.mockRestore(); prepare.mockRestore(); await session.dispose(); }
});

it("binds streamed statistics, visual thresholds and eligibility to one current or cached capture", async () => {
  const range = { from: { row: 0, column: 0 }, to: { row: 39999, column: 0 } };
  const store = new ColumnarWorkbookStore({ ...shared, visualRules: [{
    ruleId: "bar", sheetId: "s", ranges: [range], origin: range.from, priority: 1, showValue: true, stopIfTrue: false,
    dialect: "legacy", kind: "dataBar", minLength: 10, maxLength: 90, fillClass: "fill", gradient: false, border: false,
    direction: "context", axisPosition: "none", negativeBarColorSameAsPositive: true, negativeBarBorderColorSameAsPositive: true,
    thresholds: [{ gte: true, type: "min" }, { gte: true, type: "formula", expression: "=A1+100" }],
  }] });
  store.setCell("s", 0, 0, { value: 10, formula: "=90" });
  store.setCell("s", 1, 0, { value: 55, formula: '="hidden"' });
  store.setCell("s", 39999, 0, { value: 60 });
  const engine = new WorkbookFormulaEngine(store), view = engine.capture(), calculator = createWorkbookCalculator(view);
  const task = new RangeTask([], undefined, view.assertCurrent);
  try {
    const calculation = calculator.calculateSync();
    for (const current of [true, false]) {
      const values = createWorkbookResolvedValues(view, current ? calculation : undefined);
      const stats = await rangeStatistics("s", [range], [50], task,
        (area, check) => scanTiles(store, area, check, id => store.tiles.has(id), async () => {}), values);
      expect(stats).toMatchObject(current ? { count: 2, minimum: 60, maximum: 90 } : { count: 3, minimum: 10, maximum: 60 });
      expect(stats.percentiles.get(50)).toBeCloseTo(current ? 75 : 55);
      const reader = new WorkbookVisualRuleEngine(store, engine, async () => {}, async () => { throw Error(); }, values);
      const output = await reader.readVisualRules("s", [range.from, { row: 1, column: 0 }], task, new Map([["bar", stats]]));
      expect(output.rules[0]).toMatchObject({ minimum: stats.minimum, maximum: current ? 190 : 110 });
      expect(output.cells).toHaveLength(current ? 1 : 2);
    }
  } finally { calculator.dispose(); engine.dispose(); }
});

it("replays historical formula writes before restoring the matching published result", async () => {
  const store = new ColumnarWorkbookStore(shared);
  store.setCell("s", 0, 0, { value: 1, formula: "=1" });
  const input = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId: "writing", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
    chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" } },
  });
  const data = { ...shared, strings: store.strings.snapshot(), formulaIndex: [{ ...at(0), expression: "=1" }] };
  await input.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: {
    format: "doffi-workbook-chunks", version: 1, data: data as unknown as KernelValue,
  } }, "");
  await input.commitChunkSnapshot("s.t0.0", encodeWorkbookTile(store.tiles.get("s.t0.0")!), 0);
  const writer = createWorkbookKernelSession({ actorId: "writer", store: input, clientOptions: { inlineFallback: true } });
  try {
    await writer.open();
    await writer.setCell("s", 0, 0, { value: null, formula: "=20+22" });
    await writer.flush();
  } finally { await writer.dispose(); }
  const reader = createWorkbookReadSession(input);
  try {
    await reader.open();
    expect(createWorkbookReadView(reader.store).getCell("s", 0, 0)).toMatchObject({
      formula: { expression: "=20+22", cacheState: "valid" }, value: { type: "number", value: 42 },
    });
  } finally { await reader.dispose(); }
});
