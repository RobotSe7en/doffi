import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore, projectWorkbookV3Preview } from "../src/workbook-v3/index.js";
import type { WorkbookKernelSession, WorkbookV3SharedData } from "../src/workbook-v3/index.js";
import { DEFAULT_CHART_READ_LIMITS } from "../src/workbook/chart-source.js";
import type { WorkbookChartReadResponse } from "../src/workbook/chart-source.js";
import { WorkbookSheetSchema } from "../src/contracts/workbook.js";

async function fixture(literal = false, sourceSheets = true, options: {
  formulaIndex?: WorkbookV3SharedData["formulaIndex"];
  metadata?: WorkbookV3SharedData["sheets"][number]["metadata"];
  populate?: (engine: ColumnarWorkbookStore) => void;
} = {}) {
  const shared: WorkbookV3SharedData = {
    sheets: [{ sheetId: "s1", name: "Data", rowCount: 1000, columnCount: 12, tileIds: ["s1.t0.0", "s1.t1.0", "s1.t2.0"], ...(options.metadata ? { metadata: options.metadata } : {}) }, { sheetId: "s2", name: "View", rowCount: 10, columnCount: 10, tileIds: [] }], strings: [""], styles: [null], dateSystem: "1900",
    formulaIndex: options.formulaIndex ?? [{ sheetId: "s1", row: 300, column: 1, expression: "=A301*2" }],
    ...(sourceSheets ? { sourceSheets: [{ sheetId: "s1", name: "Data" }, { sheetId: "s2", name: "View" }] } : {}),
    nativeMetadata: {
      objects: [{ nodeId: "chart-node", sheetId: "s2", kind: "chart", chartId: "chart", locked: true, printable: true, anchor: { kind: "absolute", xPt: 0, yPt: 0, widthPt: 300, heightPt: 180 } }],
      charts: [{ chartId: "chart", nodeId: "chart-node", kind: "column", legend: "none", showLabels: true, categories: { kind: "literal", valueType: "text", count: 1, points: [{ index: 0, value: "当前数据" }] }, series: [{ seriesId: "series", values: literal ? { kind: "literal", valueType: "number", count: 3, points: [{ index: 0, value: -3 }, { index: 2, value: 4 }] } : { expression: "=Data!$B$301", valueType: "number", cache: { state: "imported", count: 1, points: [{ index: 0, value: 99999 }] } } }] }],
    },
  };
  const engine = new ColumnarWorkbookStore(shared); engine.setCell("s1", 0, 0, { value: "first" }); engine.setCell("s1", 300, 0, { value: 5 }); engine.setCell("s1", 300, 1, { value: 99999, formula: "=A301*2" }); engine.setCell("s1", 600, 2, { value: "unrelated cold data" });
  for (const at of shared.formulaIndex ?? []) engine.setCell(at.sheetId, at.row, at.column, { value: 99999, formula: at.expression });
  options.populate?.(engine);
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "preview", kind: "workbook", outline: [], chunkIndex: Object.fromEntries([...engine.tiles.keys()].map(id => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, strings: engine.strings.snapshot() } as never } }, "");
  for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  const session = createWorkbookKernelSession({ store, actorId: "preview", clientOptions: { inlineFallback: true } }); await session.open();
  return { session, store };
}
const read = (session: WorkbookKernelSession): Promise<WorkbookChartReadResponse> => session.readChartData({ ...DEFAULT_CHART_READ_LIMITS, documentId: session.getManifest().documentId, revision: session.previewRevision, chartIds: ["chart"] });
const values = (response: WorkbookChartReadResponse) => response.charts[0]!.references.find(reference => reference.role === "series-values")!.data;
const firstValue = async (session: WorkbookKernelSession) => {
  const data = values(await read(session)); if (data.kind !== "cells") throw new Error("Missing chart cells.");
  return data.areas[0]!.cells[0]!;
};

it.each([["SUM", 12, 14], ["AVERAGE", 6, 7]] as const)("evaluates %s over newly loaded dependency tiles and follows edit/Undo", async (fn, initial, edited) => {
  const { session, store } = await fixture(false, true, {
    formulaIndex: [{ sheetId: "s1", row: 300, column: 1, expression: `=${fn}(A601:A602)` }],
    populate: engine => { engine.setCell("s1", 600, 0, { value: 5 }); engine.setCell("s1", 601, 0, { value: 7 }); },
  });
  const spy = vi.spyOn(store, "readChunk"), manifest = JSON.stringify(session.getManifest());
  try {
    expect(await firstValue(session)).toMatchObject({ value: { type: "number", value: initial }, state: "valid" });
    expect(spy.mock.calls.map(call => call[0])).toEqual(["s1.t1.0", "s1.t2.0"]);
    expect(session.canUndo).toBe(false); expect(session.previewRevision).toBe(0); expect(JSON.stringify(session.getManifest())).toBe(manifest);
    await session.setCell("s1", 600, 0, { value: 7 });
    expect((await firstValue(session)).value).toEqual({ type: "number", value: edited });
    await session.undo(); expect((await firstValue(session)).value).toEqual({ type: "number", value: initial });
  } finally { await session.dispose(); }
});

it.each(["=B301+SUM(A1:A300000)", "=B301+E601"])("does not load or budget downstream formula %s", async expression => {
  const { session, store } = await fixture(false, true, { formulaIndex: [
    { sheetId: "s1", row: 300, column: 1, expression: "=D301*2" },
    { sheetId: "s1", row: 300, column: 3, expression: "=A301+1" },
    { sheetId: "s1", row: 600, column: 2, expression },
  ] });
  const spy = vi.spyOn(store, "readChunk");
  try {
    expect(await firstValue(session)).toMatchObject({ value: { type: "number", value: 12 }, state: "valid" });
    expect(spy.mock.calls.map(call => call[0])).toEqual(["s1.t1.0"]); expect(session.canUndo).toBe(false);
  } finally { await session.dispose(); }
});

it.each(["visible", "hidden", "default-hidden"] as const)("uses live row/column visibility from %s metadata through Undo/Redo and reopen", async visibility => {
  const hidden = visibility !== "visible", { session, store } = await fixture(false, true, { metadata: {
    defaultColumnWidth: 8.43,
    ...(visibility === "default-hidden" ? { defaultRowsHidden: true } : {}),
    rowDimensions: visibility === "visible" ? [] : [{ from: 299, to: 301, ...(visibility === "default-hidden" ? {} : { hidden }) }],
    columnDimensions: visibility === "visible" ? [] : [{ from: 0, to: 2, hidden }],
  } });
  const native = JSON.stringify(session.getStyles().workbook.sheets[0]!.metadata);
  const check = async (current: WorkbookKernelSession, rowHidden: boolean, columnHidden: boolean) => expect(await firstValue(current)).toMatchObject({ rowHidden, columnHidden });
  try {
    await check(session, hidden, hidden);
    await session.setAxisSize("s1", "row", 300, hidden ? 20 : 0); await check(session, !hidden, hidden);
    await session.setAxisSize("s1", "column", 1, hidden ? 64 : 0); await check(session, !hidden, !hidden);
    await session.undo(); await check(session, !hidden, hidden); await session.undo(); await check(session, hidden, hidden);
    await session.redo(); await session.redo(); await check(session, !hidden, !hidden);
    expect(JSON.stringify(session.getStyles().workbook.sheets[0]!.metadata)).toBe(native);
    await session.flush();
    const projected = projectWorkbookV3Preview(session.getStyles().workbook, "preview", session.previewRevision, "").metadata.workbook.sheets[0]!;
    expect(WorkbookSheetSchema.safeParse(projected).success).toBe(true);
    if (hidden) { expect(projected.rowDimensions.map(run => [run.from, run.to])).toEqual([[299, 299], [300, 300], [301, 301]]); expect(projected.columnDimensions.map(run => [run.from, run.to])).toEqual([[0, 0], [1, 1], [2, 2]]); }
    const reopened = createWorkbookKernelSession({ store, actorId: "visibility-reopen", clientOptions: { inlineFallback: true } }); await reopened.open();
    try { await check(reopened, !hidden, !hidden); } finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});

it("loads only current chart dependencies, ignores imported caches and leaves source/history unchanged", async () => {
  const { session, store } = await fixture(), spy = vi.spyOn(store, "readChunk"), source = JSON.stringify(session.getManifest()), native = JSON.stringify(session.getStyles().workbook.nativeMetadata);
  try {
    const data = values(await read(session));
    expect(data.kind).toBe("cells"); if (data.kind !== "cells") throw new Error("Missing chart cells.");
    expect(data.areas[0]!.cells[0]).toMatchObject({ value: { type: "number", value: 10 }, state: "valid" });
    expect(spy.mock.calls.map(call => call[0])).toEqual(["s1.t1.0"]); expect(session.canUndo).toBe(false); expect(session.previewRevision).toBe(0);
    expect(JSON.stringify(session.getManifest())).toBe(source); expect(JSON.stringify(session.getStyles().workbook.nativeMetadata)).toBe(native);
  } finally { await session.dispose(); }
});

it("retains literal vectors as the only source and admits the full point budget before any read", async () => {
  const { session, store } = await fixture(true), spy = vi.spyOn(store, "readChunk");
  try {
    expect(values(await read(session))).toEqual({ kind: "literal", valueType: "number", count: 3, points: [{ index: 0, value: -3 }, { index: 2, value: 4 }] });
    await expect(session.readChartData({ ...DEFAULT_CHART_READ_LIMITS, maxPoints: 2, documentId: "preview", revision: 0, chartIds: ["chart"] })).rejects.toThrow(/budget/);
    expect(spy).not.toHaveBeenCalled(); expect(session.canUndo).toBe(false);
  } finally { await session.dispose(); }
});

it.each([true, false])("projects chart references after row insertion, rename, deletion, Undo and reopen (source provenance: %s)", async sourceSheets => {
  const { session, store } = await fixture(false, sourceSheets);
  const native = JSON.stringify(session.getStyles().workbook.nativeMetadata);
  try {
    await session.insertRows("s1", 0); await session.renameSheet("s1", "新 数据");
    const data = values(await read(session)); expect(data.kind).toBe("cells"); if (data.kind !== "cells") throw new Error("Missing chart cells.");
    expect(data.areas[0]!.range).toEqual({ sheetId: "s1", from: { row: 301, column: 1 }, to: { row: 301, column: 1 } }); expect(data.areas[0]!.cells[0]!.value).toEqual({ type: "number", value: 10 });
    await session.deleteSheet("s1"); expect(values(await read(session))).toEqual({ kind: "error", code: "#REF!" });
    await session.undo(); expect(values(await read(session))).toEqual(data); expect(JSON.stringify(session.getStyles().workbook.nativeMetadata)).toBe(native); await session.flush();
    const reopened = createWorkbookKernelSession({ store, actorId: "reopen", clientOptions: { inlineFallback: true } }); await reopened.open();
    try { expect(values(await read(reopened))).toEqual(data); } finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});

it("preserves chart input identities when worksheets exchange names", async () => {
  const { session } = await fixture();
  try {
    await session.renameSheet("s1", "Temporary"); await session.renameSheet("s2", "Data"); await session.renameSheet("s1", "View");
    const data = values(await read(session)); expect(data.kind).toBe("cells"); if (data.kind !== "cells") throw new Error("Missing chart cells.");
    expect(data.areas[0]!.range.sheetId).toBe("s1"); expect(data.areas[0]!.cells[0]!.value).toEqual({ type: "number", value: 10 });
    await session.undo(); await session.undo(); await session.undo();
    const restored = values(await read(session)); expect(restored.kind).toBe("cells"); if (restored.kind !== "cells") throw new Error("Missing chart cells."); expect(restored.areas[0]!.range.sheetId).toBe("s1");
  } finally { await session.dispose(); }
});
