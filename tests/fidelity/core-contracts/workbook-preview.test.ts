import { expect, it, vi } from "vitest";
import * as drawings from "../../../packages/core/src/workbook/columnar/drawings.js";
import { ColumnarWorkbookStore, createWorkbookKernelSession, encodeWorkbookTile, InMemoryWorkbookChunkStore, projectWorkbookDisplayMetadata } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookKernelSession, WorkbookSharedData } from "../../../packages/core/src/workbook/columnar/index.js";
import { DEFAULT_CHART_READ_LIMITS } from "../../../packages/core/src/workbook/chart-source.js";
import type { WorkbookChartReadResponse } from "../../../packages/core/src/workbook/chart-source.js";
import { WorkbookSheetSchema } from "../../../packages/core/src/contracts/workbook.js";
import type { WorkbookMetadata, WorkbookObject } from "../../../packages/core/src/contracts/workbook.js";
import type { Annotation } from "../../../packages/core/src/contracts/annotations.js";
import { Worker } from "node:worker_threads";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";

async function fixture(literal = false, sourceSheets = true, options: {
  formulaIndex?: WorkbookSharedData["formulaIndex"];
  metadata?: WorkbookSharedData["sheets"][number]["metadata"];
  populate?: (engine: ColumnarWorkbookStore) => void;
  native?: Partial<WorkbookMetadata> & { annotations?: Annotation[] };
} = {}) {
  const shared: WorkbookSharedData = {
    sheets: [{ sheetId: "s1", name: "Data", rowCount: 1000, columnCount: 12, tileIds: ["s1.t0.0", "s1.t1.0", "s1.t2.0"], ...(options.metadata ? { metadata: options.metadata } : {}) }, { sheetId: "s2", name: "View", rowCount: 10, columnCount: 10, tileIds: [] }], strings: [""], styles: [null], dateSystem: "1900",
    formulaIndex: options.formulaIndex ?? [{ sheetId: "s1", row: 300, column: 1, expression: "=A301*2" }],
    ...(sourceSheets ? { sourceSheets: [{ sheetId: "s1", name: "Data" }, { sheetId: "s2", name: "View" }] } : {}),
    nativeMetadata: {
      objects: [{ nodeId: "chart-node", sheetId: "s2", kind: "chart", chartId: "chart", locked: true, printable: true, anchor: { kind: "absolute", xPt: 0, yPt: 0, widthPt: 300, heightPt: 180 } }],
      charts: [{ chartId: "chart", nodeId: "chart-node", kind: "column", legend: "none", showLabels: true, categories: { kind: "literal", valueType: "text", count: 1, points: [{ index: 0, value: "当前数据" }] }, series: [{ seriesId: "series", values: literal ? { kind: "literal", valueType: "number", count: 3, points: [{ index: 0, value: -3 }, { index: 2, value: 4 }] } : { expression: "=Data!$B$301", valueType: "number", cache: { state: "imported", count: 1, points: [{ index: 0, value: 99999 }] } } }] }],
      ...options.native,
    } as unknown as NonNullable<WorkbookSharedData["nativeMetadata"]>,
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

it("projects a large manual hide beyond the last native dimension", () => {
  const count = 150_000;
  const shared: WorkbookSharedData = {
    strings: [""], styles: [null], dateSystem: "1900",
    sheets: [{ sheetId: "s1", name: "Data", rowCount: count + 1, columnCount: 4, tileIds: [] }],
    axisSizes: Array.from({ length: count }, (_, index) => ({
      sheetId: "s1", axis: "row", index, pixels: null, hidden: true, clock: 1, opId: { actor: "hide", seq: 1 },
    })),
  };
  const rows = projectWorkbookDisplayMetadata(shared, "preview", 1, "").workbook.sheets[0]!.rowDimensions;
  expect(rows[0]).toMatchObject({ from: 0, hidden: true });
  expect(rows.at(-1)).toMatchObject({ to: count - 1, hidden: true });
});

it("refreshes chart value formats without projecting drawing content on appearance changes", async () => {
  const { session } = await fixture();
  const project = vi.spyOn(drawings, "projectDrawingContent");
  try {
    await session.editDrawing("s2", { nodeId: "chart-node", chart: { title: "Edited" } });
    const before = await firstValue(session);
    project.mockClear();
    const cell = { row: 300, column: 1 };
    await session.formatRanges([{ sheetId: "s1", from: cell, to: cell }], {}, { numberFormatCode: "0.00000" });
    const formatted = await firstValue(session);
    expect(formatted.value).toEqual(before.value);
    expect(session.getStyles().workbook.numberFormats).toContainEqual({ formatId: formatted.numberFormatId, code: "0.00000" });
    await session.undo();
    expect(await firstValue(session)).toEqual(before);
    expect(project).not.toHaveBeenCalled();
  } finally { project.mockRestore(); await session.dispose(); }
});

it("keeps pixel sizing and print defaults out of the shared drawing projection", () => {
  const shared: WorkbookSharedData = {
    sheets: [{ sheetId: "s1", name: "Data", rowCount: 8, columnCount: 4, tileIds: [], metadata: {
      defaultColumnWidth: 8.43,
      rowDimensions: [{ from: 0, to: 2, autoHeight: true, cssClass: "native" }],
      columnDimensions: [{ from: 0, to: 2, width: 12, unit: "characters", cssClass: "native" }],
    } }],
    strings: [""], styles: [null], dateSystem: "1900", locale: "zh-CN", nativeMetadata: { activeSheetId: "deleted" },
    axisSizes: [
      { sheetId: "s1", axis: "row", index: 0, pixels: 42, clock: 1, opId: { actor: "size", seq: 1 } },
      { sheetId: "s1", axis: "row", index: 1, pixels: null, clock: 2, opId: { actor: "size", seq: 2 } },
      { sheetId: "s1", axis: "column", index: 1, pixels: 96, clock: 3, opId: { actor: "size", seq: 3 } },
      { sheetId: "s1", axis: "column", index: 0, pixels: 0, clock: 4, opId: { actor: "size", seq: 4 } },
      { sheetId: "s1", axis: "column", index: 2, pixels: null, clock: 5, opId: { actor: "size", seq: 5 } },
    ],
  };
  const { measurementColumnWidths } = new ColumnarWorkbookStore(shared);
  const css = ".xlsx-theme { color: black }";
  const display = projectWorkbookDisplayMetadata(shared, "preview", 5, css);
  const printed = projectWorkbookDisplayMetadata(shared, "preview", 5, css, { measurementColumnWidths });
  expect(display).toMatchObject({ documentId: "preview", revision: 5, locale: "zh-CN", themeCss: css });
  expect(display).not.toHaveProperty("manifest");
  expect(display).not.toHaveProperty("chunks");
  expect(display.workbook.themeCssClass).toBeUndefined();
  const screen = display.workbook.sheets[0]!;
  expect(screen.rowDimensions[0]).toMatchObject({ autoHeight: true, cssClass: "native" });
  expect(screen.rowDimensions[0]).not.toHaveProperty("heightPt");
  expect(screen.columnDimensions.map(run => run.width)).toEqual([12, 12, 12]);
  expect(printed.workbook).toMatchObject({ themeCssClass: "xlsx-theme", activeSheetId: "s1" });
  const sheet = printed.workbook.sheets[0]!;
  expect(sheet.rowDimensions).toMatchObject([
    { from: 0, to: 0, heightPt: 31.5, autoHeight: false, cssClass: "native" },
    { from: 1, to: 2, autoHeight: true, cssClass: "native" },
  ]);
  expect(sheet.columnDimensions).toMatchObject([
    { from: 0, to: 0, width: 12, hidden: true, cssClass: "native" },
    { from: 1, to: 1, width: Math.round(96 / 7 * 256) / 256, hidden: false, cssClass: "native" },
    { from: 2, to: 2, width: 12, cssClass: "native" },
  ]);
  expect(projectWorkbookDisplayMetadata(shared, "preview", 5, "", { measurementColumnWidths }).themeCss).toContain(".cell-default");
});

it("keeps filtered rows out of manual dimensions for both display and print", async () => {
  const { session } = await fixture(false, true, {
    metadata: { defaultColumnWidth: 8.43, rowDimensions: [{ from: 3, to: 3, autoHeight: true }],
      autoFilter: { range: { from: { row: 0, column: 0 }, to: { row: 4, column: 0 } }, columns: [] } },
    formulaIndex: [
      { sheetId: "s1", row: 300, column: 1, expression: "=SUBTOTAL(9,A2:A5)" },
      { sheetId: "s1", row: 300, column: 2, expression: "=SUBTOTAL(109,A2:A5)" },
    ],
    populate: engine => [10, 20, 30, 40].forEach((value, i) => engine.setCell("s1", i + 1, 0, { value })),
  });
  try {
    await session.setAxisHidden("s1", "row", [3], true);
    await session.filterRows("s1", 0, { operator: "gt", value: 20 });
    expect((await firstValue(session)).value).toEqual({ type: "number", value: 70 });
    expect((await session.getCell("s1", 300, 2)).value).toBe(40);
    await session.flush();
    const shared = session.getStyles().workbook;
    for (const print of [undefined, { measurementColumnWidths: session.store.measurementColumnWidths }]) {
      const sheet = projectWorkbookDisplayMetadata(shared, "preview", session.previewRevision, "", print).workbook.sheets[0]!;
      expect(sheet.autoFilter?.columns).toHaveLength(1);
      expect(sheet.rowDimensions).toEqual([{ from: 3, to: 3, autoHeight: true, hidden: true }]);
    }
  } finally { await session.dispose(); }
});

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

it("cancels active and queued chart reads in the real Worker without blocking viewport RPC", async () => {
  const initial = await fixture(false, true, { formulaIndex: [{ sheetId: "s1", row: 300, column: 1, expression: "=SUM(A601:A602)" }] }); await initial.session.dispose();
  const listeners = new Map<Function, (data: unknown) => void>();
  const worker = new Worker(`const {parentPort}=require('node:worker_threads');import(${JSON.stringify(new URL("../../../packages/core/dist/workbook/columnar/worker.js", import.meta.url).href)}).then(({createWorkbookSessionWorkerServer})=>createWorkbookSessionWorkerServer({postMessage:(m,t)=>parentPort.postMessage(m,t),addEventListener:(_,f)=>parentPort.on('message',data=>f({data})),removeEventListener:()=>{}}));`, { eval: true });
  const endpoint: KernelMessageEndpoint = { postMessage: (message, buffers) => worker.postMessage(message, buffers as ArrayBuffer[]), addEventListener(_, listener) { const fn = (data: unknown) => listener({ data }); listeners.set(listener, fn); worker.on("message", fn); }, removeEventListener(_, listener) { worker.off("message", listeners.get(listener)!); }, terminate: () => { void worker.terminate(); } };
  const session = createWorkbookKernelSession({ store: initial.store, actorId: "cancel-worker", clientOptions: { createWorker: () => endpoint } });
  let release!: () => void, started!: () => void;
  const gate = new Promise<void>(resolve => { release = resolve; }), begin = new Promise<void>(resolve => { started = resolve; }), original = initial.store.readChunk.bind(initial.store);
  const spy = vi.spyOn(initial.store, "readChunk").mockImplementation(async id => { if (id === "s1.t2.0") { started(); await gate; } return original(id); });
  try {
    await session.open();
    const controller = new AbortController(), queued = new AbortController(), request = { ...DEFAULT_CHART_READ_LIMITS, documentId: "preview", revision: 0, chartIds: ["chart"] };
    const reading = session.readChartData(request, controller.signal); const rejected = expect(reading).rejects.toThrow(/cancel/i); await begin;
    const second = session.readChartData(request, queued.signal); const queuedRejection = expect(second).rejects.toThrow(/cancel/i); queued.abort(); controller.abort();
    await rejected; await queuedRejection;
    let timer: ReturnType<typeof setTimeout> | undefined;
    try { expect((await Promise.race([session.querySheetAxisMetrics("s1"), new Promise<never>((_, reject) => { timer = setTimeout(() => reject(new Error("Cancelled chart still blocks the Worker")), 5000); })])).sheetId).toBe("s1"); }
    finally { clearTimeout(timer); }
    expect(session.canUndo).toBe(false); expect(spy.mock.calls.filter(([id]) => id === "s1.t2.0")).toHaveLength(1);
  } finally { release(); await session.dispose(); spy.mockRestore(); }
});

it.each(["row", "column"] as const)("preserves independent move/size flags and note anchors across unequal %s dimensions", async axis => {
  const marker = (index: number) => ({ row: index, column: index, offsetXPt: 3, offsetYPt: 4 });
  const flags = [[true, true], [true, false], [false, false], [false, true]] as const;
  const objects: WorkbookObject[] = flags.map(([moveWithCells, sizeWithCells], index) => ({ nodeId: "fixed-" + index, sheetId: "s1", kind: "text", locked: false, printable: true, anchor: { kind: "two-cell", from: marker(2), to: marker(5), moveWithCells, sizeWithCells } }));
  const annotation: Annotation = { annotationId: "note", documentId: "preview", baseRevision: 0, status: "open", instruction: "note", anchor: { kind: "cells", sheetId: "s1", ranges: [{ from: { row: 2, column: 2 }, to: { row: 2, column: 2 } }] } };
  const box = { anchor: objects[0]!.anchor, visible: true, printable: true, locked: false, lockText: false, defaultSize: false, disabled: false, autoFill: false, autoLine: false, autoScale: false, justifyLastLine: false };
  const { session, store } = await fixture(false, true, { native: { objects, charts: [], comments: [{ annotationId: "note", format: "classic", box }], annotations: [annotation] }, metadata: { defaultColumnWidth: 8.43, rowDimensions: [{ from: 0, to: 0, heightPt: 30 }, { from: 3, to: 3, heightPt: 45 }], columnDimensions: [{ from: 0, to: 0, width: 20, unit: "characters" }, { from: 3, to: 3, width: 30, unit: "characters" }] } });
  const project = (s: WorkbookKernelSession) => projectWorkbookDisplayMetadata(s.getStyles().workbook, "preview", s.previewRevision, "");
  const rects = async (s: WorkbookKernelSession) => Promise.all(project(s).workbook.objects!.map(async object => {
    if (object.anchor.kind !== "two-cell") throw new Error("Missing two-cell anchor");
    const [from, to] = await s.queryDrawingPositions("s1", [object.anchor.from, object.anchor.to]);
    const dimension = axis === "row" ? "top" : "left", offset = axis === "row" ? "offsetYPt" : "offsetXPt";
    const start = from![dimension] * .75 + object.anchor.from[offset]; return { start, size: to![dimension] * .75 + object.anchor.to[offset] - start };
  }));
  try {
    const source = JSON.stringify(session.getStyles().workbook.nativeMetadata), before = await rects(session), insert = axis === "row" ? session.insertRows.bind(session) : session.insertColumns.bind(session);
    await insert("s1", 0); const moved = await rects(session);
    flags.forEach(([move, size], i) => { if (!move) expect(moved[i]!.start).toBeCloseTo(before[i]!.start); else expect(moved[i]!.start).toBeGreaterThan(before[i]!.start); if (!size) expect(moved[i]!.size).toBeCloseTo(before[i]!.size); });
    await insert("s1", 4); const resized = await rects(session);
    flags.forEach(([, size], i) => { if (!size) expect(resized[i]!.size).toBeCloseTo(before[i]!.size); else expect(resized[i]!.size).toBeGreaterThan(moved[i]!.size); });
    const projected = project(session); expect(projected.annotations[0]!.anchor).toMatchObject({ ranges: [{ from: { [axis]: 3 } }] });
    expect(projected.workbook.comments![0]!).toMatchObject({ box: { anchor: { from: { [axis]: 3 }, to: { [axis]: 7 } } } });
    await session.undo(); await session.undo(); expect(await rects(session)).toEqual(before);
    await session.redo(); await session.redo(); expect(await rects(session)).toEqual(resized); expect(JSON.stringify(session.getStyles().workbook.nativeMetadata)).toBe(source);
    await session.flush(); const reopened = createWorkbookKernelSession({ store, actorId: "anchors-reopen", clientOptions: { inlineFallback: true } }); await reopened.open();
    try { expect(await rects(reopened)).toEqual(resized); } finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});

it.each(["insert", "delete"] as const)("keeps drawing source anchors unchanged after an unrelated row %s under a filter", async action => {
  const marker = (row: number) => ({ row, column: 2, offsetXPt: 0, offsetYPt: 0 });
  const flags = [[true, true], [true, false], [false, false], [false, true]] as const;
  const objects: WorkbookObject[] = flags.map(([moveWithCells, sizeWithCells], index) => ({ nodeId: "filtered-" + index, sheetId: "s1", kind: "text", locked: false, printable: true, anchor: { kind: "two-cell", from: marker(3), to: marker(5), moveWithCells, sizeWithCells } }));
  const { session, store } = await fixture(false, true, {
    native: { objects, charts: [] },
    metadata: { defaultColumnWidth: 8.43, autoFilter: { range: { from: { row: 0, column: 0 }, to: { row: 4, column: 0 } }, columns: [] } },
    populate: engine => [10, 20, 30, 40].forEach((value, i) => engine.setCell("s1", i + 1, 0, { value })),
  });
  const anchors = (s: WorkbookKernelSession) => projectWorkbookDisplayMetadata(s.getStyles().workbook, "preview", s.previewRevision, "").workbook.objects!.map(object => object.anchor);
  try {
    const before = anchors(session);
    await session.filterRows("s1", 0, { operator: "gt", value: 20 });
    expect((await session.queryDrawingPositions("s1", [marker(3)]))[0]!.top).toBe(20);
    if (action === "insert") await session.insertRows("s1", 10); else await session.deleteRows("s1", 10);
    expect(anchors(session)).toEqual(before);
    expect(session.getStyles().workbook.axisEdits!.at(-1)!.drawingOffsets).toBeUndefined();
    await session.undo(); expect(anchors(session)).toEqual(before);
    await session.redo(); expect(anchors(session)).toEqual(before);
    await session.flush();
    const reopened = createWorkbookKernelSession({ store, actorId: "filtered-reopen", clientOptions: { inlineFallback: true } }); await reopened.open();
    try { expect(anchors(reopened)).toEqual(before); await reopened.clearFilter("s1"); expect(anchors(reopened)).toEqual(before); }
    finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});

it.each([["SUM", 17], ["AVERAGE", 17 / 3]] as const)("evaluates sparse whole-column %s without charging implicit blanks", async (fn, expected) => {
  const { session, store } = await fixture(false, true, {
    formulaIndex: [{ sheetId: "s1", row: 300, column: 1, expression: `=${fn}(A:A)` }],
    populate: engine => { engine.setCell("s1", 600, 0, { value: 5 }); engine.setCell("s1", 601, 0, { value: 7 }); },
  });
  const spy = vi.spyOn(store, "readChunk");
  try {
    await expect(session.readChartData({ ...DEFAULT_CHART_READ_LIMITS, maxDependencyTiles: 1, documentId: "preview", revision: 0, chartIds: ["chart"] })).rejects.toThrow(/tile budget/);
    expect(spy).not.toHaveBeenCalled();
    expect((await firstValue(session)).value).toEqual({ type: "number", value: expected });
    expect(session.previewRevision).toBe(0); expect(session.canUndo).toBe(false);
  } finally { await session.dispose(); }
});

it.each(["SUBTOTAL(9,A2:A5)", "SUBTOTAL(109,A2:A5)"])("uses the current filter for chart formula %s through clear/Undo", async expression => {
  const { session } = await fixture(false, true, {
    formulaIndex: [{ sheetId: "s1", row: 300, column: 1, expression: "=" + expression }],
    metadata: { defaultColumnWidth: 8.43, autoFilter: { range: { from: { row: 0, column: 0 }, to: { row: 4, column: 0 } }, columns: [] } },
    populate: engine => [10, 20, 30, 40].forEach((value, i) => engine.setCell("s1", i + 1, 0, { value })),
  });
  try {
    expect((await firstValue(session)).value).toEqual({ type: "number", value: 100 });
    await session.filterRows("s1", 0, { operator: "gt", value: 20 });
    expect((await session.getCell("s1", 300, 1)).value).toBe(70);
    expect((await firstValue(session)).value).toEqual({ type: "number", value: 70 });
    await session.clearFilter("s1"); expect((await firstValue(session)).value).toEqual({ type: "number", value: 100 });
    await session.undo(); expect((await firstValue(session)).value).toEqual({ type: "number", value: 70 });
    await session.undo(); expect((await firstValue(session)).value).toEqual({ type: "number", value: 100 });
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
    const projected = projectWorkbookDisplayMetadata(session.getStyles().workbook, "preview", session.previewRevision, "").workbook.sheets[0]!;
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
