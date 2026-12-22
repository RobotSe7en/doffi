import { expect, it } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, InMemoryWorkbookChunkStore, decodeWorkbookTile, encodeWorkbookTile, adjustWorkbookDecimalCode, workbookFillSeedCount } from "../../../packages/core/src/workbook/columnar/index.js";
import { SourceStyleResolver } from "../../../packages/core/src/document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../../../packages/core/src/document/validation.js";
import type { WorkbookSharedData, WorkbookKernelSession } from "../../../packages/core/src/workbook/columnar/index.js";
import { decodeOpLogFrame, encodeOpLogFrame } from "../../../packages/core/src/chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
const range = (row: number, column: number, endRow = row, endColumn = column) => ({ sheetId: "s", from: { row, column }, to: { row: endRow, column: endColumn } });
async function fixture(extra: Partial<WorkbookSharedData> = {}) {
  const shared: WorkbookSharedData = { sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 1000, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }, { sheetId: "t", name: "Sheet2", rowCount: 1000, columnCount: 20, tileIds: [] }], styles: [null], strings: [""], dateSystem: "1900", numberFormats: [{ formatId: "num-0", builtinId: 0 }], ...extra }, engine = new ColumnarWorkbookStore(shared);
  engine.setCell("s", 0, 0, { value: 2 }); engine.setCell("s", 1, 0, { value: 4 }); engine.setCell("s", 2, 0, { value: 6 }); engine.setCell("s", 300, 0, { value: "cold" }); engine.setCell("s", 0, 1, { value: null, formula: "=A1*2" });
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "daily", kind: "workbook", outline: [], chunkIndex: Object.fromEntries([...engine.tiles].map(([id]) => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, strings: engine.strings.snapshot(), formulaIndex: [{ sheetId: "s", row: 0, column: 1, expression: "=A1*2" }] } as never } }, '.xlsx-theme{--office-theme-accent1:#4472c4}');
  for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  const session = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await session.open(); return { store, session };
}
async function css(session: WorkbookKernelSession, row: number, column: number) { const cell = await session.getCell("s", row, column), { workbook, themeCss } = session.getStyles(), entry = workbook.styles[cell.styleId ?? 0] as { cssClass?: string; css?: string } | null, resolver = new SourceStyleResolver([themeCss], DEFAULT_DOCUMENT_READ_LIMITS); return resolver.get({ tag: "td", attrs: { class: entry?.cssClass ?? "", style: entry?.css ?? "" }, parent: { tag: "section", attrs: { class: "xlsx-theme" }, parent: undefined } }); }
it("registers and applies appearance plus number formats in one atomic batch and survives undo, redo and reopen", async () => {
  const { session: s, store } = await fixture();
  await s.formatRanges([range(0, 0, 1, 0)], { color: "#123456", "background-color": "#abcdef", "font-family": '"New Face"', "font-size": "10.5pt", "--office-font-underline": "doubleAccounting", "--office-font-strike": "true" }, { numberFormatCode: '¥#,##0.00;[Red]-¥#,##0.00' });
  const painted = await css(s, 0, 0); expect(painted["--office-cell-foreground-color"]).toBe("#123456"); expect(painted["--office-cell-foreground-tint"]).toBe("0"); expect(painted["--office-cell-fill-kind"]).toBe("solid"); for (const role of ["ascii", "h-ansi", "east-asia", "complex-script"]) expect(painted["--office-font-" + role]).toBe('"New Face"');
  expect((await s.getCell("s", 0, 0)).styleId).toBe((await s.getCell("s", 1, 0)).styleId); await s.undo(); expect((await s.getCell("s", 0, 0)).value).toBe(2); expect((await s.getCell("s", 0, 0)).styleId).toBeUndefined(); expect(s.canUndo).toBe(false); await s.redo(); await s.flush(); await s.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } }); await next.open(); expect((await css(next, 0, 0))["--office-font-strike"]).toBe("true"); expect((await next.getCell("s", 300, 0)).value).toBe("cold"); await next.dispose();
});
it.each([false, true])("replays retired styles only when superseded on the same cold cell and preserves redo (packed %s)", async packed => {
  const { session, store } = await fixture();
  const reopen = async () => {
    const next = createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
    await next.open();
    return next;
  };
  await session.formatRanges([packed ? range(300, 0, 363, 15) : range(300, 0)], {}, { numberFormatCode: "0.000" });
  const formatted = await session.getCell("s", 300, 0);
  expect(formatted.styleId).toBeGreaterThan(0);
  await session.flush();
  await session.undo();
  await session.flush();
  const log = decodeOpLogFrame((await store.readChunk("s.t1.0")).opLog!);
  expect(session.getManifest().versionVector.human).toBe(4);
  expect(session.getManifest().allocationHighWater!.actors.human).toBe(4);
  expect(log.some(op => op.payload.kind === "map-set" && op.payload.key === "cells")).toBe(packed);
  const restored = await reopen();
  expect((await restored.getCell("s", 300, 0)).styleId).toBeUndefined();
  if (packed) expect((await restored.getCell("s", 363, 15)).styleId ?? 0).toBe(0);
  expect(restored.getStyles().workbook.styles).toEqual([null]);
  await restored.dispose();

  // Simulate a truncated log. Never publish the tile if the retired style wins.
  const read = store.readChunk.bind(store);
  store.readChunk = async id => {
    const chunk = await read(id);
    if (id !== "s.t1.0") return chunk;
    const ops = decodeOpLogFrame(chunk.opLog!);
    return { ...chunk, opLog: encodeOpLogFrame(ops.slice(0, -1)) };
  };
  const damaged = await reopen();
  await expect(damaged.getCell("s", 300, 0)).rejects.toThrow("Unknown style ID");
  expect(damaged.store.tiles.has("s.t1.0")).toBe(false);
  await damaged.dispose();
  store.readChunk = read;
  await session.redo();
  await session.flush();
  await session.dispose();
  const redone = await reopen();
  expect(await redone.getCell("s", 300, 0)).toEqual(formatted);
  if (packed) expect((await redone.getCell("s", 363, 15)).styleId).toBe(formatted.styleId);
  await redone.dispose();
});
it("reopens a compacted format followed by undo without allowing a stale or missing compensation", async () => {
  const { session, store } = await fixture();
  const id = "s.t1.0";
  await session.formatRanges([range(300, 0)], {}, { numberFormatCode: "0.000" });
  await session.flush();
  const tile = session.store.tiles.get(id)!;
  const stamp = tile.clocks.get(300 - 256)!;
  await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), stamp.clock);
  await session.undo();
  await session.flush();
  const pools = { strings: session.store.strings.size, styles: session.store.styles.size };
  await session.dispose();
  const read = store.readChunk.bind(store);
  const data = await read(id);
  // A standalone snapshot cannot borrow the session's compensation proof.
  expect(() => decodeWorkbookTile(data.snapshot!, pools)).toThrow("Invalid tile plane value");
  const compensation = decodeOpLogFrame(data.opLog!);
  expect(compensation).toHaveLength(1);
  for (const ops of [compensation, [], [{ ...compensation[0]!, clock: stamp.clock, opId: { actor: stamp.actor, seq: stamp.seq } }]]) {
    store.readChunk = async key => key === id ? { ...data, opLog: encodeOpLogFrame(ops) } : read(key);
    const next = createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
    await next.open();
    if (ops === compensation) expect(await next.getCell("s", 300, 0)).toEqual({ value: "cold" });
    else {
      await expect(next.getCell("s", 300, 0)).rejects.toThrow();
      expect(next.store.tiles.has(id)).toBe(false);
    }
    await next.dispose();
  }
});
it("blocks local format undo when a remote cell still uses the new style", async () => {
  const { session } = await fixture();
  await session.formatRanges([range(0, 0)], { color: "#123456" });
  const styleId = (await session.getCell("s", 0, 0)).styleId!;
  await session.applyRemoteOps([{ opId: { actor: "peer", seq: 1 }, clock: 100, chunkId: "s.t1.0", branchId: "main", actorKind: "human",
    payload: { kind: "map-set", nodeId: "300.0", key: "cell", value: { sheetId: "s", row: 300, column: 0, cell: { value: "peer", styleId } } } }]);
  await expect(session.undo()).rejects.toMatchObject({ code: "RevisionConflict" });
  expect(session.canUndo).toBe(true);
  for (const row of [0, 300]) expect((await css(session, row, 0)).color).toBe("#123456");
  await session.dispose();
});
it("rejects oversized formatting and invalid native values without allocating styles or history", async () => {
  const { session: s } = await fixture(), before = s.getStyles().workbook;
  await expect(s.formatRanges([range(0, 0, 102, 9)], { color: "#f00" })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  for (const patch of [{ "font-size": "409.5pt" }, { "--office-cell-text-rotation": "181" }, { "--office-cell-wrap": "yes" }, { "background-color": "url(https://example.test)" }]) { try { await s.formatRanges([range(0, 0)], patch); throw new Error("must reject"); } catch (error) { expect(error).not.toHaveProperty("message", "must reject"); } }
  expect(s.getStyles().workbook).toBe(before); expect(s.canUndo).toBe(false); await s.dispose();
});
it("propagates named styles by all six binding flags while local overrides remain local", async () => {
  const { session: s } = await fixture(); const apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true };
  await s.defineNamedCellStyle({ styleId: "named", cssClass: "named", numberFormatId: "num-0", apply }, { color: "#111111", "background-color": "#eeeeee", "--office-cell-horizontal": "left", "--office-cell-border-bottom-kind": "thin" }, { name: { name: "My Style", styleId: "named", hidden: false, customBuiltin: false } });
  await s.applyNamedCellStyle([range(0, 0, 2, 0)], "named"); await s.formatRanges([range(1, 0)], { color: "#ff0000" }); await s.formatRanges([range(2, 0)], { "background-color": "#0000ff", "--office-cell-horizontal": "right", "--office-cell-border-bottom-kind": "double" }, { numberFormatCode: "0.0" });
  await s.defineNamedCellStyle({ styleId: "named", cssClass: "named", numberFormatId: "num-0", apply }, { color: "#00ff00", "background-color": "#ffff00", "--office-cell-horizontal": "center", "--office-cell-border-bottom-kind": "thick" });
  expect((await css(s, 0, 0)).color).toBe("#00ff00"); expect((await css(s, 1, 0)).color).toBe("#ff0000"); expect((await css(s, 1, 0))["--office-cell-fill-color"]).toBe("#ffff00"); expect((await css(s, 2, 0))["--office-cell-fill-color"]).toBe("#0000ff"); expect((await css(s, 2, 0))["--office-cell-horizontal"]).toBe("right"); expect((await css(s, 2, 0))["--office-cell-border-bottom-kind"]).toBe("double");
  await s.undo(); expect((await css(s, 0, 0)).color).toBe("#111111"); await s.redo(); await s.removeNamedCellStyleName("My Style"); expect(s.getStyles().workbook.cellStyles!.names).toHaveLength(0); await s.undo(); expect(s.getStyles().workbook.cellStyles!.names[0]!.name).toBe("My Style"); await s.dispose();
});
it("rejects concurrent new-style index collisions atomically in both arrival orders and preserves cold bases", async () => {
  const a = await fixture(), b = await fixture(), framesA: Uint8Array[] = [], framesB: Uint8Array[] = [];
  const transport = (frames: Uint8Array[]) => ({ connect: async () => {}, disconnect() {}, sendSyncFrame: (frame: Uint8Array) => frames.push(frame), sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} });
  await a.session.dispose(); await b.session.dispose(); const left = createWorkbookKernelSession({ actorId: "a", store: a.store, clientOptions: { inlineFallback: true }, transport: transport(framesA) }), right = createWorkbookKernelSession({ actorId: "b", store: b.store, clientOptions: { inlineFallback: true }, transport: transport(framesB) }); await left.open(); await right.open(); await left.formatRanges([range(0, 0)], { color: "#112233" }); await right.formatRanges([range(1, 0)], { color: "#445566" });
  const ops = (frames: Uint8Array[]) => frames.flatMap(frame => { const message = decodeSyncFrame(frame); return message.kind === "opBatch" ? [...message.operations] : []; });
  for (const [receiver, incoming] of [[left, ops(framesB)], [right, ops(framesA)]] as const) { const before = receiver.getStyles().workbook; await expect(receiver.applyRemoteOps(incoming)).rejects.toMatchObject({ code: "RevisionConflict" }); await expect(receiver.applyRemoteOps([...incoming].reverse())).rejects.toMatchObject({ code: "RevisionConflict" }); expect(receiver.getStyles().workbook).toBe(before); expect((await receiver.getCell("s", 300, 0)).value).toBe("cold"); }
  expect((await css(left, 0, 0)).color).toBe("#112233"); expect((await right.getCell("s", 0, 0)).styleId).toBeUndefined(); await left.dispose(); await right.dispose();
});
it("retains independent row/column visibility, sizes and automatic-height measurement widths through undo and reopen", async () => {
  const { session: s, store } = await fixture(); await s.setAxisSizes("s", "column", [2], 123); await s.setAxisSizes("s", "row", [2], 33); await s.setAxisHidden("s", "column", [2], true); expect((await s.queryAxisPosition("s", 2, 2)).width).toBe(0); expect(s.store.measurementColumnWidths.get("s")!.get(2)).toBe(123); await s.setAxisHidden("s", "row", [2], true); expect((await s.queryAxisPosition("s", 2, 2)).height).toBe(0); await s.undo(); expect((await s.queryAxisPosition("s", 2, 2)).height).toBe(33); await s.setAxisHidden("s", "column", [2], false); expect((await s.queryAxisPosition("s", 2, 2)).width).toBe(123); await s.flush(); await s.dispose(); const next = createWorkbookKernelSession({ actorId: "next", store, clientOptions: { inlineFallback: true } }); await next.open(); expect((await next.queryAxisPosition("s", 2, 2))).toMatchObject({ width: 123, height: 33 }); await next.dispose();
});
it("moves, copies cold source cells and manages visibility with one-step history and the last-visible guard", async () => {
  const { session: s, store } = await fixture(); const copied = await s.copySheet("s", "Copy", { beforeSheetId: "s" }); expect((await s.getCell(copied, 300, 0)).value).toBe("cold"); expect(s.getStyles().workbook.sheets[0]!.sheetId).toBe(copied); await s.undo(); expect(s.getStyles().workbook.sheets.some(sheet => sheet.sheetId === copied)).toBe(false); await s.redo(); await s.moveSheet(copied); expect(s.getStyles().workbook.sheets[2]!.sheetId).toBe(copied); await s.setSheetVisibility(copied, "veryHidden"); await s.setSheetVisibility("t", "hidden"); await expect(s.setSheetVisibility("s", "hidden")).rejects.toThrow(); await s.flush(); await s.dispose(); const next = createWorkbookKernelSession({ actorId: "next", store, clientOptions: { inlineFallback: true } }); await next.open(); expect((await next.getCell(copied, 300, 0)).value).toBe("cold"); expect((next.getStyles().workbook.sheets[2]!.metadata as any).visibility).toBe("veryHidden"); await next.dispose();
});
it("rejects covered merge content by default and clears/recalculates only with explicit authorization, in one undo", async () => {
  const { session: s } = await fixture(); await expect(s.mergeCells(range(0, 0, 1, 0))).rejects.toMatchObject({ details: [expect.objectContaining({ code: "merge-covered-content" })] }); expect(s.canUndo).toBe(false); await s.mergeCells(range(0, 0, 1, 0), { coveredContent: "clear" }); expect((await s.getCell("s", 1, 0)).value).toBeNull(); await s.undo(); expect((await s.getCell("s", 1, 0)).value).toBe(4); expect(s.canUndo).toBe(false); await s.dispose();
});
it("recalculates copied formulas without carrying the seed's cached error", async () => {
  const { session } = await fixture();
  try {
    await session.setCell("s", 0, 0, { value: "中文" });
    expect(await session.getCell("s", 0, 1)).toMatchObject({ error: true, value: "#VALUE!" });
    await session.fillRange("s", range(0, 1), range(0, 1, 2, 1), { mode: "copy", axis: "row", format: "source" });
    expect(await session.getCell("s", 1, 1)).toMatchObject({ formula: "=(A2*2)", value: 8 });
    expect(await session.getCell("s", 2, 1)).toMatchObject({ formula: "=(A3*2)", value: 12 });
    expect((await session.getCell("s", 0, 1)).error).toBe(true);
    await session.undo();
    expect((await session.getCell("s", 1, 1)).value).toBeNull();
  } finally {
    await session.dispose();
  }
});
it("fills four directions with immutable seeds, rewrites formulas, preserves modes and clears with recalculation", async () => {
  const { session: s } = await fixture();
  await s.fillRange("s", range(0, 0, 1, 0), range(0, 0, 4, 0), { mode: "series", axis: "row", format: "source" }); expect((await s.getCell("s", 4, 0)).value).toBe(10); await s.undo(); expect((await s.getCell("s", 4, 0)).value).toBeNull();
  await s.fillRange("s", range(1, 0, 2, 0), range(0, 0, 2, 0), { mode: "series", axis: "row", format: "preserve" }); expect((await s.getCell("s", 0, 0)).value).toBe(2);
  await s.fillRange("s", range(0, 1), range(0, 1, 0, 3), { mode: "copy", axis: "column", format: "source" }); expect((await s.getCell("s", 0, 3)).formula).toBe("=(C1*2)");
  await s.setCell("s", 5, 3, { value: 12 }); await s.fillRange("s", range(5, 3), range(5, 0, 5, 3), { mode: "copy", axis: "column", format: "source" }); expect((await s.getCell("s", 5, 0)).value).toBe(12);
  await s.formatRanges([range(6, 0)], { color: "#334455" }); await s.setCell("s", 7, 0, { value: 99 }); await s.fillRange("s", range(6, 0), range(6, 0, 7, 0), { mode: "copy", axis: "row", format: "formatsOnly" }); expect((await s.getCell("s", 7, 0)).value).toBe(99); expect((await css(s, 7, 0)).color).toBe("#334455");
  await s.clearRanges([range(0, 0)], "contents"); expect((await s.getCell("s", 0, 1)).value).toBe(0); await s.undo(); expect((await s.getCell("s", 0, 1)).value).toBe(4); await s.clearRanges([range(7, 0)], "formats"); expect((await s.getCell("s", 7, 0)).value).toBe(99); expect((await s.getCell("s", 7, 0)).styleId ?? 0).toBe(0); await s.dispose();
});
it("rejects nonarithmetic series, partial merges and cancelled fill before writing, and uses merged logical seeds", async () => {
  const { session: s } = await fixture(); await s.setCell("s", 2, 0, { value: 8 }); const before = s.previewRevision; await expect(s.fillRange("s", range(0, 0, 2, 0), range(0, 0, 5, 0), { mode: "series", axis: "row", format: "source" })).rejects.toThrow("等差"); expect(s.previewRevision).toBe(before);
  const controller = new AbortController(); controller.abort(); await expect(s.fillRange("s", range(0, 0), range(0, 0, 999, 19), { mode: "copy", axis: "row", format: "source" }, controller.signal)).rejects.toMatchObject({ code: "OperationCancelled" });
  await s.mergeCells(range(4, 0, 4, 1)); await s.setCell("s", 4, 0, { value: 10 }); expect(workbookFillSeedCount(range(4, 0, 6, 1), [{ from: { row: 4, column: 0 }, to: { row: 4, column: 1 } }], "row")).toBe(1); await s.fillRange("s", range(4, 0, 4, 1), range(4, 0, 6, 1), { mode: "series", axis: "row", format: "source" }); expect((await s.getCell("s", 6, 0)).value).toBe(12); expect((s.getStyles().workbook.sheets[0]!.metadata as any).merges).toHaveLength(3); await expect(s.fillRange("s", range(4, 0), range(4, 0, 6, 0), { mode: "copy", axis: "row", format: "source" })).rejects.toThrow("合并"); await s.dispose();
});
it("preserves punctuation, percentages, currency and negative sections when adjusting decimal places", () => { expect(adjustWorkbookDecimalCode('¥#,##0.00;[Red]-¥#,##0.00;"zero"', 1)).toBe('¥#,##0.000;[Red]-¥#,##0.000;"zero"'); expect(adjustWorkbookDecimalCode("0.0%", -1)).toBe("0%"); expect(adjustWorkbookDecimalCode("General", 1)).toBe("0.0"); expect(adjustWorkbookDecimalCode("0.00E+00", -1)).toBe("0.0E+00"); });
it("retains separate compensation identities for cells sharing a packed batch clock", async () => {
  const { session: s } = await fixture(); await s.setCell("s", 0, 0, { value: 11 }); await s.setCell("s", 1, 0, { value: 22 }); await s.clearRanges([range(0, 0, 99, 19)], "contents"); await s.undo(); expect((await s.getCell("s", 0, 0)).value).toBe(11); expect((await s.getCell("s", 1, 0)).value).toBe(22); await s.undo(); expect((await s.getCell("s", 1, 0)).value).toBe(4); await s.undo(); expect((await s.getCell("s", 0, 0)).value).toBe(2); await s.redo(); await s.redo(); await s.redo(); expect((await s.getCell("s", 0, 0)).value).toBeNull(); await s.dispose();
});
it("copies and clears the full 10000×20 actual-data target with packed tile operations, one-step history and saved reopen", async () => {
  const shared: WorkbookSharedData = { sheets: [{ sheetId: "s", name: "Capacity", rowCount: 10000, columnCount: 20, tileIds: [] }], styles: [null], strings: [""], dateSystem: "1900" }, engine = new ColumnarWorkbookStore(shared);
  for (let row = 0; row < 10000; row++) for (let column = 0; column < 20; column++) engine.setCell("s", row, column, { value: row * 20 + column });
  const ids = [...engine.tiles.keys()], store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "daily-capacity", kind: "workbook", outline: [], chunkIndex: Object.fromEntries(ids.map(id => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} }); await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...shared.sheets[0]!, tileIds: ids }] } as never } }, ""); for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  const s = createWorkbookKernelSession({ actorId: "capacity", store, clientOptions: { inlineFallback: true } }); await s.open(); const copied = await s.copySheet("s", "Full copy"); expect((await s.getCell(copied, 9999, 19)).value).toBe(199999); await s.undo(); expect(s.canUndo).toBe(false); await s.redo(); await s.flush(); await s.dispose();
  const next = createWorkbookKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } }); await next.open(); expect((await next.getCell(copied, 9999, 19)).value).toBe(199999); await next.clearRanges([{ sheetId: copied, from: { row: 0, column: 0 }, to: { row: 9999, column: 19 } }], "contents"); expect((await next.getCell(copied, 9999, 19)).value).toBeNull(); await next.undo(); expect((await next.getCell(copied, 9999, 19)).value).toBe(199999); expect(next.canUndo).toBe(false); await next.dispose();
}, 120000);
it("retains the V1 250000-cell fill budget without changing public setCells or codec budgets", async () => {
  const { store, session: original } = await fixture(); await original.dispose(); const styles = await store.readStyles(), data = styles.tokens.workbook!.data as unknown as WorkbookSharedData; await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...data, sheets: data.sheets.map(sheet => sheet.sheetId === "s" ? { ...sheet, rowCount: 12500 } : sheet) } as never } }, styles.themeCss);
  const s = createWorkbookKernelSession({ actorId: "fill-capacity", store, clientOptions: { inlineFallback: true } }); await s.open(); await s.fillRange("s", range(0, 0), range(0, 0, 12499, 19), { mode: "copy", axis: "row", format: "source" }); expect((await s.getCell("s", 12499, 19)).value).toBe(2); await s.undo(); expect((await s.getCell("s", 12499, 19)).value).toBeNull(); expect(s.canUndo).toBe(false); await s.dispose();
}, 120000);
it("requires explicit copy-name conflict resolution and gives copied local names independent identities", async () => {
  const { session: s } = await fixture({ definedNames: [{ nameId: "global", name: "Seed", expression: "=Sheet1!A1", origin: { row: 0, column: 0 } }, { nameId: "local", name: "Seed", expression: "=A2", sheetId: "s", origin: { row: 0, column: 0 } }] }); const before = s.previewRevision;
  await expect(s.copySheet("s", "Copy")).rejects.toMatchObject({ code: "InvalidOperation", details: [{ code: "copy-name-conflict", path: ["global"], message: "Seed" }] }); expect(s.previewRevision).toBe(before); const id = await s.copySheet("s", "Copy", { nameConflicts: [{ nameId: "global", name: "NewSeed" }] }); const names = s.getStyles().workbook.definedNames as unknown as { nameId: string; name: string; sheetId?: string; expression: string }[]; expect(names.filter(name => name.sheetId === id).map(name => name.name).sort()).toEqual(["NewSeed", "Seed"]); expect(new Set(names.map(name => name.nameId)).size).toBe(4); await s.undo(); expect((s.getStyles().workbook.definedNames as unknown as any[]).length).toBe(2); await s.dispose();
});
it("inherits inserted row/column formats from before/after or clears them, preserving one-step history", async () => {
  const { session: s } = await fixture(); await s.formatRanges([range(0, 0)], { color: "#123456" }); await s.formatRanges([range(1, 0)], { color: "#654321" });
  for (const source of ["before", "after", "none"] as const) { await s.insertRows("s", 1, 1, { formatSource: source }); const inserted = await css(s, 1, 0); if (source !== "none") expect(inserted.color).toBe(source === "before" ? "#123456" : "#654321"); else expect((await s.getCell("s", 1, 0)).styleId ?? 0).toBe(0); await s.undo(); expect((await s.getCell("s", 1, 0)).value).toBe(4); }
  await s.formatRanges([range(0, 1)], { color: "#abcdef" }); await s.insertColumns("s", 1, 1, { formatSource: "after" }); expect((await css(s, 0, 1)).color).toBe("#abcdef"); await s.undo(); await s.dispose();
});
it("merges and centers once without a second formatting undo and keeps underline/strike toggles independent", async () => {
  const { session: s } = await fixture(); await s.mergeCells(range(4, 0, 4, 1), { center: true }); expect((await css(s, 4, 0))["--office-cell-horizontal"]).toBe("center"); await s.undo(); expect(s.canUndo).toBe(false); expect((s.getStyles().workbook.sheets[0]!.metadata as any)?.merges ?? []).toHaveLength(0); await s.formatRanges([range(0, 0)], { "text-decoration-line": "underline line-through" }); await s.formatRanges([range(0, 0)], { "--office-font-strike": "false" }); expect((await css(s, 0, 0))["text-decoration-line"]).toBe("underline"); expect((await css(s, 0, 0))["--office-font-underline"]).toBe("single"); await s.dispose();
});
it("reuses canonical existing appearance records and paints outside borders only on the selected perimeter", async () => {
  const { session: s } = await fixture(); await s.formatRanges([range(4, 0)], { color: "#123456" }); const id = (await s.getCell("s", 4, 0)).styleId, count = s.getStyles().workbook.styles.length; await s.formatRanges([range(4, 0)], { color: "#123456" }); expect((await s.getCell("s", 4, 0)).styleId).toBe(id); expect(s.getStyles().workbook.styles).toHaveLength(count);
  await s.formatRanges([range(10, 0, 12, 2)], {}, { borderPreset: "outside" }); expect((await css(s, 10, 0))["--office-cell-border-top-kind"]).toBe("thin"); expect((await css(s, 11, 1))["--office-cell-border-top-kind"]).not.toBe("thin"); expect((await css(s, 11, 0))["--office-cell-border-right-kind"]).not.toBe("thin"); expect((await css(s, 12, 2))["--office-cell-border-bottom-kind"]).toBe("thin"); await s.undo(); expect((await s.getCell("s", 10, 0)).styleId ?? 0).toBe(0); await s.dispose();
});
it("preflights malformed packed operations before committing any earlier valid cell in the same remote batch", async () => {
  const { session: s } = await fixture(), before = s.previewRevision;
  await expect(s.applyRemoteOps([{ opId: { actor: "remote", seq: 1 }, clock: 100, chunkId: "s.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s", row: 0, column: 0, cell: { value: 99 } } } }, { opId: { actor: "remote", seq: 2 }, clock: 101, chunkId: "s.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "workbook-cells", key: "cells", value: { sheetId: "s", cells: [[0, 1, 0, null, false], [0, 2, 0, null, false]] } } }])).rejects.toThrow(); expect(s.previewRevision).toBe(before); expect((await s.getCell("s", 0, 0)).value).toBe(2); await s.dispose();
});
it("rejects concurrent numeric-only style allocations and a winning shorter remote catalog without changing cells or cold style references", async () => {
  for (const shorter of [false, true]) {
    const a = await fixture(), b = await fixture(), leftFrames: Uint8Array[] = [], rightFrames: Uint8Array[] = [];
    const transport = (frames: Uint8Array[]) => ({ connect: async () => {}, disconnect() {}, sendSyncFrame: (frame: Uint8Array) => frames.push(frame), sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} });
    await a.session.dispose(); await b.session.dispose(); const left = createWorkbookKernelSession({ actorId: "a", store: a.store, clientOptions: { inlineFallback: true }, transport: transport(leftFrames) }), right = createWorkbookKernelSession({ actorId: "z", store: b.store, clientOptions: { inlineFallback: true }, transport: transport(rightFrames) }); await left.open(); await right.open();
    await left.formatRanges([range(300, 0)], {}, { numberFormatCode: "0.0" });
    if (shorter) { for (let n = 0; n < 3; n++) await right.setCell("s", 4, 0, { value: n }); await right.moveSheet("s"); }
    else await right.formatRanges([range(1, 0)], {}, { numberFormatCode: "0.000" });
    const operations = rightFrames.flatMap(frame => { const message = decodeSyncFrame(frame); return message.kind === "opBatch" ? [...message.operations] : []; }), before = left.getStyles();
    await expect(left.applyRemoteOps(operations)).rejects.toMatchObject({ code: "RevisionConflict" }); expect(left.getStyles().workbook).toBe(before.workbook); expect((await left.getCell("s", 300, 0)).value).toBe("cold"); expect((await left.getCell("s", 300, 0)).styleId).toBe(1); expect((await left.getCell("s", 4, 0)).value).toBeNull(); await left.dispose(); await right.dispose();
  }
});
it("records named-style number/alignment overrides made by decimals and merge-center while other groups keep following", async () => {
  const { session: s } = await fixture(), apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true }, definition = { styleId: "bound", cssClass: "bound", numberFormatId: "num-0", apply };
  await s.defineNamedCellStyle(definition, { color: "#112233", "--office-cell-horizontal": "left" }); await s.applyNamedCellStyle([range(0, 0, 1, 0)], "bound"); await s.adjustDecimals([range(0, 0)], 1); await s.mergeCells(range(1, 0, 1, 1), { center: true });
  await s.defineNamedCellStyle(definition, { color: "#445566", "--office-cell-horizontal": "right" }, { numberFormatCode: "0.000" });
  const first = await s.getCell("s", 0, 0), second = await s.getCell("s", 1, 0), shared = s.getStyles().workbook, record = shared.styles[first.styleId!] as { numberFormatId: string }, format = (shared.numberFormats as unknown as { formatId: string; code?: string }[]).find(format => format.formatId === record.numberFormatId);
  expect(format?.code).toBe("0.0"); expect((await css(s, 0, 0))["--office-cell-horizontal"]).toBe("right"); expect((await css(s, 1, 0))["--office-cell-horizontal"]).toBe("center"); for (const row of [0, 1]) expect((await css(s, row, 0)).color).toBe("#445566");
  const binding = (id: number) => shared.cellStyles!.bindings.find(binding => binding.cssClass === (shared.styles[id] as { cssClass: string }).cssClass)!; expect(binding(first.styleId!).apply.numberFormat).toBe(true); expect(binding(second.styleId!).apply.alignment).toBe(true); await s.dispose();
});
it("renames an existing named alias atomically and reuses a named local format when an identical patch is repeated", async () => {
  const { session: s } = await fixture(), apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true }, definition = { styleId: "named", cssClass: "named", numberFormatId: "num-0", apply };
  await s.defineNamedCellStyle(definition, { color: "#112233" }, { name: { name: "Original", styleId: "named", hidden: false, customBuiltin: false } }); await s.applyNamedCellStyle([range(0, 0)], "named"); await s.formatRanges([range(0, 0)], { "font-weight": "bold" }); const first = (await s.getCell("s", 0, 0)).styleId, count = s.getStyles().workbook.styles.length; await s.formatRanges([range(0, 0)], { "font-weight": "bold" }); expect((await s.getCell("s", 0, 0)).styleId).toBe(first); expect(s.getStyles().workbook.styles).toHaveLength(count);
  await s.defineNamedCellStyle(definition, {}, { previousName: "Original", name: { name: "Renamed", styleId: "named", hidden: false, customBuiltin: false } }); expect(s.getStyles().workbook.cellStyles!.names.map(name => name.name)).toEqual(["Renamed"]); await s.undo(); expect(s.getStyles().workbook.cellStyles!.names.map(name => name.name)).toEqual(["Original"]); await s.dispose();
});
it("compensates named-style numeric propagation to sheet, row and column defaults without mutating the retained baseline", async () => {
  const apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true }, inherited = { font: false, fill: false, border: false, alignment: false, numberFormat: false, protection: false }, definition = { styleId: "named", cssClass: "named", numberFormatId: "num-0", apply };
  const { session: s } = await fixture({ sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 1000, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"], metadata: { defaultRowHeightPt: 15, defaultColumnWidth: 8.43, defaultCssClass: "named", defaultNumberFormatId: "num-0", rowDimensions: [{ from: 2, to: 3, cssClass: "row-bound", numberFormatId: "num-0" }], columnDimensions: [{ from: 1, to: 1, unit: "characters", width: 8.43, cssClass: "column-bound", numberFormatId: "num-0" }] } }, { sheetId: "t", name: "Sheet2", rowCount: 1000, columnCount: 20, tileIds: [] }], cellStyles: { definitions: [definition], names: [], bindings: [{ cssClass: "row-bound", styleId: "named", apply: inherited }, { cssClass: "column-bound", styleId: "named", apply: inherited }] } });
  const before = JSON.parse(JSON.stringify(s.getStyles().workbook.sheets[0]!.metadata)); await s.defineNamedCellStyle(definition, {}, { numberFormatCode: "0.00" }); const after = s.getStyles().workbook.sheets[0]!.metadata as any; expect(after.defaultNumberFormatId).not.toBe("num-0"); expect(after.rowDimensions[0].numberFormatId).toBe(after.defaultNumberFormatId); expect(after.columnDimensions[0].numberFormatId).toBe(after.defaultNumberFormatId); await s.undo(); expect(s.getStyles().workbook.sheets[0]!.metadata).toEqual(before); await s.redo(); expect((s.getStyles().workbook.sheets[0]!.metadata as any).rowDimensions[0].numberFormatId).toBe(after.defaultNumberFormatId); await s.dispose();
});
it("syncs a serialized new-style transaction and its compensating undo/redo while rejecting removal of indexes independently reused by a peer", async () => {
  const a = await fixture(), b = await fixture(), frames: Uint8Array[] = [], transport = { connect: async () => {}, disconnect() {}, sendSyncFrame: (frame: Uint8Array) => frames.push(frame), sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} }; await a.session.dispose(); const left = createWorkbookKernelSession({ actorId: "a", store: a.store, clientOptions: { inlineFallback: true }, transport }), right = b.session; await left.open();
  const sync = async () => { for (const frame of frames.splice(0)) { const message = decodeSyncFrame(frame); if (message.kind === "opBatch") await right.applyRemoteOps(message.operations); } };
  await left.formatRanges([range(300, 0)], { color: "#123456" }); await sync(); expect((await css(right, 300, 0)).color).toBe("#123456"); await left.undo(); await sync(); expect((await right.getCell("s", 300, 0)).styleId).toBeUndefined(); await left.redo(); await sync(); expect((await css(right, 300, 0)).color).toBe("#123456"); const formatId = (await right.getCell("s", 300, 0)).styleId; await right.setCell("s", 4, 0, { value: "peer", styleId: formatId! }); await left.undo(); await expect(sync()).rejects.toMatchObject({ code: "RevisionConflict" }); expect((await css(right, 4, 0)).color).toBe("#123456"); await left.dispose(); await right.dispose();
});
it("hides and restores all 10000 actual-data rows without applying the formatting-only 1024-cell limit to visibility", async () => {
  const { session: s } = await fixture({ sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 10000, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }, { sheetId: "t", name: "Sheet2", rowCount: 1000, columnCount: 20, tileIds: [] }] }), indices = Array.from({ length: 10000 }, (_, index) => index);
  await s.setAxisHidden("s", "row", indices, true); expect((await s.queryAxisPosition("s", 9999, 0)).height).toBe(0); await s.undo(); expect((await s.queryAxisPosition("s", 9999, 0)).height).toBe(20); await s.redo(); await s.setAxisHidden("s", "row", indices, false); expect((await s.queryAxisPosition("s", 9999, 0)).height).toBe(20); await s.dispose();
});


it("updates appearance and numeric projections in place while preserving formula and axis identities", async () => {
  const { session: s } = await fixture(), engine = s.store, bridge = (s as any).formulas, rows = engine.rowHeights.get("s"), columns = engine.columnWidths.get("s");
  await s.formatRanges([range(0, 0)], { color: "#123456" }, { numberFormatCode: "0.00%" });
  expect(s.store).toBe(engine); expect((s as any).formulas).toBe(bridge); expect(engine.rowHeights.get("s")).toBe(rows); expect(engine.columnWidths.get("s")).toBe(columns);
  const format = bridge.model.snapshot().metadata.workbook.numberFormats.find((format: any) => format.code === "0.00%"); expect(format).toBeDefined(); expect(bridge.model.getCell("s", 0, 0).formatId).toBe(format.formatId);
  await s.adjustDecimals([range(0, 0)], 1); expect(s.store).toBe(engine); expect(bridge.model.snapshot().metadata.workbook.numberFormats.some((format: any) => format.code === "0.000%")).toBe(true);
  await s.setAxisSizes("s", "row", [2], 33); await s.setAxisHidden("s", "row", [2], true); expect(s.store).toBe(engine); expect(rows!.get(2)).toBe(0); await s.undo(); expect(s.store).toBe(engine); expect(rows!.get(2)).toBe(33); await s.redo(); expect(rows!.get(2)).toBe(0); await s.undo(); await s.undo(); expect(rows!.get(2)).toBe(20);
  await s.dispose();
});
it("does not mutate retained named-style definitions or apply leaves when redefining and undoing", async () => {
  const { session: s } = await fixture(), apply = { font: true, fill: true, border: true, alignment: true, numberFormat: true, protection: true };
  const definition = { styleId: "named-history", cssClass: "named-history", numberFormatId: "num-0", apply };
  await s.defineNamedCellStyle(definition, { color: "#112233" }); const original = s.getStyles().workbook.cellStyles!, retained = original.definitions[0]!;
  await s.defineNamedCellStyle({ ...definition, apply: { ...apply, fill: false } }, { color: "#445566" }, { numberFormatCode: "0.000" });
  expect(original.definitions[0]).toBe(retained); expect(retained.apply.fill).toBe(true); expect(retained.numberFormatId).toBe("num-0"); await s.undo(); expect(s.getStyles().workbook.cellStyles!.definitions[0]).toEqual(definition); await s.redo(); expect(s.getStyles().workbook.cellStyles!.definitions[0]!.apply.fill).toBe(false); await s.dispose();
});
it("validates forged remote catalog CSS, formula coordinates and expressions despite incremental validation", async () => {
  const { session: s } = await fixture(); await s.formatRanges([range(0, 0)], { color: "#123456" });
  const catalog = () => structuredClone((s as any).catalog()), operation = (value: unknown) => ({ opId: { actor: "remote", seq: 900 }, clock: 900, chunkId: "s.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "workbook-catalog", key: "catalog", value } }) as any;
  const forged = [catalog(), catalog(), catalog(), catalog(), catalog()]; forged[0].themeCss += '\n.bad{background-image:url(https://unauthorized.test/a)}'; forged[1].styles.push({ css: "background-image:url(https://unauthorized.test/a)" }); forged[2].formulaIndex[0].sheetId = "missing"; forged[3].formulaIndex[0].row = -1; forged[4].formulaIndex[0].expression = "=A1+";
  const before = s.previewRevision; for (const value of forged) { await expect(s.applyRemoteOps([operation(value)])).rejects.toThrow(); expect(s.previewRevision).toBe(before); } await s.dispose();
});
it("copies inserted-column appearance only from existing persisted and unflushed tiles in a 500000-row sheet", async () => {
  const { session: s } = await fixture({ sheets: [{ sheetId: "s", name: "Sparse", rowCount: 500000, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }], styles: [null, { css: "color:#123456" }] });
  await s.setCell("s", 499999, 2, { value: "memory", styleId: 1 }); expect(s.getStyles().workbook.sheets[0]!.tileIds).not.toContain("s.t1953.0");
  const engine = s.store, getCell = engine.getCell.bind(engine); let reads = 0; engine.getCell = (...args) => { reads++; return getCell(...args); };
  await s.insertColumns("s", 2, 1, { formatSource: "after" }); expect(reads).toBeLessThan(100); expect((await s.getCell("s", 499999, 2)).styleId).toBe(1); expect((await s.getCell("s", 499999, 3)).value).toBe("memory"); await s.undo(); expect((await s.getCell("s", 499999, 2)).value).toBe("memory"); await s.dispose();
});

it("replays remote visibility catalogs and their undo/redo without replacing the receiving axes or formula bridge", async () => {
  const a = await fixture(), b = await fixture(), frames: Uint8Array[] = [], transport = { connect: async () => {}, disconnect() {}, sendSyncFrame(frame: Uint8Array) { frames.push(frame); }, sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} };
  await a.session.dispose(); const left = createWorkbookKernelSession({ actorId: "remote-axis", store: a.store, clientOptions: { inlineFallback: true }, transport }), right = b.session; await left.open();
  const engine = right.store, rows = engine.rowHeights.get("s"), bridge = (right as any).formulas, sync = async () => { for (const bytes of frames.splice(0)) { const message = decodeSyncFrame(bytes); if (message.kind === "opBatch") await right.applyRemoteOps(message.operations); } expect(right.store).toBe(engine); expect(engine.rowHeights.get("s")).toBe(rows); expect((right as any).formulas).toBe(bridge); };
  await left.setAxisSizes("s", "row", [3], 41); await sync(); await left.setAxisHidden("s", "row", [3], true); await sync(); expect(rows!.get(3)).toBe(0); await left.undo(); await sync(); expect(rows!.get(3)).toBe(41); await left.redo(); await sync(); expect(rows!.get(3)).toBe(0); await left.undo(); await sync(); await left.undo(); await sync(); expect(rows!.get(3)).toBe(20); await left.dispose(); await right.dispose();
});

it("protects pending suggestion styles and replays closed suggestions after undo without losing sequence numbers", async () => {
  for (const decision of ["rejected", "accepted"]) {
    const { session, store } = await fixture();
    await session.formatRanges([range(0, 0)], { color: "#123456" });
    const styleId = (await session.getCell("s", 0, 0)).styleId!;
    await session.setCell("s", 4, 0, { value: "proposal", styleId }, { branchId: "sug:p" });
    await expect(session.undo()).rejects.toMatchObject({ code: "RevisionConflict" });
    expect(session.suggestions()).toHaveLength(1);
    if (decision === "accepted") { await session.acceptBranch("sug:p"); await session.undo(); }
    else await session.rejectBranch("sug:p");
    await session.undo();
    await session.setCell("s", 3, 0, { value: 77 });
    await session.flush();
    const manifest = session.getManifest();
    expect(manifest.versionVector.human).toBe(manifest.allocationHighWater!.actors.human);
    await session.dispose();
    const next = createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
    await next.open();
    expect(next.suggestions()).toHaveLength(0);
    expect(await next.getCell("s", 3, 0)).toEqual({ value: 77 });
    expect(next.getStyles().workbook.styles).toEqual([null]);
    await next.dispose();
  }
});

async function stylePeers() {
  const { session: left, drain } = await catalogPeer("a"), b = await fixture();
  await left.formatRanges([range(0, 0)], { color: "#123456" });
  await b.session.applyRemoteOps(drain());
  const styleId = (await b.session.getCell("s", 0, 0)).styleId!;
  await b.session.setCell("s", 300, 0, { value: "peer", styleId });
  return { left, right: b.session, store: b.store, drain };
}
it.each([false, true])("preflights every catalog before applying a catch-up frame (index reused %s)", async reuse => {
  const { left, right, drain } = await stylePeers();
  await left.formatRanges([range(1, 0)], { color: "#abcdef" });
  await left.undo(); await left.undo();
  if (reuse) await left.formatRanges([range(2, 0)], { color: "#654321" });
  const ops = drain(), before = right.getStyles().workbook;
  await expect(right.applyRemoteOps(ops)).rejects.toMatchObject({ code: "RevisionConflict" });
  expect(right.getStyles().workbook).toBe(before);
  expect((await css(right, 300, 0)).color).toBe("#123456");
  await right.setCell("s", 300, 0, { value: "cleared" });
  await right.applyRemoteOps(ops);
  expect((await right.getCell("s", 300, 0)).styleId).toBeUndefined();
  expect(right.getStyles().workbook.styles.length).toBe(reuse ? 2 : 1);
  await left.dispose(); await right.dispose();
});
it.each([false, true])("reopens a peer write superseded after an equal-clock catalog undo (snapshot %s)", async compact => {
  const { left, right, store, drain } = await stylePeers();
  const id = "s.t1.0";
  if (compact) {
    await right.flush();
    const tile = right.store.tiles.get(id)!;
    await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), tile.clocks.get(44)!.clock);
  }
  await right.setCell("s", 300, 0, { value: "second" });
  await left.undo(); await right.applyRemoteOps(drain()); await right.flush();
  await left.dispose(); await right.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
  await next.open();
  expect(await next.getCell("s", 300, 0)).toEqual({ value: "second" });
  await next.dispose();
});

async function catalogPeer(actorId: string, store?: InMemoryWorkbookChunkStore) {
  if (!store) {
    const initial = await fixture();
    await initial.session.dispose();
    store = initial.store;
  }
  const frames: Uint8Array[] = [];
  let receive!: (bytes: Uint8Array) => void;
  const session = createWorkbookKernelSession({ actorId, store, clientOptions: { inlineFallback: true }, transport: {
    connect: async () => {}, disconnect() {}, sendSyncFrame: frame => frames.push(frame), sendPresence() {},
    onSyncFrame: listener => { receive = listener; return () => {}; }, onPresence: () => () => {},
  } });
  await session.open();
  const drain = () => frames.splice(0).flatMap(bytes => {
    const message = decodeSyncFrame(bytes);
    return message.kind === "opBatch" ? [...message.operations] : [];
  });
  return { session, store, frames, receive, drain };
}

it.each(["live", "reopen", "reuse"])("restores the pre-agent value after its style was retired (%s)", async mode => {
  const reopen = mode !== "live";
  const a = await catalogPeer("a"), { session: b, store } = await fixture();
  await a.session.formatRanges([range(0, 0)], { color: "#123456" });
  await b.applyRemoteOps(a.drain());
  await b.setCell("s", 1, 0, { value: 100, styleId: 1 });
  await b.flush(); await b.dispose();
  const agent = createWorkbookKernelSession({ store, actorId: "robot", actorKind: "agent", allowDirectCommit: true, clientOptions: { inlineFallback: true } });
  await agent.open();
  await agent.setCell("s", 1, 0, { value: 200 }, { branchId: "main", agentRunId: "run" });
  await a.session.undo();
  await agent.applyRemoteOps(a.drain());
  if (mode === "reuse") {
    await a.session.formatRanges([range(2, 0)], { color: "#654321" });
    await agent.applyRemoteOps(a.drain());
  }
  await a.session.dispose();
  const reader = reopen ? createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } }) : agent;
  if (reopen) { await agent.flush(); await agent.dispose(); await reader.open(); }
  expect(await reader.getCell("s", 1, 0)).toEqual({ value: 200 });
  await reader.revertAgentRun("run");
  expect(await reader.getCell("s", 1, 0)).toEqual({ value: 100 });
  expect(reader.getStyles().workbook.styles).toHaveLength(mode === "reuse" ? 2 : 1);
  if (mode === "reuse") expect((await css(reader, 2, 0)).color).toBe("#654321");
  await reader.dispose();
});

it.each(["before", "after"])("allows a reviewed suggestion arriving after its status and %s style retirement", async order => {
  const a = await catalogPeer("a"), { session: b, store } = await fixture();
  await a.session.formatRanges([range(0, 0)], { color: "#123456" });
  await b.applyRemoteOps(a.drain());
  await a.session.setCell("s", 4, 0, { value: "proposal", styleId: 1 }, { branchId: "sug:p" });
  await a.session.rejectBranch("sug:p");
  await a.session.undo();
  const [write, decision, ...undo] = a.drain();
  if (decision?.payload.kind !== "suggestion-status") throw new Error("Missing review decision");
  const otherBranch = { ...decision, payload: { ...decision.payload, branchId: "sug:unrelated" as const } };
  await expect(b.applyRemoteOps([otherBranch, write!, ...undo])).rejects.toMatchObject({ code: "RevisionConflict" });
  await expect(b.applyRemoteOps([{ ...decision, chunkId: "s.t1.0" }, ...undo, write!])).rejects.toThrow("Unknown style ID");
  await b.applyRemoteOps(order === "before" ? [decision!, write!, ...undo] : [decision!, ...undo, write!]);
  expect(b.suggestions()).toEqual([]);
  expect(b.getStyles().workbook.styles).toEqual([null]);
  expect(await b.getCell("s", 4, 0)).toEqual({ value: null });
  await b.flush();
  await a.session.dispose(); await b.dispose();
  const reader = createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
  await reader.open();
  expect(await reader.getCell("s", 4, 0)).toEqual({ value: null });
  expect(reader.suggestions()).toEqual([]);
  await reader.dispose();
});

it.each(["rename", "freeze"])("converges a remote %s and a concurrent format undo in both directions across reopen", async kind => {
  const a = await catalogPeer("a"), b = await catalogPeer("b");
  await a.session.formatRanges([range(0, 0)], { color: "#123456" });
  await b.session.applyRemoteOps(a.drain());
  if (kind === "rename") await b.session.renameSheet("t", "renamed");
  else await b.session.setFreeze("s", 2, 1);
  await b.session.flush(); await b.session.dispose();
  const edited = await catalogPeer("b", b.store);
  await a.session.setCell("s", 3, 0, { value: 17 }); await a.session.undo();
  await a.session.undo();
  await a.session.applyRemoteOps(b.drain());
  await edited.session.applyRemoteOps(a.drain());
  const verify = (session: WorkbookKernelSession) => {
    const { sheets, styles } = session.getStyles().workbook;
    if (kind === "rename") expect(sheets[1]!.name).toBe("renamed");
    else expect(sheets[0]!.metadata).toMatchObject({ frozen: { rows: 2, columns: 1 } });
    expect(styles).toEqual([null]);
  };
  verify(a.session); verify(edited.session);
  expect(await edited.session.getCell("s", 0, 0)).toEqual({ value: 2 });
  await a.session.redo(); await edited.session.applyRemoteOps(a.drain());
  expect((await css(edited.session, 0, 0)).color).toBe("#123456");
  await a.session.undo(); await edited.session.applyRemoteOps(a.drain());
  verify(a.session); verify(edited.session);
  await a.session.dispose(); await edited.session.dispose();
});

it.each([
  { prefix: 253, size: 1, legacy: false }, { prefix: 253, size: 1, legacy: true },
  { prefix: 0, size: 300, legacy: false }, { prefix: 1021, size: 1, legacy: false },
])("keeps the catalog and compensating writes together during catch-up ($prefix prior, $size cells, legacy $legacy)", async ({ prefix, size, legacy }) => {
  const a = await catalogPeer("a"), { session: b } = await fixture();
  if (prefix) await a.session.setCells(Array.from({ length: prefix }, (_, i) => ({ sheetId: "s", row: i % 1000, column: 3 + Math.floor(i / 1000), cell: { value: i } })));
  await a.session.formatRanges([range(0, 0, size - 1, 0)], { color: "#123456" });
  await a.session.undo();
  await a.session.flush(); await a.session.dispose();
  if (legacy) {
    const read = a.store.readChunk.bind(a.store);
    a.store.readChunk = async id => {
      const chunk = await read(id);
      if (!chunk.opLog) return chunk;
      const ops = decodeOpLogFrame(chunk.opLog);
      for (const op of ops) if (op.payload.kind === "map-set" && op.payload.key === "catalog") {
        const catalog = op.payload.value as { writeCount?: number; part?: string };
        delete catalog.writeCount; delete catalog.part;
      }
      return { ...chunk, opLog: encodeOpLogFrame(ops) };
    };
  }
  const sender = await catalogPeer("a", a.store);
  sender.frames.length = 0;
  sender.receive(encodeSyncFrame({ kind: "stateVector", versionVector: {} }));
  await sender.session.flush();
  for (const frame of sender.frames) {
    const message = decodeSyncFrame(frame);
    if (message.kind === "opBatch") await b.applyRemoteOps(message.operations);
  }
  await b.flush();
  expect(b.getManifest().versionVector.a).toBe(prefix + 2 * (size + 1));
  expect(await b.getCell("s", 0, 0)).toEqual({ value: 2 });
  expect(b.getStyles().workbook.styles).toEqual([null]);
  await sender.session.dispose(); await b.dispose();
});

it("keeps undo for sequence 3 on sheet 0s distinct from sequence 30 on sheet s", async () => {
  const { session } = await fixture({ sheets: [
    { sheetId: "s", name: "Sheet1", rowCount: 1000, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] },
    { sheetId: "0s", name: "Sheet2", rowCount: 1000, columnCount: 20, tileIds: [] },
  ] });
  await session.setCell("0s", 5, 0, { value: 100 });
  await session.setCell("0s", 5, 0, { value: 200 });
  await session.undo();
  expect(await session.getCell("0s", 5, 0)).toEqual({ value: 100 });
  for (let i = 0; i < 14; i++) await session.setCell("s", 4 + i, 0, { value: 500 + i });
  for (let i = 0; i < 15; i++) await session.undo();
  expect(await session.getCell("0s", 5, 0)).toEqual({ value: null });
  await session.dispose();
});
