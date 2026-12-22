import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, InMemoryWorkbookChunkStore, encodeWorkbookTile } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookSharedData } from "../../../packages/core/src/workbook/columnar/index.js";

async function fixture() {
  const shared: WorkbookSharedData = { sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: 1000, columnCount: 26, tileIds: ["s1.t0.0", "s1.t1.0"] }, { sheetId: "s2", name: "Sheet2", rowCount: 1000, columnCount: 26, tileIds: ["s2.t0.0", "s2.t1.0", "s2.t2.0"] }], strings: [""], styles: [null], dateSystem: "1900" };
  const engine = new ColumnarWorkbookStore(shared);
  engine.setCell("s1", 0, 0, { value: 2 }); engine.setCell("s1", 300, 0, { value: 4 }); engine.setCell("s1", 1, 1, { value: 2, formula: "=A1" }); engine.setCell("s2", 0, 0, { value: 2, formula: "=Sheet1!A1" });
  engine.setCell("s1", 0, 1, { value: 3 }); engine.setCell("s2", 300, 0, { value: "cold ordinary" }); engine.setCell("s2", 600, 0, { value: 3, formula: "=Sheet1!B1" });
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "structure", kind: "workbook", outline: [], chunkIndex: Object.fromEntries([...engine.tiles].map(([id]) => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, strings: engine.strings.snapshot(), formulaIndex: [{ sheetId: "s1", row: 1, column: 1, expression: "=A1" }, { sheetId: "s2", row: 0, column: 0, expression: "=Sheet1!A1" }, { sheetId: "s2", row: 600, column: 0, expression: "=Sheet1!B1" }] } as never } }, "");
  for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  return store;
}
it("adds sheets and freezes without loading cold data; restores populated deleted sheets in one undo", async () => {
  const store = await fixture(), read = vi.spyOn(store, "readChunk"), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open(); read.mockClear();
  await s.setFreeze("s1", 1, 1); expect(read).not.toHaveBeenCalled(); expect((await s.querySheetAxisMetrics("s1")).frozenRows).toBe(1);
  const added = await s.addSheet("新增"); expect(read).not.toHaveBeenCalled(); expect(s.getStyles().workbook.sheets.some(sheet => sheet.sheetId === added)).toBe(true);
  await s.deleteSheet("s1"); expect(s.getStyles().workbook.sheets.some(sheet => sheet.sheetId === "s1")).toBe(false);
  await s.undo(); expect((await s.getCell("s1", 300, 0)).value).toBe(4); expect((await s.getCell("s1", 1, 1)).formula).toBe("=A1");
  await s.redo(); expect(s.getStyles().workbook.sheets.some(sheet => sheet.sheetId === "s1")).toBe(false);
  await s.undo(); await s.flush(); await s.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } }); await next.open(); expect((await next.getCell("s1", 300, 0)).value).toBe(4); await next.dispose();
});
it("rewrites moved and outside formulas, merge metadata and dimensions atomically with history", async () => {
  const store = await fixture(), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.insertRows("s1", 0); expect((await s.getCell("s1", 1, 0)).value).toBe(2); expect((await s.getCell("s1", 2, 1)).formula).toBe("=A2"); expect((await s.getCell("s2", 0, 0)).formula).toBe("='Sheet1'!A2");
  await s.undo(); expect((await s.getCell("s1", 0, 0)).value).toBe(2); await s.redo();
  await s.insertColumns("s1", 0); expect((await s.getCell("s1", 2, 2)).formula).toBe("=B2");
  const range = { sheetId: "s1", from: { row: 1, column: 1 }, to: { row: 2, column: 2 } };
  await s.mergeCells(range, { coveredContent: "clear" }); expect((s.getStyles().workbook.sheets[0]!.metadata as any).merges).toHaveLength(1); expect((await s.getCell("s1", 2, 2)).formula).toBeUndefined();
  await s.undo(); expect((await s.getCell("s1", 2, 2)).formula).toBe("=B2");
  await s.renameSheet("s1", "新 名称"); expect((await s.getCell("s2", 0, 0)).formula).toBe("='新 名称'!B2");
  await s.flush(); await s.dispose(); const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } }); await next.open(); expect(next.getStyles().workbook.sheets[0]!.name).toBe("新 名称"); expect((await next.getCell("s2", 0, 0)).formula).toBe("='新 名称'!B2"); await next.dispose();
});

it("shifts active filter columns and rejects malformed catalog batches before replacing state", async () => {
  const store = await fixture(), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.filterRows("s1", 0, { operator: "gt", value: 1 });
  await s.insertColumns("s1", 0);
  const filter = (await s.readFilterState("s1"))!.state.autoFilter!;
  expect(filter.range.from.column).toBe(1); expect(filter.columns[0]!.column).toBe(1);
  const shared = s.getStyles().workbook;
  const catalog = { sheets: shared.sheets, axisSizes: shared.axisSizes ?? [], filterOverrides: {}, formulaIndex: [null], definedNames: [], richTextCells: [], visualRules: [], axisEdits: shared.axisEdits ?? [] };
  await expect(s.applyRemoteOps([{ opId: { actor: "bad", seq: 1 }, clock: 10000, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "workbook-catalog", key: "catalog", value: catalog as never } }])).rejects.toThrow();
  expect(s.getStyles().workbook).toBe(shared); expect((await s.getCell("s1", 0, 1)).value).toBe(2); await s.dispose();
});

it("loads touched cold bases for remote structural cell writes and retains unrelated data", async () => {
  const { decodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js");
  const frames: Uint8Array[] = [], left = await fixture(), right = await fixture();
  const a = createWorkbookKernelSession({ store: left, actorId: "a", clientOptions: { inlineFallback: true }, transport: { connect: async () => {}, disconnect() {}, sendSyncFrame: frame => { frames.push(frame); }, sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} } });
  const b = createWorkbookKernelSession({ store: right, actorId: "b", clientOptions: { inlineFallback: true } }); await a.open(); await b.open();
  await a.setCell("s1", 301, 0, { value: 3 });
  for (const frame of frames.splice(0)) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await b.applyRemoteOps(decoded.operations); }
  await a.mergeCells({ sheetId: "s1", from: { row: 300, column: 0 }, to: { row: 301, column: 0 } }, { coveredContent: "clear" });
  for (const frame of frames) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await b.applyRemoteOps(decoded.operations); }
  expect((await b.getCell("s1", 300, 0)).value).toBe(4); expect((await b.getCell("s1", 301, 0)).value).toBe(null); await a.dispose(); await b.dispose();
});
it("keeps a concurrent live formula registered when receiving metadata-only catalogs", async () => {
  const { decodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js");
  const frames: Uint8Array[] = [], left = await fixture(), right = await fixture();
  const a = createWorkbookKernelSession({ store: left, actorId: "a", clientOptions: { inlineFallback: true } });
  const b = createWorkbookKernelSession({ store: right, actorId: "b", clientOptions: { inlineFallback: true }, transport: { connect: async () => {}, disconnect() {}, sendSyncFrame: frame => { frames.push(frame); }, sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} } }); await a.open(); await b.open();
  await b.setFreeze("s1", 1, 0); await a.setCell("s1", 0, 2, { value: null, formula: "=A1*2" });
  for (const frame of frames) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await a.applyRemoteOps(decoded.operations); }
  await a.setCell("s1", 0, 0, { value: 5 }); expect((await a.getCell("s1", 0, 2)).value).toBe(10); await a.dispose(); await b.dispose();
});

it("drops native range owners whose complete target is deleted", async () => {
  const store = await fixture(), styles = await store.readStyles();
  const shared = styles.tokens.workbook!.data as unknown as WorkbookSharedData;
  await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: shared.sheets.map(sheet => sheet.sheetId === "s1" ? { ...sheet, metadata: { defaultColumnWidth: 8.43, rowDimensions: [], columnDimensions: [], hyperlinks: [{ range: { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }, url: "https://example.test/" }] } } : sheet) } as never } }, styles.themeCss);
  const s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.deleteRows("s1", 0); expect((s.getStyles().workbook.sheets[0]!.metadata as any).hyperlinks).toEqual([]);
  await s.undo(); expect((s.getStyles().workbook.sheets[0]!.metadata as any).hyperlinks).toHaveLength(1); await s.dispose();
});

it("drops an AutoFilter sort when its only sort column is deleted", async () => {
  const store = await fixture(), styles = await store.readStyles(), shared = styles.tokens.workbook!.data as unknown as WorkbookSharedData;
  const autoFilter = { range: { from: { row: 0, column: 0 }, to: { row: 20, column: 2 } }, columns: [], sort: { range: { from: { row: 1, column: 0 }, to: { row: 20, column: 2 } }, keys: [{ column: 1, descending: false }], caseSensitive: false, method: "none" } };
  await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: shared.sheets.map(sheet => sheet.sheetId === "s1" ? { ...sheet, metadata: { defaultColumnWidth: 8.43, rowDimensions: [], columnDimensions: [], autoFilter } } : sheet), filterOverrides: { s1: { state: { autoFilter } } } } as never } }, styles.themeCss);
  const s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.deleteColumns("s1", 1);
  expect((await s.readFilterState("s1"))!.state.autoFilter!.sort).toBeUndefined();
  expect((s.getStyles().workbook.sheets[0]!.metadata as any).autoFilter.sort).toBeUndefined();
  await s.dispose();
});
it("renames using only indexed formula tiles and deletes without reading surviving ordinary cold tiles", async () => {
  for (const remove of [false, true]) {
    const store = await fixture(), styles = await store.readStyles(), shared = styles.tokens.workbook!.data as unknown as WorkbookSharedData;
    // A surviving sheet's first tile need not contain a formula. Catalog deltas need no base read.
    await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: shared.sheets.map(sheet => sheet.sheetId === "s2" ? { ...sheet, tileIds: ["s2.t1.0", "s2.t0.0", "s2.t2.0"] } : sheet) } as never } }, styles.themeCss);
    const read = vi.spyOn(store, "readChunk"), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open(); read.mockClear();
    if (remove) await s.deleteSheet("s1"); else await s.renameSheet("s1", "Renamed");
    expect(read.mock.calls.map(([id]) => id).sort()).toEqual((remove ? ["s1.t1.0", "s2.t0.0", "s2.t2.0"] : ["s2.t0.0", "s2.t2.0"]).sort());
    expect((await s.getCell("s2", 0, 0)).formula).toBe(remove ? "=#REF!" : "='Renamed'!A1");
    if (remove) { await s.undo(); expect((await s.getCell("s1", 300, 0)).value).toBe(4); }
    await s.dispose();
  }
});
it("scans only the merge rectangle and refreshes dependent formulas in cold tiles", async () => {
  const store = await fixture(), read = vi.spyOn(store, "readChunk"), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open(); read.mockClear();
  const cells = vi.spyOn(s.store, "getCell");
  await s.mergeCells({ sheetId: "s1", from: { row: 0, column: 0 }, to: { row: 0, column: 1 } }, { coveredContent: "clear" });
  expect(cells.mock.calls.filter(([id]) => id === "s1").every(([, row, column]) => row === 0 && column <= 1)).toBe(true);
  expect(read.mock.calls.map(([id]) => id)).toEqual(["s2.t2.0"]);
  expect((await s.getCell("s1", 0, 1)).value).toBeNull(); expect((await s.getCell("s2", 600, 0)).value).toBe(0);
  await s.undo(); expect((await s.getCell("s2", 600, 0)).value).toBe(3); await s.redo(); expect((await s.getCell("s2", 600, 0)).value).toBe(0);
  await s.dispose();
});
it("stores empty-sheet filters and surviving catalog chunks across flush and reopen", async () => {
  const store = await fixture(), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  const added = await s.addSheet("Empty"); await s.filterRows(added, 0, { operator: "gt", value: 1 }); await s.flush();
  expect(s.getStyles().workbook.sheets.find(sheet => sheet.sheetId === added)!.tileIds).toEqual([added + ".t0.0"]);
  await s.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } }); await next.open();
  await next.ensureChunksLoaded([added + ".t0.0"]); expect((await next.readFilterState(added))!.state.autoFilter).not.toBeNull();
  await next.clearFilter(added); await next.deleteSheet("s1"); await next.flush(); await next.dispose();
  const reopened = createWorkbookKernelSession({ store, actorId: "reopened", clientOptions: { inlineFallback: true } }); await reopened.open();
  expect(reopened.getStyles().workbook.sheets.map(sheet => sheet.sheetId)).toEqual(["s2", added]);
  expect((await reopened.getCell("s2", 0, 0)).formula).toBe("=#REF!"); await reopened.dispose();
});
it("sets multiple axis sizes as one validated history batch, including resets on undo", async () => {
  const store = await fixture(), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  for (const axis of ["row", "column"] as const) {
    await s.setAxisSizes("s1", axis, [1, 2, 1, 3], 42);
    const dimension = axis === "row" ? "height" : "width";
    for (const index of [1, 2, 3]) expect((await s.queryAxisPosition("s1", index, index))[dimension]).toBe(42);
    await s.undo(); for (const index of [1, 2, 3]) expect((await s.queryAxisPosition("s1", index, index))[dimension]).not.toBe(42);
    expect(s.canUndo).toBe(false); await s.redo(); for (const index of [1, 2, 3]) expect((await s.queryAxisPosition("s1", index, index))[dimension]).toBe(42);
    await s.undo();
  }
  for (const indices of [[], [0, 1000], Array.from({ length: 1025 }, (_, i) => i)]) await expect(s.setAxisSizes("s1", "row", indices, 30)).rejects.toThrow();
  expect(s.canUndo).toBe(false); await s.dispose();
});
it("rejects duplicate visual identities atomically before any cell write", async () => {
  const store = await fixture(), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  const shared = s.getStyles().workbook, rule = { kind: "iconSet", ruleId: "duplicate", sheetId: "s1", ranges: [{ from: { row: 0, column: 0 }, to: { row: 1, column: 0 } }], origin: { row: 0, column: 0 }, priority: 1, showValue: true, stopIfTrue: false, dialect: "legacy", iconSet: "3Arrows", percent: true, reverse: false, thresholds: [0, 33, 67].map(value => ({ type: "percent", value, gte: true })) };
  const catalog = { sheets: shared.sheets, axisSizes: [], filterOverrides: {}, formulaIndex: shared.formulaIndex, definedNames: [], richTextCells: [], visualRules: [rule, rule], axisEdits: [] };
  await expect(s.applyRemoteOps([
    { opId: { actor: "bad", seq: 1 }, clock: 999, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "0.0", key: "cell", value: { sheetId: "s1", row: 0, column: 0, cell: { value: 999 } } } },
    { opId: { actor: "bad", seq: 2 }, clock: 1000, chunkId: "s1.t0.0", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "workbook-catalog", key: "catalog", value: catalog as never } },
  ])).rejects.toThrow("Duplicate visual rule identity.");
  expect(s.getStyles().workbook).toBe(shared); expect((await s.getCell("s1", 0, 0)).value).toBe(2); await s.dispose();
});

it("materializes the surviving empty sheet catalog tile before flush", async () => {
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "empty-structure", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { sheets: ["s1", "s2"].map(sheetId => ({ sheetId, name: sheetId, rowCount: 1000, columnCount: 26, tileIds: [] })), strings: [""], styles: [null], dateSystem: "1900" } } }, "");
  const write = vi.spyOn(store, "writeChunkDelta"), s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.deleteSheet("s1"); await s.mergeCells({ sheetId: "s2", from: { row: 800, column: 10 }, to: { row: 801, column: 11 } }, { coveredContent: "clear" }); const added = await s.addSheet(); await s.clearFilter(added); await s.flush();
  expect(write.mock.calls.map(([id]) => id)).toEqual(["s2.t0.0", added + ".t0.0"]);
  expect(Object.keys(s.getManifest().chunkIndex).sort()).toEqual(["s2.t0.0", added + ".t0.0"].sort()); await s.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } }); await next.open();
  await next.ensureChunksLoaded([added + ".t0.0"]); expect((await next.readFilterState(added))!.state.autoFilter).toBeNull(); expect(next.getStyles().workbook.sheets[0]!.tileIds).toEqual(["s2.t0.0"]); await next.dispose();
});

it("rebases cold suggestions across tiles, preserves unrelated branches and restores anchors after undo and reopen", async () => {
  const store = await fixture();
  const session = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } });
  const branch = "sug:remap", unrelated = "sug:other";
  await session.open();
  await session.setCell("s1", 255, 0, { value: null, formula: "=A1+1" }, { branchId: branch });
  await session.setCell("s2", 300, 1, { value: 55 }, { branchId: unrelated });
  const hunk = "human:1";
  await session.insertRows("s1", 0, 2);
  expect(session.suggestions(branch)[0]).toMatchObject({ chunkId: "s1.t1.0", payload: { value: { row: 257, cell: { formula: "=(A3+1)" } } } });
  expect(session.suggestions(unrelated)[0]).toMatchObject({ chunkId: "s2.t1.0", payload: { value: { row: 300 } } });
  await session.deleteRows("s1", 257);
  expect((await session.readSuggestionAnchor(branch, hunk))?.state).toBe("needs_reanchor");
  await expect(session.acceptBranch(branch)).rejects.toMatchObject({ code: "RevisionConflict" });
  await session.undo();
  expect((await session.readSuggestionAnchor(branch, hunk))?.state).toBe("ready");
  await session.flush(); await session.dispose();
  const next = createWorkbookKernelSession({ store, actorId: "next", clientOptions: { inlineFallback: true } });
  try {
    await next.open();
    expect(next.suggestions(branch)[0]).toMatchObject({ chunkId: "s1.t1.0", payload: { value: { row: 257 } } });
    await next.acceptHunk(branch, hunk);
    expect((await next.getCell("s1", 257, 0)).value).toBe(3);
    expect(next.suggestions(branch)).toHaveLength(0);
    expect(next.suggestions(unrelated)).toHaveLength(1);
    await next.rejectBranch(unrelated);
    await next.flush();
  } finally { await next.dispose(); }
  const last = createWorkbookKernelSession({ store, actorId: "last", clientOptions: { inlineFallback: true } });
  try {
    await last.open();
    await last.ensureChunksLoaded(["s1.t0.0", "s1.t1.0", "s2.t1.0"]);
    expect(last.suggestions()).toHaveLength(0);
    expect((await last.getCell("s1", 257, 0)).value).toBe(3);
  } finally { await last.dispose(); }
});

it("requires human review for structural intent, commits a mixed branch once, compensates the run and permits owner withdrawal", async () => {
  const batches: import("../../../packages/core/src/kernel/types.js").OpEnvelope[][] = [];
  const agent = createWorkbookKernelSession({ store: await fixture(), actorId: "agent", actorKind: "agent", clientOptions: { inlineFallback: true },
    onLocalOperations: ops => batches.push([...ops]) });
  const human = createWorkbookKernelSession({ store: await fixture(), actorId: "human", clientOptions: { inlineFallback: true } });
  try {
    await agent.open(); await human.open();
    await agent.insertRows("s1", 0);
    expect((await agent.getCell("s1", 0, 0)).value).toBe(2);
    expect(agent.suggestions("sug:agent")).toHaveLength(1);
    await expect(agent.acceptBranch("sug:agent")).rejects.toMatchObject({ code: "InvalidOperation" });
    await agent.rejectBranch("sug:agent");
    expect(agent.suggestions()).toHaveLength(0);
    await human.applyRemoteOps(batches.flat());
    expect(human.suggestions()).toHaveLength(0);
    const seq = batches.length;
    await agent.proposeStructure({ kind: "axis", sheetId: "s1", axis: "row", action: "insert", count: 2, index: 0 }, { agentRunId: "batch" });
    await agent.proposeStructure({ kind: "freeze", sheetId: "s1", rows: 1, columns: 1 }, { agentRunId: "batch" });
    await agent.setCell("s1", 300, 0, { value: 44 }, { agentRunId: "batch" });
    await human.applyRemoteOps(batches.slice(seq).flat());
    expect(human.suggestions("sug:batch")).toHaveLength(3);
    const changes = vi.fn(); human.onChange(changes);
    await human.acceptBranch("sug:batch");
    expect(changes).toHaveBeenCalledTimes(1);
    expect(human.suggestions()).toHaveLength(0);
    expect((await human.getCell("s1", 302, 0)).value).toBe(44);
    expect((await human.querySheetAxisMetrics("s1")).frozenColumns).toBe(1);
    await human.undo();
    expect((await human.getCell("s1", 300, 0)).value).toBe(4);
    expect(human.canUndo).toBe(false);
    await human.redo();
    expect((await human.getCell("s1", 302, 0)).value).toBe(44);
    await human.revertAgentRun("batch");
    expect((await human.getCell("s1", 300, 0)).value).toBe(4);
    expect((await human.querySheetAxisMetrics("s1")).frozenColumns).toBe(0);
    await expect(human.applyRemoteOps([{ ...batches[seq]![0]!, opId: { actor: "rogue", seq: 1 }, branchId: "main" }])).rejects.toThrow();
    await expect(human.applyRemoteOps([{ ...batches[1]![0]!, opId: { actor: "rogue", seq: 1 } }])).rejects.toThrow(/withdraw/);
  } finally { await agent.dispose(); await human.dispose(); }
});

it("previews sheet creation, copies and visibility through review and rebases hidden rows before acceptance", async () => {
  const batches: import("../../../packages/core/src/kernel/types.js").OpEnvelope[][] = [];
  const agent = createWorkbookKernelSession({ store: await fixture(), actorId: "robot", actorKind: "agent", clientOptions: { inlineFallback: true },
    onLocalOperations: ops => batches.push([...ops]) });
  const human = createWorkbookKernelSession({ store: await fixture(), actorId: "owner", clientOptions: { inlineFallback: true } });
  try {
    await agent.open(); await human.open();
    const created = await agent.addSheet("New");
    const copied = await agent.copySheet("s2", "Duplicate");
    await agent.setAxisHidden("s1", "row", [2], true);
    expect(agent.getStyles().workbook.sheets).toHaveLength(2);
    await human.applyRemoteOps(batches.flat());
    await human.insertRows("s1", 0);
    expect(human.suggestions("sug:robot")[2]).toMatchObject({ payload: { value: { kind: "axisHidden", indices: [3] } } });
    await human.acceptBranch("sug:robot");
    expect(human.getStyles().workbook.sheets.map(sheet => sheet.sheetId)).toEqual(["s1", "s2", created, copied]);
    expect((await human.getCell(copied, 300, 0)).value).toBe("cold ordinary");
    expect((await human.queryAxisPosition("s1", 3, 0)).height).toBe(0);
    await human.undo();
    expect(human.getStyles().workbook.sheets).toHaveLength(2);
    expect((await human.queryAxisPosition("s1", 3, 0)).height).toBe(20);
  } finally { await agent.dispose(); await human.dispose(); }
});

it("rebases a suggested validation and its relative formula, refusing a competing rule on the same target", async () => {
  const ops: import("../../../packages/core/src/kernel/types.js").OpEnvelope[] = [];
  const agent = createWorkbookKernelSession({ store: await fixture(), actorId: "author", actorKind: "agent",
    clientOptions: { inlineFallback: true }, onLocalOperations: batch => ops.push(...batch) });
  const human = createWorkbookKernelSession({ store: await fixture(), actorId: "user", clientOptions: { inlineFallback: true } });
  const origin = { row: 3, column: 2 };
  const rule = { kind: "custom" as const, ruleId: "custom", origin, ranges: [{ from: origin, to: origin }], expression: "=B4>1",
    allowBlank: true, showErrorMessage: true, showInputMessage: true, errorStyle: "stop" as const, errorTitle:"",error:"",promptTitle:"",prompt:"" };
  const command = { kind: "rules" as const, sheetId: "s1", edit: { kind: "validation" as const, version: null, rule } };
  const read = () => (human.getStyles().workbook.sheets[0]!.metadata as { dataValidations?: unknown[] } | undefined)?.dataValidations ?? [];
  try {
    await agent.open();
    await human.open();
    for (const agentRunId of ["first", "competing"]) await agent.proposeStructure(command, { agentRunId });
    await human.applyRemoteOps(ops);
    await human.insertRows("s1", 0, 2);
    await human.setCell("s2", 4, 7, { value: "independent" });
    expect(read()).toEqual([]);
    await human.acceptBranch("sug:first");
    expect(read()).toMatchObject([{ ruleId: rule.ruleId, expression: "=(B6>1)", origin: { row: 5, column: 2 },
      ranges: [{ from: { row: 5 }, to: { row: 5 } }] }]);
    await expect(human.acceptBranch("sug:competing")).rejects.toMatchObject({ code: "RevisionConflict" });
    expect(read()).toHaveLength(1);
    await human.undo();
    expect(read()).toEqual([]);
    await human.redo();
    expect(read()).toHaveLength(1);
    await human.revertAgentRun("first");
    expect(read()).toEqual([]);
    expect((await human.getCell("s2", 4, 7)).value).toBe("independent");
  } finally { await agent.dispose(); await human.dispose(); }
});
