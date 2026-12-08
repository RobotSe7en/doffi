import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createWorkbookKernelSession, InMemoryWorkbookChunkStore, encodeWorkbookTile } from "../src/workbook-v3/index.js";
import type { WorkbookV3SharedData } from "../src/workbook-v3/index.js";

async function fixture() {
  const shared: WorkbookV3SharedData = { sheets: [{ sheetId: "s1", name: "Sheet1", rowCount: 1000, columnCount: 26, tileIds: ["s1.t0.0", "s1.t1.0"] }, { sheetId: "s2", name: "Sheet2", rowCount: 1000, columnCount: 26, tileIds: ["s2.t0.0"] }], strings: [""], styles: [null], dateSystem: "1900" };
  const engine = new ColumnarWorkbookStore(shared);
  engine.setCell("s1", 0, 0, { value: 2 }); engine.setCell("s1", 300, 0, { value: 4 }); engine.setCell("s1", 1, 1, { value: 2, formula: "=A1" }); engine.setCell("s2", 0, 0, { value: 2, formula: "=Sheet1!A1" });
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "structure", kind: "workbook", outline: [], chunkIndex: Object.fromEntries([...engine.tiles].map(([id]) => [id, { snapshotPath: `chunks/${id}.snap.bin` }])), assetIndex: {}, versionVector: {} });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, strings: engine.strings.snapshot(), formulaIndex: [{ sheetId: "s1", row: 1, column: 1, expression: "=A1" }, { sheetId: "s2", row: 0, column: 0, expression: "=Sheet1!A1" }] } as never } }, "");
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
  await s.mergeCells(range); expect((s.getStyles().workbook.sheets[0]!.metadata as any).merges).toHaveLength(1); expect((await s.getCell("s1", 2, 2)).formula).toBeUndefined();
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
  const { decodeSyncFrame } = await import("../src/chunk-package/sync-codec.js");
  const frames: Uint8Array[] = [], left = await fixture(), right = await fixture();
  const a = createWorkbookKernelSession({ store: left, actorId: "a", clientOptions: { inlineFallback: true }, transport: { connect: async () => {}, disconnect() {}, sendSyncFrame: frame => { frames.push(frame); }, sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} } });
  const b = createWorkbookKernelSession({ store: right, actorId: "b", clientOptions: { inlineFallback: true } }); await a.open(); await b.open();
  await a.setCell("s1", 301, 0, { value: 3 });
  for (const frame of frames.splice(0)) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await b.applyRemoteOps(decoded.operations); }
  await a.mergeCells({ sheetId: "s1", from: { row: 300, column: 0 }, to: { row: 301, column: 0 } });
  for (const frame of frames) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await b.applyRemoteOps(decoded.operations); }
  expect((await b.getCell("s1", 300, 0)).value).toBe(4); expect((await b.getCell("s1", 301, 0)).value).toBe(null); await a.dispose(); await b.dispose();
});
it("keeps a concurrent live formula registered when receiving metadata-only catalogs", async () => {
  const { decodeSyncFrame } = await import("../src/chunk-package/sync-codec.js");
  const frames: Uint8Array[] = [], left = await fixture(), right = await fixture();
  const a = createWorkbookKernelSession({ store: left, actorId: "a", clientOptions: { inlineFallback: true } });
  const b = createWorkbookKernelSession({ store: right, actorId: "b", clientOptions: { inlineFallback: true }, transport: { connect: async () => {}, disconnect() {}, sendSyncFrame: frame => { frames.push(frame); }, sendPresence() {}, onSyncFrame: () => () => {}, onPresence: () => () => {} } }); await a.open(); await b.open();
  await b.setFreeze("s1", 1, 0); await a.setCell("s1", 0, 2, { value: null, formula: "=A1*2" });
  for (const frame of frames) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "opBatch") await a.applyRemoteOps(decoded.operations); }
  await a.setCell("s1", 0, 0, { value: 5 }); expect((await a.getCell("s1", 0, 2)).value).toBe(10); await a.dispose(); await b.dispose();
});

it("drops native range owners whose complete target is deleted", async () => {
  const store = await fixture(), styles = await store.readStyles();
  const shared = styles.tokens.workbook!.data as unknown as WorkbookV3SharedData;
  await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: shared.sheets.map(sheet => sheet.sheetId === "s1" ? { ...sheet, metadata: { defaultColumnWidth: 8.43, rowDimensions: [], columnDimensions: [], hyperlinks: [{ range: { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }, url: "https://example.test/" }] } } : sheet) } as never } }, styles.themeCss);
  const s = createWorkbookKernelSession({ store, actorId: "h", clientOptions: { inlineFallback: true } }); await s.open();
  await s.deleteRows("s1", 0); expect((s.getStyles().workbook.sheets[0]!.metadata as any).hyperlinks).toEqual([]);
  await s.undo(); expect((s.getStyles().workbook.sheets[0]!.metadata as any).hyperlinks).toHaveLength(1); await s.dispose();
});
