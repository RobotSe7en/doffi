import { expect, it } from "vitest";
import {
  ColumnarWorkbookStore, createColumnarTile, createWorkbookKernelSession, encodeWorkbookTile,
  InMemoryWorkbookChunkStore, tileOffset, WorkbookKernelSession, writeTileCell, type WorkbookSharedData,
} from "../../../packages/core/src/workbook/columnar/index.js";
import { createWorkbookReadView, WorkbookReadIndex } from "../../../packages/core/src/workbook/columnar/read-view.js";

const range = { sheetId: "s", from: { row: 0, column: 0 }, to: { row: 2, column: 63 } };
const window = { sheetId: "s", row: 0, column: 0, rows: 3, columns: 64 };
const shared: WorkbookSharedData = {
  sheets: [{ sheetId: "s", name: "Sheet1", rowCount: 16, columnCount: 64, tileIds: ["s.t0.0"] }],
  dateSystem: "1900", strings: [""], styles: [null],
};

it("inserts, replaces and clears validation candidates without allocating store tiles or evaluating conditional statistics", () => {
  const rule = { ruleId: "hot", priority: 1, stopIfTrue: false, kind: "expression", expression: "=A1>3",
    ranges: [{ from: range.from, to: range.to }], origin: range.from };
  const store = new ColumnarWorkbookStore({ ...shared,
    sheets: shared.sheets.map(sheet => ({ ...sheet, metadata: { defaultColumnWidth: 8.43, conditionalRules: [rule] } })) });
  store.setCell("s", 1, 1, { value: 7 });
  store.setCell("s", 2, 0, { value: null, formula: "=B2" });
  const view = createWorkbookReadView(store), revision = store.revision;
  const overlay = view.withCandidate("s", 1, 42, { value: "candidate" });
  expect(overlay.owner).not.toBe(view.owner);
  expect(overlay.workbook.sheets[0]!.conditionalRules).toEqual([]);
  expect(view.workbook.sheets[0]!.conditionalRules).toEqual([rule]);
  expect(overlay.getCell("s", 1, 42)?.text).toBe("candidate");
  expect(overlay.readWindow(window).map(c => c.text)).toEqual(["7", "candidate", ""]);
  expect([...overlay.storedCells(range)]).toEqual(overlay.readWindow(window));
  const changed = overlay.withCandidate("s", 1, 1, { value: 9, formula: "=9" })
    .withCandidate("s", 2, 0, { value: null });
  expect(changed.getCell("s", 2, 0)).toBeUndefined();
  expect(changed.readWindow(window).map(c => c.text)).toEqual(["9", "candidate"]);
  expect([...changed.formulaCells()]).toEqual([{ sheetId: "s", row: 1, column: 1, expression: "=9" }]);
  expect(view.readWindow(window).map(c => c.text)).toEqual(["7", ""]);
  expect(store.revision).toBe(revision);
  expect(store.tiles.size).toBe(1);
  expect(store.strings.snapshot()).not.toContain("candidate");
});

it("reads private replacement tiles and new destinations without publishing to the live index", () => {
  const store = new ColumnarWorkbookStore(shared), index = new WorkbookReadIndex(store);
  store.setCell("s", 0, 0, { value: 7 });
  const base = createWorkbookReadView(store, { index });
  const replacement = createColumnarTile(0, 0), destination = createColumnarTile(0, 1);
  writeTileCell(replacement, tileOffset(1, 2), { value: 6 }, store.strings);
  writeTileCell(destination, tileOffset(0, 32), { value: null, formula: "=C2+1" }, store.strings);
  const projected = createWorkbookReadView(store, { index, tiles: new Map([["s.t0.0", replacement], ["s.t0.1", destination]]) });
  expect(projected.getCell("s", 0, 0)).toBeUndefined();
  expect(projected.getCell("s", 0, 32)?.formula?.expression).toBe("=C2+1");
  expect([...projected.formulaCells()]).toEqual([{ sheetId: "s", row: 0, column: 32, expression: "=C2+1" }]);
  expect([...projected.storedCells(range)].map(c => c.column)).toEqual([32, 2]);
  expect(projected.readWindow(window)).toEqual([...projected.storedCells(range)]);
  expect(createWorkbookReadView(store, { index }).regions("s")).toBe(base.regions("s"));
  expect(base.readWindow(window).map(c => c.text)).toEqual(["7"]);
});

it("uses the range-journal winner after editing text back to its imported value, including after reopen", async () => {
  const id = "s.t0.0", text = "Original", runs = [{ text, cssClass: "rich" }];
  const data = { ...shared, strings: ["", text], richTextCells: [{ sheetId: "s", row: 0, column: 0, text, runs }] };
  const source = new ColumnarWorkbookStore(data);
  source.setCell("s", 0, 0, { value: text });
  const store = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId: "rich", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
    chunkIndex: { [id]: { snapshotPath: "chunks/" + id + ".snap.bin" } },
  });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {},
    workbook: { format: "doffi-workbook-chunks", version: 1, data: data as never } }, ".rich{font-weight:bold}");
  await store.commitChunkSnapshot(id, encodeWorkbookTile(source.tiles.get(id)!), 0);
  const open = () => createWorkbookKernelSession({ store, actorId: "reader", clientOptions: { inlineFallback: true } });
  const read = (session: WorkbookKernelSession) => createWorkbookReadView(session.store, {
    untouched: (tile, row, column) => !WorkbookKernelSession.loadedCellVersion(session, tile, row, column),
  }).getCell("s", 0, 0);
  const session = open();
  try {
    await session.open();
    expect(read(session)?.runs).toEqual(runs);
    const area = { ...range, to: range.from };
    expect(await session.replaceAll(area, { text }, "Edited")).toBe(1);
    expect(await session.replaceAll(area, { text: "Edited" }, text)).toBe(1);
    await session.ensureChunksLoaded([id]);
    expect(read(session)?.text).toBe(text);
    expect(read(session)?.runs).toBeUndefined();
    await session.flush();
  } finally { await session.dispose(); }
  const reopened = open();
  try {
    await reopened.open();
    expect(reopened.store.tiles.get(id)?.clocks.has(0)).toBe(false);
    expect(WorkbookKernelSession.loadedCellVersion(reopened, id, 0, 0)).toBeDefined();
    expect(read(reopened)?.text).toBe(text);
    expect(read(reopened)?.runs).toBeUndefined();
  } finally { await reopened.dispose(); }
});
