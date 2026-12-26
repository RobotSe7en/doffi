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

it.each(["revision", "topology"] as const)("rejects a %s change between chained trailing candidates", change => {
  const store = new ColumnarWorkbookStore({ ...shared, sheets: [{ ...shared.sheets[0]!, tileIds: [] }] });
  let topology = 0;
  const view = createWorkbookReadView(store, { topologyRevision: () => topology })
    .withCandidate("s", 0, 1, { formula: "=1", value: null })
    .withCandidate("s", 0, 2, { formula: "=2", value: null });
  const cells = view.storedCells(range), formulas = view.formulaCells(), complete = view.displayCells(range);
  expect(cells.next().value).toMatchObject({ column: 1 });
  expect(formulas.next().value).toMatchObject({ column: 1 });
  expect(complete.next().value).toMatchObject({ column: 1 });
  expect(complete.next().value).toMatchObject({ column: 2 });
  if (change === "revision") store.setCell("s", 0, 0, { value: 3 });
  else topology++;
  for (const iterator of [cells, formulas, complete])
    expect(() => iterator.next()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
});

it("requires an indexed candidate target to be loaded just like its surrounding range", () => {
  const store = new ColumnarWorkbookStore(shared), view = createWorkbookReadView(store);
  expect(() => view.withCandidate("s", 0, 0, { value: 7 })).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
});

async function sparseSession() {
  const id = "s.t0.0", data = { ...shared, sheets: [{ ...shared.sheets[0]!, rowCount: 40000 }] };
  const store = new InMemoryWorkbookChunkStore({
    formatVersion: 2, documentId: "sparse", kind: "workbook", outline: [], assetIndex: {}, versionVector: {},
    chunkIndex: { [id]: { snapshotPath: "chunks/" + id + ".snap.bin" } },
  });
  const source = new ColumnarWorkbookStore(data);
  source.setCell("s", 0, 0, { value: 17 });
  await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {},
    workbook: { format: "doffi-workbook-chunks", version: 1, data: data as never } }, "");
  await store.commitChunkSnapshot(id, encodeWorkbookTile(source.tiles.get(id)!), 0);
  const session = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } });
  await session.open();
  return session;
}

it("tracks journal-only destinations across fill, cold reads, loading and undo, even with unchanged residency", async () => {
  const session = await sparseSession();
  try {
    const index = new WorkbookReadIndex(session.store), read = () => createWorkbookReadView(session.store, { index });
    const from = { row: 0, column: 0 }, to = { row: 33000, column: 0 }, id = "s.t128.0";
    const end = { sheetId: "s", from: to, to };
    const fill = () => session.fillRange("s", { from, to: from }, { from, to }, { axis: "row", format: "source", mode: "copy" });
    const cold = () => {
      expect(session.getManifest().chunkIndex[id]).toBeUndefined();
      expect(session.store.tiles.has(id)).toBe(false);
      for (const view of [read(), createWorkbookReadView(session.store)]) {
        expect(() => view.getCell("s", to.row, 0)).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
        expect(() => [...view.storedCells(end)]).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
      }
    };
    expect(read().getCell("s", to.row, 0)).toBeUndefined();
    await fill();
    cold();
    const residency = read().residency;
    await session.undo();
    expect(read().residency).toEqual(residency);
    expect(read().getCell("s", to.row, 0)).toBeUndefined();
    expect([...read().storedCells(end)]).toEqual([]);
    await session.redo();
    expect(read().residency).toEqual(residency);
    cold();
    await session.ensureChunksLoaded([id]);
    expect(read().getCell("s", to.row, 0)?.text).toBe("17");
    expect([...read().storedCells(end)].map(c => c.text)).toEqual(["17"]);
    await session.undo();
    expect(read().getCell("s", to.row, 0)).toBeUndefined();
    expect([...read().storedCells(end)]).toEqual([]);
  } finally { await session.dispose(); }
});

it("retires captures when catalog replacement transfers a tile to a new store", async () => {
  const session = await sparseSession();
  try {
    const original = session.store, view = createWorkbookReadView(original);
    const retained = original.tiles.get("s.t0.0");
    expect(view.getCell("s", 0, 0)?.text).toBe("17");
    await session.addSheet("Added");
    expect(session.store).not.toBe(original);
    expect(session.store.tiles.get("s.t0.0")).toBe(retained);
    await session.setCell("s", 0, 0, { value: 23 });
    expect(createWorkbookReadView(session.store).getCell("s", 0, 0)?.text).toBe("23");
    for (const read of [() => view.getCell("s", 0, 0), () => [...view.storedCells(range)], () => createWorkbookReadView(original)])
      expect(read).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  } finally { await session.dispose(); }
});

it.each(["single", "packed"])("keeps unflushed %s writes indexed after range undo and flush", async mode => {
  const session = await sparseSession();
  try {
    const id = "s.t128.0", from = { row: 0, column: 0 }, to = { row: 33000, column: 0 };
    const area = { sheetId: "s", from: to, to };
    const index = new WorkbookReadIndex(session.store);
    const read = () => createWorkbookReadView(session.store, { index });
    const captures = () => [read(), createWorkbookReadView(session.store)];
    expect(read().getCell("s", to.row, 0)).toBeUndefined();
    if (mode === "single") await session.setCell("s", to.row, 0, { value: 99 });
    else await session.setCells(Array.from({ length: 1025 }, (_, offset) => ({
      sheetId: "s", row: 32768 + offset % 256, column: offset >>> 8, cell: { value: 99 },
    })));
    expect(read().getCell("s", to.row, 0)?.text).toBe("99");
    await session.fillRange("s", { from, to: from }, { from, to }, { axis: "row", format: "source", mode: "copy" });
    const covered = read();
    await session.undo();
    expect(session.store.tiles.has(id)).toBe(false);
    expect(session.getManifest().chunkIndex[id]).toBeUndefined();
    expect([...session.changedRangeTileIds()]).not.toContain(id);
    expect(() => covered.assertCurrent()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
    for (const view of captures()) {
      expect(() => view.getCell("s", to.row, 0)).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
      expect(() => [...view.storedCells(area)]).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
      // A neighboring destination of the same inactive fill never had an edit.
      expect(view.getCell("s", 32512, 0)).toBeUndefined();
    }
    await session.ensureChunksLoaded([id]);
    for (const view of captures()) {
      expect(view.getCell("s", to.row, 0)?.value).toEqual({ type: "number", value: 99 });
      expect([...view.storedCells(area)].map(c => c.text)).toEqual(["99"]);
    }
    const beforeFlush = read();
    await session.flush();
    expect(session.getManifest().chunkIndex[id]).toBeDefined();
    expect(() => beforeFlush.assertCurrent()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
    for (const view of captures()) expect(view.getCell("s", to.row, 0)?.text).toBe("99");
  } finally { await session.dispose(); }
});
