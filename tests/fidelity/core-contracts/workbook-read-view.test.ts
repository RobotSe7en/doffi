import { expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, createColumnarTile } from "../../../packages/core/src/workbook/columnar/index.js";
import { createWorkbookReadView, WorkbookReadIndex } from "../../../packages/core/src/workbook/columnar/read-view.js";
import * as tile from "../../../packages/core/src/workbook/columnar/tile.js";

function createStore(tileIds: string[] = []) {
  return new ColumnarWorkbookStore({ dateSystem: "1900", sheets: [
    { sheetId: "s", name: "Sheet1", rowCount: 1024, columnCount: 96, tileIds },
    { sheetId: "s.t0", name: "Sheet2", rowCount: 8, columnCount: 8, tileIds: [] },
  ], strings: [""], styles: [null, { cssClass: "shade" }] });
}
const full = { sheetId: "s", from: { row: 0, column: 0 }, to: { row: 1048575, column: 16383 } };

it("scans unsorted column-major planes in clipped row order without decoding blanks", () => {
  const store = createStore();
  const coordinates = [[256, 32], [255, 32], [256, 31], [255, 31], [254, 33], [256, 33], [255, 0]] as const;
  for (const [row, column] of coordinates) store.setCell("s", row, column, { value: row * 100 + column });
  store.setCell("s.t0", 0, 0, { value: 1000 });
  store.setCell("s", 254, 31, { value: null, styleId: 1 });
  const view = createWorkbookReadView(store), decode = vi.spyOn(tile, "readTileCell");
  const area = { ...full, from: { row: 254, column: 31 }, to: { row: 256, column: 32 } };
  try {
    expect([...view.storedCells(area)].map(cell => cell.text)).toEqual(["25531", "25532", "25631", "25632"]);
    expect(decode).toHaveBeenCalledTimes(4);
    expect(view.readWindow({ sheetId: "s", row: 254, column: 31, rows: 3, columns: 2 }))
      .toEqual([...view.displayCells(area)]);
    expect([...view.displayCells(area)][0]).toMatchObject({ row: 254, column: 31, value: { type: "blank" }, cssClass: "shade" });
    expect([...view.storedCells(full)].map(c => c.text)).toEqual(["25433", "25500", "25531", "25532", "25631", "25632", "25633"]);
  } finally { decode.mockRestore(); }
});

it("uses the smaller of the tile box and resident sheet index for sparse ranges", () => {
  const store = createStore();
  for (let r = 0; r < 30; r++) store.setCell("s", r * 256, r % 2, { value: r });
  const view = createWorkbookReadView(store), reads = vi.spyOn(store.tiles, "get");
  try {
    expect([...view.storedCells({ ...full, to: { row: 1048575, column: 0 } })]).toHaveLength(15);
    expect(reads.mock.calls.length).toBeLessThanOrEqual(30);
    reads.mockClear();
    expect([...view.storedCells({ ...full, to: { row: 0, column: 0 } })]).toHaveLength(1);
    expect(reads).toHaveBeenCalledTimes(1);
  } finally { reads.mockRestore(); }
});

it("distinguishes cold indexed cells from implicit blanks for point, rectangular, formula and full-column reads", () => {
  const store = createStore(["s.t1.0"]), view = createWorkbookReadView(store);
  expect(view.getCell("s", 0, 0)).toBeUndefined();
  expect([...view.storedCells({ ...full, from: { row: 0, column: 32 } })]).toEqual([]);
  for (const read of [
    () => view.getCell("s", 256, 0),
    () => view.readWindow({ sheetId: "s", row: 255, column: 0, rows: 2, columns: 1 }),
    () => [...view.storedCells({ ...full, to: { row: 1048575, column: 0 } })],
    () => [...view.formulaCells()],
  ]) expect(read).toThrowError(expect.objectContaining({ code: "AssetUnavailable" }));
  store.tiles.set("s.t1.0", createColumnarTile(1, 0));
  expect(() => view.assertCurrent()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  expect(createWorkbookReadView(store).getCell("s", 256, 0)).toBeUndefined();
});

it("keeps topology, cell revision, residency and capture identity independent", () => {
  const store = createStore(), index = new WorkbookReadIndex(store);
  let version = 0;
  const read = () => createWorkbookReadView(store, { index, topologyRevision: () => version });
  store.setCell("s", 0, 0, { value: 2 });
  const first = read(), regions = first.regions("s");
  expect(read().owner).not.toBe(first.owner);
  store.setCell("s", 0, 0, { value: 3 });
  const second = read();
  expect(second.regions("s")).toBe(regions);
  expect(second.revision).toBeGreaterThan(first.revision);
  expect(() => first.getCell("s", 0, 0)).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  const iterator = second.storedCells(full);
  expect(iterator.next().done).toBe(false);
  version++;
  expect(() => iterator.next()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  const third = read();
  expect(third.topologyRevision).toBe(1);
  store.tiles.delete("s.t0.0");
  store.evictionVersion++;
  store.tiles.set("s.t0.1", createColumnarTile(0, 1));
  expect(() => third.assertCurrent()).toThrowError(expect.objectContaining({ code: "RevisionConflict" }));
  const fourth = read();
  expect(fourth.revision).toBe(third.revision);
  expect(fourth.residency).toEqual({ size: 1, evictionVersion: 1 });
  expect(fourth.regions("s")).toEqual([{ id: "s.t0.1", tileRow: 0, tileCol: 1 }]);
});

it("separates manual hiding and automatic filters and retains falsey and typed formula caches", () => {
  const store = createStore();
  store.setAxisHidden("s", "row", 2, true);
  store.setRowFiltered("s", 3, true);
  [false, "", 0, "#N/A", null].forEach((value, column) =>
    store.setCell("s", 0, column, { value, formula: "=A2", error: value === "#N/A" }));
  const view = createWorkbookReadView(store);
  store.setRowFiltered("s", 3, false);
  expect([view.manuallyHidden("s", 2), view.filtered("s", 2), view.manuallyHidden("s", 3), view.filtered("s", 3)])
    .toEqual([true, false, false, true]);
  expect([...view.formulaCells()]).toEqual(Array.from({ length: 5 }, (_, column) => ({ sheetId: "s", row: 0, column, expression: "=A2" })));
  expect([...view.storedCells(full)].map(c => [c.value.type, c.formula?.cacheState])).toEqual([
    ["boolean", "imported"], ["text", "imported"], ["number", "imported"], ["error", "imported"], ["blank", "unavailable"],
  ]);
});

it("preserves supplementary text, variation selectors, literal BOMs and line endings across isolated tile reads", () => {
  const store = createStore();
  const samples = ["😀禰󠄀", "\ufeffsource", "plain", "\r\n", "\ufeffagain", "", "中文 Latin 😀禰󠄀 >", "中😀禰󠄀\n字", "😀禰󠄀\n&\r<", "plain text\nwith a tab\t", "x".repeat(32767)];
  for (const [index, value] of samples.entries()) store.setCell("s", 255 + index, 32, { value });
  store.setCell("s.t0", 255, 32, { value: "other" });
  const view = createWorkbookReadView(store);
  const window = { sheetId: "s", row: 255, column: 32, rows: samples.length, columns: 1 };
  expect(view.getCell("s", 255, 32)?.text.length).toBe(5);
  const snapshot = store.strings.snapshot();
  Reflect.set(snapshot, snapshot.indexOf(samples[0]!), "mutated");
  for (let repeat = 0; repeat < 2; repeat++) {
    const cells = view.readWindow(window);
    expect(cells.map(cell => cell.text)).toEqual(samples);
    for (const [i, value] of samples.entries()) {
      expect(view.getCell("s", 255 + i, 32)?.value).toEqual({ type: "text", value });
      // Each projection is detached. A caller cannot mutate the source.
      Reflect.set(cells[i]!, "text", "changed");
      expect(view.getCell("s", 255 + i, 32)?.text).toBe(value);
    }
    expect(view.getCell("s.t0", 255, 32)?.text).toBe("other");
    expect(view.getCell("s", 255, 31)).toBeUndefined();
  }
});

it("shares an unchanged filter snapshot across captures and retains earlier visibility", () => {
  const store = createStore(), index = new WorkbookReadIndex(store);
  store.setRowFiltered("s", 3, true);
  const copy = vi.spyOn(store.filteredRows.get("s")!.words, "slice");
  try {
    const first = createWorkbookReadView(store, { index });
    const second = createWorkbookReadView(store, { index });
    expect(copy.mock.calls.length).toBeLessThanOrEqual(1);
    store.setRowFiltered("s", 3, false);
    expect([first, second, createWorkbookReadView(store, { index })].map(view => view.filtered("s", 3))).toEqual([true, true, false]);
  } finally { copy.mockRestore(); }
});
