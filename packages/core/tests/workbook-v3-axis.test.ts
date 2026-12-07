import { describe, expect, it } from "vitest";
import { ColumnarWorkbookStore } from "../src/workbook-v3/columnar-store.js";
import type { WorkbookV3SharedData } from "../src/workbook-v3/types.js";

function store(rows = 1048576): ColumnarWorkbookStore {
  return new ColumnarWorkbookStore({ sheets: [{ sheetId: "s", name: "S", rowCount: rows, columnCount: 16384, tileIds: [], defaultRowHeight: 20, defaultColumnWidth: 64, metadata: { frozen: { rows: 2, columns: 1 } } }], strings: [""], styles: [null], dateSystem: "1900" } as WorkbookV3SharedData);
}
describe("Worker-owned axis projections", () => {
  it("reaches the last millionth row without transferring full axis arrays", () => {
    const engine = store(), metrics = engine.querySheetAxisMetrics("s");
    expect(metrics.totalHeight).toBe(1048576 * 20);
    expect(metrics.totalWidth).toBe(16384 * 64);
    expect(engine.queryAxisPosition("s", 1048575, 16383)).toEqual({ top: 1048575 * 20, left: 16383 * 64, height: 20, width: 64 });
    const window = engine.resolveAxisWindow("s", metrics.totalHeight - 200, metrics.totalWidth - 300, 300, 200);
    expect(window.rows).toContain(1048575); expect(window.cols).toContain(16383);
    expect(window.rows.slice(0, 2)).toEqual([0, 1]); expect(window.cols[0]).toBe(0);
    expect(window.rows.length).toBeLessThan(20); expect(window.cols.length).toBeLessThan(10);
  });
  it("skips long zero-size spans and returns precise variable-size offsets", () => {
    const engine = store(100), rows = engine.rowHeights.get("s")!;
    for (let row = 2; row < 95; row++) rows.set(row, 0);
    rows.set(95, 35);
    const window = engine.resolveAxisWindow("s", 0, 0, 100, 90);
    expect(window.rows).toEqual([0, 1, 95, 96]);
    expect(window.rowOffsets).toEqual([0, 20, 40, 75]);
    expect(window.rowHeights).toEqual([20, 20, 35, 20]);
    expect(engine.resolveAxisWindow("s", 0, 0, 0, 0).rows).toEqual([]);
  });
  it("rejects invalid pixels, sheets and coordinates", () => {
    const engine = store(3);
    expect(() => engine.resolveAxisWindow("s", -1, 0, 30, 40)).toThrow();
    expect(() => engine.resolveAxisWindow("s", 0, 0, Infinity, 40)).toThrow();
    expect(() => engine.querySheetAxisMetrics("missing")).toThrow();
    expect(() => engine.queryAxisPosition("s", 3, 0)).toThrow();
  });
});
