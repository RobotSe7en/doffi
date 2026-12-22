import { describe, expect, it } from "vitest";
import { ColumnarWorkbookStore } from "@doffi/core";
import { DecodedWorkbookViewport } from "../../../packages/render/src/workbook/canvas/viewport-decoder.js";
import { workbookScrollbarThumb } from "../../../packages/render/src/workbook/canvas/logical-scroller.js";
function frame(): Uint8Array { const store = new ColumnarWorkbookStore({ sheets: [{ sheetId: "s", name: "S", rowCount: 1048576, columnCount: 16384, tileIds: [] }], styles: [null], strings: [""], dateSystem: "1900" }); store.setCell("s", 0, 0, { value: 42 }); store.setCell("s", 0, 1, { value: "中文😀" }); store.setCell("s", 1, 0, { value: true }); store.setCell("s", 1, 1, { value: "#REF!", error: true }); return store.projectViewport({ sheetId: "s", row: 0, column: 0, rows: 3, columns: 2 }).frame; }
describe("DWV2 Canvas viewport", () => {
  it("uses the original transferred bytes and decodes number/string/boolean/error/blank", () => {
    const bytes = frame(), decoded = new DecodedWorkbookViewport(bytes);
    expect(decoded.cells.buffer).toBe(bytes.buffer); expect(decoded.cells.byteOffset).toBe(bytes.byteOffset + 32);
    expect(decoded.at(0, 0)?.value).toBe(42); expect(decoded.at(0, 1)?.value).toBe("中文😀"); expect(decoded.at(1, 0)?.value).toBe(true); expect(decoded.at(1, 1)?.value).toBe("#REF!"); expect(decoded.at(2, 0)?.value).toBe(null); expect(decoded.at(3, 0)).toBeUndefined();
    new DataView(bytes.buffer).setFloat64(40, 99, true); expect(decoded.at(0, 0)?.value).toBe(99);
  });
  it("accepts owned subarray offsets without realignment/copy", () => { const input = frame(), outer = new Uint8Array(input.length + 5); outer.set(input, 3); const bytes = outer.subarray(3, 3 + input.length), decoded = new DecodedWorkbookViewport(bytes); expect(decoded.cells.buffer).toBe(outer.buffer); expect(decoded.at(0, 0)?.value).toBe(42); });
  it("rejects truncation, out-of-budget shapes, unknown labels and invalid numeric payloads", () => {
    expect(() => new DecodedWorkbookViewport(frame().subarray(0, 31))).toThrow();
    const shape = frame(); new DataView(shape.buffer).setUint32(12, 100001, true); expect(() => new DecodedWorkbookViewport(shape)).toThrow();
    const labels = frame(); new DataView(labels.buffer).setUint32(32 + 24 + 16, 99, true); expect(() => new DecodedWorkbookViewport(labels)).toThrow();
    const numeric = frame(); new DataView(numeric.buffer).setFloat64(40, NaN, true); expect(() => new DecodedWorkbookViewport(numeric)).toThrow();
  });
  it("maps the final million-row offset to a short CSS track with exact endpoints", () => { const total = 1048576 * 20, view = 600, track = 600, first = workbookScrollbarThumb(total, view, track, 0), last = workbookScrollbarThumb(total, view, track, total - view); expect(total).toBeGreaterThan(16777216); expect(first.offset).toBe(0); expect(last.offset + last.size).toBe(track); expect(last.size).toBe(22); expect(workbookScrollbarThumb(100, 600, 600, 0)).toEqual({ size: 600, offset: 0 }); expect(() => workbookScrollbarThumb(Infinity, 1, 1, 0)).toThrow(); });
});
