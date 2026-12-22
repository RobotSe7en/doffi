import { expect, it } from "vitest";
import { encodeWorkbookTSVCell, parseWorkbookTSV } from "../../../packages/editor/src/editors/workbook/clipboard.js";
it("preserves quoted multiline/tab/quote spreadsheet fields and empty trailing cells", () => {
  const rows = [["中文\tA", 'one"two', "line\nnext", ""], ["plain", "", "last", ""]], tsv = rows.map(row => row.map(encodeWorkbookTSVCell).join("\t")).join("\r\n");
  expect(parseWorkbookTSV(tsv)).toEqual(rows); expect(parseWorkbookTSV(tsv + "\r\n")).toEqual(rows); expect(parseWorkbookTSV("")).toEqual([[""]]);
});
it("rejects incomplete or over-budget clipboard batches before any edit is built", () => { expect(() => parseWorkbookTSV('"unclosed')).toThrow(); expect(() => parseWorkbookTSV('"closed"extra')).toThrow(); expect(() => parseWorkbookTSV("a\tb", 1)).toThrow(); expect(() => parseWorkbookTSV("x".repeat(32768))).toThrow(); });
