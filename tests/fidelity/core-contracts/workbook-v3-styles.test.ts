import { expect, it, vi } from "vitest";
import { readWorkbookV3Styles } from "../../../packages/core/src/workbook/columnar/workbook-session.js";
import { StyleTokensSchema } from "../../../packages/core/src/chunk-package/schema.js";
import type { ChunkStyleTokens } from "../../../packages/core/src/chunk-package/schema.js";
import { InMemoryWorkbookChunkStore } from "../../../packages/core/src/workbook/columnar/storage.js";

const shared = { dateSystem: "1900", sheets: [{ sheetId: "s", name: "Actual 500k", rowCount: 500000, columnCount: 20, tileIds: Array.from({ length: 1954 }, (_, index) => "s.t" + index + ".0") }], strings: ["", ...Array.from({ length: 10000 }, (_, index) => "中文" + index)], styles: [null] };
const tokens = (): ChunkStyleTokens => ({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: shared } });
it("reads typed workbook semantics without reparsing or cloning the complete style catalog", () => {
  const source = tokens(), parse = vi.spyOn(StyleTokensSchema, "parse");
  try {
    const result = readWorkbookV3Styles(source);
    expect(result).toBe(source.workbook!.data); expect(result.strings).toBe(shared.strings); expect(result.sheets[0]!.tileIds).toBe(shared.sheets[0]!.tileIds);
    expect(parse).not.toHaveBeenCalled();
  } finally { parse.mockRestore(); }
});
it("keeps format/version guards and workbook semantic checks", () => {
  for (const workbook of [undefined, { format: "other", version: 1, data: shared }, { format: "doffi-workbook-chunks", version: 2, data: shared }]) expect(() => readWorkbookV3Styles({ ...tokens(), workbook } as unknown as ChunkStyleTokens)).toThrow();
  for (const data of [{ ...shared, strings: ["invalid"] }, { ...shared, dateSystem: "other" }, { ...shared, sheets: [] }, { ...shared, sheets: [{ ...shared.sheets[0], rowCount: 1048577 }] }, { ...shared, sheets: [{ ...shared.sheets[0], tileIds: null }] }]) expect(() => readWorkbookV3Styles({ ...tokens(), workbook: { format: "doffi-workbook-chunks", version: 1, data } } as unknown as ChunkStyleTokens)).toThrow();
});
it("still rejects nonfinite, executable and unknown incoming style values at the store boundary", async () => {
  const store = new InMemoryWorkbookChunkStore();
  for (const value of [{ ...tokens(), unknown: true }, { ...tokens(), workbook: { ...tokens().workbook, data: { ...shared, injected: Infinity } } }, { ...tokens(), workbook: { ...tokens().workbook, data: { ...shared, injected: () => 1 } } }]) await expect(store.writeStyles(value as unknown as ChunkStyleTokens, "")).rejects.toThrow();
});
