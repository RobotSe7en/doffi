import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWorkbookKernelSession, InMemoryWorkbookChunkStore } from "@doffi/core";
import type { WorkbookKernelSession, WorkbookSheet } from "@doffi/core";
import { exportChunkedPackageToXlsx, importXlsxToChunkedPackage } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";
const source = (name = "01-values-text") => new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + name + ".xlsx", import.meta.url)));
async function opened(bytes: Uint8Array = source()) {
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "native-structure", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importXlsxToChunkedPackage(bytes, store, { documentId: "native-structure" });
  const session = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await session.open(); return { session, store };
}
async function twice(initial: Awaited<ReturnType<typeof opened>>, check: (session: WorkbookKernelSession, bytes: Uint8Array) => Promise<void> | void): Promise<void> {
  let current = initial;
  for (let pass = 0; pass < 2; pass++) {
    await current.session.flush(); const bytes = (await exportChunkedPackageToXlsx(current.store)).bytes; await current.session.dispose();
    current = await opened(bytes); await check(current.session, bytes);
  }
  await current.session.dispose();
}
describe("XLSX current structural source and native reopens", () => {
  it("includes empty covered cells in imported merge bounds and keeps them editable after native reopen", async () => {
    const target=await opened(source("03-structure"));
    const check=async(session:WorkbookKernelSession):Promise<void>=>{
      const sheet=session.getStyles().workbook.sheets[0]!;
      expect(sheet.columnCount).toBeGreaterThanOrEqual(4);
      expect((await session.queryAxisPosition(sheet.sheetId,1,3)).width).toBe(0); // Native D is hidden, but remains an addressable covered cell.
      expect((sheet.metadata as unknown as WorkbookSheet).merges).toContainEqual({from:{row:1,column:1},to:{row:1,column:3}});
    };
    await check(target.session);
    await target.session.setCell(target.session.getStyles().workbook.sheets[0]!.sheetId,2,3,{value:"merge extent"});
    await twice(target,async(session)=>{await check(session);expect((await session.getCell(session.getStyles().workbook.sheets[0]!.sheetId,2,3)).value).toBe("merge extent");});
  });
  it("creates native sheet parts, relationships and names with editable cells/formulas/styles", async () => {
    const target = await opened(), s = target.session, first = s.getStyles().workbook.sheets[0]!;
    await s.setCell(first.sheetId, 0, 0, { value: 7 });
    const added = await s.addSheet("新增工作表");
    await s.setCells([{ sheetId: added, row: 0, column: 0, cell: { value: 5, styleId: Math.min(1, s.getStyles().workbook.styles.length - 1) } }, { sheetId: added, row: 0, column: 1, cell: { value: null, formula: "=A1*2" } }, { sheetId: added, row: 1, column: 1, cell: { value: null, formula: "='" + first.name.replace(/'/g, "''") + "'!A1" } }]);
    await s.renameSheet(first.sheetId, "原始 表");
    await twice(target, async (next, bytes) => {
      expect(next.getStyles().workbook.sheets.map(sheet => sheet.name)).toEqual(["原始 表", "新增工作表"]);
      const sheet = next.getStyles().workbook.sheets[1]!;
      expect(sheet.rowCount).toBe(1000); expect(sheet.columnCount).toBe(26);
      expect((await next.getCell(sheet.sheetId, 0, 1)).formula).toBe("=A1*2"); expect((await next.getCell(sheet.sheetId, 0, 1)).value).toBe(10);
      expect((await next.getCell(sheet.sheetId, 1, 1)).formula).toBe("='原始 表'!A1");
      expect((await next.getCell(sheet.sheetId, 0, 0)).styleId).toBe(1);
      expect(Object.keys(unzipSync(bytes)).filter(path => /worksheets\/.*\.xml$/.test(path))).toHaveLength(2);
    });
  });
  it("deletes native sheets and restores populated deleted sheets through undo before export", async () => {
    for (const undo of [false, true]) {
      const target = await opened(), s = target.session, first = s.getStyles().workbook.sheets[0]!;
      await s.setCell(first.sheetId, 2, 0, { value: "恢复数据𠀀" }); await s.addSheet("保留页");
      await s.deleteSheet(first.sheetId); if (undo) await s.undo();
      await twice(target, async (next, bytes) => {
        expect(next.getStyles().workbook.sheets.map(sheet => sheet.name)).toEqual(undo ? [first.name, "保留页"] : ["保留页"]);
        if (undo) expect((await next.getCell(next.getStyles().workbook.sheets[0]!.sheetId, 2, 0)).value).toBe("恢复数据𠀀");
        expect(Object.keys(unzipSync(bytes)).filter(path => /worksheets\/.*\.xml$/.test(path))).toHaveLength(undo ? 2 : 1);
      });
    }
  });
  it("persists merge/unmerge and frozen panes without rebuilding unrelated native parts", async () => {
    const target = await opened(), s = target.session, first = s.getStyles().workbook.sheets[0]!, original = unzipSync(source());
    await s.mergeCells({ sheetId: first.sheetId, from: { row: 2, column: 2 }, to: { row: 3, column: 3 } }, { coveredContent: "clear" }); await s.setFreeze(first.sheetId, 1, 1);
    await twice(target, (next, bytes) => {
      const metadata = next.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet;
      expect(metadata.merges).toContainEqual({ from: { row: 2, column: 2 }, to: { row: 3, column: 3 } }); expect(metadata.frozen).toEqual({ rows: 1, columns: 1 });
      expect(unzipSync(bytes)["xl/styles.xml"]).toEqual(original["xl/styles.xml"]);
    });
    const cleared = await opened(); const sheet = cleared.session.getStyles().workbook.sheets[0]!.sheetId;
    await cleared.session.mergeCells({ sheetId: sheet, from: { row: 2, column: 2 }, to: { row: 3, column: 3 } }, { coveredContent: "clear" }); await cleared.session.unmergeCells({ sheetId: sheet, from: { row: 2, column: 2 }, to: { row: 3, column: 3 } }); await cleared.session.setFreeze(sheet, 1, 1); await cleared.session.setFreeze(sheet, 0, 0);
    await twice(cleared, next => { const metadata = next.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet; expect(metadata.merges).toHaveLength(0); expect(metadata.frozen).toEqual({ rows: 0, columns: 0 }); });
  });
  it("shifts native coordinates/formulas while retaining untouched rich runs", async () => {
    const files = unzipSync(source()), part = "xl/worksheets/sheet1.xml", rich = '<is><r><rPr><b/></rPr><t>保留富文本𠀀</t></r></is>';
    files[part] = strToU8(strFromU8(files[part]!).replace(/<c\b([^>]*\br="A1"[^>]*)>[\s\S]*?<\/c>/, '<c t="inlineStr">' + rich + '</c>'));
    const target = await opened(zipSync(files)), s = target.session, sheet = s.getStyles().workbook.sheets[0]!.sheetId;
    await s.setCell(sheet, 1, 1, { value: null, formula: "=A1" }); await s.insertRows(sheet, 0); await s.insertColumns(sheet, 0);
    await twice(target, async (next, bytes) => { const id = next.getStyles().workbook.sheets[0]!.sheetId; expect((await next.getCell(id, 1, 1)).value).toBe("保留富文本𠀀"); expect((await next.getCell(id, 2, 2)).formula).toBe("=B2"); expect(strFromU8(unzipSync(bytes)[part]!)).toContain(rich); });
  });
  it("deletes rows and columns with current formulas and one-step undo semantics", async () => {
    const target = await opened(), s = target.session, sheet = s.getStyles().workbook.sheets[0]!.sheetId;
    await s.setCells([{ sheetId: sheet, row: 0, column: 0, cell: { value: 5 } }, { sheetId: sheet, row: 1, column: 0, cell: { value: 7 } }, { sheetId: sheet, row: 2, column: 1, cell: { value: null, formula: "=A2" } }]);
    await s.deleteRows(sheet, 0); expect((await s.getCell(sheet, 1, 1)).formula).toBe("=A1");
    await s.deleteColumns(sheet, 0); await s.undo();
    await twice(target, async next => { const id = next.getStyles().workbook.sheets[0]!.sheetId; expect((await next.getCell(id, 0, 0)).value).toBe(7); expect((await next.getCell(id, 1, 1)).formula).toBe("=A1"); });
  });
  it("refreshes derived shared-string counts after structural deletion while retaining native string bytes", async () => {
    const files = unzipSync(source()), strings = strFromU8(files["xl/sharedStrings.xml"]!);
    files["xl/sharedStrings.xml"] = strToU8(strings.replace("<sst ", '<sst count="3" '));
    const target = await opened(zipSync(files)); await target.session.deleteRows(target.session.getStyles().workbook.sheets[0]!.sheetId, 5);
    await twice(target, (_next, bytes) => { const current = strFromU8(unzipSync(bytes)["xl/sharedStrings.xml"]!); expect(current).toContain('count="0"'); expect(current.slice(current.indexOf("<si>"))).toBe(strings.slice(strings.indexOf("<si>"))); });
  });
  it("updates defined-name expressions when renaming a native sheet", async () => {
    const target = await opened(source("04-formulas-names")), s = target.session, sheet = s.getStyles().workbook.sheets[0]!;
    const before = s.getStyles().workbook.definedNames as unknown as { name: string; expression: string }[];
    await s.renameSheet(sheet.sheetId, "新名称");
    const expected = s.getStyles().workbook.definedNames as unknown as { name: string; expression: string }[];
    await twice(target, next => { const names = next.getStyles().workbook.definedNames as unknown as { name: string; expression: string }[]; expect(names.map(name => [name.name, name.expression])).toEqual(expected.map(name => [name.name, name.expression])); expect(names).toHaveLength(before.length); });
  });
  it.each(["05-native-table", "06-rules-validation", "07-three-charts", "08-images-shapes", "09-classic-notes", "10-modern-threads"])("retains adjacent native %s objects after leading row/column shifts", async name => {
    const target = await opened(source(name)), s = target.session, first = s.getStyles().workbook.sheets[0]!;
    await s.insertRows(first.sheetId, 0); await s.insertColumns(first.sheetId, 0);
    await twice(target, (next, bytes) => { expect(next.getStyles().workbook.sheets[0]!.name).toBe(first.name); expect(bytes.length).toBeGreaterThan(1000); });
  });
  it("edits native table columns and headers rather than exporting inconsistent table widths", async () => {
    const target = await opened(source("05-native-table")), s = target.session, first = s.getStyles().workbook.sheets[0]!, table = (first.metadata as unknown as WorkbookSheet).tables![0]!;
    await s.insertColumns(first.sheetId, table.range.from.column + 1);
    await twice(target, next => { const table = (next.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables![0]!; expect(table.columns.length).toBe(table.range.to.column - table.range.from.column + 1); expect(table.columns.some(column => /^Column/.test(column.name))).toBe(true); });
  });
});

it("rewrites calculated and total table formulas through axis, rename and deletion native reopens", async () => {
  const files = unzipSync(source("05-native-table")), part = Object.keys(files).find(path => /^xl\/tables\/[^/]+\.xml$/.test(path))!;
  // The first native column owns a label. Replace it with the formula
  // source so the synthetic total has exactly one definition.
  const tableXml = strFromU8(files[part]!).replace(/totalsRowLabel="[^"]*"/, 'totalsRowFunction="custom"').replace(/<tableColumn\b([^>]*?)(?:\/>|>[\s\S]*?<\/tableColumn>)/, '<tableColumn$1><calculatedColumnFormula>A2*2</calculatedColumnFormula><totalsRowFormula>SUM(A2:A4)</totalsRowFormula></tableColumn>');
  files[part] = strToU8(tableXml);
  const target = await opened(zipSync(files)), s = target.session, first = s.getStyles().workbook.sheets[0]!;
  await s.insertColumns(first.sheetId, 0);
  const check = (next: WorkbookKernelSession): void => {
    const column = (next.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables![0]!.columns[0]!;
    expect(column.calculatedFormula).toBe("=(B2*2)"); expect(column.totalFormula).toBe("=SUM(B2:B4)");
  };
  check(s); await twice(target, check);
  const seeded = await opened(source("05-native-table")); await seeded.session.addSheet("Data"); await seeded.session.flush();
  const native = unzipSync((await exportChunkedPackageToXlsx(seeded.store)).bytes); await seeded.session.dispose();
  native[part] = strToU8(tableXml.replace("A2*2", "'Data'!A2*2").replace("SUM(A2:A4)", "SUM('Data'!A2:A4)"));
  const renamed = await opened(zipSync(native)), r = renamed.session, dataId = r.getStyles().workbook.sheets.find(sheet => sheet.name === "Data")!.sheetId;
  await r.renameSheet(dataId, "Renamed Data");
  const column = (r.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables![0]!.columns[0]!;
  expect(column.calculatedFormula).toBe("=('Renamed Data'!A2*2)"); expect(column.totalFormula).toBe("=SUM('Renamed Data'!A2:A4)");
  await r.flush(); const renamedBytes = (await exportChunkedPackageToXlsx(renamed.store)).bytes; await r.dispose();
  const deleted = await opened(renamedBytes), d = deleted.session;
  expect((d.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables![0]!.columns[0]!.calculatedFormula).toBe("=('Renamed Data'!A2*2)");
  await d.deleteSheet(d.getStyles().workbook.sheets.find(sheet => sheet.name === "Renamed Data")!.sheetId);
  await twice(deleted, next => {
    const column = (next.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables![0]!.columns[0]!;
    expect(column.calculatedFormula).toBe("=(#REF!*2)"); expect(column.totalFormula).toBe("=SUM(#REF!)");
  });
});
it("refreshes sst count when deleting the string-bearing first worksheet", async () => {
  const target = await opened(), s = target.session, first = s.getStyles().workbook.sheets[0]!;
  expect(strFromU8(unzipSync(source())["xl/worksheets/sheet1.xml"]!)).toContain('t="s"');
  await s.addSheet("Survivor"); await s.deleteSheet(first.sheetId);
  await twice(target, (next, bytes) => { expect(next.getStyles().workbook.sheets.map(sheet => sheet.name)).toEqual(["Survivor"]); expect(strFromU8(unzipSync(bytes)["xl/sharedStrings.xml"]!)).toContain('count="0"'); });
});
