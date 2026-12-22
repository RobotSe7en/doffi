import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, createWorkbookNumberFormatter, resolveWorkbookDisplayLocale } from "@doffi/core";
import type { WorkbookKernelSession, WorkbookMetadata, WorkbookSheet } from "@doffi/core";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";
const source = (name: string) => new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + name + ".xlsx", import.meta.url)));
const empty = (id = "xlsx-fidelity") => new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: id, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
const text = (files: Record<string, Uint8Array>, path: string) => strFromU8(files[path]!);
async function open(bytes: Uint8Array, id = "xlsx-fidelity"): Promise<WorkbookKernelSession> { const store = empty(id); await importXlsxToChunkedPackage(bytes, store, { documentId: id }); const s = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await s.open(); return s; }
async function twice(bytes: Uint8Array, check: (bytes: Uint8Array, s: WorkbookKernelSession) => Promise<void> | void, edit?: (s: WorkbookKernelSession) => Promise<void>): Promise<void> {
  for (let pass = 0; pass < 2; pass++) {
    const store = empty("xlsx-fidelity-" + pass); await importXlsxToChunkedPackage(bytes, store, { documentId: "xlsx-fidelity-" + pass }); const s = createWorkbookKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await s.open();
    try { if (pass === 0) { const sheet = s.getStyles().workbook.sheets[0]!.sheetId, before = await s.getCell(sheet, 4, 20); await s.setCell(sheet, 4, 20, { value: "相邻单元格𠀀" }); await s.undo(); expect((await s.getCell(sheet, 4, 20)).value).toBe(before.value); await s.redo(); await edit?.(s); } await s.flush(); bytes = (await exportChunkedPackageToXlsx(store)).bytes; } finally { await s.dispose(); }
    const next = await open(bytes, "xlsx-check-" + pass); try { await check(bytes, next); } finally { await next.dispose(); }
  }
}
const metadata = (s: WorkbookKernelSession) => s.getStyles().workbook.nativeMetadata as unknown as WorkbookMetadata;

describe("Workbook v3 native fidelity, edited source and double reopen", () => {
  it.each([false, true])("reads ISO date cells and Excel differential styles with date1904=%s", async mac => {
    const files = unzipSync(source("06-rules-validation"));
    const book = "xl/workbook.xml", styles = "xl/styles.xml", sheet = "xl/worksheets/sheet1.xml";
    const revision = 'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{D64711D4-6EF8-4580-A7DD-B7D08E14BA6F}"';
    files[book] = strToU8(text(files, book).replace('date1904="0"', 'date1904="' + Number(mac) + '"')
      .replace('calcMode="auto"', 'calcMode="autoNoTable" iterate="1" iterateCount="100" iterateDelta="0.001"'));
    files[styles] = strToU8(text(files, styles).replace('builtinId="0"', revision)
      .replace('patternType="solid"><fgColor rgb="FFFFC7CE"', '><bgColor rgb="FFFFC7CE"'));
    const raw = text(files, sheet).replace('<dataValidation type=', '<dataValidation ' + revision + ' type=');
    const date = mac ? "1904-01-01" : "1900-02-29";
    const dated = (iso: string) => strToU8(raw.replace('<c r="A2"><v>10</v>', '<c r="A2" t="d"><v>' + iso + '</v>'));
    files[sheet] = dated(date + "T12:00:00Z");
    await twice(zipSync(files), async (bytes, s) => {
      const id = s.getStyles().workbook.sheets[0]!.sheetId, output = unzipSync(bytes);
      expect((await s.getCell(id, 1, 0)).value).toBe(mac ? 0.5 : 60.5);
      expect((await s.getCell(id, 1, 1)).value).toBe(mac ? 1 : 121);
      expect(text(output, book)).toContain('calcMode="autoNoTable"');
      expect(text(output, book)).toContain('iterate="1"');
      expect(output[styles]).toEqual(files[styles]);
      expect(text(output, sheet)).toContain("D64711D4");
    }, async s => {
      const id = s.getStyles().workbook.sheets[0]!.sheetId;
      expect(s.getStyles().workbook.iterationEnabled).toBe(true);
      await s.setCell(id, 1, 1, { value: null, formula: "=A2*2" });
      await s.setCell(id, 1, 1, { value: null, formula: "=B2+1" });
      expect((await s.getCell(id, 1, 1)).value).toBeNull();
      await expect(s.recalculate()).rejects.toThrow(/circular/);
      await s.undo();
      expect((await s.getCell(id, 1, 1)).formula).toBe("=A2*2");
    });
    files[sheet] = dated("2025-02-29");
    await expect(open(zipSync(files))).rejects.toThrow(/calendar day/);
  });
  it.each(["11-print-layout", "14-preserved-formulas", "15-ten-thousand-rows", "16-sparse-far-cell"])("covers the independent source missing from the original roundtrip matrix: %s", async name => {
    const bytes = source(name), original = unzipSync(bytes), before = await open(bytes), sheets = before.getStyles().workbook.sheets; await before.dispose();
    await twice(bytes, (output, s) => { expect(s.getStyles().workbook.sheets.map(v => [v.name, v.rowCount, v.columnCount])).toEqual(sheets.map(v => [v.name, Math.max(v.rowCount, 5), Math.max(v.columnCount, 21)])); const parts = unzipSync(output); for (const [path, value] of Object.entries(original)) if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(path) && path !== "xl/workbook.xml") expect(parts[path], path).toEqual(value); if (name === "15-ten-thousand-rows") expect(s.getStyles().workbook.sheets[0]!.rowCount).toBeGreaterThanOrEqual(10000); if (name === "16-sparse-far-cell") expect(s.getStyles().workbook.sheets[0]!.rowCount).toBeGreaterThan(10000); });
  });
  it("keeps 1900 leap-day serials and resolves format, host, document, then zh-CN locales", async () => {
    const formatter = createWorkbookNumberFormatter({ dateSystem: "1900", hostLocale: "en-US", documentLocale: "de-DE" });
    try { const result = formatter.format(60, { code: "yyyy-mm-dd" }); expect(result.kind === "parts" && result.parts.map(p => "text" in p ? p.text : "").join("")).toBe("1900-02-29"); expect(formatter.format(60, { code: "[$-804]yyyy-mm-dd" })).toMatchObject({ locale: "zh-CN", localeSource: "format" }); expect(formatter.format(60, { code: "yyyy-mm-dd" })).toMatchObject({ locale: "en-US", localeSource: "host" }); } finally { formatter.dispose(); }
    expect(resolveWorkbookDisplayLocale({ documentLocale: "de-DE" })).toMatchObject({ locale: "de-DE", source: "document" }); expect(resolveWorkbookDisplayLocale()).toMatchObject({ locale: "zh-CN", source: "default" });
    await twice(source("02-styles-dates"), async (_bytes, s) => { expect(s.getStyles().workbook.dateSystem).toBe("1900"); const sheet = s.getStyles().workbook.sheets[0]!.sheetId; expect((await s.getCell(sheet, 20, 0)).value).toBe(59); expect((await s.getCell(sheet, 21, 0)).value).toBe(60); expect((await s.getCell(sheet, 22, 0)).value).toBe(61); }, async s => { const sheet = s.getStyles().workbook.sheets[0]!.sheetId; await s.setCells([59, 60, 61].map((value, i) => ({ sheetId: sheet, row: 20 + i, column: 0, cell: { value, styleId: 3 } }))); });
  });
  it("recalculates dependencies, keeps outside sort formulas stationary, follows cut fragments and persists filtering/hidden widths", async () => {
    let expectedWidth: number | undefined;
    await twice(source("01-values-text"), async (_bytes, s) => { const sheet = s.getStyles().workbook.sheets[0]!.sheetId; expect((await s.getCell(sheet, 1, 5)).formula).toContain("A6"); expect((await s.getCell(sheet, 1, 5)).formula).toContain("A3"); expect((await s.getCell(sheet, 1, 6)).formula).toBe("=A2*2"); expect(s.store.measurementColumnWidths.get(sheet)!.get(0)).toBe(expectedWidth); expect(s.store.columnWidths.get(sheet)!.get(0)).toBe(0); }, async s => {
      const sheet = s.getStyles().workbook.sheets[0]!.sheetId; expectedWidth = s.store.measurementColumnWidths.get(sheet)!.get(0);
      await s.setCells([{ sheetId: sheet, row: 1, column: 0, cell: { value: 5 } }, { sheetId: sheet, row: 2, column: 0, cell: { value: 2 } }, { sheetId: sheet, row: 1, column: 5, cell: { value: null, formula: "=SUM(A2:A3)" } }, { sheetId: sheet, row: 1, column: 6, cell: { value: null, formula: "=A2*2" } }]);
      await s.setCell(sheet, 1, 0, { value: 7 }); expect((await s.getCell(sheet, 1, 6)).value).toBe(14); expect((await s.readCalculatedCells()).length).toBeGreaterThan(0);
      await s.sortRange({ sheetId: sheet, from: { row: 1, column: 0 }, to: { row: 2, column: 0 } }, 0); expect((await s.getCell(sheet, 1, 6)).formula).toBe("=A2*2"); expect((await s.getCell(sheet, 1, 0)).value).toBe(2); await s.undo(); await s.redo();
      await s.cutRange({ sheetId: sheet, from: { row: 1, column: 0 }, to: { row: 1, column: 0 } }, { sheetId: sheet, row: 5, column: 0 });
      // The SUM follows moved fragments; the separate formula is reset to assert its address survives sorting.
      await s.setCell(sheet, 1, 6, { value: null, formula: "=A2*2" }); await s.filterRows(sheet, 0, { operator: "gt", value: 3 }); await s.undo(); await s.redo(); await s.clearFilter(sheet); await s.setAxisSize(sheet, "column", 0, 0);
    });
  });
  it("preserves untouched rich runs, named style association, accounting underline, diagonal/pattern/gradient/rotated/vertical cell formats", async () => {
    const parts = unzipSync(source("02-styles-dates")), key = "xl/styles.xml";
    parts[key] = strToU8(text(parts, key).replace('<fonts count="3">', '<fonts count="4">').replace("</fonts>", '<font><u val="doubleAccounting"/><sz val="11"/><name val="Liberation Sans"/></font></fonts>').replace('<fills count="3">', '<fills count="5">').replace("</fills>", '<fill><patternFill patternType="darkTrellis"><fgColor rgb="FF4472C4"/><bgColor rgb="FFFFFF00"/></patternFill></fill><fill><gradientFill degree="35"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="1"><color rgb="FF0000FF"/></stop></gradientFill></fill></fills>').replace('<borders count="2">', '<borders count="3">').replace("</borders>", '<border diagonalUp="1" diagonalDown="1"><diagonal style="double"><color rgb="FF008800"/></diagonal></border></borders>').replace('<cellStyleXfs count="1">', '<cellStyleXfs count="2">').replace("</cellStyleXfs>", '<xf numFmtId="0" fontId="3" fillId="3" borderId="2"/></cellStyleXfs>').replace('<cellXfs count="10">', '<cellXfs count="12">').replace("</cellXfs>", '<xf numFmtId="0" fontId="3" fillId="3" borderId="2" xfId="1" applyAlignment="1"><alignment textRotation="45"/></xf><xf numFmtId="0" fontId="3" fillId="4" borderId="2" xfId="1" applyAlignment="1"><alignment textRotation="255"/></xf></cellXfs>').replace('<cellStyles count="1">', '<cellStyles count="2">').replace("</cellStyles>", '<cellStyle name="FidelityNamed" xfId="1"/></cellStyles>'));
    const sheetKey = "xl/worksheets/sheet1.xml", rich = '<c r="Z1" s="10" t="inlineStr"><is><r><rPr><b/><rFont val="Arial"/></rPr><t>富文本</t></r><r><rPr><i/><rFont val="宋体"/></rPr><t>𠀀😀</t></r></is></c>', vertical = '<c r="AA1" s="11" t="inlineStr"><is><t>竖排</t></is></c>';
    parts[sheetKey] = strToU8(text(parts, sheetKey).replace(/(<row r="1"[^>]*>)([\s\S]*?)(<\/row>)/, "$1$2" + rich + vertical + "$3"));
    await twice(zipSync(parts), (bytes, s) => { const output = unzipSync(bytes); expect(output[key]).toEqual(parts[key]); expect(text(output, sheetKey)).toContain(rich); expect(text(output, sheetKey)).toContain(vertical); expect(s.getStyles().workbook.richTextCells!.some(c => c.text === "富文本𠀀😀")).toBe(true); });
  });
  it.each(["05-native-table", "06-rules-validation", "08-images-shapes"])("preserves native table/rules/drawing parts after an unrelated cell edit: %s", async name => {
    let bytes = source(name); const parts = unzipSync(bytes);
    if (name === "08-images-shapes") { const drawing = "xl/drawings/drawing1.xml", gradient = '<a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill>'; parts[drawing] = strToU8(text(parts, drawing).replace(/<a:solidFill>[\s\S]*?<\/a:solidFill>/, gradient)); bytes = zipSync(parts); }
    await twice(bytes, async (output, s) => { const files = unzipSync(output); for (const [path, value] of Object.entries(parts)) if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(path) && path !== "xl/workbook.xml") expect(files[path], path).toEqual(value); const sheet = s.getStyles().workbook.sheets[0]!.sheetId; if (name === "05-native-table") expect((s.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).tables!.length).toBeGreaterThan(0); if (name === "06-rules-validation") { expect((await s.readConditionalRules(sheet, [{row:1,column:0}])).cells[0]!.conditional.length).toBeGreaterThan(0); await s.readVisualRules(sheet, [{ row: 1, column: 0 }]); } });
  });
  it("retains legacy/x14 data bars, color scales and icon sets exactly while updating ordinary cells", async () => {
    const parts = unzipSync(source("06-rules-validation")), key = "xl/worksheets/sheet1.xml";
    const legacy = '<conditionalFormatting sqref="Q1:Q4"><cfRule type="dataBar" priority="90"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF4472C4"/></dataBar></cfRule><cfRule type="iconSet" priority="91"><iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule></conditionalFormatting>';
    const x14 = '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:conditionalFormatting><x14:cfRule type="dataBar" priority="92" id="{11223344-1122-3344-5566-778899AABBCC}"><x14:dataBar minLength="0" maxLength="100" negativeBarColorSameAsPositive="1" axisPosition="none"><x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:fillColor rgb="FF00AA00"/></x14:dataBar></x14:cfRule><xm:sqref>R1:R4</xm:sqref></x14:conditionalFormatting><x14:conditionalFormatting><x14:cfRule type="iconSet" priority="93" id="{21223344-1122-3344-5566-778899AABBCC}"><x14:iconSet iconSet="3Stars"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>33</xm:f></x14:cfvo><x14:cfvo type="percent"><xm:f>67</xm:f></x14:cfvo></x14:iconSet></x14:cfRule><xm:sqref>S1:S4</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>';
    parts[key] = strToU8(text(parts, key).replace("</worksheet>", legacy + x14 + "</worksheet>"));
    await twice(zipSync(parts), async (bytes, s) => { const doc = text(unzipSync(bytes), key); expect(doc).toContain(legacy); expect(doc).toContain(x14); for (const scale of text(parts, key).match(/<cfRule type="colorScale"[\s\S]*?<\/cfRule>/g) ?? []) expect(doc).toContain(scale); const sheetMetadata = s.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet; expect(sheetMetadata.conditionalRules!.filter((rule) => rule.kind === "colorScale")).toHaveLength(2); const defs = s.getStyles().workbook.visualRules!; expect(defs.filter(r => r.kind === "dataBar").map(r => r.dialect)).toEqual(expect.arrayContaining(["legacy", "x14"])); expect(defs.filter(r => r.kind === "iconSet").map(r => r.dialect)).toEqual(expect.arrayContaining(["legacy", "x14"])); await s.readVisualRules(s.getStyles().workbook.sheets[0]!.sheetId, [{ row: 0, column: 16 }]); });
  });
  it("keeps literal chart vectors, axis semantics, negative pies and invertIfNegative while refreshing references", async () => {
    const parts = unzipSync(source("07-three-charts")), literal = '<c:numLit><c:formatCode>0.00</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>-7</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt><c:pt idx="2"><c:v>8</c:v></c:pt></c:numLit>';
    for (const key of Object.keys(parts).filter(k => /^xl\/charts\/chart\d+\.xml$/.test(k))) parts[key] = strToU8(text(parts, key).replace(/<c:numRef>[\s\S]*?<\/c:numRef>/g, literal).replace(/<c:axPos val="b"\/>/g, '<c:axPos val="t"/>').replace(/<c:crosses val="autoZero"\/>/g, '<c:crossesAt val="1"/>').replace(/(<c:barChart>[\s\S]*?<c:ser>)/, '$1<c:invertIfNegative val="1"/>'));
    await twice(zipSync(parts), (bytes, s) => { const files = unzipSync(bytes); for (const key of Object.keys(parts).filter(k => /^xl\/charts\/chart\d+\.xml$/.test(k))) { expect(text(files, key)).toContain(literal); if (text(parts, key).includes("<c:axPos")) { expect(text(files, key)).toContain('<c:axPos val="t"/>'); expect(text(files, key)).toContain('<c:crossesAt val="1"/>'); } if (text(parts,key).includes("<c:barChart>")) expect(text(files, key)).toContain('<c:invertIfNegative val="1"/>'); } expect(metadata(s).charts!.every(c => "kind" in c.series[0]!.values && c.series[0]!.values.kind === "literal")).toBe(true); });
  });
  it("preserves conflicting VML/commentPr note boxes and inconsistent modern threads with needs_reanchor", async () => {
    const parts = unzipSync(source("09-classic-notes")), comment = "xl/comments/comment1.xml";
    parts[comment] = strToU8(text(parts, comment).replace("</comment>", '<commentPr autoFill="0" autoScale="0"><anchor moveWithCells="1" sizeWithCells="0"><from xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><col>6</col><colOff>0</colOff><row>4</row><rowOff>0</rowOff></from><to xmlns="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><col>9</col><colOff>0</colOff><row>8</row><rowOff>0</rowOff></to></anchor></commentPr></comment>'));
    await twice(zipSync(parts), (bytes, s) => { const files = unzipSync(bytes); expect(files[comment]).toEqual(parts[comment]); expect(files["xl/drawings/comments.vml"]).toEqual(parts["xl/drawings/comments.vml"]); const annotations = metadata(s).comments!; expect(annotations.some(c => c.format === "classic" && c.boxSource === "vml" && c.commentPrBox && c.boxDifferences?.includes("anchor"))).toBe(true); });
    const modern = unzipSync(source("10-modern-threads")), key = "xl/threadedComments/threadedComment1.xml"; modern[key] = strToU8(text(modern, key).replace('ref="B2" dT="2026-11-04T08:01', 'ref="C3" dT="2026-11-04T08:01'));
    await twice(zipSync(modern), (bytes, s) => { expect(unzipSync(bytes)[key]).toEqual(modern[key]); expect(JSON.stringify(metadata(s))).toContain("needs_reanchor"); });
  });
});
