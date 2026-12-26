import { readFile } from "node:fs/promises";
import { afterEach, describe, expect, it, vi } from "vitest";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../../../packages/office/src/xlsx/chunk-codec/index.js";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession } from "@doffi/core";
import { readDocumentZip } from "../../../packages/office/src/document-zip.js";
import type { WorkbookKernelSession, WorkbookMetadata, WorkbookSheet } from "@doffi/core";
import { decodeUtf8 } from "../../../packages/office/src/ooxml/codecs.js";
const reopenedSessions: WorkbookKernelSession[] = [];
afterEach(async () => { for (const session of reopenedSessions.splice(0)) await session.dispose(); });
async function reopenWorkbook(bytes: Uint8Array, documentId: string): Promise<WorkbookKernelSession> {
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importXlsxToChunkedPackage(bytes, store, { documentId });
  const session = createWorkbookKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } });
  reopenedSessions.push(session); await session.open(); return session;
}
const nativeMetadata = (session: WorkbookKernelSession): WorkbookMetadata => session.getStyles().workbook.nativeMetadata as unknown as WorkbookMetadata;
const source = async (name: string) => new Uint8Array(await readFile(new URL(`../../../examples/xlsx/${name}.xlsx`, import.meta.url)));
describe("native SAX XLSX Tile roundtrip", () => {
    it("exports after rejecting a proposed style and undoing its allocation", async () => {
        const store = new InMemoryWorkbookChunkStore();
        await importXlsxToChunkedPackage(await source("02-styles-dates"), store, { documentId: "workbook" });
        const session = createWorkbookKernelSession({ actorId: "writer", store, clientOptions: { inlineFallback: true } });
        reopenedSessions.push(session);
        await session.open();
        const { sheetId } = session.getStyles().workbook.sheets[0]!, at = { row: 0, column: 0 };
        const before = await session.getCell(sheetId, 0, 0), other = await session.getCell(sheetId, 2, 0);
        await session.formatRanges([{ sheetId, from: at, to: at }], {}, { numberFormatCode: "0.000" });
        const styleId = (await session.getCell(sheetId, 0, 0)).styleId!;
        expect(styleId).toBeGreaterThan(before.styleId!);
        await session.setCell(sheetId, 2, 0, { value: 4, styleId }, { branchId: "sug:format" });
        await session.rejectBranch("sug:format");
        await session.undo();
        await session.flush();
        expect(session.getStyles().workbook.styles).toHaveLength(styleId);
        const { bytes } = await exportChunkedPackageToXlsx(store);
        const reopened = await reopenWorkbook(bytes, "style-reopen");
        expect(await reopened.getCell(sheetId, 0, 0)).toEqual(before);
        expect(await reopened.getCell(sheetId, 2, 0)).toEqual(other);
    });
    for (const name of ["01-values-text", "02-styles-dates", "03-structure", "04-formulas-names", "05-native-table", "06-rules-validation", "07-three-charts", "08-images-shapes", "09-classic-notes", "10-modern-threads", "13-date-1904"]) {
        it(`preserves all native parts for ${name}`, async () => {
            const bytes = await source(name), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: name, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }), result = await importXlsxToChunkedPackage(bytes, store, { documentId: name });
            expect(result.chunkIds.length).toBeGreaterThan(0);
            const exported = await exportChunkedPackageToXlsx(store), original = readDocumentZip(bytes), reopened = readDocumentZip(exported.bytes);
            expect([...reopened.keys()].sort()).toEqual([...original.keys()].sort());
            for (const [path, data] of original)
                expect(reopened.get(path), path).toEqual(data);
            const model = await reopenWorkbook(exported.bytes, name + "-reopen");
            expect(model.getStyles().workbook.sheets.length).toBeGreaterThan(0);
        });
    }
    it("edits formulas, sorts, filters, undoes and reopens current editable OOXML", async () => { const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "edit", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(await source("01-values-text"), store, { documentId: "edit" }); const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "human", store }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 0, 10, { value: 5 }); await session.setCell(sheet.sheetId, 1, 10, { value: 2 }); await session.setCell(sheet.sheetId, 0, 11, { value: null, formula: "=K1*2" }); await session.sortRange({ sheetId: sheet.sheetId, from: { row: 0, column: 10 }, to: { row: 1, column: 11 } }, 10); expect((await session.getCell(sheet.sheetId, 0, 10)).value).toBe(2); await session.undo(); expect((await session.getCell(sheet.sheetId, 0, 10)).value).toBe(5); await session.filterRows(sheet.sheetId, 0, { operator: "ne", value: null }); await session.flush(); await session.dispose(); const exported = await exportChunkedPackageToXlsx(store), model = await reopenWorkbook(exported.bytes, "reopen"); expect((await model.getCell(sheet.sheetId, 0, 10)).value).toBe(5); expect((await model.getCell(sheet.sheetId, 0, 11)).formula).toBe("=K1*2"); });
    it("keeps cut fragments in outside formulas and preserves their addresses during sort", async () => { const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "cut", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(await source("01-values-text"), store, { documentId: "cut" }); const session = createWorkbookKernelSession({ clientOptions: { inlineFallback: true }, actorId: "h", store }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 20, 0, { value: 1 }); await session.setCell(sheet.sheetId, 21, 0, { value: 2 }); await session.setCell(sheet.sheetId, 20, 5, { value: null, formula: "=SUM(A21:A22)" }); await session.cutRange({ sheetId: sheet.sheetId, from: { row: 20, column: 0 }, to: { row: 20, column: 0 } }, { sheetId: sheet.sheetId, row: 25, column: 0 }); const formula = (await session.getCell(sheet.sheetId, 20, 5)).formula!; expect(formula).toContain("A26"); expect(formula).toContain("A22"); await session.undo(); expect((await session.getCell(sheet.sheetId, 20, 5)).formula).toBe("=SUM(A21:A22)"); await session.dispose(); });
    it("rejects malformed XML before any CAS write", async () => { const { zipSync } = await import("fflate"), store = new InMemoryWorkbookChunkStore(), put = vi.spyOn(store, "putAsset"), parts = new Map(readDocumentZip(await source("01-values-text"))), sheet = [...parts.keys()].find(path => /worksheets\/sheet\d+\.xml/.test(path))!; parts.set(sheet, new TextEncoder().encode('<!DOCTYPE x [<!ENTITY x "bad">]><worksheet/>')); await expect(importXlsxToChunkedPackage(zipSync(Object.fromEntries(parts)), store, { documentId: "workbook" })).rejects.toThrow(); expect(put).not.toHaveBeenCalled(); });
    it("preserves edited-cell native attributes and residual child records", async () => { const { patchWorksheetCells } = await import("../../../packages/office/src/xlsx/chunk-codec/patch.js"), xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" cm="3"><v>1</v><extLst><ext uri="test"><native value="keep"/></ext></extLst></c></row></sheetData></worksheet>', patched = patchWorksheetCells(xml, new Map([["0.0", { value: 2 }]])); expect(patched).toContain('cm="3"'); expect(patched).toContain('<v>2</v>'); expect(patched).toContain('<extLst><ext uri="test"><native value="keep"/></ext></extLst>'); });
    it("retains namespace-safe source patching", async () => { const { patchWorksheetCells } = await import("../../../packages/office/src/xlsx/chunk-codec/patch.js"), xml = '<s:worksheet xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><s:sheetData><s:row r="1"><s:c r="A1"><s:v>1</s:v></s:c></s:row></s:sheetData></s:worksheet>', patched = patchWorksheetCells(xml, new Map([["0.1", { value: "中文" }]])); expect(patched).toContain('<s:c r="B1" t="inlineStr">'); expect(decodeUtf8(new TextEncoder().encode(patched))).toBe(patched); });
});
it("exports recalculated dependent caches even when only the input cell has an LWW stamp", async () => { const { zipSync } = await import("fflate"), { patchWorksheetCells } = await import("../../../packages/office/src/xlsx/chunk-codec/patch.js"), parts = new Map(readDocumentZip(await source("01-values-text"))), path = [...parts.keys()].find(path => /worksheets\/sheet\d+\.xml$/.test(path))!; parts.set(path, new TextEncoder().encode(patchWorksheetCells(decodeUtf8(parts.get(path)!), new Map([["0.0", { value: 1 }], ["0.1", { value: 2, formula: "=A1+1" }]])))); const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "derived", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(zipSync(Object.fromEntries(parts)), store, { documentId: "derived" }); const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 0, 0, { value: 99 }); expect((await session.getCell(sheet.sheetId, 0, 1)).value).toBe(100); expect(session.store.tiles.get(sheet.tileIds[0]!)!.clocks.size).toBe(1); await session.flush(); await session.dispose(); const output = await exportChunkedPackageToXlsx(store), reopened = await reopenWorkbook(output.bytes, "derived-reopen"); expect((await reopened.getCell(sheet.sheetId, 0, 1)).value).toBe(100); expect((await reopened.getCell(sheet.sheetId, 0, 1)).formula).toBe("=A1+1"); });
it("persists typed filters, hidden-row origin markers, undo and clear through editable OOXML", async () => { const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "filter-export", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(await source("01-values-text"), store, { documentId: "filter-export" }); const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 1, 0, { value: 1 }); await session.setCell(sheet.sheetId, 2, 0, { value: 3 }); await session.setCell(sheet.sheetId, 3, 0, { value: 2 }); await session.filterRows(sheet.sheetId, 0, { operator: "gt", value: 2 }); await session.undo(); expect((await session.readFilterState(sheet.sheetId))!.state.autoFilter).toBe(null); await session.redo(); await session.flush(); const result = await exportChunkedPackageToXlsx(store), model = await reopenWorkbook(result.bytes, "filtered"), filter = (model.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).autoFilter; expect(filter?.columns[0]?.criterion).toEqual({ kind: "custom", and: false, tests: [{ operator: "greaterThan", value: "2" }] }); const files = readDocumentZip(result.bytes), path = [...files.keys()].find(path => /worksheets\/sheet\d+\.xml$/.test(path))!, xml = decodeUtf8(files.get(path)!); expect(xml).toContain('r="2" hidden="1"'); expect(xml).toContain('r="5" hidden="1"'); expect(xml).toContain("urn:doffi:xlsx:row-visibility:1"); await session.clearFilter(sheet.sheetId); await session.flush(); const cleared = await exportChunkedPackageToXlsx(store), clearModel = await reopenWorkbook(cleared.bytes, "cleared"); expect((clearModel.getStyles().workbook.sheets[0]!.metadata as unknown as WorkbookSheet).autoFilter).toBeUndefined(); await session.dispose(); });
it("clears an imported native filter and its built-in name consistently", async () => {
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "native-filter", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importXlsxToChunkedPackage(await source("12-multi-sheet-filter"), store, { documentId: "native-filter" });
    const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } });
    await session.open();
    for (const sheet of session.getStyles().workbook.sheets)
        await session.clearFilter(sheet.sheetId);
    await session.flush();
    const output = await exportChunkedPackageToXlsx(store);
    const reopened = await reopenWorkbook(output.bytes, "native-cleared");
    expect(reopened.getStyles().workbook.sheets.every(sheet => (sheet.metadata as unknown as WorkbookSheet).autoFilter === undefined)).toBe(true);
    await session.dispose();
});
it("updates native range-chart caches immediately from current Tiles and reopens", async () => { const original = await source("07-three-charts"), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "chart-current", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(original, store, { documentId: "chart-current" }); const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 1, 1, { value: 99 }); await session.setCell(sheet.sheetId, 0, 1, { value: "当前系列𠀀_x0041_" }); await session.setCell(sheet.sheetId, 1, 0, { value: "当前类别😀" }); await session.flush(); await session.dispose(); const output = await exportChunkedPackageToXlsx(store), after = readDocumentZip(output.bytes); expect(output.report.chartCachesRequireRecalculation).toBe(false); expect(output.report.updatedChartReferences).toBeGreaterThan(0); const chart = decodeUtf8(after.get("xl/charts/chart1.xml")!); expect(chart).toContain('<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="3"/><c:pt idx="0"><c:v>99</c:v>'); expect(chart).toContain("当前类别😀"); expect(chart).toContain("当前系列𠀀_x005F_x0041_"); const model = await reopenWorkbook(output.bytes, "chart-current-reopen"), definitions = nativeMetadata(model).charts!; expect(definitions).toHaveLength(3); const numeric = definitions[0]!.series[0]!.values; expect("expression" in numeric && numeric.cache?.points[0]?.value).toBe(99); const category = definitions[0]!.categories!; expect("expression" in category && category.cache?.points[0]?.value).toBe("当前类别😀"); const label = definitions[0]!.series[0]!.name!; expect(label.kind === "reference" && label.reference.cache?.points[0]?.value).toBe("当前系列𠀀_x0041_"); });
it("rejects inconsistent SAX shared-string declarations before CAS ingestion", async () => {
    const { zipSync } = await import("fflate"), original = new Map(readDocumentZip(await source("01-values-text"))), path = [...original.keys()].find(path => /sharedStrings\.xml$/.test(path))!, xml = decodeUtf8(original.get(path)!);
    for (const replacement of [{ field: "count", value: "99" }, { field: "uniqueCount", value: "99" }, { field: "count", value: "NaN" }]) {
        const parts = new Map(original), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "string-count", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }), put = vi.spyOn(store, "putAsset");
        parts.set(path, new TextEncoder().encode((new RegExp(`${replacement.field}="[^"]*"`).test(xml) ? xml.replace(new RegExp(`${replacement.field}="[^"]*"`), `${replacement.field}="${replacement.value}"`) : xml.replace(/<sst\b/, `<sst ${replacement.field}="${replacement.value}"`))));
        await expect(importXlsxToChunkedPackage(zipSync(Object.fromEntries(parts)), store, { documentId: "string-count" })).rejects.toThrow();
        expect(put).not.toHaveBeenCalled();
    }
});
it("preserves mixed native literal vectors byte-for-byte while refreshing references", async () => {
    const { zipSync } = await import("fflate"), parts = new Map(readDocumentZip(await source("07-three-charts"))), path = "xl/charts/chart1.xml", numLiteral = '<c:numLit>\n<c:formatCode>0.00</c:formatCode><c:ptCount val="3"/>\n<c:pt idx="0" formatCode="0.000"><c:v>777</c:v></c:pt><c:pt idx="1"><c:v>-4</c:v></c:pt><c:pt idx="2"><c:v>8</c:v></c:pt>\n</c:numLit>', strLiteral = '<c:strLit>\n<c:ptCount val="3"/><c:pt idx="0"><c:v>固定类别𠀀</c:v></c:pt><c:pt idx="1"><c:v>二</c:v></c:pt><c:pt idx="2"><c:v>三</c:v></c:pt>\n</c:strLit>';
    const xml = decodeUtf8(parts.get(path)!).replace(/<c:numRef><c:f>Data!\$B\$2:\$B\$4<\/c:f>[\s\S]*?<\/c:numRef>/, numLiteral).replace(/<c:strRef><c:f>Data!\$A\$2:\$A\$4<\/c:f>[\s\S]*?<\/c:strRef>/g, strLiteral);
    expect(xml).toContain(numLiteral);
    expect(xml).toContain(strLiteral);
    parts.set(path, new TextEncoder().encode(xml));
    const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "chart-literal", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importXlsxToChunkedPackage(zipSync(Object.fromEntries(parts)), store, { documentId: "chart-literal" });
    const untouched = readDocumentZip((await exportChunkedPackageToXlsx(store)).bytes);
    for (const [path, bytes] of parts)
        expect(untouched.get(path), path).toEqual(bytes);
    const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const sheet = session.getStyles().workbook.sheets[0]!;
    await session.setCell(sheet.sheetId, 1, 1, { value: 99 });
    await session.setCell(sheet.sheetId, 1, 2, { value: 111 });
    await session.setCell(sheet.sheetId, 1, 0, { value: "新单元格类别" });
    await session.flush();
    await session.dispose();
    const output = await exportChunkedPackageToXlsx(store), exported = readDocumentZip(output.bytes), updated = decodeUtf8(exported.get(path)!);
    expect(updated).toContain(numLiteral);
    expect(updated.match(/<c:strLit>[\s\S]*?<\/c:strLit>/g)).toEqual([strLiteral, strLiteral]);
    expect(updated).toContain('<c:v>111</c:v>');
    const reopened = await reopenWorkbook(output.bytes, "literal-reopen"), chart = nativeMetadata(reopened).charts![0]!;
    expect(chart.series[0]!.values).toMatchObject({ kind: "literal", points: [{ index: 0, value: 777 }, { index: 1, value: -4 }, { index: 2, value: 8 }] });
    expect(chart.categories).toMatchObject({ kind: "literal", points: [{ index: 0, value: "固定类别𠀀" }, { index: 1, value: "二" }, { index: 2, value: "三" }] });
});
it("fails unresolved chart references and unsupported formula values instead of retaining old caches", async () => {
    const { zipSync } = await import("fflate"), parts = new Map(readDocumentZip(await source("07-three-charts"))), path = "xl/charts/chart1.xml", original = decodeUtf8(parts.get(path)!);
    for (const mode of ["unresolved", "formula"]) {
        const copy = new Map(parts);
        if (mode === "unresolved")
            copy.set(path, new TextEncoder().encode(original.replace('Data!$B$2:$B$4', 'MissingSheet!$B$2:$B$4')));
        const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: mode, kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
        await importXlsxToChunkedPackage(zipSync(Object.fromEntries(copy)), store, { documentId: mode });
        const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } });
        await session.open();
        const sheet = session.getStyles().workbook.sheets[0]!;
        await session.setCell(sheet.sheetId, 1, 1, mode === "formula" ? { value: null, formula: "=UNSUPPORTEDCHARTFUNC(1)" } : { value: 99 });
        await session.flush();
        await session.dispose();
        await expect(exportChunkedPackageToXlsx(store)).rejects.toMatchObject({ code: "UnsupportedFeature" });
    }
});
it("refreshes native chart values without loading an unrelated dependent's cold input", async () => {
    const { refreshNativeChartCaches } = await import("../../../packages/office/src/xlsx/chunk-codec/chart-cache.js");
    const { xlsxLimits } = await import("../../../packages/office/src/xlsx/options.js");
    const { zipSync } = await import("fflate");
    const files = new Map(readDocumentZip(await source("07-three-charts"))), sheet = "xl/worksheets/sheet1.xml";
    files.set(sheet, new TextEncoder().encode(decodeUtf8(files.get(sheet)!)
        .replace('<c r="B2"><v>2</v></c>', '<c r="B2"><f>B3*2</f><v>2</v></c>')
        .replace('<c r="C2"><v>3</v></c>', '<c r="C2"><v>3</v></c><c r="D2"><f>B2+D300</f><v>8</v></c>')
        .replace('</sheetData>', '<row r="300"><c r="D300"><v>6</v></c></row></sheetData>')));
    const session = await reopenWorkbook(zipSync(Object.fromEntries(files)), "chart-cold");
    const shared = session.getStyles().workbook, { sheetId, tileIds } = shared.sheets[0]!;
    expect(tileIds).toContain(sheetId + ".t1.0");
    const refresh = await refreshNativeChartCaches(files, shared, session, new Map(), xlsxLimits({}));
    expect(refresh.calculatedCells).toEqual([{ sheetId, row: 1, column: 1 }]);
    expect(session.loadedChunkIds).not.toContain(sheetId + ".t1.0");
    expect(decodeUtf8(files.get("xl/charts/chart1.xml")!)).toContain('<c:pt idx="0"><c:v>10</c:v>');
});

it("bounds chart reference expansion before iterating an oversized current range", async () => {
    const { refreshWorkbookChartCaches } = await import("../../../packages/office/src/xlsx/chunk-codec/chart-cache.js"), { xlsxLimits } = await import("../../../packages/office/src/xlsx/options.js"), original = await source("07-three-charts"), store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "chart-budget", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importXlsxToChunkedPackage(original, store, { documentId: "chart-budget" });
    const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } });
    try {
        await session.open();
        const shared = session.getStyles().workbook;
        for (const sheet of shared.sheets)
            await session.ensureChunksLoaded(sheet.tileIds);
        const files = new Map(readDocumentZip(original)), path = "xl/charts/chart1.xml";
        files.set(path, new TextEncoder().encode(decodeUtf8(files.get(path)!).replace('Data!$B$2:$B$4', 'Data!$A$1:$XFD$1048576')));
        expect(() => refreshWorkbookChartCaches(files, shared, session.store, new Map(), xlsxLimits({ limits: { maxNodes: 200 } }))).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    }
    finally {
        await session.dispose();
    }
});
it("preserves UTF-16 chart encoding and supplementary-character source offsets", async () => { const { zipSync } = await import("fflate"), { decodeXmlBytes } = await import("../../../packages/office/src/ooxml/codecs.js"), parts = new Map(readDocumentZip(await source("07-three-charts"))), path = "xl/charts/chart1.xml", text = decodeUtf8(parts.get(path)!).replace('encoding="UTF-8"', 'encoding="UTF-16"').replace('图表 column', '图表𠀀😀 column'), bytes = new Uint8Array(text.length * 2 + 2), view = new DataView(bytes.buffer); view.setUint16(0, 0xfeff, true); for (let i = 0; i < text.length; i++)
    view.setUint16(2 + i * 2, text.charCodeAt(i), true); parts.set(path, bytes); const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "chart-utf16", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importXlsxToChunkedPackage(zipSync(Object.fromEntries(parts)), store, { documentId: "chart-utf16" }); const session = createWorkbookKernelSession({ actorId: "h", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheet = session.getStyles().workbook.sheets[0]!; await session.setCell(sheet.sheetId, 1, 1, { value: 77 }); await session.flush(); await session.dispose(); const output = await exportChunkedPackageToXlsx(store), files = readDocumentZip(output.bytes), changed = files.get(path)!; expect([...changed.subarray(0, 2)]).toEqual([255, 254]); const xml = decodeXmlBytes(changed, "utf-16le"); expect(xml).toContain("图表𠀀😀 column"); expect(xml).toContain('<c:pt idx="0"><c:v>77</c:v>'); const model = await reopenWorkbook(output.bytes, "utf16-reopen"), series = nativeMetadata(model).charts![0]!.series[0]!.values; expect("expression" in series && series.cache?.points[0]?.value).toBe(77); });

it("streams sheets/shared strings once while strictly validating every other retained XML part", async () => {
  const xml = await import("../../../packages/office/src/ooxml/xml.js"), validate = vi.spyOn(xml, "validateXml"), store = new InMemoryWorkbookChunkStore();
  try {
    await importXlsxToChunkedPackage(await source("01-values-text"), store, { documentId: "workbook" });
    const paths = validate.mock.calls.map(call => call[1]);
    expect(paths.some(path => /worksheets\/sheet\d+\.xml$|sharedStrings\.xml$/.test(path))).toBe(false);
    expect(paths).toContain("[Content_Types].xml"); expect(paths.some(path => path.endsWith(".rels"))).toBe(true);
  } finally { validate.mockRestore(); }
});
