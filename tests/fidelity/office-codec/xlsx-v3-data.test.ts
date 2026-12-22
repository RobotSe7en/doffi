import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { it, expect } from "vitest";
import { InMemoryWorkbookChunkStore, createWorkbookKernelSession, workbookV3SheetMetadata } from "@doffi/core";
import { projectWorkbookV3Preview } from "@doffi/core/internal";
import { importXlsxToChunkedPackage, exportChunkedPackageToXlsx } from "../../../packages/office/src/xlsx/chunk-codec/codec.js";

async function open(input: string | Uint8Array) {
    const bytes = typeof input === "string" ? new Uint8Array(readFileSync(new URL("../../../examples/xlsx/" + input + ".xlsx", import.meta.url))) : input;
    const store = new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes, store, { documentId: "workbook-v3" });
    const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const sheet = () => session.getStyles().workbook.sheets[0]!;
    const metadata = () => workbookV3SheetMetadata(sheet());
    const save = async () => {
        await session.flush();
        await session.dispose();
        return (await exportChunkedPackageToXlsx(store)).bytes;
    };
    return { session, sheetId: sheet().sheetId, metadata, save };
}
it("includes number formats first referenced by Excel table totals in the render catalog", async () => {
    const parts = unzipSync(readFileSync(new URL("../../../examples/xlsx/05-native-table.xlsx", import.meta.url)));
    const table = "xl/tables/table1.xml", styles = "xl/styles.xml";
    parts[table] = strToU8(strFromU8(parts[table]!).replace('totalsRowFunction="sum"', 'totalsRowFunction="sum" totalsRowDxfId="0"'));
    parts[styles] = strToU8(strFromU8(parts[styles]!).replace("<dxf>", '<dxf><numFmt numFmtId="176" formatCode="#,##0.00"/>'));
    const book = await open(zipSync(parts));
    try {
        const formatId = book.metadata().tables![0]!.columns[3]!.totalStyle?.numberFormatId;
        expect(formatId).toBe("dxf-num-0");
        expect(book.session.getStyles().workbook.numberFormats).toContainEqual({ formatId, code: "#,##0.00" });
    } finally { await book.session.dispose(); }
});
it("round trips table criteria on the table part and leaves the totals row visible", async () => {
    const book = await open("05-native-table");
    const table = book.metadata().tables![0]!;
    const filter = { range: table.autoFilter!.range, columns: [{ column: 0, hiddenButton: false, showButton: true,
        criterion: { kind: "values" as const, values: ["乙"], blank: false, dates: [] } }] };
    await book.session.applyFilter(book.sheetId, filter, table.tableId);
    const reopened = await open(await book.save());
    expect(reopened.metadata().tables![0]!.autoFilter).toEqual(filter);
    expect(reopened.metadata().autoFilter).toBeUndefined();
    const heights = await Promise.all([0, 1, 2, 3, 5].map(async row => (await reopened.session.queryAxisPosition(reopened.sheetId, row, 0)).height > 0));
    expect(heights).toEqual([true, false, true, false, true]);
    await reopened.session.dispose();
});
it("persists a sheet-local name and its recalculated formula after native reopen", async () => {
    const book = await open("04-formulas-names");
    const point = { row: 1, column: 1 }, { sheetId } = book;
    const nameId = await book.session.editDefinedName({ kind: "define", definition: {
        name: "LocalPrice", sheetId, expression: "=2", origin: point,
    } });
    await book.session.setCell(sheetId, point.row, point.column, { formula: "=LocalPrice+4", value: null });
    await book.session.editDefinedName({ kind: "define", definition: {
        nameId: nameId!, name: "CurrentPrice", sheetId, expression: "=8", origin: point,
    } });
    const reopened = await open(await book.save());
    const cell = await reopened.session.getCell(reopened.sheetId, point.row, point.column);
    expect(cell.formula).toContain("CurrentPrice");
    expect(cell.value).toBe(12);
    await reopened.session.dispose();
});

it("persists cell and drawing destinations independently, including edits and deletion", async () => {
    const book = await open("08-images-shapes");
    const links = async (target: Awaited<ReturnType<typeof open>>) => {
        const { workbookLinkAt } = await import("@doffi/core");
        const shared = target.session.getStyles().workbook;
        const { objects } = shared.nativeMetadata as unknown as import("@doffi/core").WorkbookMetadata;
        const nodeId = objects!.find(item => item.sheetId === target.sheetId)!.nodeId;
        return { nodeId, cell: workbookLinkAt(shared, target.sheetId, { row: 0, column: 0 }),
            object: workbookLinkAt(shared, target.sheetId, { nodeId }) };
    };
    const range = { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } };
    const { nodeId } = await links(book);
    await book.session.editHyperlink(book.sheetId, { kind: "cell", range, link: {
        url: "https://example.org/?a=5&b=10", tooltip: "Sales & accounting", display: "Budget",
    } });
    await book.session.editHyperlink(book.sheetId, { kind: "object", nodeId, link: { location: "A1", tooltip: "Header" } });
    const reopened = await open(await book.save());
    const first = await links(reopened);
    expect(first.cell).toMatchObject({ url: "https://example.org/?a=5&b=10", tooltip: "Sales & accounting", display: "Budget" });
    expect(first.object).toMatchObject({ location: "A1", tooltip: "Header" });
    await reopened.session.editHyperlink(reopened.sheetId, { kind: "cell", range, link: { location: "B2" } });
    await reopened.session.editHyperlink(reopened.sheetId, { kind: "object", nodeId: first.nodeId });
    const edited = await open(await reopened.save());
    expect((await links(edited)).cell).toMatchObject({ location: "B2" });
    expect((await links(edited)).object).toBeUndefined();
    await edited.session.clearRanges([{ ...range, sheetId: edited.sheetId }], { hyperlinks: true });
    const cleared = await open(await edited.save());
    expect((await links(cleared)).cell).toBeUndefined();
    await cleared.session.dispose();
});

it("adds, styles, renames and removes a native intelligent table and its calculated column", async () => {
    const source = await open("01-values-text");
    const { sheetId, session } = source;
    const range = { from: { row: 0, column: 0 }, to: { row: 3, column: 1 } };
    await session.setCells([1, 2].map(row => ({ sheetId, row, column: 0, cell: { value: row * 3 } })));
    await session.editTable(sheetId, { kind: "create", name: "Sales", range, totals: true,
        columns: [{ index: 0, name: "Income" }, { index: 1, name: "Double", calculatedFormula: "=[@Income]*2", totalFunction: "sum" }],
        style: { kind: "builtin", name: "TableStyleDark5" }, rowStripes: false, showFirstColumn: true });
    const reopened = await open(await source.save());
    const table = reopened.metadata().tables![0]!;
    expect(table).toMatchObject({ name: "Sales", range, totals: true, showFirstColumn: true, rowStripes: false, style: { name: "TableStyleDark5" } });
    expect(table.columns[1]?.calculatedFormula).toContain("Income");
    expect((await reopened.session.getCell(reopened.sheetId, 3, 1)).value).toBe(18);
    await reopened.session.editTable(reopened.sheetId, { kind: "update", tableId: table.tableId, name: "NetSales", columnStripes: true });
    const updated = await open(await reopened.save());
    expect(updated.metadata().tables![0]).toMatchObject({ name: "NetSales", columnStripes: true });
    await updated.session.clearRanges([{ sheetId: updated.sheetId, ...range }], { tables: true });
    const final = await open(await updated.save());
    expect(final.metadata().tables).toHaveLength(0);
    expect((await final.session.getCell(final.sheetId, 2, 1)).value).toBe(12);
    await final.session.dispose();
});

function view(book: Awaited<ReturnType<typeof open>>) {
    const { workbook, themeCss } = book.session.getStyles();
    const snapshot = projectWorkbookV3Preview(workbook, "workbook-v3", 0, themeCss);
    return { objects: snapshot.metadata.workbook.objects!, charts: snapshot.metadata.workbook.charts!,
        html: snapshot.content!.html, sheet: workbook.sheets[0]! };
}
it("preserves all native drawing anchor types across edits, approval, history and axis insertion", async () => {
    const book = await open("08-images-shapes"), { session, sheetId } = book;
    const [image, shape, absolute] = view(book).objects;
    if (image?.anchor.kind !== "one-cell" || shape?.anchor.kind !== "two-cell" || absolute?.anchor.kind !== "absolute") throw new Error("Fixture changed");
    await session.editDrawing(sheetId, { nodeId: image.nodeId, layer: "front", rotation: -50, motion: { dxPt: 20, dyPt: 30, dwPt: 10, dhPt: 5 },
        crop: { top: .1, left: .2, right: .3, bottom: .4 } });
    const next = view(book), anchor = next.objects[0]!.anchor;
    expect(anchor).toMatchObject({ widthPt: image.anchor.widthPt + 10, heightPt: image.anchor.heightPt + 5 });
    expect(next.html.indexOf(image.nodeId + '"')).toBeGreaterThan(next.html.indexOf(absolute.nodeId + '"'));
    await session.undo();
    expect(view(book).objects[0]!.anchor).toEqual(image.anchor);
    await session.redo();
    await expect(session.editDrawing(sheetId, { nodeId: image.nodeId, previous: null, rotation: 12 })).rejects.toThrow();
    await session.editDrawing(sheetId, { nodeId: absolute.nodeId, motion: { dxPt: 12, dhPt: 20 } });
    await session.proposeStructure({ kind: "drawing", sheetId, edit: { nodeId: shape.nodeId, motion: { dyPt: 20 },
        fill: "#123456", line: "#abcdef", lineWidth: 3 } }, { branchId: "sug:shape", agentRunId: "shape" });
    await session.insertRows(sheetId, 1, 1);
    await session.acceptBranch("sug:shape");
    const anchors = new Map(view(book).objects.map(o => [o.nativeId, o.anchor]));
    expect(view(book).html).toContain("--office-fill-color:#123456");
    const reopened = await open(await book.save());
    const { objects, html } = view(reopened);
    expect(objects.map(o => o.nativeId)).toEqual(["2", "3", "1"]);
    expect(html).toContain('data-office-rotation="-50"');
    expect(html).toContain('data-office-crop-bottom="0.4"');
    for (const o of objects) expect(o.anchor).toEqual(anchors.get(o.nativeId));
    expect(reopened.session.getStyles().themeCss.toLowerCase()).toContain("#123456");
    await reopened.session.dispose();
});
it("writes changed chart data, title, axes, labels and type and refreshes its native data", async () => {
    const book = await open("07-three-charts"), { session, sheetId } = book;
    const nodeId = view(book).charts[0]!.nodeId;
    const title = "Home <Sales> & Growth";
    await session.editDrawing(sheetId, { nodeId, chart: { kind: "line", title,
        legend: "bottom", showLabels: true, maximum: 2500, minimum: -100, majorUnit: 500,
        showCategoryAxis: false, showValueAxis: true, categories: "=Data!$A$2:$A$3",
        series: [{ index: 0, label: "Cost", expression: "=Data!$C$2:$C$3" }, { index: 1, expression: "=Data!$B$2:$B$3" }] } });
    expect(view(book).html).toContain("Home &lt;Sales&gt; &amp; Growth");
    await session.insertRows(sheetId, 1);
    expect(view(book).charts[0]!.categories).toMatchObject({ expression: "='Data'!$A$3:$A$4" });
    const reopened = await open(await book.save());
    const { charts, html } = view(reopened);
    expect(html).toContain("Home &lt;Sales&gt; &amp; Growth");
    expect(charts[0]).toMatchObject({ kind: "line", titleVisible: true, legend: "bottom", showLabels: true,
        maximum: 2500, minimum: -100, majorUnit: 500, showValueAxis: true, showCategoryAxis: false,
        categories: { expression: "='Data'!$A$3:$A$4" } });
    expect(charts[0]!.series[0]).toMatchObject({ name: { kind: "text", text: "Cost" },
        values: { expression: "='Data'!$C$3:$C$4", cache: { count: 2 } } });
    await reopened.session.editDrawing(reopened.sheetId, { nodeId: charts[2]!.nodeId, chart: { kind: "column", title: "", legend: "none" } });
    const updated = await open(await reopened.save());
    expect(view(updated).charts[2]).toMatchObject({ kind: "column", legend: "none" });
    await updated.session.dispose();
});
it("expands only edited native shared groups when an origin is cleared or removed", async () => {
    const book = await open("04-formulas-names"), { session, sheetId } = book;
    const previous = await session.getCell(sheetId, 2, 1);
    await session.setCell(sheetId, 1, 1, { value: 50 });
    const edited = await open(await book.save());
    expect(await edited.session.getCell(edited.sheetId, 2, 1)).toMatchObject({ formula: previous.formula, value: previous.value });
    await edited.session.dispose();
    const second = await open("04-formulas-names");
    await second.session.deleteRows(second.sheetId, 1, 1);
    const deleted = await open(await second.save());
    expect((await deleted.session.getCell(deleted.sheetId, 1, 1)).formula).toContain("A2");
    await deleted.session.dispose();
});

it("duplicates pictures with independent anchors, links and styles without duplicating media", async () => {
    const book = await open("08-images-shapes"), { session, sheetId } = book;
    const { nodeId } = view(book).objects[0]!;
    const source = await session.querySemanticSlice({ targets: [{ kind: "object", chunkId: sheetId + ".t0.0", nodeId }] });
    expect(source.chunks[0]!.properties[nodeId]!.object).toMatchObject({ nodeId, kind: "image" });
    await session.editHyperlink(sheetId, { kind: "object", nodeId, link: { url: "https://example.org/image" } });
    await session.transferDrawing(sheetId, nodeId, { sheetId, row: 0, column: 0 });
    const copy = view(book).objects[3]!;
    expect(copy.nodeId).not.toBe(nodeId);
    expect(copy.anchor).toMatchObject({ kind: "one-cell", from: { row: 0, column: 0 } });
    await session.editDrawing(sheetId, { nodeId: copy.nodeId, rotation: 27 });
    const reopened = await open(await book.save());
    expect(view(reopened).objects).toHaveLength(4);
    expect(view(reopened).html).toContain('data-office-rotation="27"');
    const native = reopened.session.getStyles().workbook.nativeMetadata as unknown as import("@doffi/core").WorkbookMetadata;
    expect(native.objectHyperlinks?.filter(l => l.url === "https://example.org/image")).toHaveLength(2);
    expect(Object.keys(reopened.session.getStyles().workbook.assets!)).toHaveLength(1);
    await reopened.session.dispose();
});

it("duplicates chart parts and transfers a drawing across worksheets in one reversible group", async () => {
    const book = await open("07-three-charts");
    const { sheetId, session } = book, source = view(book).charts[0]!;
    const range = { sheetId, from: { row: 6, column: 0 }, to: { row: 6, column: 0 } };
    await session.insertRows(sheetId, 4, 12);
    const targetSheet = await session.addSheet("Target");
    await session.transferDrawing(sheetId, source.nodeId, { sheetId: targetSheet, row: 2, column: 2 });
    const copy = view(book).charts.at(-1)!;
    expect(copy.chartId).not.toBe(source.chartId);
    await session.editDrawing(targetSheet, { nodeId: copy.nodeId, chart: { title: "Detached", legend: "bottom" } });
    await session.transferDrawing(sheetId, source.nodeId, { sheetId: targetSheet, ...range.from }, true);
    expect(view(book).objects.filter(o => o.sheetId === sheetId)).toHaveLength(2);
    await session.undo();
    expect(view(book).objects.filter(o => o.sheetId === sheetId)).toHaveLength(3);
    await session.redo();
    const reopened = await open(await book.save());
    const projected = view(reopened);
    expect(projected.objects.filter(o => o.sheetId === projected.sheet.sheetId)).toHaveLength(2);
    expect(projected.charts).toHaveLength(4);
    expect(projected.html.match(/Detached/g)).toHaveLength(1);
    await reopened.session.dispose();
});

it("copies objects anchored in the selected region and keeps the enclosing edit as a single undo step", async () => {
    const book = await open("08-images-shapes");
    const { sheetId, session } = book;
    const copy = await session.copySheet(sheetId, "Images");
    const pictures = () => view(book).objects.filter(o => o.kind === "image");
    expect(pictures().map(o => o.sheetId)).toEqual([sheetId, copy]);
    await session.editDrawing(sheetId, { nodeId: pictures()[0]!.nodeId, motion: { dxPt: -10000, dyPt: -10000 } });
    const target = await session.addSheet("Pasted");
    const source = { sheetId, from: { row: 0, column: 0 }, to: { row: 0, column: 0 } };
    await session.pasteRange(source, { sheetId: target, row: 2, column: 2 }, { drawings: true });
    expect(pictures()[2]!.anchor).toMatchObject({ from: { row: 2, column: 2 } });
    const read = () => session.getCell(target, 2, 2).then(c => c.value);
    const value = await read();
    expect(value).not.toBeNull();
    await session.undo();
    expect(await read()).toBeNull();
    expect(pictures()).toHaveLength(2);
    await session.redo();
    const reopened = await open(await book.save());
    expect(view(reopened).objects.filter(o => o.kind === "image")).toHaveLength(3);
    const id = reopened.session.getStyles().workbook.sheets.find(s => s.name === "Pasted")!.sheetId;
    expect((await reopened.session.getCell(id, 2, 2)).value).toBe(value);
    await reopened.session.dispose();
});

it("stores the Excel current-row selector and accepts the revision identities from an Excel table resave", async () => {
    const {readDocumentZip,writeOpcZip}=await import("../../../packages/office/src/document-zip.js");
    const source=await open("01-values-text");
    const {session,sheetId}=source;
    await session.setCell(sheetId,1,0,{value:9});
    await session.editTable(sheetId,{kind:"create",name:"Sales",range:{from:{row:0,column:0},to:{row:2,column:1}},
        columns:[{index:0,name:"Income"},{index:1,name:"Double",calculatedFormula:"=[@Income]*2"}]});
    const files=new Map(readDocumentZip(await source.save()));
    const table=Array.from(files.keys()).find(name=>name.startsWith("xl/tables/"))!;
    const sheet="xl/worksheets/sheet1.xml";
    const uid="{00000000-000C-0000-FFFF-FFFF00000000}";
    const xr=' xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="'+uid+'"';
    const xr3=' xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" xr3:uid="'+uid+'"';
    for (const part of [sheet,table]){
        const text=new TextDecoder().decode(files.get(part)!);
        expect(text).toContain("[[#This Row],[Income]]");
        expect(text).not.toContain("[@Income]");
        const patched=text.replace(/<(?:[\w]+:)?(?:table|autoFilter|hyperlink)\b/g,tag=>tag+xr)
            .replace(/<(?:[\w]+:)?tableColumn\b/g,tag=>tag+xr3);
        expect(patched).toContain("xr:uid");
        files.set(part,new TextEncoder().encode(patched));
    }
    const next=await open(writeOpcZip(files));
    try {
        expect(next.metadata().tables![0]!.name).toBe("Sales");
        expect((await next.session.getCell(next.sheetId,1,1)).value).toBe(18);
    } finally {await next.session.dispose();}
});
