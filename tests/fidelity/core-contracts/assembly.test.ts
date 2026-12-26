import { describe, expect, it, onTestFinished } from "vitest";
import { decodeChunkManifest, createWorkbookKernelSession, readWorkbookStyles } from "@doffi/core";
import { createWorkbookReadSession } from "@doffi/core/internal";
import { captureWorkbookPrintSource } from "../../../packages/render/src/workbook/print-source.js";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { printOptions } from "../shared/workbook-print-fixture.js";
import { readSemanticChunk } from "../../../packages/node/src/chunked/agent-bridge.js";
import { nativeStore } from "../shared/fixtures.js";
async function capture(store: Awaited<ReturnType<typeof nativeStore>>) {
    const session = createWorkbookReadSession(store);
    onTestFinished(() => session.dispose());
    await session.open();
    return captureWorkbookPrintSource(session, store, new AbortController().signal);
}

describe("Native workbook print source", () => {
    it.each(["01-values-text", "02-styles-dates", "03-structure", "05-native-table", "06-rules-validation", "07-three-charts", "08-images-shapes", "09-classic-notes", "10-modern-threads", "11-print-layout", "12-multi-sheet-filter"])("retains native %s source contracts without Office reimport", async (name) => {
        const store = await nativeStore("xlsx", "xlsx/" + name + ".xlsx");
        const shared = readWorkbookStyles((await store.readStyles()).tokens);
        const native = shared.nativeMetadata as { charts?: unknown[]; objects?: unknown[]; comments?: unknown[] };
        const { snapshot: { workbook } } = await capture(store);
        expect(workbook.sheets).toHaveLength(shared.sheets.length);
        expect(workbook.themeCssClass).toBe("xlsx-theme");
        expect(workbook.charts?.length ?? 0).toBe(native.charts?.length ?? 0);
        expect(workbook.objects?.length ?? 0).toBe(native.objects?.length ?? 0);
        expect(workbook.comments?.length ?? 0).toBe(native.comments?.length ?? 0);
        if (name === "11-print-layout") expect(workbook.sheets.some(sheet => !!sheet.print)).toBe(true);
        const pdf = await renderToPdfPng(store, printOptions);
        expect(pdf.report.kind).toBe("workbook");
        expect(pdf.report.pages.length).toBeGreaterThan(0);
    });
    it("prints current formulas and values after first-party Session edits", async () => { const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), manifest = decodeChunkManifest(await store.readManifest()), session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheetId = session.getStyles().workbook.sheets[0]!.sheetId; await session.setCell(sheetId, 0, 0, { value: 20 }); await session.setCell(sheetId, 0, 1, { value: null, formula: "=A1+1" }); await session.flush(); await session.dispose(); const { view: model, snapshot } = await capture(store); expect(snapshot.documentId).toBe(manifest.documentId); expect(model.getCell(sheetId, 0, 1)?.value).toEqual({ type: "number", value: 21 }); expect(model.getCell(sheetId, 0, 1)?.formula?.expression).toBe("=A1+1"); });
    it("preserves row/column styles while applying current pixel-sized axis overrides", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), rowDimensions: [{ from: 0, to: 2, heightPt: 15, cssClass: "xlsx-cell-0" }], columnDimensions: [{ unit: "characters", from: 0, to: 2, width: 12, cssClass: "xlsx-cell-0" }] }, axisSizes = [{ sheetId: sheet.sheetId, axis: "row", index: 0, pixels: 42, opId: { actor: "size", seq: 1 }, clock: 1 }, { sheetId: sheet.sheetId, axis: "column", index: 0, pixels: 96, opId: { actor: "size", seq: 2 }, clock: 2 }];
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)], axisSizes } as never } }, styles.themeCss);
        const printed = (await capture(store)).snapshot.workbook.sheets[0]!;
        expect(printed.rowDimensions.find(run => run.from === 0)).toMatchObject({ heightPt: 31.5, autoHeight: false, cssClass: "xlsx-cell-0" }); expect(printed.rowDimensions.find(run => run.from === 1)).toMatchObject({ to: 2, heightPt: 15, cssClass: "xlsx-cell-0" }); expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: Math.round(96 / 7 * 256) / 256, cssClass: "xlsx-cell-0" });
    });
    it("keeps the unhidden measurement width when a current axis override hides a column", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), columnDimensions: [{ unit: "characters", from: 0, to: 0, width: 12, cssClass: "xlsx-cell-0" }] };
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)], axisSizes: [{ sheetId: sheet.sheetId, axis: "column", index: 0, pixels: 0, opId: { actor: "size", seq: 1 }, clock: 1 }] } as never } }, styles.themeCss);
        const printed = (await capture(store)).snapshot.workbook.sheets[0]!;
        expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: 12, hidden: true, cssClass: "xlsx-cell-0" });
    });
    it("preserves native automatic dimensions after LWW axis reset tombstones", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), rowDimensions: [{ from: 0, to: 0, autoHeight: true, cssClass: "xlsx-cell-0" }], columnDimensions: [{ unit: "characters", from: 0, to: 0, width: 12, cssClass: "xlsx-cell-0" }] };
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)] } as never } }, styles.themeCss);
        const session = createWorkbookKernelSession({ actorId: "axis-human", store, clientOptions: { inlineFallback: true } }); await session.open();
        try { await session.setAxisSize(sheet.sheetId, "row", 0, 42); await session.setAxisSize(sheet.sheetId, "column", 0, 96); await session.undo(); await session.undo(); await session.flush(); } finally { await session.dispose(); }
        expect((readWorkbookStyles((await store.readStyles()).tokens) as unknown as { axisSizes: readonly { pixels: number | null }[] }).axisSizes.map(size => size.pixels)).toEqual([null, null]);
        const printed = (await capture(store)).snapshot.workbook.sheets[0]!;
        expect(printed.rowDimensions.find(run => run.from === 0)).toMatchObject({ autoHeight: true, cssClass: "xlsx-cell-0" });
        expect(printed.rowDimensions.find(run => run.from === 0)?.heightPt).toBeUndefined();
        expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: 12, cssClass: "xlsx-cell-0" });
        expect(printed.columnDimensions.find(run => run.from === 0)?.hidden).not.toBe(true);
    });
    it("uses untouched rich cell runs and drops native runs after a current value replacement", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), manifest = decodeChunkManifest(await store.readManifest()), first = Object.keys(manifest.chunkIndex)[0]!, slice = await readSemanticChunk(store, { chunkIds: [first] }), cell = slice.cells!.find(cell => typeof cell.cell.value === "string" && cell.cell.value.length > 1)!, styles = await store.readStyles(), shared = readWorkbookStyles(styles.tokens), text = String(cell.cell.value);
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, richTextCells: [{ sheetId: cell.sheetId, row: cell.row, column: cell.column, text, runs: [{ text, cssClass: "node-rich-run" }] }] } as never } }, styles.themeCss + "\n.node-rich-run{font-weight:bold}");
        expect((await capture(store)).view.getCell(cell.sheetId, cell.row, cell.column)?.runs).toEqual([{ text, cssClass: "node-rich-run" }]); const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); await session.setCell(cell.sheetId, cell.row, cell.column, cell.cell); await session.flush(); await session.dispose(); expect((await capture(store)).view.getCell(cell.sheetId, cell.row, cell.column)?.runs).toBeUndefined();
    });

});

it("projects current range threads and replies and excludes removed bodies without damaging adjacent objects", async () => {
    const store = await nativeStore("xlsx", "xlsx/10-modern-threads.xlsx");
    const session = createWorkbookKernelSession({ actorId: "comment-print", store, clientOptions: {inlineFallback:true} });
    await session.open();
    const threads = () => session.getStyles().workbook.sheets[0]!.commentThreads!;
    const sheetId = session.getStyles().workbook.sheets[0]!.sheetId;
    const dropped = threads()[0]!;
    const range = {from:{row:7,column:1},to:{row:9,column:2}};
    try {
        await session.editComment(sheetId, {kind:"delete",id:dropped.id,version:dropped.version});
        await session.editComment(sheetId, {kind:"add",format:"modern",range,author:"甲",text:"新预算 & <b>正文</b>"});
        const target = () => {
            const last = threads().at(-1)!;
            return {id:last.id,version:last.version};
        };
        await session.editComment(sheetId, {kind:"reply",...target(),author:"乙",text:"已核对"});
        await session.editComment(sheetId, {kind:"resolve",...target(),resolved:true});
        await session.flush();
    } finally { await session.dispose(); }
    const current = (await capture(store)).snapshot;
    expect(current.annotations).toHaveLength(2);
    expect(current.annotations.some(a => a.annotationId === dropped.id)).toBe(false);
    const created = current.annotations.find(a => a.author?.name === "甲")!;
    expect(created).toMatchObject({status:"resolved",anchor:{kind:"cells",sheetId,ranges:[range]},replies:[{author:{name:"乙"}}]});
    expect(current.contentHtml).toContain("新预算 &amp; &lt;b&gt;正文&lt;/b&gt;");
    expect(current.contentHtml).toContain("已核对");
    expect(current.workbook.comments).toHaveLength(2);
});

it("projects a new classic note without a pre-existing auxiliary part", async () => {
    const store = await nativeStore("xlsx","xlsx/01-values-text.xlsx");
    const session = createWorkbookKernelSession({actorId:"notes",store,clientOptions:{inlineFallback:true}});
    await session.open();
    try {
        await session.editComment(session.getStyles().workbook.sheets[0]!.sheetId, {kind:"add",format:"classic",author:"A",text:"印刷",
            range:{from:{row:1,column:1},to:{row:1,column:1}}});
        await session.flush();
    } finally { await session.dispose(); }
    const snapshot = (await capture(store)).snapshot;
    expect(snapshot.contentHtml).toContain("印刷");
    expect(snapshot.annotations).toHaveLength(1);
    expect(snapshot.workbook.comments![0]?.format).toBe("classic");
});
