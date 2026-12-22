import { describe, expect, it } from "vitest";
import { decodeChunkManifest, createWorkbookKernelSession, readWorkbookV3Styles } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import { assembleWorkbookForRender } from "../../../packages/node/src/chunked/assembly.js";
import { readSemanticChunk } from "../../../packages/node/src/chunked/agent-bridge.js";
import { nativeStore } from "../shared/v3-fixtures.js";
describe("Node v3 complete current-source render assembly", () => {
    it.each(["01-values-text", "02-styles-dates", "03-structure", "05-native-table", "06-rules-validation", "07-three-charts", "08-images-shapes", "09-classic-notes", "10-modern-threads", "11-print-layout", "12-multi-sheet-filter"])("retains native %s source contracts without Office reimport", async (name) => { const store = await nativeStore("xlsx", "xlsx/" + name + ".xlsx"), shared = (await store.readStyles()).tokens.workbook!.data as {
        sheets: unknown[];
        nativeMetadata?: {
            charts?: unknown[];
            objects?: unknown[];
            comments?: unknown[];
        };
    }, source = await assembleWorkbookForRender(store), model = openDocument(source, { kind: "workbook" }), snapshot = model.snapshot(); expect(snapshot.metadata.workbook.sheets).toHaveLength(shared.sheets.length); expect(snapshot.metadata.workbook.themeCssClass).toBe("xlsx-theme"); expect(snapshot.metadata.workbook.charts?.length ?? 0).toBe(shared.nativeMetadata?.charts?.length ?? 0); expect(snapshot.metadata.workbook.objects?.length ?? 0).toBe(shared.nativeMetadata?.objects?.length ?? 0); expect(snapshot.metadata.workbook.comments?.length ?? 0).toBe(shared.nativeMetadata?.comments?.length ?? 0); if (name === "11-print-layout")
        expect(snapshot.metadata.workbook.sheets.some(sheet => !!sheet.print)).toBe(true); });
    it("prints current formulas and values after first-party Session edits", async () => { const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), manifest = decodeChunkManifest(await store.readManifest()), session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); const sheetId = session.getStyles().workbook.sheets[0]!.sheetId; await session.setCell(sheetId, 0, 0, { value: 20 }); await session.setCell(sheetId, 0, 1, { value: null, formula: "=A1+1" }); await session.flush(); await session.dispose(); const model = openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }); expect(model.snapshot().manifest.documentId).toBe(manifest.documentId); expect(model.getCell(sheetId, 0, 1)?.value).toEqual({ type: "number", value: 21 }); expect(model.getCell(sheetId, 0, 1)?.formula?.expression).toBe("=A1+1"); });
    it("preserves row/column styles while applying current pixel-sized axis overrides", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookV3Styles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), rowDimensions: [{ from: 0, to: 2, heightPt: 15, cssClass: "xlsx-cell-0" }], columnDimensions: [{ unit: "characters", from: 0, to: 2, width: 12, cssClass: "xlsx-cell-0" }] }, axisSizes = [{ sheetId: sheet.sheetId, axis: "row", index: 0, pixels: 42, opId: { actor: "size", seq: 1 }, clock: 1 }, { sheetId: sheet.sheetId, axis: "column", index: 0, pixels: 96, opId: { actor: "size", seq: 2 }, clock: 2 }];
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)], axisSizes } as never } }, styles.themeCss);
        const model = openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }), printed = model.snapshot().metadata.workbook.sheets[0]!;
        expect(printed.rowDimensions.find(run => run.from === 0)).toMatchObject({ heightPt: 31.5, autoHeight: false, cssClass: "xlsx-cell-0" }); expect(printed.rowDimensions.find(run => run.from === 1)).toMatchObject({ to: 2, heightPt: 15, cssClass: "xlsx-cell-0" }); expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: Math.round(96 / 7 * 256) / 256, cssClass: "xlsx-cell-0" });
    });
    it("keeps the unhidden measurement width when a current axis override hides a column", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookV3Styles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), columnDimensions: [{ unit: "characters", from: 0, to: 0, width: 12, cssClass: "xlsx-cell-0" }] };
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)], axisSizes: [{ sheetId: sheet.sheetId, axis: "column", index: 0, pixels: 0, opId: { actor: "size", seq: 1 }, clock: 1 }] } as never } }, styles.themeCss);
        const printed = openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }).snapshot().metadata.workbook.sheets[0]!;
        expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: 12, hidden: true, cssClass: "xlsx-cell-0" });
    });
    it("preserves native automatic dimensions after LWW axis reset tombstones", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), styles = await store.readStyles(), shared = readWorkbookV3Styles(styles.tokens), sheet = shared.sheets[0]!, metadata = { ...(sheet.metadata as Record<string, unknown>), rowDimensions: [{ from: 0, to: 0, autoHeight: true, cssClass: "xlsx-cell-0" }], columnDimensions: [{ unit: "characters", from: 0, to: 0, width: 12, cssClass: "xlsx-cell-0" }] };
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, sheets: [{ ...sheet, metadata }, ...shared.sheets.slice(1)] } as never } }, styles.themeCss);
        const session = createWorkbookKernelSession({ actorId: "axis-human", store, clientOptions: { inlineFallback: true } }); await session.open();
        try { await session.setAxisSize(sheet.sheetId, "row", 0, 42); await session.setAxisSize(sheet.sheetId, "column", 0, 96); await session.undo(); await session.undo(); await session.flush(); } finally { await session.dispose(); }
        expect((readWorkbookV3Styles((await store.readStyles()).tokens) as unknown as { axisSizes: readonly { pixels: number | null }[] }).axisSizes.map(size => size.pixels)).toEqual([null, null]);
        const printed = openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }).snapshot().metadata.workbook.sheets[0]!;
        expect(printed.rowDimensions.find(run => run.from === 0)).toMatchObject({ autoHeight: true, cssClass: "xlsx-cell-0" });
        expect(printed.rowDimensions.find(run => run.from === 0)?.heightPt).toBeUndefined();
        expect(printed.columnDimensions.find(run => run.from === 0)).toMatchObject({ width: 12, cssClass: "xlsx-cell-0" });
        expect(printed.columnDimensions.find(run => run.from === 0)?.hidden).not.toBe(true);
    });
    it("uses untouched rich cell runs and drops native runs after a current value replacement", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), manifest = decodeChunkManifest(await store.readManifest()), first = Object.keys(manifest.chunkIndex)[0]!, slice = await readSemanticChunk(store, { chunkIds: [first] }), cell = slice.cells!.find(cell => typeof cell.cell.value === "string" && cell.cell.value.length > 1)!, styles = await store.readStyles(), shared = readWorkbookV3Styles(styles.tokens), text = String(cell.cell.value);
        await store.writeStyles({ ...styles.tokens, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, richTextCells: [{ sheetId: cell.sheetId, row: cell.row, column: cell.column, text, runs: [{ text, cssClass: "node-rich-run" }] }] } as never } }, styles.themeCss + "\n.node-rich-run{font-weight:bold}");
        expect(openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }).getCell(cell.sheetId, cell.row, cell.column)?.html).toContain("node-rich-run"); const session = createWorkbookKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); await session.setCell(cell.sheetId, cell.row, cell.column, cell.cell); await session.flush(); await session.dispose(); expect(openDocument(await assembleWorkbookForRender(store), { kind: "workbook" }).getCell(cell.sheetId, cell.row, cell.column)?.html).not.toContain("node-rich-run");
    });

});

it("assembles current range threads and replies and excludes removed bodies without damaging adjacent objects", async () => {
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
    const files = await assembleWorkbookForRender(store);
    const current = openDocument(files, {kind:"workbook"}).snapshot();
    expect(current.annotations).toHaveLength(2);
    expect(current.annotations.some(a => a.annotationId === dropped.id)).toBe(false);
    const created = current.annotations.find(a => a.author?.name === "甲")!;
    expect(created).toMatchObject({status:"resolved",anchor:{kind:"cells",sheetId,ranges:[range]},replies:[{author:{name:"乙"}}]});
    expect(current.content!.html).toContain("新预算 &amp; &lt;b&gt;正文&lt;/b&gt;");
    expect(current.content!.html).toContain("已核对");
    expect(current.metadata.workbook.comments).toHaveLength(2);
});

it("assembles a new classic note without a pre-existing auxiliary part", async () => {
    const store = await nativeStore("xlsx","xlsx/01-values-text.xlsx");
    const session = createWorkbookKernelSession({actorId:"notes",store,clientOptions:{inlineFallback:true}});
    await session.open();
    try {
        await session.editComment(session.getStyles().workbook.sheets[0]!.sheetId, {kind:"add",format:"classic",author:"A",text:"印刷",
            range:{from:{row:1,column:1},to:{row:1,column:1}}});
        await session.flush();
    } finally { await session.dispose(); }
    const snapshot = openDocument(await assembleWorkbookForRender(store),{kind:"workbook"}).snapshot();
    expect(snapshot.content!.html).toContain("印刷");
    expect(snapshot.annotations).toHaveLength(1);
    expect(snapshot.metadata.workbook.comments![0]?.format).toBe("classic");
});
