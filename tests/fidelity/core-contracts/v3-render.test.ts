import { resolveLocalBrowserExecutable } from "../../../scripts/playwright.mjs";
import { describe, expect, it } from "vitest";
import { renderToPdfPng } from "../../../packages/node/src/chunked/render-pdf-png.js";
import { encodeChunkSnapshot, InMemoryChunkStore } from "@doffi/core";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "@doffi/core/internal";
import { nativeStore, nativeVisualStore, pngColorCount } from "../shared/v3-fixtures.js";
const browserExecutable = resolveLocalBrowserExecutable();
const settings = { ...(browserExecutable ? { browserExecutable } : {}), timeoutMs: 30000, maxPixels: 256 * 1024 * 1024 };
function physicalPdfPages(bytes: Uint8Array): number { return Buffer.from(bytes).toString("latin1").match(/\/Type\s*\/Page\b/g)?.length ?? 0; }
async function threePageWord(): Promise<InMemoryChunkStore> {
    const files = new Map(createWordDocumentSource({ documentId: "node-pages" }));
    files.set("content.html", new TextEncoder().encode(new TextDecoder().decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: 3 }, (_, i) => `<p data-node-id="p${i}" style="${i ? "break-before:page;" : ""}font-size:12pt">Physical page ${i + 1} 中文</p>`).join(""))));
    const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
    await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
    for (const snap of plan.snapshots)
        await store.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), Math.max(...snap.operations.map(op => op.clock), 0));
    return store;
}
describe("Node v3 managed Chromium whole-document rendering", () => {
    it.each(["docx", "xlsx", "pptx"] as const)("renders native %s source to editable-source PDF and PNG with balanced lifecycle", async (kind) => {
        const store = await nativeStore(kind), events: string[] = [], pdf = await renderToPdfPng(store, { ...settings, onLifecycle: event => events.push(event) });
        expect(Buffer.from(pdf.bytes).subarray(0, 5).toString()).toBe("%PDF-");
        expect(physicalPdfPages(pdf.bytes)).toBe(pdf.report.pages.length);
        expect(pdf.report.pages.length).toBeGreaterThan(0);
        expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
        const png = await renderToPdfPng(store, { ...settings, format: "png", pageIndex: 0 });
        expect([...png.bytes.subarray(0, 8)]).toEqual([137, 80, 78, 71, 13, 10, 26, 10]);
        expect(png.pages).toHaveLength(1);
        if (kind === "xlsx")
            expect(await pngColorCount(png.bytes, [255, 199, 206])).toBeGreaterThan(10);
    });
    it("renders every physical Word page with the v3 bridge and exact PDF page count", async () => { const store = await threePageWord(), pdf = await renderToPdfPng(store, settings); expect(pdf.report.pages).toHaveLength(3); expect(physicalPdfPages(pdf.bytes)).toBe(3); expect(Object.keys(pdf.report.nodePages)).toEqual(expect.arrayContaining(["p0", "p1", "p2"])); const png = await renderToPdfPng(store, { ...settings, format: "png" }); expect(png.pages?.map(page => page.pageIndex)).toEqual([0, 1, 2]); });
    it("prints canonical native data bars and icon sets through the shared v3 painter in PNG and PDF", async () => {
        const store = await nativeVisualStore(), png = await renderToPdfPng(store, { ...settings, format: "png", pageIndex: 0, scale: 2 });
        expect(await pngColorCount(png.bytes, [51, 102, 204], 12)).toBeGreaterThan(20);
        expect(await pngColorCount(png.bytes, [81, 166, 106], 1)).toBeGreaterThan(8);
        const pdf = await renderToPdfPng(store, settings);
        expect(physicalPdfPages(pdf.bytes)).toBe(pdf.report.pages.length);
        expect(physicalPdfPages(pdf.bytes)).toBeGreaterThan(0);
        expect(Buffer.from(pdf.bytes).toString("latin1")).toMatch(/\/Subtype\s*\/Image\b/);
    });
    it("closes both isolated resources on cancellation after context creation", async () => {
        const store = await nativeStore("docx"), controller = new AbortController(), events: string[] = [];
        await expect(renderToPdfPng(store, { ...settings, signal: controller.signal, onLifecycle: event => {
                events.push(event);
                if (event === "context-open")
                    controller.abort();
            } })).rejects.toMatchObject({ code: "Cancelled" });
        expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
    });
    it("handles simultaneous stateless jobs and cancels only the chosen job", async () => {
        const store = await nativeStore("docx"), controller = new AbortController(), events: string[] = [];
        const outcomes = await Promise.allSettled([renderToPdfPng(store, { ...settings, signal: controller.signal, onLifecycle: event => {
                    events.push(event);
                    if (event === "context-open")
                        controller.abort();
                } }), renderToPdfPng(store, settings)]);
        expect(outcomes[0]!.status).toBe("rejected");
        expect(outcomes[1]!.status).toBe("fulfilled");
        expect(events.filter(event => event === "browser-close")).toHaveLength(1);
    });
    it("rejects input/pixel/output budgets and nonexistent pages and still releases contexts", async () => {
        const store = await nativeStore("docx");
        await expect(renderToPdfPng(store, { ...settings, maxInputBytes: 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
        for (const options of [{ format: "png" as const, maxPixels: 1 }, { maxOutputBytes: 1 }, { format: "png" as const, pageIndex: 9999 }]) {
            const events: string[] = [];
            await expect(renderToPdfPng(store, { ...settings, ...options, onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: options.pageIndex ? "InvalidRequest" : "ResourceLimitExceeded" });
            expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
        }
    });
    it("times out a blocked host read before opening any browser", async () => { const store = await nativeStore("docx"), events: string[] = [], blocked = { ...store, readManifest: () => new Promise<Uint8Array>(() => { }) } as unknown as Parameters<typeof renderToPdfPng>[0]; await expect(renderToPdfPng(blocked, { ...settings, timeoutMs: 20, onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "Timeout" }); expect(events).toEqual([]); });
    it("cleans up when a host font exceeds its byte quota", async () => { const store = await nativeStore("docx", "docx/09-chinese-fonts.docx"), events: string[] = []; await expect(renderToPdfPng(store, { ...settings, maxInputBytes: 1024 * 1024, webFonts: [{ family: "SimSun", aliases: ["宋体"], load: () => new Uint8Array(2 * 1024 * 1024) }], onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "ResourceLimitExceeded" }); expect(events.filter(event => event === "context-close")).toHaveLength(1); expect(events.filter(event => event === "browser-close")).toHaveLength(1); });
    it("times out an in-flight authorized font read and closes the already opened context", async () => {
        const store = await nativeStore("docx", "docx/09-chinese-fonts.docx"), events: string[] = [];
        await expect(renderToPdfPng(store, { ...settings, timeoutMs: 1500, webFonts: [{ family: "SimSun", aliases: ["宋体"], load: () => new Promise<Uint8Array>(() => { }) }], onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "Timeout" });
        expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
    });
    it("aborts cleanly during an in-flight font load with ConversionError and idempotent teardown", async () => {
        const store = await nativeStore("docx", "docx/09-chinese-fonts.docx"), events: string[] = [], controller = new AbortController();
        await expect(renderToPdfPng(store, { ...settings, signal: controller.signal, webFonts: [{ family: "SimSun", aliases: ["宋体"], load: () => { setTimeout(() => controller.abort(), 25); return new Promise<Uint8Array>(() => { }); } }], onLifecycle: event => events.push(event) })).rejects.toMatchObject({ code: "Cancelled" });
        expect(events).toEqual(["browser-open", "context-open", "context-close", "browser-close"]);
    });
});

it("uses the same edited landscape paper in the PDF media box and PNG pixels",async()=>{
    const {createWorkbookKernelSession,defaultWorkbookPrint}=await import("@doffi/core");
    const store=await nativeStore("xlsx","xlsx/01-values-text.xlsx");
    const session=createWorkbookKernelSession({store,actorId:"page-settings",clientOptions:{inlineFallback:true}});
    try {
        await session.open();
        const id=session.getStyles().workbook.sheets[0]!.sheetId;
        await session.setPrintSettings(id,{...defaultWorkbookPrint(),paper:{widthPt:612,heightPt:792},
            orientation:"landscape",headings:true,gridLines:true,areas:[{from:{row:0,column:0},to:{row:4,column:3}}],
            scale:{kind:"fit",width:1,height:1}});
        await session.flush();
    } finally {await session.dispose();}
    const pdf=await renderToPdfPng(store,settings);
    expect(pdf.report.pages).toHaveLength(1);
    expect(pdf.report.pages[0]!.setup).toMatchObject({width:792,height:612});
    expect(Buffer.from(pdf.bytes).toString("latin1")).toMatch(/\/MediaBox\s*\[0 0 792 612\]/);
    const png=await renderToPdfPng(store,{...settings,format:"png",pageIndex:0});
    const data=new DataView(png.bytes.buffer,png.bytes.byteOffset,png.bytes.length);
    expect([data.getUint32(16),data.getUint32(20)]).toEqual([1056,816]);
},60000);
