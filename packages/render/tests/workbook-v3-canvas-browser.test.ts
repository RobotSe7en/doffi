import { describe, expect, it } from "vitest";
declare global {
  interface Window { openWorkbook(): Promise<any>; __workbookUIEditor: any; workbookSession: any; workbookV3: any; workbookDigest(reset: boolean): Promise<number>; __workbookErrors: string[] }
}
import { createWorkbookUIBrowser } from "../../../scripts/phase3-2-workbook-ui-benchmark.mjs";
// Every test launches actual Chromium; no jsdom canvas/IME substitutes.
describe("Workbook v3 Canvas browser", () => {
  it("paints two canvases, frozen panes and merged geometry with constant DOM; reaches the final row", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate(async () => {
        await window.openWorkbook(); const editor = window.__workbookUIEditor, surface = editor.surface, before = editor.element.querySelectorAll("*").length, frozen = surface.cellRect(0, 0), merge = surface.cellRect(2, 1), mergeHit = surface.hitTest(merge.x + merge.width - 2, merge.y + merge.height - 2);
        const pixel = [...surface.gridCanvas.getContext("2d")!.getImageData(10, 10, 1, 1).data];
        surface.scroller.scrollBy(120, 400); await surface.settled(); const after = surface.cellRect(0, 0); await surface.scrollToCell(1048575, 16383, "start"); await surface.settled(); const last = surface.cellRect(1048575, 16383), hit = surface.hitTest(last.x + last.width / 2, last.y + last.height / 2); surface.scroller.scrollTo(0, 0); await surface.settled(); const returned = surface.cellRect(1, 1), nodes = editor.element.querySelectorAll("*").length, digest = await window.workbookDigest(false), canvases = [surface.gridCanvas, surface.interactionCanvas];
        await editor.dispose(); await window.workbookSession.dispose(); return { returned, before, nodes, frozen, after, mergeHit, hit, pixel, digest, cells: document.querySelectorAll("td,tr").length, empty: document.getElementById("host")!.childElementCount, zero: canvases.every(canvas => canvas.width === 0 && canvas.height === 0), errors: window.__workbookErrors };
      });
      expect(result.returned).toBeDefined(); expect(result.before).toBeLessThan(100); expect(result.nodes).toBeLessThan(100); expect(result.frozen).toEqual(result.after); expect(result.mergeHit).toMatchObject({ row: 2, column: 1 }); expect(result.hit).toMatchObject({ row: 1048575, column: 16383 }); expect(result.pixel[3]).toBe(255); expect(result.digest).toBe(0); expect(result.cells).toBe(0); expect(result.empty).toBe(0); expect(result.zero).toBe(true); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("paints gradient/pattern/diagonal/text and visual rules on a standard 2D fallback at high DPR", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, dpr: 2 });
    try {
      const result = await harness.page.evaluate(async () => {
        await window.openWorkbook(); const surface = window.__workbookUIEditor.surface, painter = new window.workbookV3.WorkbookCanvasCellPainter(document, window.workbookSession.getStyles().workbook, window.workbookSession.getStyles().themeCss), canvas = document.createElement("canvas"); canvas.width = 240; canvas.height = 80; const ctx = canvas.getContext("2d")!;
        ctx.fillStyle = "white"; ctx.fillRect(0, 0, 240, 80); painter.visual(ctx, { x: 0, y: 0, width: 100, height: 20 }, 50, { kind: "dataBar", ruleId: "bar", sheetId: "s1", ranges: [], priority: 1, minimum: 0, maximum: 100, color: "#008800" });
        painter.visual(ctx, { x: 100, y: 0, width: 100, height: 20 }, 100, { kind: "iconSet", ruleId: "icons", sheetId: "s1", ranges: [], priority: 1, thresholds: [30, 60], icons: ["down", "right", "circle"], colors: ["#f00", "#ff0", "#00f"] });
        const samples = [ctx.getImageData(10, 10, 1, 1).data, ctx.getImageData(80, 10, 1, 1).data, ctx.getImageData(110, 10, 1, 1).data].map(x => [...x]), dpr = surface.gridCanvas.width / surface.element.clientWidth, pattern = painter.style(2)["--office-cell-fill-kind"], diagonal = painter.style(1)["--office-cell-border-diagonal-up"];
        painter.dispose(); await window.__workbookUIEditor.dispose(); await window.workbookSession.dispose(); return { samples, dpr, pattern, diagonal };
      });
      expect(result.samples[0]).toEqual([0, 136, 0, 255]); expect(result.samples[1]).toEqual([255, 255, 255, 255]); expect(result.samples[2]).toEqual([0, 0, 255, 255]); expect(result.dpr).toBe(2); expect(result.pattern).toBe("lightGrid"); expect(result.diagonal).toBe("true");
    } finally { await harness.close(); }
  });
  it("projects sparse native rich runs without cell DOM and drops stale rich styles after text changes", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,ctx=e.surface.gridCanvas.getContext('2d'),calls=[],fill=ctx.fillText;
        ctx.fillText=function(text,x,y){calls.push({text,font:this.font,color:this.fillStyle,alignment:this.textAlign});return fill.call(this,text,x,y)};
        e.surface.invalidate();await e.surface.settled();const rich=calls.filter(call=>call.text==='粗'||call.text==='普'),numeric=calls.find(call=>call.text==='20');calls.length=0;
        await s.setCell('s1',1,7,{value:'changed'});e.surface.invalidate();await e.surface.settled();const stale=calls.some(call=>call.text==='粗'),changed=calls.some(call=>call.text==='changed');ctx.fillText=fill;
        const cells=document.querySelectorAll('td,tr').length;await e.dispose();await s.dispose();return {rich,numeric,stale,changed,cells};
      })()`);
      expect(result.rich).toEqual(expect.arrayContaining([expect.objectContaining({ text: "粗", color: "#ff0000", font: expect.stringMatching(/(?:bold|700)/) }), expect.objectContaining({ text: "普", color: "#0000ff" })])); expect(result.numeric.alignment).toBe("right"); expect(result.stale).toBe(false); expect(result.changed).toBe(true); expect(result.cells).toBe(0);
    } finally { await harness.close(); }
  });

});
