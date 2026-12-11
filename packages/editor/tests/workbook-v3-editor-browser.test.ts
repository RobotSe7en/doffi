import { describe, expect, it } from "vitest";
import { createWorkbookUIBrowser } from "../../../scripts/phase3-2-workbook-ui-benchmark.mjs";
// Browser tests requiring the integration coordinator's atomic/axis/edge/rule
// contracts run on the final integrated source, never patched production files.
describe("Workbook v3 editor browser", () => {
  it("keeps one IME textarea alive through scroll, commits formulas, copies TSV and switches mode without remounting", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,surface=e.surface,canvas=surface.gridCanvas;
        await e.beginEdit(0,0);const t=e.floatingEditor.element;t.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true,data:'中'}));t.value='中文😀';t.dispatchEvent(new InputEvent('input',{bubbles:true,data:'中文😀',inputType:'insertCompositionText',isComposing:true}));
        surface.scroller.scrollBy(0,150);await surface.settled();t.dispatchEvent(new KeyboardEvent('keydown',{bubbles:true,key:'Enter',isComposing:true}));const same=t===e.floatingEditor.element,held=e.floatingEditor.isComposing;
        t.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true,data:'中文😀'}));await e.floatingEditor.commit();const value=(await s.getCell('s1',0,0)).value;
        await e.beginEdit(0,0,'=1+2');const refs=surface.interactionCanvas;await e.floatingEditor.commit();await e.settled();const formula=await s.getCell('s1',0,0);
        e.select({from:{row:10,column:0},to:{row:11,column:1}});const tsv=await e.clipboardReady(),data=new DataTransfer();surface.element.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
        e.setMode('readonly');await e.beginEdit(0,0);const readonly=!e.floatingEditor;e.setMode('edit');const sameCanvas=canvas===surface.gridCanvas&&refs===surface.interactionCanvas;
        await e.dispose();await s.dispose();return {same,held,value,formula,tsv,copied:data.getData('text/plain'),readonly,sameCanvas,remaining:document.getElementById('host').childElementCount,errors:window.__workbookErrors};
      })()`);
      expect(result.same).toBe(true); expect(result.held).toBe(true); expect(result.value).toBe("中文😀"); expect(result.formula).toMatchObject({ value: 3, formula: "=1+2" }); expect(result.copied).toBe(result.tsv); expect(result.tsv).toBe("200\t201\n220\t221"); expect(result.readonly).toBe(true); expect(result.sameCanvas).toBe(true); expect(result.remaining).toBe(0); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("pastes/fills in one undo step, resizes persistently, navigates data boundaries and reviews both collaboration modes", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, conditional: true });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession;
        e.select({from:{row:10,column:0},to:{row:10,column:0}});await e.paste('1\t2\n3\t4');await s.undo();const undo=(await s.getCell('s1',10,0)).value===200&&(await s.getCell('s1',11,1)).value===221;await s.redo();
        await e.fill({from:{row:10,column:0},to:{row:11,column:0}},{from:{row:10,column:0},to:{row:13,column:0}});const fill=(await s.getCell('s1',13,0)).value;await s.undo();const fillUndo=(await s.getCell('s1',13,0)).value===260;
        const initialMax=e.surface.scroller.maxLeft;await s.setAxisSize('s1','column',2,103);e.surface.invalidate();await e.surface.settled();const width=(await s.queryAxisPosition('s1',0,2)).width,expanded=e.surface.scroller.maxLeft-initialMax;await s.undo();await e.surface.settled();const restored=e.surface.scroller.maxLeft===initialMax,original=(await s.queryAxisPosition('s1',0,2)).width;
        const edge=await s.findCellEdge('s1',0,0,1,0);
        const op={opId:{actor:'agent',seq:1},clock:500,chunkId:'s1.t0.0',branchId:'sug:test',actorKind:'agent',agentRunId:'test',payload:{kind:'map-set',nodeId:'15.0',key:'cell',value:{sheetId:'s1',row:15,column:0,cell:{value:777}}}};
        await s.applyRemoteOps([op]);const overlayBefore=(await s.getCell('s1',15,0)).value;await e.reviewBranch('sug:test',true,'agent:1');const accepted=(await s.getCell('s1',15,0)).value;
        await s.applyRemoteOps([{...op,opId:{actor:'agent',seq:2},clock:501,branchId:'sug:reject',agentRunId:'reject'}]);await e.reviewBranch('sug:reject',false);const rejected=s.suggestions().length===0;
        await s.applyRemoteOps([{...op,opId:{actor:'agent',seq:3},clock:502,branchId:'main',agentRunId:'direct',payload:{...op.payload,nodeId:'16.0',value:{sheetId:'s1',row:16,column:0,cell:{value:888}}}}]);await e.revertAgentRun('direct');const reverted=(await s.getCell('s1',16,0)).value===320;
        await e.setSheet('s2');await e.setSheet('s1');const dom=e.element.querySelectorAll('*').length,digest=await window.workbookDigest(false);await e.dispose();await s.dispose();return {undo,fill,fillUndo,width,expanded,restored,original,edge,overlayBefore,accepted,rejected,reverted,dom,digest,errors:window.__workbookErrors};
      })()`);
      expect(result.undo).toBe(true); expect(result.fill).toBe(7); expect(result.fillUndo).toBe(true); expect(result.width).toBe(103); expect(result.expanded).toBe(31); expect(result.restored).toBe(true); expect(result.original).toBe(72); expect(result.edge).toEqual({ row: 99, column: 0 }); expect(result.overlayBefore).toBe(300); expect(result.accepted).toBe(777); expect(result.rejected).toBe(true); expect(result.reverted).toBe(true); expect(result.dom).toBeLessThan(100); expect(result.digest).toBe(0); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("uses actual pointer/keyboard events for cell input, header resize and fill-handle drag", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      await harness.page.evaluate(() => window.openWorkbook());
      const cell = await harness.page.evaluate(() => window.__workbookUIEditor.surface.cellRect(4, 2));
      await harness.page.mouse.dblclick(cell.x + 20, cell.y + 10);
      const textarea = harness.page.locator("textarea[data-workbook-floating-editor]"); await textarea.waitFor(); await textarea.fill("42"); await textarea.press("Enter"); await harness.page.evaluate(() => window.__workbookUIEditor.settled());
      expect(await harness.page.evaluate(async () => (await window.workbookSession.getCell("s1", 4, 2)).value)).toBe(42);
      const row = await harness.page.evaluate(() => window.__workbookUIEditor.surface.cellRect(4, 0));
      await harness.page.mouse.move(20, row.y + row.height - 1); await harness.page.mouse.down(); await harness.page.mouse.move(20, row.y + row.height + 14, { steps: 4 }); await harness.page.mouse.up(); await harness.page.evaluate(() => window.__workbookUIEditor.settled());
      expect(await harness.page.evaluate(async () => (await window.workbookSession.queryAxisPosition("s1", 4, 0)).height)).toBe(row.height + 15);
      const column = await harness.page.evaluate(() => window.__workbookUIEditor.surface.cellRect(0, 1));
      await harness.page.mouse.move(column.x + column.width - 1, 12); await harness.page.mouse.down(); await harness.page.mouse.move(column.x + column.width + 13, 12, { steps: 4 }); await harness.page.mouse.up(); await harness.page.evaluate(() => window.__workbookUIEditor.settled());
      expect(await harness.page.evaluate(async () => (await window.workbookSession.queryAxisPosition("s1", 0, 1)).width)).toBe(column.width + 14);
      const drag = await harness.page.evaluate(async () => { const e = window.__workbookUIEditor; e.select({ from: { row: 10, column: 0 }, to: { row: 10, column: 0 } }); await e.paste("1\n3"); e.select({ from: { row: 10, column: 0 }, to: { row: 11, column: 0 } }); return { start: e.surface.cellRect(11, 0), end: e.surface.cellRect(13, 0) }; });
      await harness.page.mouse.move(drag.start.x + drag.start.width - 1, drag.start.y + drag.start.height - 1); await harness.page.mouse.down(); await harness.page.mouse.move(drag.end.x + 30, drag.end.y + drag.end.height - 2, { steps: 6 }); await harness.page.mouse.up(); await harness.page.evaluate(() => window.__workbookUIEditor.settled());
      expect(await harness.page.evaluate(async () => (await window.workbookSession.getCell("s1", 13, 0)).value)).toBe(7);
      await harness.page.evaluate(async () => { await window.__workbookUIEditor.dispose(); await window.workbookSession.dispose(); }); expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });
  it("resizes merged rows accurately after scrolling past col/row 0, caps large-selection prefetch and memoizes review DOM", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const info = await harness.page.evaluate(async () => {
        await window.openWorkbook();
        const e = window.__workbookUIEditor, s = window.workbookSession;
        await s.setAxisSize("s1", "row", 2, 32);
        e.surface.invalidate();
        await e.surface.settled();
        e.surface.scroller.scrollTo(90, 25);
        await e.surface.settled();
        return { topY: e.surface.cellRect(2, 1).y, height: e.surface.axisSize("row", 2) };
      });
      expect(info.height).toBe(32);
      await harness.page.mouse.move(20, info.topY + info.height - 1);
      await harness.page.mouse.down();
      await harness.page.mouse.move(20, info.topY + info.height - 1 + 14, { steps: 4 });
      await harness.page.mouse.up();
      await harness.page.evaluate(() => window.__workbookUIEditor.settled());
      expect(await harness.page.evaluate(async () => (await window.workbookSession.queryAxisPosition("s1", 2, 1)).height)).toBe(46);
      const perf = await harness.page.evaluate(async () => {
        const e = window.__workbookUIEditor, s = window.workbookSession, review = document.querySelector("[data-workbook-review]")!;
        const origGetCell = s.getCell.bind(s);
        let getCellCalls = 0, reviewMutations = 0;
        s.getCell = (...args: [string, number, number]) => { getCellCalls++; return origGetCell(...args); };
        const observer = new MutationObserver(() => { reviewMutations++; });
        observer.observe(review, { childList: true, subtree: true, attributes: true });
        e.select({ from: { row: 0, column: 0 }, to: { row: 99, column: 19 } });
        e.select({ from: { row: 1, column: 1 }, to: { row: 1, column: 1 } });
        await e.settled();
        observer.disconnect();
        s.getCell = origGetCell;
        await e.dispose();
        await s.dispose();
        return { getCellCalls, reviewMutations };
      });
      expect(perf.getCellCalls).toBe(0);
      expect(perf.reviewMutations).toBe(0);
      expect(harness.errors).toEqual([]);
    } finally { await harness.close(); }
  });

});
