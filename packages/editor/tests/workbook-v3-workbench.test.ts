import { describe, expect, it } from "vitest";
import { createWorkbookUIBrowser } from "../../../scripts/phase3-2-workbook-ui-benchmark.mjs";

describe("Workbook v3 workbench public interaction API", () => {
  it("keeps selection and summary reads on shared viewport frames and supports optional chrome", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 600, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook(); const s = window.workbookSession; await window.__workbookUIEditor.dispose();
        let calls = 0, events = 0; const original = s.getCell.bind(s), facade = new Proxy(s, { get(target, key) { return key === 'getCell' ? (...args) => { calls++; return original(...args); } : Reflect.get(target,key); } });
        const e = new window.workbookV3.WorkbookV3Editor(document.getElementById('host'), facade, { chrome: { footer: false, review: false } }); await e.ready; await e.surface.settled();
        const off = e.subscribe(() => events++);
        e.select({from:{row:10,column:0},to:{row:11,column:1}}); await e.clipboardReady();
        const state = e.getState(), selectionCalls = calls;
        const active = await e.readActiveCell();
        e.select({from:{row:0,column:0},to:{row:99,column:19}}); await e.clipboardReady(); const large = e.getState().summary;
        let suggestions=0;const originalSuggestions=e.surface.setSuggestions.bind(e.surface);e.surface.setSuggestions=ops=>{suggestions=ops.length;return originalSuggestions(ops);};
        await s.applyRemoteOps([{opId:{actor:'workbench-agent',seq:1},clock:500,chunkId:'s1.t0.0',branchId:'sug:hidden-chrome',actorKind:'agent',agentRunId:'hidden-chrome',payload:{kind:'map-set',nodeId:'15.1',key:'cell',value:{sheetId:'s1',row:15,column:1,cell:{value:777}}}}]);await e.settled();
        e.setMode('readonly'); const mode = e.getState().mode; off();
        const dom = {nodes:e.element.querySelectorAll('*').length, canvases:e.element.querySelectorAll('canvas').length, review:!!e.element.querySelector('[data-workbook-review]'), tabs:!!e.element.querySelector('select')};
        await e.dispose(); await s.dispose(); return {state, selectionCalls, calls, active, large, events, mode, dom, suggestions, errors:window.__workbookErrors};
      })()`);
      expect(result.selectionCalls).toBe(0); expect(result.calls).toBe(1);
      expect(result.state).toMatchObject({ activeSheetId: "s1", address: "A11:B12", summary: { truncated: false, totalCells: 4, count: 4, numericCount: 4, sum: 842, average: 210.5, min: 200, max: 221 } });
      expect(result.active).toMatchObject({ address: "B12", value: 221, row: 11, column: 1 });
      expect(result.large).toEqual({ totalCells: 2000, truncated: true }); expect(result.events).toBeGreaterThan(0); expect(result.mode).toBe("readonly");
      expect(result.dom).toMatchObject({ canvases: 2, review: false, tabs: false }); expect(result.dom.nodes).toBeLessThan(100); expect(result.suggestions).toBe(1); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });

  it("applies real styles with <=16 cell reads, preserving formulas/errors in one history entry", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook(); const s=window.workbookSession; await window.__workbookUIEditor.dispose();
        await s.setCells([{sheetId:'s1',row:0,column:0,cell:{value:null,formula:'=SUM(A2:A3)',styleId:0}},{sheetId:'s1',row:0,column:1,cell:{value:'#N/A',error:true,styleId:0}}]);
        const original=s.getCell.bind(s); let pending=0, peak=0, calls=0;
        const facade=new Proxy(s,{get(target,key){return key==='getCell'?async(...args)=>{pending++;calls++;peak=Math.max(peak,pending);try{return await original(...args);}finally{pending--;}}:Reflect.get(target,key);}});
        const e=new window.workbookV3.WorkbookV3Editor(document.getElementById('host'),facade);await e.ready;
        e.select({from:{row:0,column:0},to:{row:3,column:7}}); await e.clipboardReady();
        await e.applyStyleToSelection(2); const styled=await original('s1',0,0), error=await original('s1',0,1); await s.undo(); const undone=await original('s1',0,0); await s.redo();
        let invalid=false, over=false;try{await e.applyStyleToSelection(99);}catch{invalid=true;}
        e.select({from:{row:0,column:0},to:{row:99,column:19}});try{await e.applyStyleToSelection(1);}catch{over=true;}
        s.getCell=original;await e.dispose();await s.dispose();return{styled,error,undone,peak,calls,invalid,over,errors:window.__workbookErrors};
      })()`);
      expect(result.styled).toMatchObject({ formula: "=SUM(A2:A3)", value: 60, styleId: 2 }); expect(result.error).toMatchObject({ value: "#N/A", error: true, styleId: 2 });
      expect(result.undone.formula).toBe("=SUM(A2:A3)"); expect(result.undone.styleId ?? 0).toBe(0); expect(result.peak).toBeLessThanOrEqual(16); expect(result.calls).toBe(32);
      expect(result.invalid).toBe(true); expect(result.over).toBe(true); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });

  it("captures formulas only on copy/cut, rebases same-session paste and uses native cut move semantics", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook();const s=window.workbookSession;await window.__workbookUIEditor.dispose();
        await s.setCell('s1',0,3,{value:null,formula:'=A1+$B$2',styleId:2});
        const original=s.getCell.bind(s);let calls=0,pending=0,peak=0;
        const facade=new Proxy(s,{get(target,key){return key==='getCell'?async(...args)=>{calls++;pending++;peak=Math.max(peak,pending);try{return await original(...args);}finally{pending--;}}:Reflect.get(target,key);}});
        const e=new window.workbookV3.WorkbookV3Editor(document.getElementById('host'),facade);await e.ready;
        e.select({from:{row:0,column:3},to:{row:0,column:3}});await e.clipboardReady();const before=calls;
        const text=await e.copySelection();e.select({from:{row:0,column:4},to:{row:0,column:4}});await e.paste(text);const pasted=await original('s1',0,4);await s.undo();const undone=await original('s1',0,4);await s.redo();
        e.select({from:{row:0,column:3},to:{row:0,column:3}});const cut=await e.cutSelection();e.select({from:{row:1,column:3},to:{row:1,column:3}});await e.paste(cut);const moved=await original('s1',1,3),old=await original('s1',0,3);
        s.getCell=original;await e.dispose();await s.dispose();return{before,calls,peak,pasted,undone,moved,old,errors:window.__workbookErrors};
      })()`);
      expect(result.before).toBe(0); expect(result.calls).toBe(2); expect(result.peak).toBeLessThanOrEqual(16);
      expect(result.pasted.formula.replace(/[()]/g, "")).toBe("=B1+$B$2"); expect(result.pasted.styleId).toBe(2); expect(result.undone).toMatchObject({ value: 4 });
      expect(result.moved.formula.replace(/[()]/g, "")).toBe("=A1+$B$2"); expect(result.moved.styleId).toBe(2); expect(result.old.value).toBeNull(); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });

  it("uses real native clipboard events with bounded formula snapshots and atomic paste", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook();const s=window.workbookSession;await window.__workbookUIEditor.dispose();
        await s.setCell('s1',0,3,{value:null,formula:'=A1+$B$2',styleId:2});
        const original=s.getCell.bind(s);let pending=0,peak=0,calls=0;
        const facade=new Proxy(s,{get(target,key){return key==='getCell'?async(...args)=>{calls++;pending++;peak=Math.max(peak,pending);try{return await original(...args);}finally{pending--;}}:Reflect.get(target,key);}});
        const e=new window.workbookV3.WorkbookV3Editor(document.getElementById('host'),facade);await e.ready;
        e.select({from:{row:0,column:0},to:{row:3,column:7}});const tsv=await e.clipboardReady(),before=calls,data=new DataTransfer();
        e.surface.element.dispatchEvent(new ClipboardEvent('copy',{bubbles:true,cancelable:true,clipboardData:data}));
        e.select({from:{row:10,column:0},to:{row:10,column:0}});e.surface.element.dispatchEvent(new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:data}));await e.settled();
        const pasted=await original('s1',10,3);await s.undo();const restored=await original('s1',10,3);
        await e.dispose();await s.dispose();return{before,calls,peak,tsv,copied:data.getData('text/plain'),pasted,restored,errors:window.__workbookErrors};
      })()`);
      expect(result.before).toBe(0); expect(result.calls).toBe(32); expect(result.peak).toBeLessThanOrEqual(16); expect(result.copied).toBe(result.tsv);
      expect(result.pasted.formula.replace(/[()]/g, "")).toBe("=A11+$B$2"); expect(result.pasted.styleId).toBe(2); expect(result.restored).toMatchObject({ value: 203 }); expect(result.restored.formula).toBeUndefined(); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });

  it("finds loaded tiles only with bounds/cancellation and protects IME against formula-bar synchronization", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 1000, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession;
        const loaded=s.loadedChunkIds.slice();const found=await e.findInActiveSheet('2',{maxMatches:3});const after=s.loadedChunkIds.slice();
        const controller=new AbortController();controller.abort();let aborted=false;try{await e.findInActiveSheet('2',{signal:controller.signal});}catch(error){aborted=error.name==='AbortError';}
        e.select({from:{row:0,column:1},to:{row:0,column:1}});await e.beginEdit(0,1);const f=e.floatingEditor,changes=[];const original=f.options.onChange;f.options.onChange=value=>{changes.push(value);original?.(value);};
        f.element.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true}));f.element.value='中文';f.element.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertCompositionText',isComposing:true}));f.setValue('must not replace');await e.commitFormulaInput('must not commit');const held=f.element.value;
        f.element.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true}));f.setValue('=SUM(A1:A2)');const mirrored=e.getState().formulaInput;await e.commitFormulaInput(f.element.value);const committed=await s.getCell('s1',0,1);
        let single=false,badColumn=false;try{await e.sortSelection(false);}catch{single=true;}e.select({from:{row:10,column:0},to:{row:11,column:1}});try{await e.sortSelection(false,3);}catch{badColumn=true;}
        let rowLimit=false,columnLimit=false;try{await e.setSelectedAxisSize('row',546);}catch{rowLimit=true;}try{await e.setSelectedAxisSize('column',1786);}catch{columnLimit=true;}
        await e.dispose();await s.dispose();return{loaded,after,found,aborted,held,mirrored,committed,changes,single,badColumn,rowLimit,columnLimit,errors:window.__workbookErrors};
      })()`);
      expect(result.after).toEqual(result.loaded); expect(result.found).toHaveLength(3); expect(result.aborted).toBe(true);
      expect(result.held).toBe("中文"); expect(result.mirrored).toBe("=SUM(A1:A2)"); expect(result.committed).toMatchObject({ formula: "=SUM(A1:A2)", value: 20, styleId: 1 });
      expect(result.changes).toContain("中文"); expect(result.changes).toContain("=SUM(A1:A2)");
      for (const key of ["single", "badColumn", "rowLimit", "columnLimit"]) expect(result[key]).toBe(true); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });
});
