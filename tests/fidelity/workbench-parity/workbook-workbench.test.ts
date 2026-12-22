import { describe, expect, it } from "vitest";
import { createWorkbookUIBrowser } from "../../performance/stress/workbook-ui-benchmark.mjs";

describe("Workbook workbench public interaction API", () => {
  it("keeps selection and summary reads on shared viewport frames and supports optional chrome", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 600, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook(); const s = window.workbookSession; await window.__workbookUIEditor.dispose();
        let calls = 0, events = 0; const original = s.getCell.bind(s), facade = new Proxy(s, { get(target, key) { return key === 'getCell' ? (...args) => { calls++; return original(...args); } : Reflect.get(target,key); } });
        const e = new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'), facade, { chrome: { footer: false, review: false } }); await e.ready; await e.surface.settled();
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
        const e=new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'),facade);await e.ready;
        e.select({from:{row:0,column:0},to:{row:3,column:7}}); await e.clipboardReady();
        await e.applyStyleToSelection(2); const styled=await original('s1',0,0), error=await original('s1',0,1); await s.undo(); const undone=await original('s1',0,0); await s.redo();
        let invalid=false, over=false;try{await e.applyStyleToSelection(99);}catch{invalid=true;}
        e.select({from:{row:0,column:0},to:{row:99,column:19}});try{await e.applyStyleToSelection(1);}catch{over=true;}
        await e.dispose();await s.dispose();return{styled,error,undone,peak,calls,invalid,over,errors:window.__workbookErrors};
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
        const e=new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'),facade);await e.ready;
        e.select({from:{row:0,column:3},to:{row:0,column:3}});await e.clipboardReady();const before=calls;
        const text=await e.copySelection();e.select({from:{row:0,column:4},to:{row:0,column:4}});await e.paste(text);const pasted=await original('s1',0,4);await s.undo();const undone=await original('s1',0,4);await s.redo();
        e.select({from:{row:0,column:3},to:{row:0,column:3}});const cut=await e.cutSelection();e.select({from:{row:1,column:3},to:{row:1,column:3}});await e.paste(cut);const moved=await original('s1',1,3),old=await original('s1',0,3);
        await e.dispose();await s.dispose();return{before,calls,peak,pasted,undone,moved,old,errors:window.__workbookErrors};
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
        const e=new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'),facade);await e.ready;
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
  it("routes row/column, merge, freeze, sorting and sheet operations through real Worker history", async () => {
    const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
    try {
      const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
        await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession;const step=async(name,action)=>{try{return await action();}catch(error){throw new Error(name+': '+error.message);}};
        const initial=e.getState();const id=await step("addSheet",()=>e.addSheet('日常工作'));
        await s.setCells([{sheetId:id,row:10,column:0,cell:{value:4}},{sheetId:id,row:10,column:1,cell:{value:1}},{sheetId:id,row:11,column:0,cell:{value:2}},{sheetId:id,row:11,column:1,cell:{value:3}}]);
        e.select({from:{row:10,column:0},to:{row:10,column:0}});await step("insertRows",()=>e.insertRows(10,1));const rowMoved=(await s.getCell(id,11,0)).value;
        const canUndo=e.getState().canUndo;await step("undo",()=>e.undo());const rowRestored=(await s.getCell(id,10,0)).value,canRedo=e.getState().canRedo;await step("redo",()=>e.redo());await step("deleteRows",()=>e.deleteRows(10,1));
        await step("insertColumns",()=>e.insertColumns(0,1));const columnMoved=(await s.getCell(id,10,1)).value;await step("deleteColumns",()=>e.deleteColumns(0,1));
        e.select({from:{row:10,column:0},to:{row:11,column:1}});await step("mergeSelection",()=>e.mergeSelection({ coveredContent: "clear" }));const merges=s.getStyles().workbook.sheets.find(sheet=>sheet.sheetId===id).metadata.merges.slice();
        await step("undo",()=>e.undo());const mergeUndo=(await s.getCell(id,11,1)).value;await step("redo",()=>e.redo());await step("unmergeSelection",()=>e.unmergeSelection());const unmerged=s.getStyles().workbook.sheets.find(sheet=>sheet.sheetId===id).metadata.merges.length;
        await step("undo",()=>e.undo());await step("undo",()=>e.undo());
        await step("setFreezeAtActiveCell",()=>e.setFreezeAtActiveCell());const frozen={rows:e.surface.axisMetrics.frozenRows,columns:e.surface.axisMetrics.frozenColumns};await step("clearFreeze",()=>e.clearFreeze());
        e.select({from:{row:10,column:0},to:{row:10,column:0}});await step("setSelectedAxisSize",()=>e.setSelectedAxisSize('row',27));await step("setSelectedAxisSize",()=>e.setSelectedAxisSize('column',91));const sized=await s.queryAxisPosition(id,10,0);
        e.select({from:{row:10,column:0},to:{row:11,column:1}});await step("sortSelection",()=>e.sortSelection(true));const sorted=(await s.getCell(id,10,0)).value;await step("undo",()=>e.undo());
        e.select({from:{row:10,column:0},to:{row:10,column:0}});await step("filterByActiveColumn",()=>e.filterByActiveColumn());const filtered=await s.readFilterState(id);await step("clearActiveFilter",()=>e.clearActiveFilter());
        await step("renameSheet",()=>e.renameSheet('已重命名'));const renamed=e.getState().sheets.find(sheet=>sheet.sheetId===id).name;
        await step("setSheet",()=>e.setSheet('s1'));await step("setSheet",()=>e.setSheet(id));await step("deleteSheet",()=>e.deleteSheet());const final=e.getState();
        await step("dispose",()=>e.dispose());await s.dispose();return{initial,canUndo,canRedo,rowMoved,rowRestored,columnMoved,merges,mergeUndo,unmerged,frozen,sized,sorted,filtered:!!filtered,renamed,final,errors:window.__workbookErrors};
      })()`);
      expect(result.initial.canUndo).toBe(false); expect(result.canUndo).toBe(true); expect(result.canRedo).toBe(true);
      expect(result.rowMoved).toBe(4); expect(result.rowRestored).toBe(4); expect(result.columnMoved).toBe(4);
      expect(result.merges).toEqual([{ from: { row: 10, column: 0 }, to: { row: 11, column: 1 } }]); expect(result.mergeUndo).toBe(3); expect(result.unmerged).toBe(0);
      expect(result.frozen).toEqual({ rows: 11, columns: 1 }); expect(result.sized).toMatchObject({ height: 27, width: 91 }); expect(result.sorted).toBe(2); expect(result.filtered).toBe(true);
      expect(result.renamed).toBe("已重命名"); expect(result.final.sheets).toHaveLength(2); expect(result.final.activeSheetId).toBe("s1"); expect(result.errors).toEqual([]);
    } finally { await harness.close(); }
  });

});

it("awaits an in-flight native commit once and preserves a later host selection", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20 });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
      await window.openWorkbook(); const s=window.workbookSession; await window.__workbookUIEditor.dispose();
      let release,started; const gate=new Promise(resolve=>release=resolve), entered=new Promise(resolve=>started=resolve), original=s.setCell.bind(s);
      const facade=new Proxy(s,{get(target,key){return key==='setCell'?async(...args)=>{started();await gate;return original(...args);}:Reflect.get(target,key);}});
      const e=new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'),facade,{chrome:{footer:false,review:false}}); await e.ready;
      e.select({from:{row:0,column:0},to:{row:0,column:0}}); await e.beginEdit(0,0,'7');
      const floating=e.floatingEditor,first=floating.commit('enter'),second=floating.commit();let finished=false;const waiting=e.settled().then(()=>finished=true);
      await entered;const before=finished;e.select({from:{row:0,column:7},to:{row:0,column:7}});release();await first;await second;await waiting;
      const held=e.getState().address,value=(await s.getCell('s1',0,0)).value;
      e.select({from:{row:1,column:0},to:{row:1,column:0}});await e.beginEdit(1,0,'9');e.floatingEditor.element.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));await e.settled();
      const moved=e.getState().address,next=(await s.getCell('s1',1,0)).value;await e.dispose();await s.dispose();return{same:first===second,before,held,value,moved,next,errors:window.__workbookErrors};
    })()`);
    expect(result).toEqual({ same: true, before: false, held: "H1", value: 7, moved: "A3", next: 9, errors: [] });
  } finally { await harness.close(); }
});

it("orders loaded tiles by row and column, batches axis history and ignores frame-only notifications", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 800, columns: 20, formulas: 20 });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async () => {
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,baseline=(await s.queryAxisPosition('s1',10,0)).height;
      await s.ensureChunksLoaded(['s1.t2.0','s1.t1.0']);
      await s.setCells([{sheetId:'s1',row:600,column:0,cell:{value:'needle'}},{sheetId:'s1',row:300,column:0,cell:{value:'needle'}},{sheetId:'s1',row:1,column:40,cell:{value:'needle'}},{sheetId:'s1',row:2,column:0,cell:{value:'needle'}}]);
      const found=await e.findInActiveSheet('needle',{maxMatches:3});
      e.select({from:{row:10,column:0},to:{row:12,column:0}});await e.setSelectedAxisSize('row',37);
      const sized=await Promise.all([10,11,12].map(row=>s.queryAxisPosition('s1',row,0)));await e.undo();
      const undone=await Promise.all([10,11,12].map(row=>s.queryAxisPosition('s1',row,0)));await e.redo();
      const redone=await Promise.all([10,11,12].map(row=>s.queryAxisPosition('s1',row,0)));
      e.select({from:{row:0,column:0},to:{row:1024,column:0}});let over=false;try{await e.setSelectedAxisSize('row',30);}catch(error){over=error.code==='ResourceLimitExceeded';}
      await e.settled();await e.clipboardReady();let events=0;const off=e.subscribe(()=>events++);
      for(let i=0;i<5;i++)e.surface.element.dispatchEvent(new Event('doffi-workbook-frame'));const frameEvents=events;off();
      await e.dispose();await s.dispose();return{baseline,found:found.map(at=>[at.row,at.column]),sized:sized.map(at=>at.height),undone:undone.map(at=>at.height),redone:redone.map(at=>at.height),frameEvents,over,errors:window.__workbookErrors};
    })()`);
    expect(result.found).toEqual([[1, 40], [2, 0], [300, 0]]);
    expect(result.sized).toEqual([37, 37, 37]); expect(result.undone).toEqual([result.baseline, result.baseline, result.baseline]); expect(result.redone).toEqual([37, 37, 37]);
    expect(result.frameEvents).toBe(0); expect(result.over).toBe(true); expect(result.errors).toEqual([]);
  } finally { await harness.close(); }
});
