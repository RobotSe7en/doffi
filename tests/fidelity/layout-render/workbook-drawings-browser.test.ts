import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { createWorkbookUIBrowser } from "../../performance/stress/workbook-ui-benchmark.mjs";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";

it.each(["07-three-charts.xlsx", "08-images-shapes.xlsx"])("previews native %s above the real Worker Canvas without changing its source", async file => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/" + file, import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const editor=window.__workbookUIEditor,session=window.workbookSession,surface=editor.surface,layer=surface.element.querySelector('[data-doffi-workbook-drawings]'),root=layer?.shadowRoot;
      const native=session.getStyles().workbook.nativeMetadata,objects=native.objects.filter(object=>object.sheetId===surface.sheetId),visible=root?[...root.querySelectorAll('[data-office-view="workbook-drawing"]')]:[];
      const before={revision:session.previewRevision,undo:session.canUndo,manifest:JSON.stringify(session.getManifest())};
      const objectsBefore=visible.map(node=>({id:node.dataset.sourceNodeId,pane:node.dataset.pane,width:node.getBoundingClientRect().width,height:node.getBoundingClientRect().height}));
      for(const [x,y]of [[0,120],[80,0],[-80,-120]]){surface.scroller.scrollBy(x,y);await surface.settled();}
      const digest=await window.workbookDigest(false)+(window.__workbookUIDigestCalls??0),after={revision:session.previewRevision,undo:session.canUndo,manifest:JSON.stringify(session.getManifest())},canvases=surface.element.querySelectorAll('canvas').length;
      const urls=[];const revoke=URL.revokeObjectURL;URL.revokeObjectURL=url=>{urls.push(url);revoke.call(URL,url)};
      const currentImage=root?.querySelector('img'),imageInfo=currentImage?{complete:currentImage.complete,width:currentImage.naturalWidth,src:currentImage.src}:undefined,sourceText=root?.textContent??'',chartCount=root?.querySelectorAll('[data-office-view="workbook-chart"]').length??0,svgCount=root?.querySelectorAll('svg').length??0;
      await editor.dispose();await session.dispose();URL.revokeObjectURL=revoke;
      return{objects:objects.map(object=>({id:object.nodeId,kind:object.kind})),objectsBefore,visible:visible.length,imageInfo,sourceText,chartCount,svgCount,digest,before,after,canvases,urls,empty:document.getElementById('host').childElementCount,errors:window.__workbookErrors};
    })()`);
    expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    expect(result.visible).toBeGreaterThan(0); expect(result.objectsBefore.every((object: any) => object.width > 0 && object.height > 0)).toBe(true);
    expect(new Set(result.objectsBefore.map((object: any) => object.id))).toEqual(new Set(result.objects.map((object: any) => object.id)));
    expect(result.before).toEqual(result.after); expect(result.canvases).toBe(2); expect(result.digest).toBe(0); expect(result.empty).toBe(0);
    if (file.includes("images")) { expect(result.imageInfo).toMatchObject({ complete: true }); expect(result.imageInfo.width).toBeGreaterThan(0); expect(result.imageInfo.src).toMatch(/^blob:/); expect(result.urls).toContain(result.imageInfo.src); }
    else { expect(result.chartCount).toBe(3); expect(result.svgCount).toBeGreaterThanOrEqual(3); expect(result.sourceText).not.toContain("Chart data unavailable"); }
  } finally { await harness.close(); }
}, 120000);

it("rejects executable attributes and external inline CSS before connecting chunk auxiliary content", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))) });
  const external: string[] = []; harness.page.on("request", request => { if (request.url().includes("doffi-preview-blocked.invalid")) external.push(request.url()); });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,store=window.workbookStore;await e.dispose();await s.dispose();const original=await store.readStyles(),failures=[];
      for(const attack of ['url','escaped','handler']){
        const tokens=JSON.parse(JSON.stringify(original.tokens)),template=document.createElement('template');template.innerHTML=tokens.workbook.data.auxiliaryContent;const source=template.content.querySelector('[data-office-kind="image"]');
        if(attack==='handler')source.setAttribute('onclick','window.__unsafeExecuted=true');else source.setAttribute('style','background-image:'+(attack==='escaped'?'u'+String.fromCharCode(92)+'72 l':'url')+'(https://doffi-preview-blocked.invalid/image.png)');
        tokens.workbook.data.auxiliaryContent=template.innerHTML;await store.writeStyles(tokens,original.themeCss);const v=window.doffiWorkbook,session=v.createWorkbookKernelSession({actorId:'unsafe-'+attack,store,clientOptions:{createWorker:()=>new Worker('/worker.js')}});await session.open();let rejected=false;const editor=new v.WorkbookEditorController(document.getElementById('host'),session,{onError:()=>{rejected=true}});
        try{await editor.ready;await editor.surface.settled()}catch{rejected=true}finally{failures.push(rejected);await editor.dispose();await session.dispose()}
      }
      return{failures,executed:window.__unsafeExecuted??false,empty:document.getElementById('host').childElementCount};
    })()`);
    expect(result.failures).toEqual([true, true, true]); expect(result.executed).toBe(false); expect(result.empty).toBe(0); expect(external).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("projects a native visible classic note without exposing raw VML or creating grid cell DOM", async () => {
  const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/09-classic-notes.xlsx", import.meta.url)))));
  const part = "xl/drawings/comments.vml";
  files.set(part, new TextEncoder().encode(new TextDecoder().decode(files.get(part)).replace("visibility:hidden", "visibility:visible").replace("5, 20, 5, 4", "30, 20, 100, 4")));
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: writeOpcZip(files) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,layer=e.surface.element.querySelector('[data-doffi-workbook-drawings]'),root=layer?.shadowRoot,box=root?.querySelector('[data-office-view="workbook-note-box"]'),before=s.previewRevision,text=box?.textContent??'',notes=root?.querySelectorAll('[data-office-view="workbook-note-box"]').length??0;const area=root?.querySelector('[data-office-view="workbook-note"] [style*="flex-direction"]'),r=area?.getBoundingClientRect(),hit=r&&document.elementFromPoint(r.x+2,r.y+2),hitInNote=!!hit&&!!box?.contains(hit),pointer=area&&getComputedStyle(area).pointerEvents;
      e.surface.scroller.scrollBy(32,24);await e.surface.settled();const unchanged=before===s.previewRevision&&!s.canUndo,raw=root?.querySelectorAll('shape,shapetype,ClientData').length??0,cells=e.element.querySelectorAll('td,tr').length;
      const extentBefore={left:e.surface.scroller.maxLeft,top:e.surface.scroller.maxTop},count=()=>root.querySelectorAll('[data-office-view="workbook-note-box"]').length;
      await s.deleteRows(e.surface.sheetId,1,1);await e.surface.settled();const afterDelete=count(),extentAfter={left:e.surface.scroller.maxLeft,top:e.surface.scroller.maxTop},size=e.surface.viewportSize,metrics=e.surface.axisMetrics,gridExtent={left:Math.max(0,metrics.totalWidth-size.width),top:Math.max(0,metrics.totalHeight-size.height)};
      await s.undo();await e.surface.settled();const afterUndo=count(),restoredExtent={left:e.surface.scroller.maxLeft,top:e.surface.scroller.maxTop};await s.redo();await e.surface.settled();const afterRedo=count();
      await e.dispose();await s.dispose();return{text,notes,unchanged,raw,cells,hitInNote,pointer,afterDelete,afterUndo,afterRedo,extentBefore,extentAfter,gridExtent,restoredExtent,errors:window.__workbookErrors};
    })()`);
    expect(result.hitInNote).toBe(false); expect(result.pointer).toBe("none"); expect(result.notes).toBeGreaterThan(0); expect(result.text).toContain("预算😀禰󠄀"); expect(result.unchanged).toBe(true); expect(result.raw).toBe(0); expect(result.cells).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
    expect(result.afterDelete).toBe(0); expect(result.afterUndo).toBe(result.notes); expect(result.afterRedo).toBe(0);
    expect(result.extentBefore.left).toBeGreaterThan(result.extentAfter.left); expect(result.extentBefore.top).toBeGreaterThan(result.extentAfter.top);
    expect(result.extentAfter).toEqual(result.gridExtent); expect(result.restoredExtent).toEqual(result.extentBefore);
  } finally { await harness.close(); }
}, 120000);

it("discards a delayed image response after switching sheets and releases both surfaces", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const old=window.__workbookUIEditor,s=window.workbookSession,store=window.workbookStore,blank=await s.addSheet('blank');await old.dispose();
      const sha=Object.values(s.getStyles().workbook.assets)[0].sha256,read=store.readRange.bind(store);let begin,release;const started=new Promise(resolve=>begin=resolve),gate=new Promise(resolve=>release=resolve);store.readRange=async(id,offset,length)=>{if(id===sha){begin();await gate;}return read(id,offset,length)};
      const created=[],revoked=[],create=URL.createObjectURL,revoke=URL.revokeObjectURL;URL.createObjectURL=blob=>{const url=create.call(URL,blob);created.push(url);return url};URL.revokeObjectURL=url=>{revoked.push(url);revoke.call(URL,url)};
      const editor=new window.doffiWorkbook.WorkbookEditorController(document.getElementById('host'),s,{onError:error=>window.__workbookErrors.push(String(error))});const opening=editor.ready;await started;const switching=editor.surface.setSheet(blank);release();await opening;await switching;await editor.surface.settled();
      const layer=editor.surface.element.querySelector('[data-doffi-workbook-drawings]'),published=layer?.shadowRoot?.querySelectorAll('[data-office-view="workbook-drawing"],img').length??0,active=editor.surface.sheetId;
      await editor.dispose();await s.dispose();URL.createObjectURL=create;URL.revokeObjectURL=revoke;return{active,blank,published,created,revoked,empty:document.getElementById('host').childElementCount,errors:window.__workbookErrors};
    })()`);
    expect(result.active).toBe(result.blank); expect(result.published).toBe(0); expect(result.revoked.sort()).toEqual(result.created.sort()); expect(result.empty).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("bounds connected object sources and image reads while scrolling hundreds of offscreen drawings", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();let e=window.__workbookUIEditor;const s=window.workbookSession,store=window.workbookStore;await e.dispose();
      const {tokens,themeCss}=await store.readStyles(),shared=tokens.workbook.data,native=shared.nativeMetadata,template=document.createElement('template');template.innerHTML=shared.auxiliaryContent;const content=template.content.querySelector('[data-office-kind="workbook-content"]'),original=native.objects.find(object=>object.kind==='text'),source=[...content.children].find(node=>node.dataset.nodeId===original.nodeId);
      for(let i=0;i<300;i++){const clone=source.cloneNode(true),map=new Map();for(const node of [clone,...clone.querySelectorAll('[data-node-id]')]){const id=node.dataset.nodeId;map.set(id,id+'-offscreen-'+i);node.dataset.nodeId=map.get(id)}native.objects.push({...original,nodeId:clone.dataset.nodeId,nativeId:'offscreen-'+i,anchor:{kind:'absolute',xPt:60,yPt:2000+i*100,widthPt:300,heightPt:90}});content.append(clone)}
      shared.auxiliaryContent=template.innerHTML;await store.writeStyles(tokens,themeCss+'[data-office-kind="text"] p,[data-office-kind="text"] span{font-family:"Doffi Missing Preview Face"!important;--office-font-ascii:"Doffi Missing Preview Face";--office-font-eastAsia:"Doffi Missing Preview Face"}');await s.dispose();const v=window.doffiWorkbook,session=v.createWorkbookKernelSession({actorId:'many-drawings',store,clientOptions:{createWorker:()=>new Worker('/worker.js')}});await session.open();
      let observer;const watched=new Set(),count=root=>{let total=0;for(const element of root.querySelectorAll('*')){total++;if(element.shadowRoot){if(observer&&!watched.has(element.shadowRoot)){watched.add(element.shadowRoot);observer.observe(element.shadowRoot,{childList:true,subtree:true})}total+=count(element.shadowRoot)}}return total},reads=store.readRange.bind(store);let assetReads=0;store.readRange=async(...args)=>{assetReads++;return reads(...args)};
      let peak=0;observer=new MutationObserver(()=>{peak=Math.max(peak,count(document.getElementById('host')))});observer.observe(document.getElementById('host'),{childList:true,subtree:true});
      const fontReports=[];e=new v.WorkbookEditorController(document.getElementById('host'),session,{onError:error=>window.__workbookErrors.push(String(error)),onFontDiagnostics:fonts=>fontReports.push(...fonts)});await e.ready;const readyImages=e.surface.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot.querySelectorAll('img').length;await e.surface.settled();let offscreenClones=0,sourceParses=0;const cloneNode=Node.prototype.cloneNode,html=Object.getOwnPropertyDescriptor(Element.prototype,'innerHTML');Node.prototype.cloneNode=function(deep){if(deep&&this.dataset?.nodeId?.includes('-offscreen-'))offscreenClones++;return cloneNode.call(this,deep)};Object.defineProperty(Element.prototype,'innerHTML',{...html,set(value){if(this.localName==='template'&&String(value).includes('workbook-content'))sourceParses++;html.set.call(this,value)}});for(let i=0;i<3;i++){e.surface.scroller.scrollBy(0,120);await e.surface.settled()}await session.setCell(e.surface.sheetId,0,0,{value:42});await e.surface.settled();const hot={offscreenClones,sourceParses};Node.prototype.cloneNode=cloneNode;Object.defineProperty(Element.prototype,'innerHTML',html);e.surface.scroller.scrollTo(0,0);await e.surface.settled();const initialReads=assetReads,layer=e.surface.element.querySelector('[data-doffi-workbook-drawings]'),first=layer.shadowRoot.querySelectorAll('[data-office-view="workbook-drawing"]').length;
      e.surface.scroller.scrollTo(0,e.surface.scroller.maxTop);await e.surface.settled();const last=[...layer.shadowRoot.querySelectorAll('[data-office-view="workbook-drawing"]')].map(node=>node.dataset.sourceNodeId);e.surface.scroller.scrollTo(0,0);await e.surface.settled();peak=Math.max(peak,count(e.element));const afterReads=assetReads,cells=e.element.querySelectorAll('td,tr').length;observer.disconnect();await e.dispose();await session.dispose();return{first,last,peak,initialReads,afterReads,cells,fontReports,hot,readyImages,empty:document.getElementById('host').childElementCount,errors:window.__workbookErrors};
    })()`);
    expect(result.readyImages).toBe(1); expect(result.hot).toEqual({ offscreenClones: 0, sourceParses: 0 }); expect(result.fontReports).toEqual(expect.arrayContaining([expect.objectContaining({ requestedFamily: "Doffi Missing Preview Face", substituted: true })])); expect(result.first).toBe(3); expect(result.last).toEqual(expect.arrayContaining([expect.stringContaining("-offscreen-299")])); expect(result.last.length).toBeLessThan(12);
    expect(result.peak).toBeLessThan(1000); expect(result.initialReads).toBe(1); expect(result.afterReads).toBe(1); expect(result.cells).toBe(0); expect(result.empty).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("clips rotated cropped objects into four frozen panes, shares safe URLs and preserves geometry through native reopen", async () => {
  const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url)))));
  const sheetPath = "xl/worksheets/sheet1.xml", xml = new TextDecoder().decode(files.get(sheetPath));
  files.set(sheetPath, new TextEncoder().encode(xml.replace("</sheetData>", '<row r="40"><c r="L40"><v>0</v></c></row></sheetData>')));
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: writeOpcZip(files) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();let e=window.__workbookUIEditor,s=window.workbookSession;const v=window.doffiWorkbook,sheet=e.surface.sheetId;
      await s.setFreeze(sheet,4,3);await e.surface.settled();
      const read=()=>{const surface=e.surface,layer=surface.element.querySelector('[data-doffi-workbook-drawings]'),root=layer.shadowRoot,origin=layer.getBoundingClientRect(),imageObject=s.getStyles().workbook.nativeMetadata.objects.find(object=>object.kind==='image');return{frozenWidth:surface.axisMetrics.frozenWidth,frozenHeight:surface.axisMetrics.frozenHeight,fragments:[...root.querySelectorAll('[data-office-view="workbook-drawing"]')].map(node=>{const r=node.getBoundingClientRect(),body=node.firstElementChild;return{id:node.dataset.sourceNodeId,pane:node.dataset.pane,x:r.x-origin.x,y:r.y-origin.y,width:r.width,height:r.height,transform:body.style.transform,bodyWidth:body.getBoundingClientRect().width}}),images:[...root.querySelectorAll('img')].map(image=>({src:image.src,left:image.style.left,top:image.style.top,width:image.style.width,height:image.style.height,natural:image.naturalWidth})),imageId:imageObject.nodeId,text:root.textContent}};
      const before=read();e.setMode('edit');await e.surface.settled();const editing=read();e.surface.scroller.scrollTo(36,20);await e.surface.settled();const scrolled=read();
      await s.setAxisSize(sheet,'column',1,0);await e.surface.settled();const hidden=read();await s.undo();await e.surface.settled();const restored=read();
      e.surface.scroller.scrollTo(0,0);await e.surface.settled();await s.flush();const output=await window.workbookOffice.exportChunkedPackageToXlsx(window.workbookStore),digest=await window.workbookDigest(false)+(window.__workbookUIDigestCalls??0);
      const store=window.createWorkbookMemoryStore();await window.workbookOffice.importXlsxToChunkedPackage(output.bytes,store,{documentId:'drawing-reopen'});await e.dispose();await s.dispose();
      s=v.createWorkbookKernelSession({actorId:'drawing-reopen',store,clientOptions:{createWorker:()=>new Worker('/worker.js')}});await s.open();e=new v.WorkbookEditorController(document.getElementById('host'),s,{onError:error=>window.__workbookErrors.push(String(error))});await e.ready;await e.surface.settled();const reopened=read();await e.dispose();await s.dispose();
      return{before,editing,scrolled,hidden,restored,reopened,digest,errors:window.__workbookErrors};
    })()`);
    expect(result.editing).toEqual(result.before);
    const imageParts = result.before.fragments.filter((fragment: any) => fragment.id === result.before.imageId);
    expect(new Set(imageParts.map((fragment: any) => fragment.pane))).toEqual(new Set(["corner", "frozenRows", "frozenColumns", "body"]));
    expect(result.before.images.every((image: any) => image.natural > 0 && image.width === "125%" && image.height === "111.111%" && image.left === "-12.5%")).toBe(true);
    expect(new Set(result.before.images.map((image: any) => image.src)).size).toBe(1); expect(imageParts.every((fragment: any) => fragment.transform.includes("rotate(15deg)"))).toBe(true);
    for (const state of [result.before, result.scrolled, result.hidden, result.restored, result.reopened]) for (const fragment of state.fragments) {
      expect(fragment.x).toBeGreaterThanOrEqual(-.01); expect(fragment.y).toBeGreaterThanOrEqual(-.01);
      if (fragment.pane === "corner" || fragment.pane === "frozenColumns") expect(fragment.x + fragment.width).toBeLessThanOrEqual(state.frozenWidth + .02);
      else expect(fragment.x).toBeGreaterThanOrEqual(state.frozenWidth - .02);
      if (fragment.pane === "corner" || fragment.pane === "frozenRows") expect(fragment.y + fragment.height).toBeLessThanOrEqual(state.frozenHeight + .02);
      else expect(fragment.y).toBeGreaterThanOrEqual(state.frozenHeight - .02);
    }
    expect(result.hidden.frozenWidth).toBeLessThan(result.before.frozenWidth); expect(result.restored.fragments).toEqual(result.scrolled.fragments);
    expect(result.reopened.fragments).toEqual(result.before.fragments); expect(result.reopened.images.map((image: any) => ({ ...image, src: "" }))).toEqual(result.before.images.map((image: any) => ({ ...image, src: "" })));
    expect(result.before.text).toContain("绝对位置文本框 ABC 中文😀"); expect(result.digest).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("plots current formula values, diagnoses unavailable results and refreshes after edit/Undo in the classic Worker", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/07-three-charts.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,native=s.getStyles().workbook.nativeMetadata,chartIds=native.charts.map(chart=>chart.chartId),read=()=>s.readChartData({...window.doffiWorkbook.DEFAULT_CHART_READ_LIMITS,documentId:s.getManifest().documentId,revision:s.previewRevision,chartIds});
      const initial=await read(),reference=initial.charts[0].references.find(entry=>entry.role==='series-values'&&entry.data.kind==='cells'),area=reference.data.areas[0],at={sheetId:area.range.sheetId,row:area.cells[0].row,column:area.cells[0].column},pick=response=>response.charts[0].references.find(entry=>entry.role==='series-values').data.areas[0].cells[0];
      const original=pick(initial),before=e.surface.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot.textContent;
      await s.setCell(at.sheetId,at.row,at.column,{value:987654,formula:'=SUM(B3:B4)'});await e.surface.settled();const edited=pick(await read()),changed=e.surface.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot.textContent;
      await s.setCell(at.sheetId,at.row,at.column,{value:987654,formula:'=DOFFI_UNSUPPORTED(1)'});await e.surface.settled();const unavailable=pick(await read()),diagnostics=window.__workbookDiagnostics??[];
      await s.undo();await e.surface.settled();const undoUnavailable=pick(await read());await s.undo();await e.surface.settled();const undo=pick(await read());
      const bars=()=>e.surface.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot.querySelectorAll('[data-sdk-chart-point="column"]').length,visibleBars=bars();
      await s.setAxisSize(at.sheetId,'row',at.row,0);await e.surface.settled();const rowHidden=pick(await read()),rowBars=bars();await s.undo();await e.surface.settled();const rowUndoBars=bars();
      await s.setAxisSize(at.sheetId,'column',at.column,0);await e.surface.settled();const columnHidden=pick(await read()),columnBars=bars();await s.undo();await e.surface.settled();const columnUndoBars=bars();
      let stale=false,budget=false;try{await s.readChartData({...window.doffiWorkbook.DEFAULT_CHART_READ_LIMITS,documentId:s.getManifest().documentId,revision:0,chartIds})}catch{stale=true}try{await s.readChartData({...window.doffiWorkbook.DEFAULT_CHART_READ_LIMITS,maxPoints:1,documentId:s.getManifest().documentId,revision:s.previewRevision,chartIds})}catch{budget=true}
      const digest=await window.workbookDigest(false)+(window.__workbookUIDigestCalls??0);await e.dispose();await s.dispose();return{original,edited,unavailable,undoUnavailable,undo,before,changed,diagnostics,stale,budget,digest,visibleBars,rowHidden,rowBars,rowUndoBars,columnHidden,columnBars,columnUndoBars,errors:window.__workbookErrors};
    })()`);
    expect(result.edited.value).toEqual({ type: "number", value: 13 }); expect(result.edited.state).toBe("valid");
    expect(result.unavailable.state).toBe("unavailable"); expect(result.unavailable.value).toEqual({ type: "blank" });
    expect(result.undoUnavailable.value).toEqual(result.edited.value); expect(result.undo.value).toEqual(result.original.value);
    expect(result.visibleBars).toBe(6); expect(result.rowHidden).toMatchObject({ rowHidden: true, columnHidden: false }); expect(result.rowBars).toBe(4); expect(result.rowUndoBars).toBe(6);
    expect(result.columnHidden).toMatchObject({ rowHidden: false, columnHidden: true }); expect(result.columnBars).toBe(3); expect(result.columnUndoBars).toBe(6);
    expect(result.changed).not.toEqual(result.before); expect(result.changed).not.toContain("987654");
    expect(result.diagnostics).toEqual(expect.arrayContaining([expect.objectContaining({ reason: "unavailable-cell" })]));
    expect(result.stale).toBe(true); expect(result.budget).toBe(true); expect(result.digest).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("uses current hidden/explicit dimensions for markers beyond stored cells and rejects unauthorized resource paths", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,sheet=e.surface.sheetId,coords=[{row:0,column:0},{row:30,column:10},{row:1048575,column:16383}],before=await s.queryDrawingPositions(sheet,coords),cell=await s.queryAxisPosition(sheet,0,0);
      await s.setAxisSize(sheet,'row',0,cell.height+24);await e.surface.settled();const changed=await s.queryDrawingPositions(sheet,coords);await s.undo();await e.surface.settled();const undo=await s.queryDrawingPositions(sheet,coords);
      const reads=window.__workbookReads;let unauthorized=false,oversized=false;try{await s.readPreviewAsset('xl/workbook.xml',1024)}catch{unauthorized=true}const asset=Object.entries(s.getStyles().workbook.assets)[0];try{await s.readPreviewAsset(asset[0],1)}catch{oversized=true}const afterReads=window.__workbookReads;
      const digest=await window.workbookDigest(false)+(window.__workbookUIDigestCalls??0);await e.dispose();await s.dispose();return{before,cell,changed,undo,reads,afterReads,unauthorized,oversized,digest,errors:window.__workbookErrors};
    })()`);
    expect(result.before[0]).toEqual(result.cell); expect(result.changed[1].top - result.before[1].top).toBeCloseTo(24, 8); expect(result.changed[2].top - result.before[2].top).toBeCloseTo(24, 8);
    expect(result.undo).toEqual(result.before); expect(result.unauthorized).toBe(true); expect(result.oversized).toBe(true); expect(result.afterReads).toBe(result.reads);
    expect(result.digest).toBe(0); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("displays cold and newly scrolled CAS pictures without hashes, overlaps image reads and skips blank sheets", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/08-images-shapes.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const old=window.__workbookUIEditor,s=window.workbookSession,store=window.workbookStore;await old.dispose();
      const {tokens,themeCss}=await store.readStyles(),shared=tokens.workbook.data,native=shared.nativeMetadata,template=document.createElement('template');template.innerHTML=shared.auxiliaryContent;
      const content=template.content.querySelector('[data-office-kind="workbook-content"]'),original=native.objects.find(object=>object.kind==='image'),source=[...content.children].find(node=>node.dataset.nodeId===original.nodeId);
      for(let i=0;i<4;i++){
        const canvas=document.createElement('canvas');canvas.width=2;canvas.height=2;const context=canvas.getContext('2d');context.fillStyle='rgb('+(30+i*50)+',20,80)';context.fillRect(0,0,2,2);const blob=await new Promise(resolve=>canvas.toBlob(resolve,'image/png')),bytes=new Uint8Array(await blob.arrayBuffer()),path='assets/scroll-probe-'+i+'.png',asset=await store.putAsset(bytes,'image/png');shared.assets[path]={...asset,mimeType:'image/png'};
        const clone=source.cloneNode(true);for(const node of [clone,...clone.querySelectorAll('[data-node-id]')])node.dataset.nodeId+='-cold-'+i;clone.querySelector('img').setAttribute('src',path);native.objects.push({...original,nodeId:clone.dataset.nodeId,nativeId:'cold-'+i,anchor:{kind:'absolute',xPt:20+i*80,yPt:2000,widthPt:50,heightPt:50}});content.append(clone)
      }
      shared.auxiliaryContent=template.innerHTML;await store.writeStyles(tokens,themeCss);await s.dispose();
      const manifest=window.doffiWorkbook.decodeChunkManifest(await store.readManifest());
      for (const {sha256,byteLength,mimeType} of Object.values(shared.assets)) manifest.assetIndex[sha256]={byteLength,mimeType};
      await store.writeManifest(window.doffiWorkbook.encodeChunkManifest(manifest));
      let active=0,peak=0,reads=0;const read=store.readRange.bind(store);store.readRange=async(...args)=>{active++;reads++;peak=Math.max(peak,active);try{await new Promise(resolve=>setTimeout(resolve,20));return await read(...args)}finally{active--}};
      const v=window.doffiWorkbook,session=v.createWorkbookKernelSession({actorId:'cold-pictures',store,clientOptions:{createWorker:()=>new Worker('/worker.js')}});await session.open();window.__workbookUIDigestCalls=0;
      const sheets=[],editor=new v.WorkbookEditorController(document.getElementById('host'),session,{onSheetChange:sheet=>sheets.push(sheet),onError:error=>window.__workbookErrors.push(String(error))});await editor.ready;
      const layer=editor.surface.element.querySelector('[data-doffi-workbook-drawings]'),readyImages=layer.shadowRoot.querySelectorAll('img').length,coldDigest=window.__workbookUIDigestCalls;
      editor.surface.scroller.scrollTo(0,2000/.75-100);await editor.surface.settled();const images=[...layer.shadowRoot.querySelectorAll('img')],visibleImages=images.length,decoded=images.every(image=>image.complete&&image.naturalWidth>0),scrollDigest=window.__workbookUIDigestCalls;
      const blank=await session.addSheet('blank');await editor.setSheet(blank);let blankFrames=0;editor.surface.element.addEventListener('doffi-workbook-drawings',()=>blankFrames++);for(let i=0;i<3;i++){editor.surface.scroller.scrollBy(0,120);await editor.surface.settled()}
      const blankImages=layer.shadowRoot.querySelectorAll('img').length,blankFrameCount=blankFrames;await editor.setSheet(shared.sheets[0].sheetId);const afterSwitch=layer.shadowRoot.querySelectorAll('img').length;
      await editor.dispose();await session.dispose();return{readyImages,coldDigest,visibleImages,decoded,scrollDigest,reads,peak,blankFrames:blankFrameCount,blankImages,afterSwitch,sheets,blank,errors:window.__workbookErrors};
    })()`);
    expect(result.readyImages).toBe(1); expect(result.coldDigest).toBe(0); expect(result.visibleImages).toBe(4); expect(result.decoded).toBe(true); expect(result.scrollDigest).toBe(0);
    expect(result.reads).toBe(5); expect(result.peak).toBe(4); expect(result.blankFrames).toBe(0); expect(result.blankImages).toBe(0); expect(result.afterSwitch).toBe(1); expect(result.sheets[1]).toBe(result.blank);
    expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("keeps edited chart content through cell formatting and a Worker flush", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/07-three-charts.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate(async () => {
      const app = window as any;
      await app.openWorkbook();
      const editor = app.__workbookUIEditor, session = app.workbookSession, sheetId = editor.surface.sheetId;
      const shared = session.getStyles().workbook, nodeId = shared.nativeMetadata.charts[0].nodeId;
      const root = editor.surface.element.querySelector("[data-doffi-workbook-drawings]").shadowRoot;
      const matchAll = String.prototype.matchAll;
      let scans = 0;
      // Rebuilding the edited HTML scans its source for drawing segments,
      // even if the resulting string is identical and the DOM stays cached.
      String.prototype.matchAll = function (pattern: RegExp) {
        if (String(this) === shared.auxiliaryContent) scans++;
        return matchAll.call(this, pattern);
      };
      try {
        await session.editDrawing(sheetId, { nodeId, chart: { title: "Edited title" } });
        await editor.surface.settled();
        const edited = scans;
        scans = 0;
        const unrelated = { row: 0, column: 0 }, plotted = { row: 1, column: 1 };
        await session.formatRanges([{ sheetId, from: unrelated, to: unrelated }], { color: "#123456" });
        await editor.surface.settled();
        await session.flush();
        await session.formatRanges([{ sheetId, from: plotted, to: plotted }], {}, { numberFormatCode: "0.00000" });
        await editor.surface.settled();
        return { edited, scans, title: root.textContent.includes("Edited title"), errors: app.__workbookErrors };
      } finally {
        String.prototype.matchAll = matchAll;
        await editor.dispose(); await session.dispose();
      }
    });
    expect(result.edited).toBeGreaterThan(0);
    expect(result).toMatchObject({ scans: 0, title: true, errors: [] });
    expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("reuses current chart bindings and measured SVG on scroll, then invalidates them after edit and Undo", async () => {
  const harness = await createWorkbookUIBrowser({ rows: 100, columns: 20, formulas: 20, importBytes: new Uint8Array(await readFile(new URL("../../../examples/xlsx/07-three-charts.xlsx", import.meta.url))) });
  try {
    const result = await harness.page.evaluate<Record<string, any>>(`(async()=>{
      await window.openWorkbook();const e=window.__workbookUIEditor,s=window.workbookSession,send=Worker.prototype.postMessage,range=Range.prototype.getBoundingClientRect;let chartReads=0,textMeasures=0;
      Worker.prototype.postMessage=function(message,...rest){if(message?.method==='readChartData')chartReads++;return send.call(this,message,...rest)};Range.prototype.getBoundingClientRect=function(){textMeasures++;return range.call(this)};
      const text=()=>e.surface.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot.textContent,before=text();for(let i=0;i<3;i++){e.surface.scroller.scrollBy(0,12);await e.surface.settled()}const scroll={chartReads,textMeasures};
      await s.setCell(e.surface.sheetId,1,1,{value:12345});await e.surface.settled();const editedReads=chartReads,edited=text();await s.undo();await e.surface.settled();const undo=text();Worker.prototype.postMessage=send;Range.prototype.getBoundingClientRect=range;await e.dispose();await s.dispose();return{scroll,editedReads,chartReads,before,edited,undo,errors:window.__workbookErrors};
    })()`);
    expect(result.scroll).toEqual({ chartReads: 0, textMeasures: 0 }); expect(result.editedReads).toBe(1); expect(result.chartReads).toBe(2); expect(result.edited).not.toBe(result.before); expect(result.undo).toBe(result.before); expect(result.errors).toEqual([]); expect(harness.errors).toEqual([]);
  } finally { await harness.close(); }
}, 120000);

it("reserves measured rich-title and horizontal legend bands independently of asymmetric value labels",async()=>{
  const files = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/xlsx/07-three-charts.xlsx", import.meta.url)))));
  const path="xl/charts/chart1.xml";
  const xml=new TextDecoder().decode(files.get(path)!).replace('legendPos val="b"','legendPos val="t"')
    .replace('<c:numFmt','<c:majorGridlines/><c:numFmt')
    .replace('anchor="t"','anchor="t" anchorCtr="1"').replaceAll('sz="2400"','sz="1000"')
    .replace('</c:chartSpace>','<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="D02050"/></a:solidFill></a:ln></c:spPr></c:chartSpace>')
    .replace('<c:crossAx val="200"/>','<c:spPr><a:ln><a:noFill/></a:ln></c:spPr><c:crossAx val="200"/>');
  files.set(path,new TextEncoder().encode(xml));
  const h=await createWorkbookUIBrowser({rows:100,columns:20,formulas:20,importBytes:writeOpcZip(files)});
  try {
    const r=await h.page.evaluate<Record<string,any>>(`(async()=>{
      await openWorkbook();
      const editor=window.__workbookUIEditor,s=editor.surface;
      const root=s.element.querySelector('[data-doffi-workbook-drawings]').shadowRoot;
      const chart=[...root.querySelectorAll('[data-office-view="workbook-chart"]')].find(n=>n.textContent.includes('图表 column'));
      const title=chart.querySelector('[data-sdk-chart-title]'),box=chart.getBoundingClientRect();
      const entries=[...chart.querySelectorAll('[data-sdk-chart-legend-entry]')].map(e=>e.getBoundingClientRect());
      const left=Math.min(...entries.map(b=>b.left)),right=Math.max(...entries.map(b=>b.right));
      const labels=chart.querySelector('[data-sdk-chart-axis="value"]').getBoundingClientRect();
      const t=title.getBoundingClientRect(),text=title.firstElementChild.getBoundingClientRect();
      const axis=role=>chart.querySelector('[data-sdk-chart-axis="'+role+'"]');
      return {grid:chart.querySelector('[data-sdk-chart-grid="value"]').getAttribute('stroke'),
        stroke:axis('value').getAttribute('stroke'),width:axis('value').getAttribute('stroke-width'),
        hidden:axis('category').getAttribute('stroke'),font:chart.querySelector('[data-sdk-chart-legend-entry] text').getAttribute('font-size'),
        count:entries.length,legendCenter:(left+right-box.left-box.right)/2,
        titleCenter:(text.left+text.right-box.left-box.right)/2,
        gap:Math.min(...entries.map(b=>b.top))-t.bottom,
        below:labels.top-Math.max(...entries.map(b=>b.bottom)),height:t.height,errors:window.__workbookErrors};
    })()`);
    expect(r.errors).toEqual([]);expect(r.count).toBeGreaterThan(0);
    expect(r.stroke).toMatch(/^#000000$|^rgba?\(0,\s*0,\s*0(?:,\s*1)?\)$/);
    expect(r.grid).toBe(r.stroke);
    expect(Number(r.width)).toBe(.75);
    expect(r.hidden).toBe("none");
    expect(Number(r.font)).toBeCloseTo(10, 2);
    expect(Math.abs(r.titleCenter)).toBeLessThan(1);
    expect(Math.abs(r.legendCenter)).toBeLessThan(1);
    expect(r.height).toBeGreaterThan(8); expect(r.height).toBeLessThan(32);
    expect(r.gap).toBeGreaterThanOrEqual(0);expect(r.gap).toBeLessThan(20);
    expect(r.below).toBeGreaterThanOrEqual(0);
  }finally{await h.close();}
});
