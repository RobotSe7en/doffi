import { checkMacOfficeChrome } from "../macos-1to1/workbench-chrome.js";
import { presentationReadTextFormat } from "../../../packages/editor/src/editors/presentation/state.js";
import { readFile } from "node:fs/promises";
import { readDocumentZip, writeDocumentZip } from "../../../packages/office/src/document-zip.js";
import { afterAll, beforeAll, beforeEach, expect, it } from "vitest";
import { createWorkbenchBrowser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-harness.js";
import type { WorkbenchBrowser } from "../shared/workbench-harness.js";
declare global { interface Window { setReactControlValue(element:HTMLInputElement|HTMLTextAreaElement|HTMLSelectElement,value:string):void; flushReact(work:()=>void):void; } }
let harness: WorkbenchBrowser;
beforeAll(async () => {
  harness = await createWorkbenchBrowser({ entry: `
import * as sdk from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")}; import * as source from ${JSON.stringify(workbenchRepository + "/packages/core/src/internal.ts")}; const core = { ...sdk, ...source };
import { PresentationWorkbench } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx")};
${reactWorkbenchTestHelpers}
function mountPresentationWorkbench(host, session, options) {
 const adapter=mountReactWorkbench(host,PresentationWorkbench,{session,...options}),handle=adapter.handle;
 const tick=()=>new Promise(resolve=>setTimeout(resolve,0));
 const projectedEditor=new Proxy(handle.editor,{get(target,key){if(key==="idle")return async()=>{await target.idle();await handle.settled();};const value=Reflect.get(target,key,target);return typeof value==="function"?value.bind(target):value;}});
 return {...handle,element:handle.element,editor:projectedEditor,ready:handle.ready,
 executeCommand:async id=>{await handle.executeCommand(id);await tick();},setMode:async mode=>{await handle.setMode(mode);await tick();},setTab:id=>flushSync(()=>handle.setTab(id)),update:adapter.update,
 settled:async()=>{await handle.settled();await tick();},flush:async()=>{await handle.flush();await tick();},dispose:adapter.dispose};
}
window.setReactControlValue=(element,value)=>flushSync(()=>setReactControlValue(element,value));
window.flushReact=flushSync;
import * as native from ${JSON.stringify(workbenchRepository + "/packages/office/src/pptx-chunk-codec.ts")};
window.presentationWorkbenchOffice = native;
window.presentationWorkbenchAPI = { ...core, createElement };
window.createPresentationWorkbench = async (host = document.getElementById("host"), options = {}) => {
 const documentId = core.createOpaqueId(), plan = core.createPresentationChunkPlan(core.openDocument(core.createPresentationSource({documentId}), {kind:"presentation"})), store = options.sourceStore ?? new core.InMemoryChunkStore(plan.manifest);
 if (!options.sourceStore) { await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
 for(const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),Math.max(0,...snapshot.operations.map(op=>op.clock))); }
 const relay = new core.InMemorySyncRelay(), session = core.createPresentationKernelSession({actorId:"browser-human",store,transport:relay.createTransport(),clientOptions:{inlineFallback:true}});await session.open();
 const failures=[], instance = mountPresentationWorkbench(host,session,{mode:"edit",onError:error=>failures.push(error.message),...options});await instance.ready;
 await instance.executeCommand("notes");
 return {instance,session,store,failures,relay};
};` });
});
beforeEach(async () => { await harness.page.setViewportSize({ width: 1280, height: 900 }); await harness.page.reload(); });
afterAll(async () => { await harness?.close(); });

it("shows real contextual tabs and preserves one stage and slide across readonly/edit modes", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 let openedName='';
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(document.getElementById('host'),{hostActions:{onOpenFile:file=>{openedName=file.name},headerExtras:window.presentationWorkbenchAPI.createElement('input',{type:'file','aria-label':'Presentation 打开本地 PPTX'})}}), e=w.editor;
 window.flushReact(()=>w.element.querySelector('[aria-label="文件菜单"]').click());
 const hostFileCount=w.element.querySelectorAll('[aria-label="Presentation 打开本地 PPTX"]').length, sdkFile=w.element.querySelector('[aria-label="打开 PPTX 文件"]');
 const files=new DataTransfer();files.items.add(new File(['authorized'],'host.pptx'));sdkFile.files=files.files;window.flushReact(()=>sdkFile.dispatchEvent(new Event('change',{bubbles:true})));await w.settled();
 const stage=e.stage.element, slide=e.stage.slide;
 const shape=await e.insertShape('rect');await e.idle();
 const shapeTab=!!w.element.querySelector('[role=tab][id$="object-format"]:not([hidden])');
 w.setTab('object-format');window.flushReact(()=>e.select([]));const fallback=w.element.querySelector('[role=tab][aria-selected=true]').textContent;
 const table=await e.insertTable(2,2);await e.idle();const tableTab=!!w.element.querySelector('[role=tab][id$="table-layout"]:not([hidden])');
 const chart=await e.insertChart('column');await e.idle();const chartTab=!!w.element.querySelector('[role=tab][id$="chart-design"]:not([hidden])');
 w.setTab('chart-design');await w.setMode('readonly');const readonly={tab:w.element.querySelector('[role=tab][aria-selected=true]').textContent,collapsed:w.element.querySelector('.wb-ribbon').dataset.collapsed,hidden:w.element.querySelector('[role=tab][id$="chart-design"]').hidden,insert:w.element.querySelector('[role=tab][id$="insert"]').disabled};
 const before=e.stage.slide;await w.setMode('edit');const same=stage===e.stage.element&&before===e.stage.slide;
 const ids={shape,table,chart},count=e.element.querySelectorAll('[role=toolbar]').length;
 await w.dispose();const disabled=w.commands().every(c=>!c.enabled);let rejected=false;try{await w.executeCommand('insert-text')}catch(error){rejected=error.code==='InvalidOperation'}
 const sourceAlive=s.getSlides().length===1;await s.dispose();return {hostFileCount,openedName,shapeTab,tableTab,chartTab,fallback,readonly,same,count,disabled,rejected,sourceAlive,failures,ids};
})()`);
  expect(result).toMatchObject({ hostFileCount: 1, openedName: "host.pptx", shapeTab: true, tableTab: true, chartTab: true, fallback: "开始", readonly: { tab: "开始", collapsed: "true", hidden: true, insert: true }, same: true, count: 0, disabled: true, rejected: true, sourceAlive: true, failures: [] });
  expect(harness.errors).toEqual([]);
});

it("reports object text and property mixed values without writing untouched fields", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(), e=w.editor;
 const a=await e.insertTextBox('first');await e.toggleFormat('bold');await e.setSelectionGeometry({x:20});
 const b=await e.insertTextBox('second');await e.setSelectionGeometry({x:100});window.flushReact(()=>e.select([a,b]));await e.idle();
 const mixed=w.element.querySelector('[data-command-id=bold]').getAttribute('aria-pressed'),field=w.element.querySelector('input[aria-label="对象 X"]');
 const property={value:field.value,placeholder:field.placeholder,mixed:field.dataset.mixed};const prior=s.getSlide(e.stage.activeChunkId);
 field.focus();field.blur();await w.settled();const untouched=prior===s.getSlide(e.stage.activeChunkId);
 await w.executeCommand('bold');const active=e.getState().selectionTextFormat;
 await s.undo();await e.idle();window.flushReact(()=>e.select([a,b]));window.setReactControlValue(field, '55');window.flushReact(()=>field.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true})));await w.settled();
 const geometry=e.getState().selectedObjects.map(object=>object.x);await w.dispose();await s.dispose();return {mixed,property,untouched,active,geometry,failures};
})()`);
  expect(result).toMatchObject({ mixed: "mixed", property: { value: "", placeholder: "混合", mixed: "true" }, untouched: true, active: { bold: true }, geometry: [55, 55], failures: [] });
});

it("uses modal Enter/Escape validation and atomic table/chart transactions with focus restoration", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(), e=w.editor;const chunk=e.stage.activeChunkId;
 await w.executeCommand('insert-table-dialog');let d=w.element.querySelector('dialog');const rows=d.querySelector('[aria-label="表格行数"]');rows.value='0';window.flushReact(()=>rows.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true})));await new Promise(r=>setTimeout(r,0));const invalid=d.open&&s.getSlide(chunk).objects.length===0;
 rows.value='3';window.flushReact(()=>rows.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true})));await new Promise(r=>setTimeout(r,30));await w.settled();const inserted=s.getSlide(chunk).objects.filter(o=>o.kind==='table').length,focused=document.activeElement===e.element;
 await s.undo();await e.idle();const undone=s.getSlide(chunk).objects.filter(o=>o.kind==='table').length;
 await w.executeCommand('insert-table-dialog');d=w.element.querySelector('dialog');const prior=s.getSlide(chunk);window.flushReact(()=>d.dispatchEvent(new Event('cancel',{cancelable:true})));await new Promise(r=>setTimeout(r,10));const cancelled=prior===s.getSlide(chunk)&&!d.isConnected;
 const id=await e.insertChart('column');await e.idle();await w.executeCommand('chart-data');d=w.element.querySelector('dialog');const json=d.querySelector('[aria-label="图表数据 JSON"]');window.setReactControlValue(json, '{');window.flushReact(()=>d.querySelector('button.primary').click());await new Promise(r=>setTimeout(r,0));await w.settled();const badJSON=d.open&&!d.querySelector('[role=alert]').hidden;
 window.setReactControlValue(json, JSON.stringify({categories:['A','B'],series:[{seriesId:'series-1',name:'data',values:[7,9]}]}));window.flushReact(()=>d.querySelector('button.primary').click());await new Promise(r=>setTimeout(r,30));await w.settled();
 const chart=s.getSlide(chunk).records.dataSets[0].series[0].values;await s.undo();await e.idle();const chartUndo=s.getSlide(chunk).records.dataSets[0].series[0].values;
 await w.dispose();await s.dispose();return{invalid,inserted,focused,undone,cancelled,badJSON,chart,chartUndo,failures,id};
})()`);
  expect(result).toMatchObject({ invalid: true, inserted: 1, focused: true, undone: 0, cancelled: true, badJSON: true, chart: [7, 9], chartUndo: [10, 20, 30], failures: [] });
});

it("keeps notes drafts bound to their slide and blocks commands during external IME composition", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(),e=w.editor,notes=w.element.querySelector('[aria-label="演讲者备注"]');
 const first=e.stage.activeChunkId;notes.focus();window.flushReact(()=>notes.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true})));window.setReactControlValue(notes, '中文𠀀');
 const composing=e.getState().notesComposing,disabled=w.commands().every(c=>!c.enabled);let rejectMode=false,rejectSlide=false;try{await w.setMode('readonly')}catch(error){rejectMode=error.code==='InvalidOperation'}try{await e.showSlide(0)}catch(error){rejectSlide=error.code==='InvalidOperation'}
 window.flushReact(()=>notes.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true})));notes.blur();await w.settled();await w.executeCommand('add-slide');const second=e.stage.activeChunkId,empty=w.element.querySelector('[aria-label="演讲者备注"]').value;await e.showSlide(first);await e.idle();const restored=w.element.querySelector('[aria-label="演讲者备注"]').value;
 await w.dispose();await s.dispose();return{composing,disabled,rejectMode,rejectSlide,different:first!==second,empty,restored,failures};
})()`);
  expect(result).toMatchObject({ composing: true, disabled: true, rejectMode: true, rejectSlide: true, different: true, empty: "", restored: "中文𠀀", failures: [] });
});

it("captures F5 and Shift+F5 in notes/text, navigates all arrow directions and restores origin and focus", async () => {
  const page = harness.page;
  await page.evaluate(String.raw`(async()=>{window.current=await window.createPresentationWorkbench();const{instance:w}=window.current;await w.executeCommand('add-slide');await w.executeCommand('add-slide');await w.editor.showSlide(1);await w.editor.idle();await w.settled();})()`);
  const notes = page.getByRole("textbox", { name: "演讲者备注", exact: true }); await notes.fill("放映前备注𠀀"); await notes.focus(); await page.keyboard.press("F5");
  await page.waitForFunction(() => !!document.fullscreenElement);
  expect(await page.evaluate(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex)).toBe(0);
  await page.keyboard.press("ArrowDown"); await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 1);
  await page.keyboard.press("ArrowUp"); await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 0);
  await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 1);
  await page.evaluate(()=>(window as any).current.instance.settled());
  expect(await notes.evaluate(element => element === element.ownerDocument.activeElement)).toBe(true);
  expect(await notes.inputValue()).toBe("放映前备注𠀀");
  await notes.focus(); await page.keyboard.press("Shift+F5"); await page.waitForFunction(() => !!document.fullscreenElement);
  expect(await page.evaluate(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex)).toBe(1);
  await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  await page.evaluate(() => (window as any).current.instance.settled());
  await page.evaluate(String.raw`(async()=>{const w=window.current.instance;const id=await w.editor.insertTextBox('text');await w.editor.beginTextEdit(id);})()`);
  const textSurface = page.locator('[contenteditable="true"]');
  await textSurface.click();
  expect(await textSurface.evaluate(element => (element.getRootNode() as ShadowRoot).activeElement === element)).toBe(true);
  await page.keyboard.press("F5"); await page.waitForFunction(() => !!document.fullscreenElement); await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  expect(await page.locator(".doffi-presentation-editor [role=toolbar]").count()).toBe(0);
  expect(await page.evaluate(() => (window as unknown as Record<string, any>).current.failures)).toEqual([]);
});

it("isolates ShadowRoot instances, host styles and narrow chrome while retaining pending-image clone undo", async () => {
  await harness.page.setViewportSize({ width: 390, height: 844 });
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const outside=document.createElement('button');outside.textContent='host';document.body.append(outside);const before=getComputedStyle(outside).padding;
 const a=await window.createPresentationWorkbench();const host=document.createElement('div');host.style.cssText='width:390px;height:700px';document.body.append(host);const shadow=host.attachShadow({mode:'open'}),container=document.createElement('div');container.style.height='100%';shadow.append(container);const b=await window.createPresentationWorkbench(container);
 const idsA=Array.from(a.instance.element.querySelectorAll('[id]')).map(e=>e.id),idsB=Array.from(b.instance.element.querySelectorAll('[id]')).map(e=>e.id),isolated=idsA.every(id=>!idsB.includes(id));
 const styleCount=shadow.querySelectorAll('style[data-doffi-style="doffi-workbench-presentation"]').length,hostUnchanged=before===getComputedStyle(outside).padding;
 const e=a.instance.editor,canvas=document.createElement('canvas');canvas.width=2;canvas.height=2;const png=await new Promise(resolve=>canvas.toBlob(resolve,'image/png'));
 await e.insertImageFile(new File([png],'tiny.png',{type:'image/png'}));await e.idle();const original=a.session.getSlide(e.stage.activeChunkId).objects.filter(o=>o.kind==='image').length;
 await a.instance.executeCommand('clone');const cloned=a.session.getSlide(e.stage.activeChunkId).objects.filter(o=>o.kind==='image').length;await a.instance.executeCommand('undo');const undone=a.session.getSlide(e.stage.activeChunkId).objects.filter(o=>o.kind==='image').length;
 await a.instance.executeCommand('insert-table-dialog');const d=a.instance.element.querySelector('dialog'),rect=d.getBoundingClientRect(),fits=rect.left>=0&&rect.right<=390;window.flushReact(()=>d.dispatchEvent(new Event('cancel',{cancelable:true})));
 const status=a.instance.element.querySelector('.wb-status-summary');
 const statusFits=status.clientWidth>0 && status.scrollWidth<=status.clientWidth && getComputedStyle(status.querySelector('.wb-ppt-language')).display==='none';
 await a.instance.dispose();await b.instance.dispose();await a.session.dispose();await b.session.dispose();return{scrollWidth:document.documentElement.scrollWidth,statusFits,isolated,styleCount,hostUnchanged,original,cloned,undone,fits,failures:[...a.failures,...b.failures]};
})()`);
  expect(result).toMatchObject({ scrollWidth: 390, statusFits: true, isolated: true, styleCount: 1, hostUnchanged: true, original: 1, cloned: 2, undone: 1, fits: true, failures: [] });
});

it("uses the editor clipboard after keyboard copy and routes print from external notes and native text", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
    let prints=0;const requests=[];const {instance:w,session:s,failures}=await window.createPresentationWorkbench(undefined,{hostActions:{onPrint:()=>{prints++}},onRequest:kind=>requests.push(kind)}),e=w.editor;
    const id=await e.insertTextBox('clipboard');await e.idle();window.flushReact(()=>e.element.dispatchEvent(new KeyboardEvent('keydown',{key:'c',ctrlKey:true,bubbles:true,composed:true,cancelable:true})));await e.idle();await w.settled();
    const pasteEnabled=w.commands().find(command=>command.id==='paste').enabled;await w.executeCommand('paste');const objects=s.getSlide(e.stage.activeChunkId).objects.length;
    const notes=w.element.querySelector('[aria-label="演讲者备注"]');notes.focus();const key=new KeyboardEvent('keydown',{key:'p',ctrlKey:true,bubbles:true,composed:true,cancelable:true});window.flushReact(()=>notes.dispatchEvent(key));await w.settled();
    await e.beginTextEdit(id);const text=e.stage.root.querySelector('[data-presentation-editing]');window.flushReact(()=>text.dispatchEvent(new KeyboardEvent('keydown',{key:'p',ctrlKey:true,bubbles:true,composed:true,cancelable:true})));await w.settled();
    w.update({mode:'readonly'});w.update({mode:'edit'});await w.settled();const lastMode=e.editingMode;
    await w.dispose();await s.dispose();return{pasteEnabled,objects,prints,requests,prevented:key.defaultPrevented,lastMode,failures};
  })()`);
  expect(result).toMatchObject({ pasteEnabled: true, objects: 2, prints: 2, requests: ["print", "print"], prevented: true, lastMode: "edit", failures: [] });
});

it("preserves file gestures and lets invalid merge endpoints recover while gating tracked controls", async () => {
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, { instance: wb, session, failures } = await w.createPresentationWorkbench(undefined, { hostActions: { onOpenFile() {} } }), e = wb.editor;
    const open = wb.element.querySelector('[aria-label="打开 PPTX 文件"]'), image = wb.element.querySelector('[aria-label="插入图片文件"]'); let opened = 0, images = 0; open.click = () => { opened++; }; image.click = () => { images++; };
    const first = wb.executeCommand("open"), openSync = opened === 1; await first; const second = wb.executeCommand("insert-image"), imageSync = images === 1; await second;
    await e.insertTable(2, 2); await e.idle(); wb.setTab("table-layout"); const row = wb.element.querySelector('[aria-label="合并到行"]'), col = wb.element.querySelector('[aria-label="合并到列"]');
    window.setReactControlValue(row, "999"); const invalid = !row.disabled && !col.disabled && !wb.commands().find((c: any) => c.id === "table-merge").enabled;
    window.setReactControlValue(row, "1"); const recovered = !row.disabled && !col.disabled && wb.commands().find((c: any) => c.id === "table-merge").enabled;
    const rail = wb.element.querySelector(".wb-ppt-rail-actions"); await wb.setMode("readonly"); const readonly = Array.from(rail.querySelectorAll("button")).every((b: any) => b.disabled) && image.disabled;
    wb.update({ busy: true }); const busy = Array.from(wb.element.querySelectorAll('.wb-status [data-command-id],.wb-ppt-rail-actions [data-command-id]')).every((b: any) => b.disabled);
    wb.update({ busy: false }); await wb.setMode("edit"); const enabled = !rail.querySelector('[data-command-id="add-slide"]').disabled && !image.disabled;
    await wb.dispose(); await session.dispose(); return { openSync, imageSync, invalid, recovered, readonly, busy, enabled, failures };
  });
  expect(result).toEqual({ openSync: true, imageSync: true, invalid: true, recovered: true, readonly: true, busy: true, enabled: true, failures: [] });
});

it("aborts fullscreen startup after an early exit during text flush or first-slide loading", async () => {
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, results = [];
    for (const phase of ["finishTextEdit", "showSlide"]) {
      const { instance: wb, session, failures } = await w.createPresentationWorkbench(), e = wb.editor;
      await e.addSlide(); await e.idle(); const notes = wb.element.querySelector('[aria-label="演讲者备注"]'); notes.focus();
      let full: Element | null = null, entered: () => void = () => {}, release: () => void = () => {};
      const started = new Promise<void>(yes => { entered = yes; }), gate = new Promise<void>(yes => { release = yes; }), descriptor = Object.getOwnPropertyDescriptor(document, "fullscreenElement");
      Object.defineProperty(document, "fullscreenElement", { configurable: true, get: () => full }); e.element.requestFullscreen = () => { full = e.element; return Promise.resolve(); };
      const original = e[phase].bind(e); let held = false; e[phase] = async (...args: any[]) => { if (!held) { held = true; entered(); await gate; } return original(...args); };
      try {
        const pending = e.startSlideShow(false, notes); await started; full = null; window.flushReact(()=>document.dispatchEvent(new Event("fullscreenchange"))); release(); await pending; e[phase] = original;
        results.push({ phase, presenting: e.getState().presenting, index: e.getState().activeSlideIndex, notes: !notes.closest("section").hidden, focused: document.activeElement === notes, failures });
      } finally { if (descriptor) Object.defineProperty(document, "fullscreenElement", descriptor); else delete (document as unknown as Record<string, unknown>).fullscreenElement; await wb.dispose(); await session.dispose(); }
    }
    return results;
  });
  expect(result).toHaveLength(2); for (const item of result) expect(item).toMatchObject({ presenting: false, index: 1, notes: true, focused: true, failures: [] });
});

it("shows Chinese inspector labels and updates status zoom through stage resize notifications", async () => {
  await harness.page.setViewportSize({ width: 1280, height: 900 });
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, current = await w.createPresentationWorkbench(), { instance: wb, session } = current, e = wb.editor; w.resizeWorkbench = current;
    const id = await e.insertTextBox("摘要文本"); await e.insertShape("rect"); const chunkId = e.stage.activeChunkId;
    await session.addAnnotation(chunkId, { kind: "node-item", nodeId: id }, "中文批注");
    await session.flush(); const agent = w.presentationWorkbenchAPI.createPresentationKernelSession({ actorId: "cn-agent", actorKind: "agent", agentRunId: "cn-run", store: current.store, transport: current.relay.createTransport(), clientOptions: { inlineFallback: true } }); await agent.open(); await agent.insertText({ chunkId, nodeId: id }, 0, "建议"); await session.idle(); await e.idle(); await agent.dispose();
    await wb.executeCommand("comments"); const picker = wb.element.querySelector('[aria-label="选择对象"]');
    current.offResize = e.stage.onResize((scale: number) => {
      if (window.innerWidth === 900 && window.innerHeight === 700) current.notifiedScale = scale;
    });
    return { status: wb.element.querySelector(".wb-ppt-comment small").textContent, suggestion: wb.element.querySelector("[data-hunk-id]").textContent, labels: Array.from(picker.options).map((option: any) => option.textContent), zoom: wb.element.querySelector('[aria-label="当前幻灯片缩放"]').textContent };
  });
  expect(result).toMatchObject({ status: "待处理" }); expect(result.suggestion).toContain("文稿修改建议"); expect(result.labels.some((text: string) => text.includes("文本框") && text.includes("摘要文本"))).toBe(true); expect(result.labels.some((text: string) => text.includes("形状"))).toBe(true);
  try {
    await harness.page.setViewportSize({ width: 900, height: 700 });
    // Opening comments and resizing the viewport can each change the scale.
    // Check the new viewport's notification, stage and React label together.
    await expect.poll(() => harness.page.evaluate((previous: string) => {
      const { instance: wb, notifiedScale } = (window as unknown as Record<string, any>).resizeWorkbench;
      const scale = wb.editor.stage.scale;
      const label = wb.element.querySelector('[aria-label="当前幻灯片缩放"]').textContent;
      return { notified: notifiedScale === scale, changed: label !== previous, correct: label === `${Math.round(scale * 100)}%` };
    }, result.zoom)).toEqual({ notified: true, changed: true, correct: true });
  } finally {
    const failures = await harness.page.evaluate(async () => {
      const { instance: wb, session, offResize, failures } = (window as unknown as Record<string, any>).resizeWorkbench;
      offResize();
      await wb.dispose();
      await session.dispose();
      return failures;
    });
    expect(failures).toEqual([]);
  }
});

it("opens complete daily dialogs over LAN HTTP without UUID/clipboard, validates hidden tabs and commits selected objects in one undo", async () => {
  const result = await harness.page.evaluate(async () => {
    const global = window as unknown as Record<string, any>; Object.defineProperty(crypto, "randomUUID", { configurable: true, value: undefined }); Object.defineProperty(navigator, "clipboard", { configurable: true, value: undefined });
    const { instance: wb, session: s, failures } = await global.createPresentationWorkbench(), e = wb.editor;
    const a = await e.insertTextBox("First中文"), b = await e.insertTextBox("Second中文"); window.flushReact(()=>e.select([a, b])); await e.idle(); const chunk = e.stage.activeChunkId, before = s.getSlide(chunk), original = s.client.applyLocalOps.bind(s.client); let calls = 0; s.client.applyLocalOps = (...args: any[]) => { calls++; return original(...args); };
    await wb.executeCommand("font-dialog"); const dialog = wb.element.querySelector('dialog') as HTMLDialogElement;
    const set = (label: string, value: string) => { const field = dialog.querySelector('[aria-label="' + label + '"]') as HTMLInputElement; window.setReactControlValue(field, value); return field; };
    const size = set("字号（磅）", "3999.9"), interval = set("间距（磅）", "-1001"); window.flushReact(()=>dialog.querySelector<HTMLButtonElement>('button.primary')!.click()); await new Promise(resolve => setTimeout(resolve, 0));
    const hiddenValidation = dialog.open && dialog.querySelector('[role=tab][aria-selected=true]')?.textContent === "字符间距", noPreviewMutation = before === s.getSlide(chunk) && calls === 0;
    set("间距（磅）", "-2.1"); set("西文字体", "Liberation Serif"); set("中文字体", "Noto Serif CJK SC"); set("字体颜色", "#123456");
    const underline = dialog.querySelector<HTMLSelectElement>('[aria-label="下划线样式"]')!; underline.value = "dotted"; window.flushReact(()=>underline.dispatchEvent(new Event("change",{bubbles:true}))); const strike = dialog.querySelector<HTMLInputElement>('[aria-label="删除线"]')!; if (!strike.checked || strike.indeterminate) window.flushReact(()=>strike.click());
    window.flushReact(()=>dialog.querySelector<HTMLButtonElement>('button.primary')!.click()); await new Promise(resolve => setTimeout(resolve, 0)); await wb.settled(); await e.idle(); const fontCalls = calls, formatted = e.getState().selectionTextFormat;
    await wb.executeCommand("undo"); await e.idle(); const undone = e.getState().selectionTextFormat.fontSize; await wb.executeCommand("redo"); await e.idle();
    calls = 0; await wb.executeCommand("paragraph-dialog"); const layout = wb.element.querySelector('dialog') as HTMLDialogElement;
    const change = (label: string, value: string, type = "change") => { const field = layout.querySelector('[aria-label="' + label + '"]') as HTMLInputElement; field.value = value; window.flushReact(()=>field.dispatchEvent(new Event(type, { bubbles: true }))); };
    change("水平对齐", "justify"); change("列表类型", "number"); change("行距倍数", "1.5", "input"); change("段前间距（磅）", "6", "input"); change("段后间距（磅）", "8", "input"); change("文本自适应", "normal"); change("文本换行", "false"); change("垂直对齐", "ctr"); window.flushReact(()=>layout.querySelector<HTMLButtonElement>('button.primary')!.click()); await new Promise(resolve => setTimeout(resolve, 0)); await wb.settled(); await e.idle();
    const layoutCalls = calls, state = e.getState().selectionTextFormat, html = global.presentationWorkbenchAPI.slideNodeHtml(s.getSlide(chunk).roots[0], s.getSlide(chunk).projection);
    await wb.executeCommand("undo"); await e.idle(); const noList = !global.presentationWorkbenchAPI.slideNodeHtml(s.getSlide(chunk).roots[0], s.getSlide(chunk).projection).includes("<ol");
    await wb.dispose(); await s.dispose(); return { hiddenValidation, noPreviewMutation, max: size.max, step: size.step, spacingMin: interval.min, fontCalls, formatted, undone, layoutCalls, state, noList, html, failures };
  });
  expect(result).toMatchObject({ hiddenValidation: true, noPreviewMutation: true, max: "4000", step: ".1", spacingMin: "-1000", fontCalls: 1, formatted: { fontSize: 3999.9, ascii: "Liberation Serif", hAnsi: "Liberation Serif", eastAsia: "Noto Serif CJK SC", color: "#123456", strike: true, underlineStyle: "dotted", letterSpacing: -2.1 }, undone: 18, layoutCalls: 1, state: { textAlign: "justify", listKind: "number", lineHeight: 1.5, spaceBefore: 6, spaceAfter: 8, autoFit: "normal", wrap: false, textAnchor: "ctr" }, noList: true, failures: [] });
  expect(result.html).toContain("<li"); expect(result.html).toContain("--office-text-color:#123456");
});

it("keeps paragraph/list structure during Enter, Backspace, typing format and undo while preserving an active IME buffer", async () => {
  await harness.page.evaluate(async () => { const global = window as unknown as Record<string, any>; global.dailyPpt = await global.createPresentationWorkbench(); const e = global.dailyPpt.instance.editor, id = await e.insertTextBox("ABCD"); global.dailyPpt.id = id; await e.beginTextEdit(id); const root = e.stage.slide.querySelector('[contenteditable=true]'), text = root.querySelector('[data-office-font-role]').firstChild, range = document.createRange(); range.setStart(text, 2); range.collapse(true); const selection = e.stage.root.getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); root.focus(); });
  await harness.page.keyboard.press("Enter");
  await harness.page.waitForFunction(() => { const { instance: wb, session: s, id } = (window as unknown as Record<string, any>).dailyPpt; return s.getSlide(wb.editor.stage.activeChunkId).nodes.get(id).children.length === 2; });
  await harness.page.keyboard.type("新");
  const afterTyping = await harness.page.evaluate(async () => { const { instance: wb, session: s, id } = (window as unknown as Record<string, any>).dailyPpt; await wb.editor.idle(); const root = wb.editor.stage.slide.querySelector('[contenteditable=true]'); return { paragraphs: root.querySelectorAll("p").length, source: s.getSlide(wb.editor.stage.activeChunkId).nodes.get(id).children.map((node: any) => node.text) }; });
  expect(afterTyping).toEqual({ paragraphs: 2, source: ["AB", "新CD"] });
  await harness.page.evaluate(() => { const e = (window as unknown as Record<string, any>).dailyPpt.instance.editor, p = e.stage.slide.querySelector('[contenteditable=true]').querySelectorAll('p')[1], range = document.createRange(); range.selectNodeContents(p); range.collapse(true); const selection = e.stage.root.getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); });
  await harness.page.keyboard.press("Backspace");
  await harness.page.waitForFunction(() => { const { instance: wb, session: s, id } = (window as unknown as Record<string, any>).dailyPpt; return s.getSlide(wb.editor.stage.activeChunkId).nodes.get(id).children.length === 1; });
  await harness.page.keyboard.press("Control+z");
  await harness.page.waitForFunction(() => { const { instance: wb, session: s, id } = (window as unknown as Record<string, any>).dailyPpt; return s.getSlide(wb.editor.stage.activeChunkId).nodes.get(id).children.length === 2; });
  await harness.page.evaluate(async () => { const e = (window as unknown as Record<string, any>).dailyPpt.instance.editor, p = e.stage.slide.querySelector('[contenteditable=true]').querySelectorAll('p')[1], text = p.querySelector('[data-office-font-role]').firstChild, range = document.createRange(); range.setStart(text, 1); range.collapse(true); const selection = e.stage.root.getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); window.flushReact(()=>document.dispatchEvent(new Event("selectionchange"))); await e.idle(); });
  const result = await harness.page.evaluate(async () => {
    const { instance: wb, session: s, id, failures } = (window as unknown as Record<string, any>).dailyPpt, e = wb.editor, chunk = e.stage.activeChunkId;
    await e.formatSelection({ bold: true, color: "#aabbcc" }); const beforeTyping = s.getSlide(chunk), root = e.stage.slide.querySelector('[contenteditable=true]');
    window.flushReact(()=>root.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }))); const disabled = wb.commands().every((command: any) => !command.enabled); window.flushReact(()=>root.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }))); await e.idle();
    window.flushReact(()=>root.dispatchEvent(new ClipboardEvent("paste", { bubbles: true, cancelable: true, clipboardData: (() => { const data = new DataTransfer(); data.setData("text/plain", "字"); return data; })() }))); await e.idle();
    const written = [...root.querySelectorAll("[data-office-font-role]")].find((node: Element) => node.textContent === "字"), typedStyle = written ? { bold: getComputedStyle(written).fontWeight, color: getComputedStyle(written).color } : null; const typed = s.getSlide(chunk).nodes.get(id).text, html = (window as unknown as Record<string, any>).presentationWorkbenchAPI.slideNodeHtml(s.getSlide(chunk).nodes.get(id), s.getSlide(chunk).projection), noTypingHistory = beforeTyping !== s.getSlide(chunk);
    await e.finishTextEdit(); await wb.executeCommand("undo"); await e.idle(); const undone = s.getSlide(chunk).nodes.get(id).text; await wb.dispose(); await s.dispose(); return { disabled, typed, html, undone, noTypingHistory, typedStyle, failures };
  });
  expect(result.disabled).toBe(true); expect(result.typed).toContain("新字"); expect(result.undone).not.toContain("字"); expect(result.html).toContain("--office-text-color:#aabbcc"); expect(result.typedStyle).toEqual({ bold: "700", color: "rgb(170, 187, 204)" }); expect(result.failures).toEqual([]);
});

it("previews C06 fonts/colors without source or history and restores exact mounted styles on close, IME and disposal", async () => {
  const result = await harness.page.evaluate(async () => {
    const { instance: wb, session: s, failures } = await (window as unknown as Record<string, any>).createPresentationWorkbench(), e = wb.editor, id = await e.insertTextBox("Preview中文"); await e.idle(); window.flushReact(()=>e.select([id]));
    const before = s.getSlide(e.stage.activeChunkId), prior = [...(e.stage.slide as HTMLElement).querySelectorAll<HTMLElement>("[data-office-font-role]")].map(node => node.getAttribute("style"));
    const toggle = (wb.element as HTMLElement).querySelector<HTMLButtonElement>('[aria-label="展开字体"]')!; window.flushReact(()=>toggle.click()); const option = [...(wb.element as HTMLElement).querySelectorAll<HTMLElement>('[role=option]')].find(node => node.textContent === "Liberation Serif")!; window.flushReact(()=>option.dispatchEvent(new PointerEvent("pointerover",{bubbles:true}))); const previewed = (e.stage.slide as HTMLElement).querySelector<HTMLElement>('[data-office-font-role]')!.style.fontFamily.includes("Liberation Serif"), untouched = before === s.getSlide(e.stage.activeChunkId);
    window.flushReact(()=>toggle.click()); const restored = prior.every((style, i) => (e.stage.slide as HTMLElement).querySelectorAll<HTMLElement>('[data-office-font-role]')[i]!.getAttribute("style") === style);
    const colors = (wb.element as HTMLElement).querySelector<HTMLButtonElement>('[aria-label="展开字体颜色"]')!; window.flushReact(()=>colors.click()); const swatch = (wb.element as HTMLElement).querySelector<HTMLElement>('[data-color="#4472c4"]')!; window.flushReact(()=>swatch.dispatchEvent(new PointerEvent("pointerover",{bubbles:true}))); const painted = (e.stage.slide as HTMLElement).querySelector<HTMLElement>('[data-office-font-role]')!.style.color;
    window.flushReact(()=>e.element.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }))); const imeRestored = prior.every((style, i) => (e.stage.slide as HTMLElement).querySelectorAll<HTMLElement>('[data-office-font-role]')[i]!.getAttribute("style") === style);
    window.flushReact(()=>colors.click()); await wb.dispose(); const clean = !wb.element.isConnected; await s.dispose(); return { previewed, untouched, restored, painted, imeRestored, clean, failures };
  });
  expect(result).toMatchObject({ previewed: true, untouched: true, restored: true, painted: "rgb(68, 114, 196)", imeRestored: true, clean: true, failures: [] });
});

it("reads effective imported theme fonts/colors before text editing, reports real missing faces, batches mixed objects and natively reopens dialog edits", async () => {
  const native = Array.from(await readFile(workbenchRepository + "/examples/pptx/02-theme-placeholders.pptx"));
  const result = await harness.page.evaluate(async source => {
    const global = window as unknown as Record<string, any>, api = global.presentationWorkbenchAPI, office = global.presentationWorkbenchOffice;
    const store = new api.InMemoryChunkStore({ formatVersion: 2, documentId: "imported-theme", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await office.importPptxToChunkedPackage(Uint8Array.from(source), store, { documentId: "imported-theme" });
    const { instance: wb, session: s, failures } = await global.createPresentationWorkbench(undefined, { sourceStore: store }), e = wb.editor, chunk = e.stage.activeChunkId, id = s.getSlide(chunk).objects.find((o: any) => o.kind === "text").nodeId; window.flushReact(()=>e.select([id])); await e.idle();
    const inherited = e.getState().selectionTextFormat, notEditing = !e.getState().textEditing;
    await e.formatSelection({ ascii: '"Doffi Missing Font 29"', eastAsia: '"Doffi Missing Font 29"' }); await e.idle(); const missingSource = e.getState().selectionTextFormat.fontFamily, missing = e.stage.fonts.some((font: any) => font.requestedFamily === "Doffi Missing Font 29" && font.substituted);
    window.flushReact(()=>(wb.element as HTMLElement).querySelector<HTMLButtonElement>('[aria-label="展开字体"]')!.click()); const missingBadge = [...(wb.element as HTMLElement).querySelectorAll<HTMLElement>('[role=option]')].some(node => node.textContent?.includes("Doffi Missing Font 29") && node.textContent.includes("缺失")); window.flushReact(()=>(wb.element as HTMLElement).querySelector<HTMLButtonElement>('[aria-label="展开字体"]')!.click()); await wb.executeCommand("undo"); await e.idle();
    const other = await e.insertTextBox("Other中文"); await e.formatSelection({ fontSize: 18, ascii: '"Liberation Serif"', color: "#aabbcc" }); window.flushReact(()=>e.select([id, other])); await e.idle(); const mixed = e.getState().selectionTextFormat.mixed;
    await wb.executeCommand("font-dialog"); const dialog = (wb.element as HTMLElement).querySelector<HTMLDialogElement>('dialog')!; for (const [label, value] of [["西文字体", "Liberation Serif"], ["中文字体", "Noto Serif CJK SC"], ["字号（磅）", "22.5"], ["字体颜色", "#123456"]]) { const input = dialog.querySelector<HTMLInputElement>('[aria-label="' + label + '"]')!; window.setReactControlValue(input, value!); } window.flushReact(()=>dialog.querySelector<HTMLButtonElement>('button.primary')!.click()); await new Promise(resolve => setTimeout(resolve, 0)); await wb.settled(); await e.idle(); await wb.flush();
    const output = await office.exportChunkedPackageToPptx(store), reopened = new api.InMemoryChunkStore({ formatVersion: 2, documentId: "ui-native", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await office.importPptxToChunkedPackage(output.bytes, reopened, { documentId: "ui-native" }); const again = api.createPresentationKernelSession({ actorId: "ui-native", store: reopened, clientOptions: { inlineFallback: true } }); await again.open(); const view = again.getSlide(again.loadedChunkIds[0]), html = view.roots.map((node: any) => api.slideNodeHtml(node, view.projection)).join(""); await again.dispose();
    await wb.dispose(); await s.dispose(); return { inherited, notEditing, missingSource, missing, missingBadge, mixed, html, bytes: Array.from(output.bytes) as number[], failures };
  }, native);
  expect(result).toMatchObject({ inherited: { fontSize: 24, ascii: "Liberation Sans", eastAsia: "Noto Sans CJK SC", fontFamily: "Noto Sans CJK SC" }, notEditing: true, missingSource: "Doffi Missing Font 29", missing: true, missingBadge: true, mixed: { fontSize: true, fontFamily: true, color: true }, failures: [] });
  // slide1 uses layout2/master2/theme2, whose independent accent1 is C0504D.
  expect(result.inherited.color.toLowerCase()).toBe("#c0504d"); expect(result.html.toLowerCase()).toContain("#123456"); expect(result.html).toContain("Liberation Serif"); const xml = new TextDecoder().decode(new Map(readDocumentZip(Uint8Array.from(result.bytes), { container: "opc" })).get("ppt/slides/slide1.xml")!); expect(xml).toContain('sz="2250"'); expect(xml).toContain('val="123456"');
});

it("preserves 1.15 paragraph spacing when the dialog changes only alignment and clears imported autofit scale atomically", async () => {
  const fixture = new Map(readDocumentZip(new Uint8Array(await readFile(workbenchRepository + "/examples/pptx/02-theme-placeholders.pptx")), { container: "opc" })), xml = new TextDecoder().decode(fixture.get("ppt/slides/slide1.xml"));
  fixture.set("ppt/slides/slide1.xml", new TextEncoder().encode(xml.replace('<a:pPr>', '<a:pPr><a:lnSpc><a:spcPct val="115000"/></a:lnSpc>').replace('<a:noAutofit/>', '<a:normAutofit fontScale="50000" lnSpcReduction="25000"/>')));
  const result = await harness.page.evaluate(async source => {
    const global = window as unknown as Record<string, any>, api = global.presentationWorkbenchAPI, store = new api.InMemoryChunkStore({ formatVersion: 2, documentId: "native-spacing", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await global.presentationWorkbenchOffice.importPptxToChunkedPackage(Uint8Array.from(source), store, { documentId: "native-spacing" });
    const { instance: wb, session: s, failures } = await global.createPresentationWorkbench(undefined, { sourceStore: store }), e = wb.editor, chunk = e.stage.activeChunkId, id = s.getSlide(chunk).objects.find((object: any) => object.kind === "text").nodeId; window.flushReact(()=>e.select([id])); await e.idle(); await e.beginTextEdit(id); const surface = e.stage.slide.querySelector('[contenteditable=true]'), selected = document.createRange(); selected.selectNodeContents(surface); const nativeSelection = e.stage.root.getSelection?.() ?? document.getSelection(); nativeSelection.removeAllRanges(); nativeSelection.addRange(selected); await e.formatSelection({ fontSize: 30 }); await e.idle(); const scaledFont = parseFloat(getComputedStyle(surface.querySelector('[data-office-font-role]')).fontSize);
    await wb.executeCommand("paragraph-dialog"); const dialog = (wb.element as HTMLElement).querySelector<HTMLDialogElement>('dialog')!, field = dialog.querySelector<HTMLInputElement>('[aria-label="行距倍数"]')!, before = field.value, alignment = dialog.querySelector<HTMLSelectElement>('[aria-label="水平对齐"]')!; alignment.value = "right"; window.flushReact(()=>alignment.dispatchEvent(new Event("change",{bubbles:true}))); window.flushReact(()=>dialog.querySelector<HTMLButtonElement>('button.primary')!.click()); await new Promise(resolve => setTimeout(resolve, 0)); await wb.settled(); await e.idle();
    const accepted = !dialog.isConnected, paragraph = e.getState().selectionTextFormat, priorObject = s.getSlide(chunk).nodes.get(id).properties.object;
    await e.setParagraphAndTextLayout({ textBox: { autoFit: "none", wrap: false, anchor: "b" } }); await e.idle(); const liveLayout = { sameInput: surface === e.stage.slide.querySelector('[contenteditable=true]'), anchor: surface.style.justifyContent, wrap: surface.style.whiteSpace, font: parseFloat(getComputedStyle(surface.querySelector('[data-office-font-role]')).fontSize) }; const cleared = s.getSlide(chunk).nodes.get(id).properties.object.text, scale = Number(e.stage.objectElement(id).querySelector('[data-presentation-text-object]').dataset.presentationFontScale); await wb.executeCommand("undo"); await e.idle(); const restored = s.getSlide(chunk).nodes.get(id).properties.object.text; await wb.dispose(); await s.dispose(); return { before, accepted, paragraph, priorObject, cleared, scale, restored, scaledFont, liveLayout, failures };
  }, Array.from(writeDocumentZip(fixture, { container: "opc" })));
  expect(result).toMatchObject({ before: "1.15", accepted: true, paragraph: { textAlign: "right", lineHeight: 1.15 }, priorObject: { text: { autoFit: "normal", fontScale: .5, lineSpacingReduction: .25 } }, cleared: { autoFit: "none", wrap: false }, scale: 1, scaledFont: 20, liveLayout: { sameInput: true, anchor: "flex-end", wrap: "pre", font: 40 }, restored: { autoFit: "normal", fontScale: .5, lineSpacingReduction: .25 }, failures: [] });
  expect(result.cleared).not.toHaveProperty("fontScale"); expect(result.cleared).not.toHaveProperty("lineSpacingReduction");
});

it("turns off imported ancestor underline/strike only on the selected fragment in canvas and native DrawingML, retaining adjacent runs", async () => {
  const result = await harness.page.evaluate(async () => {
    const global = window as unknown as Record<string, any>, api = global.presentationWorkbenchAPI, files = new Map<string, Uint8Array>(api.createPresentationSource({ documentId: "ancestor-decoration" })), decoder = new TextDecoder(), encoder = new TextEncoder(), metadata = JSON.parse(decoder.decode(files.get("metadata.json")));
    metadata.presentation.objects.push({ kind: "text", nodeId: "ancestor-text" }); files.set("metadata.json", encoder.encode(JSON.stringify(metadata))); files.set("content.html", encoder.encode(decoder.decode(files.get("content.html")).replace('</section><section', '<div data-node-id="ancestor-text" data-office-kind="text" data-office-x="20" data-office-y="20" data-office-width="300" data-office-height="100"><p data-node-id="ancestor-p"><span data-node-id="ancestor-run" style="font-size:24pt;text-decoration-line:underline line-through;text-decoration-style:dotted;--office-underline:dotted;--office-strike:single">ABCDE</span></p></div></section><section')));
    const plan = api.createPresentationChunkPlan(api.openDocument(files, { kind: "presentation" })), store = new api.InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, api.encodeChunkSnapshot(snapshot), 0);
    const { instance: wb, session: s, failures } = await global.createPresentationWorkbench(undefined, { sourceStore: store }), e = wb.editor, chunk = e.stage.activeChunkId; await e.beginTextEdit("ancestor-text"); const surface = e.stage.slide.querySelector('[contenteditable=true]'), text = surface.querySelector('[data-office-font-role]').firstChild, range = document.createRange(); range.setStart(text, 1); range.setEnd(text, 4); const selection = e.stage.root.getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range);
    await wb.executeCommand("underline"); await e.idle(); const afterUnderline = e.getState().textEditing, selected = [...(surface as HTMLElement).querySelectorAll<HTMLElement>('[data-office-font-role]')].find(node => node.textContent === "BCD")!, lines: string[] = []; for (let node: HTMLElement | null = selected; node && node !== surface; node = node.parentElement) lines.push(node.style.textDecorationLine);
    await s.flush(); const output = await global.presentationWorkbenchOffice.exportChunkedPackageToPptx(store); await wb.executeCommand("strike"); await e.idle(); const bothOff = e.getState().textEditing; await s.undo(); await e.idle(); await e.finishTextEdit(); await s.undo(); await e.idle(); const restored = api.slideNodeHtml(s.getSlide(chunk).nodes.get("ancestor-text"), s.getSlide(chunk).projection); await wb.dispose(); await s.dispose(); return { afterUnderline, bothOff, lines, restored, bytes: Array.from(output.bytes) as number[], failures };
  });
  expect(result).toMatchObject({ afterUnderline: { underline: false, strike: true }, bothOff: { underline: false, strike: false }, failures: [] }); expect(result.lines.every(line => !line.split(" ").includes("underline"))).toBe(true); expect(result.lines).toContain("line-through"); expect(result.restored).toContain("text-decoration-line:underline line-through"); const xml = new TextDecoder().decode(new Map(readDocumentZip(Uint8Array.from(result.bytes), { container: "opc" })).get("ppt/slides/slide1.xml")!); const selectedRun = xml.match(/<a:r>[\s\S]*?<\/a:r>/g)?.find(run => run.includes("<a:t>BCD</a:t>")); expect(selectedRun).toContain('u="none"'); expect(selectedRun).toContain('strike="sngStrike"'); expect(xml).toContain('u="dotted"');
});

it("reads retained point/pixel string font-size marks as exact numeric format state", async () => {
  const api = { ...await import("@doffi/core"), ...await import("@doffi/core/internal") }, plan = api.createPresentationChunkPlan(api.openDocument(api.createPresentationSource({ documentId: "string-format-state" }), { kind: "presentation" })), store = new api.InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, api.encodeChunkSnapshot(snapshot), 0);
  const session = api.createPresentationKernelSession({ actorId: "string-state", store, clientOptions: { inlineFallback: true } }); await session.open();
  try { const chunkId = session.loadedChunkIds[0]!, nodeId = await session.insertTextBox(chunkId, "AB", { x: 0, y: 0, width: 100, height: 40 }), view = session.getSlide(chunkId)!, leaf = [...view.nodes.values()].find(node => node.tagName === "#text" && node.text === "AB")!;
    for (const [value, expected] of [["24px", 18], ["24.5pt", 24.5]] as const) expect(presentationReadTextFormat({ ...view, projection: { ...view.projection, marks: [{ key: "fontSize", value, from: leaf.from!, to: leaf.to! }] } }, nodeId, 0, 2).fontSize).toBe(expected);
  } finally { await session.dispose(); }
});

it("paints and edits real numbered li paragraphs without importing generated labels into source offsets or text", async () => {
  await harness.page.evaluate(async () => {
    const global = window as unknown as Record<string, any>; global.numberedPpt = await global.createPresentationWorkbench(); const e = global.numberedPpt.instance.editor, id = await e.insertTextBox("ABCD"); global.numberedPpt.id = id; await e.setParagraphAndTextLayout({ listKind: "number", listLevel: 1 }); await e.idle(); await e.beginTextEdit(id);
    const root = e.stage.slide.querySelector('[contenteditable=true]'), text = root.querySelector('[data-office-font-role]').firstChild, range = document.createRange(); range.setStart(text, 2); range.collapse(true); const selection = e.stage.root.getSelection?.() ?? document.getSelection(); selection.removeAllRanges(); selection.addRange(range); root.focus();
  });
  await harness.page.keyboard.press("Enter"); await harness.page.waitForFunction(() => { const { instance: wb, session: s, id } = (window as unknown as Record<string, any>).numberedPpt; return s.getSlide(wb.editor.stage.activeChunkId).nodes.get(id).children[0].children.length === 2; }); await harness.page.keyboard.type("X"); await harness.page.evaluate(async () => { await (window as unknown as Record<string, any>).numberedPpt.instance.editor.idle(); }); await harness.page.keyboard.press("Control+A");
  const result = await harness.page.evaluate(async () => {
    const { instance: wb, session: s, id, failures } = (window as unknown as Record<string, any>).numberedPpt, e = wb.editor; const root = e.stage.slide.querySelector('[contenteditable=true]'), labels = [...root.querySelectorAll('.sdk-ppt-marker')].map((node: Element) => node.textContent), formatRange = e.getState().textEditing; await wb.executeCommand("bold"); await e.idle(); await e.finishTextEdit(); await wb.flush(); const text = s.getSlide(e.stage.activeChunkId).nodes.get(id).text, parts = s.getSlide(e.stage.activeChunkId).nodes.get(id).children[0].children.map((node: any) => node.text); await wb.dispose(); await s.dispose(); return { labels, text, parts, from: formatRange.from, to: formatRange.to, failures };
  });
  expect(result).toEqual({ labels: ["1.", "2."], text: "ABXCD", parts: ["AB", "XCD"], from: 0, to: 5, failures: [] });
});

it("loads late authorized fonts before direct combo and dialog commits while preserving the active input", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(),e=w.editor,id=await e.insertTextBox('Authorized font');await e.idle();await e.beginTextEdit(id);
 const input=e.stage.slide.querySelector('[contenteditable=true]'),stage=e.stage.element;let first=0,second=0;const bytes=await fetch('/fonts/sans-regular.woff2').then(r=>r.arrayBuffer());
 const fonts=[{family:'P05 Late Combo',aliases:[],load:async()=>{first++;return bytes}},{family:'P05 Late Dialog',aliases:[],load:async()=>{second++;return bytes}}];
 w.update({fonts});await w.settled();const before={first,second};
 const range=document.createRange();range.selectNodeContents(input);document.getSelection().removeAllRanges();document.getSelection().addRange(range);window.flushReact(()=>input.dispatchEvent(new Event('selectionchange',{bubbles:true})));window.flushReact(()=>document.dispatchEvent(new Event('selectionchange')));
 const combo=w.element.querySelector('input[aria-label="字体"]');window.setReactControlValue(combo, 'P05 Late Combo');window.flushReact(()=>combo.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true})));await w.settled();
 const afterCombo={first,second,loaded:document.fonts.check('18pt "P05 Late Combo"'),family:e.getState().textEditing.ascii,same:input===e.stage.slide.querySelector('[contenteditable=true]')};
 await w.executeCommand('font-dialog');const dialog=w.element.querySelector('dialog'),field=dialog.querySelector('[aria-label="西文字体"]');window.setReactControlValue(field, 'P05 Late Dialog');window.flushReact(()=>dialog.querySelector('.wb-dialog-footer button:last-child').click());await new Promise(r=>setTimeout(r,0));await w.settled();
 const afterDialog={first,second,loaded:document.fonts.check('18pt "P05 Late Dialog"'),family:e.getState().textEditing.ascii,same:input===e.stage.slide.querySelector('[contenteditable=true]')&&stage===e.stage.element};await w.dispose();await s.dispose();return {before,afterCombo,afterDialog,failures};
})()`);
  expect(result).toMatchObject({ before: { first: 0, second: 0 }, afterCombo: { first: 1, second: 0, loaded: true, family: "P05 Late Combo", same: true }, afterDialog: { first: 1, second: 1, loaded: true, family: "P05 Late Dialog", same: true }, failures: [] });
});

it("rejects a pending font command when its selected object changes during authorized font loading", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(),e=w.editor,a=await e.insertTextBox('first'),b=await e.insertTextBox('second');await e.idle();window.flushReact(()=>e.select([a]));
 const bytes=await fetch('/fonts/sans-regular.woff2').then(r=>r.arrayBuffer());let loaded,release;const waiting=new Promise(r=>loaded=r),gate=new Promise(r=>release=r);
 w.update({fonts:[{family:'P05 Delayed Font',aliases:[],load:async()=>{loaded();await gate;return bytes}}]});await w.settled();const prior=s.getSlide(e.stage.activeChunkId);
 const pending=e.formatSelection({ascii:'"P05 Delayed Font"'}).then(()=>'',error=>error.code);await waiting;window.flushReact(()=>e.select([b]));release();const code=await pending;await e.idle();const unchanged=s.getSlide(e.stage.activeChunkId)===prior;await w.dispose();await s.dispose();return {code,unchanged,failures};
})()`);
  expect(result).toEqual({ code: "RevisionConflict", unchanged: true, failures: [] });
});


it("provides sub/superscript and split underlines with V1 large size steps and PPTX reopen",async()=>{
 const result=await harness.page.evaluate(async()=>{const global=window as any,{instance:w,session:s,store,failures}=await global.createPresentationWorkbench(),e=w.editor,id=await e.insertTextBox("V1 format");window.flushReact(()=>e.select([id]));await e.formatSelection({fontSize:105});await w.executeCommand("increase-font-size");const grown=e.getState().selectionTextFormat.fontSize;await w.executeCommand("decrease-font-size");const shrunk=e.getState().selectionTextFormat.fontSize;await w.executeCommand("text-sub");const sub=w.commands().find((c:any)=>c.id==="text-sub").active;await w.executeCommand("text-super");const superState=w.commands().find((c:any)=>c.id==="text-super").active,subCleared=!w.commands().find((c:any)=>c.id==="text-sub").active;await w.executeCommand("underline-double");const underline=w.commands().find((c:any)=>c.id==="underline-double").active;window.flushReact(()=>w.element.querySelector('[aria-label="下划线线型"]').click());const labels=[...w.element.querySelector('[role="menu"][aria-label="下划线线型"]').querySelectorAll("button")].map((b:any)=>b.textContent);window.flushReact(()=>w.element.querySelector('[aria-label="下划线线型"]').click());await w.flush();const office=global.presentationWorkbenchOffice,output=await office.exportChunkedPackageToPptx(store),reopened=new global.presentationWorkbenchAPI.InMemoryChunkStore({formatVersion:2,documentId:"ribbon-v1-reopen",kind:"presentation",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await office.importPptxToChunkedPackage(output.bytes,reopened,{documentId:"ribbon-v1-reopen"});const again=global.presentationWorkbenchAPI.createPresentationKernelSession({actorId:"read-v1",store:reopened,clientOptions:{inlineFallback:true}});await again.open();const view=again.getSlide(again.loadedChunkIds[0]),html=view.roots.map((node:any)=>global.presentationWorkbenchAPI.slideNodeHtml(node,view.projection)).join("");const textId=view.objects.find((o:any)=>o.kind==="text").nodeId;await again.dispose();await w.dispose();await s.dispose();const mounted=await global.createPresentationWorkbench(undefined,{sourceStore:reopened});window.flushReact(()=>mounted.instance.editor.select([textId]));await mounted.instance.editor.idle();const reopenedActive=mounted.instance.commands().find((c:any)=>c.id==="text-super").active;await mounted.instance.dispose();await mounted.session.dispose();return{grown,shrunk,sub,superState,subCleared,underline,labels,html,reopenedActive,failures};});
 expect(result).toMatchObject({grown:110,shrunk:100,sub:true,superState:true,subCleared:true,underline:true,reopenedActive:true,failures:[]});for(const label of ["单线","双线","点线","虚线","无","其他下划线…"])expect(result.labels.some(value=>value.includes(label))).toBe(true);expect(result.html).toContain("vertical-align:30%");expect(result.html).toContain("text-decoration-style:double");expect(harness.errors).toEqual([]);
});

it("keeps new dialog previews after an old queued close and leaves mixed spacing fields untouched", async () => {
  const result = await harness.page.evaluate(async () => {
    const { instance: wb, session: s, failures } = await (window as any).createPresentationWorkbench(), e = wb.editor;
    const a = await e.insertTextBox("preview"); await e.formatSelection({ letterSpacing: 0 }); const b = await e.insertTextBox("other"); await e.formatSelection({ letterSpacing: 3 }); window.flushReact(()=>e.select([a, b])); await e.idle();
    await wb.executeCommand("font-dialog"); const mixedDialog=wb.element.querySelector("dialog"),spacing=mixedDialog.querySelector('[aria-label="间距（磅）"]'),inactive=spacing.value===""&&spacing.dataset.mixed==="true"; window.flushReact(()=>mixedDialog.dispatchEvent(new Event("cancel",{cancelable:true})));
    window.flushReact(()=>e.select([a])); await e.idle(); await wb.executeCommand("font-dialog"); const first = wb.element.querySelector("dialog"); window.flushReact(()=>first.dispatchEvent(new Event("cancel", { cancelable: true }))); await wb.executeCommand("font-dialog"); const next = wb.element.querySelector("dialog"), size = next.querySelector('[aria-label="字号（磅）"]'); window.setReactControlValue(size, "26");
    const leaf = e.stage.slide.querySelector('[data-office-font-role]'), preview = leaf.style.fontSize; await new Promise(yes => setTimeout(yes, 40)); const retained = leaf.style.fontSize === preview, newDialog = !first.isConnected && next.open; window.flushReact(()=>next.dispatchEvent(new Event("cancel", { cancelable: true }))); await wb.dispose(); await s.dispose(); return { inactive, retained, newDialog, preview, failures };
  }); expect(result).toMatchObject({ inactive: true, retained: true, newDialog: true, preview: "26pt", failures: [] }); expect(harness.errors).toEqual([]);
});

it("restores the compact V1 ribbon geometry without clipping contextual controls", async () => {
  const result = await harness.page.evaluate(async () => {
    const { instance: wb, session, failures } = await (window as any).createPresentationWorkbench(), editor = wb.editor;
    const height = wb.element.querySelector(".wb-ribbon").getBoundingClientRect().height;
    const fieldsets = wb.element.querySelectorAll(".wb-ribbon fieldset").length;
    await editor.insertTable(2, 2); await editor.idle(); await wb.settled(); wb.setTab("table-layout");
    const panel = wb.element.querySelector('[role="tabpanel"]:not([hidden])'), bounds = wb.element.querySelector(".wb-ribbon").getBoundingClientRect();
    const clipped = Array.from(panel.querySelectorAll("button,input,select")).filter((node: any) => { const rect = node.getBoundingClientRect(); return rect.height > 0 && (rect.top < bounds.top || rect.bottom > bounds.bottom); }).length;
    const tableVisible = !wb.element.querySelector('[role="tab"][id$="table-layout"]').hidden;
    window.flushReact(()=>editor.select([])); await wb.settled(); const tableHidden = wb.element.querySelector('[role="tab"][id$="table-layout"]').hidden;
    await wb.dispose(); await session.dispose(); return { height, fieldsets, clipped, tableVisible, tableHidden, failures };
  });
  expect(result.height).toBeLessThanOrEqual(90); expect(result).toMatchObject({ fieldsets: 0, clipped: 0, tableVisible: true, tableHidden: true, failures: [] }); expect(harness.errors).toEqual([]);
});

it("replaces a disposed host session without reading it during React render", async () => {
  const result = await harness.page.evaluate(async () => {
    const global = window as any,
      first = await global.createPresentationWorkbench(),
      secondHost = document.createElement("div");
    secondHost.style.cssText = "width:800px;height:600px";
    document.body.append(secondHost);
    const second = await global.createPresentationWorkbench(secondHost);
    await second.instance.dispose();
    const oldEditor = first.instance.editor;
    await first.session.dispose();
    let staleReads = 0,
      next: any;
    first.session.getStyles = () => {
      staleReads++;
      throw new Error("Disposed session read from render");
    };
    first.session.getSlide = () => {
      staleReads++;
      throw new Error("Disposed session slide read from render");
    };
    first.instance.update({
      session: second.session,
      onWorkbenchChange: (handle: any) => {
        if (handle) next = handle;
      },
    });
    await next.ready;
    const replaced =
      next.editor !== oldEditor && next.editor.session === second.session;
    await first.instance.dispose();
    await second.session.dispose();
    secondHost.remove();
    return {
      replaced,
      staleReads,
      failures: [...first.failures, ...second.failures],
    };
  });
  expect(result).toEqual({ replaced: true, staleReads: 0, failures: [] });
  expect(harness.errors).toEqual([]);
});

it("distinguishes slide and arrangement actions, maps table deletes and stacks file rows", async () => {
  const result = await harness.page.evaluate(async () => {
    const {
        instance: wb,
        session,
        failures,
      } = await (window as any).createPresentationWorkbench(),
      root = wb.element;
    const paths = (ids: string[]) =>
      ids.map((id) =>
        root
          .querySelector('button[data-command-id="' + id + '"] path')
          ?.getAttribute("d"),
      );
    const slides = paths(["slide-up", "slide-down"]);
    (root.querySelector('button[aria-label="排列"]') as HTMLButtonElement).click();
    await wb.settled();
    const arrange = paths([
        "front",
        "back",
        "forward",
        "backward",
        "group",
        "ungroup",
      ]);
    wb.setTab("file");
    await wb.settled();
    const rows = [
        ...root.querySelectorAll('[id$="panel-file"] .ribbon-icon-row'),
      ].map((row: any) => row.getBoundingClientRect().top),
      labels = [
        ...root.querySelectorAll(
          '[id$="panel-file"] .ribbon-tool > span:last-child',
        ),
      ].every((node: any) => getComputedStyle(node).display !== "none");
    await wb.editor.insertTable(2, 2);
    await wb.editor.idle();
    await wb.settled();
    wb.setTab("table-layout");
    const deletes = paths(["table-delete-row", "table-delete-column"]);
    await wb.dispose();
    await session.dispose();
    return { slides, arrange, rows, labels, deletes, failures };
  });
  for (const paths of [result.slides, result.arrange, result.deletes]) {
    expect(paths.every(Boolean)).toBe(true);
    expect(new Set(paths).size).toBe(paths.length);
  }
  expect(result.rows).toHaveLength(2);
  expect(result.rows[1]).toBeGreaterThan(result.rows[0]!);
  expect(result.labels).toBe(true);
  expect(result.failures).toEqual([]);
  expect(harness.errors).toEqual([]);
});

it("MAC-DESKTOP-PPT exposes the native Home groups and opens layout from the slide group", async () => {
  const page = harness.page;
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.evaluate(async () => { const w = window as any; w.current = await w.createPresentationWorkbench(); });
  await page.locator('.doffi-wb-root[data-width="wide"]').waitFor();
  expect(await page.locator(".wb-ribbon .ribbon-group:visible").evaluateAll(groups =>
    groups.slice(0, 7).map(group => group.getBoundingClientRect().right),
  )).toEqual([139, 271, 613, 906, 1075, 1278, 1335]);
  expect(await page.locator(".wb-ppt-insert-group .ribbon-tool.large").allTextContents()).toEqual(["图片", "形状", "文本框"]);
  const layout = page.getByRole("button", { name: "版式", exact: true });
  await layout.click();
  const select = page.getByRole("dialog", {name:"幻灯片版式", exact:true}).locator('select[name="layout"]');
  await select.waitFor({ timeout: 3000 });
  await select.press("Escape");
  await select.waitFor({ state: "hidden" });
  await page.setViewportSize({ width: 1410, height: 900 });
  await expect.poll(() => page.locator(".wb-ribbon").evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
  await page.evaluate(async () => {
    const { instance, session } = (window as any).current;
    await instance.dispose(); await session.dispose();
  });
});

it("MAC-DESKTOP-PPT finds literal ranges, navigates both ways, wraps in readonly and never edits the deck", async () => {
  const page = harness.page;
  await page.evaluate(async () => {
    const w = window as any;
    const current = w.deck = await w.createPresentationWorkbench();
    const e = current.instance.editor;
    await e.insertTextBox("😀 Demo.x demo.x");
    await e.addSlide();
    await e.insertTextBox("demo.x Example");
    await e.showSlide(0);
    await e.idle();
    current.before = current.session.getSlides().map((s: any) => current.session.getSlide(s.chunkId));
  });
  const input = page.getByLabel("幻灯片查找内容", { exact: true });
  const status = page.locator('.wb-ppt-find [role="status"]');
  const slide = () => page.evaluate(() => (window as any).deck.instance.editor.getState().activeSlideIndex);
  await page.getByRole("button", { name: "查找", exact: true }).click();
  await input.fill("demo.x");
  await input.press("Enter");
  await expect.poll(() => status.innerText()).toBe("1 / 3");
  const mark = page.locator(".wb-ppt-match").first();
  await mark.waitFor({ timeout: 3000 });
  expect(await mark.evaluate(el => [getComputedStyle(el).position, getComputedStyle(el).pointerEvents])).toEqual(["absolute", "none"]);
  await input.press("Shift+Enter");
  await expect.poll(() => status.innerText()).toBe("3 / 3");
  expect(await slide()).toBe(1);
  await input.press("Escape");
  expect(await page.locator(".wb-ppt-match").count()).toBe(0);
  await page.evaluate(async () => {
    const { instance } = (window as any).deck;
    await instance.setMode("readonly"); instance.editor.element.focus();
  });
  await page.keyboard.press("Meta+f");
  await input.fill("Demo.x");
  await page.getByLabel("区分大小写", { exact: true }).check();
  await page.getByRole("button", { name: "下一个匹配" }).click();
  await expect.poll(() => status.innerText()).toBe("1 / 1");
  expect(await slide()).toBe(0);
  await input.fill("demo.*");
  await input.press("Enter");
  await expect.poll(() => status.innerText()).toBe("未找到");
  await page.getByRole("button", { name: "关闭查找", exact: true }).click();
  const result = await page.evaluate(async () => {
    const { instance, session, before, failures } = (window as any).deck;
    const unchanged = session.getSlides().every((s: any, i: number) => before[i] === session.getSlide(s.chunkId));
    await instance.dispose(); await session.dispose();
    return { unchanged, failures };
  });
  expect(result).toEqual({ unchanged: true, failures: [] });
  expect(harness.errors).toEqual([]);
});

it("MAC-DESKTOP-PPT paints across objects in one reversible transaction and cancels sticky painting", async () => {
  const page = harness.page;
  await page.evaluate(async () => {
    const w = window as any, current = w.paint = await w.createPresentationWorkbench(), e = current.instance.editor;
    current.source = await e.insertTextBox("Source");
    await e.formatSelection({ bold: true, fontSize: 24, color: "#843c0c" });
    await e.setParagraphAndTextLayout({ paragraph: { textAlign: "right" } });
    current.target = await e.insertTextBox("Target");
    await e.setSelectionGeometry({ x: 360, y: 75 });
    await e.formatSelection({ bold: false, fontSize: 12, color: "#222222" });
    await e.idle();
    e.select([current.source]);
    await current.instance.settled();
  });
  const brush = page.getByRole("button", { name: "格式刷", exact: true });
  const field = page.locator("[data-presentation-text-object]").filter({ hasText: "Target" });
  const status = () => page.evaluate(async () => {
    const { instance, session, target, failures } = (window as any).paint;
    await instance.settled();
    const e = instance.editor, state = e.getState();
    const fmt = state.selectionTextFormat;
    return {
      text: session.getSlide(e.stage.activeChunkId).nodes.get(target).text,
      x: state.selectedObjects[0]?.x, bold: fmt?.bold, color: fmt?.color,
      size: fmt?.fontSize, align: fmt?.textAlign, failures,
    };
  });
  await brush.click();
  await expect.poll(() => brush.getAttribute("aria-pressed")).toBe("true");
  await field.click();
  await expect.poll(status).toMatchObject({ text: "Target", x: 360, bold: true, size: 24, color: "#843c0c", align: "right", failures: [] });
  expect(await brush.getAttribute("aria-pressed")).toBe("false");
  await page.getByRole("button", { name: "撤销", exact: true }).click();
  await expect.poll(status).toMatchObject({ text: "Target", x: 360, bold: false, size: 12, color: "#222222", align: "left", failures: [] });
  await page.getByRole("button", { name: "重做", exact: true }).click();
  await expect.poll(status).toMatchObject({ bold: true, size: 24, align: "right", failures: [] });
  await brush.dblclick();
  await page.locator('.doffi-presentation-stage[data-format-painter="sticky"]').waitFor({ timeout: 2000 });
  await page.locator("[data-presentation-text-object]").filter({ hasText: "Source" }).click();
  await expect.poll(() => brush.getAttribute("aria-pressed")).toBe("true");
  await page.keyboard.press("Escape");
  await expect.poll(() => brush.getAttribute("aria-pressed")).toBe("false");
  await page.evaluate(async () => {
    const { instance } = (window as any).paint;
    await instance.executeCommand("format-painter");
    await instance.setMode("readonly");
  });
  expect(await page.evaluate(() => (window as any).paint.instance.commands().find((command: any) => command.id === "format-painter")))
    .toMatchObject({ active: false, enabled: false });
  expect(await page.locator(".doffi-presentation-stage[data-format-painter]").count()).toBe(0);
  expect(await page.evaluate(async () => {
    const { instance, session, failures } = (window as any).paint;
    await instance.dispose(); await session.dispose();
    return failures;
  })).toEqual([]);
});

it("MAC-DESKTOP-PPT copies fill and stroke without moving or resizing a destination shape", async () => {
  const page = harness.page;
  const ids = await page.evaluate(async () => {
    const w = window as any, current = w.paint = await w.createPresentationWorkbench(), e = current.instance.editor;
    const first = await e.insertShape("rect");
    await e.setSelectionStyle({ fillColor: "#887766", fillOpacity: .7, strokeWidth: 3, strokeColor: "#112233" });
    const second = await e.insertShape("ellipse");
    await e.setSelectionStyle({ fillColor: "#777777", fillOpacity: 1, strokeWidth: 2, strokeColor: "#555555" });
    await e.setSelectionGeometry({ x: 380, width: 120 });
    await e.idle();
    e.select([first]);
    await current.instance.settled();
    return { first, second };
  });
  await page.getByRole("button", { name: "格式刷", exact: true }).click();
  await page.locator('[data-presentation-object][data-node-id="' + ids.second + '"]').click();
  const status = () => page.evaluate(async () => {
    const { instance } = (window as any).paint;
    await instance.settled();
    return instance.editor.getState().selectedObjects[0];
  });
  await expect.poll(status).toMatchObject({ nodeId: ids.second, x: 380, width: 120, fillColor: "#887766", fillOpacity: .7, strokeColor: "#112233", strokeWidth: 3 });
  await page.getByRole("button", { name: "撤销", exact: true }).click();
  await expect.poll(status).toMatchObject({ nodeId: ids.second, x: 380, width: 120, fillColor: "#777777", fillOpacity: 1, strokeColor: "#555555", strokeWidth: 2 });
  expect(await page.evaluate(async () => {
    const { instance, session, failures } = (window as any).paint;
    await instance.dispose(); await session.dispose();
    return failures;
  })).toEqual([]);
});

it("MAC-DESKTOP-PPT commits native text direction, validated columns, shape fill and outline through Home", async () => {
  const page = harness.page;
  await page.setViewportSize({ width: 1600, height: 900 });
  await page.evaluate(async () => {
    const w = window as any;
    w.tools = await w.createPresentationWorkbench();
  });
  const button = (name: string) => page.getByRole("button", { name, exact: true });
  const item = (name: string) => page.getByRole("menuitem", { name, exact: true });
  for (const label of ["栏", "文字方向", "形状填充", "形状轮廓"]) expect(await button(label).isDisabled()).toBe(true);
  await page.evaluate(async () => {
    const tools = (window as any).tools;
    tools.id = await tools.instance.editor.insertTextBox("测试文本");
    await tools.instance.settled();
  });
  const values = () => page.evaluate(async () => {
    const { instance, session, id, failures } = (window as any).tools;
    await instance.settled();
    const node = session.getSlide(instance.editor.stage.activeChunkId).nodes.get(id);
    const { fillColor, strokeColor } = instance.editor.getState().selectedObjects[0];
    return { text: node.text, layout: node.properties.object.text, fillColor, strokeColor, failures };
  });
  await button("栏").click();
  await page.getByRole("menuitemcheckbox", {name: "两栏", exact: true}).click();
  await expect.poll(values).toMatchObject({ text: "测试文本", layout: { columns: 2 }, failures: [] });
  await button("文字方向").click();
  await page.getByRole("menuitemcheckbox", {name: "竖排", exact: true}).click();
  await expect.poll(values).toMatchObject({ layout: { columns: 2, direction: "vertical" } });
  await button("栏").click();
  await item("更多栏…").click();
  const dialog = page.getByRole("dialog", {name: "分栏", exact: true});
  const count = dialog.getByLabel("栏数", { exact: true });
  await count.fill("17");
  await count.press("Enter");
  expect(await dialog.isVisible()).toBe(true);
  expect(await values()).toMatchObject({ layout: { columns: 2 } });
  await count.fill("3");
  await dialog.getByLabel("间距 (磅)", { exact: true }).fill("6");
  await dialog.getByRole("button", { name: "确定" }).click();
  await expect.poll(values).toMatchObject({ layout: { columns: 3, columnSpacing: 6, direction: "vertical" } });
  await button("撤销").click();
  await expect.poll(values).toMatchObject({ layout: { columns: 2, direction: "vertical" } });
  for (const [label, color] of [["形状填充", "#243648"], ["形状轮廓", "#abcd00"]] as const) {
    await button(label).click();
    const menu = page.getByRole("menu", { name: label, exact: true });
    await menu.getByLabel("十六进制颜色", { exact: true }).fill(color);
    await menu.getByRole("button", { name: "应用" }).click();
  }
  await expect.poll(values).toMatchObject({ text: "测试文本", fillColor: "#243648", strokeColor: "#abcd00", failures: [] });
  await button("形状轮廓").click();
  await item("无轮廓").click();
  await expect.poll(values).toMatchObject({ fillColor: "#243648", strokeColor: null });
  await button("撤销").click();
  await expect.poll(values).toMatchObject({ fillColor: "#243648", strokeColor: "#abcd00" });
  await button("形状填充").click();
  await item("无填充").click();
  await expect.poll(values).toMatchObject({ fillColor: null, strokeColor: "#abcd00", failures: [] });
  await page.evaluate(async () => {
    const { instance, session } = (window as any).tools;
    await instance.dispose(); await session.dispose();
  });
});

it("MAC-CHROME-PPT keeps native Home dimensions, fits the slide and exits via the show controls", async () => {
  const page=harness.page;
  await page.evaluate(async () => {
    const w=window as any;
    w.current=await w.createPresentationWorkbench();
    w.current.instance.editor.stage.setZoom(2);
  });
  await checkMacOfficeChrome(page);
  await page.getByRole("button",{name:"幻灯片适应窗口",exact:true}).click();
  await expect.poll(()=>page.evaluate(()=>(window as any).current.instance.editor.stage.scale)).not.toBe(2);
  await page.getByRole("button",{name:"从当前幻灯片放映",exact:true}).click();
  const toolbar=page.getByRole("toolbar",{name:"幻灯片放映",exact:true});
  await toolbar.waitFor({timeout:3000});
  expect(await toolbar.getByRole("button",{name:"下一张"}).isDisabled()).toBe(true);
  const layout = await toolbar.evaluate(element => {
    const buttons = [...element.querySelectorAll("button")];
    const exit = buttons.find(b => b.textContent === "退出放映")!;
    const style = getComputedStyle(exit);
    const stage = (window as any).current.instance.editor.stage.element.getBoundingClientRect();
    return {
      color: style.color, background: style.backgroundColor,
      above: exit.getBoundingClientRect().bottom <= stage.top,
      below: buttons.filter(b => b !== exit).every(b => b.getBoundingClientRect().top >= stage.bottom),
      width: stage.width, height: stage.height,
    };
  });
  expect(layout).toMatchObject({ color: "rgb(255, 255, 255)", background: "rgb(38, 57, 84)", above: true, below: true });
  expect(layout.width).toBeGreaterThan(0);
  expect(layout.height).toBeGreaterThan(0);
  await toolbar.getByRole("button",{name:"退出放映"}).click();
  await page.waitForFunction(()=>!document.fullscreenElement);
  expect(await page.evaluate(()=>(window as any).current.instance.editor.getState().presenting)).toBe(false);
});

it("keeps an unmappable real IME conflict visible after thumbnails refresh and rejects the stale composition", async () => {
  const { page } = harness;
  await page.evaluate(async () => {
    const w = window as any, current = w.ime = await w.createPresentationWorkbench(undefined, { onError: undefined });
    const e = current.instance.editor, nodeId = await e.insertTextBox("AB");
    current.target = { chunkId: e.stage.activeChunkId, nodeId };
    await e.beginTextEdit(nodeId);
  });
  const cdp = await page.context().newCDPSession(page);
  const source = () => page.evaluate(async () => {
    const { session, target, instance } = (window as any).ime;
    await instance.editor.idle(); return session.getSlide(target.chunkId).nodes.get(target.nodeId).text;
  });
  try {
    // macOS End scrolls the document. Command+Right moves the insertion point.
    await page.keyboard.press(process.platform === "darwin" ? "Meta+ArrowRight" : "End");
    await cdp.send("Input.imeSetComposition", { text: "中", selectionStart: 1, selectionEnd: 1 });
    expect(await source()).toBe("AB");
    await cdp.send("Input.insertText", { text: "中文" });
    expect(await source()).toBe("AB中文");
    await cdp.send("Input.imeSetComposition", { text: "迟到", selectionStart: 2, selectionEnd: 2 });
    await page.evaluate(async () => {
      const { target, session } = (window as any).ime;
      const canvas = document.querySelector<HTMLCanvasElement>(".doffi-presentation-thumbnails canvas")!;
      const context = canvas.getContext("2d")!, draw = context.drawImage.bind(context);
      context.drawImage = ((...args: Parameters<typeof draw>) => {
        draw(...args); canvas.dataset.refreshed = "true";
      }) as typeof draw;
      await session.replaceText(target, 0, 4, "已替换");
    });
    await cdp.send("Input.insertText", { text: "迟到" });
    expect(await source()).toBe("已替换");
    await page.evaluate(async () => {
      const { instance } = (window as any).ime;
      await instance.settled();
    });
    await page.locator(".doffi-presentation-thumbnails canvas[data-refreshed]").first().waitFor({ state: "visible", timeout: 5000 });
    await expect.poll(() => page.getByRole("alert").allTextContents()).toEqual([expect.stringContaining("输入期间文档已变化")]);
    await page.evaluate(() => (window as any).ime.instance.editor.finishTextEdit());
    expect(await source()).toBe("已替换");
  } finally {
    await cdp.detach();
    await page.evaluate(async () => { const { instance, session } = (window as any).ime; await instance.dispose(); await session.dispose(); });
  }
});

it("changes the selected text box glyphs with the font field and restores them on Undo and Redo", async () => {
  const { page } = harness;
  await page.evaluate(async () => {
    const w = window as any;
    const fonts = [{ family: "FandolKai", aliases: [], load: async () => (await fetch("/fonts/serif-regular.woff2")).arrayBuffer() }];
    const current = w.glyph = await w.createPresentationWorkbench(undefined, { fonts, stage: { fonts } });
    const e = current.instance.editor;
    current.id = await e.insertTextBox("项目进展");
    await e.idle();
  });
  const shot = async () => {
    const box = await page.evaluate(async () => {
      const { instance, id } = (window as any).glyph;
      await instance.editor.idle(); await document.fonts.ready;
      const node = instance.editor.stage.objectElement(id).querySelector(".doffi-presentation-text");
      const { x, y, width, height } = node.getBoundingClientRect();
      return { clip: { x, y, width, height }, text: node.textContent };
    });
    expect(box.text).toBe("项目进展");
    // Isolate the glyph comparison from subpixel antialiasing of the blue
    // selection overlay. Keep the full text box and exact PNG comparisons.
    return page.screenshot({ clip: box.clip, style: '[data-presentation-decoration="selection"] { visibility: hidden }' });
  };
  try {
    const font = page.getByRole("combobox", { name: "字体", exact: true });
    const before = await shot();
    await font.fill("FandolKai", { timeout: 5000 }); await font.press("Enter");
    await expect.poll(() => font.inputValue()).toBe("FandolKai");
    const formatted = await shot(); expect(formatted.equals(before)).toBe(false);
    await page.evaluate(() => (window as any).glyph.instance.executeCommand("undo"));
    expect((await shot()).equals(before)).toBe(true);
    await page.evaluate(() => (window as any).glyph.instance.executeCommand("redo"));
    expect((await shot()).equals(formatted)).toBe(true);
    expect(await font.inputValue()).toBe("FandolKai");
  } finally {
    await page.evaluate(async () => { const { instance, session } = (window as any).glyph; await instance.dispose(); await session.dispose(); });
  }
});
it("uses the inspector for nested selection, connector bindings, advanced paint and column edits", async () => {
  const result = await harness.page.evaluate<Record<string, unknown>>(String.raw`(async()=>{
    const {instance:w,session:s,failures}=await window.createPresentationWorkbench();
    const e=w.editor, chunk=s.loadedChunkIds[0], root=w.element;
    const click=async label=>{const button=[...root.querySelectorAll('.wb-ppt-inspector button')].find(n=>n.textContent===label);if(!button) throw new Error(label);button.click();await w.settled();};
    const field=(name,value)=>{root.querySelector('.wb-ppt-inspector [name="'+name+'"]').value=value;};
    const a=await e.insertShape("rect"),b=await e.insertShape("ellipse");await e.idle();
    e.select([a,b]);await e.groupSelection();await e.idle();
    const options=[...root.querySelectorAll('[aria-label=选择对象] option')].map(n=>n.value);
    e.select([a]);await e.idle();field("paint","渐变");field("angle","37");await click("应用填充");
    const paint=s.getSlide(chunk).nodes.get(a).attributes.style;
    await w.executeCommand("insert-connector");await e.idle();const line=e.selectedNodeIds[0];
    field("start",a);await click("更新起点");
    const before=s.getSlide(chunk).nodes.get(line).properties.object.startNodeId;
    await click("解绑两端");const after=s.getSlide(chunk).nodes.get(line).properties.object.startNodeId;
    const text=await e.insertTextBox("正文");await e.idle();field("columns","3");field("gap","11");await click("应用文本布局");
    const layout=s.getSlide(chunk).nodes.get(text).properties.object.text;
    await w.executeCommand("undo");await e.idle();const undone=s.getSlide(chunk).nodes.get(text).properties.object.text?.columns;
    await w.dispose();await s.dispose();return {children:options.includes(a)&&options.includes(b),gradient:paint.includes("--office-fill-angle:37"),bound:before===a,unbound:!after,layout,undo:!undone,failures};
  })()`);
  expect(result).toMatchObject({children:true,gradient:true,bound:true,unbound:true,layout:{columns:3,columnSpacing:11},undo:true,failures:[]});
});
it("retains the captured object, sanitized rich text and one undo per clipboard operation",async()=>{
  const result=await harness.page.evaluate<Record<string,unknown>>(String.raw`(async()=>{
    const {instance:w,session:s,failures}=await window.createPresentationWorkbench(), e=w.editor;
    const chunk=e.stage.activeChunkId, id=await e.insertTextBox("Original");await e.idle();
    const objectData=new DataTransfer();
    const dispatch=(root,type,clipboardData)=>root.dispatchEvent(new ClipboardEvent(type,{bubbles:true,cancelable:true,clipboardData}));
    dispatch(e.element,"copy",objectData);
    await s.replaceText({chunkId:chunk,nodeId:id},0,8,"Changed");await e.idle();
    dispatch(e.element,"paste",objectData);await e.idle();
    const copiedId=e.selectedNodeIds[0], copied=s.getSlide(chunk).nodes.get(copiedId).text;
    await s.undo();await e.idle();
    const afterUndo=s.getSlide(chunk).objects.length;
    await e.beginTextEdit(id);await e.idle();
    const root=e.stage.slide.querySelector('[contenteditable=true]'), text=new DataTransfer();
    root.dispatchEvent(new KeyboardEvent("keydown",{key:"a",ctrlKey:true,bubbles:true,cancelable:true}));
    text.setData("text/plain","Ab😀");
    text.setData("text/html",'<b>A</b><span style="font-style:italic;color:#dd3322">b😀</span><img src="https://never.invalid" onerror="window.bad=true"><script>window.bad=true</script>');
    dispatch(root,"paste",text);await e.idle();
    const current=s.getSlide(chunk), edited=current.nodes.get(id).text, marks=current.projection.marks;
    await e.finishTextEdit();await s.undo();await e.idle();
    const undoPaste=s.getSlide(chunk).nodes.get(id).text;
    await w.dispose();await s.dispose();return {object:objectData.getData("text/plain"),copied,afterUndo,edited,undoPaste,
      bold:marks.some(m=>m.key==="bold"&&m.value===true&&m.to-m.from===1),italic:marks.some(m=>m.key==="italic"&&m.value===true&&m.to-m.from===3),
      color:marks.some(m=>m.key==="color"&&m.value==="#dd3322"),bad:!!window.bad,failures};
  })()`);
  expect(result).toMatchObject({object:"Original",copied:"Original",afterUndo:1,edited:"Ab😀",undoPaste:"Changed",bold:true,italic:true,color:true,bad:false,failures:[]});
});

it("respects definition authority, requests a scoped host proposal and navigates UTF-16 anchors",async()=>{
  const result=await harness.page.evaluate<Record<string,unknown>>(String.raw`(async()=>{
    const requests=[];
    const {instance:w,session:s,failures}=await window.createPresentationWorkbench(undefined,{hostActions:{
      canEditPresentationDefinitions:false,onRequestPresentationProposal:async request=>requests.push(request)}});
    const e=w.editor,id=await e.insertTextBox("A😀B"),chunkId=e.stage.activeChunkId;await e.idle();
    const anchor=await s.createTextAnchor({chunkId,nodeId:id},1,3), comment=await s.addAnnotation(chunkId,anchor,"Hello");
    await e.idle(); await w.executeCommand("next-comment");await e.idle();
    const highlighted=e.stage.slide.querySelectorAll("[data-comment-highlight]").length;
    await w.executeCommand("proposal");await w.settled();
    const el=w.element, prompt=el.querySelector('[aria-label=提案要求]');
    window.setReactControlValue(prompt,"备注 讲稿内容");await w.settled();
    const submit=[...el.querySelectorAll("button")].find(b=>b.textContent==="请求提案");submit.click();await w.settled();
    const disabled=w.commands().filter(c=>["definitions","slide-size","slide-background"].includes(c.id)).every(c=>!c.enabled);
    await w.executeCommand("delete-comment");await e.idle();
    const deleted=!s.getSlide(chunkId).annotations.some(c=>c.annotationId===comment);
    await w.dispose();await s.dispose();
    return {highlighted,requested:requests.length===1&&requests[0].scope==="slide"&&requests[0].chunkId===chunkId&&requests[0].nodeIds[0]===id,disabled,deleted,failures};
  })()`);
  expect(result).toMatchObject({requested:true,disabled:true,deleted:true,failures:[]});
  expect(Number(result.highlighted)).toBeGreaterThan(0);
});
it("paints an edited image background on the stage and the visible strip without loading other pages", async () => {
  const result=await harness.page.evaluate<Record<string,unknown>>(String.raw`(async()=>{
    const {instance:w,session:s,failures}=await window.createPresentationWorkbench(),e=w.editor;
    const canvas=document.createElement("canvas");canvas.width=4;canvas.height=4;
    const draw=canvas.getContext("2d");draw.fillStyle="#ddeebb";draw.fillRect(0,0,4,4);
    const bytes=new Uint8Array(await (await new Promise(resolve=>canvas.toBlob(resolve))).arrayBuffer());
    const slide=e.stage.activeChunkId;
    await s.setSlideImageBackground(slide,bytes,"image/png",true);await e.idle();await e.stage.settled();
    const thumb=w.element.querySelector("[data-slide-chunk-id] canvas");
    const read=()=>Array.from(thumb.getContext("2d").getImageData(8,8,1,1).data);
    for(let i=0;i<30&&read()[0]!==221;i++)await new Promise(requestAnimationFrame);
    const color=read(),image=e.stage.slide.querySelector("[data-presentation-background]");
    const photo=image?.complete&&image.naturalWidth===4;
    await s.undo();await e.idle();await e.stage.settled();
    const undone=!e.stage.slide.querySelector("[data-presentation-background]");
    await w.dispose();await s.dispose();return {photo,color,undone,failures};
  })()`);
  expect(result).toEqual({photo:true,color:[221,238,187,255],undone:true,failures:[]});
});
it("pastes same-window Doffi objects across documents and confines external HTML to marked text",async()=>{
  const result=await harness.page.evaluate<Record<string,unknown>>(String.raw`(async()=>{
    const first=await window.createPresentationWorkbench();
    const dispatch=(node,type,clipboardData)=>node.dispatchEvent(new ClipboardEvent(type,{bubbles:true,cancelable:true,clipboardData}));
    await first.instance.editor.insertTextBox("Captured 😀");
    await first.instance.editor.idle();
    const data=new DataTransfer();
    dispatch(first.instance.editor.element,"copy",data);
    const htmlOnly=new DataTransfer();
    htmlOnly.setData("text/html",data.getData("text/html"));
    await first.instance.dispose();await first.session.dispose();
    const second=await window.createPresentationWorkbench(),s=second.session,w=second.instance,e=w.editor;
    const view=()=>s.getSlide(e.stage.activeChunkId);
    const enabled=w.commands().find(c=>c.id==="paste").enabled;
    dispatch(e.element,"paste",htmlOnly);await e.idle();
    const copied=view().nodes.get(e.selectedNodeIds[0])?.text;
    await w.executeCommand("paste");await e.idle();
    const count=view().objects.length;
    const foreign=new DataTransfer();
    foreign.setData("application/x-doffi-presentation","forged");
    foreign.setData("text/html",'<span data-doffi-presentation="forged" onclick="window.executed=1"><b>安全</b><script>window.executed=1</script><img src="file:///not-allowed" onerror="window.executed=1"><i>😀</i></span>');
    dispatch(e.element,"paste",foreign);await e.idle();
    const safe=view().nodes.get(e.selectedNodeIds[0])?.text;
    const marks=view().projection.marks.filter(m=>m.value===true).map(m=>[m.key,m.to-m.from]).sort();
    await w.executeCommand("undo");await e.idle();
    const afterUndo=view().objects.length;
    await w.dispose();await s.dispose();
    return {enabled,copied,count,safe,marks,afterUndo,executed:!!window.executed,failures:[...first.failures,...second.failures]};
  })()`);
  expect(result).toEqual({enabled:true,copied:"Captured 😀",count:2,safe:"安全😀",marks:[["bold",2],["italic",2]],afterUndo:2,executed:false,failures:[]});
});
it("keeps chart drafts isolated from remote changes, detects same-data conflicts and serializes only explicit JSON output", async () => {
  const result=await harness.page.evaluate<Record<string,unknown>>(String.raw`(async()=>{
    const core=window.presentationWorkbenchAPI, {instance:w,session:s,store,relay,failures}=await window.createPresentationWorkbench(),e=w.editor;
    const first=await e.insertChart("column"),second=await e.insertChart("column"), chunk=e.stage.activeChunkId;
    const charts=s.getSlide(chunk).records.charts;
    const edited=charts.find(c=>c.nodeId===second),other=charts.find(c=>c.nodeId===first);
    const read=()=>s.getSlide(chunk).records.dataSets.find(d=>d.dataSetId===edited.dataSetId).series[0].values[0];
    const constants=value=>({categories:["A","B"],series:[{seriesId:"series-1",name:"项目",values:[value,3]}]});
    await e.idle();await s.flush();
    const peer=core.createPresentationKernelSession({actorId:"peer",store,transport:relay.createTransport(),clientOptions:{inlineFallback:true}});
    await peer.open();
    const settle=async()=>{await peer.idle();await new Promise(r=>setTimeout(r,0));await s.idle();await e.idle();await w.settled();await new Promise(requestAnimationFrame);};
    await settle();
    const stringify=JSON.stringify;
    let conversions=0;
    JSON.stringify=function(value,...args){
      if(value && Array.isArray(value.categories)&&Array.isArray(value.series))conversions++;
      return stringify.call(this,value,...args);
    };
    try{
      await w.executeCommand("chart-data");await settle();
      const dialog=w.element.querySelector("dialog"), field=()=>dialog.querySelector('[aria-label="图表系列 1 数值 1"]');
      const original=field();
      window.setReactControlValue(original,"91");
      await peer.setChartData(chunk,other.chartId,constants(222));await settle();
      await peer.insertTextBox(chunk,"无关文字",{x:45,y:100,width:82,height:49});await settle();
      const unrelated=field()===original&&field().value==="91"&&!dialog.querySelector("[data-chart-conflict]");
      await peer.setChartData(chunk,edited.chartId,constants(47));await settle();
      const retained=field()===original&&field().value==="91"&&!!dialog.querySelector("[data-chart-conflict]");
      window.flushReact(()=>dialog.querySelector("button.primary").click());await settle();
      const conflict=dialog.open&&read()===47&&field().value==="91"&&!dialog.querySelector("[role=alert]").hidden;
      window.flushReact(()=>dialog.querySelector("[data-chart-conflict] button").click());await settle();
      const reloaded=field().value==="47";
      await peer.setChartData(chunk,edited.chartId,constants(52));await settle();
      const refreshed=field().value==="52"&&!dialog.querySelector("[data-chart-conflict]");
      window.setReactControlValue(field(),"72");
      const beforeAdvanced=conversions;
      const detail=dialog.querySelector("details");detail.open=true;await settle();
      const advanced=JSON.parse(detail.querySelector("textarea").value).series[0].values[0];
      window.flushReact(()=>dialog.querySelector("button.primary").click());await settle();
      return {unrelated,retained,conflict,reloaded,refreshed,beforeAdvanced,advanced,saved:read(),failures};
    }finally{
      JSON.stringify=stringify;
      await peer.dispose();await w.dispose();await s.dispose();
    }
  })()`);
  expect(result).toEqual({unrelated:true,retained:true,conflict:true,reloaded:true,refreshed:true,beforeAdvanced:0,advanced:72,saved:72,failures:[]});
});

it.each([0, 7])("keeps physical slide navigation with a displayed starting number of %i and a focusable notes prompt", async first => {
  const fixture = new Map(readDocumentZip(new Uint8Array(await readFile(workbenchRepository + "/examples/pptx/02-theme-placeholders.pptx")), { container: "opc" }));
  const main = "ppt/presentation.xml";
  const xml = new TextDecoder().decode(fixture.get(main)).replace(/ firstSlideNum="[^"]*"/, "");
  fixture.set(main, new TextEncoder().encode(xml.replace("<p:presentation ", '<p:presentation firstSlideNum="' + first + '" ')));
  const { page } = harness;
  await page.setViewportSize({ width: 1760, height: 1080 });
  const result = await page.evaluate(async source => {
    const global = window as unknown as Record<string, any>, api = global.presentationWorkbenchAPI;
    const store = new api.InMemoryChunkStore({ formatVersion: 2, documentId: "offset", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await global.presentationWorkbenchOffice.importPptxToChunkedPackage(Uint8Array.from(source), store, { documentId: "offset" });
    const { instance: wb, session, failures } = await global.createPresentationWorkbench(undefined, { sourceStore: store });
    try {
      await wb.executeCommand("notes");
      await wb.settled();
      const rail = wb.element.querySelector(".wb-ppt-thumbnails button");
      const value = rail.dataset.slideNumber, physical = rail.getAttribute("aria-label");
      const prompt = wb.element.querySelector(".wb-ppt-notes-prompt");
      prompt.click();
      await wb.settled();
      await new Promise(requestAnimationFrame);
      return { value, physical, focused: document.activeElement === wb.element.querySelector(".wb-ppt-notes textarea"),
        width: rail.querySelector("canvas").width, summary: wb.element.querySelector(".wb-status-summary").textContent, failures };
    } finally {
      await wb.dispose();
      await session.dispose();
    }
  }, Array.from(writeDocumentZip(fixture, { container: "opc" })));
  expect(result).toMatchObject({ value: String(first), physical: "幻灯片 1", width: 140, focused: true, failures: [] });
  expect(result.summary).toContain("幻灯片 " + first + " / " + first + " .. ");
});

it("reorders a non-current thumbnail by dragging to the lower half, preserving slide identity and one-step undo", async () => {
  const page = harness.page;
  await page.evaluate(`(async()=>{
    window.dragDeck=await window.createPresentationWorkbench();
    const {session, instance}=dragDeck;
    for (let i=0;i<3;i++) await session.addSlide();
    await instance.settled();
  })()`);
  try {
    const order = () => page.evaluate<string[]>("dragDeck.session.getSlides().map(s=>s.chunkId)");
    const before = await order();
    const item = (id: string) => page.locator('.wb-ppt-thumbnails button[data-slide-chunk-id="' + id + '"]');
    const target = item(before[3]!);
    await target.waitFor();
    const bounds = (await target.boundingBox())!;
    await item(before[1]!).dragTo(target, { targetPosition: { x: 10, y: bounds.height * .8 } });
    await page.evaluate("dragDeck.instance.settled()");
    expect(await order()).toEqual([before[0], before[2], before[3], before[1]]);
    expect(await page.evaluate("dragDeck.instance.editor.stage.activeChunkId")).toBe(before[1]);
    await page.evaluate(`(async()=>{
      await dragDeck.instance.executeCommand("undo");await dragDeck.instance.settled();
    })()`);
    expect(await order()).toEqual(before);
    await page.evaluate("dragDeck.instance.setMode('readonly')");
    expect(await item(before[1]!).getAttribute("draggable")).toBe("false");
    expect(await page.evaluate("dragDeck.failures")).toEqual([]);
  } finally {
    await page.evaluate(`(async()=>{await dragDeck.instance.dispose();await dragDeck.session.dispose()})()`);
  }
});

it("crops and replaces a picture without changing its identity or resetting the crop, including PPTX output", async () => {
  const page = harness.page;
  const source = await page.evaluate<Record<string, any>>(`(async()=>{
    window.photo=await window.createPresentationWorkbench();
    const e=photo.instance.editor, canvas=document.createElement("canvas");
    canvas.width=30;canvas.height=20;
    const file=new File([await new Promise(resolve=>canvas.toBlob(resolve))],"original.png",{type:"image/png"});
    const id=await e.insertImageFile(file);
    await e.idle();
    photo.instance.setTab("object-format");
    window.pictureState=()=>{const node=e.stage.objectElement(id),img=node.querySelector("img");
      return {id:node.dataset.nodeId,sha:img.dataset.assetSha256,width:Number(node.dataset.officeWidth),
        right:Number(node.dataset.officeCropRight??0),sourceWidth:img.getBoundingClientRect().width/e.stage.scale}};
    return pictureState();
  })()`);
  try {
    const state = () => page.evaluate<Record<string, any>>("pictureState()");
    const settle = () => page.evaluate("photo.instance.settled()");
    await page.getByRole("button", { name: "裁剪", exact: true }).click();
    const grip = (await page.locator('[data-presentation-crop="e"]').boundingBox())!;
    await page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2);
    await page.mouse.down();
    await page.mouse.move(grip.x - 22, grip.y + grip.height / 2, { steps: 6 });
    await page.mouse.up();
    await settle();
    const crop = await state();
    expect(crop.id).toBe(source.id);
    expect(crop.width).toBeLessThan(source.width);
    expect(crop.right).toBeCloseTo(1 - crop.width / source.width, 5);
    expect(crop.sourceWidth).toBeCloseTo(source.sourceWidth, 0);
    await page.keyboard.press("Escape");
    const chooser = page.waitForEvent("filechooser");
    await page.getByRole("button", { name: "更改图片", exact: true }).click();
    const images = new Map(readDocumentZip(await readFile(new URL("../../../examples/pptx/07-images.pptx", import.meta.url))));
    const bytes = Buffer.from(images.get("ppt/media/sample.png")!);
    await (await chooser).setFiles({ name: "replacement.png", mimeType: "image/png", buffer: bytes });
    await settle();
    const changed = await state();
    expect(changed.sha).not.toBe(source.sha);
    expect(changed).toMatchObject({ id: source.id, width: crop.width, right: crop.right });
    const output = await page.evaluate<number[]>(`(async()=>{
      await photo.session.flush();
      return Array.from((await presentationWorkbenchOffice.exportChunkedPackageToPptx(photo.store)).bytes);
    })()`);
    const parts = new Map(readDocumentZip(Uint8Array.from(output), { container: "opc" }));
    expect([...parts.values()].some(data => bytes.equals(data))).toBe(true);
    expect(new TextDecoder().decode(parts.get("ppt/slides/slide1.xml"))).toContain('r="' + Math.round(crop.right * 100000) + '"');
    await page.evaluate("photo.instance.executeCommand('undo')"); await settle();
    expect(await state()).toEqual(crop);
    await page.evaluate("photo.instance.executeCommand('undo')"); await settle();
    expect(await state()).toEqual(source);
    expect(await page.evaluate("photo.failures")).toEqual([]);
  } finally {
    await page.evaluate(`(async()=>{await photo.instance.dispose();await photo.session.dispose()})()`);
  }
});

it("edits a slide wipe in the ribbon and updates stage behavior through undo and redo", async () => {
  const p = harness.page;
  await p.evaluate(async () => {
    const w = window as any;
    w.effects = await w.createPresentationWorkbench();
    w.effects.instance.setTab("transitions");
  });
  const read = () => p.evaluate(async () => {
    const { instance, failures } = (window as any).effects;
    await instance.settled();
    const stage = instance.editor.stage;
    return { ...stage.transition, click: stage.advancesOnClick, failures };
  });
  try {
    await p.getByRole("button", { name: "擦除", exact: true }).click({ timeout: 2000 });
    expect(await read()).toMatchObject({ wipe: "r", speed: "fast", click: true, failures: [] });
    await p.getByLabel("擦除方向").selectOption("d", { timeout: 2000 });
    expect((await read()).wipe).toBe("d");
    await p.getByLabel("持续时间", { exact: true }).selectOption("med", { timeout: 2000 });
    expect((await read()).speed).toBe("med");
    expect(await p.getByLabel("持续时间", { exact: true }).locator("option:checked").innerText()).toBe("00.75");
    const timings = await p.evaluate(() => {
      const { stage } = (window as any).effects.instance.editor;
      stage.previewTransition();
      const clip = stage.root.querySelector(".doffi-presentation-outgoing")?.getAnimations()[0]?.effect;
      return [clip?.getTiming().duration, clip?.getKeyframes().at(-1).clipPath];
    });
    expect(timings).toEqual([750, "inset(100% 0px 0px)"]);
    await p.getByRole("checkbox", { name: "单击鼠标时" }).uncheck({ timeout: 2000 });
    expect((await read()).click).toBe(false);
    await p.getByRole("button", { name: "无", exact: true }).click();
    expect((await read()).wipe).toBe("none");
    await p.evaluate(async () => (window as any).effects.session.undo());
    expect(await read()).toMatchObject({ wipe: "d", speed: "med", click: false, failures: [] });
    await p.evaluate(async () => (window as any).effects.session.redo());
    expect((await read()).wipe).toBe("none");
    await p.getByRole("button",{name:"推入",exact:true}).click();
    await p.getByLabel("推入方向").selectOption("l");
    expect((await read()).effect).toEqual({kind:"push",dir:"l"});
    await p.getByRole("button",{name:"分割",exact:true}).click();
    await p.getByLabel("分割方向").selectOption("horzin");
    expect((await read()).effect).toEqual({kind:"split",orient:"horz",dir:"in"});
    await p.getByRole("checkbox",{name:"自动换片间隔"}).check();
    const delay = p.getByLabel("自动换片间隔（秒）",{exact:true});
    await delay.fill("2.35"); await delay.press("Enter");
    expect((await read()).advanceAfterMs).toBe(2350);
    await p.getByLabel("持续时间",{exact:true}).selectOption("custom");
    const duration = p.getByLabel("自定义持续时间（秒）",{exact:true});
    await duration.fill("1.25"); await duration.press("Enter");
    expect((await read()).durationMs).toBe(1250);
    await p.getByRole("button",{name:"淡入/淡出",exact:true}).click();
    await p.getByLabel("过渡方式").selectOption("black");
    expect(await read()).toMatchObject({effect:{kind:"fade",thruBlk:true},durationMs:1250,advanceAfterMs:2350,click:false,failures:[]});
    await p.getByRole("checkbox",{name:"自动换片间隔"}).uncheck();
    expect((await read()).advanceAfterMs).toBeUndefined();
  } finally {
    await p.evaluate(async () => { const { instance, session } = (window as any).effects; await instance.dispose(); await session.dispose(); });
  }
});
