import { afterAll, beforeAll, beforeEach, expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository } from "./workbench-v3-harness.js";
import type { WorkbenchBrowser } from "./workbench-v3-harness.js";
let harness: WorkbenchBrowser;
beforeAll(async () => {
  harness = await createWorkbenchV3Browser({ entry: `
import * as core from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")};
import * as workbench from ${JSON.stringify(workbenchRepository + "/packages/editor/src/workbench-v3/presentation-workbench.ts")};
window.presentationWorkbenchAPI = { ...core, ...workbench };
window.createPresentationWorkbench = async (host = document.getElementById("host"), options = {}) => {
 const documentId = core.createOpaqueId(), plan = core.createPresentationChunkPlan(core.openDocument(core.createPresentation({documentId}), {kind:"presentation"})), store = new core.InMemoryChunkStore(plan.manifest);
 await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
 for(const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),Math.max(0,...snapshot.operations.map(op=>op.clock)));
 const session = core.createPresentationKernelSession({actorId:"browser-human",store,clientOptions:{inlineFallback:true}});await session.open();
 const failures=[], instance = workbench.mountPresentationV3Workbench(host,session,{mode:"edit",...options,onError:error=>failures.push(error.message)});await instance.ready;
 return {instance,session,store,failures};
};` });
});
beforeEach(async () => { await harness.page.reload(); });
afterAll(async () => { await harness?.close(); });

it("shows real contextual tabs and preserves one stage and slide across readonly/edit modes", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 let openedName='';
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(document.getElementById('host'),{hostActions:{onOpenFile:file=>{openedName=file.name},headerExtras:()=>{const input=document.createElement('input');input.type='file';input.setAttribute('aria-label','Presentation v3 打开 PPTX');return input}}}), e=w.editor;
 const hostFileCount=w.element.querySelectorAll('[aria-label="Presentation v3 打开 PPTX"]').length, sdkFile=w.element.querySelector('[aria-label="打开 PPTX 文件"]');
 const files=new DataTransfer();files.items.add(new File(['authorized'],'host.pptx'));sdkFile.files=files.files;sdkFile.dispatchEvent(new Event('change'));await w.settled();
 const stage=e.stage.element, slide=e.stage.slide;
 const shape=await e.insertShape('rect');await e.idle();
 const shapeTab=!!w.element.querySelector('[role=tab][id$="object-format"]:not([hidden])');
 w.setTab('object-format');e.select([]);const fallback=w.element.querySelector('[role=tab][aria-selected=true]').textContent;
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
 const b=await e.insertTextBox('second');await e.setSelectionGeometry({x:100});e.select([a,b]);await e.idle();
 const mixed=w.element.querySelector('[data-command-id=bold]').getAttribute('aria-pressed'),field=w.element.querySelector('input[aria-label="对象 X"]');
 const property={value:field.value,placeholder:field.placeholder,mixed:field.dataset.mixed};const prior=s.getSlide(e.stage.activeChunkId);
 field.focus();field.blur();await w.settled();const untouched=prior===s.getSlide(e.stage.activeChunkId);
 await w.executeCommand('bold');const active=e.getState().selectionTextFormat;
 await s.undo();await e.idle();e.select([a,b]);field.value='55';field.dispatchEvent(new Event('input',{bubbles:true}));field.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true}));await w.settled();
 const geometry=e.getState().selectedObjects.map(object=>object.x);await w.dispose();await s.dispose();return {mixed,property,untouched,active,geometry,failures};
})()`);
  expect(result).toMatchObject({ mixed: "mixed", property: { value: "", placeholder: "混合", mixed: "true" }, untouched: true, active: { bold: true }, geometry: [55, 55], failures: [] });
});

it("uses modal Enter/Escape validation and atomic table/chart transactions with focus restoration", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(), e=w.editor;const chunk=e.stage.activeChunkId;
 await w.executeCommand('insert-table-dialog');let d=w.element.querySelector('dialog');const rows=d.querySelector('[aria-label="表格行数"]');rows.value='0';rows.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));await new Promise(r=>setTimeout(r,0));const invalid=d.open&&s.getSlide(chunk).objects.length===0;
 rows.value='3';rows.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',bubbles:true,cancelable:true}));await new Promise(r=>setTimeout(r,30));await w.settled();const inserted=s.getSlide(chunk).objects.filter(o=>o.kind==='table').length,focused=document.activeElement===e.element;
 await s.undo();await e.idle();const undone=s.getSlide(chunk).objects.filter(o=>o.kind==='table').length;
 await w.executeCommand('insert-table-dialog');d=w.element.querySelector('dialog');const prior=s.getSlide(chunk);d.dispatchEvent(new Event('cancel',{cancelable:true}));await new Promise(r=>setTimeout(r,10));const cancelled=prior===s.getSlide(chunk)&&!d.isConnected;
 const id=await e.insertChart('column');await e.idle();await w.executeCommand('chart-data');d=w.element.querySelector('dialog');const json=d.querySelector('[aria-label="图表数据 JSON"]');json.value='{';json.dispatchEvent(new Event('input',{bubbles:true}));d.querySelector('button.primary').click();await new Promise(r=>setTimeout(r,0));const badJSON=d.open&&!d.querySelector('[role=alert]').hidden;
 json.value=JSON.stringify({categories:['A','B'],series:[{seriesId:'series-1',name:'data',values:[7,9]}]});json.dispatchEvent(new Event('input',{bubbles:true}));d.querySelector('button.primary').click();await new Promise(r=>setTimeout(r,30));await w.settled();
 const chart=s.getSlide(chunk).records.dataSets[0].series[0].values;await s.undo();await e.idle();const chartUndo=s.getSlide(chunk).records.dataSets[0].series[0].values;
 await w.dispose();await s.dispose();return{invalid,inserted,focused,undone,cancelled,badJSON,chart,chartUndo,failures,id};
})()`);
  expect(result).toMatchObject({ invalid: true, inserted: 1, focused: true, undone: 0, cancelled: true, badJSON: true, chart: [7, 9], chartUndo: [10, 20, 30], failures: [] });
});

it("keeps notes drafts bound to their slide and blocks commands during external IME composition", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {instance:w,session:s,failures}=await window.createPresentationWorkbench(),e=w.editor,notes=w.element.querySelector('[aria-label="演讲者备注"]');
 const first=e.stage.activeChunkId;notes.focus();notes.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true}));notes.value='中文𠀀';notes.dispatchEvent(new InputEvent('input',{bubbles:true,isComposing:true}));
 const composing=e.getState().notesComposing,disabled=w.commands().every(c=>!c.enabled);let rejectMode=false,rejectSlide=false;try{await w.setMode('readonly')}catch(error){rejectMode=error.code==='InvalidOperation'}try{await e.showSlide(0)}catch(error){rejectSlide=error.code==='InvalidOperation'}
 notes.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true}));notes.blur();await w.settled();await w.executeCommand('add-slide');const second=e.stage.activeChunkId,empty=w.element.querySelector('[aria-label="演讲者备注"]').value;await e.showSlide(first);await e.idle();const restored=w.element.querySelector('[aria-label="演讲者备注"]').value;
 await w.dispose();await s.dispose();return{composing,disabled,rejectMode,rejectSlide,different:first!==second,empty,restored,failures};
})()`);
  expect(result).toMatchObject({ composing: true, disabled: true, rejectMode: true, rejectSlide: true, different: true, empty: "", restored: "中文𠀀", failures: [] });
});

it("captures F5 and Shift+F5 in notes/text, navigates all arrow directions and restores origin and focus", async () => {
  const page = harness.page;
  await page.evaluate(String.raw`(async()=>{window.current=await window.createPresentationWorkbench();const{instance:w}=window.current;await w.executeCommand('add-slide');await w.executeCommand('add-slide');await w.editor.showSlide(1);await w.editor.idle();})()`);
  const notes = page.getByRole("textbox", { name: "演讲者备注", exact: true }); await notes.fill("放映前备注𠀀"); await notes.focus(); await page.keyboard.press("F5");
  await page.waitForFunction(() => !!document.fullscreenElement);
  expect(await page.evaluate(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex)).toBe(0);
  await page.keyboard.press("ArrowDown"); await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 1);
  await page.keyboard.press("ArrowUp"); await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 0);
  await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  await page.waitForFunction(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex === 1);
  expect(await notes.evaluate(element => element === element.ownerDocument.activeElement)).toBe(true);
  expect(await notes.inputValue()).toBe("放映前备注𠀀");
  await notes.focus(); await page.keyboard.press("Shift+F5"); await page.waitForFunction(() => !!document.fullscreenElement);
  expect(await page.evaluate(() => (window as unknown as Record<string, any>).current.instance.editor.getState().activeSlideIndex)).toBe(1);
  await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  await page.evaluate(String.raw`(async()=>{const w=window.current.instance;const id=await w.editor.insertTextBox('text');await w.editor.beginTextEdit(id);})()`);
  await page.keyboard.press("F5"); await page.waitForFunction(() => !!document.fullscreenElement); await page.keyboard.press("Escape"); await page.waitForFunction(() => !document.fullscreenElement);
  expect(await page.locator(".presentation-v3-editor [role=toolbar]").count()).toBe(0);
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
 await a.instance.executeCommand('insert-table-dialog');const d=a.instance.element.querySelector('dialog'),rect=d.getBoundingClientRect(),fits=rect.left>=0&&rect.right<=390;d.dispatchEvent(new Event('cancel',{cancelable:true}));
 await a.instance.dispose();await b.instance.dispose();await a.session.dispose();await b.session.dispose();return{isolated,styleCount,hostUnchanged,original,cloned,undone,fits,failures:[...a.failures,...b.failures]};
})()`);
  expect(result).toMatchObject({ isolated: true, styleCount: 1, hostUnchanged: true, original: 1, cloned: 2, undone: 1, fits: true, failures: [] });
});

it("uses the editor clipboard after keyboard copy and routes print from external notes and native text", async () => {
  const result = await harness.page.evaluate<Record<string, any>>(String.raw`(async()=>{
    let prints=0;const requests=[];const {instance:w,session:s,failures}=await window.createPresentationWorkbench(undefined,{hostActions:{onPrint:()=>{prints++}},onRequest:kind=>requests.push(kind)}),e=w.editor;
    const id=await e.insertTextBox('clipboard');await e.idle();e.element.dispatchEvent(new KeyboardEvent('keydown',{key:'c',ctrlKey:true,bubbles:true,composed:true,cancelable:true}));await e.idle();await w.settled();
    const pasteEnabled=w.commands().find(command=>command.id==='paste').enabled;await w.executeCommand('paste');const objects=s.getSlide(e.stage.activeChunkId).objects.length;
    const notes=w.element.querySelector('[aria-label="演讲者备注"]');notes.focus();const key=new KeyboardEvent('keydown',{key:'p',ctrlKey:true,bubbles:true,composed:true,cancelable:true});notes.dispatchEvent(key);await w.settled();
    await e.beginTextEdit(id);const text=e.stage.root.querySelector('[data-presentation-editing]');text.dispatchEvent(new KeyboardEvent('keydown',{key:'p',ctrlKey:true,bubbles:true,composed:true,cancelable:true}));await w.settled();
    w.update({mode:'readonly'});w.update({mode:'edit'});await w.settled();const lastMode=e.editingMode;
    await w.dispose();await s.dispose();return{pasteEnabled,objects,prints,requests,prevented:key.defaultPrevented,lastMode,failures};
  })()`);
  expect(result).toMatchObject({ pasteEnabled: true, objects: 2, prints: 2, requests: ["print", "print"], prevented: true, lastMode: "edit", failures: [] });
});
