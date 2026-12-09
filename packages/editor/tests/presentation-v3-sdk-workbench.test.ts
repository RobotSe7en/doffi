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
 const relay = new core.InMemorySyncRelay(), session = core.createPresentationKernelSession({actorId:"browser-human",store,transport:relay.createTransport(),clientOptions:{inlineFallback:true}});await session.open();
 const failures=[], instance = workbench.mountPresentationV3Workbench(host,session,{mode:"edit",...options,onError:error=>failures.push(error.message)});await instance.ready;
 return {instance,session,store,failures,relay};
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
 await a.instance.dispose();await b.instance.dispose();await a.session.dispose();await b.session.dispose();return{scrollWidth:document.documentElement.scrollWidth,isolated,styleCount,hostUnchanged,original,cloned,undone,fits,failures:[...a.failures,...b.failures]};
})()`);
  expect(result).toMatchObject({ scrollWidth: 390, isolated: true, styleCount: 1, hostUnchanged: true, original: 1, cloned: 2, undone: 1, fits: true, failures: [] });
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

it("preserves file gestures and lets invalid merge endpoints recover while gating tracked controls", async () => {
  const result = await harness.page.evaluate(async () => {
    const w = window as unknown as Record<string, any>, { instance: wb, session, failures } = await w.createPresentationWorkbench(undefined, { hostActions: { onOpenFile() {} } }), e = wb.editor;
    const open = wb.element.querySelector('[aria-label="打开 PPTX 文件"]'), image = wb.element.querySelector('[aria-label="插入图片文件"]'); let opened = 0, images = 0; open.click = () => { opened++; }; image.click = () => { images++; };
    const first = wb.executeCommand("open"), openSync = opened === 1; await first; const second = wb.executeCommand("insert-image"), imageSync = images === 1; await second;
    await e.insertTable(2, 2); await e.idle(); wb.setTab("table-layout"); const row = wb.element.querySelector('[aria-label="合并到行"]'), col = wb.element.querySelector('[aria-label="合并到列"]');
    row.value = "999"; row.dispatchEvent(new Event("input")); const invalid = !row.disabled && !col.disabled && !wb.commands().find((c: any) => c.id === "table-merge").enabled;
    row.value = "1"; row.dispatchEvent(new Event("input")); const recovered = !row.disabled && !col.disabled && wb.commands().find((c: any) => c.id === "table-merge").enabled;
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
        const pending = e.startSlideShow(false, notes); await started; full = null; document.dispatchEvent(new Event("fullscreenchange")); release(); await pending; e[phase] = original;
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
    return { status: wb.element.querySelector(".wb-ppt-comment small").textContent, suggestion: wb.element.querySelector("[data-hunk-id]").textContent, labels: Array.from(picker.options).map((option: any) => option.textContent), zoom: wb.element.querySelector('[aria-label="当前幻灯片缩放"]').textContent };
  });
  expect(result).toMatchObject({ status: "待处理" }); expect(result.suggestion).toContain("文稿修改建议"); expect(result.labels.some((text: string) => text.includes("文本框") && text.includes("摘要文本"))).toBe(true); expect(result.labels.some((text: string) => text.includes("形状"))).toBe(true);
  await harness.page.setViewportSize({ width: 900, height: 700 });
  await expect.poll(() => harness.page.locator('[aria-label="当前幻灯片缩放"]').textContent()).not.toBe(result.zoom);
  const resized = await harness.page.evaluate(async () => { const { instance: wb, session, failures } = (window as unknown as Record<string, any>).resizeWorkbench; const correct = wb.element.querySelector('[aria-label="当前幻灯片缩放"]').textContent === `${Math.round(wb.editor.stage.scale * 100)}%`; await wb.dispose(); await session.dispose(); return { correct, failures }; }); expect(resized).toEqual({ correct: true, failures: [] });
});
