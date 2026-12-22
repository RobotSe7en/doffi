import { afterAll, beforeAll, beforeEach, expect, it } from "vitest";
import { createWorkbenchV3Browser, workbenchRepository, reactWorkbenchTestHelpers } from "../shared/workbench-v3-harness.js";
import type { WorkbenchBrowser } from "../shared/workbench-v3-harness.js";

let h: WorkbenchBrowser;
beforeAll(async () => {
  h = await createWorkbenchV3Browser({ entry: `
import * as sdk from ${JSON.stringify(workbenchRepository + "/packages/core/src/index.ts")}; import * as source from ${JSON.stringify(workbenchRepository + "/packages/core/src/internal.ts")}; const core = { ...sdk, ...source };
import { PresentationWorkbench } from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx")};
${reactWorkbenchTestHelpers}
window.setReactControlValue=(element,value)=>flushSync(()=>setReactControlValue(element,value));
window.flushReact=flushSync;
window.setup = async (text = "ABCD", decorated = false) => {
 const files = new Map(core.createPresentationSource({documentId:"review-ppt"}));
 if(decorated){const decode=new TextDecoder(),encode=new TextEncoder(),metadata=JSON.parse(decode.decode(files.get('metadata.json')));metadata.presentation.objects.push({kind:'text',nodeId:'imported-text'});files.set('metadata.json',encode.encode(JSON.stringify(metadata)));files.set('content.html',encode.encode(decode.decode(files.get('content.html')).replace('</section><section','<div data-node-id="imported-text" data-office-kind="text" data-office-x="10" data-office-y="10" data-office-width="200" data-office-height="80"><p data-node-id="imported-p"><u data-node-id="imported-u" data-presentation-empty-caret="source" style="--office-underline:dotted;text-decoration-line:underline;text-decoration-style:dotted">ABCD</u></p></div></section><section')))}
 const plan = core.createPresentationChunkPlan(core.openDocument(files,{kind:"presentation"})),store=new core.InMemoryChunkStore(plan.manifest);
 await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);for(const snapshot of plan.snapshots)await store.commitChunkSnapshot(snapshot.chunkId,core.encodeChunkSnapshot(snapshot),0);
 const s=core.createPresentationKernelSession({store,actorId:"review",clientOptions:{inlineFallback:true}});await s.open();const errors=[];
 const adapter=mountReactWorkbench(document.getElementById("host"),PresentationWorkbench,{session:s,mode:"edit",onError:error=>errors.push(error.message)}),handle=adapter.handle,tick=()=>new Promise(resolve=>setTimeout(resolve,0));
 const projectedEditor=new Proxy(handle.editor,{get(target,key){if(key==="idle")return async()=>{await target.idle();await handle.settled();};const value=Reflect.get(target,key,target);return typeof value==="function"?value.bind(target):value;}});
 const w={...handle,element:handle.element,editor:projectedEditor,ready:handle.ready,executeCommand:async id=>{await handle.executeCommand(id);await tick();},setMode:async mode=>{await handle.setMode(mode);await tick();},setTab:id=>flushSync(()=>handle.setTab(id)),update:adapter.update,settled:async()=>{await handle.settled();await tick();},flush:async()=>{await handle.flush();await tick();},dispose:adapter.dispose};await w.ready;
 const e=w.editor,id=decorated?'imported-text':await e.insertTextBox(text);e.select([id]);await e.idle();window.current={w,s,e,id,errors};return window.current;
};` });
});
beforeEach(async () => { await h.page.setViewportSize({width:1280,height:900}); await h.page.reload(); });
afterAll(async () => { await h?.close(); });

it("keeps ordinary native typing in place without auditing fonts, then audits on format changes and close", async () => {
  await h.page.evaluate(String.raw`(async()=>{const {e,id}=await window.setup();await e.beginTextEdit(id);window.flushReact(()=>e.input.select({from:2,to:2}));const original=e.stage.auditFonts.bind(e.stage);window.audits=0;e.stage.auditFonts=(...args)=>{window.audits++;return original(...args)};window.leaf=e.input.element.querySelector('[data-office-font-role]');window.edits=[];const apply=e.session.applyAtomicEdits.bind(e.session);e.session.applyAtomicEdits=(edits,...rest)=>{window.edits.push(...edits);return apply(edits,...rest)};})()`);
  await h.page.keyboard.type("xy");
  const typed = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,s,id}=window.current;await e.idle();e.onSlide(s.getSlide(e.stage.activeChunkId));return {audits:window.audits,same:window.leaf===e.input.element.querySelector('[data-office-font-role]'),selection:e.input.selection(),text:s.getSlide(e.stage.activeChunkId).nodes.get(id).text,format:window.edits.filter(edit=>edit.kind==='replaceText').some(edit=>Object.hasOwn(edit,'format'))};})()`);
  expect(typed).toEqual({ audits: 0, same: true, selection: { from: 4, to: 4 }, text: "ABxyCD", format: false });
  const finished = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,w,s,id,errors}=window.current;window.flushReact(()=>e.input.select({from:0,to:2}));await e.formatSelection({bold:true});const formatted=window.audits;await s.formatText({chunkId:e.stage.activeChunkId,nodeId:id},0,2,{italic:true});e.onSlide(s.getSlide(e.stage.activeChunkId));const externalFormat=window.audits;await e.finishTextEdit();await e.idle();const closed=window.audits;await w.dispose();await s.dispose();return{formatted,externalFormat,closed,errors}})()`);
  expect(finished.formatted).toBeGreaterThan(0); expect(finished.externalFormat).toBeGreaterThan(finished.formatted); expect(finished.closed).toBeGreaterThan(finished.externalFormat); expect(finished.errors).toEqual([]); expect(h.errors).toEqual([]);
});

it("types in empty paragraphs at both ends and preserves a relative caret during required reconciliation", async () => {
  for (const at of [0, 4]) {
    await h.page.evaluate(String.raw`(async()=>{const {e,id}=await window.setup();await e.beginTextEdit(id);e.input.select({from:${at},to:${at}})})()`);
    await h.page.keyboard.press("Enter"); await h.page.evaluate(String.raw`window.current.e.idle()`);
    await h.page.keyboard.type("X");
    const result = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,s,id}=window.current;await e.idle();const p=e.input.paragraphAtSelection(),node=s.getSlide(e.stage.activeChunkId).nodes.get(id);return{texts:node.children.map(child=>child.text),paragraph:p.index,selection:e.input.selection(),errors:window.current.errors}})()`);
    expect(result).toEqual({ texts: at ? ["ABCD", "X"] : ["", "XABCD"], paragraph: 1, selection: { from: at + 1, to: at + 1 }, errors: [] });
    const middle = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,w,s,errors}=window.current;const p=e.input.paragraphAtSelection();window.flushReact(()=>e.input.select({from:p.start+1,to:p.start+1},p.index));await e.input.format({italic:true});return {start:p.start}})()`);
    await h.page.keyboard.type("Y");
    const reconciled = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,w,s,errors}=window.current;await e.idle();const selected=e.input.selection(),paragraph=e.input.paragraphAtSelection().index;await w.dispose();await s.dispose();return{selected,paragraph,errors}})()`);
    expect(reconciled).toEqual({ selected: { from: middle.start + 2, to: middle.start + 2 }, paragraph: 1, errors: [] });
    await h.page.reload();
  }
});

it("toggles text formatting for the active table cell in both empty and populated states", async () => {
  const result = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {e,w,s,errors}=await window.setup();const table=await e.insertTable(1,2);await e.idle();
 const cells=Array.from(e.stage.objectElement(table).querySelectorAll('[data-presentation-table-cell]'));e.trackTableCell(table,cells[0].dataset.nodeId);
 const values=[];await e.toggleFormat('bold');values.push(e.getState().selectionTextFormat.bold);await e.toggleFormat('bold');values.push(e.getState().selectionTextFormat.bold);
 await s.insertText({chunkId:e.stage.activeChunkId,nodeId:cells[1].dataset.nodeId},0,'cell');await e.idle();e.trackTableCell(table,cells[1].dataset.nodeId);
 await e.toggleFormat('italic');values.push(e.getState().selectionTextFormat.italic);await e.toggleFormat('italic');values.push(e.getState().selectionTextFormat.italic);
 await w.dispose();await s.dispose();return{values,errors};})()`);
  expect(result).toEqual({ values: [true, false, true, false], errors: [] }); expect(h.errors).toEqual([]);
});

it("leaves cleared font and numeric dialog fields untouched and ignores a mixed paragraph placeholder", async () => {
  const result = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{
 const {e,w,s,id,errors}=await window.setup();const chunk=e.stage.activeChunkId;await w.executeCommand('font-dialog');let d=w.element.querySelector('dialog');
 for(const label of ['西文字体','中文字体','字号（磅）','间距（磅）']){const field=d.querySelector('[aria-label="'+label+'"]');window.setReactControlValue(field, '')}
 const before=s.getSlide(chunk);window.flushReact(()=>d.querySelector('button.primary').click());await new Promise(r=>setTimeout(r,30));await w.settled();const fontUntouched=s.getSlide(chunk)===before&&!d.open;
 await w.executeCommand('paragraph-dialog');d=w.element.querySelector('dialog');const regular=d.querySelector('[aria-label="水平对齐"]');const noPlaceholder=!regular.querySelector('option[value=""]');window.flushReact(()=>d.dispatchEvent(new Event('cancel',{cancelable:true})));await new Promise(r=>setTimeout(r,20));
 const second=await e.insertTextBox('second');await s.setParagraphProperties({chunkId:chunk,nodeId:second},'all',{textAlign:'center'});await e.idle();window.flushReact(()=>e.select([id,second]));await w.executeCommand('paragraph-dialog');d=w.element.querySelector('dialog');const mixed=d.querySelector('[aria-label="水平对齐"]');const placeholder=mixed.value===''&&mixed.querySelector('option[value=""]').textContent==='混合';window.flushReact(()=>mixed.dispatchEvent(new Event('change',{bubbles:true})));
 for(const field of d.querySelectorAll('input[type="number"]')){window.setReactControlValue(field, '')}const prior=s.getSlide(chunk);window.flushReact(()=>d.querySelector('button.primary').click());await new Promise(r=>setTimeout(r,30));await w.settled();const paragraphUntouched=s.getSlide(chunk)===prior&&!d.open;
 await w.dispose();await s.dispose();return{fontUntouched,noPlaceholder,placeholder,paragraphUntouched,errors};})()`);
  expect(result).toEqual({ fontUntouched: true, noPlaceholder: true, placeholder: true, paragraphUntouched: true, errors: [] }); expect(h.errors).toEqual([]);
});

it("inserts outside imported underline shells after toggling underline off at a caret", async () => {
  await h.page.evaluate(String.raw`(async()=>{const {e,id}=await window.setup('ABCD',true);await e.beginTextEdit(id);window.flushReact(()=>e.input.select({from:2,to:2}));await e.input.format({underline:false})})()`);
  await h.page.keyboard.type("X");
  const result = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,w,s,id,errors}=window.current;await e.idle();const leaf=Array.from(e.input.element.querySelectorAll('[data-office-font-role]')).find(node=>node.textContent==='X');let underlined=false;for(let node=leaf;node&&node!==e.input.element;node=node.parentElement)underlined=underlined||getComputedStyle(node).textDecorationLine.includes('underline');const text=s.getSlide(e.stage.activeChunkId).nodes.get(id).text;await w.dispose();await s.dispose();return{text,underlined,found:!!leaf,errors}})()`);
  expect(result).toEqual({ text: "ABXCD", underlined: false, found: true, errors: [] }); expect(h.errors).toEqual([]);
});

it("reconciles auto-fit typing and empty second-paragraph script changes without moving the caret", async () => {
  await h.page.evaluate(String.raw`(async()=>{const {e,id}=await window.setup('AB');await e.setSelectionGeometry({width:60,height:28});await e.setParagraphAndTextLayout({textBox:{autoFit:'normal'}});await e.idle();await e.beginTextEdit(id);window.flushReact(()=>e.input.select({from:2,to:2}));window.reconciles=0;const reconcile=e.input.reconcile.bind(e.input);e.input.reconcile=(...args)=>{window.reconciles++;return reconcile(...args)};window.initial=Number(e.input.element.dataset.presentationFontScale);})()`);
  await h.page.keyboard.type("long long long long long");
  const fit = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e}=window.current;await e.idle();return{reconciles:window.reconciles,fit:e.input.element.dataset.presentationTextAutoFit,selection:e.input.selection(),text:e.input.element.textContent,scale:Number(e.input.element.dataset.presentationFontScale),initial:window.initial}})()`);
  expect(fit.reconciles).toBeGreaterThan(0); expect(fit.fit).toBe("normal"); expect(fit.selection.from).toBe(26); expect(fit.scale).toBeLessThan(fit.initial);
  await h.page.keyboard.press("Enter"); await h.page.evaluate(String.raw`window.current.e.idle()`); await h.page.keyboard.insertText("中");
  const end = await h.page.evaluate<Record<string, any>>(String.raw`(async()=>{const {e,w,s,errors}=window.current;await e.idle();const paragraph=e.input.paragraphAtSelection().index,selected=e.input.selection(),role=e.input.element.querySelector('p:last-child [data-office-font-role]')?.dataset.officeFontRole;await w.dispose();await s.dispose();return{paragraph,selected,role,errors}})()`);
  expect(end).toEqual({ paragraph: 1, selected: { from: 27, to: 27 }, role: "east-asia", errors: [] }); expect(h.errors).toEqual([]);
});


it("echoes RGB colors and caps both font and spacing previews while keeping them reversible",async()=>{
 const result=await h.page.evaluate(async()=>{const {e,w,s,errors}=await(window as any).setup();await e.formatSelection({color:"rgb(18, 52, 86)",fontSize:120});await e.idle();const before=s.getSlide(e.stage.activeChunkId);await w.executeCommand("font-dialog");const dialog=w.element.querySelector("dialog"),color=dialog.querySelector('[aria-label="字体颜色"]').value,size=dialog.querySelector('[aria-label="字号（磅）"]');window.setReactControlValue(size, "3999.9");const cap=dialog.querySelector(".dialog-preview").style.fontSize;const tabs=dialog.querySelectorAll('[role="tab"]');window.flushReact(()=>tabs[1].click());const interval=dialog.querySelector('[aria-label="间距（磅）"]');window.setReactControlValue(interval, "5.5");const preview=dialog.querySelector('[aria-label="字符间距预览"]'),spacing=preview.style.letterSpacing,spacingCap=preview.style.fontSize,unchanged=before===s.getSlide(e.stage.activeChunkId);window.flushReact(()=>dialog.querySelector('.wb-dialog-footer button').click());await w.dispose();await s.dispose();return{color,cap,spacing,spacingCap,unchanged,errors};});expect(result).toEqual({color:"#123456",cap:"40pt",spacing:"5.5pt",spacingCap:"40pt",unchanged:true,errors:[]});expect(h.errors).toEqual([]);
});

it("labels mixed Ribbon and dialog fields and clears the other mutually exclusive indeterminate box",async()=>{
 const result=await h.page.evaluate(async()=>{const {e,w,s,id,errors}=await(window as any).setup();await e.formatSelection({ascii:'"Arial"',eastAsia:'"宋体"',fontSize:120,color:"#123456",letterSpacing:1,verticalAlign:"super",fontVariant:"small-caps",textTransform:"none",underline:true,underlineStyle:"dotted"});const second=await e.insertTextBox("Other");await e.formatSelection({ascii:'"Times New Roman"',eastAsia:'"Noto Sans CJK SC"',fontSize:18,color:"#654321",letterSpacing:3,verticalAlign:"sub",fontVariant:"normal",textTransform:"uppercase",underline:false,underlineStyle:"none"});window.flushReact(()=>e.select([id,second]));await e.idle();const root=w.element,placeholders=["字体","字号"].map(label=>root.querySelector('input[aria-label="'+label+'"]').placeholder),bar=root.querySelector('button[aria-label="字体颜色"]'),mixedColor=bar.getAttribute("aria-valuetext"),line=bar.querySelector(".wb-color-symbol").style.borderBottomStyle,command=w.commands().find((c:any)=>c.id==="text-sub").active;await w.executeCommand("font-dialog");const dialog=root.querySelector("dialog"),fields=["西文字体","中文字体","字号（磅）","字体颜色","间距（磅）"].map(label=>{const input=dialog.querySelector('[aria-label="'+label+'"]');return{mixed:input.dataset.mixed,value:input.getAttribute("aria-valuetext"),placeholder:input.placeholder};}),superBox=dialog.querySelector('[aria-label="上标"]'),subBox=dialog.querySelector('[aria-label="下标"]'),small=dialog.querySelector('[aria-label="小型大写字母"]'),caps=dialog.querySelector('[aria-label="全部大写字母"]'),initial=[superBox.indeterminate,subBox.indeterminate,small.indeterminate,caps.indeterminate];if (!superBox.checked || superBox.indeterminate) window.flushReact(()=>superBox.click());if (!small.checked || small.indeterminate) window.flushReact(()=>small.click());const cleared=!subBox.checked&&!subBox.indeterminate&&!caps.checked&&!caps.indeterminate;window.flushReact(()=>dialog.querySelector('.wb-dialog-footer button').click());await w.dispose();await s.dispose();return{placeholders,mixedColor,line,command,fields,initial,cleared,errors};});expect(result).toMatchObject({placeholders:["混合","混合"],mixedColor:"混合",line:"dashed",command:"mixed",initial:[true,true,true,true],cleared:true,errors:[]});for(const field of result.fields)expect(field).toMatchObject({mixed:"true",value:"混合",placeholder:"混合"});expect(h.errors).toEqual([]);
});
