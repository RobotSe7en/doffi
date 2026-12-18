import { afterAll, afterEach, beforeAll, describe, expect, it } from "vitest";
import { createPresentationV3Browser, presentationV3Fixture } from "../shared/presentation-v3-harness.mjs";

let browser: Awaited<ReturnType<typeof createPresentationV3Browser>>;
beforeAll(async () => { browser = await createPresentationV3Browser(); }, 120000);
afterAll(async () => { await browser?.close(); });
afterEach(async () => { await browser.page.evaluate(`(async()=>{window.editor?.dispose();await window.session?.dispose();delete window.editor;delete window.session;})()`); });
async function mount(chrome = false): Promise<void> {
  await browser.install((await presentationV3Fixture(3)).store);
  await browser.page.evaluate(`(async()=>{const p=presentationV3;window.session=p.createPresentationKernelSession({actorId:'workbench',store:testStore,clientOptions:{inlineFallback:true}});await session.open();window.editor=p.mountPresentationV3Editor(document.getElementById('host'),session,{mode:'edit',thumbnails:false,chrome:{toolbar:${chrome},notes:${chrome},collaboration:${chrome}},stage:{prewarm:false},onError:error=>{window.presentationError=String(error)}});await editor.ready;window.__presentationV3DigestCalls=0;})()`);
}

describe("Presentation v3 host workbench commands", () => {
  it("subscribes to current source, keeps disabled Chrome absent and preserves the stage when exiting fullscreen", async () => {
    await mount();
    expect(await browser.page.evaluate(`getComputedStyle(editor.stage.slide).backgroundColor`)).toBe("rgb(255, 255, 255)");
    await browser.page.evaluate(`(()=>{window.states=[];window.unsubscribe=editor.subscribe(state=>states.push(state));window.originalStage=editor.stage.element;window.originalSlide=editor.stage.slide;editor.element.focus()})()`);
    await browser.page.keyboard.press("F5");
    await browser.page.waitForFunction(`document.fullscreenElement===editor.element`);
    await browser.page.keyboard.press("Escape");
    await browser.page.waitForFunction(`!editor.getState().presenting`);
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{editor.setMode('readonly');editor.setMode('edit');const same=editor.stage.element===originalStage&&editor.stage.slide===originalSlide;await session.moveObject({chunkId:'slide.0',nodeId:'shape-0'},30,40);await editor.setNotes('宿主备注𠀀');await editor.idle();editor.select(['shape-0']);const state=editor.getState(),before=states.length;unsubscribe();editor.select(['text-0']);return {state,same,toolbar:editor.element.querySelectorAll('[role=toolbar]').length,notes:editor.element.querySelectorAll('textarea').length,review:editor.element.querySelectorAll('aside').length,loaded:session.loadedChunkIds,events:before,unsubscribed:states.length===before,sha:window.__presentationV3DigestCalls}})()`);
    expect(result.state).toMatchObject({ mode: "edit", presenting: false, canUndo: true, canRedo: false, activeSlideIndex: 0, slideCount: 3, notes: "宿主备注𠀀" });
    expect(result.state.selectedObjects[0]).toMatchObject({ nodeId: "shape-0", type: "geometry", x: 30, y: 40 });
    expect(result.same).toBe(true); expect(result.toolbar).toBe(0); expect(result.notes).toBe(0); expect(result.review).toBe(0); expect(result.loaded).toEqual(["slide.0"]);
    expect(result.events).toBeGreaterThan(3); expect(result.unsubscribed).toBe(true); expect(result.sha).toBe(0);
  });

  it("inserts valid shapes/charts, selects the chart node, persists paint and rejects invalid media", async () => {
    await mount();
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{const shape=await editor.insertShape('rightArrow');await editor.setSelectionStyle({fillColor:'#123456',fillOpacity:.35,strokeColor:'#ff0000',strokeWidth:4});let invalidShape=false,invalidImage=false,invalidChart=false;try{await editor.insertShape('arrow')}catch(error){invalidShape=error.code==='InvalidOperation'}try{await editor.insertImageFile(new File(['x'],'bad.svg',{type:'image/svg+xml'}))}catch(error){invalidImage=error.code==='InvalidOperation'}try{await editor.insertChart('pie',{categories:['甲'],series:[{seriesId:'s',name:'数值',values:[-1]}]})}catch(error){invalidChart=error.code==='InvalidOperation'}const chart=await editor.insertChart('line'),selected=editor.selectedNodeIds[0];await editor.idle();editor.select([shape]);const state=editor.getState(),css=session.getSlide('slide.0').nodes.get(shape).attributes.style;return{shape,chart,selected,summary:state.selectedObjects[0],css,invalidShape,invalidImage,invalidChart,sha:window.__presentationV3DigestCalls}})()`);
    expect(result.invalidShape).toBe(true); expect(result.invalidImage).toBe(true); expect(result.invalidChart).toBe(true); expect(result.selected).toBe(result.chart);
    expect(result.summary).toMatchObject({ type: "geometry", fillColor: "#123456", fillOpacity: 0.35, strokeColor: "#ff0000", strokeWidth: 4 });
    expect(result.css).toContain("--office-fill-kind:solid"); expect(result.css).toContain("--office-line-width:4px"); expect(result.sha).toBe(0);
  });

  it("copies mixed live objects, retains an unflushed image and undoes each paste/duplicate/cut in one step without hashes", async () => {
    await mount();
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{const source=session.getSlide('slide.0').nodes.get('picture-0');const asset=source.children.find(node=>node.tagName==='img').properties.asset??session.getStyles().presentation.assets['assets/image.png'];const bytes=await testStore.readRange(asset.sha256,0,asset.byteLength);const image=await editor.insertImageFile(new File([bytes],'pending.png',{type:'image/png'}));const table=await editor.insertTable(2,2),shape=await editor.insertShape('rect');await editor.idle();window.__presentationV3DigestCalls=0;const ids=['text-0',shape,table,image],before=session.getSlide('slide.0').objects.length;editor.select(ids);await editor.copySelectedObjects();const pasted=await editor.pasteObjects();await editor.idle();const images=pasted.map(id=>editor.stage.objectElement(id)?.querySelector('img')).filter(Boolean);const intact=images.length===1&&images[0].naturalWidth>0&&images[0].dataset.mediaError===undefined;await session.undo();const undone=pasted.every(id=>!session.getSlide('slide.0').nodes.has(id));await session.redo();editor.select(ids);const duplicated=await editor.duplicateSelectedObjects();await session.undo();const duplicateUndo=duplicated.every(id=>!session.getSlide('slide.0').nodes.has(id));editor.select([shape]);await editor.cutSelectedObjects();const keptUntilPaste=session.getSlide('slide.0').nodes.has(shape);await editor.showSlide('slide.1');const moved=await editor.pasteObjects();const removed=!session.getSlide('slide.0').nodes.has(shape);await session.undo();const cutUndo=session.getSlide('slide.0').nodes.has(shape)&&!session.getSlide('slide.1').nodes.has(moved[0]);return{pasted:pasted.length,before,intact,undone,duplicateUndo,keptUntilPaste,removed,cutUndo,sha:window.__presentationV3DigestCalls}})()`);
    expect(result.pasted).toBe(4); expect(result.intact).toBe(true); expect(result.undone).toBe(true); expect(result.duplicateUndo).toBe(true); expect(result.keptUntilPaste).toBe(true); expect(result.removed).toBe(true); expect(result.cutUndo).toBe(true); expect(result.sha).toBe(0);
  });

  it("tracks merged table coordinates and applies row/column commands to the table target", async () => {
    await mount();
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{const table=await editor.insertTable(3,3);await editor.mergeTableCells(0,0,1,1);await editor.idle();const cells=editor.stage.objectElement(table).querySelectorAll('[data-presentation-table-cell]'),cell=cells[0];cell.dispatchEvent(new MouseEvent('click',{bubbles:true,composed:true}));const merged=editor.getState().activeTableCell;await editor.insertTableRow('after');await editor.insertTableColumn('after');const view=session.getSlide('slide.0'),object=view.objects.find(object=>object.nodeId===table);const rows=[...view.nodes.values()].filter(node=>node.tagName==='tr').length;await editor.splitTableCell({chunkId:'slide.0',nodeId:table},0,0);await editor.idle();const first=editor.stage.objectElement(table).querySelector('[data-presentation-table-cell]');await editor.beginTextEdit(table,first.dataset.nodeId);const active=editor.getState().activeTableCell;await editor.finishTextEdit();await editor.deleteTableRow();await editor.deleteTableColumn();return {merged,active,rows,columns:object.grid.length,sha:window.__presentationV3DigestCalls}})()`);
    expect(result.merged).toMatchObject({ row: 0, column: 0, rowSpan: 2, colSpan: 2 }); expect(result.active).toMatchObject({ row: 0, column: 0, rowSpan: 1, colSpan: 1 }); expect(result.rows).toBe(4); expect(result.columns).toBe(4); expect(result.sha).toBe(0);
  });

  it("toggles source and projected B/I/U from actual shadow-root selections", async () => {
    await mount(true);
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{await editor.beginTextEdit('text-0');const input=editor.stage.slide.querySelector('[contenteditable=true]'),selection=editor.stage.root.getSelection?.()??document.getSelection(),range=document.createRange();range.selectNodeContents(input);selection.removeAllRanges();selection.addRange(range);await editor.toggleFormat('bold');const enabled=editor.getState().textEditing.bold;await editor.toggleFormat('bold');const disabled=editor.getState().textEditing.bold;for(const [key,field] of [['i','italic'],['u','underline']]){input.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,bubbles:true,cancelable:true}));await editor.idle();if(!editor.getState().textEditing[field])throw new Error(field+' did not enable');input.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,bubbles:true,cancelable:true}));await editor.idle();if(editor.getState().textEditing[field])throw new Error(field+' did not disable')}await editor.finishTextEdit();await editor.idle();return{enabled,disabled,marks:session.getSlide('slide.0').projection.marks,sha:window.__presentationV3DigestCalls}})()`);
    expect(result.enabled).toBe(true); expect(result.disabled).toBe(false); expect(result.marks.filter((mark: { key: string; value: unknown }) => ["bold", "italic", "underline"].includes(mark.key) && mark.value === true)).toHaveLength(0); expect(result.sha).toBe(0);
  });

  it("reorders and distributes multiple objects in one atomic history entry", async () => {
    await mount();
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{const a=await editor.insertShape('rect'),b=await editor.insertShape('ellipse'),c=await editor.insertShape('triangle');await editor.idle();await session.setObjectProperties({chunkId:'slide.0',nodeId:a},{x:10,width:10});await session.setObjectProperties({chunkId:'slide.0',nodeId:b},{x:30,width:10});await session.setObjectProperties({chunkId:'slide.0',nodeId:c},{x:110,width:10});await editor.idle();editor.select([a,b,c]);await editor.distributeSelected('horizontal');const distributed=presentationV3.readPresentationGeometry(session.getSlide('slide.0').nodes.get(b).attributes).x;await session.undo();const undone=presentationV3.readPresentationGeometry(session.getSlide('slide.0').nodes.get(b).attributes).x;editor.select([a,b]);await editor.bringToFront();const view=session.getSlide('slide.0'),order=view.projection.nodes.filter(node=>node.parentId===view.descriptor.rootNodeId&&!node.deleted).map(node=>node.nodeId);await editor.sendBackward();await session.undo();return{distributed,undone,order,ids:[a,b,c],sha:window.__presentationV3DigestCalls}})()`);
    expect(result.distributed).toBe(60); expect(result.undone).toBe(30); expect(result.order.slice(-2)).toEqual(result.ids.slice(0, 2)); expect(result.sha).toBe(0);
  });
});

it("reads inline custom property precedence without DOM allocations or splitting quoted declarations", async () => {
  await mount();
  const result = await browser.page.evaluate<Record<string, any>>(String.raw`(async()=>{
    const shape=await editor.insertShape('rect');await editor.setSelectionStyle({fillColor:'#123456',strokeColor:'#ff0000',strokeWidth:2});await editor.idle();
    const original=session.getSlide.bind(session),view=original('slide.0'),node=view.nodes.get(shape);
    const style=node.attributes.style+';--office-ignored:";--office-fill-alpha:0";--office-fill-alpha:.2 !important;--office-fill-alpha:.8;--office-line-width:3pt;--office-line-color:#000000;--office-unused:var(--x,";--office-line-color:#ffffff");--office-fill-color:#abcdef';
    session.getSlide=id=>id==='slide.0'?{...view,nodes:new Map(view.nodes).set(shape,{...node,attributes:{...node.attributes,style}})}:original(id);
    const create=document.createElement;let allocations=0;document.createElement=function(...args){allocations++;return create.apply(this,args);};
    try {const state=editor.getState();return{summary:state.selectedObjects[0],allocations};}finally{document.createElement=create;session.getSlide=original;}
  })()`);
  expect(result.summary).toMatchObject({ fillColor: "#abcdef", fillOpacity: 0.2, strokeColor: "#000000", strokeWidth: 4 }); expect(result.allocations).toBe(0);
});
