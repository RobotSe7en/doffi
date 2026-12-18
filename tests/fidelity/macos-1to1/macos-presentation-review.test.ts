import { readFile } from "node:fs/promises";
import { afterAll, beforeAll, expect, it } from "vitest";
import { InMemoryChunkStore } from "@doffi/core";
import { importPptxToChunkedPackage } from "../../../packages/office/src/pptx-chunk-codec.js";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { createPresentationV3Browser } from "../shared/presentation-v3-harness.mjs";

let browser: Awaited<ReturnType<typeof createPresentationV3Browser>>;
beforeAll(async () => { browser = await createPresentationV3Browser(); });
afterAll(async () => { await browser?.close(); });
const decode = (bytes: Uint8Array): string => new TextDecoder().decode(bytes), encode = (text: string): Uint8Array => new TextEncoder().encode(text);
async function openNative(name: string, change: (parts: Map<string, Uint8Array>) => void): Promise<void> {
  const parts = new Map(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url))))); change(parts);
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt-review", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importPptxToChunkedPackage(writeOpcZip(parts), store, { documentId: "mac-ppt-review" }); await browser.install(store);
  await browser.page.evaluate(`(async()=>{window.errors=[];window.s=presentationV3.createPresentationKernelSession({actorId:'mac-ppt-review',store:testStore,clientOptions:{inlineFallback:true}});await s.open();window.e=presentationV3.mountPresentationV3Editor(document.getElementById('host'),s,{mode:'edit',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();})()`);
}
async function open(): Promise<void> {
  await openNative("01-rich-text", parts => {
    parts.set("ppt/presentation.xml", encode(decode(parts.get("ppt/presentation.xml")!).replace("<p:presentation ", '<p:presentation firstSlideNum="7" ')));
    const paragraph = '<a:p><a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:rPr sz="2000"/><a:t>999</a:t></a:fld><a:r><a:rPr sz="2000"/><a:t>TAIL</a:t></a:r></a:p>';
    parts.set("ppt/slides/slide1.xml", encode(decode(parts.get("ppt/slides/slide1.xml")!).replace(/<a:p>[\s\S]*<\/a:p>/, paragraph)));
  });
}
async function close(): Promise<void> { await browser.page.evaluate(`(async()=>{await e.dispose();await s.dispose()})()`); }

it("MAC-PPT-REVIEW restores the same native text selection after formatting beside a derived page number", async () => {
  await open();
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const view=s.getSlide(s.loadedChunkIds[0]),object=view.objects.find(o=>o.kind==='text'),before=view.nodes.get(object.nodeId).text;
      await e.beginTextEdit(object.nodeId);const surface=e.stage.objectElement(object.nodeId).querySelector('[contenteditable=true]'),walker=document.createTreeWalker(surface,NodeFilter.SHOW_TEXT);let text;for(let node=walker.nextNode();node;node=walker.nextNode())if(node.textContent==='TAIL'){text=node;break;}
      const range=document.createRange();range.setStart(text,0);range.setEnd(text,1);const selection=e.stage.root.getSelection?.()??document.getSelection();selection.removeAllRanges();selection.addRange(range);const selectedBefore=selection.toString();
      await e.formatSelection({bold:true});await e.idle();const selectedAfter=selection.toString(),cached=[...s.getSlide(view.chunkId).nodes.values()].find(n=>n.attributes['data-office-field']==='slidenum').text,source=s.getSlide(view.chunkId).nodes.get(object.nodeId).text;await s.undo();await e.idle();
      return{selectedBefore,selectedAfter,cached,sameSource:source===before,undoSource:s.getSlide(view.chunkId).nodes.get(object.nodeId).text===before,errors};
    })()`);
    expect(result).toEqual({ selectedBefore: "T", selectedAfter: "T", cached: "999", sameSource: true, undoSource: true, errors: [] });
  } finally { await close(); }
});

it("MAC-PPT-REVIEW refreshes the active derived page number when another slide changes order", async () => {
  await open();
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const first=s.getSlides()[0].chunkId,second=await s.duplicateSlide(first);await e.idle();await e.stage.showSlide(second);await e.idle();const read=()=>e.stage.slide.querySelector('[data-office-field="slidenum"]').textContent,before=read();
      await s.reorderSlide(first);await e.idle();const reordered=read(),order=s.getSlides().map(slide=>slide.chunkId),printed=await presentationV3.renderPresentationV3Print(s),print=printed.pages[0].querySelector('[data-office-field="slidenum"]').textContent;printed.dispose();await s.undo();await e.idle();
      return{before,reordered,print,undone:read(),active:e.stage.activeChunkId===second,orderCorrect:order[0]===second,errors};
    })()`);
    expect(result).toEqual({ before: "8", reordered: "7", print: "7", undone: "8", active: true, orderCorrect: true, errors: [] });
  } finally { await close(); }
});

it("MAC-PPT-REVIEW keeps a tiny grouped text frame in its current coordinate space during native input and undo", async () => {
  await openNative("07-images", parts => {
    const path = "ppt/slides/slide1.xml", text = '<p:sp><p:nvSpPr><p:cNvPr id="901" name="Tiny text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="3175" y="0"/><a:ext cx="4445" cy="762"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr sz="2000"/><a:t>Grouped text</a:t></a:r></a:p></p:txBody></p:sp>';
    const group = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="Tiny group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="254000" y="508000"/><a:ext cx="7620000" cy="762000"/><a:chOff x="0" y="0"/><a:chExt cx="7620" cy="762"/></a:xfrm></p:grpSpPr>' + text + '</p:grpSp>';
    parts.set(path, encode(decode(parts.get(path)!).replace(/<p:sp>[\s\S]*<\/p:spTree>/, group + '</p:spTree>')));
  });
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const view=s.getSlide(s.loadedChunkIds[0]),object=view.objects.find(o=>o.kind==='text'),before=view.nodes.get(object.nodeId).text,attributes=view.nodes.get(object.nodeId).attributes,measure=()=>{const r=e.stage.objectElement(object.nodeId).getBoundingClientRect();return{width:r.width/e.stage.scale,height:r.height/e.stage.scale}};
      const initial=measure();await e.beginTextEdit(object.nodeId);const editing=measure(),surface=e.stage.objectElement(object.nodeId).querySelector('[contenteditable=true]'),paragraph=surface.querySelector('p'),text=document.createTextNode('输入');paragraph.append(text);const range=document.createRange();range.setStart(text,text.length);range.collapse(true);const selection=e.stage.root.getSelection?.()??document.getSelection();selection.removeAllRanges();selection.addRange(range);surface.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:'输入'}));await e.idle();
      const typed=measure(),source=s.getSlide(view.chunkId).nodes.get(object.nodeId),font=parseFloat(getComputedStyle(surface.querySelector('[data-office-font-role]')).fontSize);await s.undo();await e.idle();const undone=measure(),node=s.getSlide(view.chunkId).nodes.get(object.nodeId);
      return{initial,editing,typed,undone,font,typedCorrect:source.text===before+'输入',sourceGeometry:JSON.stringify(source.attributes)===JSON.stringify(attributes),undoCorrect:node.text===before&&JSON.stringify(node.attributes)===JSON.stringify(attributes),errors};
    })()`);
    expect(result.initial.width).toBeGreaterThan(400); expect(result.initial.height).toBeGreaterThan(50);
    for (const state of [result.editing, result.typed, result.undone]) { expect(state.width).toBeCloseTo(result.initial.width, 2); expect(state.height).toBeCloseTo(result.initial.height, 2); }
    expect(result.font).toBeCloseTo(80 / 3, 2); expect(result.typedCorrect).toBe(true); expect(result.sourceGeometry).toBe(true); expect(result.undoCorrect).toBe(true); expect(result.errors).toEqual([]);
  } finally { await close(); }
});
