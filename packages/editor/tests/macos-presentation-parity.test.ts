import { readFile } from "node:fs/promises";
import { afterAll, beforeAll, expect, it } from "vitest";
import { readDocumentZip, writeOpcZip } from "../../office/src/document-zip.js";
import { InMemoryChunkStore } from "@doffi/core";
import { importPptxToChunkedPackage } from "@doffi/office";
import { createPresentationV3Browser } from "./presentation-v3-harness.mjs";

let browser: Awaited<ReturnType<typeof createPresentationV3Browser>>;
const strFromU8 = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const strToU8 = (text: string): Uint8Array => new TextEncoder().encode(text);
beforeAll(async () => { browser = await createPresentationV3Browser(); });
afterAll(async () => { await browser?.close(); });
async function fixture(name: string, change: (parts: Record<string, Uint8Array>) => void): Promise<void> {
  const parts = Object.fromEntries(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url)))));
  change(parts);
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt-browser", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importPptxToChunkedPackage(writeOpcZip(new Map(Object.entries(parts))), store, { documentId: "mac-ppt-browser" });
  await browser.install(store);
  await browser.page.evaluate(`(async()=>{
    window.errors=[];window.s=presentationV3.createPresentationKernelSession({actorId:'mac-ppt',store:testStore,clientOptions:{inlineFallback:true}});await s.open();
    window.e=presentationV3.mountPresentationV3Editor(document.getElementById('host'),s,{mode:'readonly',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();
  })()`);
}
async function close(): Promise<void> { await browser.page.evaluate(`(async()=>{await e.dispose();await s.dispose()})()`); }

it("MAC-PPT-STRUT keeps 10pt runs below inherited 36pt paragraph struts in preview, editing, undo and print", async () => {
  await fixture("01-rich-text", parts => {
    const key = "ppt/slides/slide1.xml", xml = strFromU8(parts[key]!);
    const paragraph = '<a:p><a:pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:defRPr sz="3600"/></a:pPr><a:r><a:rPr sz="1000"><a:latin typeface="Arial"/></a:rPr><a:t>Small text</a:t></a:r></a:p>';
    parts[key] = strToU8(xml.replace(/<a:p>[\s\S]*<\/a:p>/, paragraph.repeat(3)));
  });
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const view=s.getSlide(s.loadedChunkIds[0]),id=view.objects.find(o=>o.kind==='text').nodeId,target={chunkId:view.chunkId,nodeId:id},before=view.nodes.get(id).text;
      const measure=()=>[...e.stage.objectElement(id).querySelectorAll('p')].map(node=>({size:parseFloat(getComputedStyle(node).fontSize),height:node.getBoundingClientRect().height/e.stage.scale,run:parseFloat(getComputedStyle(node.querySelector('[data-office-font-role]')).fontSize)}));
      const preview=measure(),sameView=view===s.getSlide(view.chunkId)&&!s.canUndo;
      e.setMode('edit');await e.idle();await e.beginTextEdit(id);const editing=measure();await e.finishTextEdit();
      await s.insertText(target,0,'New ');await e.idle();const edited=s.getSlide(view.chunkId).nodes.get(id).text;await s.undo();await e.idle();
      const undone=s.getSlide(view.chunkId).nodes.get(id).text,printed=await presentationV3.renderPresentationV3Print(s),print=[...printed.pages[0].querySelectorAll('[data-presentation-text-object="'+id+'"] p')].map(p=>({size:parseFloat(getComputedStyle(p).fontSize),text:p.textContent}));printed.dispose();
      return{preview,editing,sameView,edited,undone,before,print,errors};
    })()`);
    expect(result.sameView).toBe(true);
    for (const surface of [result.preview, result.editing]) { expect(surface).toHaveLength(3); for (const line of surface) { expect(line.size).toBeCloseTo(40 / 3, 2); expect(line.run).toBeCloseTo(40 / 3, 2); expect(line.height).toBeLessThan(22); } }
    expect(result.edited).toBe("New " + result.before); expect(result.undone).toBe(result.before);
    expect(result.print).toHaveLength(3); for (const line of result.print) { expect(line.size).toBeCloseTo(40 / 3, 2); expect(line.text).toBe("Small text"); }
    expect(result.errors).toEqual([]);
  } finally { await close(); }
});

it.each([0, 7])("MAC-PPT-FIELD displays firstSlideNum=%i in preview, editing and print without rewriting the cached 999", async first => {
  await fixture("01-rich-text", parts => {
    const key = "ppt/slides/slide1.xml";
    parts["ppt/presentation.xml"] = strToU8(strFromU8(parts["ppt/presentation.xml"]!).replace("<p:presentation ", `<p:presentation firstSlideNum="${first}" `));
    parts[key] = strToU8(strFromU8(parts[key]!).replace(/<a:r>[\s\S]*?<\/a:r>/, '<a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:rPr sz="1000"/><a:t>999</a:t></a:fld>'));
  });
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const view=s.getSlide(s.loadedChunkIds[0]),field=()=>e.stage.slide.querySelector('[data-office-field="slidenum"]')?.textContent,preview=field();e.setMode('edit');await e.idle();const edit=field(),unchanged=view===s.getSlide(view.chunkId)&&!s.canUndo;
      const printed=await presentationV3.renderPresentationV3Print(s),print=printed.pages[0].querySelector('[data-office-field="slidenum"]')?.textContent;printed.dispose();
      const object=view.objects.find(o=>o.kind==='text'),before=view.nodes.get(object.nodeId).text;await e.beginTextEdit(object.nodeId);const surface=e.stage.objectElement(object.nodeId).querySelector('[contenteditable=true]'),last=[...surface.querySelectorAll('p')].at(-1),input=document.createTextNode('邻文');last.append(input);const caret=document.createRange();caret.setStart(input,input.length);caret.collapse(true);const selection=e.stage.root.getSelection?.()??document.getSelection();selection.removeAllRanges();selection.addRange(caret);surface.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:'邻文'}));await e.idle();const typed=s.getSlide(view.chunkId).nodes.get(object.nodeId).text;await s.undo();await e.idle();await e.finishTextEdit();
      return{preview,edit,print,unchanged,cached:[...s.getSlide(view.chunkId).nodes.values()].find(n=>n.attributes['data-office-field']==='slidenum')?.text,typedCorrect:typed===before+'邻文',undoCorrect:s.getSlide(view.chunkId).nodes.get(object.nodeId).text===before&&!s.canUndo,errors};
    })()`);
    expect(result).toEqual({ preview: String(first), edit: String(first), print: String(first), unchanged: true, cached: "999", typedCorrect: true, undoCorrect: true, errors: [] });
  } finally { await close(); }
});

it("MAC-PPT-BULLET keeps the PowerPoint square glyph and authored color without mutating source or history", async () => {
  await fixture("01-rich-text", parts => {
    const key = "ppt/slides/slide1.xml", xml = strFromU8(parts[key]!);
    expect(xml).toContain('<a:buChar char="•"/>');
    parts[key] = strToU8(xml.replace('<a:buChar char="•"/>', '<a:buClr><a:srgbClr val="BA1B20"/></a:buClr><a:buFont typeface="Arial"/><a:buChar char="▪"/>'));
  });
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const before=s.getSlide(s.loadedChunkIds[0]),read=()=>{const marker=[...e.stage.slide.querySelectorAll('.sdk-ppt-marker')].find(node=>node.textContent==='▪');return{glyph:marker?.textContent,font:marker?getComputedStyle(marker).fontFamily:'',color:marker?getComputedStyle(marker).color:''}};
      const preview=read();e.setMode('edit');await e.idle();return{preview,edit:read(),same:before===s.getSlide(before.chunkId)&&!s.canUndo,errors};
    })()`);
    for (const value of [result.preview, result.edit]) { expect(value.glyph).toBe("▪"); expect(value.color).toBe("rgb(186, 27, 32)"); if (process.platform === "darwin") expect(value.font).toContain("Apple Color Emoji"); }
    expect(result.same).toBe(true); expect(result.errors).toEqual([]);
  } finally { await close(); }
});

it("MAC-PPT-TINY keeps subpixel native group text, images and zero-height rules visible while pointer edits retain native units", async () => {
  await fixture("07-images", parts => {
    const key = "ppt/slides/slide1.xml", xml = strFromU8(parts[key]!), pic = xml.match(/<p:pic>[\s\S]*?<\/p:pic>/)![0].replace(/<a:xfrm[^>]*>[\s\S]*?<\/a:xfrm>/, '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2540" cy="762"/></a:xfrm>');
    const text = '<p:sp><p:nvSpPr><p:cNvPr id="901" name="Tiny text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="3175" y="0"/><a:ext cx="4445" cy="762"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr sz="2000"/><a:t>Grouped text</a:t></a:r></a:p></p:txBody></p:sp>';
    const group = '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="900" name="Tiny group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="254000" y="508000"/><a:ext cx="7620000" cy="762000"/><a:chOff x="0" y="0"/><a:chExt cx="7620" cy="762"/></a:xfrm></p:grpSpPr>' + pic + text + '</p:grpSp>';
    const line = '<p:sp><p:nvSpPr><p:cNvPr id="902" name="Flat line"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="254000" y="1651000"/><a:ext cx="7620000" cy="0"/></a:xfrm><a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="6350"><a:solidFill><a:srgbClr val="BA1B20"/></a:solidFill></a:ln></p:spPr></p:sp>';
    parts[key] = strToU8(xml.replace(/<p:sp>[\s\S]*<\/p:spTree>/, group + line + '</p:spTree>'));
  });
  try {
    const setup = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const v=s.getSlide(s.loadedChunkIds[0]),group=v.objects.find(o=>o.kind==='group'),text=v.objects.find(o=>o.kind==='text'),image=v.objects.find(o=>o.kind==='image'),line=v.objects.find(o=>o.kind==='geometry'),g=e.stage.objectElement(group.nodeId),t=e.stage.objectElement(text.nodeId),img=e.stage.objectElement(image.nodeId).querySelector('img');await img.decode();
      const rect=t.getBoundingClientRect(),grect=g.getBoundingClientRect(),a=v.nodes.get(text.nodeId).attributes;window.tiny={id:text.nodeId,attrs:a};e.setMode('edit');e.select([text.nodeId]);await e.idle();
      return{id:text.nodeId,x:Number(a['data-office-x']),y:Number(a['data-office-y']),width:Number(a['data-office-width']),height:Number(a['data-office-height']),imageWidth:img.clientWidth,imageHeight:img.clientHeight,complete:img.complete,textTop:(rect.top-grect.top)/e.stage.scale,textHeight:rect.height/e.stage.scale,groupHeight:grect.height/e.stage.scale,runSize:parseFloat(getComputedStyle(t.querySelector('[data-office-font-role]')).fontSize),lineHeight:e.stage.objectElement(line.nodeId).querySelector('svg').getBoundingClientRect().height/e.stage.scale,point:{x:rect.x+rect.width/2,y:rect.y+rect.height/2},scale:e.stage.scale};
    })()`);
    expect(setup.complete).toBe(true); expect(setup.imageWidth).toBeGreaterThan(200); expect(setup.imageHeight).toBeGreaterThan(50);
    expect(setup.textTop).toBeGreaterThanOrEqual(-1); expect(setup.textHeight).toBeLessThanOrEqual(setup.groupHeight + 1); expect(setup.runSize).toBeCloseTo(80 / 3, 2); expect(setup.lineHeight).toBeGreaterThan(1);
    await browser.page.mouse.move(setup.point.x, setup.point.y); await browser.page.mouse.down(); await browser.page.mouse.move(setup.point.x + 40 * setup.scale, setup.point.y + 20 * setup.scale, { steps: 5 }); await browser.page.mouse.up();
    const moved = await browser.page.evaluate<Record<string, any>>(`(async()=>{await e.idle();const a=s.getSlide(s.loadedChunkIds[0]).nodes.get(tiny.id).attributes;return{x:Number(a['data-office-x']),y:Number(a['data-office-y'])}})()`);
    expect(moved.x).toBeCloseTo(setup.x + .03, 5); expect(moved.y).toBeCloseTo(setup.y + .015, 5);
    const handle = await browser.page.evaluate<Record<string, number>>(`(()=>{const r=e.stage.interactionLayer.querySelector('[data-node-id="'+tiny.id+'"][data-presentation-decoration]')?.querySelector('[data-presentation-handle="se"]')?.getBoundingClientRect()??e.stage.interactionLayer.querySelector('[data-presentation-handle="se"][data-node-id="'+tiny.id+'"]').getBoundingClientRect();return{x:r.x+r.width/2,y:r.y+r.height/2}})()`);
    await browser.page.mouse.move(handle.x!, handle.y!); await browser.page.mouse.down(); await browser.page.mouse.move(handle.x! + 20 * setup.scale, handle.y! + 10 * setup.scale, { steps: 4 }); await browser.page.mouse.up();
    const resized = await browser.page.evaluate<Record<string, any>>(`(async()=>{await e.idle();const a=s.getSlide(s.loadedChunkIds[0]).nodes.get(tiny.id).attributes;return{width:Number(a['data-office-width']),height:Number(a['data-office-height'])}})()`);
    expect(resized.width).toBeCloseTo(setup.width + .015, 5); expect(resized.height).toBeCloseTo(setup.height + .0075, 5);
    await browser.page.evaluate(`(async()=>{await s.undo();await s.undo();await e.idle()})()`);
    expect(await browser.page.evaluate(`s.getSlide(s.loadedChunkIds[0]).nodes.get(tiny.id).attributes`)).toEqual(await browser.page.evaluate(`tiny.attrs`));
    expect(await browser.page.evaluate(`errors`)).toEqual([]);
  } finally { await close(); }
});

it("MAC-PPT-SHOW skips hidden slides unless explicitly started there and restores focus and the editing slide", async () => {
  await fixture("13-multi-slide", () => {});
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const trigger = document.body.appendChild(document.createElement("button"));
      Object.defineProperty(e.element, "requestFullscreen", { value: undefined });
      const at = () => e.getState().activeSlideIndex;
      const key = async key => {
        e.element.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
        await e.idle();
        return at();
      };
      await e.showSlide(1);
      await e.startSlideShow(true, trigger);
      const current = [at(), await key("PageDown"), await key("ArrowRight"), await key(" "), await key("Escape")];
      await e.startSlideShow(false, trigger);
      const beginning = [at(), await key("End"), await key("Home"), await key("Escape")];
      const focus = document.activeElement === trigger;
      const editing = await key("End");
      await e.startSlideShow(true, trigger);
      const hidden = [at(), await key("PageUp"), await key("End"), await key("Escape")];
      await e.startSlideShow(false, trigger);
      const restart = [at(), await key("End"), await key("Escape")];
      trigger.remove();
      return { current, beginning, focus, editing, hidden, restart, history: s.canUndo, errors };
    })()`);
    expect(result).toEqual({ current: [1,1,1,1,1], beginning: [0,1,0,1], focus: true, editing: 2, hidden: [2,1,2,2], restart: [0,1,2], history:false, errors:[] });
  } finally { await close(); }
});

it("MAC-PPT-SHOW-LABEL reports the playable index and name and leaves modified navigation to the host", async () => {
  await fixture("13-multi-slide", () => {});
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      Object.defineProperty(e.element, "requestFullscreen", { value: undefined });
      const status = () => e.element.querySelector('[aria-label="幻灯片放映"] [role="status"]');
      const press = async (key, modifiers = {}) => {
        const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true, ...modifiers });
        e.element.dispatchEvent(event);
        await e.idle();
        return [e.getState().activeSlideIndex, event.defaultPrevented, status()?.textContent ?? null];
      };
      await e.showSlide(2);
      await e.startSlideShow(false);
      const visible = status().getBoundingClientRect().height > 0;
      const states = [
        await press("ArrowRight", { metaKey: true }),
        await press("PageDown", { altKey: true }),
        await press("PageDown"),
        await press("Home", { ctrlKey: true }),
        await press("Escape")
      ];
      await e.startSlideShow(true);
      const hidden = [status().textContent, await press("ArrowLeft"), await press("Escape")];
      return { visible, states, hidden, history:s.canUndo, errors };
    })()`);
    expect(result).toEqual({
      visible: true,
      states: [
        [0, false, "1 / 2 · Slide 1"], [0, false, "1 / 2 · Slide 1"],
        [1, true, "2 / 2 · Slide 2"], [1, false, "2 / 2 · Slide 2"], [2, true, null],
      ],
      hidden: ["3 / 3 · Slide 3", [1, true, "2 / 3 · Slide 2"], [2, true, null]],
      history: false, errors: [],
    });
  } finally { await close(); }
});
