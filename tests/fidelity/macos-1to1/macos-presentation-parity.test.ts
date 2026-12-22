import { readFile } from "node:fs/promises";
import { afterAll, beforeAll, expect, it } from "vitest";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { InMemoryChunkStore } from "@doffi/core";
import { importPptxToChunkedPackage } from "@doffi/office";
import { createPresentationBrowser, presentationFixture } from "../shared/presentation-harness.mjs";

let browser: Awaited<ReturnType<typeof createPresentationBrowser>>;
const strFromU8 = (bytes: Uint8Array): string => new TextDecoder().decode(bytes);
const strToU8 = (text: string): Uint8Array => new TextEncoder().encode(text);
beforeAll(async () => { browser = await createPresentationBrowser(); });
afterAll(async () => { await browser?.close(); });
async function fixture(name: string, change: (parts: Record<string, Uint8Array>) => void, mode: "compatible" | "strict" = "strict"): Promise<void> {
  const parts = Object.fromEntries(readDocumentZip(new Uint8Array(await readFile(new URL("../../../examples/pptx/" + name + ".pptx", import.meta.url)))));
  change(parts);
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt-browser", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importPptxToChunkedPackage(writeOpcZip(new Map(Object.entries(parts))), store, { documentId: "mac-ppt-browser", mode });
  await browser.install(store);
  await browser.page.evaluate(`(async()=>{
    window.errors=[];window.s=doffiPresentation.createPresentationKernelSession({actorId:'mac-ppt',store:testStore,clientOptions:{inlineFallback:true}});await s.open();
    window.e=doffiPresentation.mountPresentationEditor(document.getElementById('host'),s,{mode:'readonly',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();
  })()`);
}
async function close(): Promise<void> { await browser.page.evaluate(`(async()=>{await e.dispose();await s.dispose()})()`); }

it("uses the deck's text-box level, native insets and literal run spacing through editing and print", async () => {
  await fixture("01-rich-text", parts => {
    const deck = "ppt/presentation.xml", slide = "ppt/slides/slide1.xml";
    const defaults = '<p:defaultTextStyle><a:lvl2pPr><a:defRPr sz="1800"><a:ea typeface="Noto Serif CJK SC"/></a:defRPr></a:lvl2pPr></p:defaultTextStyle>';
    parts[deck] = strToU8(strFromU8(parts[deck]!).replace("</p:presentation>", defaults + "</p:presentation>"));
    const body = '<p:txBody><a:bodyPr wrap="none" rIns="0"/><a:lstStyle/><a:p><a:pPr lvl="1"/><a:r><a:t>   文   字</a:t></a:r></a:p></p:txBody>';
    parts[slide] = strToU8(strFromU8(parts[slide]!).replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, body));
  });
  try {
    const result = await browser.page.evaluate<Record<string, any>>(`(async()=>{
      const id = s.getSlide(s.loadedChunkIds[0]).objects.find(o => o.kind === "text").nodeId;
      const read = root => {
        const box = root.querySelector('[data-presentation-text-object="'+id+'"]'), css = getComputedStyle(box);
        const content = box.querySelector("p"), run = content.querySelector('[data-office-script="east-asia"]');
        const spaces = content.querySelector('[data-office-script]').firstChild;
        const range = document.createRange();
        range.setStart(spaces, 0); range.setEnd(spaces, 3);
        return { text: content.textContent, family: getComputedStyle(run).getPropertyValue("--office-font-east-asia"),
          size: getComputedStyle(run).fontSize, whiteSpace: getComputedStyle(spaces.parentElement).whiteSpace,
          width: range.getBoundingClientRect().width, insets: [css.paddingTop, css.paddingRight, css.paddingBottom, css.paddingLeft] };
      };
      const before = read(e.stage.slide);
      e.setMode("edit"); await e.idle(); await e.beginTextEdit(id);
      const editing = read(e.stage.slide); await e.finishTextEdit();
      const print = await doffiPresentation.renderPresentationPrint(s), printed = read(print.pages[0]);
      print.dispose();
      return { before, editing, printed, errors, mutated: s.canUndo };
    })()`);
    expect(result.errors).toEqual([]);
    expect(result.mutated).toBe(false);
    for (const surface of [result.before, result.editing, result.printed]) {
      expect(surface).toMatchObject({ text: "   文   字", family: expect.stringContaining("Noto Serif CJK SC"),
        size: "24px", whiteSpace: "pre", insets: ["4.8px", "0px", "4.8px", "9.6px"] });
      expect(surface.width).toBeGreaterThan(0);
    }
  } finally { await close(); }
});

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
      const undone=s.getSlide(view.chunkId).nodes.get(id).text,printed=await doffiPresentation.renderPresentationPrint(s),print=[...printed.pages[0].querySelectorAll('[data-presentation-text-object="'+id+'"] p')].map(p=>({size:parseFloat(getComputedStyle(p).fontSize),text:p.textContent}));printed.dispose();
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
      const printed=await doffiPresentation.renderPresentationPrint(s),print=printed.pages[0].querySelector('[data-office-field="slidenum"]')?.textContent;printed.dispose();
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
      const rect=t.getBoundingClientRect(),grect=g.getBoundingClientRect(),a=v.nodes.get(text.nodeId).attributes;window.tiny={id:text.nodeId,attrs:a,left:rect.left,top:rect.top};e.setMode('edit');e.select([text.nodeId]);await e.idle();
      return{id:text.nodeId,x:Number(a['data-office-x']),y:Number(a['data-office-y']),width:Number(a['data-office-width']),height:Number(a['data-office-height']),imageWidth:img.clientWidth,imageHeight:img.clientHeight,complete:img.complete,textTop:(rect.top-grect.top)/e.stage.scale,textHeight:rect.height/e.stage.scale,groupHeight:grect.height/e.stage.scale,runSize:parseFloat(getComputedStyle(t.querySelector('[data-office-font-role]')).fontSize),lineHeight:e.stage.objectElement(line.nodeId).querySelector('svg').getBoundingClientRect().height/e.stage.scale,point:{x:rect.x+rect.width/2,y:rect.y+rect.height/2},scale:e.stage.scale};
    })()`);
    expect(setup.complete).toBe(true); expect(setup.imageWidth).toBeGreaterThan(200); expect(setup.imageHeight).toBeGreaterThan(50);
    expect(setup.textTop).toBeGreaterThanOrEqual(-1); expect(setup.textHeight).toBeLessThanOrEqual(setup.groupHeight + 1); expect(setup.runSize).toBeCloseTo(80 / 3, 2); expect(setup.lineHeight).toBeGreaterThan(1);
    await browser.page.mouse.move(setup.point.x, setup.point.y); await browser.page.mouse.down(); await browser.page.mouse.move(setup.point.x + 40 * setup.scale, setup.point.y + 20 * setup.scale, { steps: 5 }); await browser.page.mouse.up();
    const moved = await browser.page.evaluate<Record<string, any>>(`(async()=>{await e.idle();const a=s.getSlide(s.loadedChunkIds[0]).nodes.get(tiny.id).attributes,r=e.stage.objectElement(tiny.id).getBoundingClientRect();return{dx:(r.left-tiny.left)/e.stage.scale,dy:(r.top-tiny.top)/e.stage.scale,x:Number(a['data-office-x']),y:Number(a['data-office-y'])}})()`);
    expect(moved.dx).toBeCloseTo(40, 0); expect(moved.dy).toBeCloseTo(20, 0);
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

it("keeps the clicked table cell as the target for both double-click and Enter", async () => {
  await fixture("08-table-merges", () => {});
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{e.setMode("edit");await e.idle()})()`);
    const cells = page.locator(".doffi-presentation-slide [data-presentation-table-cell]");
    const original = await cells.allTextContents();
    for (const [index, gesture] of [[1, "double-click"], [2, "enter"]] as const) {
      const cell = cells.nth(index);
      if (gesture === "double-click") await cell.dblclick();
      else { await cell.click(); await page.keyboard.press("Enter"); }
      await page.evaluate("e.idle()");
      expect(await cell.getAttribute("contenteditable")).toBe("true");
      await page.keyboard.insertText("编辑");
      await page.evaluate("e.idle()");
      expect(await cell.textContent()).toContain("编辑");
      await page.keyboard.press("Escape");
      await page.evaluate("e.idle()");
      expect(await cell.textContent()).toContain("编辑");
      expect(await cells.nth(0).textContent()).toBe(original[0]);
      await page.evaluate(`(async()=>{await s.undo();await e.idle()})()`);
      expect(await cells.allTextContents()).toEqual(original);
    }
    expect(await page.evaluate("errors")).toEqual([]);
  } finally { await close(); }
});

it("starts a real caret after a generated bullet and keeps the first text edit undoable", async () => {
  await fixture("01-rich-text", parts => {
    const slide = "ppt/slides/slide1.xml";
    const paragraph = '<a:p><a:pPr marL="300000" indent="-300000"><a:buChar char="▪"/></a:pPr><a:r><a:t>条目</a:t></a:r></a:p>';
    parts[slide] = strToU8(strFromU8(parts[slide]!).replace(/<a:p>[\s\S]*<\/a:p>/, paragraph.repeat(2)));
  });
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{e.setMode("edit");await e.idle()})()`);
    const item = page.locator(".doffi-presentation-slide p[data-office-bullet]").first();
    await item.dblclick();
    await page.keyboard.insertText("新增");
    await page.evaluate("e.idle()");
    expect(await item.textContent()).toContain("新增");
    await page.keyboard.press("Escape");
    await page.evaluate("e.idle()");
    const source = "s.getSlide(s.loadedChunkIds[0]).nodes.get(e.selectedNodeIds[0]).text";
    expect(await page.evaluate(source)).toBe("新增条目条目");
    await page.evaluate(`(async()=>{await s.undo();await e.idle()})()`);
    expect(await page.evaluate(source)).toBe("条目条目");
    expect(await item.textContent()).toBe("▪条目");
    expect(await page.evaluate("errors")).toEqual([]);
  } finally { await close(); }
});

it("selects the enclosing group before its member and fixes the opposite corner during Shift resize", async () => {
  await fixture("05-groups", () => {});
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{e.setMode("edit");await e.idle()})()`);
    const group = page.locator('.doffi-presentation-slide [data-presentation-object="group"]').first();
    const member = group.locator('[data-presentation-object="text"]').first();
    await member.click();
    expect(await page.evaluate("e.selectedNodeIds")).toEqual([await group.getAttribute("data-node-id")]);
    const bounds = () => page.evaluate<Record<string, number>>(`e.getState().selectedObjects[0]`);
    const before = await bounds();
    const grip = (await page.locator('[data-presentation-handle="nw"]').boundingBox())!;
    await page.keyboard.down("Shift");
    try {
      await page.mouse.move(grip.x + grip.width / 2, grip.y + grip.height / 2);
      await page.mouse.down();
      await page.mouse.move(grip.x - 40, grip.y - 3, { steps: 4 });
      await page.mouse.up();
    } finally { await page.keyboard.up("Shift"); }
    await page.evaluate("e.idle()");
    const resized = await bounds();
    expect(resized.width!).toBeGreaterThan(before.width!);
    expect(resized.width! / resized.height!).toBeCloseTo(before.width! / before.height!, 5);
    expect(resized.x! + resized.width!).toBeCloseTo(before.x! + before.width!, 5);
    expect(resized.y! + resized.height!).toBeCloseTo(before.y! + before.height!, 5);
    await page.evaluate(`(async()=>{await s.undo();await e.idle()})()`);
    expect(await bounds()).toEqual(before);
    await member.click();
    expect(await page.evaluate("e.selectedNodeIds")).toEqual([await member.getAttribute("data-node-id")]);
    expect(await page.evaluate("errors")).toEqual([]);
  } finally { await close(); }
});

it("retains table dimensions through row insertion, divider drags, rectangular paste and undo", async () => {
  await fixture("01-rich-text", () => {});
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{
      e.setMode("edit");await e.idle();
      window.tableId=await s.insertTable(e.stage.activeChunkId,3,3,{x:40,y:50,width:360,height:180});
      e.select([tableId]); await e.idle();
    })()`);
    const cells = page.locator(".doffi-presentation-slide [data-presentation-table-cell]");
    const rows = page.locator(".doffi-presentation-slide tr");
    const undo = () => page.evaluate(`(async()=>{await s.undo();await e.idle()})()`);
    const resize = async (row: boolean) => {
      const r = (await cells.first().boundingBox())!;
      const x = row ? r.x + r.width / 2 : r.x + r.width - 1, y = row ? r.y + r.height - 1 : r.y + r.height / 2;
      await page.mouse.move(x, y); await page.mouse.down();
      await page.mouse.move(x + (row ? 0 : 16), y + (row ? 16 : 0), { steps: 4 });
      await page.mouse.up(); await page.evaluate("e.idle()");
    };
    const size = () => page.evaluate<number[]>(`[...e.stage.objectElement(tableId).querySelectorAll("tr, col")].map(node=>{
      const rect=node.getBoundingClientRect();return node.tagName==="TR" ? rect.height : rect.width;
    })`);
    const original = await size();
    await resize(false);
    let next = await size();
    expect(next[0]! - original[0]!).toBeCloseTo(16, 0);
    expect(next[1]! - original[1]!).toBeCloseTo(-16, 0);
    await undo(); expect(await size()).toEqual(original);
    await resize(true);
    next = await size();
    expect(next[3]! - original[3]!).toBeCloseTo(16, 0);
    await cells.first().click();
    await page.evaluate(`(async()=>{await e.insertTableRow();await e.idle()})()`);
    expect(await rows.count()).toBe(4);
    expect((await size())[4]!).toBeCloseTo(next[3]!, 0);
    await cells.nth(4).click();
    expect(await page.evaluate("e.getState().activeTableCell.row")).toBe(1);
    await page.evaluate(`(async()=>{await e.deleteTableRow();await e.idle()})()`);
    expect(await size()).toEqual(next);
    const start = (await cells.first().boundingBox())!, end = (await cells.nth(4).boundingBox())!;
    await page.mouse.move(start.x + 12, start.y + 12); await page.mouse.down();
    await page.mouse.move(end.x + 12, end.y + 12, { steps: 5 }); await page.mouse.up();
    expect(await page.locator('[data-presentation-decoration="table-cell"]').count()).toBe(4);
    const clipboard = (action: string, value = "") => page.evaluate(`(async()=>{
      const data=new DataTransfer();data.setData("text/plain",${JSON.stringify(value)});
      e.element.dispatchEvent(new ClipboardEvent("${action}",{clipboardData:data,bubbles:true,cancelable:true}));
      await e.idle();return data.getData("text/plain");
    })()`);
    const text = "甲\t乙\n丙\t丁";
    await clipboard("paste", text);
    expect(await cells.allTextContents()).toEqual(["甲", "乙", "", "丙", "丁", "", "", "", ""]);
    expect(await clipboard("copy")).toBe(text);
    await undo(); expect(await cells.allTextContents()).toEqual(Array(9).fill(""));
    await cells.nth(1).click();
    await cells.nth(5).click({ modifiers: ["Shift"] });
    await clipboard("paste", "同");
    expect(await cells.allTextContents()).toEqual(["", "同", "同", "", "同", "同", "", "", ""]);
    await undo(); expect(await cells.allTextContents()).toEqual(Array(9).fill(""));
    expect(await page.evaluate("errors")).toEqual([]);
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

it.each([false, true])("inherits a rounded placeholder and preserves bottom anchoring, font and paragraph spacing (tight=%s)", async tight => {
  const source = new Map(readDocumentZip(await readFile(new URL("../../../examples/pptx/02-theme-placeholders.pptx", import.meta.url)))), decoder = new TextDecoder(), encoder = new TextEncoder();
  const layoutPart = "ppt/slideLayouts/slideLayout2.xml", slidePart = "ppt/slides/slide1.xml";
  // Give the layout title placeholder a roundRect preset, bottom anchor, and normAutofit; strip explicit prstGeom on the slide placeholder so it inherits roundRect.
  source.set(layoutPart, encoder.encode(decoder.decode(source.get(layoutPart)).replace(/<p:sp>[\s\S]*?<\/p:sp>/, shape => shape
    .replace('cy="1270000"', 'cy="1143000"')
    .replace('<a:prstGeom prst="rect">', '<a:prstGeom prst="roundRect">')
    .replace(/<a:bodyPr[^>]*>[\s\S]*?<\/a:bodyPr>|<a:bodyPr[^>]*\/>/, '<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="b"><a:normAutofit/></a:bodyPr>'))));
  source.set(slidePart, encoder.encode(decoder.decode(source.get(slidePart)).replace(/<p:sp>[\s\S]*?<\/p:sp>/, shape => shape
    .replace(/<a:prstGeom[^>]*>[\s\S]*?<\/a:prstGeom>/, "")
    .replace(/<a:bodyPr[^>]*>[\s\S]*?<\/a:bodyPr>|<a:bodyPr[^>]*\/>/, "<a:bodyPr/>")
    .replace("<a:pPr></a:pPr>", '<a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc><a:spcBef><a:spcPts val="2000"/></a:spcBef><a:spcAft><a:spcPts val="1200"/></a:spcAft></a:pPr>')
    .replaceAll('sz="2400"', 'sz="3600"'))));
if(tight) {
  source.set(layoutPart, encoder.encode(decoder.decode(source.get(layoutPart)).replace('cy="1143000"', 'cy="1016000"')));
  source.set(slidePart, encoder.encode(decoder.decode(source.get(slidePart)).replace('val="150000"', 'val="100000"')
    .replaceAll('sz="3600"', 'sz="5400"').replace('</a:pPr>', '<a:defRPr sz="5400"/></a:pPr>')));
}
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
await importPptxToChunkedPackage(writeOpcZip(source),store, { documentId: "mac-ppt" });
await browser.install(store);
const result=await browser.page.evaluate<Record<string, any>>(`(async ()=>{
 const s=doffiPresentation.createPresentationKernelSession({actorId:'review',store:testStore,clientOptions:{inlineFallback:true}});await s.open();const errors=[];
 const e=doffiPresentation.mountPresentationEditor(document.getElementById('host'),s,{stage:{layout:'document'},mode:'edit',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();
 // Chromium serializes flex-end as flow-end in newer computed styles.
 const reference=document.createElement("div");
 reference.style.cssText="display:flex;flex-direction:column;justify-content:flex-end";
 document.body.append(reference);
 const end=getComputedStyle(reference).justifyContent;reference.remove();
 const read=root=>{const obj=root.querySelector('[data-office-kind="text"]'),p=obj.querySelector('.doffi-presentation-text p'),ss=getComputedStyle(p.querySelector('span')),ps=getComputedStyle(p);return {svg:obj.querySelector("svg>path")?.getAttribute("d"),size:ss.fontSize,leading:ss.lineHeight,marginTop:ps.marginTop,marginBottom:ps.marginBottom,rule:ps.getPropertyValue("--office-line-spacing-rule"),anchor:p.parentElement.style.justifyContent,aligned:getComputedStyle(p.parentElement).justifyContent===end}};
 const before=read(e.stage.slide),print=await doffiPresentation.renderPresentationPrint(s),printed=read(print.pages[0]);print.dispose();await e.dispose();
 await s.dispose();return {errors,before,printed};

  })()`);
  expect(result.errors).toEqual([]);
  for (const shape of [result.before, result.printed]) {
    expect(shape.svg).toMatch(/ A[0-9]/);
    expect(shape).toMatchObject({ size: tight ? "72px" : "48px", leading: "86.4px", rule: "proportional",
      marginTop: "0px", marginBottom: "0px", anchor: "flex-end", aligned: true });
  }
});

it("applies the V1 top/bottom line trim, Latin/CJK fallback and synthetic bold to preview, active input and print", async () => {
  const shapes = [
    // Shape 1: anchor="t" with 150% proportional leading (shifts downward relative to CSS half-leading)
    '<p:sp><p:nvSpPr><p:cNvPr id="101" name="Top150"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="4572000" cy="1143000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr anchor="t" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr><a:lnSpc><a:spcPct val="150000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="2400"><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>一点五倍行距</a:t></a:r></a:p></p:txBody></p:sp>',
    // Shape 2: anchor="b" with 90% proportional leading (shifts upward to cancel negative half-leading overhang)
    '<p:sp><p:nvSpPr><p:cNvPr id="102" name="Bot90"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="1828800"/><a:ext cx="4572000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr anchor="b" tIns="0" bIns="0"/><a:lstStyle/><a:p><a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="3200" b="1"><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>紧行距底对齐</a:t></a:r><a:r><a:rPr sz="3200" b="1"><a:ea typeface="宋体"/></a:rPr><a:t>别名</a:t></a:r></a:p></p:txBody></p:sp>',
    // Shape 3: uninstalled font pure ASCII vs mixed CJK+ASCII runs, plus bold single-weight SimSun vs dual-weight Microsoft YaHei
    '<p:sp><p:nvSpPr><p:cNvPr id="103" name="Fonts"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="2971800"/><a:ext cx="6858000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>' +
      '<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Missing Custom Display 999"/><a:ea typeface="Missing Custom Display 999"/></a:rPr><a:t>2026</a:t></a:r></a:p>' +
      '<a:p><a:r><a:rPr sz="2400"><a:latin typeface="Missing Custom Display 999"/><a:ea typeface="Missing Custom Display 999"/></a:rPr><a:t>中文　2026</a:t></a:r></a:p>' +
      '<a:p><a:r><a:rPr sz="2400" b="1"><a:latin typeface="SimSun"/><a:ea typeface="SimSun"/></a:rPr><a:t>加粗宋体</a:t></a:r><a:r><a:rPr sz="2400" b="1"><a:latin typeface="Microsoft YaHei"/><a:ea typeface="Microsoft YaHei"/></a:rPr><a:t>加粗雅黑</a:t></a:r></a:p>' +
    '</p:txBody></p:sp>',
  ].join("");
  const parts = new Map(readDocumentZip(await readFile(new URL("../../../examples/pptx/01-rich-text.pptx", import.meta.url))));
  const slide = "ppt/slides/slide1.xml";
  parts.set(slide, strToU8(strFromU8(parts.get(slide)!).replace(/<p:sp>[\s\S]*<\/p:sp>/, shapes)));
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mac-ppt", kind: "presentation", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
await importPptxToChunkedPackage(writeOpcZip(parts),store, { documentId: "mac-ppt" });

  await browser.install(store);
  const font = (name: string) => readFile(new URL("../../../apps/playground/src/assets/word-fonts/" + name + "-regular.woff2", import.meta.url), "base64");
  const result = await browser.page.evaluate<Record<string, any>>(`(async () => {
    const serif = ${JSON.stringify(await font("serif"))}, sans = ${JSON.stringify(await font("sans"))};
 const fonts=[["SimSun",['宋体'],'400',serif],["Microsoft YaHei",['微软雅黑'],'400',sans],["Microsoft YaHei",['微软雅黑'],'700',sans],["Calibri",[],'400',sans],["Calibri",[],'700',sans]].map(([family,aliases,weight,data])=>({family,aliases,weight,equivalentAliases:true,load:async()=>Uint8Array.from(atob(data),c=>c.charCodeAt(0)).buffer}));
 const s=doffiPresentation.createPresentationKernelSession({actorId:'review',store:testStore,clientOptions:{inlineFallback:true}});await s.open();const errors=[],results=[];
 for(const layout of ['fit','document']) {
 const e=doffiPresentation.mountPresentationEditor(document.getElementById('host'),s,{stage:{layout,fonts},mode:'edit',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();
 const read=root=>[...root.querySelectorAll('.doffi-presentation-text')].map(x=>({margin:getComputedStyle(x).marginTop,spans:[...x.querySelectorAll('[data-office-script]')].map(n=>[n.textContent,getComputedStyle(n).fontFamily,n.dataset.sdkSyntheticBold??'',getComputedStyle(n).textShadow])}));
 const before=read(e.stage.slide),diagnostics=e.stage.fonts.map(f=>[f.requestedFamily,f.selectedFamily]);
 const id=Array.from(e.stage.slide.querySelectorAll('.doffi-presentation-text')).at(-1).parentElement.dataset.nodeId;
 await e.beginTextEdit(id);const surface=e.stage.objectElement(id).querySelector('[contenteditable=true]'),p=surface.querySelector('p'),input=document.createTextNode("输入");p.append(input);const range=document.createRange();range.setStart(input,input.length);range.collapse(true);const selection=e.stage.root.getSelection?.()??document.getSelection();selection.removeAllRanges();selection.addRange(range);surface.dispatchEvent(new InputEvent('input',{bubbles:true,inputType:'insertText',data:'输入'}));await e.idle();const editing=read(e.stage.slide);await e.finishTextEdit();await s.undo();await e.idle();
 const print=await doffiPresentation.renderPresentationPrint(s,{fonts});results.push({layout,before,diagnostics,editing,print:read(print.pages[0])});print.dispose();await e.dispose();
 }
 await s.dispose();return {errors,results};

  })()`);
  expect(result.errors).toEqual([]);
  expect(result.results.map((r: any) => r.layout)).toEqual(["fit", "document"]);
  for (const r of result.results) {
    expect(r.diagnostics).toContainEqual(["Missing Custom Display 999", "Calibri"]);
    for (const state of [r.before, r.editing, r.print]) {
      expect(parseFloat(state[0].margin)).toBeGreaterThan(0);
      expect(parseFloat(state[1].margin)).toBeLessThan(0);
      expect(state[1].spans.at(-1)).toEqual(["别名", "SimSun, 宋体", "true", expect.stringContaining("rgb")]);
      const spans = state[2].spans;
      expect(spans[0][1]).toContain(state === r.editing ? "Microsoft YaHei" : "Calibri");
      expect(spans.at(-3)[1]).toContain("Microsoft YaHei");
      expect(spans.at(-2)).toEqual(["加粗宋体", "SimSun", "true", expect.stringContaining("rgb")]);
      expect(spans.at(-1)).toEqual(["加粗雅黑", expect.stringContaining("Microsoft YaHei"), "", "none"]);
    }
    expect(r.editing[2].spans.find((span: string[]) => span[0] === "输入")[1]).toContain("Microsoft YaHei");
  }
});

it.each([false, true])("tracks real fullscreen and restores slide 2 on exit (shadow=%s)", async shadow => {
  const { store } = await presentationFixture(3);
  await browser.install(store);
  await browser.page.evaluate(`(async shadow => {
 const outer=document.getElementById('host');
 const mount=outer.appendChild(document.createElement('div'));
 const root=shadow?mount.attachShadow({mode:'open'}):mount;
 const node=root.appendChild(document.createElement("div"));
 node.style.cssText='height:600px;width:1000px';
 window.s=doffiPresentation.createPresentationKernelSession({actorId:'audit',store:testStore,clientOptions:{inlineFallback:true}});await s.open();
 window.errors=[];window.e=doffiPresentation.mountPresentationEditor(node,s,{mode:'edit',thumbnails:false,onError:error=>errors.push(String(error))});await e.ready;await e.idle();await e.showSlide(1);
 const btn=document.body.appendChild(document.createElement('button'));btn.textContent='Start';btn.id='audit';btn.style.cssText='position:fixed;z-index:500;top:0;left:0';btn.onclick=()=>{window.start=e.startSlideShow(false,btn)};

  })(${shadow})`);
  try {
    await browser.page.locator("#audit").click();
    const states = await browser.page.evaluate<Record<string, any>[]>(`(async () => {
      await window.start; await e.idle();
      const view = () => ({ fullscreen: !!document.fullscreenElement, rootMatches: e.element === e.element.getRootNode().fullscreenElement,
        presenting: e.getState().presenting, current: e.getState().activeSlideIndex,
        controls: !!e.element.querySelector('[aria-label="幻灯片放映"]'), errors });
      const state = view(); await e.setPresentationMode(false); return [state, view()];
    })()`);
    expect(states).toEqual([
      { fullscreen: true, rootMatches: true, presenting: true, current: 0, controls: true, errors: [] },
      { fullscreen: false, rootMatches: false, presenting: false, current: 1, controls: false, errors: [] },
    ]);
    expect(await browser.page.evaluate(`(async () => {
      const button = e.element.parentElement.appendChild(document.createElement("button"));
      button.focus();
      await e.setPresentationMode(true, false);
      await e.setPresentationMode(false);
      return e.element.getRootNode().activeElement === button;
    })()`)).toBe(true);
  } finally {
    await browser.page.evaluate(`(async () => {
      if (document.fullscreenElement) await document.exitFullscreen();
      await e.dispose(); await s.dispose(); document.getElementById("host").replaceChildren(); document.getElementById("audit").remove();
    })()`);
  }
});

it("uses native slide 2 chart title, legend and value-axis font sizes in preview and print", async () => {
  await fixture("13-multi-slide", () => {});
  try {
    const states = await browser.page.evaluate<Record<string, any>[]>(`(async () => {
      await e.showSlide(1); await e.idle();
      const read = root => {
        const chart = root.querySelector('[data-presentation-object="chart"]');
        const title = chart.querySelector("[data-sdk-chart-title]");
        const labels = [...chart.querySelectorAll("svg text")];
        return { title: title?.textContent, titleHeight: title?.getBoundingClientRect().height,
          values: labels.map(n => [n.textContent, n.getAttribute("font-size")]), errors };
      };
      const print = await doffiPresentation.renderPresentationPrint(s);
      try { return [read(e.stage.slide), read(print.pages[1])]; } finally { print.dispose(); }
    })()`);
    for (const state of states) {
      expect(state.title).toBe("图表 column"); expect(state.titleHeight).toBeGreaterThan(0);
      const sizes = new Map<string, string>(state.values);
      for (const label of ["交付", "9", "第一季度"]) expect(Number(sizes.get(label))).toBeCloseTo(10, 3);
      expect(state.errors).toEqual([]);
    }
  } finally { await close(); }
});

it("returns focus to the slide on Escape so an immediate undo and redo apply to the just-closed text edit", async () => {
  await fixture("01-rich-text", () => {});
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{e.setMode("edit");await e.idle()})()`);
    const title = page.locator(".doffi-presentation-slide .doffi-presentation-text").first();
    const original = await title.textContent();
    await title.dblclick();
    await page.keyboard.insertText("附加");
    await page.keyboard.press("Escape");
    await page.keyboard.press("Meta+z");
    await page.evaluate("e.idle()");
    expect(await page.evaluate("document.activeElement === e.element")).toBe(true);
    expect(await page.evaluate("e.getState().textEditing")).toBeNull();
    expect(await title.textContent()).toEqual(original);
    await page.keyboard.press("Meta+Shift+z");
    await page.evaluate("e.idle()");
    expect(await title.textContent()).toContain("附加");
    expect(await page.evaluate("errors")).toEqual([]);
  } finally { await close(); }
});

it("edits and removes a new bullet, then selects and resizes a tiny adjacent circle on the first click", async () => {
  await fixture("01-rich-text", parts => {
    const slide = "ppt/slides/slide1.xml";
    const paragraph = '<a:p><a:pPr marL="300000" indent="-300000"><a:buChar char="▪"/></a:pPr><a:r><a:t>项目</a:t></a:r></a:p>';
    const circle = '<p:sp><p:nvSpPr><p:cNvPr id="45" name="Dot"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
      '<a:xfrm><a:off x="9017000" y="1016000"/><a:ext cx="91440" cy="91440"/></a:xfrm>' +
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom></p:spPr></p:sp>';
    parts[slide] = strToU8(strFromU8(parts[slide]!).replace(/<a:p>[\s\S]*<\/a:p>/, paragraph.repeat(2))
      .replace("</p:spTree>", circle + "</p:spTree>"));
  });
  const page = browser.page;
  try {
    await page.evaluate(`(async()=>{e.setMode("edit");await e.idle()})()`);
    const input = page.locator(".doffi-presentation-slide [contenteditable=true]");
    const rows = input.locator("p");
    await page.locator(".doffi-presentation-slide p[data-office-bullet]").first().dblclick();
    await page.evaluate(`(()=>{
      const text=e.stage.slide.querySelector("p [data-office-script]").firstChild;
      (e.stage.root.getSelection?.()??document.getSelection()).collapse(text,text.length);
    })()`);
    await page.keyboard.press("Enter"); await page.evaluate("e.idle()");
    await page.keyboard.insertText("新"); await page.evaluate("e.idle()");
    expect(await rows.allTextContents()).toEqual(["▪项目", "▪新", "▪项目"]);
    await page.keyboard.press("Backspace"); await page.evaluate("e.idle()");
    await page.keyboard.press("Backspace"); await page.evaluate("e.idle()");
    expect(await rows.allTextContents()).toEqual(["▪项目", "▪项目"]);
    const circle = page.locator('.doffi-presentation-slide [data-presentation-object="geometry"]').last();
    await circle.click(); await page.evaluate("e.idle()");
    expect(await input.count()).toBe(0);
    expect(await page.evaluate("e.selectedNodeIds")).toEqual([await circle.getAttribute("data-node-id")]);
    const before = (await circle.boundingBox())!;
    const corner = (await page.locator('[data-presentation-handle="se"]').boundingBox())!;
    await page.keyboard.down("Shift");
    try {
      await page.mouse.move(corner.x + corner.width / 2, corner.y + corner.height / 2);
      await page.mouse.down(); await page.mouse.move(corner.x + 14, corner.y + 20, { steps: 5 }); await page.mouse.up();
    } finally { await page.keyboard.up("Shift"); }
    await page.evaluate("e.idle()");
    const after = (await circle.boundingBox())!;
    expect(after.width).toBeGreaterThan(before.width);
    expect(after.width).toBeCloseTo(after.height, 1);
    await page.keyboard.press("Meta+z"); await page.evaluate("e.idle()");
    expect(await circle.boundingBox()).toEqual(before);
    expect(await page.evaluate("errors")).toEqual([]);
  } finally { await close(); }
});

it("paints solid fills through merged rows and respects transparent overrides of column banding", async () => {
  await fixture("08-table-merges", parts => {
    const slide = "ppt/slides/slide1.xml";
    let index = 0;
    parts[slide] = strToU8(strFromU8(parts[slide]!)
      .replace('bandRow="0"', 'bandCol="1"')
      .replace(/<a:solidFill><a:srgbClr val="FFFFFF"><\/a:srgbClr><\/a:solidFill>/g, () => {
        const position = index++;
        if (position === 7) return "";
        if (position === 4) return "<a:noFill/>";
        return '<a:solidFill><a:srgbClr val="' + (position === 3 ? "24685F" : "403253") + '"/></a:solidFill>';
      }));
  });
  try {
    for (const mode of ["readonly", "edit"]) {
      await browser.page.evaluate(async mode => { await (window as any).e.setMode(mode); await (window as any).e.idle(); }, mode);
      const fills = await browser.page.locator(".doffi-presentation-slide tr").evaluateAll(rows =>
        rows.map(row => [...row.querySelectorAll("td")].map(cell => getComputedStyle(cell).backgroundColor)));
      expect(fills[0]).toEqual(["rgb(64, 50, 83)", "rgb(64, 50, 83)"]);
      expect(fills[1]?.slice(0, 2)).toEqual(["rgb(36, 104, 95)", "rgba(0, 0, 0, 0)"]);
      expect(fills[2]?.[0]).toBe("rgb(231, 239, 250)");
    }
    const colors = await browser.page.evaluate(() => {
      const w = window as any, scene = w.e.stage.scene;
      const canvas = document.createElement("canvas");
      canvas.width = scene.width;
      canvas.height = scene.height;
      w.doffiPresentation.paintPresentationThumbnail(canvas, scene);
      const table = scene.objects.find((o: any) => o.definition.kind === "table").geometry;
      const pixel = (col: number, row: number) => Array.from(canvas.getContext("2d")!.getImageData(
        table.x + (col + .8) * table.width / 3, table.y + (row + .8) * table.height / 3, 1, 1,
      ).data);
      return [pixel(1, 0), pixel(0, 2), pixel(1, 2), pixel(2, 2)];
    });
    expect(colors).toEqual([[64, 50, 83, 255], [36, 104, 95, 255], [231, 239, 250, 255], [64, 50, 83, 255]]);
  } finally { await close(); }
});

it.each([true, false])("uses the same automatic or authored line weight for the series and key (automatic=%s)", async automatic => {
  await fixture("09-charts", parts => {
    const chart = "ppt/charts/chart2.xml";
    const first = parts["ppt/charts/chart1.xml"]!;
    if (automatic) parts[chart] = strToU8(strFromU8(parts[chart]!).replace(/<c:spPr>.*?<\/c:spPr>/s, ""));
    parts["ppt/charts/chart1.xml"] = parts[chart]!;
    parts[chart] = first;
  });
  try {
    const weights = await browser.page.locator(".doffi-presentation-slide [data-sdk-chart-line]").evaluateAll(paths =>
      paths.map(path => {
        const legend = [...path.closest("svg")!.querySelectorAll("line")].find(line => line.getAttribute("stroke") === path.getAttribute("stroke"));
        return [path.getAttribute("stroke-width"), legend?.getAttribute("stroke-width")];
      }));
    const value = automatic ? "2.25" : "2";
    expect(weights).toEqual([[value, value]]);
  } finally { await close(); }
});

it("isolates theme columns from slide paint and sizes axis gutters from the label font in preview and print", async () => {
  const gutters: number[] = [];
  for (const size of [12, 20]) {
    await fixture("09-charts", parts => {
      const slide = "ppt/slides/slide1.xml", chart = "ppt/charts/chart1.xml";
      const background = '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="F1EEDD"/></a:solidFill></p:bgPr></p:bg>';
      parts[slide] = strToU8(strFromU8(parts[slide]!).replace(/<p:bg>.*?<\/p:bg>/s, "").replace("<p:spTree>", background + "<p:spTree>"));
      const text = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + size * 100 + '"/></a:pPr></a:p></c:txPr>';
      parts[chart] = strToU8(strFromU8(parts[chart]!).replace(/<c:spPr>.*?<\/c:spPr>/s, "")
        .replace("<c:numFmt", "<c:majorGridlines/><c:numFmt").replace("<c:externalData", text + "<c:externalData"));
    });
    try {
      const states = await browser.page.evaluate<{ fills: string[]; key: string; grid: string; gap: number }[]>(`(async()=>{
        const read = root => {
          const svg = root.querySelector('[data-sdk-chart="column"]');
          const grid = svg.querySelector('[data-sdk-chart-grid="value"]');
          return {fills: [...svg.querySelectorAll('[data-sdk-chart-point]')].map(bar=>bar.getAttribute('fill')),
            key: svg.querySelector('[data-sdk-chart-legend-entry] rect').getAttribute('fill'), grid: grid.getAttribute('stroke'),
            gap: Number(grid.getAttribute('x1')) - Number(svg.querySelector('[data-sdk-chart-label="value-axis"]').getAttribute('x'))};
        };
        const print = await doffiPresentation.renderPresentationPrint(s);
        try {return [read(e.stage.slide),read(print.pages[0])]} finally {print.dispose()}
      })()`);
      for (const state of states) {
        expect(state.fills).toEqual(Array(3).fill("rgba(68,114,196,1)"));
        expect(state.key).toBe(state.fills[0]);
        expect(state.grid).toBe("rgba(0,0,0,1)");
        expect(state.gap).toBeGreaterThan(size / 2);
      }
      expect(states[0]).toEqual(states[1]);
      gutters.push(states[0]!.gap);
    } finally { await close(); }
  }
  expect(gutters[1]!).toBeGreaterThan(gutters[0]!);
});

it("applies the accent table header separator while retaining authored border widths", async () => {
  await fixture("08-table-merges", parts => {
    const slide = "ppt/slides/slide1.xml";
    parts[slide] = strToU8(strFromU8(parts[slide]!)
      .replace(/<a:tblPr[^>]*\/>/, '<a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>')
      .replace(/<a:lnB>.*?<\/a:lnB>/s, "").replace(/<a:lnB>/g, '<a:lnB w="25400">')
      .replace('marL="0"', 'marL="76200"').replace('lIns="0"', 'lIns="114300"'));
  }, "compatible");
  try {
    const widths = await browser.page.locator(".doffi-presentation-slide tr").first()
      .evaluate(row => [...row.querySelectorAll("td")].map(cell => cell.style.borderBottomWidth));
    expect(widths).toEqual(["3pt", "2pt"]);
    const padding = await browser.page.locator(".doffi-presentation-slide td").first().evaluate(cell =>
      [cell, cell.firstElementChild!].map(node => parseFloat(getComputedStyle(node).paddingLeft)));
    expect(padding).toEqual([8, 0]);
    const positions = await browser.page.evaluate(`(async()=>{
      const read = root => {
        const table = root.querySelector("table"), [title, last] = table.rows[0].cells;
        const half = (cell, key) => parseFloat(getComputedStyle(cell)[key]) / 2;
        const shifts = [...table.rows[1].cells].map(cell => parseFloat(getComputedStyle(cell.firstElementChild).marginTop));
        const scale = table.rows[0].getBoundingClientRect().width / parseFloat(getComputedStyle(table.rows[0]).width);
        const start = (title.firstElementChild.getBoundingClientRect().left - table.parentElement.getBoundingClientRect().left) / scale;
        return {start, shifts, expected: [-half(title, "borderBottomWidth"), -half(title, "borderBottomWidth"), -half(last, "borderBottomWidth")]};
      };
      const print = await doffiPresentation.renderPresentationPrint(s);
      try { return [read(e.stage.slide), read(print.pages[0])] } finally { print.dispose() }
    })()`) as { start: number; shifts: number[]; expected: number[] }[];
    for (const state of positions) {
      expect(state.start).toBeCloseTo(8, 1);
      expect(state.shifts).toEqual(state.expected);
    }
  } finally { await close(); }
});

it("uses the slide theme for automatic thumbnail chart colors and honors explicit series fills", async () => {
  for (const explicit of [false, true]) {
    await fixture("09-charts", parts => {
      const theme = "ppt/theme/theme1.xml", chart = "ppt/charts/chart1.xml";
      parts[theme] = strToU8(strFromU8(parts[theme]!).replace("4472C4", "294E3A"));
      const source = strFromU8(parts[chart]!);
      parts[chart] = strToU8(explicit ? source.replace("4472C4", "B1306A") : source.replace(/<c:spPr>.*?<\/c:spPr>/s, ""));
    });
    try {
      const colors = await browser.page.evaluate(() => {
        const w = window as any, scene = w.e.stage.scene;
        const canvas = document.createElement("canvas");
        canvas.width = scene.width;
        canvas.height = scene.height;
        w.doffiPresentation.paintPresentationThumbnail(canvas, scene);
        const chart = scene.charts.find((c: any) => c.kind === "column");
        const data = scene.dataSets.find((d: any) => d.dataSetId === chart.dataSetId);
        const box = scene.objects.find((o: any) => o.definition.chartId === chart.chartId).geometry;
        const bar = w.doffiPresentation.planPresentationChartThumbnail(chart, data, box.width, box.height).bars[0];
        const pixel = canvas.getContext("2d")!.getImageData(box.x + bar.x + bar.width / 2, box.y + bar.y + bar.height / 2, 1, 1);
        return [Array.from(pixel.data), w.e.stage.slide.querySelector('[data-sdk-chart="column"] [data-sdk-chart-point]').getAttribute("fill")];
      });
      expect(colors).toEqual(explicit ? [[177, 48, 106, 255], "rgba(177,48,106,1)"] : [[41, 78, 58, 255], "rgba(41,78,58,1)"]);
    } finally { await close(); }
  }
});
