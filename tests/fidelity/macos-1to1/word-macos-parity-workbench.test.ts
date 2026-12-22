import { checkMacOfficeChrome } from "./workbench-chrome.js";
import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import { wordProducerDrawingFixture } from "./word-producer-drawing-fixture.js";
import { macosWordDocx, macosWordTypography, wordParagraph, wordRun } from "./word-showcase-fixture.js";
import { createWorkbenchBrowser, reactWorkbenchTestHelpers, workbenchRepository } from "../shared/workbench-harness.js";

/** These cases retain the user assertions from the macOS 2026-11-26/27
 * word-gap-closure / word-parity-1to1 / word-parity-wave2 UI cases. The input is
 * independent native OOXML; every change goes through today's Kernel session. */
async function openMacParityWorkbench(input?: Uint8Array) {
  const bytes = Buffer.from(input ?? await readFile(workbenchRepository + "/examples/docx/01-text-numbering.docx"));
  const h = await createWorkbenchBrowser({ viewport: { width: 1440, height: 1000 }, entry: `
${reactWorkbenchTestHelpers}
import {InMemoryChunkStore,createWordKernelSession} from "@doffi/core";
import {exportChunkedPackageToDocx,importDocxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/docx-chunk-codec.ts")};
import {WordWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};
window.start=async()=>{
 const store=new InMemoryChunkStore({formatVersion:2,documentId:"macos-parity-ui",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
 await importDocxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(bytes.toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"macos-parity-ui"});
 const session=createWordKernelSession({store,actorId:"macos-parity",clientOptions:{inlineFallback:true}});await session.open();
 const fonts=[{family:"Doffi Sans SC",aliases:["Noto Sans CJK SC"],fallbackOnly:true,load:()=>fetch("/fonts/sans-regular.woff2").then(r=>r.arrayBuffer())}];
 const errors=[],adapter=mountReactWorkbench(document.getElementById("host"),WordWorkbench,{session,mode:"edit",fonts,onError:error=>{errors.push(String(error));(window.macErrorStacks??=[]).push(error.stack)}});await adapter.handle.ready;
 window.mac={adapter,session,store,errors,async exportBytes(){
   await session.flush();return Array.from((await exportChunkedPackageToDocx(store)).bytes);
 },async reopen(){
   await session.flush();
   const {bytes}=await exportChunkedPackageToDocx(store);
   const roundtrip=new InMemoryChunkStore({formatVersion:2,documentId:"reopen",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
   await importDocxToChunkedPackage(bytes,roundtrip,{documentId:"reopen"});
   const next=createWordKernelSession({store:roundtrip,actorId:"check",clientOptions:{inlineFallback:true}});
   await next.open();
   try{return await next.readDrawings()}finally{await next.dispose()}
 },select:(from=0,to=0)=>{const e=adapter.handle.editor,chunk=session.getStyles().word.chunks.find(c=>c.sectionIndex===0),view=session.getChunk(chunk.chunkId),node=[...view.nodes.values()].find(n=>n.text!==undefined&&n.text.length>=Math.max(1,to));const point={chunkId:chunk.chunkId,nodeId:node.nodeId,offset:from};e.selection.set(point,{...point,offset:to});e.changedSelection();e.input.restore();return point;}};
 window.mac.select();
};` });
  await h.page.evaluate(async () => { await (window as any).start(); });
  return h;
}

it("macOS parity: gridlines, outline, immersive reading, split and page-fit stay on current source and reach 400%", async () => {
  const h = await openMacParityWorkbench();
  try {
    const before = await h.page.evaluate(() => { const {session}=(window as any).mac;return {styles:JSON.stringify(session.getStyles()),undo:session.canUndo}; });
    const page=h.page;
    await page.getByRole("tab",{name:"视图",exact:true}).click();
    expect(await page.getByLabel("Word 缩放",{exact:true}).getAttribute("max")).toBe("400");
    await page.getByRole("button",{name:"网格线",exact:true}).click();
    await page.waitForFunction(() => !!(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('[data-sdk-gridlines="true"]'));
    await page.getByRole("button",{name:"大纲",exact:true}).click();
    expect(await page.getByRole("region",{name:"大纲编排视图",exact:true}).isVisible()).toBe(true);
    await page.getByRole("button",{name:"关闭大纲视图",exact:true}).click();
    await page.getByRole("button",{name:"沉浸式阅读器",exact:true}).click();
    expect(await page.getByRole("dialog",{name:"沉浸式阅读器",exact:true}).isVisible()).toBe(true);
    expect(await page.getByRole("dialog",{name:"沉浸式阅读器",exact:true}).innerText()).toContain("实施报告");
    await page.getByRole("button",{name:"关闭沉浸式阅读器",exact:true}).click();
    await page.getByRole("button",{name:"拆分",exact:true}).click();
    await page.getByRole("region",{name:"拆分窗口",exact:true}).locator("[data-doffi-word-canvas]").waitFor();
    expect(await page.locator("[data-doffi-word-canvas]").count()).toBe(2);
    await page.getByRole("button",{name:"取消拆分",exact:true}).click();
    expect(await page.locator("[data-doffi-word-canvas]").count()).toBe(1);
    const widthFit=page.getByRole("button",{name:"页宽",exact:true}),singleFit=page.getByRole("button",{name:"单页",exact:true}),multipleFit=page.getByRole("button",{name:"多页",exact:true});
    await widthFit.click();const widthZoom=await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.zoom);expect(await widthFit.getAttribute("aria-pressed")).toBe("true");expect(await singleFit.getAttribute("aria-pressed")).toBe("false");expect(await multipleFit.getAttribute("aria-pressed")).toBe("false");
    await singleFit.click();expect(await singleFit.getAttribute("aria-pressed")).toBe("true");expect(await widthFit.getAttribute("aria-pressed")).toBe("false");
    const single=await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.zoom);
    await page.getByRole("button",{name:"多页",exact:true}).click();
    const multiple=await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.zoom);
    expect(multiple).toBeLessThan(single);expect(single).toBeLessThan(widthZoom);expect(await multipleFit.getAttribute("aria-pressed")).toBe("true");expect(await singleFit.getAttribute("aria-pressed")).toBe("false");
    await page.getByRole("button",{name:"100%",exact:true}).click();
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.zoom === 1);
    expect(await multipleFit.getAttribute("aria-pressed")).toBe("false");
    await page.getByRole("button",{name:"草稿",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.layoutMode==="draft"&&document.querySelector('[data-command-id="view-draft"]')?.getAttribute("aria-pressed")==="true");expect(await page.getByRole("button",{name:"草稿",exact:true}).getAttribute("aria-pressed")).toBe("true");expect(await page.locator(".office-ribbon-panel").getByRole("button",{name:"页面视图",exact:true}).getAttribute("aria-pressed")).toBe("false");await page.locator(".office-ribbon-panel").getByRole("button",{name:"页面视图",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.layoutMode==="pages");
    await page.getByRole("button",{name:"专注",exact:true}).click();const exitFocus=page.getByRole("button",{name:"退出专注模式 (Esc)",exact:true});await exitFocus.waitFor();expect(await page.locator(".wb-ribbon").isVisible()).toBe(false);await page.keyboard.press("Escape");await exitFocus.waitFor({state:"hidden"});expect(await page.locator(".wb-ribbon").isVisible()).toBe(true);
    await page.evaluate(async()=>{const r=(window as any).mac.adapter.handle;await r.editor.setZoom(4);});
    expect(await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.zoom)).toBe(4);
    const after=await page.evaluate(()=>{const {session,errors}=(window as any).mac;return {styles:JSON.stringify(session.getStyles()),undo:session.canUndo,errors};});
    expect(after).toEqual({...before,errors:[]});expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS UI-02/wave 2: sort, text/table conversion, table property tabs, context commands and draw-table mode use current source", async () => {
  const entries=new Map(readDocumentZip(new Uint8Array(await readFile(workbenchRepository+"/examples/docx/01-text-numbering.docx")))),xml=new TextDecoder().decode(entries.get("word/document.xml")!),section=xml.match(/<w:sectPr[\s\S]*?<\/w:sectPr>/)![0];
  const body=["香蕉,30","苹果,10","樱桃,20"].map(text=>'<w:p><w:r><w:t>'+text+'</w:t></w:r></w:p>').join("");
  entries.set("word/document.xml",new TextEncoder().encode(xml.replace(/<w:body>[\s\S]*<\/w:body>/,"<w:body>"+body+section+"</w:body>")));
  const h=await openMacParityWorkbench(writeOpcZip(entries)),page=h.page;
  try {
    await page.getByRole("button",{name:"排序",exact:true}).click();const sort=page.getByRole("dialog",{name:"排序",exact:true});await sort.getByRole("button",{name:"确定",exact:true}).click();await sort.waitFor({state:"hidden"});
    await page.waitForFunction(()=>{const e=(window as any).mac.adapter.handle.editor;return e.canvas.stage.querySelector(".doffi-word-body p")?.textContent.includes("苹果,10");});
    await page.evaluate(()=>{const e=(window as any).mac.adapter.handle.editor,s=e.session,descriptor=s.getStyles().word.chunks[0],nodes=[...s.getChunk(descriptor.chunkId).nodes.values()].filter((node:any)=>node.text!==undefined);e.selection.set({chunkId:descriptor.chunkId,nodeId:(nodes[0] as any).nodeId,offset:0},{chunkId:descriptor.chunkId,nodeId:(nodes[2] as any).nodeId,offset:(nodes[2] as any).text.length});e.changedSelection();});
    await page.getByRole("tab",{name:"插入",exact:true}).click();await page.getByRole("button",{name:"表格",exact:true}).click();await page.getByRole("menuitem",{name:"将文字转换成表格…",exact:true}).click();const convert=page.getByRole("dialog",{name:"将文字转换成表格",exact:true});await convert.getByRole("button",{name:"确定",exact:true}).click();await convert.waitFor({state:"hidden"});
    await page.locator(".doffi-word-body table td").first().click();expect(await page.locator(".doffi-word-body table tr").count()).toBe(3);
    await page.getByRole("tab",{name:"表格设计",exact:true}).waitFor();await page.getByRole("tab",{name:"表格布局",exact:true}).click();
    await page.getByRole("button",{name:"绘制表格",exact:true}).click();expect(await page.getByRole("button",{name:"绘制表格",exact:true}).getAttribute("aria-pressed")).toBe("true");
    // A table cell is not focusable. Locator.press on it blurs the editor and sends Escape to document.body.
    expect(await page.locator(".doffi-word-stage").evaluate(stage => stage.matches(":focus"))).toBe(true);
    await page.keyboard.press("Escape");
    expect(await page.getByRole("button",{name:"绘制表格",exact:true}).getAttribute("aria-pressed")).toBe("false");
    await page.getByRole("button",{name:"属性",exact:true}).click();const properties=page.getByRole("dialog",{name:"表格属性",exact:true});await properties.getByRole("tab",{name:"单元格",exact:true}).click();expect(await properties.getByLabel("单元格垂直对齐",{exact:true}).isVisible()).toBe(true);expect(await properties.getByLabel("表格布局算法",{exact:true}).isVisible()).toBe(false);await properties.getByLabel("单元格垂直对齐",{exact:true}).selectOption("middle");await properties.getByRole("button",{name:"确定",exact:true}).click();await properties.waitFor({state:"hidden"});
    await page.locator(".doffi-word-body table td").first().click({button:"right"});const menu=page.getByRole("menu",{name:"Word 上下文菜单",exact:true});
    for(const name of ["拆分表格","插入公式…","表格转换成文本…","表格属性…"])expect(await menu.getByRole("menuitem",{name,exact:true}).isEnabled()).toBe(true);
    await menu.getByRole("menuitem",{name:"在下方插入行",exact:true}).click();
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-body table tr").length===4);
    await page.getByRole("tab",{name:"表格布局",exact:true}).click();await page.getByRole("button",{name:"转换为文本",exact:true}).click();const text=page.getByRole("dialog",{name:"表格转换成文本",exact:true});await text.getByRole("button",{name:"确定",exact:true}).click();await text.waitFor({state:"hidden"});
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-body table").length===0);expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS parity: dedicated page borders, symbols, track changes and reversible protection use current Kernel commands", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"设计",exact:true}).click();
    await page.getByRole("button",{name:"页面边框",exact:true}).click();
    const border=page.getByRole("dialog",{name:"页面边框",exact:true});await border.waitFor();
    await border.getByLabel("页面边框设置",{exact:true}).selectOption("box");
    await border.getByLabel("页面边框样式",{exact:true}).selectOption("stars");
    await border.getByLabel("页面边框宽度 (pt)",{exact:true}).fill("18");
    await border.getByRole("button",{name:"确定",exact:true}).click();await border.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>(window as any).mac.session.getStyles().word.metadata.sections[0].pageBorders.top)).toMatchObject({style:"stars",width:18});
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    await page.getByRole("button",{name:"高级符号",exact:true}).click();
    const symbol=page.getByRole("dialog",{name:"符号",exact:true});await symbol.getByRole("button",{name:"符号 ★",exact:true}).click();await symbol.getByRole("button",{name:"插入",exact:true}).click();await symbol.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>{const e=(window as any).mac.adapter.handle.editor;return e.canvas.stage.textContent;})).toContain("★");
    await page.getByRole("tab",{name:"审阅",exact:true}).click();
    await page.getByRole("button",{name:"修订",exact:true}).click();
    await page.waitForFunction(() => (window as any).mac.session.getStyles().word.metadata.word.trackChanges === true);
    await expect.poll(()=>page.getByRole("button",{name:"修订",exact:true}).getAttribute("aria-pressed")).toBe("true");
    await page.getByRole("button",{name:"保护",exact:true}).click();
    const protection=page.getByRole("dialog",{name:"限制编辑 / 文档保护",exact:true});await protection.getByLabel("编辑限制",{exact:true}).selectOption("readOnly");await protection.getByLabel("启动强制保护",{exact:true}).check();await protection.getByRole("button",{name:"确定",exact:true}).click();await protection.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>(window as any).mac.adapter.handle.editor.editable)).toBe(false);
    await page.getByRole("button",{name:"保护",exact:true}).click();
    await protection.getByLabel("编辑限制",{exact:true}).selectOption("none");await protection.getByRole("button",{name:"确定",exact:true}).click();await protection.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>(window as any).mac.adapter.handle.editor.editable)).toBe(true);
    await page.getByRole("button",{name:"保护",exact:true}).click();await protection.getByLabel("编辑限制",{exact:true}).selectOption("comments");await protection.getByLabel("启动强制保护",{exact:true}).check();await protection.getByRole("button",{name:"确定",exact:true}).click();await protection.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>{const e=(window as any).mac.adapter.handle.editor;return {editable:e.editable,canComment:e.canComment};})).toEqual({editable:false,canComment:true});await page.evaluate(()=>(window as any).mac.select(0,4));const protectedText=await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>[...s.getChunk(id).nodes.values()].filter((node:any)=>node.text!==undefined).map((node:any)=>node.text));});
    await page.getByRole("button",{name:"新建批注",exact:true}).click();const thread=page.getByRole("complementary",{name:"批注线程",exact:true});await thread.getByLabel("批注内容或回复",{exact:true}).fill("保护文档允许的批注");await thread.getByRole("button",{name:"发送",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().some((annotation:any)=>annotation.body==="保护文档允许的批注"));await page.getByRole("button",{name:"下一条批注",exact:true}).click();await page.locator(".office-ribbon-panel").getByRole("button",{name:"解决",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().some((annotation:any)=>annotation.status==="resolved"));await thread.getByRole("button",{name:"关闭",exact:true}).click();
    expect(await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>[...s.getChunk(id).nodes.values()].filter((node:any)=>node.text!==undefined).map((node:any)=>node.text));})).toEqual(protectedText);
    await page.getByRole("button",{name:"保护",exact:true}).click();await protection.getByLabel("编辑限制",{exact:true}).selectOption("none");await protection.getByRole("button",{name:"确定",exact:true}).click();await protection.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS parity: academic sources and template dialogs persist through the current source without old Session access", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"引用",exact:true}).click();await page.getByRole("button",{name:"引文",exact:true}).click();
    const sources=page.getByRole("dialog",{name:"管理源（引文管理器）",exact:true});await sources.getByLabel("引文标记",{exact:true}).fill("Lin2026");await sources.getByLabel("文献标题",{exact:true}).fill("现代办公软件架构");await sources.getByLabel("作者",{exact:true}).fill("林");await sources.getByLabel("年份",{exact:true}).fill("2026");await sources.getByRole("button",{name:"保存引文源",exact:true}).click();await sources.getByLabel("书目样式",{exact:true}).selectOption("GB7714");await sources.getByRole("button",{name:"应用到文档",exact:true}).click();await sources.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>(window as any).mac.session.getStyles().word.metadata.word.bibliography)).toMatchObject({style:"GB7714",sources:[{tag:"Lin2026",title:"现代办公软件架构"}]});
    await page.getByRole("button",{name:"插入引文",exact:true}).click();const citation=page.getByRole("dialog",{name:"插入引文",exact:true});await citation.getByRole("button",{name:"插入",exact:true}).click();await citation.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>s.getChunk(id).records.filter((record:any)=>record.field==="fields").map((record:any)=>record.value.instruction));})).toContain("CITATION Lin2026");
    await page.getByRole("tab",{name:"设计",exact:true}).click();await page.getByRole("button",{name:"文档模板",exact:true}).click();const template=page.getByRole("dialog",{name:"文档模板和加载项",exact:true});await template.getByLabel("模板名称",{exact:true}).fill("Corporate.dotx");await template.getByLabel("模板地址",{exact:true}).fill("Corporate.dotx");await template.getByRole("button",{name:"将当前主题与页面设为默认模板",exact:true}).click();await template.getByRole("button",{name:"确定",exact:true}).click();await template.waitFor({state:"hidden"});
    const result=await page.evaluate(()=>{const m=(window as any).mac;return {template:m.session.getStyles().word.metadata.word.template,preference:JSON.parse(localStorage.getItem("doffi.word.defaultTemplate.v3")!),errors:m.errors};});
    expect(result.template).toMatchObject({name:"Corporate.dotx",target:"Corporate.dotx"});expect(result.preference.pageSetup.width).toBeGreaterThan(0);expect(result.preference).not.toHaveProperty("text");expect(result.errors).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS wave 2: cover insert/remove/undo, Quick Parts, WordArt and enabled style sets use current typed transactions", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"插入",exact:true}).click();await page.getByRole("button",{name:"封面",exact:true}).click();
    const cover=page.getByRole("dialog",{name:"内置封面页库",exact:true});await cover.getByLabel("封面文档标题",{exact:true}).fill("2026 年度技术报告");await cover.getByLabel("封面作者",{exact:true}).fill("林作者");await cover.getByLabel("封面日期",{exact:true}).fill("2026年12月12日");await cover.getByRole("button",{name:"插入封面",exact:true}).click();await cover.waitFor({state:"hidden"});
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("2026 年度技术报告"));
    expect(await page.evaluate(()=>{const m=(window as any).mac.session.getStyles().word.metadata;return {title:m.title,creator:m.word.properties.creator};})).toEqual({title:"2026 年度技术报告",creator:"林作者"});expect(await page.locator(".doffi-word-body").allTextContents()).toEqual(expect.arrayContaining([expect.stringContaining("2026年12月12日")]));
    await page.getByRole("button",{name:"封面",exact:true}).click();expect(await cover.getByLabel("封面文档标题",{exact:true}).inputValue()).toBe("2026 年度技术报告");expect(await cover.getByLabel("封面作者",{exact:true}).inputValue()).toBe("林作者");await cover.getByRole("button",{name:"删除当前封面",exact:true}).click();await cover.waitFor({state:"hidden"});
    await page.waitForFunction(()=>!(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("2026 年度技术报告"));
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("2026 年度技术报告"));
    await page.evaluate(()=>(window as any).mac.select());
    await page.getByRole("button",{name:"文档部件",exact:true}).click();const parts=page.getByRole("dialog",{name:"文档部件与自动图文集",exact:true});await parts.getByRole("button",{name:"插入所选部件",exact:true}).click();await parts.waitFor({state:"hidden"});
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("敬礼"));
    await page.evaluate(()=>(window as any).mac.select());await page.getByRole("button",{name:"文档部件",exact:true}).click();await parts.getByRole("button",{name:"标题",exact:true}).click();await parts.waitFor({state:"hidden"});expect(await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>s.getChunk(id).records.filter((record:any)=>record.field==="fields").map((record:any)=>record.value.instruction.trim()));})).toContain("TITLE");
    await page.evaluate(()=>(window as any).mac.select());
    await page.getByRole("button",{name:"艺术字",exact:true}).click();const art=page.getByRole("dialog",{name:"插入艺术字 (WordArt)",exact:true});await art.getByLabel("艺术字文本",{exact:true}).fill("全新艺术字");await art.getByRole("button",{name:"确定",exact:true}).click();await art.waitFor({state:"hidden"});
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("全新艺术字"));await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>!(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("全新艺术字"));await page.getByRole("button",{name:"重做",exact:true}).first().click();await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent.includes("全新艺术字"));
    await page.getByRole("tab",{name:"设计",exact:true}).click();expect(await page.getByRole("button",{name:"正式",exact:true}).isEnabled()).toBe(true);await page.getByRole("button",{name:"正式",exact:true}).click();
    await page.waitForFunction(()=>{const s=(window as any).mac.session;return s.getStyles().word.metadata.word.styles.some((style:any)=>style.styleId==="Normal"&&style.name==="正文");});
    expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS parity: header editing and double-click context stay in the current page and return to the body", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"插入",exact:true}).click();await page.getByRole("button",{name:"页眉",exact:true}).click();
    await page.getByRole("tab",{name:"页眉和页脚",exact:true}).waitFor();
    await page.keyboard.type("当前页眉文字");
    await page.waitForFunction(()=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.sdk-page-story[data-office-story="header"]')?.textContent.includes("当前页眉文字"));
    await page.getByRole("button",{name:"关闭页眉和页脚",exact:true}).click();
    await page.getByRole("tab",{name:"页眉和页脚",exact:true}).waitFor({state:"hidden"});expect(await page.getByRole("tab",{name:"页眉和页脚",exact:true}).count()).toBe(0);
    await page.locator('.sdk-page-story[data-office-story="header"]').first().dblclick({force:true});
    await page.getByRole("tab",{name:"页眉和页脚",exact:true}).waitFor();
    await page.keyboard.press("Escape");
    await page.getByRole("tab",{name:"页眉和页脚",exact:true}).waitFor({state:"hidden"});expect(await page.getByRole("tab",{name:"页眉和页脚",exact:true}).count()).toBe(0);
    expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS UI-02: selection pane renames, hides, reveals and reorders live Kernel drawing objects", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    for(const [preset,text]of [["rect","矩形甲"],["ellipse","椭圆乙"]]){
      await page.getByRole("tab",{name:"插入",exact:true}).click();
      await page.getByRole("button",{name:"形状",exact:true}).click();const gallery=page.getByRole("dialog",{name:"插入形状",exact:true});expect(await gallery.getByRole("group",{name:"形状库",exact:true}).getByRole("button").count()).toBe(16);await gallery.getByRole("button",{name:preset!,exact:true}).click();await gallery.getByLabel("形状文字",{exact:true}).fill(text!);await gallery.getByRole("button",{name:"确定",exact:true}).click();await gallery.waitFor({state:"hidden"});
    }
    await page.getByRole("tab",{name:"布局",exact:true}).click();await page.getByRole("button",{name:"选择窗格",exact:true}).click();const pane=page.getByRole("region",{name:"选择窗格",exact:true});expect(await pane.getByRole("option").count()).toBe(2);
    await pane.getByRole("option").first().click();await pane.getByRole("button",{name:"重命名",exact:true}).click();await pane.getByLabel("对象名称",{exact:true}).fill("顶部徽标");await pane.getByLabel("对象名称",{exact:true}).press("Enter");
    await page.waitForFunction(()=>(window as any).mac.session.getDrawings().some((drawing:any)=>drawing.name==="顶部徽标"));
    await pane.getByRole("button",{name:"隐藏 顶部徽标",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getDrawings().some((drawing:any)=>drawing.name==="顶部徽标"&&drawing.layout.hidden));
    expect(await pane.getByRole("option").count()).toBe(2);await page.waitForFunction(()=>document.querySelector('[aria-label="选择窗格"] [role="option"]')?.textContent?.includes("顶部徽标（已隐藏）"));expect(await pane.getByRole("option").first().innerText()).toContain("顶部徽标（已隐藏）");
    await pane.getByRole("button",{name:"全部显示",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getDrawings().every((drawing:any)=>!drawing.layout.hidden));
    await pane.getByRole("button",{name:"下移一层",exact:true}).click();await page.waitForFunction(()=>{const r=(window as any).mac.adapter.handle;return [...r.editor.session.getDrawings()].sort((a:any,b:any)=>(b.layout.zOrder??0)-(a.layout.zOrder??0))[1]?.name==="顶部徽标";});
    await page.waitForFunction(()=>document.querySelectorAll('[aria-label="选择窗格"] [role="option"]')[1]?.textContent?.includes("顶部徽标"));expect(await pane.getByRole("option").nth(1).innerText()).toContain("顶部徽标");expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS floating-text parity: pointer movement/resize commits once, cancel preserves source, and text-story input never moves the object", async () => {
  const h=await openMacParityWorkbench(wordProducerDrawingFixture({scale:90})),page=h.page;
  try {
    await page.evaluate(async()=>{const e=(window as any).mac.adapter.handle.editor;await e.canvas.measureAll();await e.idle();});
    const original=await page.evaluate(()=>{const m=(window as any).mac,s=m.session,d=s.getDrawings()[0],stage=m.adapter.handle.editor.canvas.stage,front=stage.querySelector('.doffi-word-front [data-sdk-word-object="'+d.nodeId+'"]');return {id:d.nodeId,geometry:d.geometry,layout:d.layout,moveX:(d.layout.alignH?Number(front.dataset.sdkWordPositionX):d.geometry.x)+3,moveY:(d.layout.alignV?Number(front.dataset.sdkWordPositionY):d.geometry.y)+15};});
    const frame=page.locator('.doffi-word-front [data-sdk-word-object="'+original.id+'"]').first();await frame.waitFor();await frame.click();await page.getByRole("tab",{name:"形状格式",exact:true}).waitFor();
    const box=(await frame.boundingBox())!;await page.mouse.move(box.x+8,box.y+8);await page.mouse.down();await page.mouse.move(box.x+12,box.y+28,{steps:4});await page.mouse.up();
    await page.waitForFunction(({id,x,y})=>{const d=(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id);return Math.abs(d.geometry.x-x)<.01&&Math.abs(d.geometry.y-y)<.01;},{id:original.id,x:original.moveX,y:original.moveY});await page.evaluate(async()=>{await (window as any).mac.adapter.handle.editor.idle();});await frame.waitFor({state:"visible"});const movedBox=(await frame.boundingBox())!;expect(movedBox.x-box.x).toBeCloseTo(4,1);expect(movedBox.y-box.y).toBeCloseTo(20,1);expect(await page.evaluate((id)=>(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id).layout.alignH,original.id)).toBeUndefined();
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(({id,x,y})=>{const d=(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id);return d.geometry.x===x&&d.geometry.y===y;},{id:original.id,x:original.geometry.x,y:original.geometry.y});
    const restored=await page.evaluate((id)=>{const s=(window as any).mac.session;return s.getDrawings().find((value:any)=>value.nodeId===id).geometry;},original.id);expect(restored).toEqual(original.geometry);expect(await page.evaluate((id)=>(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id).layout,original.id)).toEqual(original.layout);
    await frame.click();const resize=page.getByRole("button",{name:"缩放对象 se",exact:true}),handle=(await resize.boundingBox())!;await page.mouse.move(handle.x+handle.width/2,handle.y+handle.height/2);await page.mouse.down();await page.mouse.move(handle.x+handle.width/2+20,handle.y+handle.height/2+24,{steps:4});await page.mouse.up();
    await page.waitForFunction(({id,width,height})=>{const d=(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id);return Math.abs(d.geometry.width-width)<.01&&Math.abs(d.geometry.height-height)<.01;},{id:original.id,width:original.geometry.width+15,height:original.geometry.height+18});
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(({id,width})=>(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id).geometry.width===width,{id:original.id,width:original.geometry.width});
    await frame.click();const beforeCancel=await page.evaluate((id)=>JSON.stringify((window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id)),original.id),cancelBox=(await frame.boundingBox())!;await page.mouse.move(cancelBox.x+8,cancelBox.y+8);await page.mouse.down();await page.mouse.move(cancelBox.x+28,cancelBox.y+18,{steps:2});await page.keyboard.press("Escape");await page.mouse.up();expect(await page.evaluate((id)=>JSON.stringify((window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id)),original.id)).toBe(beforeCancel);
    const textRoot=frame.locator(".sdk-word-drawing-text"),paperY=(await page.locator(".doffi-word-page").first().boundingBox())!.y,objectY=(await frame.boundingBox())!.y;
    expect(await page.getByRole("dialog",{name:"对象布局",exact:true}).count()).toBe(0);await textRoot.evaluate(root=>Object.defineProperty(root.ownerDocument,"caretRangeFromPoint",{value:undefined,configurable:true}));await textRoot.dblclick({force:true});await page.evaluate(async()=>{const e=(window as any).mac.adapter.handle.editor;await e.idle();await new Promise(requestAnimationFrame);});await frame.waitFor({state:"visible"});expect((await frame.boundingBox())!.y).toBeCloseTo(objectY,1);expect((await page.locator(".doffi-word-page").first().boundingBox())!.y).toBe(paperY);await page.keyboard.press("ArrowLeft");
    expect(await page.evaluate((id)=>(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id).geometry,original.id)).toEqual(original.geometry);
    const points=await textRoot.evaluate(root=>{const document=root.ownerDocument,walker=document.createTreeWalker(root,NodeFilter.SHOW_TEXT),points:{x:number;y:number;prefix:string}[]=[];let prefix="";for(let text=walker.nextNode();text&&points.length<3;text=walker.nextNode()){if(!text.textContent||text.parentElement?.classList.contains("sdk-word-kinsoku-boundary"))continue;for(let offset=0;offset<text.textContent.length&&points.length<3;offset++){const character=text.textContent[offset]!;if(!/[\p{Script=Han}]/u.test(character))continue;prefix+=character;const range=document.createRange();range.setStart(text,offset);range.setEnd(text,offset+1);const box=range.getBoundingClientRect();points.push({x:box.right-1,y:(box.top+box.bottom)/2,prefix});}}return points;});expect(points.map(point=>point.prefix)).toEqual(["合","合成","合成文"]);
    for(const point of points){await page.mouse.click(point.x,point.y);expect(await textRoot.evaluate(root=>{const document=root.ownerDocument,scope=root.getRootNode() as ShadowRoot & {getSelection?():Selection|null},selection=scope.getSelection?.()??document.getSelection()!,prefix=document.createRange();prefix.selectNodeContents(root);prefix.setEnd(selection!.focusNode!,selection!.focusOffset);return {collapsed:selection!.isCollapsed,prefix:prefix.toString().replace(/[\u2060\u200b]/g,"")};})).toEqual({collapsed:true,prefix:point.prefix});}
    await page.evaluate(()=>{const m=(window as any).mac;m.staleVersion=m.session.getVersionVector();});await page.mouse.click(points[0]!.x,points[0]!.y);await page.keyboard.insertText("点");await page.evaluate(async()=>{await (window as any).mac.adapter.handle.editor.idle();});expect(await page.evaluate(()=>{const m=(window as any).mac,e=m.adapter.handle.editor,p=e.selection.range?.focus;return {source:p&&m.session.getChunk(p.chunkId).nodes.get(p.nodeId)?.text,undo:m.session.canUndo,errors:m.errors};})).toMatchObject({source:expect.stringContaining("合点"),undo:true});await page.waitForFunction((id)=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.doffi-word-front [data-sdk-word-object="'+id+'"] .sdk-word-drawing-text')?.textContent?.includes("合点"),original.id);await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction((id)=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.doffi-word-front [data-sdk-word-object="'+id+'"] .sdk-word-drawing-text')?.textContent?.includes("合成文本框"),original.id);
    await textRoot.press("Control+a");await page.evaluate(async()=>{await (window as any).mac.adapter.handle.editor.idle();});expect(await page.evaluate(async()=>{const e=(window as any).mac.adapter.handle.editor;return {text:await e.selection.text(),clipboard:e.selection.clipboardText()};})).toEqual({text:"合成文本框 Synthetic text",clipboard:"合成文本框 Synthetic text"});await textRoot.press("Control+b");await page.evaluate(async()=>{await (window as any).mac.adapter.handle.editor.idle();});await page.waitForFunction(()=>{const m=(window as any).mac,p=m.adapter.handle.editor.selection.range.focus;return m.session.getChunk(p.chunkId).nodes.get(p.nodeId).runs.some((run:any)=>run.marks.bold===true);});await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>{const m=(window as any).mac,p=m.adapter.handle.editor.selection.range.focus;return !m.session.getChunk(p.chunkId).nodes.get(p.nodeId).runs.some((run:any)=>run.marks.bold===true);});
    await textRoot.evaluate(root=>{root.focus({preventScroll:true});const document=root.ownerDocument,range=document.createRange(),scope=root.getRootNode() as ShadowRoot&{getSelection?():Selection|null},selection=scope.getSelection?.()??document.getSelection()!;range.selectNodeContents(root.querySelector("p")!);range.collapse(false);selection!.removeAllRanges();selection!.addRange(range);document.dispatchEvent(new Event("selectionchange"));});await page.keyboard.insertText("原位EDIT😀");await page.waitForFunction((id)=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.doffi-word-front [data-sdk-word-object="'+id+'"] .sdk-word-drawing-text')?.textContent?.includes("原位EDIT😀"),original.id);expect(await page.evaluate(async()=>{const m=(window as any).mac,e=m.adapter.handle.editor,p=e.selection.range.focus,before=m.session.getChunk(p.chunkId).nodes.get(p.nodeId).text;let code="committed";try{await m.session.insertText(p,p.offset,"STALE",{expectedVersionVector:m.staleVersion});}catch(error){code=(error as {code:string}).code;}return {code,same:m.session.getChunk(p.chunkId).nodes.get(p.nodeId).text===before};})).toEqual({code:"RevisionConflict",same:true});
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction((id)=>!(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.doffi-word-front [data-sdk-word-object="'+id+'"] .sdk-word-drawing-text')?.textContent?.includes("原位EDIT😀"),original.id);await page.getByRole("button",{name:"重做",exact:true}).first().click();await page.waitForFunction((id)=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('.doffi-word-front [data-sdk-word-object="'+id+'"] .sdk-word-drawing-text')?.textContent?.includes("原位EDIT😀"),original.id);const beforeEscape=(await frame.boundingBox())!.y;await textRoot.press("Escape");await page.evaluate(async()=>{const e=(window as any).mac.adapter.handle.editor;await e.idle();await new Promise(requestAnimationFrame);});await frame.waitFor({state:"visible"});expect((await frame.boundingBox())!.y).toBeCloseTo(beforeEscape,1);expect(await frame.locator(".sdk-word-run-width .sdk-word-run-width").count()).toBe(0);expect(await page.getByRole("dialog",{name:"对象布局",exact:true}).count()).toBe(0);
    expect(await page.evaluate((id)=>(window as any).mac.session.getDrawings().find((value:any)=>value.nodeId===id).geometry,original.id)).toEqual(original.geometry);expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS review tools: paste choices, automatic date field, blank page and comment navigation/resolve/delete use current transactions", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("button",{name:"粘贴选项",exact:true}).click();
    for(const label of["保留源格式","合并格式","仅保留文本"])expect(await page.getByRole("menuitem",{name:label,exact:true}).isVisible()).toBe(true);
    await page.keyboard.press("Escape");await page.getByRole("tab",{name:"插入",exact:true}).click();await page.getByRole("button",{name:"日期和时间",exact:true}).click();const date=page.getByRole("dialog",{name:"日期和时间",exact:true});await date.getByLabel("自动更新",{exact:true}).check();await date.getByRole("button",{name:"确定",exact:true}).click();await date.waitFor({state:"hidden"});
    expect(await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>s.getChunk(id).records.filter((record:any)=>record.field==="fields").map((record:any)=>record.value.instruction)).filter((value:string)=>/^\s*DATE\s/.test(value)).length;})).toBe(1);
    await page.getByRole("button",{name:"空白页",exact:true}).click();
    await page.waitForFunction(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>[...s.getChunk(id).nodes.values()]).flatMap((node:any)=>node.runs??[]).filter((run:any)=>run.embed?.source.attributes["data-word-break"]==="page").length===2;});
    await page.evaluate(async()=>{const m=(window as any).mac,e=m.adapter.handle.editor,s=m.session,descriptor=s.getStyles().word.chunks.find((chunk:any)=>chunk.sectionIndex!==undefined),nodes=[...s.getChunk(descriptor.chunkId).nodes.values()].filter((node:any)=>node.text?.length>=4);for(let index=0;index<2;index++){const node=nodes[index] as any,anchor=await s.createTextAnchor({chunkId:descriptor.chunkId,nodeId:node.nodeId},0,2);await s.addAnnotation(anchor,index?"第二条批注内容":"第一条批注内容");}await e.idle();});
    await page.getByRole("tab",{name:"审阅",exact:true}).click();const show=page.getByRole("button",{name:"显示批注",exact:true});if(await show.getAttribute("aria-pressed")!=="true")await show.click();
    const comments=page.getByRole("region",{name:"文档批注",exact:true});await comments.waitFor();expect(await comments.innerText()).toContain("2 条批注");
    await page.getByRole("button",{name:"下一条批注",exact:true}).click();await page.locator(".office-ribbon-panel").getByRole("button",{name:"解决",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().some((annotation:any)=>annotation.status==="resolved"));
    await page.waitForFunction(()=>document.querySelector('[aria-label="文档批注"]')?.textContent?.includes("已处理"));expect(await comments.innerText()).toContain("已处理");await page.getByRole("button",{name:"下一条批注",exact:true}).click();await page.getByRole("button",{name:"上一条批注",exact:true}).click();await page.locator(".office-ribbon-panel").getByRole("button",{name:"删除",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().filter((annotation:any)=>!annotation.replyTo).length===1);
    await page.waitForFunction(()=>document.querySelector('[aria-label="文档批注"]')?.textContent?.includes("1 条批注"));expect(await comments.innerText()).toContain("1 条批注");expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS Ribbon/wave 2: font hover is reversible, panes stay docked, table grid and layout controls preserve the original user assertions", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    await page.getByRole("tab",{name:"设计",exact:true}).click();await page.getByRole("button",{name:"字体",exact:true}).click();const fontTheme=page.getByRole("dialog",{name:"主题字体",exact:true});await fontTheme.getByRole("button",{name:"确定",exact:true}).click();await fontTheme.waitFor({state:"hidden"});await page.getByRole("tab",{name:"开始",exact:true}).click();
    const source=await page.evaluate(()=>JSON.stringify((window as any).mac.session.getStyles()));
    await page.getByLabel("展开字体",{exact:true}).click();expect(await page.getByText("主题字体",{exact:true}).isVisible()).toBe(true);expect(await page.getByText("常用中文字体",{exact:true}).isVisible()).toBe(true);await page.getByRole("option",{name:"楷体",exact:true}).hover();expect(await page.evaluate(()=>JSON.stringify((window as any).mac.session.getStyles()))).toBe(source);await page.keyboard.press("Escape");expect(await page.evaluate(()=>JSON.stringify((window as any).mac.session.getStyles()))).toBe(source);
    expect(await page.locator(".wb-style-gallery-menu .gallery-chevron").isVisible()).toBe(true);const clipped=await page.locator(".wb-style-gallery > button > span").evaluateAll(spans=>spans.slice(0,3).some(element=>element.scrollWidth>element.clientWidth+1));expect(clipped).toBe(false);await page.locator(".wb-style-gallery > button").nth(2).hover();expect(await page.evaluate(()=>JSON.stringify((window as any).mac.session.getStyles()))).toBe(source);
    const y=await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.stage.getBoundingClientRect().y);await page.getByRole("button",{name:"更多样式",exact:true}).click();await page.getByRole("menuitem",{name:"管理样式…",exact:true}).click();const stylePane=page.getByLabel("样式管理",{exact:true});await stylePane.waitFor();expect(await stylePane.getAttribute("data-dock")).toBe("right");expect(await stylePane.getByRole("option").count()).toBeGreaterThanOrEqual(10);expect(Math.abs((await page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.stage.getBoundingClientRect().y))-y)).toBeLessThanOrEqual(2);await page.getByRole("button",{name:"关闭样式",exact:true}).click();
    await page.getByRole("button",{name:"粘贴选项",exact:true}).click();await page.getByRole("menuitem",{name:"选择性粘贴…",exact:true}).click();const paste=page.getByRole("dialog",{name:"选择性粘贴",exact:true});await paste.getByRole("button",{name:"取消",exact:true}).click();await paste.waitFor({state:"hidden"});
    await page.getByRole("button",{name:"段落…",exact:true}).click();const paragraph=page.getByRole("dialog",{name:"段落",exact:true});await paragraph.getByRole("button",{name:"制表位…",exact:true}).click();const tabs=page.getByRole("dialog",{name:"制表位",exact:true});await tabs.getByRole("button",{name:"取消",exact:true}).click();await paragraph.getByRole("button",{name:"取消",exact:true}).click();
    await page.getByRole("tab",{name:"插入",exact:true}).click();await page.getByRole("button",{name:"表格",exact:true}).click();const cell=page.getByRole("menuitem",{name:"3 行 4 列",exact:true});expect(await cell.evaluate(element=>getComputedStyle(element).borderTopWidth)).toBe("1px");await cell.hover();expect(await page.locator(".wb-word-grid-caption").innerText()).toBe("3 × 4 表格");await cell.click();await page.evaluate(async()=>{const r=(window as any).mac.adapter.handle;await r.registry.queue.settled();await r.editor.idle();});expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);await page.locator(".doffi-word-body table td").first().click();expect(await page.locator(".doffi-word-body table tr").count()).toBe(3);expect(await page.locator(".doffi-word-body table tr").first().locator("td").count()).toBe(4);
    await page.getByRole("tab",{name:"表格设计",exact:true}).click();expect(await page.getByRole("button",{name:"蓝色表头",exact:true}).isVisible()).toBe(true);expect(await page.getByRole("button",{name:"单元格底纹",exact:true}).evaluate(element=>getComputedStyle(element).height)).toBe("62px");await page.getByRole("tab",{name:"表格布局",exact:true}).click();expect(await page.getByRole("group",{name:"单元格九宫格对齐",exact:true}).getByRole("button").count()).toBe(9);
    await page.getByRole("tab",{name:"设计",exact:true}).click();expect(await page.getByRole("button",{name:"页面颜色",exact:true}).evaluate(element=>getComputedStyle(element).height)).toBe("62px");await page.getByRole("button",{name:"段落间距",exact:true}).click();expect(await page.getByRole("menuitem",{name:"宽松",exact:true}).isVisible()).toBe(true);await page.keyboard.press("Escape");
    await page.getByRole("tab",{name:"布局",exact:true}).click();const after=(await page.getByLabel("段后",{exact:true}).boundingBox())!,launcher=(await page.getByRole("button",{name:"段落对话框",exact:true}).boundingBox())!;expect(launcher.x).toBeGreaterThanOrEqual(after.x+after.width);await page.getByRole("button",{name:"页边距",exact:true}).click();expect(await page.getByRole("menuitem",{name:"窄",exact:true}).isVisible()).toBe(true);await page.keyboard.press("Escape");
    await page.getByRole("tab",{name:"开始",exact:true}).click();await page.keyboard.press("Alt");expect(await page.locator(".office-keytip").count()).toBeGreaterThan(0);await page.keyboard.press("n");expect(await page.getByRole("tab",{name:"插入",exact:true}).getAttribute("aria-selected")).toBe("true");expect(await page.locator(".office-keytip").count()).toBe(0);expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});


it("macOS WORD-03: font dialog, hidden marks, character border, case changes and live theme palette use current input and undo", async () => {
  const entries=new Map(readDocumentZip(macosWordTypography())),xml=new TextDecoder().decode(entries.get("word/document.xml")!);
  entries.set("word/document.xml",new TextEncoder().encode(xml.replace("<w:sectPr>",wordParagraph(wordRun("hello world. second sentence!"))+"<w:sectPr>")));
  const h=await openMacParityWorkbench(writeOpcZip(entries)),page=h.page;
  try {
    const hidden=page.locator('.doffi-word-body [data-sdk-word-hidden="true"]').first();expect(await hidden.evaluate(element=>getComputedStyle(element).display)).toBe("none");
    await page.getByRole("button",{name:"显示编辑标记 ¶",exact:true}).click();await page.waitForFunction(()=>{const e=(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('[data-sdk-word-hidden="true"]');return e&&getComputedStyle(e).display==="inline";});expect(await hidden.evaluate(element=>getComputedStyle(element).display)).toBe("inline");
    await page.getByRole("button",{name:"显示编辑标记 ¶",exact:true}).click();await page.waitForFunction(()=>{const e=(window as any).mac.adapter.handle.editor.canvas.stage.querySelector('[data-sdk-word-hidden="true"]');return e&&getComputedStyle(e).display==="none";});
    await page.evaluate(async()=>{const m=(window as any).mac;await m.session.setWordOptions({theme:{colors:{accent1:"123456"}}});await m.adapter.handle.editor.idle();});
    await page.getByRole("button",{name:"展开文字颜色",exact:true}).click();expect(await page.getByRole("menuitem",{name:"#123456",exact:true}).isVisible()).toBe(true);await page.keyboard.press("Escape");
    const paragraph=page.locator(".doffi-word-body p").nth(1),select=async()=>{await paragraph.evaluate(element=>{const range=element.ownerDocument.createRange();range.selectNodeContents(element);const selection=element.ownerDocument.getSelection()!;selection.removeAllRanges();selection.addRange(range);element.ownerDocument.dispatchEvent(new Event("selectionchange"));});};
    for(const [mode,value] of [["每个单词首字母大写","Hello World. Second Sentence!"],["句首字母大写","Hello world. Second sentence!"],["全部大写","HELLO WORLD. SECOND SENTENCE!"],["全部小写","hello world. second sentence!"],["切换大小写","HELLO WORLD. SECOND SENTENCE!"]] as const){await select();await page.getByRole("button",{name:"更改大小写",exact:true}).click();await page.getByRole("menuitem",{name:mode,exact:true}).click();await page.waitForFunction(text=>(window as any).mac.adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-body p")[1]?.textContent===text,value);expect(await paragraph.textContent()).toBe(value);}
    await select();await page.getByRole("button",{name:"字符边框",exact:true}).click();await page.waitForFunction(()=>{const e=(window as any).mac.adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-body p")[1]?.querySelector(".sdk-word-run-decoration");return e&&getComputedStyle(e).borderTopStyle==="solid";});
    await page.getByRole("button",{name:"字体…",exact:true}).click();const dialog=page.getByRole("dialog",{name:"字体",exact:true});expect(await dialog.getByLabel("双删除线",{exact:true}).isEnabled()).toBe(true);await dialog.getByLabel("双删除线",{exact:true}).check();await dialog.getByLabel("着重号",{exact:true}).selectOption("comma");await dialog.getByRole("tab",{name:"高级",exact:true}).click();await dialog.getByLabel("字符位置偏移",{exact:true}).selectOption("raised");await dialog.getByLabel("位置磅值",{exact:true}).fill("4");await dialog.getByLabel("连字",{exact:true}).selectOption("standard");await dialog.getByLabel("数字间距",{exact:true}).selectOption("tabular");await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"hidden"});
    const applied=await paragraph.locator(".sdk-word-run-decoration").first().evaluate(element=>{const css=getComputedStyle(element);return {bg:css.backgroundImage,em:css.getPropertyValue("text-emphasis-style")||css.getPropertyValue("-webkit-text-emphasis-style"),va:css.verticalAlign,ot:css.fontFeatureSettings};});expect(applied.bg).toContain("linear-gradient");expect(applied.em).toContain("sesame");expect(applied.va).not.toBe("baseline");expect(applied.ot).toContain("liga");expect(applied.ot).toContain("tnum");
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>{const e=(window as any).mac.adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-body p")[1]?.querySelector(".sdk-word-run-decoration");return e&&!getComputedStyle(e).backgroundImage.includes("linear-gradient");});expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});


it("macOS COMP-01: caret and empty-paragraph point comments keep body source unchanged through reply, resolve and undo", async () => {
  const bytes=macosWordDocx(wordParagraph(wordRun("点批注正文内容，保持不变。"))+wordParagraph("")+wordParagraph(wordRun("末段保持不变。")));
  const h=await openMacParityWorkbench(bytes),page=h.page;
  try {
    const before=await page.evaluate(()=>{const s=(window as any).mac.session;return JSON.stringify(s.getStyles().word.chunks.filter((chunk:any)=>chunk.sectionIndex!==undefined).flatMap((chunk:any)=>s.getChunk(chunk.chunkId).blocks));});
    for(const [paragraphIndex,offset]of [[0,4],[1,0]] as const){
      const paragraph=page.locator(".doffi-word-body p").nth(paragraphIndex);
      if(offset){const caret=await paragraph.evaluate((element,at)=>{const walker=element.ownerDocument.createTreeWalker(element,NodeFilter.SHOW_TEXT),text=walker.nextNode()!,range=element.ownerDocument.createRange();range.setStart(text,at-1);range.setEnd(text,at);const rect=range.getBoundingClientRect();return{x:rect.right-.5,y:(rect.top+rect.bottom)/2};},offset);await page.mouse.click(caret.x,caret.y);}else await paragraph.click({position:{x:5,y:5}});
      await page.waitForFunction(expected=>{const e=(window as any).mac.adapter.handle.editor,range=e.selection.range;return range&&range.anchor.nodeId===range.focus.nodeId&&range.anchor.offset===expected&&range.focus.offset===expected;},offset);
      await page.getByRole("tab",{name:"审阅",exact:true}).click();await page.getByRole("button",{name:"新建批注",exact:true}).click();const thread=page.getByRole("complementary",{name:"批注线程",exact:true});await thread.getByLabel("批注内容或回复",{exact:true}).fill("当前位置的点批注");await thread.getByRole("button",{name:"发送",exact:true}).click();
      await page.waitForFunction(()=>{const a=(window as any).mac.session.getAnnotations();return a.length===1&&a[0].body==="当前位置的点批注";});
      const point=await page.evaluate(()=>{const a=(window as any).mac.session.getAnnotations()[0];return{id:a.annotationId,range:a.range,collapsed:a.anchor.collapsed};});expect(point.range).toMatchObject({from:offset,to:offset});expect(point.collapsed).toBe(true);await page.locator('[data-doffi-word-annotation="'+point.id+'"]').waitFor({state:"visible"});
      await thread.getByLabel("批注内容或回复",{exact:true}).fill("点批注的回复");await thread.getByRole("button",{name:"发送",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().some((a:any)=>a.replyTo&&a.body==="点批注的回复"));
      await thread.getByRole("button",{name:"解决",exact:true}).click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().find((a:any)=>!a.replyTo)?.status==="resolved");
      expect(await page.evaluate(()=>{const s=(window as any).mac.session;return JSON.stringify(s.getStyles().word.chunks.filter((chunk:any)=>chunk.sectionIndex!==undefined).flatMap((chunk:any)=>s.getChunk(chunk.chunkId).blocks));})).toBe(before);
      await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().find((a:any)=>!a.replyTo)?.status==="open");
      await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().length===1);
      await page.getByRole("button",{name:"撤销",exact:true}).first().click();await page.waitForFunction(()=>(window as any).mac.session.getAnnotations().length===0);await thread.getByRole("button",{name:"关闭",exact:true}).click();
      expect(await page.evaluate(()=>{const s=(window as any).mac.session;return{body:JSON.stringify(s.getStyles().word.chunks.filter((chunk:any)=>chunk.sectionIndex!==undefined).flatMap((chunk:any)=>s.getChunk(chunk.chunkId).blocks)),undo:s.canUndo};})).toEqual({body:before,undo:false});
    }
    expect(await page.evaluate(async()=>{const m=(window as any).mac,e=m.adapter.handle.editor,chunk=m.session.getStyles().word.chunks.find((value:any)=>value.sectionIndex!==undefined),nodes=[...m.session.getChunk(chunk.chunkId).nodes.values()].filter((node:any)=>node.text!==undefined) as any[];e.selection.set({chunkId:chunk.chunkId,nodeId:nodes[0].nodeId,offset:nodes[0].text.length},{chunkId:chunk.chunkId,nodeId:nodes[1].nodeId,offset:0});e.changedSelection();e.input.restore();let code="accepted";try{await e.annotations.create("跨段不应接受");}catch(error){code=(error as {code:string}).code;}return{code,count:m.session.getAnnotations().length,undo:m.session.canUndo};})).toEqual({code:"InvalidOperation",count:0,undo:false});await page.waitForFunction(()=>document.querySelector<HTMLButtonElement>('[data-command-id="comment"]')?.disabled);expect(await page.getByRole("button",{name:"新建批注",exact:true}).isDisabled()).toBe(true);
    expect(await page.evaluate(()=>(window as any).mac.errors),await page.evaluate(()=>(window as any).macErrorStacks??[])).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("macOS protection: host readonly blocks commands and stale dialog submits while host edit can unlock source protection", async () => {
  const h=await openMacParityWorkbench(),page=h.page;
  try {
    const before=await page.evaluate(()=>{const s=(window as any).mac.session;return {styles:JSON.stringify(s.getStyles()),vector:s.getVersionVector(),undo:s.canUndo};});
    await page.evaluate(()=>(window as any).mac.adapter.handle.setMode("readonly"));await page.getByRole("tab",{name:"审阅",exact:true}).click();expect(await page.getByRole("button",{name:"保护",exact:true}).isDisabled()).toBe(true);
    expect(await page.evaluate(async()=>{try{await(window as any).mac.adapter.handle.executeCommand("protection");return "accepted";}catch(error){return(error as {code:string}).code;}})).toBe("InvalidOperation");
    await page.evaluate(()=>(window as any).mac.adapter.handle.setMode("edit"));await page.getByRole("button",{name:"保护",exact:true}).click();const dialog=page.getByRole("dialog",{name:"限制编辑 / 文档保护",exact:true});await dialog.getByLabel("编辑限制",{exact:true}).selectOption("readOnly");await dialog.getByLabel("启动强制保护",{exact:true}).check();await page.evaluate(()=>(window as any).mac.adapter.handle.setMode("readonly"));await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.getByRole("alert").waitFor();expect(await dialog.getByRole("alert").innerText()).toContain("宿主查看模式");
    expect(await page.evaluate(()=>{const s=(window as any).mac.session;return {styles:JSON.stringify(s.getStyles()),vector:s.getVersionVector(),undo:s.canUndo};})).toEqual(before);await dialog.getByRole("button",{name:"取消",exact:true}).click();
    await page.evaluate(()=>(window as any).mac.adapter.handle.setMode("edit"));await page.getByRole("button",{name:"保护",exact:true}).click();await dialog.getByLabel("编辑限制",{exact:true}).selectOption("readOnly");await dialog.getByLabel("启动强制保护",{exact:true}).check();await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"hidden"});expect(await page.evaluate(()=>{const e=(window as any).mac.adapter.handle.editor;return {mode:e.mode,editable:e.editable};})).toEqual({mode:"edit",editable:false});expect(await page.getByRole("button",{name:"保护",exact:true}).isEnabled()).toBe(true);
    await page.getByRole("button",{name:"保护",exact:true}).click();await dialog.getByLabel("编辑限制",{exact:true}).selectOption("none");await dialog.getByRole("button",{name:"确定",exact:true}).click();await dialog.waitFor({state:"hidden"});expect(await page.evaluate(()=>(window as any).mac.adapter.handle.editor.editable)).toBe(true);expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("MAC-READ finds UTF-16 ranges, counts the whole body in readonly and switches continuous view without an edit", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(
    wordParagraph(wordRun("阅读标题"), '<w:outlineLvl w:val="1"/>') +
    wordParagraph(wordRun("😀 Alpha ") + wordRun("Beta alpha", "<w:b/>"))));
  const page = h.page;
  try {
    await page.evaluate(async () => {
      const wb = (window as any).mac.adapter.handle;
      await wb.setMode("readonly"); await wb.executeCommand("find");
    });
    const query = page.getByLabel("Word 查找内容", {exact:true});
    const offsets = () => page.evaluate(() => (window as any).mac.adapter.handle.editor.selection.ordered()?.map((p:any) => p.offset));
    const pane = page.locator("[data-doffi-word-find]");
    expect(await page.getByLabel("区分大小写", {exact:true}).evaluate(el => getComputedStyle(el.parentElement!).flexDirection)).toBe("row");
    await query.fill("Alpha Beta");
    await page.getByLabel("下一个匹配").click();
    await expect.poll(offsets).toEqual([3,13]);
    await expect.poll(() => pane.innerText()).toContain("1 / 1 项");
    expect(await page.getByRole("dialog", { name: "新建批注" }).count()).toBe(0);
    await query.fill("alpha");
    await page.getByLabel("上一个匹配").click();
    await expect.poll(offsets).toEqual([14,19]);
    await expect.poll(() => pane.innerText()).toContain("2 / 2 项");
    await page.getByLabel("区分大小写", {exact:true}).check();
    await query.press("Enter");
    await expect.poll(offsets).toEqual([14,19]);
    await expect.poll(() => pane.innerText()).toContain("1 / 1 项");
    expect(await page.evaluate(() => (window as any).mac.adapter.handle.editor.editable)).toBe(false);
    await page.getByLabel("关闭查找").click();
    await page.getByRole("tab",{name:"视图",exact:true}).click();
    await page.getByRole("button",{name:"导航窗格",exact:true}).click();
    await page.locator("[data-doffi-word-outline]").getByText("阅读标题").click({timeout:3000});
    await page.getByRole("tab",{name:"审阅",exact:true}).click();
    await page.getByRole("button",{name:"字数统计",exact:true}).click({timeout:3000});
    const stats = page.getByRole("region",{name:"字数统计",exact:true});
    await expect.poll(()=>stats.locator("p").allTextContents()).toEqual(["字数 7","字符数（计空格） 22","字符数（不计空格） 19","段落 2"]);
    await page.getByLabel("连续视图",{exact:true}).click();
    await expect.poll(()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.layoutMode)).toBe("continuous");
    const dimensions = await page.evaluate(async () => {
      const { editor } = (window as any).mac.adapter.handle;
      await editor.idle();
      const stage = editor.canvas.stage, paper = stage.getBoundingClientRect(), body = stage.querySelector(".doffi-word-body").getBoundingClientRect();
      return { width: paper.width, x: body.left - paper.left, y: body.top - paper.top, body: body.width };
    });
    expect(dimensions.width).toBeCloseTo(11906 / 15, 1);
    expect(dimensions.body).toBeCloseTo(11906 / 15 - 192, 1);
    expect(dimensions.x).toBeCloseTo(96, 1); expect(dimensions.y).toBeCloseTo(96, 1);
    await page.getByRole("button",{name:"页面视图",exact:true}).last().click();
    await expect.poll(()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.layoutMode)).toBe("pages");
    await page.waitForFunction(()=>!(window as any).mac.adapter.handle.registry.queue.pending);
    await page.evaluate(()=> (window as any).mac.adapter.handle.setMode("edit"));
    expect(await stats.isVisible()).toBe(false);
    expect(await page.evaluate(()=>{const {session,errors}=(window as any).mac;return [session.canUndo, errors]})).toEqual([false,[]]);
  } finally { await h.close(); }
});

it("MAC-READ-PUBLIC routes find and statistics through readonly, editing and readonly without changing source or history", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("第三季度")))), page = h.page;
  try {
    const source = () => page.evaluate(() => {
      const { session } = (window as any).mac;
      const styles = session.getStyles();
      const blocks = styles.word.chunks.map(({ chunkId }: any) => session.getChunk(chunkId)?.blocks);
      return { styles, blocks, vector: session.getVersionVector(), undo: session.canUndo, redo: session.canRedo };
    });
    const before = await source();
    expect(before.undo).toBe(false);
    for (const mode of ["readonly", "edit", "readonly"]) {
      await page.evaluate(async mode => {
        const wb = (window as any).mac.adapter.handle;
        await wb.setMode(mode);
        await wb.executeCommand("find");
      }, mode);
      const query = page.getByLabel("Word 查找内容", { exact: true });
      await query.fill("第三季度");
      await query.press("Enter");
      await page.getByRole("button", { name: "1 · 第三季度", exact: true }).click({ timeout: 3000 });
      await page.evaluate(async () => {
        const wb = (window as any).mac.adapter.handle;
        await wb.registry.queue.settled(); await wb.editor.idle();
        await wb.executeCommand("word-count");
      });
      const stats = page.getByRole("region", { name: "字数统计" });
      await expect.poll(() => stats.innerText({ timeout: 2000 })).toContain("字符数");
      expect(await page.evaluate(() => (window as any).mac.adapter.handle.editor.editable)).toBe(mode === "edit");
      expect(await source()).toEqual(before);
    }
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-PARAGRAPH converts character and line units at the paragraph font size with cancel and one undo", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("第一段")) + wordParagraph(wordRun("下一段"))));
  const page = h.page;
  try {
    const current = () => page.evaluate(() => {
      const { adapter, session } = (window as any).mac, e = adapter.handle.editor;
      const node = e.canvas.stage.querySelector('[data-node-id="' + CSS.escape(e.getState().selection.paragraphId) + '"]');
      const css = getComputedStyle(node);
      // places the measured block on an absolute fragment and clears its margins.
      const rect = node.getBoundingClientRect(), body = node.closest(".doffi-word-body");
      const next = body.querySelectorAll("p[data-node-id]")[1].getBoundingClientRect();
      return { font: parseFloat(css.fontSize) * .75, left: (rect.left - body.getBoundingClientRect().left) * .75, bottom: (next.top - rect.bottom) * .75, undo: session.canUndo };
    });
    const before = await current();
    const show = () => page.evaluate(() => (window as any).mac.adapter.handle.executeCommand("paragraph-dialog"));
    await show();
    const dialog = page.getByRole("dialog",{name:"段落",exact:true});
    expect((await dialog.boundingBox())?.width).toBe(580);
    await dialog.getByRole("tab",{name:"换行和分页"}).click();
    expect(await dialog.getByRole("checkbox").first().evaluate(el=>getComputedStyle(el.parentElement!).flexDirection)).toBe("row");
    await dialog.getByRole("tab",{name:"缩进和间距"}).click();
    const left = dialog.getByLabel("左侧（字符）");
    await left.fill("2");
    await dialog.press("Escape");
    expect(await current()).toEqual(before);
    await show();
    await left.fill("1.5");
    await dialog.getByLabel("段后（行）").fill("1.2");
    await dialog.getByRole("button",{name:"确定",exact:true}).click();
    await expect.poll(async ()=>(await current()).left).toBeCloseTo(before.font*1.5,1);
    expect((await current()).bottom).toBeCloseTo(before.font*1.2,1);
    await page.evaluate(()=>(window as any).mac.adapter.handle.executeCommand("undo"));
    await expect.poll(current).toEqual(before);
  } finally { await h.close(); }
});

it("MAC-GROUP moves and deletes selected group ancestors only once and restores the native children in one undo", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("AB"))));
  const page = h.page, pane = page.getByRole("region",{name:"选择窗格",exact:true}), options = pane.getByRole("option");
  try {
    await page.evaluate(async () => {
      const { adapter,session,select } = (window as any).mac;
      const point = select(1);
      for (const x of [0,110]) await session.insertWordDrawing(point,1,{
        geometry:{x,y:0,width:100,height:50,rotation:0,flipH:false,flipV:false},
        layout:{mode:"floating",wrap:"none"},object:{kind:"shape",preset:"rect",...(x ? {text:"组内文字"} : {})},
      });
      await adapter.handle.editor.idle(); await adapter.handle.executeCommand("selection-pane");
    });
    const geometry = () => page.evaluate(() => (window as any).mac.session.getDrawings().map((d:any)=>[d.kind,d.geometry.x]).sort((a:any,b:any)=>b[0].localeCompare(a[0])||a[1]-b[1]));
    const command = (id:string) => page.evaluate(async id=>{
      const handle=(window as any).mac.adapter.handle;
      await handle.registry.queue.settled();
      await handle.executeCommand(id);
    },id);
    await options.first().click();
    await options.nth(1).click({modifiers:["Shift"]});
    expect(await pane.locator('[aria-selected=true]').count()).toBe(2);
    await page.getByRole("button",{name:"组合",exact:true}).click({timeout:3000});
    await expect.poll(()=>options.count()).toBe(3);
    const before = await geometry();
    expect(before).toEqual([["shape",0],["shape",110],["group",0]]);
    expect(await page.evaluate(async ()=>(await (window as any).mac.reopen()).map((d:any)=>d.kind).sort())).toEqual(["group","shape","shape"]);
    await options.first().click();
    expect(await options.first().innerText()).toMatch(/^组合/);
    await options.nth(1).click({modifiers:["Shift"]});
    expect(await pane.locator('[aria-selected=true]').count()).toBe(2);
    await page.evaluate(()=>{const stage=(window as any).mac.adapter.handle.editor.canvas.stage;stage.focus();stage.dispatchEvent(new KeyboardEvent("keydown",{key:"ArrowRight",bubbles:true}));});
    await expect.poll(geometry).toEqual([["shape",0],["shape",110],["group",1]]);
    await command("undo");
    expect(await geometry()).toEqual(before);
    await pane.getByRole("button",{name:"复制对象",exact:true}).click();
    await expect.poll(()=>options.count()).toBe(6);
    expect((await geometry()).filter(([kind]:string[])=>kind==="group")).toEqual([["group",0],["group",12]]);
    const copies = await page.evaluate(async ()=>(await (window as any).mac.reopen()).filter((d:any)=>d.textStoryId).map((d:any)=>d.textStoryId));
    expect(new Set(copies).size).toBe(2);
    await command("undo");
    await expect.poll(()=>options.count()).toBe(3);
    await options.first().click();
    await options.nth(1).click({modifiers:["Shift"]});
    await options.first().press("Delete");
    await expect.poll(()=>options.count()).toBe(0);
    expect(await geometry()).toEqual([]);
    await command("undo");
    await expect.poll(()=>options.count()).toBe(3);
    expect(await geometry()).toEqual(before);
    await options.first().click(); await options.first().press("ArrowDown");
    expect(await options.nth(1).getAttribute("aria-selected")).toBe("true");
    await options.first().click(); await command("ungroup-drawing");
    expect(await geometry()).toEqual([["shape",0],["shape",110]]);
    expect(await page.evaluate(async ()=>(await (window as any).mac.reopen()).map((d:any)=>d.kind))).toEqual(["shape","shape"]);
    await command("undo"); expect(await geometry()).toEqual(before);
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
  } finally {await h.close();}
});

it("MAC-FONT keeps double underline color and character scale through validation, continuous preview, DOCX and undo", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Scale",'<w:u w:val="double" w:color="224466"/><w:w w:val="125"/>'))));
  const page = h.page;
  try {
    await page.evaluate(async()=>{
      const m=(window as any).mac;
      await m.adapter.handle.executeCommand("view-continuous");
      m.select(0,5);
      await m.adapter.handle.executeCommand("font-dialog");
    });
    const dialog = page.getByRole("dialog",{name:"字体",exact:true});
    expect(await dialog.getByLabel("字符下划线",{exact:true}).inputValue()).toBe("double");
    const color = dialog.getByLabel("下划线颜色",{exact:true});
    expect(await color.inputValue()).toMatch(/#224466|rgb\(34, 68, 102\)/i);
    await color.fill("#cc3300");
    await dialog.getByRole("tab",{name:"高级",exact:true}).click();
    const scale = dialog.getByLabel("字符缩放（百分比）",{exact:true});
    expect(await scale.inputValue()).toBe("125");
    await scale.fill("601");
    const submit = dialog.getByRole("button",{name:"确定",exact:true});
    await submit.click(); expect(await dialog.isVisible()).toBe(true);
    expect(await page.evaluate(()=>(window as any).mac.session.canUndo)).toBe(false);
    await scale.fill("75"); await submit.click(); await dialog.waitFor({state:"hidden",timeout:3000});
    const bytes = new Uint8Array(await page.evaluate(()=>(window as any).mac.exportBytes()));
    const xml = new TextDecoder().decode(readDocumentZip(bytes).get("word/document.xml"));
    expect(xml).toContain('w:w w:val="75"');
    expect(xml).toMatch(/<w:u\b(?=[^>]*w:val="double")(?=[^>]*w:color="cc3300")/i);
    for (const properties of xml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/g)??[]) expect((properties.match(/<w:dstrike\b/g)??[]).length).toBeLessThanOrEqual(1);
    await page.evaluate(()=>(window as any).mac.adapter.handle.executeCommand("undo"));
    expect(await page.evaluate(()=>(window as any).mac.session.canUndo)).toBe(false);
    const reopened = await openMacParityWorkbench(bytes);
    try {
      await reopened.page.evaluate(()=>(window as any).mac.adapter.handle.executeCommand("view-continuous"));
      for (const mode of ["readonly","edit"]) {
        await reopened.page.evaluate(mode=>(window as any).mac.adapter.handle.setMode(mode),mode);
        const span = reopened.page.locator(".sdk-word-run-width > span").first();
        await span.waitFor({timeout:3000});
        expect(await span.evaluate(el=>[getComputedStyle(el).textDecorationColor,getComputedStyle(el).transform])).toEqual(["rgb(204, 51, 0)","matrix(0.75, 0, 0, 1, 0, 0)"]);
      }
    } finally {await reopened.close();}
  } finally { await h.close(); }
});

it("MAC-OBJECT edits picture crop and chart design from contextual tabs and reopens both native objects", async () => {
  const parts = new Map(readDocumentZip(new Uint8Array(await readFile("examples/docx/03-images.docx"))));
  const pptx = readDocumentZip(new Uint8Array(await readFile("examples/pptx/09-charts.pptx")));
  const modify = (path:string,find:string,replace:string) => parts.set(path,new TextEncoder().encode(new TextDecoder().decode(parts.get(path)).replace(find,replace+find)));
  parts.set("word/charts/chart1.xml",new TextEncoder().encode(new TextDecoder().decode(pptx.get("ppt/charts/chart1.xml")).replace(/<c:externalData[\s\S]*?<\/c:externalData>/,"")));
  modify("word/_rels/document.xml.rels","</Relationships>",'<Relationship Id="macChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>');
  modify("[Content_Types].xml","</Types>",'<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
  modify("word/document.xml","<w:sectPr",'<w:p><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:inline><wp:extent cx="3810000" cy="2540000"/><wp:docPr id="99" name="chart1"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="macChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>');
  const h = await openMacParityWorkbench(writeOpcZip(parts)), page=h.page;
  try {
    await page.evaluate(()=>(window as any).mac.adapter.handle.executeCommand("selection-pane"));
    for (const [kind,tab,command,field,value] of [
      ["image","图片格式","裁剪与属性","左侧裁剪（%）","10"],
      ["chart","图表设计","编辑图表","图表标题","本季收入"],
    ] as const) {
      await page.evaluate(async kind=>{
        const {adapter,session}=(window as any).mac;
        const canvas = adapter.handle.editor.canvas;
        const first = canvas.stage.querySelector("[data-word-source-node]");
        await canvas.measureAll(); await adapter.handle.editor.idle();
        if (!first || !first.isConnected) throw new Error("Lost pinned source while adding media");
        adapter.handle.drawing.select([session.getDrawings().find((d:any)=>d.kind===kind).nodeId]);
      },kind);
      const id = await page.evaluate(()=>(window as any).mac.adapter.handle.drawing.selectedIds[0]);
      const frame = page.locator('[data-sdk-word-object="'+id+'"]').first();
      await frame.dispatchEvent("contextmenu",{clientX:250,clientY:200,button:2},{timeout:3000});
      const menu = page.getByRole("menu",{name:"Word 上下文菜单",exact:true});
      await menu.waitFor({timeout:3000});
      for (const label of ["剪切","复制","删除对象","前移一层","后移一层","设置对象格式…","选择窗格",...(kind==="chart"?["编辑图表…"]:[])])
        expect(await menu.getByRole("menuitem",{name:label,exact:true}).isEnabled({timeout:2000})).toBe(true);
      await page.keyboard.press("Escape");
      await menu.waitFor({state:"hidden",timeout:3000});
      await page.getByRole("tab",{name:tab,exact:true}).waitFor({timeout:3000});
      await page.getByRole("button",{name:command,exact:true}).click({timeout:3000});
      const dialog = page.getByRole("dialog",{name:"对象布局与属性",exact:true});
      await dialog.getByLabel(field,{exact:true}).fill(value);
      await dialog.getByRole("button",{name:"确定",exact:true}).click();
      await dialog.waitFor({state:"hidden",timeout:3000});
    }
    const result = await page.evaluate(()=>(window as any).mac.reopen());
    expect(result.some((d:any)=>d.kind==="image" && d.crop?.left===.1)).toBe(true);
    expect(result.find((d:any)=>d.kind==="chart").chart.title).toBe("本季收入");
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
  } finally {await h.close();}
});

it("MAC-DESKTOP-WORD keeps the page input action separate from the navigation toggle", async () => {
  const h = await openMacParityWorkbench(new Uint8Array(await readFile("examples/docx/05-long-page-break.docx")));
  const page = h.page;
  try {
    await page.evaluate(() => (window as any).mac.adapter.handle.editor.canvas.measureAll());
    const navigation = page.getByRole("button", { name: "打开页面导航", exact: true });
    const submit = page.getByLabel("跳转至输入页码", { exact: true });
    const input = page.getByLabel("目标页码", { exact: true });
    await navigation.click();
    await expect.poll(() => navigation.getAttribute("aria-pressed")).toBe("true");
    expect(await submit.isVisible()).toBe(false);
    await navigation.click();
    await input.fill("2");
    await submit.click({ timeout: 3000 });
    await expect.poll(() => page.evaluate(() => {
      const canvas = (window as any).mac.adapter.handle.editor.canvas;
      const paper = canvas.stage.querySelector('[data-word-page-index="1"]');
      return paper ? Math.abs(paper.getBoundingClientRect().top - canvas.element.getBoundingClientRect().top) : Infinity;
    })).toBeLessThan(24);
    await input.fill("3");
    await input.press("Escape");
    expect(await input.inputValue()).toBe("2");
    expect(await submit.isVisible()).toBe(false);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-CHROME-WORD keeps native Home dimensions and collapses the style gallery at 1100px", async () => {
  const h = await openMacParityWorkbench();
  try { await checkMacOfficeChrome(h.page, true); } finally { await h.close(); }
});

it.each(["04-styles-sections","05-long-page-break"])("MAC-NAV preserves measured paper, selection and history when switching views on %s", async file => {
  const h = await openMacParityWorkbench(new Uint8Array(await readFile("examples/docx/" + file + ".docx")));
  const page = h.page;
  try {
    const snapshot = () => page.evaluate(async ()=>{
      const {adapter,session} = (window as any).mac, e=adapter.handle.editor;
      await e.idle();
      const pages = Array.from({length:e.canvas.layout.pageCount()},(_,i)=>{
        const paper = e.canvas.layout.page(i);
        return [paper.rect.width,paper.rect.height,paper.rect.y];
      });
      return {pages,selection:e.selection.ordered(),undo:session.canUndo};
    });
    await page.evaluate(()=> (window as any).mac.adapter.handle.editor.canvas.measureAll());
    const before = await snapshot();
    expect(before.pages.length).toBeGreaterThanOrEqual(file.startsWith("05")?3:2);
    expect(before.pages[1]![2] - before.pages[0]![2] - before.pages[0]![1]).toBeGreaterThan(20);
    const target = file.startsWith("05") ? 3 : 2;
    for(const mode of ["readonly","edit","readonly","edit"]) {
      await page.evaluate(async mode=>{
        const wb=(window as any).mac.adapter.handle;
        await wb.registry.queue.settled(); wb.setMode(mode); await wb.editor.idle();
      },mode);
      const input = page.getByLabel("目标页码",{exact:true});
      await input.fill(String(target)); await input.press("Enter");
      await expect.poll(()=>page.evaluate(index=>{
        const canvas=(window as any).mac.adapter.handle.editor.canvas;
        const paper=canvas.stage.querySelector('[data-word-page-index="'+index+'"]');
        return paper ? Math.abs(paper.getBoundingClientRect().top-canvas.element.getBoundingClientRect().top) : Infinity;
      },target-1)).toBeLessThan(24);
      expect(await snapshot()).toEqual(before);
      await page.evaluate(async ()=>{
        const wb=(window as any).mac.adapter.handle;
        await wb.registry.queue.settled(); await wb.editor.canvas.jumpToPage(0);
      });
    }
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
  } finally {await h.close();}
});

it("MAC-CLIPBOARD cuts a shape with text via its own menu and pastes an independent editable copy", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("AB"))));
  const page = h.page;
  try {
    const original = await page.evaluate(async()=>{
      const {adapter,session,select}=(window as any).mac;
      const point=select(1);
      const id = await session.insertWordDrawing(point,1,{
        geometry:{x:0,y:0,width:120,height:50,rotation:0,flipH:false,flipV:false},
        layout:{mode:"floating",wrap:"none"},object:{kind:"shape",preset:"rect",text:"独立文字"},
      });
      await adapter.handle.editor.idle();
      return id;
    });
    const frame = page.locator('[data-sdk-word-object="'+original+'"]').first();
    const menu = page.getByRole("menu",{name:"Word 上下文菜单",exact:true});
    await frame.dispatchEvent("contextmenu",{clientX:300,clientY:260,button:2},{timeout:3000});
    expect(await menu.getByRole("menuitem",{name:"编辑文字",exact:true}).isEnabled({timeout:3000})).toBe(true);
    await menu.getByRole("menuitem",{name:"剪切",exact:true}).click();
    await expect.poll(()=>frame.count()).toBe(0);
    await page.locator(".doffi-word-body [data-word-source-node]").first().dispatchEvent("contextmenu",{clientX:310,clientY:220,button:2});
    await menu.getByRole("menuitem",{name:"粘贴对象",exact:true}).click({timeout:3000});
    await expect.poll(()=>page.locator(".sdk-word-drawing-text").first().textContent({timeout:2000})).toContain("独立文字");
    const result=await page.evaluate(()=>(window as any).mac.reopen());
    expect(result.map((d:any)=>d.kind)).toEqual(["shape"]);
    expect(await page.evaluate(()=>(window as any).mac.session.getDrawings()[0].nodeId)).not.toBe(original);
    await page.evaluate(async()=>{
      const {adapter}=(window as any).mac;
      await adapter.handle.executeCommand("undo");
      await adapter.handle.executeCommand("undo");
    });
    expect(await page.evaluate(()=>(window as any).mac.session.getDrawings()[0].nodeId)).toBe(original);
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-ISOLATION keeps Word font commands, preview, tab navigation and color popup position local to an independent host", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Example")))), page = h.page;
  try {
    await page.setViewportSize({width:1920,height:1080});
    await page.evaluate(async()=>{
      const w=window as any;
      const first=document.getElementById("host")!;
      first.id="first"; first.style.height="520px";
      const second=document.body.appendChild(document.createElement("div"));
      second.id="host"; second.style.cssText="width:100%;height:520px";
      const outside=document.body.appendChild(document.createElement("button"));
      outside.id="outside"; outside.className="ribbon-tool"; outside.textContent="outside";
      const style=document.head.appendChild(document.createElement("style"));
      style.textContent="#outside{background-color:rgb(255,0,0);font-size:21px}";
      w.first=w.mac;
      await w.start();
      w.first.select(0,7);
    });
    const first=page.locator("#first"), second=page.locator("#host");
    const font=first.getByRole("combobox",{name:"字体",exact:true});
    const other=second.getByRole("combobox",{name:"字体",exact:true});
    const before=await other.inputValue();
    expect(await font.getAttribute("aria-controls")).not.toBe(await other.getAttribute("aria-controls"));
    expect(await page.locator("#outside").evaluate(el=>[getComputedStyle(el).backgroundColor,getComputedStyle(el).fontSize]))
      .toEqual(["rgb(255, 0, 0)","21px"]);
    await font.fill("Arial"); await font.press("Enter");
    await expect.poll(()=>page.evaluate(()=>(window as any).first.session.canUndo)).toBe(true);
    expect(await font.inputValue()).toBe("Arial");
    expect(await other.inputValue()).toBe(before);
    const button=first.getByRole("button",{name:"展开文字颜色",exact:true});
    await button.click({timeout:3000});
    const popup=first.getByRole("menu",{name:"文字颜色",exact:true});
    await popup.waitFor({timeout:3000});
    const trigger=(await button.boundingBox())!;
    await expect.poll(async()=>{
      const gap=(await popup.boundingBox())!.y-trigger.y-trigger.height;
      return gap>=0 && gap<8;
    }).toBe(true);
    expect(await second.getByRole("menu").count()).toBe(0);
    await page.keyboard.press("Escape");
    await popup.waitFor({state:"hidden",timeout:3000});
    await page.evaluate(()=>(window as any).first.adapter.handle.setMode("readonly"));
    await font.waitFor({state:"hidden",timeout:3000});
    expect(await first.getByRole("button",{name:"加粗",exact:true}).isVisible()).toBe(false);
    await second.getByRole("tab",{name:"开始",exact:true}).press("End");
    const view=second.getByRole("tab",{name:"视图",exact:true});
    expect(await view.evaluate(el=>el.matches(":focus"))).toBe(true);
    expect(await view.getAttribute("aria-selected")).toBe("true");
    await page.evaluate(()=>(window as any).first.adapter.handle.setMode("edit"));
    expect(await font.inputValue()).toBe("Arial");
    expect(await page.evaluate(()=>{const w=window as any;return [w.mac.session.canUndo,...w.mac.errors,...w.first.errors];})).toEqual([false]);
    expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("MAC-SHAPE-TEXT creates an empty shape's first editable paragraph from Shape Format and preserves it through DOCX", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Body")))), page = h.page;
  try {
    const id = await page.evaluate(async () => {
      const { session, adapter, select } = (window as any).mac;
      const id = await session.insertWordDrawing(select(), 0, {
        geometry: { x: 0, y: 36, width: 140, height: 60, rotation: 0, flipH: false, flipV: false },
        layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect" },
      });
      await adapter.handle.editor.idle();
      return id as string;
    });
    const frame = page.locator('.doffi-word-front [data-sdk-word-object="' + id + '"]').first();
    const story = frame.locator('.sdk-word-drawing-text[contenteditable="true"]');
    const command = (name: string) => page.evaluate(name => (window as any).mac.adapter.handle.executeCommand(name), name);
    const snapshot = () => page.evaluate(async () => {
      const { session, adapter } = (window as any).mac;
      await adapter.handle.editor.idle();
      const [drawing] = session.getDrawings();
      const stories = session.getStyles().word.metadata.word.stories.filter((s: any) => s.kind === "textBox");
      return { storyId: drawing.textStoryId ?? null, count: stories.length, geometry: drawing.geometry };
    });
    const before = await snapshot();
    expect(before).toMatchObject({ storyId: null, count: 0 });
    await frame.click({ timeout: 3000 });
    const tab = page.getByRole("tabpanel", { name: "形状格式", exact: true });
    await tab.getByRole("button", { name: "编辑文字", exact: true }).click({ timeout: 3000 });
    await story.waitFor({ timeout: 3000 });
    const created = await snapshot();
    expect(created).toEqual({ ...before, storyId: expect.any(String), count: 1 });
    await page.keyboard.insertText("新文字");
    await expect.poll(() => story.textContent({ timeout: 2000 })).toContain("新文字");
    const bytes = new Uint8Array(await page.evaluate(() => (window as any).mac.exportBytes()));
    const document = new TextDecoder().decode(new Map(readDocumentZip(bytes)).get("word/document.xml")!);
    expect(document).toMatch(/<w:txbxContent>[^]*新文字[^]*<\/w:txbxContent>/);
    expect(await page.evaluate(() => (window as any).mac.reopen())).toMatchObject([{ kind: "shape", textStoryId: expect.any(String) }]);
    await page.keyboard.press("Escape");
    await frame.dblclick();
    await story.waitFor({ timeout: 3000 });
    expect(await snapshot()).toEqual(created);
    await command("undo");
    expect(await snapshot()).toEqual(created);
    expect(await story.textContent()).not.toContain("新文字");
    await command("undo");
    expect(await snapshot()).toEqual(before);
    await command("redo");
    await command("redo");
    expect(await snapshot()).toEqual(created);
    expect(await frame.textContent()).toContain("新文字");
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-COPY-PARAGRAPHS duplicates selected shapes in their respective paragraphs and undoes both at once", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("AB")) + wordParagraph(wordRun("CD")))), page = h.page;
  try {
    await page.evaluate(async () => {
      const { session, adapter, select } = (window as any).mac;
      const { chunkId } = select();
      const paragraphs = [...session.getChunk(chunkId).nodes.values()].filter((p: any) => ["AB", "CD"].includes(p.text));
      for (const [index, p] of paragraphs.entries()) {
        await session.insertWordDrawing({ chunkId, nodeId: p.nodeId }, 1, {
          geometry: { x: index * 140, y: 40, width: 100, height: 50, rotation: 0, flipH: false, flipV: false },
          layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect", text: index ? "第二" : "第一" },
        });
      }
      await adapter.handle.editor.idle();
      await adapter.handle.executeCommand("selection-pane");
    });
    const pane = page.getByRole("region", { name: "选择窗格", exact: true }), options = pane.getByRole("option");
    await options.first().click();
    await options.nth(1).click({ modifiers: ["Shift"] });
    await pane.getByRole("button", { name: "复制对象", exact: true }).click();
    await expect.poll(() => options.count()).toBe(4);
    const read = () => page.evaluate(async () => {
      const { adapter, session } = (window as any).mac;
      await adapter.handle.editor.idle();
      const objects = session.getDrawings();
      const paragraphs = session.getChunk(session.getStyles().word.chunks[0].chunkId).blocks;
      return {
        anchors: paragraphs.map((p: any) => p.text),
        positions: objects.map((d: any) => [d.geometry.x, d.geometry.y]).sort((a: number[], b: number[]) => a[0]! - b[0]!),
        texts: [...adapter.handle.editor.canvas.stage.querySelectorAll(".doffi-word-front .sdk-word-drawing-text")]
          .map((node: HTMLElement) => node.textContent).sort(),
      };
    });
    expect(await read()).toEqual({
      anchors: ["A\ufffc\ufffcB", "C\ufffc\ufffcD"], positions: [[0,40],[12,52],[140,40],[152,52]],
      texts: ["第一","第一","第二","第二"],
    });
    const copies = await page.evaluate(() => (window as any).mac.reopen());
    expect(new Set(copies.map((d: any) => d.textStoryId)).size).toBe(4);
    await page.evaluate(() => (window as any).mac.adapter.handle.executeCommand("undo"));
    expect(await read()).toEqual({ anchors: ["A\ufffcB", "C\ufffcD"], positions: [[0,40],[140,40]], texts: ["第一","第二"] });
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
  } finally { await h.close(); }
});

it.each([true, false])("MAC-RELATIVE-GROUP preserves aligned canvas geometry through grouping and ungrouping (relative width %s)", async relativeWidth => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("AB")))), page = h.page;
  try {
    const initial = await page.evaluate(async relativeWidth => {
      const { session, adapter, select } = (window as any).mac, wb = adapter.handle;
      const target = select(1), ids = [];
      for (const x of [90, 120]) ids.push(await session.insertWordDrawing(target, 1, {
        geometry: { x, y: 110, width: 60, height: 50, rotation: 0, flipH: false, flipV: false },
        layout: { mode: "floating", horizontal: "page", vertical: "page", wrap: "none",
          ...(x === 120 ? { alignH: "center", ...(relativeWidth ? { relativeWidth: { relativeFrom: "page", percent: 25 } } : {}) } : {}) },
        object: { kind: "shape", preset: "rect" },
      }));
      await wb.editor.setZoom(1.25);
      await wb.editor.idle();
      wb.drawing.select(ids);
      return session.getDrawings();
    }, relativeWidth);
    const boxes = () => page.evaluate(async () => {
      const { editor } = (window as any).mac.adapter.handle;
      await editor.idle();
      const layer = editor.canvas.stage.querySelector(".doffi-word-front");
      const origin = layer.getBoundingClientRect();
      const pt = .75 / editor.canvas.zoom;
      return [...layer.querySelectorAll('[data-word-drawing="shape"]')].map((node: HTMLElement) => {
        const rect = node.getBoundingClientRect();
        return [(rect.x - origin.x) * pt, (rect.y - origin.y) * pt, rect.width * pt, rect.height * pt];
      }).sort((a: number[], b: number[]) => a[0]! - b[0]!);
    });
    const compare = (actual: number[][], expected: number[][]) => {
      expect(actual).toHaveLength(expected.length);
      for (const [i, row] of expected.entries()) for (const [j, v] of row.entries())
        expect(actual[i]![j]!).toBeCloseTo(v, 1);
    };
    const command = (id: string) => page.evaluate(id => (window as any).mac.adapter.handle.executeCommand(id), id);
    const drawings = () => page.evaluate(() => (window as any).mac.session.getDrawings());
    const before = await boxes();
    expect(before).toHaveLength(2);
    const width = relativeWidth ? 595.3 * .25 : 60;
    expect(before[1]![2]).toBeCloseTo(width, 1);
    expect(before[1]![0]).toBeCloseTo((595.3 - width) / 2, 1);
    await command("group-drawings");
    const grouped = await drawings();
    const group = grouped.find((d: any) => d.kind === "group");
    expect(group.geometry.width).toBeCloseTo((595.3 + width) / 2 - 90, 1);
    expect(grouped.every((d: any) => !d.layout.relativeWidth && !d.layout.alignH)).toBe(true);
    compare(await boxes(), before);
    await command("undo");
    expect(await drawings()).toEqual(initial);
    compare(await boxes(), before);
    await command("redo");
    await page.evaluate(async id => {
      const { session, adapter } = (window as any).mac, wb = adapter.handle;
      await session.updateDrawing(id, { layout: {
        relativeHeight: { relativeFrom: "page", percent: 107 / 841.9 * 100 },
        relativeWidth: { relativeFrom: "page", percent: 50 },
      } });
      await wb.editor.idle();
      wb.drawing.select([id]);
    }, group.nodeId);
    const relative = await drawings(), resized = await boxes();
    expect(resized[0]![3]).toBeCloseTo(107, 1);
    await command("ungroup-drawing");
    const ungrouped = await drawings();
    expect(ungrouped).toHaveLength(2);
    for (const d of ungrouped) {
      expect(d.layout.relativeWidth).toBeUndefined();
      expect(d.layout.relativeHeight).toBeUndefined();
      expect(d.geometry.height).toBeCloseTo(107, 1);
    }
    compare(await boxes(), resized);
    const reopened = await page.evaluate(() => (window as any).mac.reopen());
    expect(reopened).toHaveLength(2);
    for (const d of reopened) expect(d.geometry.height).toBeCloseTo(107, 1);
    await command("undo");
    expect(await drawings()).toEqual(relative);
    compare(await boxes(), resized);
    await page.evaluate(() => (window as any).mac.adapter.handle.setMode("readonly"));
    compare(await boxes(), resized);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("MAC-SHAPE-RIBBON edits an imported text box in place from its contextual tab without changing history", async () => {
  const h = await openMacParityWorkbench(wordProducerDrawingFixture({ scale: 90 })), page = h.page;
  try {
    const tab = page.getByRole("tab", { name: "形状格式", exact: true });
    const frame = page.locator('.doffi-word-front [data-word-drawing="textBox"]').first();
    await frame.waitFor({ timeout: 3000 });
    expect(await tab.count()).toBe(0);
    await frame.click({ position: { x: 15, y: 15 } });
    await tab.click({ timeout: 3000 });
    const panel = page.getByRole("tabpanel", { name: "形状格式", exact: true });
    const paper = page.locator(".doffi-word-page").first(), top = (await paper.boundingBox())!.y;
    await panel.getByRole("button", { name: "布局和属性", exact: true }).click({ timeout: 3000 });
    const dialog = page.getByRole("dialog", { name: "对象布局与属性", exact: true });
    await dialog.waitFor({ timeout: 3000 });
    expect((await paper.boundingBox())!.y).toBeCloseTo(top, 1);
    await dialog.getByRole("button", { name: "取消", exact: true }).click({ timeout: 3000 });
    await panel.getByRole("button", { name: "编辑文字", exact: true }).click({ timeout: 3000 });
    const text = frame.locator('.sdk-word-drawing-text[contenteditable="true"]');
    await text.waitFor({ timeout: 3000 });
    expect(await text.textContent()).toContain("合成文本框");
    expect(await tab.isVisible()).toBe(true);
    expect((await paper.boundingBox())!.y).toBeCloseTo(top, 1);
    await text.press("Escape");
    await tab.waitFor({ state: "hidden", timeout: 3000 });
    expect(await page.getByRole("tab", { name: "开始", exact: true }).getAttribute("aria-selected")).toBe("true");
    expect(await page.evaluate(() => (window as any).mac.session.canUndo)).toBe(false);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
  } finally { await h.close(); }
});

it("keeps the narrow font picker in view, rejects fractional Word sizes and preserves selection across Tab", async () => {
  const text = "项目计划于第三季度完成。";
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun(text))));
  const { page } = h;
  try {
    page.setDefaultTimeout(5000);
    await page.setViewportSize({ width: 390, height: 844 });
    await page.evaluate(length => (window as any).mac.select(0, length), text.length);
    await page.getByRole("button", { name: "展开字体", exact: true }).click();
    const list = page.getByRole("listbox", { name: "字体选项", exact: true });
    await list.waitFor({ state: "visible" });
    const box = (await list.boundingBox())!;
    expect(box.x).toBeGreaterThanOrEqual(0); expect(box.x + box.width).toBeLessThanOrEqual(390);
    expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(390);
    await list.getByRole("option", { name: "FandolSong", exact: true }).first().click();
    const size = page.getByRole("combobox", { name: "字号", exact: true }), font = page.getByRole("combobox", { name: "字体", exact: true });
    const read = () => page.evaluate(async () => {
      const { adapter, session, errors } = (window as any).mac;
      await adapter.handle.editor.idle();
      return { vector: session.getVersionVector(), selection: await adapter.handle.editor.selection.text(), errors };
    });
    const before = await read();
    await size.fill("10.3"); await size.press("Enter");
    await expect.poll(() => size.getAttribute("aria-invalid")).toBe("true");
    expect(await read()).toEqual(before);
    await size.press("Escape"); expect(await size.getAttribute("aria-invalid")).toBe("false");
    await size.fill("10.5"); await size.press("Enter");
    await expect.poll(() => size.inputValue()).toBe("五号");
    await font.fill("FandolK"); await font.press("ArrowDown"); await font.press("Enter");
    await expect.poll(() => font.inputValue()).toBe("FandolKai");
    await font.fill("FandolSong"); await font.press("Tab");
    await expect.poll(() => size.evaluate(el => el.matches(":focus"))).toBe(true);
    expect(await font.inputValue()).toBe("FandolSong");
    await size.fill("15.5"); await size.press("Shift+Tab");
    await expect.poll(() => font.evaluate(el => el.matches(":focus"))).toBe(true);
    const after = await read();
    expect(await size.inputValue()).toBe("15.5");
    expect(after.selection).toBe(text); expect(after.errors).toEqual([]);
    expect(after.vector).not.toEqual(before.vector);
  } finally { await h.close(); }
}, 90000);

it("keeps Escape inside the active Word instance and dialog, and preserves co-authors when a tag is padded", async () => {
  const h = await openMacParityWorkbench(), { page } = h;
  try {
    await page.evaluate(async () => {
      const m = (window as any).mac;
      await m.session.setWordOptions({ bibliography: { style: "APA", sources: [
        { tag: "Ref", title: "Original", sourceType: "Book", authors: [{ last: "Lin" }, { last: "Wu" }], guid: "keep" },
      ] } });
      await m.adapter.handle.executeCommand("focus-mode");
      const other = document.body.appendChild(document.createElement("button"));
      other.id = "outside-word";
      other.focus();
    });
    const exit = page.getByRole("button", { name: "退出专注模式 (Esc)", exact: true });
    await exit.waitFor();
    await page.locator("#outside-word").press("Escape");
    expect(await exit.isVisible()).toBe(true);
    await page.evaluate(() => (window as any).mac.adapter.handle.executeCommand("citations"));
    const dialog = page.getByRole("dialog", { name: "管理源（引文管理器）" });
    await dialog.waitFor();
    await page.keyboard.press("Escape");
    await dialog.waitFor({ state: "hidden" });
    expect(await exit.isVisible()).toBe(true);
    await exit.click();
    await page.evaluate(() => (window as any).mac.adapter.handle.executeCommand("citations"));
    await dialog.getByRole("button", { name: /Ref.*Original/ }).click();
    await dialog.getByLabel("引文标记", { exact:true }).fill(" Ref ");
    await dialog.getByLabel("文献标题", { exact:true }).fill("Changed");
    await dialog.getByRole("button", { name:"保存引文源" }).click();
    await dialog.getByRole("button", { name:"应用到文档" }).click();
    await dialog.waitFor({ state: "hidden" });
    expect(await page.evaluate(() => (window as any).mac.session.getStyles().word.metadata.word.bibliography.sources))
      .toMatchObject([{ tag:"Ref", title:"Changed", authors:[{last:"Lin"},{last:"Wu"}], guid:"keep" }]);
  } finally { await h.close(); }
});

it("previews a rotated Word resize around the opposite corner without publishing an intermediate edit", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Resize")))), { page } = h;
  try {
    const id = await page.evaluate(async () => {
      const { session, adapter } = (window as any).mac;
      const target = session.getChunk("s0.c0").blocks[0].nodeId;
      const id = await session.insertWordDrawing(target, 0, {
        geometry: { x: 150, y: 120, width: 120, height: 60, rotation: 90, flipH: false, flipV: false },
        layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect" },
      });
      await adapter.handle.editor.idle();
      return id;
    });
    const frame = page.locator('.doffi-word-front [data-sdk-word-object="' + id + '"]').first();
    await frame.click();
    const corner = page.getByRole("button", { name: "缩放对象 nw" });
    await corner.waitFor({state:"visible",timeout:2500});
    const handle = (await corner.boundingBox())!;
    const before = (await frame.boundingBox())!;
    await page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2);
    await page.mouse.down(); await page.mouse.move(handle.x + handle.width / 2 + 16, handle.y + handle.height / 2 - 32);
    await page.evaluate(() => new Promise(resolve=>requestAnimationFrame(resolve)));
    const preview = (await frame.boundingBox())!;
    expect(preview.x).toBeCloseTo(before.x, 0);
    expect(preview.y + preview.height).toBeCloseTo(before.y + before.height, 0);
    expect(preview.width - before.width).toBeCloseTo(16, 0);
    expect(preview.height - before.height).toBeCloseTo(32, 0);
    expect(await page.evaluate(() => (window as any).mac.session.getDrawings()[0].geometry.width)).toBe(120);
    await page.mouse.up();
    await page.waitForFunction(() => (window as any).mac.session.getDrawings()[0].geometry.width === 144);
    const geometry = await page.evaluate(() => (window as any).mac.session.getDrawings()[0].geometry);
    expect(geometry.height).toBeCloseTo(72);
    expect(geometry.x).toBeCloseTo(144);
    expect(geometry.y).toBeCloseTo(102);
    await page.evaluate(() => (window as any).mac.session.undo());
    expect(await page.evaluate(() => (window as any).mac.session.getDrawings()[0].geometry))
      .toMatchObject({x:150,y:120,width:120,height:60});
  } finally { await h.close(); }
});

it("W08 inserts a native page field and edits first-page header independently", async () => {
  const h = await openMacParityWorkbench(), page = h.page;
  try {
    const button = (name: string) => page.getByRole("button", { name, exact: true });
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await button("页码").click({ timeout: 3000 });
    const dialog = page.getByRole("dialog", { name: "页码与页眉页脚位置" });
    await dialog.getByLabel("重新编号").check();
    await dialog.getByLabel("起始页码").fill("5");
    await dialog.getByLabel("编号格式").selectOption("upperRoman");
    await dialog.getByLabel("页脚底端距离 (pt)").fill("44");
    await dialog.getByRole("button", { name:"确定", exact: true }).click();
    await dialog.waitFor({ state:"hidden", timeout: 3000 });
    expect(await page.evaluate(() => (window as any).mac.session.getStyles().word.metadata.sections[0])).toMatchObject({
      pageNumberStart: 5, pageNumberFormat: "upperRoman", footerDistance: 44,
    });
    await button("页眉").click();
    await page.getByLabel("页眉页脚类型").selectOption("first");
    await page.waitForFunction(() => (window as any).mac.session.getStyles().word.metadata.sections[0].headers.first);
    expect(await page.getByLabel("首页不同").isChecked()).toBe(true);
    await button("删除页眉").click();
    await page.getByRole("tab", { name:"页眉和页脚",exact:true }).waitFor({state:"hidden"});
    const section = await page.evaluate(() => (window as any).mac.session.getStyles().word.metadata.sections[0]);
    expect(section.headers.first).toBeUndefined();
    expect(section.headers.default).toBeTruthy();
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
});

it("W09 edits text and image watermarks behind the page without retaining empty header DOM",async()=>{
 const h=await openMacParityWorkbench(),page=h.page;
 try {
   await page.getByRole("tab",{name:"设计",exact:true}).click();
   const dialog=page.getByRole("dialog",{name:"水印",exact:true});
   const open=()=>page.getByRole("button",{name:"水印",exact:true}).click();
   const submit=async()=>{
     await dialog.getByRole("button",{name:"确定",exact:true}).click();
     await dialog.waitFor({state:"hidden",timeout:3000});
   };
   await open();
   await dialog.getByLabel("水印文字").fill("初稿");
   await submit();
   const mark=page.locator("[data-word-watermark]").first();
   await mark.waitFor({timeout:3000});
   expect(await mark.textContent()).toBe("初稿");
   expect(await mark.evaluate(node=>getComputedStyle(node).zIndex)).toBe("-1");
   await open();
   await dialog.getByLabel("水印类型").selectOption("image");
   await dialog.getByLabel("水印图片").setInputFiles({name:"watermark.png",mimeType:"image/png",buffer:Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=","base64")});
   await submit();
   await expect.poll(()=>mark.evaluate(node=>(node as HTMLImageElement).naturalWidth)).toEqual(1);
   await open();
   await dialog.getByLabel("水印类型").selectOption("none");
   await submit();
   await mark.waitFor({state:"detached",timeout:3000});
   expect(await page.locator('.sdk-page-story[data-office-story="header"]').count()).toBe(0);
   expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
   expect(h.errors).toEqual([]);
 } finally {await h.close();}
});

const stage4Table = () => macosWordDocx(wordParagraph(wordRun("表格")) +
  '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4000"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  [["12","8"],["23",""]].map(row => "<w:tr>"+row.map(t=>'<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>'+wordParagraph(t?wordRun(t):"")+'</w:tc>').join("")+"</w:tr>").join("") +
  '</w:tbl>'+wordParagraph(""));
it("W11 commits grid, row and cell properties together and writes both header states and a calculated formula",async()=>{
  const h=await openMacParityWorkbench(stage4Table()),page=h.page;
  try {
    const cells=page.locator(".doffi-word-body table td");
    const tab=(name:string)=>page.getByRole("tab",{name,exact:true}).click({timeout:3000});
    const button=(name:string)=>page.getByRole("button",{name,exact:true}).click({timeout:3000});
    const xml=async()=>new TextDecoder().decode(readDocumentZip(new Uint8Array(await page.evaluate(()=>(window as any).mac.exportBytes()))).get("word/document.xml"));
    await cells.last().click();
    await tab("表格布局");
    await button("公式");
    const formula=page.getByRole("dialog",{name:"表格公式"});
    await formula.getByLabel("公式",{exact:true}).fill("=SUM(A1:A2)");
    expect(await formula.getByLabel("计算结果").textContent()).toBe("35");
    await formula.getByRole("button",{name:"确定",exact:true}).click();
    await formula.waitFor({state:"hidden",timeout:3000});
    expect(await xml()).toContain("SUM(A1:A2)");
    await cells.first().click();
    await tab("表格布局");
    const header=page.getByRole("button",{name:"重复标题行",exact:true});
    await header.click();
    await expect.poll(()=>header.getAttribute("aria-pressed")).toBe("true");
    expect(await xml()).toContain("<w:tblHeader");
    await header.click();
    await expect.poll(()=>header.getAttribute("aria-pressed")).toBe("false");
    expect(await xml()).toMatch(/<w:tblHeader w:val="(?:false|0)"/);
    await button("属性");
    const props=page.getByRole("dialog",{name:"表格属性"}),field=(name:string)=>props.getByLabel(name,{exact:true});
    await field("表格对齐").selectOption("center");
    await field("文字环绕").selectOption("1");
    await tab("行");
    await field("行高").fill("32pt");
    await field("行高值是").selectOption("exact");
    await field("禁止跨页断行").check();
    await tab("列");
    await field("第 1 列宽度 (pt)").fill("96");
    await tab("单元格");
    await field("单元格右边距").fill("8pt");
    await tab("边框和底纹");
    await field("右上至左下斜线").check();
    await field("单元格底纹").fill("#22ccdd");
    await props.getByRole("button",{name:"确定",exact:true}).click();
    await props.waitFor({state:"hidden",timeout:3000});
    const output=await xml();
    for(const part of ['<w:tblpPr','<w:jc w:val="center"', '<w:trHeight','w:hRule="exact"','<w:cantSplit','<w:gridCol w:w="1920"','<w:tcMar','w:w="160"','<w:tr2bl','22CCDD']) expect(output.toUpperCase()).toContain(part.toUpperCase());
    await page.evaluate(()=>(window as any).mac.reopen());
    await page.getByRole("button",{name:"撤销",exact:true}).first().click();
    await expect.poll(xml).not.toContain("<w:tr2bl");
    expect(await xml()).not.toContain('w:hRule="exact"');
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("W11 erases an interior border with Shift, merges on a normal click and exits via Escape",async()=>{
  const h=await openMacParityWorkbench(stage4Table()),page=h.page;
  try {
    const cells=page.locator(".doffi-word-body table td");
    await cells.first().click();
    await page.getByRole("tab",{name:"表格布局",exact:true}).click();
    const eraser=page.getByRole("button",{name:"擦除",exact:true});
    await eraser.click();
    const edge=async(only:boolean)=>{
      const box=(await cells.first().boundingBox())!;
      if(only)await page.keyboard.down("Shift");
      await page.mouse.click(box.x+box.width-2,box.y+box.height/2);
      if(only)await page.keyboard.up("Shift");
    };
    await edge(true);
    await expect.poll(()=>cells.first().evaluate(node=>(node as HTMLElement).style.borderRightStyle)).toBe("none");
    expect(await cells.count()).toBe(4);
    await edge(false);
    await expect.poll(()=>cells.count()).toBe(3);
    await page.keyboard.press("Escape");
    expect(await eraser.getAttribute("aria-pressed")).toBe("false");
    expect(await cells.first().textContent()).toContain("128");
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally {await h.close();}
});

it("W13 W33 uses the existing canvas to marquee several shapes and aligns them after selection",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Targets")))),page=h.page;
  try{
    await page.evaluate(async()=>{
      const {session,select,adapter}=(window as any).mac,point=select();
      for(const [x,y] of [[12,38],[102,56],[262,92]]) await session.insertWordDrawing(point,0,{
        geometry:{x,y,width:60,height:40,rotation:0,flipH:false,flipV:false},
        layout:{mode:"floating",wrap:"none"},object:{kind:"shape",preset:"rect"}});
      await adapter.handle.editor.idle();
    });
    const objects=page.locator(".doffi-word-front [data-sdk-word-object]");
    await expect.poll(()=>objects.count()).toBe(3);
    const rect=await objects.evaluateAll(nodes=>{
      const boxes=nodes.map(node=>node.getBoundingClientRect());return {left:Math.min(...boxes.map(b=>b.left)),right:Math.max(...boxes.map(b=>b.right)),top:Math.min(...boxes.map(b=>b.top)),bottom:Math.max(...boxes.map(b=>b.bottom))};
    });
    await page.getByRole("tab",{name:"布局",exact:true}).click();
    await page.getByRole("button",{name:"选择区域",exact:true}).click({timeout:3000});
    const dom=()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.element.shadowRoot.querySelectorAll("*").length);
    const before=await dom();
    await page.mouse.move(rect.left-5,rect.top-5);await page.mouse.down();await page.mouse.move(rect.right+5,rect.bottom+5,{steps:3});
    expect(await dom()).toBe(before);
    await page.mouse.up();
    await page.getByRole("tab",{name:"形状格式",exact:true}).waitFor({timeout:3000});
    expect(await dom()).toBe(before);
    const align=async(label:string)=>{
      await page.getByRole("button",{name:"对齐",exact:true}).click({timeout:3000});
      await page.getByRole("menuitem",{name:label,exact:true}).click({timeout:3000});
    };
    await align("顶端对齐");
    const geometry=()=>page.evaluate(()=>(window as any).mac.session.getDrawings().map((d:any)=>d.geometry));
    await expect.poll(async()=>new Set((await geometry()).map((g:any)=>Math.round(g.y))).size).toBe(1);
    await align("横向分布");
    await expect.poll(async()=>(await geometry()).map((g:any)=>Math.round(g.x)).sort((a:number,b:number)=>a-b)).toEqual([12,137,262]);
    await page.getByRole("button",{name:"旋转",exact:true}).click();
    await page.getByRole("menuitem",{name:"水平翻转",exact:true}).click();
    await expect.poll(async()=>(await geometry()).every((g:any)=>g.flipH)).toBe(true);
    expect(h.errors).toEqual([]);
  }finally{await h.close();}
});
it("W13 rotates and crops a CAS picture through canvas hit regions and creates a movable image comment",async()=>{
 const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Picture")))),page=h.page;
 try{
   const id=await page.evaluate(async()=>{
     const {session,adapter,select}=(window as any).mac;
     const bytes=Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="),c=>c.charCodeAt(0));
     await session.insertImage(select(),0,bytes,"image/png",{width:160,height:100});
     const pic=session.getDrawings()[0];
     await session.updateDrawing(pic.nodeId,{geometry:{...pic.geometry,x:84,y:84},layout:{mode:"floating",wrap:"none"}});
     await adapter.handle.editor.idle();return pic.nodeId;
   });
   const frame=page.locator(".doffi-word-front [data-sdk-word-object]").first();
   await frame.click({timeout:3000});
   const source=()=>page.evaluate(()=>(window as any).mac.session.getDrawings()[0]);
   const box=(await frame.boundingBox())!,x=box.x+box.width/2,y=box.y+box.height/2;
   await page.mouse.move(x,box.y-23);await page.mouse.down();await page.mouse.move(x+80,y,{steps:4});await page.mouse.up();
   await expect.poll(async()=>Math.round((await source()).geometry.rotation)).toBe(90);
   await page.getByRole("button",{name:"撤销",exact:true}).first().click();
   await expect.poll(async()=>(await source()).geometry.rotation).toBe(0);
   await frame.click();
   await page.getByRole("button",{name:"裁剪",exact:true}).click({timeout:3000});
   await page.mouse.move(box.x+1,y);await page.mouse.down();await page.mouse.move(box.x+41,y,{steps:4});await page.mouse.up();
   await expect.poll(async()=>Math.round((await source()).crop?.left*100)).toBe(25);
   await page.getByRole("button",{name:"新建批注",exact:true}).first().click({timeout:3000});
   await page.getByLabel("批注内容或回复").fill("图片内容");
   await page.getByRole("button",{name:"发送",exact:true}).click({timeout:3000});
   await expect.poll(()=>page.evaluate(()=>(window as any).mac.session.getAnnotations()[0]?.anchor)).toEqual({kind:"node-item",nodeId:id});
   expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
   expect(h.errors).toEqual([]);
 }finally{await h.close();}
});
it("W14 creates a text box and a connected elbow, then sets reference boxes, fill, stroke and wrap distances",async()=>{
 const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Objects")))),page=h.page;
 try {
   const button=(name:string)=>page.getByRole("button",{name,exact:true}).click({timeout:3000});
   const insert=()=>page.getByRole("tab",{name:"插入",exact:true}).click({timeout:3000});
   const dialog=(name:string)=>page.getByRole("dialog",{name,exact:true});
   const submit=async(name:string)=>{await dialog(name).getByRole("button",{name:"确定",exact:true}).click({timeout:3000});await dialog(name).waitFor({state:"hidden",timeout:3000});};
   await insert();await button("文本框");
   await dialog("插入文本框").getByLabel("文本框内容").fill("原生文本");
   await submit("插入文本框");
   await button("布局和属性");
   const props=dialog("对象布局与属性");
   await props.getByRole("tab",{name:"文字环绕"}).click();
   await props.getByLabel("水平位置相对于").selectOption("page");
   await props.getByLabel("垂直位置相对于").selectOption("page");
   await props.getByLabel("右侧环绕距离 (pt)").fill("16");
   await props.getByRole("tab",{name:"填充与轮廓"}).click();
   await props.getByLabel("形状填充").fill("#ccccff");
   await props.getByLabel("轮廓颜色").fill("#006600");
   await props.getByLabel("轮廓宽度 (pt)").fill("2");
   await submit("对象布局与属性");
   await insert();await button("连接线");
   const line=dialog("插入连接线");
   await line.getByLabel("连接线类型").selectOption("elbow");
   await line.getByLabel("起点对象").selectOption({index:1});
   await submit("插入连接线");
   const reopened=await page.evaluate(()=>(window as any).mac.reopen());
   expect(reopened.find((d:any)=>d.kind==="connector")).toMatchObject({connector:{routing:"elbow",startNodeId:expect.any(String)}});
   expect(reopened.find((d:any)=>d.kind==="textBox")).toMatchObject({layout:{horizontal:"page",vertical:"page",distances:{right:16}}});
   const bytes=new Uint8Array(await page.evaluate(()=>(window as any).mac.exportBytes()));
   const xml=new TextDecoder().decode(readDocumentZip(bytes).get("word/document.xml")).toUpperCase();
   expect(xml).toContain("CCCCFF");expect(xml).toContain("006600");
   expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
   expect(h.errors).toEqual([]);
 } finally {await h.close();}
});

it("W15 creates a combination chart and edits a secondary series into a scatter plot with native data",async()=>{
 const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Chart")))),page=h.page;
 try{
   const button=(name:string)=>page.getByRole("button",{name,exact:true}).click({timeout:3000});
   const dialog=page.getByRole("dialog"),field=(name:string)=>dialog.getByLabel(name,{exact:true});
   const submit=async()=>{await dialog.getByRole("button",{name:"确定",exact:true}).click({timeout:3000});await dialog.waitFor({state:"hidden",timeout:3000});};
   await page.getByRole("tab",{name:"插入",exact:true}).click();
   await button("图表");
   await field("图表类型").selectOption("combo",{timeout:3000});
   await field("图表标题").fill("需求与单价");
   await button("添加系列");
   await button("删除系列");
   await button("添加分类");
   await field("分类 4").fill("上海");
   await field("选择系列").selectOption("1");
   await field("系列名称").fill("单价");
   await field("系列颜色").fill("#cc3300");
   await field("数据标记").selectOption("square");
   await field("数值 4").fill("102");
   await field("编辑坐标轴").selectOption("secondaryValue");
   await field("坐标轴标题").fill("价格");
   await field("最大值").fill("300");
   await field("最小值").fill("0");
   expect(await dialog.locator("svg").count()).toBeGreaterThan(0);
   await submit();
   const first=(await page.evaluate(()=>(window as any).mac.reopen()))[0].chart;
   expect(first).toMatchObject({kind:"combo",title:"需求与单价",secondaryMaximum:300,axes:{secondaryValue:{title:"价格"}}});
   expect(first.categories.at(-1)).toBe("上海");
   expect(first.series[1]).toMatchObject({name:"单价",marker:"square",axis:"secondary",kind:"line",values:[2,4,6,102]});
   await button("编辑图表");
   await field("选择系列").selectOption("1");
   await field("系列类型").selectOption("scatter");
   await field("X 值 1").fill("0.5");
   await button("删除分类 2");
   await submit();
   const edited=(await page.evaluate(()=>(window as any).mac.reopen()))[0].chart;
   expect(edited.series[1]).toMatchObject({kind:"scatter",axis:"secondary",xValues:[0.5,3,4],values:[2,6,102]});
   expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
   expect(h.errors).toEqual([]);
 }finally{await h.close();}
});

it("W15 previews math, inserts native OMML, edits the tree by double click and reopens the new equation",async()=>{
 const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Equation")))),page=h.page;
 try{
   const button=(name:string)=>page.getByRole("button",{name,exact:true}).click({timeout:3000});
   const dialog=page.getByRole("dialog"),field=(name:string)=>dialog.getByLabel(name,{exact:true});
   const submit=async()=>{await dialog.getByRole("button",{name:"确定",exact:true}).click({timeout:3000});await dialog.waitFor({state:"hidden",timeout:3000});};
   await page.getByRole("tab",{name:"插入",exact:true}).click();
   await button("公式");
   await button("分数");
   await dialog.locator("math mfrac").waitFor({timeout:3000});
   await submit();
   const math=page.locator(".doffi-word-body .sdk-word-equation-view").first();
   await math.dblclick({timeout:3000});
   await field("公式文本 1").fill("z",{timeout:3000});
   expect(await dialog.locator("math").textContent()).toContain("z");
   await submit();
   await expect.poll(()=>math.textContent()).toContain("z");
   const bytes=new Uint8Array(await page.evaluate(()=>(window as any).mac.exportBytes()));
   const xml=new TextDecoder().decode(readDocumentZip(bytes).get("word/document.xml"));
   expect(xml).toContain("<m:f>");expect(xml).toContain(">z</m:t>");
   const reopened=await openMacParityWorkbench(bytes);
   try{
    await reopened.page.locator(".sdk-word-equation-view mfrac").first().waitFor({timeout:3000});
    expect(await reopened.page.locator(".sdk-word-equation-view").first().textContent()).toContain("z");
    expect(reopened.errors).toEqual([]);
   }finally{await reopened.close();}
   expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);
   expect(h.errors).toEqual([]);
 }finally{await h.close();}
});

it("stage 7 Word: notes, bookmarks, captions and content controls use live Ribbon actions and preserve editable stories",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("Alpha Beta"))+wordParagraph(wordRun("正文")))),page=h.page;
  const button=(name:string)=>page.getByRole("button",{name,exact:true});
  const dialog=(name:string)=>page.getByRole("dialog",{name,exact:true});
  const confirm=async(name:string)=>{await dialog(name).getByRole("button",{name:"确定",exact:true}).click();await dialog(name).waitFor({state:"hidden"});};
  try{
    await page.evaluate(()=>(window as any).mac.select(0,5));
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    await button("书签").click();await dialog("书签").getByLabel("书签名",{exact:true}).fill("第一节");await confirm("书签");
    expect(await page.evaluate(()=>Object.keys((window as any).mac.session.getStyles().word.bookmarkTargets))).toContain("第一节");
    await page.evaluate(()=>(window as any).mac.select(9));
    await button("交叉引用").click();await confirm("交叉引用");
    await button("内容控件").click();
    const control=dialog("内容控件");
    expect(await control.getByLabel("控件类型",{exact:true}).locator("option").allTextContents()).toEqual(["纯文本","富文本","复选框","下拉列表","日期"]);
    await control.getByLabel("控件标题",{exact:true}).fill("收件人");
    await control.getByLabel("控件值",{exact:true}).fill("李明");
    await confirm("内容控件");
    expect(await page.evaluate(()=>(window as any).mac.session.getControls()[0].alias)).toBe("收件人");
    await page.getByRole("tab",{name:"引用",exact:true}).click();
    await button("插入脚注").click();
    await dialog("插入脚注").getByLabel("注释文字",{exact:true}).fill("脚注文字");await confirm("插入脚注");
    await button("显示备注").click();
    const text=dialog("显示备注").getByLabel("注释文字",{exact:true});
    await expect.poll(()=>text.inputValue()).toBe("脚注文字");
    await text.fill("已修改的脚注");await confirm("显示备注");
    await button("下一条脚注").click();
    await expect.poll(()=>page.evaluate(async()=>{const m=(window as any).mac,n=m.session.getNotes()[0];return (await m.session.readNote(n.noteId)).text;})).toBe("已修改的脚注");
    await button("插入题注").click();
    await dialog("插入题注").getByLabel("题注文字",{exact:true}).fill("季度对比");await confirm("插入题注");
    await expect.poll(()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.stage.textContent)).toContain("季度对比");
    const fields=await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>s.getChunk(id).records.filter((r:any)=>r.field==="fields").map((r:any)=>r.value.instruction));});
    expect(fields.some((name:string)=>/^REF /.test(name))).toBe(true);
    expect(fields.some((name:string)=>/^SEQ /.test(name))).toBe(true);
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("stage 7 Word: whole-word wildcards, special characters, Go To and sidebar thread edits preserve source offsets",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("alpha alphabet beta")))),page=h.page;
  try{
    await page.evaluate(()=>(window as any).mac.adapter.handle.executeCommand("find"));
    const query=page.getByLabel("Word 查找内容",{exact:true}),pane=page.locator("[data-doffi-word-find]");
    await query.fill("alpha");
    await page.getByLabel("全字匹配",{exact:true}).check();
    await page.getByLabel("下一个匹配").click();
    await expect.poll(()=>pane.innerText()).toContain("1 / 1 项");
    await page.getByLabel("使用通配符",{exact:true}).check();
    await query.fill("a?pha");
    await page.getByLabel("下一个匹配").click();
    await expect.poll(()=>pane.innerText()).toContain("1 / 1 项");
    await query.fill("");await page.getByLabel("特殊字符",{exact:true}).selectOption("^t");
    expect(await query.inputValue()).toBe("^t");
    expect(await page.getByLabel("识别特殊字符",{exact:true}).isChecked()).toBe(true);
    await page.getByRole("tab",{name:"定位",exact:true}).click();
    await page.getByLabel("定位内容",{exact:true}).fill("1");
    await page.getByRole("button",{name:"转到",exact:true}).click();
    await page.getByRole("button",{name:"关闭查找",exact:true}).click();
    await page.evaluate(async()=>{const m=(window as any).mac,s=m.session,p=m.select(0,5);await s.addAnnotation(await s.createTextAnchor(p,0,5),"原始批注");await m.adapter.handle.editor.idle();});
    await page.getByRole("tab",{name:"审阅",exact:true}).click();
    const comments=page.getByRole("region",{name:"文档批注",exact:true});
    await comments.getByRole("button",{name:"原始批注",exact:true}).click();
    await comments.getByRole("button",{name:"编辑批注",exact:true}).click();
    await comments.getByLabel("编辑批注内容",{exact:true}).fill("新批注");
    await comments.getByRole("button",{name:"保存批注",exact:true}).click();
    await comments.getByLabel("回复批注",{exact:true}).fill("回复正文");
    await comments.getByRole("button",{name:"发送回复",exact:true}).click();
    await expect.poll(()=>comments.innerText()).toContain("回复正文");
    await page.evaluate(async()=>{const m=(window as any).mac,p=m.select();await m.session.deleteText(p,0,5);await m.adapter.handle.editor.idle();m.select(1,4);});
    await comments.getByRole("button",{name:"重新定位到所选内容",exact:true}).click();
    await expect.poll(()=>page.evaluate(()=>(window as any).mac.session.getAnnotations().map((a:any)=>[a.body,a.status,a.range?.from,a.range?.to]))).toEqual([["新批注","open",1,4],["回复正文","open",1,4]]);
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("stage 7 Word: academic catalogs keep five source styles, all sixteen authority categories, XE and field switches",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("武汉大学法律评论")))),page=h.page;
  const button=(name:string)=>page.getByRole("button",{name,exact:true});
  const dialog=(name:string)=>page.getByRole("dialog",{name,exact:true});
  const submit=async(name:string,label="确定")=>{await dialog(name).getByRole("button",{name:label,exact:true}).click();await dialog(name).waitFor({state:"hidden"});};
  try{
    await page.getByRole("tab",{name:"引用",exact:true}).click();
    await button("引文").click();
    const sources=dialog("管理源（引文管理器）");
    const choices=await sources.getByLabel("书目样式",{exact:true}).locator("option").evaluateAll(options=>options.map(o=>(o as HTMLOptionElement).value));
    expect(choices).toEqual(["APA","MLA","GB7714","Chicago","IEEE"]);
    await sources.getByLabel("引文标记",{exact:true}).fill("Law2026");
    await sources.getByLabel("文献标题",{exact:true}).fill("法律评论");
    await sources.getByLabel("作者",{exact:true}).fill("张三；Doe, Jane; Sam Lin");
    await sources.getByRole("button",{name:"保存引文源",exact:true}).click();
    await submit("管理源（引文管理器）","应用到文档");
    expect(await page.evaluate(()=>(window as any).mac.session.getStyles().word.metadata.word.bibliography.sources[0].authors)).toEqual([{last:"张三"},{last:"Doe",first:"Jane"},{last:"Lin",first:"Sam"}]);
    await page.evaluate(()=>(window as any).mac.select(0,4));
    await button("标记条目").click();
    const index=dialog("标记索引项 (XE)");
    expect(await index.getByLabel("主索引项",{exact:true}).inputValue()).toBe("武汉大学");
    await index.getByLabel("次索引项",{exact:true}).fill("法律评论");
    await index.getByLabel("页码加粗",{exact:true}).check();
    await submit("标记索引项 (XE)","标记");
    await button("插入索引").click();await submit("索引");
    await button("标记引文").click();
    const mark=dialog("标记引文目录条目 (TA)");
    await mark.getByLabel("完整引文",{exact:true}).fill("法律评论");
    await mark.getByLabel("引文类别",{exact:true}).selectOption("16");
    await submit("标记引文目录条目 (TA)","标记");
    await button("插入引文目录").click();
    const table=dialog("引文目录");await table.waitFor();
    expect(await table.getByLabel("引文目录类别",{exact:true}).locator("option").count()).toBe(17);
    await table.getByLabel("显示类别标题",{exact:true}).uncheck();
    await submit("引文目录");
    await page.getByRole("tab",{name:"插入",exact:true}).click();
    await button("域").click();const field=dialog("域");await field.waitFor();
    expect(await field.getByLabel("域名",{exact:true}).locator("option").count()).toBe(37);
    await field.getByLabel("域类别",{exact:true}).selectOption("文档信息");
    await field.getByLabel("域名",{exact:true}).selectOption("DOCPROPERTY");
    await field.getByLabel("域格式开关",{exact:true}).selectOption(" \\* Upper");
    expect(await field.getByLabel("域代码",{exact:true}).inputValue()).toBe('DOCPROPERTY "Author" \\* Upper');
    await field.getByLabel("域缓存结果",{exact:true}).fill("PENDING");
    await submit("域","插入");
    const fields=await page.evaluate(()=>{const s=(window as any).mac.session;return s.loadedChunkIds.flatMap((id:string)=>s.getChunk(id).records.filter((r:any)=>r.field==="fields").map((r:any)=>r.value.instruction.trim()));});
    expect(fields).toEqual(expect.arrayContaining(['XE "武汉大学:法律评论" \\b','INDEX \\c "2" \\h "A"','TA \\l "法律评论" \\c 16','TOA \\p','DOCPROPERTY "Author" \\* Upper']));
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("stage 7 Word: edits existing ruby at a caret, removes it, switches symbols and applies a margin drop cap",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("长江大桥")))),page=h.page;
  const dialog=(name:string)=>page.getByRole("dialog",{name,exact:true});
  const submit=async(name:string,label="确定")=>{await dialog(name).getByRole("button",{name:label,exact:true}).click();await dialog(name).waitFor({state:"hidden"});};
  const command=(id:string)=>page.evaluate(id=>(window as any).mac.adapter.handle.executeCommand(id),id);
  try{
    await page.evaluate(()=>(window as any).mac.select(0,2));
    await command("ruby");
    const ruby=dialog("拼音指南");
    await ruby.getByLabel("拼音文字",{exact:true}).fill("chang jiang");
    await ruby.getByLabel("拼音字号",{exact:true}).fill("8");
    await ruby.getByLabel("拼音对齐方式",{exact:true}).selectOption("center");
    await submit("拼音指南");
    await page.evaluate(()=>(window as any).mac.select(1,1));
    await command("ruby");
    expect(await ruby.getByLabel("基准文字",{exact:true}).inputValue()).toBe("长江");
    expect(await ruby.getByLabel("拼音文字",{exact:true}).inputValue()).toBe("chang jiang");
    expect(await ruby.getByLabel("拼音字号",{exact:true}).inputValue()).toBe("8");
    await ruby.getByLabel("拼音文字",{exact:true}).fill("cháng jiāng");
    await submit("拼音指南");
    await command("ruby");
    expect(await ruby.getByLabel("拼音文字",{exact:true}).inputValue()).toBe("cháng jiāng");
    await ruby.getByLabel("移除拼音",{exact:true}).check();await submit("拼音指南");
    await command("drop-cap");
    await dialog("首字下沉").getByLabel("首字下沉设置",{exact:true}).selectOption("margin");
    await submit("首字下沉");
    const state=await page.evaluate(async()=>{const m=(window as any).mac,p=await m.session.readParagraph(m.select(2,2));return {cap:p.properties["css:--word-drop-cap"],ruby:p.runs.some((run:any)=>run.path.some((source:any)=>source.attributes["data-word-ruby"]))};});
    expect(state).toEqual({cap:"margin",ruby:false});
    await command("symbols");
    const symbols=dialog("符号");await symbols.waitFor();
    expect(await symbols.getByLabel("符号子集",{exact:true}).locator("option").count()).toBe(6);
    await symbols.getByLabel("符号子集",{exact:true}).selectOption("数学符号");
    await symbols.getByRole("button",{name:"符号 ∑",exact:true}).click();
    expect(await symbols.innerText()).toContain("U+2211");
    await submit("符号","插入");
    expect(await page.evaluate(async()=>{const m=(window as any).mac;return (await m.session.readParagraph(m.select())).text;})).toContain("∑");
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("stage 7 Word: outline levels, hidden TOC pages and caption leaders stay distinct on refresh and removal",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("前言"))+wordParagraph(wordRun("核心章节标题")))),page=h.page;
  page.setDefaultTimeout(5000);
  const button=(name:string)=>page.getByRole("button",{name,exact:true});
  const dialog=(name:string)=>page.getByRole("dialog",{name,exact:true});
  const apply=async(name:string)=>{
    await dialog(name).getByRole("button",{name:"确定",exact:true}).click();
    await dialog(name).waitFor({state:"hidden"});
  };
  const lines=()=>page.evaluate(()=>{
    const m=(window as any).mac,s=m.session;
    return s.loadedChunkIds.flatMap((chunk:string)=>[...s.getChunk(chunk).nodes.values()].flatMap((node:any)=>
      (node.runs??[]).flatMap((run:any)=>run.embed?.source?.children.filter((line:any)=>line.attributes?.class==="sdk-field-line")
        .map((line:any)=>({title:line.children[0].children[0].text,page:line.children[2]?.children[0].text??"",leader:line.children[1]?.attributes?.style??""}))??[])));
  });
  try{
    await page.getByRole("tab",{name:"引用",exact:true}).click();
    await page.evaluate(()=>(window as any).mac.select(4,4));
    await button("添加文字").click();
    await dialog("添加文字").getByLabel("目录级别",{exact:true}).selectOption("2");
    await apply("添加文字");
    await button("插入题注").click();
    await dialog("插入题注").getByLabel("题注文字",{exact:true}).fill("同比增长");
    await apply("插入题注");
    await page.evaluate(()=>(window as any).mac.select(0,0));
    await button("目录").click();await button("自定义目录").click();
    await dialog("自定义目录").getByLabel("显示级别",{exact:true}).fill("2");
    await dialog("自定义目录").getByLabel("显示页码",{exact:true}).uncheck();
    await apply("自定义目录");
    expect(await lines()).toEqual([{title:"核心章节标题",page:"",leader:""}]);
    await button("插入表目录").click();
    await dialog("插入表目录").getByLabel("制表符前导符",{exact:true}).selectOption("dashes");
    await apply("插入表目录");
    const expected={title:"图 1 同比增长",page:"1",leader:expect.stringContaining("dashed")};
    expect(await lines()).toContainEqual(expected);
    await button("目录").click();
    const select=page.getByLabel("文档目录",{exact:true});
    await select.selectOption({label:"图表目录 2"});
    await page.getByRole("menu",{name:"目录",exact:true}).getByRole("button",{name:"更新目录",exact:true}).click();
    await page.evaluate(()=>(window as any).mac.adapter.handle.editor.idle());
    expect(await lines()).toContainEqual(expected);
    await button("目录").click();await button("删除目录").click();
    await expect.poll(lines).toEqual([{title:"核心章节标题",page:"",leader:""}]);
    await page.evaluate(async()=>{const m=(window as any).mac;await m.session.undo();await m.adapter.handle.editor.idle();});
    expect(await lines()).toContainEqual(expected);
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("stage 7 Word: the Ribbon switches review projections and decides exactly one revision at a time",async()=>{
  const h=await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("原始文字")))),page=h.page;
  page.setDefaultTimeout(5000);
  const button=(name:string)=>page.getByRole("button",{name,exact:true});
  const count=()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.getState().counts.revisions);
  try{
    await page.getByRole("tab",{name:"审阅",exact:true}).click();
    await button("修订").click();
    await page.waitForFunction(()=>(window as any).mac.session.getStyles().word.metadata.word.trackChanges===true);
    await page.evaluate(async()=>{
      const m=(window as any).mac,s=m.session,p=m.select(0,0);
      await s.insertText(p,0,"新增");await s.deleteText(p,4,6);await m.adapter.handle.editor.idle();
    });
    expect(await count()).toBe(2);
    for(const [label,mode] of [["原始状态","original"],["无标记","none"],["简单标记","simple"],["所有标记","all"]] as const){
      await button("审阅").click();await button(label).click();
      await expect.poll(()=>page.evaluate(()=>(window as any).mac.adapter.handle.editor.canvas.revisionDisplay)).toBe(mode);
    }
    await button("上一条修订").click();
    await button("拒绝").click();await button("拒绝此修订").click();
    await expect.poll(count).toBe(1);
    await button("下一条修订").click();
    await button("接受").click();await button("接受此修订").click();
    await expect.poll(count).toBe(0);
    expect(await page.evaluate(async()=>{const m=(window as any).mac;return (await m.session.readParagraph(m.select())).text;})).toBe("新增原始文字");
    expect(await page.evaluate(()=>(window as any).mac.errors)).toEqual([]);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},30000);

it("MAC-DESKTOP-WORD aligns the compact Home controls, reaches overflow groups and keeps editable statistics in sync", async () => {
  const h = await openMacParityWorkbench(macosWordDocx(wordParagraph(wordRun("甲、GPU/CPU，乙—丙。"))));
  const page = h.page;
  try {
    await page.setViewportSize({ width: 1120, height: 720 });
    await page.locator('.doffi-wb-root[data-compact="true"]').waitFor();
    expect(await page.locator(".wb-ribbon .ribbon-group").evaluateAll(groups =>
      groups.slice(4, 7).map(group => group.getBoundingClientRect().right),
    )).toEqual([909, 973, 1034]);
    const metrics = await page.evaluate(() => {
      const box = (selector: string) => document.querySelector(selector)!.getBoundingClientRect();
      const ribbon = box(".wb-ribbon");
      return {
        ribbon: [ribbon.x, ribbon.y, ribbon.right, ribbon.bottom],
        status: box(".wb-status").height,
        font: box(".font-group .font-family-field").x,
        size: box(".font-group .font-size-field").x,
        boundaries: [...document.querySelectorAll(".wb-ribbon .ribbon-group")].slice(0, 3).map(group => group.getBoundingClientRect().right),
      };
    });
    expect(metrics).toEqual({ ribbon: [8, 70, 1112, 144], status: 28, font: 111, size: 212, boundaries: [101, 474, 809] });
    await page.getByRole("button", { name: "字体…", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "字体", exact: true });
    const eastAsia = dialog.getByLabel("东亚字体", { exact: true });
    await eastAsia.press("ArrowDown");
    await expect.poll(() => eastAsia.getAttribute("aria-expanded")).toBe("true");
    await eastAsia.press("Escape");
    expect(await dialog.isVisible()).toBe(true);
    await eastAsia.press("Escape");
    await dialog.waitFor({ state: "hidden", timeout: 3000 });
    expect(await page.evaluate(() => (window as any).mac.session.canUndo)).toBe(false);
    const count = page.getByRole("button", { name: "查看字数统计" });
    await expect.poll(() => count.innerText()).toBe("7 个字");
    await count.click();
    const pane = page.getByRole("region", { name: "字数统计", exact: true });
    await expect.poll(() => pane.locator("p").allTextContents()).toEqual(["字数 7", "字符数（计空格） 14", "字符数（不计空格） 14", "段落 1"]);
    await page.getByRole("button", { name: "关闭字数统计" }).click();
    await page.evaluate(async () => {
      const { session, select } = (window as any).mac;
      await session.insertText(select(), 0, "追加");
    });
    await expect.poll(() => count.innerText()).toBe("9 个字");
    await page.setViewportSize({ width: 480, height: 720 });
    const right = page.getByRole("button", { name: "向右滚动功能区" });
    await right.click();
    await expect.poll(() => page.locator(".wb-ribbon").evaluate(el => el.scrollLeft)).toBeGreaterThan(0);
    await page.getByRole("tab", { name: "插入", exact: true }).click();
    await expect.poll(() => page.locator(".wb-ribbon").evaluate(el => el.scrollLeft)).toBe(0);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("W13 keeps inline pictures with native aspect locks visible, editable and proportional on reopen", async () => {
  const parts = new Map(readDocumentZip(new Uint8Array(await readFile("examples/docx/03-images.docx"))));
  const xml = new TextDecoder().decode(parts.get("word/document.xml"));
  parts.set("word/document.xml", new TextEncoder().encode(xml.replace("<a:graphic>",
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic>')));
  const h = await openMacParityWorkbench(writeOpcZip(parts));
  try {
    const { page } = h;
    const locked = await page.evaluate(() => (window as any).mac.session.getDrawings()
      .find((d: any) => d.kind === "image" && d.layout.lockAspectRatio));
    expect(locked).toBeDefined();
    const frame = page.locator('[data-sdk-word-object="' + locked.nodeId + '"]');
    const setMode = (mode: string) => page.evaluate(async (value) => {
      const editor = (window as any).mac.adapter.handle.editor;
      editor.setMode(value);
      await editor.idle();
    }, mode);
    await setMode("readonly");
    await frame.waitFor({ state: "visible" });
    const original = (await frame.boundingBox())!;
    expect(original.width).toBeCloseTo(96, 1);
    expect(original.height).toBeCloseTo(96, 1);
    await setMode("edit");
    await frame.click();
    const handle = (await page.getByRole("button", { name: "缩放对象 se", exact: true }).boundingBox())!;
    await page.mouse.move(handle.x + 4, handle.y + 4);
    await page.mouse.down();
    await page.mouse.move(handle.x + 36, handle.y + 12);
    await page.mouse.up();
    await page.waitForFunction(id => (window as any).mac.session.getDrawings()
      .find((d: any) => d.nodeId === id)?.geometry.width > 72, locked.nodeId);
    const resized = await page.evaluate(async () => (await (window as any).mac.reopen())
      .find((d: any) => d.layout.lockAspectRatio));
    expect(resized.geometry.width).toBeGreaterThan(72);
    expect(resized.geometry.height).toBeCloseTo(resized.geometry.width, 3);
    await page.getByRole("button", { name: "撤销", exact: true }).first().click();
    await expect.poll(async () => (await frame.boundingBox())?.width).toBeCloseTo(original.width, 2);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
  } finally { await h.close(); }
}, 30000);

it("reports the requested final page despite a visible strip of the previous sheet in a tall window", async () => {
  const h = await openMacParityWorkbench(new Uint8Array(await readFile("examples/docx/05-long-page-break.docx")));
  try {
    await h.page.setViewportSize({width:1280,height:1500});
    const result = await h.page.evaluate(async () => {
      const editor = (window as any).mac.adapter.handle.editor, canvas = editor.canvas;
      await canvas.measureAll();
      const last = canvas.layout.pageCount() - 1;
      await canvas.jumpToPage(last);
      await editor.idle();
      const selected = editor.getState().pageIndex;
      const clamped = canvas.element.scrollTop < canvas.layout.scrollTopForPage(last);
      await editor.setZoom(.65);
      const zoomed = editor.getState().pageIndex;
      await editor.setZoom(1);
      canvas.element.scrollTop = 0;
      await canvas.syncViewport();
      await editor.idle();
      return {last,selected,clamped,zoomed,first:editor.getState().pageIndex};
    });
    expect(result.clamped).toBe(true);
    expect(result.selected).toEqual(result.last);
    expect(result.zoomed).toEqual(result.last);
    expect(result.first).toEqual(0);
  } finally { await h.close(); }
});

it("macOS table split and undo keep the focused row visible exactly once and editable in its current table", async () => {
  const rows = ["标题", "今日交付", "明日计划"].map(text =>
    "<w:tr><w:tc>" + wordParagraph(wordRun(text)) + "</w:tc></w:tr>").join("");
  const h = await openMacParityWorkbench(macosWordDocx(
    wordParagraph(wordRun("进度")) + '<w:tbl><w:tblGrid><w:gridCol w:w="4200"/></w:tblGrid>' + rows + "</w:tbl>"));
  const { page } = h;
  const tables = page.locator(".doffi-word-body table");
  const source = tables.locator("td").filter({ hasText: "今日交付" });
  const counts = async () => {
    await page.evaluate(() => (window as any).mac.adapter.handle.editor.idle());
    return tables.evaluateAll(elements => elements.map(t => (t as HTMLTableElement).rows.length));
  };
  try {
    await source.click();
    await page.getByRole("tab", {name:"表格布局",exact:true}).click();
    await page.getByRole("button", {name:"拆分表格",exact:true}).click();
    expect(await counts()).toEqual([1, 2]);
    expect(await source.count()).toBe(1);
    await page.getByRole("button", {name:"撤销",exact:true}).click();
    expect(await counts()).toEqual([3]);
    await page.getByRole("button", {name:"重做",exact:true}).click();
    expect(await counts()).toEqual([1, 2]);
    await page.getByRole("button", {name:"撤销",exact:true}).click();
    expect(await counts()).toEqual([3]);
    await source.click();
    await page.keyboard.insertText("已核");
    expect(await counts()).toEqual([3]);
    expect(await tables.locator("tr").nth(1).textContent()).toContain("已核");
    await page.evaluate(() => (window as any).mac.reopen());
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});

it("macOS table input targets a formatted empty paragraph without changing the previous cell", async () => {
  const empty = wordParagraph("", '<w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="24"/></w:rPr>');
  const h = await openMacParityWorkbench(macosWordDocx(
    wordParagraph(wordRun("进度")) + '<w:tbl><w:tblGrid><w:gridCol w:w="2100"/><w:gridCol w:w="2100"/></w:tblGrid>' +
    "<w:tr><w:tc>" + wordParagraph(wordRun("完成数量")) + "</w:tc><w:tc>" + empty + "</w:tc></w:tr></w:tbl>"));
  const { page } = h;
  const cells = page.locator(".doffi-word-body table td");
  const values = async () => {
    await page.evaluate(() => (window as any).mac.adapter.handle.editor.idle());
    return cells.allTextContents();
  };
  try {
    await cells.first().click();
    const target = cells.nth(1);
    expect(await target.locator("[data-word-paragraph-mark]").count()).toBe(1);
    await target.click();
    await page.keyboard.insertText("123");
    expect(await values()).toEqual(["完成数量", "123"]);
    await page.evaluate(() => (window as any).mac.reopen());
    await page.getByRole("button", {name:"撤销",exact:true}).click();
    expect(await values()).toEqual(["完成数量", ""]);
    await page.getByRole("button", {name:"重做",exact:true}).click();
    expect(await values()).toEqual(["完成数量", "123"]);
    expect(await page.evaluate(() => (window as any).mac.errors)).toEqual([]);
    expect(h.errors).toEqual([]);
  } finally { await h.close(); }
});
