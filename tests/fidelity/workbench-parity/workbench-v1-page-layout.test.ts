import { readFile } from "node:fs/promises";
import { expect, it } from "vitest";
import { readDocumentZip, writeOpcZip } from "../../../packages/office/src/document-zip.js";
import {
  createWorkbenchV3Browser,
  workbenchRepository,
  reactWorkbenchTestHelpers,
} from "../shared/workbench-v3-harness.js";

it("keeps source paragraph spacing and list indents exactly once in preview, editing and print", async () => {
  const bytes = await readFile(
    workbenchRepository + "/examples/docx/01-text-numbering.docx",
  );
  const h = await createWorkbenchV3Browser({
    viewport: { width: 768, height: 960 },
    entry: `
${reactWorkbenchTestHelpers}
import {InMemoryChunkStore,createWordKernelSession} from "@doffi/core";
import {importDocxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/docx-chunk-codec.ts")};
import {WordWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};
import {renderWordV3Print} from "@doffi/render";
window.start=async()=>{
 const store=new InMemoryChunkStore({formatVersion:2,documentId:"visual-source",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
 await importDocxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(bytes.toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"visual-source"});
 const session=createWordKernelSession({store,actorId:"visual",clientOptions:{inlineFallback:true}});await session.open();
 const fonts=[{family:"Doffi Sans SC",aliases:["Noto Sans CJK SC"],fallbackOnly:true,load:()=>fetch("/fonts/sans-regular.woff2").then(r=>r.arrayBuffer())}];
 const adapter=mountReactWorkbench(document.getElementById("host"),WordWorkbench,{session,mode:"readonly",fonts});await adapter.handle.ready;
 window.visual={store,session,adapter,fonts,renderWordV3Print};
};`,
  });
  try {
    await h.page.evaluate(async () => {
      await (window as any).start();
    });
    for (const mode of ["readonly", "edit"]) {
      const geometry = await h.page.evaluate(async (mode) => {
        const { adapter } = (window as any).visual;
        adapter.update({ mode });
        const wb = adapter.handle;
        await wb.editor.idle();
        const stage = wb.editor.canvas.stage,
          paper = stage.querySelector(".word-v3-page").getBoundingClientRect();
        const paragraphs = [
          ...stage.querySelectorAll("h1[data-node-id],p[data-node-id]"),
        ].map((node: any) => {
          const r = node.getBoundingClientRect();
          return {
            text: node.textContent,
            x: r.x - paper.x,
            y: r.y - paper.y,
            h: r.height,
            w: r.width,
            font: getComputedStyle(node).font,
          };
        });
        const bold = stage.querySelector('[data-node-id="n11"]'),
          italic = stage.querySelector('[data-node-id="n12"]');
        return {
          paper: { x: paper.x, y: paper.y, w: paper.width },
          paragraphs,
          bold: getComputedStyle(bold).fontWeight,
          italic: getComputedStyle(italic).fontStyle,
        };
      }, mode);
      expect(geometry.paper.x).toBe(24);
      expect(geometry.paragraphs[0]!.x).toBe(96);
      expect(geometry.paragraphs[0]!.y).toBe(96);
      expect(
        geometry.paragraphs[1]!.y -
          geometry.paragraphs[0]!.y -
          geometry.paragraphs[0]!.h,
      ).toBeCloseTo(8, 1);
      expect(geometry.paragraphs[2]!.x).toBe(144);
      expect(geometry.paragraphs[3]!.x).toBe(168);
      expect(geometry.paragraphs[2]!.w).toBeCloseTo(
        geometry.paragraphs[0]!.w - 48,
        1,
      );
      expect(geometry.bold).toBe("700");
      expect(geometry.italic).toBe("italic");
    }
    const print = await h.page.evaluate(async () => {
      const v = (window as any).visual;
      const result = await v.renderWordV3Print(v.session, {
        document,
        fonts: v.fonts,
      });
      try {
        const page = result.pages[0],
          b = page.getBoundingClientRect(),
          p = page
            .querySelector('[data-node-id="n13"]')
            .getBoundingClientRect();
        return { pages: result.pages.length, indent: p.x - b.x };
      } finally {
        result.dispose();
      }
    });
    expect(print.pages).toBe(1);
    expect(print.indent).toBeCloseTo(144, 1);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
}, 60000);

it("keeps one slide mounted while the Office plane shows native notes, document comments and replies", async () => {
  const bytes = await readFile(
    workbenchRepository + "/examples/pptx/13-multi-slide.pptx",
  );
  const h = await createWorkbenchV3Browser({
    viewport: { width: 768, height: 960 },
    entry: `
 ${reactWorkbenchTestHelpers}
 import {InMemoryChunkStore,createPresentationKernelSession} from "@doffi/core";
 import {importPptxToChunkedPackage} from ${JSON.stringify(workbenchRepository + "/packages/office/src/pptx-chunk-codec.ts")};
 import {PresentationWorkbench} from ${JSON.stringify(workbenchRepository + "/packages/editor/src/react-workbench/presentation/PresentationWorkbench.tsx")};
 import {mountPresentationV3Stage} from "@doffi/render";
 window.start=async()=>{const store=new InMemoryChunkStore({formatVersion:2,documentId:"visual-ppt",kind:"presentation",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importPptxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(bytes.toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"visual-ppt"});const session=createPresentationKernelSession({store,actorId:"visual",clientOptions:{inlineFallback:true}});await session.open();const adapter=mountReactWorkbench(document.getElementById("host"),PresentationWorkbench,{session,mode:"edit"});await adapter.handle.ready;window.visual={session,adapter,mountPresentationV3Stage};};`,
  });
  try {
    await h.page.evaluate(async () => {
      await (window as any).start();
    });
    const result = await h.page.evaluate(() => {
      const stage = (window as any).visual.adapter.handle.editor.stage,
        paper = stage.slide.getBoundingClientRect(),
        plane = stage.root.querySelector(".presentation-v3-document"),
        notes = stage.root.querySelector(".sdk-ppt-notes");
      return {
        count: stage.mountedSlideCount,
        scale: stage.scale,
        width: paper.width,
        height: paper.height,
        notes: !!notes,
        classic: plane.textContent.includes("经典批注：补充交付细节。"),
        modern: plane.textContent.includes("现代批注：object"),
        reply: plane.textContent.includes("回复：已记录。"),
        notesGap: notes.getBoundingClientRect().top - paper.bottom,
      };
    });
    expect(result).toEqual({
      count: 1,
      scale: 0.5,
      width: 640,
      height: 360,
      notes: true,
      classic: true,
      modern: true,
      reply: true,
      notesGap: 12,
    });
    const reuse = await h.page.evaluate(async () => {
      const {session,adapter}=(window as any).visual,stage=adapter.handle.editor.stage;
      const group=stage.root.querySelector(".sdk-ppt-comments > div"),load=session.loadSlide.bind(session),audit=stage.auditFonts.bind(stage),build=stage.builder.build.bind(stage.builder);
      let loads=0,audits=0,builds=0;session.loadSlide=async(...args:any[])=>{loads++;return load(...args);};stage.auditFonts=(...args:any[])=>{audits++;return audit(...args);};stage.builder.build=(...args:any[])=>{builds++;return build(...args);};
      await stage.showSlide(1);await stage.showSlide(0);
      const reused=group===stage.root.querySelector(".sdk-ppt-comments > div");session.loadSlide=load;stage.auditFonts=audit;stage.builder.build=build;
      return {loads,audits,builds,reused};
    });
    expect(reuse).toEqual({loads:2,audits:2,builds:2,reused:true});
    for(const [width,pitch] of [[1280,100],[768,80],[1280,100]]){
      await h.page.setViewportSize({width:width!,height:960});
      await expect.poll(()=>h.page.locator('.wb-ppt-thumbnails button').evaluateAll(items=>items.length>1?parseFloat((items[1] as HTMLElement).style.top)-parseFloat((items[0] as HTMLElement).style.top):0)).toBe(pitch);
      expect(await h.page.locator('.wb-ppt-thumbnails button').first().evaluate(element=>element.getBoundingClientRect().height)).toBeLessThanOrEqual(pitch!);
    }
    const bounded = await h.page.evaluate(async () => {
      const {session,mountPresentationV3Stage}=(window as any).visual,slides=session.getSlides(),load=session.loadSlide.bind(session);
      const views=await Promise.all(slides.map((slide:any)=>load(slide.chunkId))),review=views.find((view:any)=>view.annotations.some((a:any)=>a.original?.bodyNodeId));
      const annotation=review.annotations.find((a:any)=>a.original?.bodyNodeId),bodyId=annotation.original.bodyNodeId,root=review.nodes.get(bodyId);
      const text={nodeId:"review-probe-text",sourceIdentity:false,tagName:"#text",attributes:{},properties:{},parentId:bodyId,children:[],text:"Probe测试"};
      const nodes=new Map(review.nodes);nodes.set(bodyId,{...root,attributes:{...root.attributes,style:"--office-font-ascii:monospace;--office-font-east-asia:serif;--office-text-color:#cc1122"},children:[text]});
      const descriptors=Array.from({length:20},(_,i)=>({...review.descriptor,chunkId:"review-"+i,commentCount:1}));
      const reviewViews=new Map(descriptors.map(descriptor=>[descriptor.chunkId,{...review,chunkId:descriptor.chunkId,nodes,descriptor}]));
      const requested:string[]=[];
      const proxy=new Proxy(session,{get(target,key){if(key==="getSlides")return()=>[{...slides[0],commentCount:0},...descriptors];if(key==="loadSlide")return async(id:string)=>{requested.push(id);return id.startsWith("review-")?reviewViews.get(id):{...await load(id),annotations:[]};};const value=target[key];return typeof value==="function"?value.bind(target):value;}});
      const host=document.createElement("div");host.style.cssText="width:800px;height:600px";document.body.append(host);
      const options={layout:"document",prewarm:false,maxNodes:50000};const stage=mountPresentationV3Stage(host,proxy,options);await stage.ready;
      const initial=requested.filter(id=>id.startsWith("review-")).length;
      const ascii=stage.root.querySelector('.sdk-ppt-comments [data-review-chunk-id=review-0] [data-presentation-text-leaf] [data-office-font-role="ascii"]'),east=stage.root.querySelector('.sdk-ppt-comments [data-review-chunk-id=review-0] [data-presentation-text-leaf] [data-office-font-role="east-asia"]');
      const styles={ascii:ascii.style.fontFamily,east:east.style.fontFamily,color:getComputedStyle(ascii).color};
      await stage.refresh();const repeated=requested.filter(id=>id.startsWith("review-")).length;
      [...stage.root.querySelectorAll("button")].find((button:any)=>button.textContent==="更多批注").click();await stage.settled();
      const expanded=requested.filter(id=>id.startsWith("review-")).length;
      descriptors.push(...descriptors.splice(0,8));await stage.refresh();
      const cached=stage.reviews.size,evicted=!stage.reviews.has("review-0");
      const groups=(current:any)=>[...current.root.querySelectorAll(".sdk-ppt-comments > [data-review-chunk-id]")].map((group:any)=>group.dataset.reviewChunkId);
      // Reset to a fresh four-page window; direct jumps must include the active page.
      stage.dispose();const jumped=mountPresentationV3Stage(host,proxy,options);await jumped.ready;
      await jumped.showSlide("review-19");const late=groups(jumped),lateCache=jumped.reviews.size;
      const lateGroup=jumped.root.querySelector('[data-review-chunk-id="review-19"]');
      [...jumped.root.querySelectorAll("button")].find((button:any)=>button.textContent==="更多批注").click();await jumped.settled();
      const expandedLate=groups(jumped),retained=lateGroup===jumped.root.querySelector('[data-review-chunk-id="review-19"]');
      await jumped.showSlide("review-9");const inWindow=groups(jumped);
      await jumped.showSlide(slides[0].chunkId);const unannotated=groups(jumped),released=!jumped.reviews.has("review-19");
      options.maxNodes=1;let rejected=false;try{await jumped.refresh();}catch(error:any){rejected=error.code==="ResourceLimitExceeded";}
      const remaining=jumped.root.querySelector(".presentation-v3-document").childElementCount;jumped.dispose();host.remove();
      return {initial,repeated,expanded,cached,evicted,styles,rejected,remaining,late,lateCache,expandedLate,retained,inWindow,unannotated,released};
    });
    expect(bounded).toEqual({initial:4,repeated:4,expanded:8,cached:8,evicted:true,styles:{ascii:"monospace",east:"serif",color:"rgb(204, 17, 34)"},rejected:true,remaining:0,late:["review-8","review-9","review-10","review-19"],lateCache:4,expandedLate:["review-8","review-9","review-10","review-11","review-12","review-13","review-14","review-19"],retained:true,inWindow:["review-8","review-9","review-10","review-11","review-12","review-13","review-14","review-15"],unannotated:["review-8","review-9","review-10","review-11","review-12","review-13","review-14","review-15"],released:true});
    await h.page
      .getByRole("slider", { name: "幻灯片缩放", exact: true })
      .press("End");
    expect(
      await h.page.evaluate(
        () => (window as any).visual.adapter.handle.editor.stage.scale,
      ),
    ).toBe(4);
    expect(h.errors).toEqual([]);
  } finally {
    await h.close();
  }
}, 60000);

it("starts editing in body text when the first page has a background textbox", async () => {
  const files=new Map(readDocumentZip(new Uint8Array(await readFile(workbenchRepository+"/examples/docx/01-text-numbering.docx"))));
  const xml=new TextDecoder().decode(files.get("word/document.xml"));
  const drawing='<w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:anchor distT="25400" distB="38100" distL="38100" distR="50800" simplePos="0" relativeHeight="1" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>152400</wp:posOffset></wp:positionV><wp:extent cx="1524000" cy="1016000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="1" name="Native shape"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1524000" cy="1016000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FACC15"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Background text</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
  files.set("word/document.xml",new TextEncoder().encode(xml.replace(/<w:body>[\s\S]*<\/w:body>/,'<w:body><w:p>'+drawing+'<w:r><w:t>Body first</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body>')));
  const bytes=writeOpcZip(files);
  const h=await createWorkbenchV3Browser({entry:reactWorkbenchTestHelpers+`
import {InMemoryChunkStore,createWordKernelSession} from "@doffi/core";
import {importDocxToChunkedPackage} from ${JSON.stringify(workbenchRepository+"/packages/office/src/docx-chunk-codec.ts")};
import {WordWorkbench} from ${JSON.stringify(workbenchRepository+"/packages/editor/src/react-workbench/word/WordWorkbench.tsx")};
import {renderWordV3Print} from "@doffi/render";
window.start=async()=>{const store=new InMemoryChunkStore({formatVersion:2,documentId:"background",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importDocxToChunkedPackage(Uint8Array.from(atob(${JSON.stringify(Buffer.from(bytes).toString("base64"))}),c=>c.charCodeAt(0)),store,{documentId:"background"});const session=createWordKernelSession({store,actorId:"body-caret",clientOptions:{inlineFallback:true}});await session.open();const adapter=mountReactWorkbench(document.getElementById("host"),WordWorkbench,{session,mode:"edit"});await adapter.handle.ready;window.background={session,adapter,renderWordV3Print};};`});
  try{
    await h.page.evaluate(async()=>{await (window as any).start();});
    const result=await h.page.evaluate(()=>{const {adapter}=(window as any).background,e=adapter.handle.editor,stage=e.canvas.stage,point=e.selection.range.focus;const background=stage.querySelector('.word-v3-behind [data-word-source-node]');return {background:!!background,firstIsBehind:stage.querySelector('[data-word-source-node]')===background,body:!!stage.querySelector('.word-v3-body [data-word-source-node="'+point.nodeId+'"]')};});
    expect(result).toEqual({background:true,firstIsBehind:true,body:true});
    const printed=await h.page.evaluate(async()=>{const {session,renderWordV3Print}=(window as any).background,print=await renderWordV3Print(session,{document});try{return print.pages[0].querySelector(".word-v3-behind").textContent.includes("Background text");}finally{print.dispose();}});
    expect(printed).toBe(true);expect(h.errors).toEqual([]);
  }finally{await h.close();}
},60000);
