import { readFile } from "node:fs/promises";
import { afterAll, beforeAll, expect, it } from "vitest";
import { encodeChunkSnapshot, InMemoryChunkStore } from "@doffi/core";
import { createPresentationSource, createPresentationChunkPlan, openDocument } from "@doffi/core/internal";
import { createPresentationV3Browser, presentationV3StoreData } from "../shared/presentation-v3-harness.mjs";

let browser: Awaited<ReturnType<typeof createPresentationV3Browser>>;
beforeAll(async()=>{browser=await createPresentationV3Browser();});
afterAll(async()=>{await browser?.close();});
const encode=(value:string)=>new TextEncoder().encode(value),decode=(value:Uint8Array)=>new TextDecoder().decode(value);
async function source(text:string,font?:string) {
  const files=new Map(createPresentationSource({documentId:"mac-ppt-font"})),metadata=JSON.parse(decode(files.get("metadata.json")!));
  metadata.presentation.objects.push({nodeId:"font-object",kind:"text"});
  const content='<section data-node-id="slide-root-1" data-office-kind="slide" data-office-story="slide"><div data-node-id="font-object" data-office-kind="text" data-office-x="20" data-office-y="20" data-office-width="700" data-office-height="120"><p data-node-id="font-p"><span data-node-id="font-run"'+(font?' style="font-family:&quot;'+font+'&quot;;--office-font-east-asia:&quot;'+font+'&quot;;--office-font-ascii:&quot;'+font+'&quot;"':"")+'>'+text+'</span></p></div></section>';
  files.set("content.html",encode(decode(files.get("content.html")!).replace(/<section data-node-id="slide-root-1"[\s\S]*?<\/section>/,content)));
  files.set("metadata.json",encode(JSON.stringify(metadata)));
  // This independent source leaves the font unspecified unless a run requests it.
  files.set("styles.css",encode(".theme-default{color:#111}p{margin:0}span{font-size:18pt}"));
  const plan=createPresentationChunkPlan(openDocument(files,{kind:"presentation"})),store=new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens,plan.styles.themeCss);
  for(const snapshot of plan.snapshots)await store.commitChunkSnapshot(snapshot.chunkId,encodeChunkSnapshot(snapshot),Math.max(0,...snapshot.operations.map(op=>op.clock)));
  return presentationV3StoreData(store);
}

it("MAC-PPT-FONT audits real CJK glyphs with fixed open fonts, reports absent glyphs and excludes fullwidth and other whitespace without editing source",async()=>{
  const family="Mac Parity Fixed Serif",rare="𲎯",text="中文　 \t"+rare;
  const font=Buffer.from(await readFile(new URL("../../../apps/playground/src/assets/word-fonts/serif-regular.woff2",import.meta.url))).toString("base64");
  const result=await browser.page.evaluate(async({data,font,family})=>{
    const w=window as unknown as Record<string,any>,s=w.presentationV3.createPresentationKernelSession({actorId:"font-audit",store:await w.presentationV3Store(data),clientOptions:{inlineFallback:true}});await s.open();
    const before=JSON.stringify(s.getSlide(s.loadedChunkIds[0]).projection),host=document.getElementById("host")!,errors:string[]=[];
    const fonts=[{family,aliases:[],load:async()=>Uint8Array.from(atob(font),character=>character.charCodeAt(0)).buffer}],stage=w.presentationV3.mountPresentationV3Stage(host,s,{fonts,prewarm:false,onError:(error:Error)=>errors.push(error.message)});
    try {
      await stage.ready;const probes=stage.fontProbes,missing=probes.missing,calls:string[]=[],raster:string[]=[],measured:string[]=[],fill=CanvasRenderingContext2D.prototype.fillText,measure=CanvasRenderingContext2D.prototype.measureText;
      probes.clear();probes.missing=function(key:string,create:()=>boolean){calls.push(key.slice(key.indexOf("\0")+1));return missing.call(this,key,create);};
      CanvasRenderingContext2D.prototype.fillText=function(value:string,...args:[number,number,number?]){if(this.font.includes(family))raster.push(value);return fill.call(this,value,...args);};
      CanvasRenderingContext2D.prototype.measureText=function(value:string){if(this.font.includes(family))measured.push(value);return measure.call(this,value);};
      let diagnostics;try{diagnostics=stage.auditFonts(false);}finally{CanvasRenderingContext2D.prototype.fillText=fill;CanvasRenderingContext2D.prototype.measureText=measure;probes.missing=missing;}
      return{diagnostics,calls,raster,measured,roles:[...stage.slide.querySelectorAll('[data-office-font-role="east-asia"]')].map((node:HTMLElement)=>node.dataset.officeScript),text:stage.objectElement("font-object").textContent,loaded:document.fonts.check('20px "'+family+'"'),same:before===JSON.stringify(s.getSlide(s.loadedChunkIds[0]).projection)&&!s.canUndo,errors};
    }finally{stage.dispose();await s.dispose();}
  },{data:await source(text,family),font,family});
  expect(result.loaded).toBe(true);expect(result.same).toBe(true);expect(result.text).toBe(text);expect(result.errors).toEqual([]);
  expect(result.roles.length).toBeGreaterThan(0);expect(result.roles.every(role=>role==="east-asia")).toBe(true);
  expect(result.calls).toContain("中");expect(result.calls).toContain("文");expect(result.calls).toContain(rare);expect(result.measured).toContain("中");expect(result.raster).toContain(rare);
  for(const whitespace of ["　"," ","\t"]) {expect(result.calls).not.toContain(whitespace);expect(result.raster).not.toContain(whitespace);}
  const fixed=result.diagnostics.find((font:{requestedFamily:string})=>font.requestedFamily===family)!;expect(fixed).toMatchObject({requestedFamily:family,selectedFamily:family,substituted:false,glyphAuditComplete:true});expect(fixed.missingCharacters).not.toContain("中");expect(fixed.missingCharacters).not.toContain("文");expect(fixed.missingCharacters).toContain(rare);expect(fixed.missingCharacters).not.toContain("　");
},30000);

it("MAC-PPT-FONT keeps SDK defaults outside document substitutions and font diagnostics isolated between current stages",async()=>{
  const result=await browser.page.evaluate(async({plain,explicit})=>{
    const w=window as unknown as Record<string,any>,sessions:any[]=[],stages:any[]=[],errors:string[]=[];
    try {
      for(const data of [plain,explicit]){const s=w.presentationV3.createPresentationKernelSession({actorId:"font-isolation-"+sessions.length,store:await w.presentationV3Store(data),clientOptions:{inlineFallback:true}});await s.open();sessions.push(s);const host=document.createElement("div");host.style.cssText='width:800px;height:450px;font-family:"Absent SDK Chrome Face",sans-serif';document.getElementById("host")!.append(host);const stage=w.presentationV3.mountPresentationV3Stage(host,s,{prewarm:false,onError:(error:Error)=>errors.push(error.message)});stages.push(stage);await stage.ready;}
      const before=sessions.map(s=>JSON.stringify(s.getSlide(s.loadedChunkIds[0]).projection)),a=stages[0].auditFonts(false),b=stages[1].auditFonts(false),aAgain=stages[0].auditFonts(false);
      return{a,b,aAgain,same:sessions.every((s,index)=>JSON.stringify(s.getSlide(s.loadedChunkIds[0]).projection)===before[index]&&!s.canUndo),errors};
    }finally{stages.forEach(stage=>stage.dispose());for(const s of sessions)await s.dispose();document.getElementById("host")!.replaceChildren();}
  },{plain:await source("默认中文　"),explicit:await source("请求字体中文　","Absent Document Face")});
  expect(result.same).toBe(true);expect(result.errors).toEqual([]);expect(result.a.some((font:{requestedFamily:string;substituted:boolean})=>font.requestedFamily==="Absent SDK Chrome Face"&&font.substituted)).toBe(false);expect(result.a.some((font:{substituted:boolean})=>font.substituted)).toBe(false);
  expect(result.b).toContainEqual(expect.objectContaining({requestedFamily:"Absent Document Face",substituted:true}));expect(result.aAgain).toEqual(result.a);expect(result.aAgain.some((font:{requestedFamily:string})=>font.requestedFamily==="Absent Document Face")).toBe(false);
},30000);
