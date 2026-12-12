import { expect, it } from "vitest";
import { dailyWord } from "../../core/tests/word-v3-parity-fixture.js";
import { createWordV3EditorBrowser } from "../../../scripts/phase2-3-word-editor-benchmark.mjs";
import { wordStoreData } from "../../../scripts/word-v3-browser-harness.mjs";

it("macOS Word theme changes repaint bound text and first-party shapes, project font roles and undo exactly through the current Kernel",async()=>{
 const drawing="theme-shape";
 const {session,store}=await dailyWord('<p data-node-id="p0"><span data-node-id="theme-shape" data-word-drawing="shape" style="--office-fill-kind:solid;--office-fill-color:var(--office-theme-accent1)">\ufffc</span><span data-node-id="theme-run" style="color:var(--office-theme-accent1)">Theme ABC</span></p><p data-node-id="p1">Heading ABC</p>',64,files=>{
  const metadata=JSON.parse(new TextDecoder().decode(files.get("metadata.json")!));metadata.word.drawings=[{nodeId:drawing,kind:"shape",preset:"rect",geometry:{x:0,y:0,width:100,height:50,rotation:0,flipH:false,flipV:false},layout:{mode:"inline"}}];files.set("metadata.json",new TextEncoder().encode(JSON.stringify(metadata)));
 });
 await session.applyStyle("p1","Heading1");await session.setWordOptions({theme:{colors:{accent1:"4472C4"},minorLatin:"Arial",majorLatin:"Arial"}});await session.flush();await session.dispose();
 const harness=await createWordV3EditorBrowser();try{
  const result=await harness.page.evaluate(async({data,drawing})=>{
   const w=window as unknown as Record<string,any>,s=w.wordV3.createWordKernelSession({actorId:"theme-check",store:await w.wordV3Store(data),clientOptions:{inlineFallback:true}});await s.open();const errors:string[]=[],editor=w.WordV3Editor.mountWordV3Editor(document.getElementById("host"),{session:s,mode:"edit",canvas:{background:false,fonts:w.wordV3Fonts},onError:(error:Error)=>errors.push(error.message)});await editor.ready;await editor.canvas.measureAll();await editor.idle();
   const inspect=()=>{const stage=editor.canvas.stage,run=stage.querySelector('[data-node-id="theme-run"]'),body=stage.querySelector('[data-node-id="p0"]'),heading=stage.querySelector('[data-node-id="p1"]'),shape=stage.querySelector('[data-sdk-word-object="'+drawing+'"]');return{color:run&&getComputedStyle(run).color,font:body&&getComputedStyle(body).fontFamily,role:body&&getComputedStyle(body).getPropertyValue("--word-font-ascii").trim(),headingRole:heading&&getComputedStyle(heading).getPropertyValue("--word-font-ascii").trim(),fills:shape?[...shape.querySelectorAll("[fill]")].map((node:Element)=>node.getAttribute("fill")):[],shape:!!shape};};
   const before=inspect(),beforeCss=s.getStyles().themeCss;await s.setWordOptions({theme:{colors:{accent1:"C00000"},minorLatin:"Georgia",majorLatin:"Arial"}});await editor.idle();await editor.canvas.measureAll();const after=inspect(),afterCss=s.getStyles().themeCss;await s.undo();await editor.idle();await editor.canvas.measureAll();const undo=inspect(),undoCss=s.getStyles().themeCss;await s.redo();await editor.idle();await editor.canvas.measureAll();const redo=inspect();await editor.dispose();await s.dispose();return{before,after,undo,redo,beforeCss,afterCss,undoCss,errors};
  },{data:await wordStoreData(store),drawing});
  expect(result.errors).toEqual([]);expect(result.before.color).toBe("rgb(68, 114, 196)");expect(result.after.color).toBe("rgb(192, 0, 0)");expect(result.after.role).toContain("Georgia");expect(result.after.headingRole).toContain("Arial");expect(result.before.shape).toBe(true);expect(result.before.fills.some((fill:string|null)=>fill==="rgba(68,114,196,1)"),JSON.stringify(result)).toBe(true);expect(result.after.fills.some((fill:string|null)=>fill==="rgba(192,0,0,1)")).toBe(true);expect(result.afterCss).toContain("--office-theme-accent1:#C00000");expect(result.undo).toEqual(result.before);expect(result.undoCss).toBe(result.beforeCss);expect(result.redo).toEqual(result.after);
 }finally{await harness.close();}
},30000);
