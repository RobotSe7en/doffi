import { expect,it } from "vitest";
import { createWordKernelSession,encodeStyleTokens } from "../../../packages/core/src/index.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";

it("MAC-THEME-PERSIST keeps absent optional metadata absent through theme fonts, table promotion, Undo and unflushed cold reopen",async()=>{
 const {session,store}=await dailyWord('<p data-node-id="p0">缺省标题的原生文档</p>',64,files=>{const metadata=JSON.parse(new TextDecoder().decode(files.get("metadata.json")!));delete metadata.title;files.set("metadata.json",new TextEncoder().encode(JSON.stringify(metadata)));});
 try{
  expect(Object.hasOwn(session.getStyles().word.metadata,"title")).toBe(false);const before=session.getStyles().word.metadata;
  await session.setWordOptions({theme:{fontSchemeName:"Office",majorLatin:"Aptos Display",minorLatin:"Aptos",majorEastAsia:"等线 Light",minorEastAsia:"等线"}});
  const undefinedPaths:string[]=[];const inspect=(value:unknown,path:string):void=>{if(value===undefined)undefinedPaths.push(path);else if(value&&typeof value==="object")for(const[key,child]of Object.entries(value))inspect(child,path+"."+key);};inspect(session.getStyles().tokens,"tokens");expect(undefinedPaths).toEqual([]);expect(()=>encodeStyleTokens(session.getStyles().tokens)).not.toThrow();
  const table=await session.insertTable("p0",3,4);expect(session.getChunk("s0.c0")!.nodes.get(table)!.children).toHaveLength(3);expect(Object.hasOwn(session.getStyles().word.metadata,"title")).toBe(false);expect(()=>encodeStyleTokens(session.getStyles().tokens)).not.toThrow();
  const fresh=createWordKernelSession({store,actorId:"theme-table-reopen",clientOptions:{inlineFallback:true}});await fresh.open();try{expect(fresh.getStyles().word.metadata.word!.theme!.minorLatin).toBe("Aptos");expect(Object.hasOwn(fresh.getStyles().word.metadata,"title")).toBe(false);expect(fresh.getChunk("s0.c0")!.nodes.get(table)!.children[0]!.children).toHaveLength(4);}finally{await fresh.dispose();}
  await session.undo();expect(session.getChunk("s0.c0")!.nodes.has(table)).toBe(false);await session.undo();expect(session.canUndo).toBe(false);expect(session.getStyles().word.metadata).toEqual(before);expect(Object.hasOwn(session.getStyles().word.metadata,"title")).toBe(false);await session.flush();expect(()=>encodeStyleTokens(session.getStyles().tokens)).not.toThrow();
 }finally{await session.dispose();}
});

it("MAC-COVER-PROPERTIES commits the cover title, creator and source blocks together and restores absent metadata with one Undo",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0">原正文</p>',64,files=>{const metadata=JSON.parse(new TextDecoder().decode(files.get("metadata.json")!));delete metadata.title;files.set("metadata.json",new TextEncoder().encode(JSON.stringify(metadata)));});try{
  const before=session.getStyles().word.metadata;
  await session.insertCoverPage({title:"年度技术报告",author:"封面作者",subtitle:"成果与规划",date:"2026-11-27",style:"austin"});expect(session.getStyles().word.metadata.title).toBe("年度技术报告");expect(session.getStyles().word.metadata.word!.properties!.creator).toBe("封面作者");expect(session.getChunk("s0.c0")!.blocks.filter(node=>node.attributes["data-word-cover-page"]==="true")).toHaveLength(3);expect(()=>encodeStyleTokens(session.getStyles().tokens)).not.toThrow();
  await session.undo();expect(session.canUndo).toBe(false);expect(session.getStyles().word.metadata).toEqual(before);expect(Object.hasOwn(session.getStyles().word.metadata,"title")).toBe(false);expect(session.getChunk("s0.c0")!.blocks.map(node=>node.text)).toEqual(["原正文"]);await session.redo();expect(session.getStyles().word.metadata.word!.properties!.creator).toBe("封面作者");
 }finally{await session.dispose();}
});
