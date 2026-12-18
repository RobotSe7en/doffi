import { expect,it } from "vitest";
import { strFromU8,unzipSync } from "fflate";
import { createWordKernelSession,InMemoryChunkStore } from "@doffi/core";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { exportChunkedPackageToDocx,importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";

it("MAC-COVER-PROPERTIES exports editable cover title/creator metadata through two strict reopens and an atomic cover Undo",async()=>{
 const {session,store}=await dailyWord('<p data-node-id="p0">正文</p>');try{
  await session.setWordOptions({title:"原题名",properties:{creator:"原作者",subject:"项目规划"}});const before=session.getStyles().word.metadata;
  await session.insertCoverPage({title:"年度技术报告",author:"封面作者",date:"2026-11-27",style:"austin"});await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
  for(let pass=0;pass<2;pass++){
   const parts=unzipSync(bytes),core=strFromU8(parts["docProps/core.xml"]!);expect(core).toContain("<dc:title>年度技术报告</dc:title>");expect(core).toContain("<dc:creator>封面作者</dc:creator>");expect(core).toContain("<dc:subject>项目规划</dc:subject>");expect(strFromU8(parts["word/document.xml"]!)).toContain("年度技术报告");
   const next=new InMemoryChunkStore({formatVersion:2,documentId:"cover-properties-"+pass,kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importDocxToChunkedPackage(bytes,next,{documentId:"cover-properties-"+pass,unsupportedContent:"reject"});const current=createWordKernelSession({store:next,actorId:"cover-check",clientOptions:{inlineFallback:true}});await current.open();try{expect(current.getStyles().word.metadata.title).toBe("年度技术报告");expect(current.getStyles().word.metadata.word!.properties).toMatchObject({creator:"封面作者",subject:"项目规划"});bytes=(await exportChunkedPackageToDocx(next)).bytes;}finally{await current.dispose();}
  }
  await session.undo();expect(session.getStyles().word.metadata).toEqual(before);expect(session.getChunk("s0.c0")!.blocks.map(node=>node.text)).toEqual(["正文"]);await session.flush();const undone=strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["docProps/core.xml"]!);expect(undone).toContain("<dc:title>原题名</dc:title>");expect(undone).toContain("<dc:creator>原作者</dc:creator>");
 }finally{await session.dispose();}
});
