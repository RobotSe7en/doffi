import { expect,it } from "vitest";
import { strFromU8,unzipSync } from "fflate";
import { createWordKernelSession,InMemoryChunkStore,wordNodeHtml } from "@doffi/core";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { exportChunkedPackageToDocx,importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";

it("MAC-QUICKPARTS native merged cells, multiple cell paragraphs, named styles and character semantics survive two strict reopens and one Undo",async()=>{
 const {session,store}=await dailyWord('<p data-node-id="p0"></p>');try{
  await session.defineWordStyle({styleId:"PartBody",kind:"paragraph",paragraph:{"margin-bottom":"5pt"}});await session.defineWordStyle({styleId:"PartChar",kind:"character",font:{color:"#654321","font-style":"italic"}});await session.defineWordStyle({styleId:"PartTable",kind:"table",table:{"border-collapse":"collapse"}});
  const before=session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("");
  await session.insertBuildingBlock("p0",{id:"native-merged",name:"表格部件",gallery:"quickParts",html:'<table data-word-style="PartTable" style="width:300pt;border-collapse:collapse;border:1pt solid #123456"><tbody><tr><td rowspan="2" style="background-color:#eef4ff;padding:3pt"><p data-word-style="PartBody"><span data-word-style="PartChar">字符样式</span><s>删除线</s><sub>2</sub><sup>3</sup><br>换行</p><p style="text-align:right">第二段</p></td><td colspan="2" style="background-color:#ffeedd"><p>合并列</p></td></tr><tr><td>第三格</td><td><p>末格</p><p></p></td></tr></tbody></table>'});
  await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
  for(let pass=0;pass<2;pass++){
   const parts=unzipSync(bytes),xml=strFromU8(parts["word/document.xml"]!),styles=strFromU8(parts["word/styles.xml"]!);
   for(const token of ['<w:gridSpan w:val="2"/>','<w:vMerge w:val="restart"/>','<w:tblStyle w:val="PartTable"/>','<w:pStyle w:val="PartBody"/>','<w:rStyle w:val="PartChar"/>','<w:vertAlign w:val="subscript"/>','<w:vertAlign w:val="superscript"/>','<w:br/>'])expect(xml).toContain(token);
   const plainRun=xml.match(/<w:r>(?:(?!<\/w:r>)[\s\S])*?<w:t[^>]*>删除线<\/w:t><\/w:r>/)![0];expect(plainRun).not.toContain('w:rStyle w:val="PartChar"');
   expect(xml).toMatch(/w:fill="eef4ff"/i);expect(xml).toMatch(/w:fill="ffeedd"/i);
   expect(styles).toContain('w:styleId="PartBody"');expect(styles).toContain('w:styleId="PartChar"');expect(styles).toContain('w:styleId="PartTable"');expect(styles).toContain('w:after="100"');expect(styles).toContain('w:val="654321"');
   const next=new InMemoryChunkStore({formatVersion:2,documentId:"quickparts-native-"+pass,kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});await importDocxToChunkedPackage(bytes,next,{documentId:"quickparts-native-"+pass,unsupportedContent:"reject"});const current=createWordKernelSession({store:next,actorId:"verify-quickparts",clientOptions:{inlineFallback:true}});await current.open();await current.ensureChunksLoaded(current.getStyles().word.chunks.map(chunk=>chunk.chunkId));
   try{
    const table=current.loadedChunkIds.flatMap(id=>current.getChunk(id)!.blocks).find(node=>node.kind==="table")!;expect(table).toBeDefined();const row=table.children[0]!.tagName==="tbody"?table.children[0]!.children[0]!:table.children[0]!,cell=row.children[0]!;
    expect(cell.attributes.rowspan).toBe("2");expect(row.children[1]!.attributes.colspan).toBe("2");expect(cell.children.filter(node=>node.kind==="paragraph")).toHaveLength(2);expect(wordNodeHtml(cell)).toContain("第二段");expect(wordNodeHtml(cell)).toContain('data-word-style="PartBody"');expect(wordNodeHtml(cell)).toContain('data-word-style="PartChar"');bytes=(await exportChunkedPackageToDocx(next)).bytes;
   }finally{await current.dispose();}
  }
  await session.undo();expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toBe(before);
 }finally{await session.dispose();}
});
