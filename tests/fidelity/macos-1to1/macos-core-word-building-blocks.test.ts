import { expect,it } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { wordBuildingBlockContent } from "../../../packages/core/src/word-v3/parity-content.js";
import { wordNativeText,wordNodeHtml } from "../../../packages/core/src/word-v3/block-projection.js";

const richBuildingBlock = '<div><table data-word-style="PartTable" style="width:300pt;border-collapse:collapse;border:1pt solid #123456"><tbody><tr><td rowspan="2" style="background-color:#eef4ff;padding:3pt;vertical-align:top"><p data-word-style="PartBody" style="margin-bottom:5pt"><span data-word-style="PartChar">字符样式</span><s>删除线</s><sub>2</sub><sup>3</sup><br>换行</p><p style="text-align:right">第二段</p></td><td colspan="2" style="background-color:#ffeedd"><p>合并列</p></td></tr><tr><th style="text-align:center">表头</th><td><p>末格</p><p></p></td></tr></tbody></table></div>';

it("MAC-QUICKPARTS preserves merged cells, paragraph boundaries, table/cell properties and all three named style bindings in one current Kernel paste",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0">正文</p>');try{
  await session.defineWordStyle({styleId:"PartBody",kind:"paragraph",paragraph:{"margin-bottom":"5pt"}});await session.defineWordStyle({styleId:"PartChar",kind:"character",font:{color:"#654321","font-style":"italic"}});await session.defineWordStyle({styleId:"PartTable",kind:"table",table:{"border-collapse":"collapse"}});
  const before=session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("");await session.insertBuildingBlock("p0",{id:"rich-table",name:"合并表格",gallery:"quickParts",html:richBuildingBlock});
  const table=session.getChunk("s0.c0")!.blocks.find(node=>node.kind==="table")!,cell=table.children[0]!.children[0]!;
  expect(table.attributes["data-word-style"]).toBe("PartTable");expect(table.attributes.style).toContain("width:300pt");expect(table.properties.grid).toHaveLength(3);expect(cell.attributes.rowspan).toBe("2");expect(table.children[0]!.children[1]!.attributes.colspan).toBe("2");expect(cell.attributes.style).toContain("background-color:#eef4ff");expect(cell.attributes.style).toContain("padding:3pt");
  expect(cell.children).toHaveLength(2);expect(cell.children[0]!.attributes["data-word-style"]).toBe("PartBody");expect(cell.children[0]!.attributes.style).toContain("margin-bottom:5pt");expect(wordNativeText(cell.children[0]!)).toBe("字符样式删除线23\n换行");expect(wordNativeText(cell.children[1]!)).toBe("第二段");expect(cell.children[1]!.attributes.style).toContain("text-align:right");
  const html=wordNodeHtml(table);expect(html).toContain('data-word-style="PartChar"');expect(html).toContain("line-through");expect(html).toContain("vertical-align:sub");expect(html).toContain("vertical-align:super");expect(table.children[1]!.children[1]!.children).toHaveLength(2);expect(table.children[1]!.children[0]!.attributes.style).toContain("font-weight:bold");
  const plain=cell.children[0]!.runs!.find(run=>run.text==="删除线")!;expect(plain.path.some(source=>source.attributes["data-word-style"]==="PartChar")).toBe(false);
  await session.undo();expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toBe(before);await session.redo();expect(wordNodeHtml(session.getChunk("s0.c0")!.blocks.find(node=>node.kind==="table")!)).toBe(html);
 }finally{await session.dispose();}
});

it("MAC-QUICKPARTS keeps container paragraph boundaries, heading semantics and inline CSS overrides through the current clipboard contract",async()=>{
 const parsed=wordBuildingBlockContent('<div><p>一</p><p></p><h6>标题六</h6><p><strong style="font-weight:normal">正常</strong><s style="text-decoration:none">取消删除线</s><span style="font-weight:bold;font-style:italic;text-decoration:underline dotted #cc0000;font-family:Arial">格式</span></p></div>');
 expect(parsed.blocks).toHaveLength(4);expect(parsed.blocks[1]).toMatchObject({kind:"paragraph",runs:[]});expect(parsed.blocks[2]).toMatchObject({kind:"paragraph",styleId:"QuickPartHeading6"});expect(parsed.styles).toContainEqual(expect.objectContaining({styleId:"QuickPartHeading6",outlineLevel:5}));
 expect(parsed.blocks[3]).toMatchObject({kind:"paragraph",runs:[{text:"正常",marks:{bold:false}},{text:"取消删除线",marks:{strike:false,underline:false}},{text:"格式",marks:{bold:true,italic:true,underline:true,underlineStyle:"dotted",underlineColor:"#cc0000",ascii:"Arial",eastAsia:"Arial"}}]});
 const {session}=await dailyWord('<p data-node-id="p0"></p>');try{await session.insertBuildingBlock("p0",{id:"heading",name:"标题",gallery:"quickParts",html:"<h6>标题六</h6>"});expect(session.readOutline()).toContainEqual(expect.objectContaining({level:6,title:"标题六"}));await session.undo();expect(session.canUndo).toBe(false);expect(session.readOutline()).toEqual([]);}finally{await session.dispose();}
});

it("MAC-QUICKPARTS explicitly rejects unsupported and invalid late content without partially changing source or Undo",async()=>{
 const {session}=await dailyWord();try{
  const before=session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join(""),vector=session.getVersionVector();
  for(const html of ['<p>先通过</p><p class="unknown">未定义类</p>','<p>先通过</p><table><thead><tr><th>表头</th></tr></thead></table>','<table><tbody style="color:#123456"><tr><td>行组</td></tr></tbody></table>','<table><tr style="height:24pt"><td>行高</td></tr></table>','<div style="padding:4pt"><p>容器边界</p></div>','<table><tr><td><table><tr><td>嵌套</td></tr></table></td></tr></table>','<p>先通过<span style="padding:4pt">行内盒子</span></p>','<table><tr><td rowspan="2">越界</td></tr></table>','<table><tr><td colspan="0">无效</td></tr></table>','<p colspan="2">非单元格</p>']){
   await expect(session.insertBuildingBlock("p0",{id:"reject",name:"拒绝",gallery:"quickParts",html})).rejects.toThrow();expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toBe(before);expect(session.getVersionVector()).toEqual(vector);expect(session.canUndo).toBe(false);
  }
 }finally{await session.dispose();}
});

it("MAC-QUICKPARTS bounds pasted character styles without changing native typing or merge/plain formatting inheritance",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0"></p>');try{
  await session.defineWordStyle({styleId:"PartChar",kind:"character",font:{color:"#654321","font-style":"italic"}});const target={chunkId:"s0.c0",nodeId:"p0",offset:0},range={anchor:target,focus:target},content={version:2 as const,blocks:[{kind:"paragraph" as const,runs:[{text:"AA",styleId:"PartChar"},{text:"BB"}]}]};
  await session.pasteContent(range,content);let paragraph=await session.readParagraph("p0");expect(paragraph.runs!.find(run=>run.text==="AA")!.path.some(node=>node.attributes["data-word-style"]==="PartChar")).toBe(true);expect(paragraph.runs!.find(run=>run.text==="BB")!.path.some(node=>node.attributes["data-word-style"]==="PartChar")).toBe(false);
  await session.insertText("p0",1,"键");paragraph=await session.readParagraph("p0");expect(paragraph.runs!.find(run=>run.text.includes("键"))!.path.some(node=>node.attributes["data-word-style"]==="PartChar")).toBe(true);await session.undo();expect((await session.readParagraph("p0")).text).toBe("AABB");await session.undo();expect((await session.readParagraph("p0")).text).toBe("");
  for(const mode of["mergeFormat","plainText"]as const){await session.pasteContent(range,content,{mode});expect((await session.readParagraph("p0")).runs!.every(run=>!run.path.some(node=>node.attributes["data-word-style"]==="PartChar"))).toBe(true);await session.undo();expect((await session.readParagraph("p0")).text).toBe("");}
 }finally{await session.dispose();}
});
