import { expect, it } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { createWordKernelSession, wordNodeHtml } from "../../../packages/core/src/index.js";
import { assembleWordPackage, openDocument } from "../../../packages/core/src/internal.js";

it("MAC-WORD-OPTIONS keeps native page, section, bibliography, template and protection settings in reversible Kernel records", async()=>{
 const {session,store}=await dailyWord();try{
  const initial=session.getStyles(),section=initial.word.metadata.sections[0]!;
  await session.setWordOptions({pageBackground:{color:"FFF8E7"},automaticHyphenation:true,properties:{creator:"王明"},template:{name:"Corp.dotx",target:"Corp.dotx",linkStyles:true},bibliography:{style:"GB7714",sources:[{tag:"Zha2025",sourceType:"JournalArticle",title:"浏览器端高保真文档布局引擎",authors:[{first:"伟",last:"张"}],year:"2025"}]}});
  expect(session.getStyles().word.metadata.word?.pageBackground).toEqual({color:"FFF8E7"});
  await session.setWordSection(section.sectionId,{verticalAlign:"center",lineNumbers:{countBy:1,start:1,distance:18,restart:"newPage"},pageBorders:{offsetFrom:"page",display:"allPages",zOrder:"front",top:{style:"stars",width:18,color:"2F5496",space:18}}});
  expect(session.getStyles().word.metadata.sections[0]!.verticalAlign).toBe("center");
  await session.undo();expect(session.getStyles().word.metadata.sections[0]!.verticalAlign).toBeUndefined();await session.redo();
  const before=session.getStyles();expect(()=>session.setWordSection(section.sectionId,{columns:{count:0,gap:24}})).toThrow();expect(session.getStyles()).toBe(before);
  await session.flush();const fresh=createWordKernelSession({store,actorId:"mac-reopen",clientOptions:{inlineFallback:true}});await fresh.open();try{expect(fresh.getStyles().word.metadata.word?.bibliography?.sources[0]!.tag).toBe("Zha2025");expect(fresh.getStyles().word.metadata.sections[0]!.lineNumbers?.countBy).toBe(1);await fresh.ensureChunksLoaded(fresh.getStyles().word.chunks.map(c=>c.chunkId));expect(()=>openDocument(assembleWordPackage("daily-word",fresh.getStyles(),fresh.loadedChunkIds.map(id=>fresh.getChunk(id)!),new Map()),{kind:"document"})).not.toThrow();}finally{await fresh.dispose();}
 }finally{await session.dispose();}
});
it("MAC-WORD-RUBY preserves UTF-16 source text and reversible ruby origins across existing formatting",async()=>{
 const {session}=await dailyWord();try{await session.formatText("p0",0,2,{bold:true,textGlow:"6pt #4472c4",textReflection:true});await session.insertRuby("p0",0,4,"a b hàn");const node=session.getChunk("s0.c0")!.nodes.get("p0")!,html=wordNodeHtml(node);expect(node.text).toBe("ab𠀀 CD. next word");expect(html).toContain('data-word-ruby-text="a b hàn"');expect(html).toContain("--word-text-glow:6pt #4472c4");expect(html).toContain("font-weight:bold");await session.undo();expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).not.toContain("data-word-ruby");await session.redo();await session.removeRuby("p0",0,4);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).not.toContain("data-word-ruby");await session.undo();expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain("data-word-ruby");await expect(session.insertRuby("p0",3,4,"x")).rejects.toThrow(/surrogate/);}finally{await session.dispose();}
});
it("MAC-WORD-STORY inserts editable header/footer stories atomically and preserves them across package reopen",async()=>{
 const {session,store}=await dailyWord();try{const section=session.getStyles().word.metadata.sections[0]!,story=await session.insertWordStory(section.sectionId,"header","default","页眉标题：季度对齐文档");expect(session.getStyles().word.metadata.sections[0]!.headers?.default).toBe(story.storyId);expect(session.getChunk(story.chunkId)!.nodes.get(story.nodeId)!.text).toContain("页眉标题");await session.undo();expect(session.getStyles().word.metadata.sections[0]!.headers?.default).toBeUndefined();await session.redo();await session.insertText(story.nodeId,0,"当前");await session.flush();await session.ensureChunksLoaded(session.getStyles().word.chunks.map(c=>c.chunkId));const files=assembleWordPackage("daily-word",session.getStyles(),session.loadedChunkIds.map(id=>session.getChunk(id)!),new Map());expect(()=>openDocument(files,{kind:"document"})).not.toThrow();expect(new TextDecoder().decode(files.get("content.html"))).toContain("当前页眉标题");const fresh=createWordKernelSession({store,actorId:"story-reopen",clientOptions:{inlineFallback:true}});await fresh.open();try{await fresh.ensureChunksLoaded([story.chunkId]);expect(fresh.getChunk(story.chunkId)!.nodes.get(story.nodeId)!.text).toContain("当前页眉标题");}finally{await fresh.dispose();}}finally{await session.dispose();}
});
it("MAC-WORD-TRACK creates reversible native insert/delete/format records and enforces document protection",async()=>{
 const {session}=await dailyWord();try{
  await session.setWordOptions({trackChanges:true,trackingAuthor:"审阅者"});await session.insertText("p0",2,"新增");let node=session.getChunk("s0.c0")!.nodes.get("p0")!;expect(wordNodeHtml(node)).toContain('data-word-revision="insert"');expect(wordNodeHtml(node)).toContain("新增");await session.undo();expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).not.toContain("新增");await session.redo();
  await session.deleteText("p0",0,2);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain('data-word-revision="delete"');await session.undo();
  await session.formatText("p0",0,2,{bold:true});expect(session.getChunk("s0.c0")!.records.some(record=>record.field==="revisions"&&(record.value as Record<string,unknown>).kind==="format")).toBe(true);await session.undo();
  await session.setWordOptions({protection:{edit:"readOnly",enforcement:true}});const text=session.getChunk("s0.c0")!.nodes.get("p0")!.text;await expect(session.insertText("p0",0,"非法")).rejects.toThrow(/protection/);expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(text);await session.setWordOptions({protection:null,trackChanges:false});await session.insertText("p0",0,"合法");expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toContain("合法");
 }finally{await session.dispose();}
});
it("MAC-WORD-COMPARE creates bounded CJK/word native revisions through the current Kernel in one history step",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0">第一段 old text</p><p data-node-id="p1">第二段 unchanged</p><p data-node-id="p2">删除内容</p>');try{
  await session.compareText("第一段 new text\n第二段 unchanged\n新增内容",{author:"比较者"});const views=session.loadedChunkIds.map(id=>session.getChunk(id)!),revisions=views.flatMap(view=>view.records.filter(r=>r.field==="revisions"));expect(revisions.some(r=>(r.value as Record<string,unknown>).kind==="insert")).toBe(true);expect(revisions.some(r=>(r.value as Record<string,unknown>).kind==="delete")).toBe(true);expect(revisions.every(r=>(r.value as Record<string,unknown>).author==="比较者")).toBe(true);const packageFiles=assembleWordPackage("daily-word",session.getStyles(),views,new Map());expect(()=>openDocument(packageFiles,{kind:"document"})).not.toThrow();await session.undo();expect(session.canUndo).toBe(false);expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("第一段 old text");await session.redo();expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toContain("new");
 }finally{await session.dispose();}
});
it("MAC-WORD-TABLE sorts, distributes, splits and converts current table structures with exact Undo",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0">项目\t金额\n香蕉\t30\n苹果\t10</p>');try{
  const table=await session.textToTable("p0");let node=session.getChunk("s0.c0")!.nodes.get(table)!;expect(node.kind).toBe("table");expect(wordNodeHtml(node)).toContain("香蕉");await session.sortTable(table,1,{numeric:true});node=session.getChunk("s0.c0")!.nodes.get(table)!;expect(wordNodeHtml(node).indexOf("苹果")).toBeLessThan(wordNodeHtml(node).indexOf("香蕉"));await session.setTableColumnWidths(table,[36,108]);await session.distributeTableColumns(table);expect(session.getChunk("s0.c0")!.nodes.get(table)!.properties.grid).toEqual([72,72]);await session.undo();expect(session.getChunk("s0.c0")!.nodes.get(table)!.properties.grid).toEqual([36,108]);const second=await session.splitTable(table,1);expect(session.getChunk("s0.c0")!.nodes.get(second)).toBeDefined();await session.undo();expect(session.getChunk("s0.c0")!.nodes.get(second)).toBeUndefined();const paragraphs=await session.tableToText(table);expect(paragraphs).toHaveLength(3);expect(session.getChunk("s0.c0")!.nodes.get(paragraphs[1]!)!.text).toBe("苹果\t10");await session.undo();expect(session.getChunk("s0.c0")!.nodes.get(table)).toBeDefined();
 }finally{await session.dispose();}
});
it("MAC-WORD-DRAWING inserts editable source objects and updates appearance, visibility, names and layers atomically",async()=>{
 const {session}=await dailyWord();try{const geometry={x:0,y:0,width:120,height:60,rotation:0,flipH:false,flipV:false},id=await session.insertWordDrawing("p0",0,{geometry,layout:{mode:"floating",horizontal:"margin",vertical:"paragraph",wrap:"square"},object:{kind:"shape",preset:"rect",text:"原位文字"},properties:{"background-color":"#aabbcc"}});expect(session.getDrawings().find(d=>d.nodeId===id)?.kind).toBe("shape");await session.updateDrawings([{nodeId:id,changes:{name:"矩形一",hidden:true,zOrder:3,properties:{"background-color":"#112233"}}}]);expect(session.getDrawings().find(d=>d.nodeId===id)).toMatchObject({name:"矩形一",layout:{hidden:true,zOrder:3}});await session.undo();expect(session.getDrawings().find(d=>d.nodeId===id)?.layout.hidden).toBeUndefined();await session.redo();await session.removeDrawing(id);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).not.toContain('data-word-drawing');await session.undo();expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toContain('data-word-drawing');await session.ensureChunksLoaded(session.getStyles().word.chunks.map(c=>c.chunkId));expect(()=>openDocument(assembleWordPackage("daily-word",session.getStyles(),session.loadedChunkIds.map(id=>session.getChunk(id)!),new Map()),{kind:"document"})).not.toThrow();}finally{await session.dispose();}
});
it("MAC-WORD-COVER preserves six native-themed cover presets, editable Quick Parts and an atomic style set",async()=>{
 const {session}=await dailyWord();try{
  for(const style of ["austin","banded","facet","grid","integral","slice"] as const){const ids=await session.insertCoverPage({title:"年度报告",subtitle:"业务回顾",author:"王明",date:"2026-11-27",style});expect(ids).toHaveLength(3);const blocks=session.getChunk("s0.c0")!.blocks.filter(node=>node.attributes["data-word-cover-page"]==="true");expect(blocks).toHaveLength(3);expect(wordNodeHtml(blocks[0]!)).toContain("font-size:28pt");expect(wordNodeHtml(blocks[2]!)).toContain('data-word-break="page"');expect(blocks[2]!.text).toContain("2026-11-27");await session.ensureChunksLoaded(session.getStyles().word.chunks.map(chunk=>chunk.chunkId));expect(()=>openDocument(assembleWordPackage("daily-word",session.getStyles(),session.loadedChunkIds.map(id=>session.getChunk(id)!),new Map()),{kind:"document"})).not.toThrow();await session.undo();expect(session.getChunk("s0.c0")!.blocks.filter(node=>node.attributes["data-word-cover-page"]==="true")).toHaveLength(0);}
  await session.insertBuildingBlock("p0",{id:"quote",name:"引用",gallery:"quickParts",html:'<p style="border-left:3pt solid #2f5496;padding-left:12pt"><strong>重要说明</strong></p><p>可编辑正文</p>'});expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toContain("重要说明");await session.undo();expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe("ab𠀀 CD. next word");await expect(session.insertBuildingBlock("p0",{id:"bad",name:"坏",gallery:"quickParts",html:'<p onclick="bad()">禁止执行</p>'})).rejects.toThrow(/attribute/);
  const previous=session.getStyles().themeCss;await session.applyStyleSet({theme:{colors:{accent1:"112233"},minorLatin:"Arial",majorLatin:"Georgia"},styles:[{styleId:"Normal",kind:"paragraph",paragraph:{"margin-bottom":"8pt"}},{styleId:"Heading1",kind:"paragraph",font:{"font-size":"22pt"}}]});expect(session.getStyles().themeCss).toContain("--office-theme-accent1:#112233");expect(session.getStyles().themeCss).toContain("Georgia");expect(session.getStyles().themeCss).toContain("margin-bottom:8pt");expect(session.getStyles().themeCss).toContain("font-size:22pt");await session.undo();expect(session.getStyles().themeCss).toBe(previous);await session.redo();expect(session.getStyles().word.metadata.word?.theme?.minorLatin).toBe("Arial");
 }finally{await session.dispose();}
});
it("MAC-WORD-BLANK inserts two real page breaks as one history step and respects comment-only protection",async()=>{
 const {session}=await dailyWord();try{const before=session.getChunk("s0.c0")!.nodes.get("p0")!.text;await session.insertBlankPage("p0",0);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!).match(/data-word-break="page"/g)).toHaveLength(2);await session.undo();expect(session.canUndo).toBe(false);expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before);await session.setWordOptions({protection:{edit:"comments",enforcement:true}});const anchor=await session.createTextAnchor("p0",0,2),id=await session.addAnnotation(anchor,"仅批注");expect(session.getAnnotations().find(comment=>comment.annotationId===id)?.body).toBe("仅批注");await expect(session.formatText("p0",0,2,{bold:true})).rejects.toThrow(/protection/);await session.updateAnnotation(id,{body:"允许修改批注"});expect(session.getAnnotations().find(comment=>comment.annotationId===id)?.body).toBe("允许修改批注");}finally{await session.dispose();}
});
it("MAC-WORD-DRAWING-BATCH preserves distinct appearances and removes multiple objects in a single undo step",async()=>{
 const {session}=await dailyWord();try{const input={geometry:{x:0,y:0,width:100,height:50,rotation:0,flipH:false,flipV:false},layout:{mode:"inline" as const},object:{kind:"shape" as const,preset:"rect" as const}},a=await session.insertWordDrawing("p0",0,input),b=await session.insertWordDrawing("p0",1,input);await session.updateDrawings([{nodeId:a,changes:{properties:{"background-color":"#112233"}}},{nodeId:b,changes:{properties:{"background-color":"#445566"}}}]);const before=wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!);expect(before).toContain("#112233");expect(before).toContain("#445566");await session.updateDrawings([{nodeId:a,changes:{name:"A"}},{nodeId:a,changes:{hidden:true}}]);expect(session.getDrawings().find(d=>d.nodeId===a)).toMatchObject({name:"A",layout:{hidden:true}});await session.removeDrawings([a,b]);expect(session.getDrawings()).toHaveLength(0);await session.undo();expect(session.getDrawings()).toHaveLength(2);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toBe(before);await session.redo();expect(session.getDrawings()).toHaveLength(0);}finally{await session.dispose();}
});
it("MAC-WORD-CSV transfers native objects and permanent text anchors through sort and both table conversions",async()=>{
 const {session}=await dailyWord('<p data-node-id="p0">香蕉,30</p><p data-node-id="p1">苹果,10</p><p data-node-id="p2">樱桃,20</p>',64);try{
  const input={geometry:{x:40,y:80,width:80,height:50,rotation:0,flipH:false,flipV:false},layout:{mode:"floating" as const,horizontal:"column" as const,vertical:"paragraph" as const,wrap:"none" as const},object:{kind:"shape" as const,preset:"rect" as const}},a=await session.insertWordDrawing("p0",0,input),b=await session.insertWordDrawing("p0",0,{...input,object:{kind:"shape",preset:"ellipse"}}),anchor=await session.createTextAnchor("p1",0,2),comment=await session.addAnnotation(anchor,"苹果锚点");
  await session.sortParagraphs(["p0","p1","p2"],{separator:",",column:1,numeric:true});expect(session.getChunk("s0.c0")!.blocks[0]!.nodeId).toBe("p1");const before=session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("");
  const table=await session.textToTable(["p1","p2","p0"],",");expect(session.getDrawings().map(d=>d.nodeId).sort()).toEqual([a,b].sort());let view=session.getAnnotations().find(a=>a.annotationId===comment)!;expect(view.status).toBe("open");expect(view.range?.nodeId).not.toBe("p1");expect((await session.readParagraph(view.range!.nodeId)).text?.slice(view.range!.from,view.range!.to)).toBe("苹果");
  const paragraphs=await session.tableToText(table);expect(session.getChunk("s0.c0")!.nodes.get(paragraphs[0]!)!.text).toBe("苹果\t10");expect(session.getDrawings()).toHaveLength(2);view=session.getAnnotations().find(a=>a.annotationId===comment)!;expect(view.status).toBe("open");expect((await session.readParagraph(view.range!.nodeId)).text?.slice(view.range!.from,view.range!.to)).toBe("苹果");expect(()=>openDocument(assembleWordPackage("daily-word",session.getStyles(),session.loadedChunkIds.map(id=>session.getChunk(id)!),new Map()),{kind:"document"})).not.toThrow();
  await session.undo();expect(session.getChunk("s0.c0")!.nodes.get(table)).toBeDefined();await session.undo();expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toBe(before);expect(session.getAnnotations().find(a=>a.annotationId===comment)!.range?.nodeId).toBe("p1");
 }finally{await session.dispose();}
});
it("MAC-WORD-FIELDS batches native mark-all and document options atomically, with zero partial changes on invalid input",async()=>{
 const {session,store}=await dailyWord('<p data-node-id="p0">alpha alpha</p><p data-node-id="p1">cold</p>');try{
  const before=session.getChunk("s0.c0")!.nodes.get("p0")!.text;await expect(session.insertFields([{target:"p0",offset:5,instruction:' XE "alpha" '},{target:"p1",offset:999,instruction:' XE "cold" '}],{documentOptions:{bibliography:{style:"APA",sources:[]}}})).rejects.toThrow();expect(session.canUndo).toBe(false);expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before);expect(session.getStyles().word.metadata.word?.bibliography).toBeUndefined();
  await session.insertFields([{target:"p0",offset:5,instruction:' XE "alpha" '},{target:"p0",offset:11,instruction:' XE "alpha" '},{target:"p1",offset:0,instruction:" BIBLIOGRAPHY "}],{documentOptions:{bibliography:{style:"IEEE",sources:[]}}});expect(session.getStyles().word.metadata.word?.bibliography?.style).toBe("IEEE");expect(session.loadedChunkIds.flatMap(id=>session.getChunk(id)!.records.filter(r=>r.field==="fields"))).toHaveLength(3);await session.flush();await session.undo();expect(session.canUndo).toBe(false);expect(session.getStyles().word.metadata.word?.bibliography).toBeUndefined();expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(before);expect((await store.readChunk("s0.c0")).opLog).toBeDefined();await session.redo();expect(session.getStyles().word.metadata.word?.bibliography?.style).toBe("IEEE");
 }finally{await session.dispose();}
});
it("MAC-WORD-CELL-DIRECTION replaces a native attribute through the same formatting transaction and preserves Undo",async()=>{
 const {session}=await dailyWord('<table data-node-id="t"><tbody data-node-id="tb"><tr data-node-id="row"><td data-node-id="cell" data-word-text-direction="tbRl"><p data-node-id="p0">文字方向</p></td></tr></tbody></table>');try{const before=wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("t")!);await session.formatNodes([{target:"cell",properties:{"--word-cell-text-direction":"lrTb","background-color":"#aabbcc"}},{target:"p0",properties:{"text-align":"center"}}]);const cell=session.getChunk("s0.c0")!.nodes.get("cell")!;expect(cell.attributes["data-word-text-direction"]).toBeUndefined();expect(cell.attributes.style).toContain("--word-cell-text-direction:lrTb");await session.undo();expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("t")!)).toBe(before);await expect(session.formatNodes([{target:"p0",properties:{"font-weight":"bold"}},{target:"cell",properties:{"--word-cell-text-direction":"unknown"}}])).rejects.toThrow(/direction/);expect(session.canUndo).toBe(false);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("t")!)).toBe(before);}finally{await session.dispose();}
});
it("MAC-WORD-CONDITIONAL rejects a stale queued candidate using current Kernel version vectors without mutating source or history",async()=>{
 const {session}=await dailyWord();try{
  const expected=session.getVersionVector(),original=(await session.readParagraph("p0")).text!;
  const first=session.insertText("p0",0,"current-"),stale=session.replaceText("p0",0,2,"stale",{expectedVersionVector:expected});await first;const vector=session.getVersionVector();await expect(stale).rejects.toMatchObject({code:"RevisionConflict"});expect((await session.readParagraph("p0")).text).toBe("current-"+original);expect(session.getVersionVector()).toEqual(vector);await session.undo();expect((await session.readParagraph("p0")).text).toBe(original);expect(session.canUndo).toBe(false);await session.replaceText("p0",0,2,"fresh",{expectedVersionVector:session.getVersionVector()});expect((await session.readParagraph("p0")).text).toBe("fresh"+original.slice(2));
 }finally{await session.dispose();}
});
it("MAC-WORD-DRAWING-ALIGN clears the alignment on a moved axis atomically with geometry and restores it with Undo",async()=>{
 const {session}=await dailyWord();try{
  const geometry={x:0,y:0,width:120,height:60,rotation:0,flipH:false,flipV:false},id=await session.insertWordDrawing("p0",0,{geometry,layout:{mode:"floating",horizontal:"column",vertical:"paragraph",wrap:"none",alignH:"center",alignV:"center"},object:{kind:"shape",preset:"rect"}});
  await session.updateDrawing(id,{geometry:{...geometry,x:36},layout:{alignH:null}});expect(session.getDrawings().find(d=>d.nodeId===id)).toMatchObject({geometry:{x:36},layout:{alignV:"center"}});expect(session.getDrawings().find(d=>d.nodeId===id)!.layout.alignH).toBeUndefined();await session.undo();expect(session.getDrawings().find(d=>d.nodeId===id)).toMatchObject({geometry:{x:0},layout:{alignH:"center",alignV:"center"}});
 }finally{await session.dispose();}
});
it("MAC-WORD-POINT preserves insertion bias, deletion, empty paragraphs, one-step Undo and a cold reopen using permanent item gaps",async()=>{
 const {session,store}=await dailyWord('<p data-node-id="p0">甲乙丙</p><p data-node-id="p1"></p>',64);try{
  const after=await session.createTextAnchor("p0",1,1),before=await session.createTextAnchor("p0",1,1,{bias:"before"}),empty=await session.createTextAnchor("p1",0,0);expect(after.collapsed).toBe(true);expect(empty.collapsed).toBe(true);expect(session.canUndo).toBe(false);
  const a=await session.addAnnotation(after,"后偏置"),b=await session.addAnnotation(before,"前偏置"),e=await session.addAnnotation(empty,"空段点");const offset=(id:string)=>session.getAnnotations().find(annotation=>annotation.annotationId===id)!.range;
  expect(offset(a)).toEqual({nodeId:"p0",from:1,to:1});expect(offset(e)).toEqual({nodeId:"p1",from:0,to:0});await session.insertText("p0",1,"插");expect(offset(a)).toEqual({nodeId:"p0",from:2,to:2});expect(offset(b)).toEqual({nodeId:"p0",from:1,to:1});await session.insertText("p0",0,"首");expect(offset(a)).toEqual({nodeId:"p0",from:3,to:3});expect(offset(b)).toEqual({nodeId:"p0",from:2,to:2});await session.deleteText("p0",0,4);expect(offset(a)).toEqual({nodeId:"p0",from:0,to:0});expect(offset(b)).toEqual({nodeId:"p0",from:0,to:0});await session.undo();expect(offset(a)).toEqual({nodeId:"p0",from:3,to:3});await session.redo();
  await session.insertText("p1",0,"空段输入");expect(offset(e)).toEqual({nodeId:"p1",from:4,to:4});await session.undo();expect(offset(e)).toEqual({nodeId:"p1",from:0,to:0});await session.flush();const fresh=createWordKernelSession({store,actorId:"point-reopen",clientOptions:{inlineFallback:true}});await fresh.open();try{expect(fresh.getAnnotations().find(annotation=>annotation.annotationId===a)!.range).toEqual({nodeId:"p0",from:0,to:0});expect(fresh.getAnnotations().find(annotation=>annotation.annotationId===e)!.range).toEqual({nodeId:"p1",from:0,to:0});expect(fresh.getAnnotations().filter(annotation=>annotation.status==="needs_reanchor")).toHaveLength(0);}finally{await fresh.dispose();}
 }finally{await session.dispose();}
});

it("copies each selected drawing after its own anchor across chunks and rejects a missing destination atomically", async () => {
  const { session } = await dailyWord('<p data-node-id="p0">abc</p><p data-node-id="p1">def</p>');
  try {
    const input = {
      geometry: { x: 20, y: 30, width: 80, height: 50, rotation: 0, flipH: false, flipV: false },
      layout: { mode: "floating", wrap: "none" }, object: { kind: "shape", preset: "rect" },
    } as const;
    const a = await session.insertWordDrawing("p0", 1, input);
    const b = await session.insertWordDrawing("p0", 3, input);
    const c = await session.insertWordDrawing("p1", 2, input);
    const body = () => [0, 1].map(i => session.getChunk("s0.c" + i)!.nodes.get("p" + i)?.text);
    const original = body();
    await expect(session.groupDrawings([a, c])).rejects.toThrow("同一段落");
    await expect(session.copyDrawings([a, "missing"])).rejects.toThrow("顶层绘图对象");
    const paste = await session.copyDrawings([c, a, b]);
    const ids = await paste();
    expect(new Set(ids).size).toBe(3);
    expect(body()).toEqual(["a\ufffc\ufffcb\ufffc\ufffcc", "de\ufffc\ufffcf"]);
    for (const id of ids) expect(session.getDrawings().find(d => d.nodeId === id)?.geometry).toEqual({ ...input.geometry, x: 32, y: 42 });
    await session.undo();
    expect(body()).toEqual(original);
    await session.redo();
    expect(session.getDrawings()).toHaveLength(6);
    await session.undo();
    await session.removeNode("p1");
    const version = session.getVersionVector();
    await expect(paste()).rejects.toThrow("所在段落已删除");
    expect(session.getVersionVector()).toEqual(version);
    expect(body()).toEqual([original[0], undefined]);
    await session.undo();
    expect(body()).toEqual(original);
    await session.removeDrawings([a, b, c]);
    await paste();
    expect(body()).toEqual(original);
    await session.undo();
    expect(body()).toEqual(["abc", "def"]);
  } finally { await session.dispose(); }
});

it("rejects stale measured drawing geometry and leaves the shape and its text story unchanged", async () => {
  const { session } = await dailyWord();
  try {
    const geometry = { x: 0, y: 0, width: 60, height: 50, rotation: 0, flipH: false, flipV: false };
    const input = { geometry, layout: { mode: "floating", relativeWidth: { relativeFrom: "page", percent: 25 } },
      object: { kind: "shape", preset: "rect" } } as const;
    const a = await session.insertWordDrawing("p0", 0, input);
    const b = await session.insertWordDrawing("p0", 1, input);
    const boxes = new Map([[a, { ...geometry, width: 140 }], [b, { ...geometry, width: 140, x: 160 }]]);
    const stale = session.getVersionVector();
    await session.ensureDrawingText(a);
    const expectedVersionVector = session.getVersionVector(), before = session.getDrawings();
    await session.ensureDrawingText(a);
    await expect(session.groupDrawings([a, b], { boxes, expectedVersionVector: stale })).rejects.toMatchObject({ code: "RevisionConflict" });
    await expect(session.groupDrawings([a, b])).rejects.toThrow("显示范围");
    await expect(session.groupDrawings([a, b], { boxes: new Map([[a, geometry]]), expectedVersionVector })).rejects.toThrow("缺少");
    expect(session.getVersionVector()).toEqual(expectedVersionVector);
    expect(session.getDrawings()).toEqual(before);
    await session.undo();
    expect(session.getDrawings().find(d => d.nodeId === a)).not.toHaveProperty("textStoryId");
  } finally { await session.dispose(); }
});
