import { expect, it } from "vitest";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { createWordKernelSession, InMemoryChunkStore, formatWordBibliography, formatWordCitation, wordNodeHtml, WORD_ART_PAGE_BORDER_STYLES } from "@doffi/core";
import type { WordCitationSource } from "@doffi/core";
import { wordTableLayout } from "../../../packages/core/src/word-v3/table-layout.js";
import { wordNativeText } from "../../../packages/core/src/word-v3/block-projection.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";
import { body, mutateDocx, styles } from "../shared/regression-fixtures.js";

const sources: WordCitationSource[] = [
  { tag:"Zha2025",sourceType:"JournalArticle",title:"大型文档排版系统的增量布局算法",authors:[{first:"伟",last:"张"},{first:"娜",last:"李"}],year:"2025",journalName:"软件学报",volume:"36",issue:"4",pages:"1120-1135" },
  { tag:"Knu1984",sourceType:"Book",title:"The TeXbook",authors:[{first:"Donald E.",last:"Knuth"}],year:"1984",publisher:"Addison-Wesley",city:"Reading, MA" },
];
const emptyStore=(documentId:string)=>new InMemoryChunkStore({formatVersion:2,documentId,kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
async function reopen(bytes:Uint8Array, documentId:string) {
  const store=emptyStore(documentId);
  await importDocxToChunkedPackage(bytes,store,{documentId,unsupportedContent:"reject"});
  const session=createWordKernelSession({store,actorId:"native-check",clientOptions:{inlineFallback:true}});
  await session.open();
  await session.ensureChunksLoaded(session.getStyles().word.chunks.map(chunk=>chunk.chunkId));
  return {store,session};
}
const nativeText=(bytes:Uint8Array,path="word/document.xml")=>strFromU8(unzipSync(bytes)[path]!);

it("MAC-WAVE2 bibliography retains both sources, all five precise styles, native customXml relationships and atomic Undo across two strict reopens",async()=>{
  expect(formatWordCitation(sources[0]!,"APA")).toBe("(张伟 & 李娜, 2025)");
  expect(formatWordCitation(sources[1]!,"APA")).toBe("(Knuth, 1984)");
  expect(formatWordCitation(sources[1]!,"MLA",{pages:"42"})).toBe("(Knuth 42)");
  expect(formatWordCitation(sources[0]!,"GB7714",{ordinal:1})).toBe("[1]");
  expect(formatWordCitation(sources[1]!,"Chicago",{pages:"12"})).toBe("(Knuth 1984, 12)");
  expect(formatWordCitation(sources[1]!,"IEEE",{ordinal:2})).toBe("[2]");
  for(const[style,tokens]of [["GB7714",["[1]","[J]","[M]"]],["IEEE",["[1]"]],["APA",["The TeXbook"]],["MLA",["Addison-Wesley"]],["Chicago",["Reading, MA"]]] as const) {
    const text=formatWordBibliography(sources,style).map(entry=>entry.text).join("\n");
    for(const token of tokens)expect(text).toContain(token);
  }
  const {session,store}=await dailyWord('<p data-node-id="p0">参见文献 </p><p data-node-id="p1"></p>');
  try {
    const before=session.getStyles().word.metadata;
    await session.insertFields([{target:"p0",offset:5,instruction:" CITATION Zha2025 \\l 2052 ",result:"[1]"},{target:"p1",offset:0,instruction:" BIBLIOGRAPHY ",result:"参考文献"}],{documentOptions:{bibliography:{style:"GB7714",sources}}});
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const parts=unzipSync(bytes),key=Object.keys(parts).find(path=>/^customXml\/item\d+\.xml$/.test(path))!;
      expect(key).toBeDefined();const xml=strFromU8(parts[key]!);
      for(const token of ["http://schemas.openxmlformats.org/officeDocument/2006/bibliography","<b:Tag>Zha2025</b:Tag>","<b:Tag>Knu1984</b:Tag>","The TeXbook"])expect(xml).toContain(token);
      expect(strFromU8(parts["word/_rels/document.xml.rels"]!)).toContain("customXml");
      const next=await reopen(bytes,"wave2-bib-"+pass);
      try {const bibliography=next.session.getStyles().word.metadata.word!.bibliography!;expect(bibliography.style).toBe("GB7714");expect(bibliography.sources).toHaveLength(2);expect(bibliography.sources[0]!.tag).toBe("Zha2025");expect(bibliography.sources[1]!.title).toBe("The TeXbook");bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    await session.undo();expect(session.getStyles().word.metadata).toEqual(before);expect(session.canUndo).toBe(false);
  } finally {await session.dispose();}
});

it("MAC-WAVE2 XE/INDEX, TA/TOA, IF and CHINESENUM3 retain every instruction through two strict native reopens",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">测试段落 </p>');
  try {
    const instructions=[' XE "排版引擎:分页算法" ',' TA \\l "民法典第577条" \\s "民法典第577条" \\c 2 ',' IF 2 > 1 "成立" "不成立" ',' INDEX \\c "2" \\h "A" ',' TOA \\h \\c "2" \\p ',' = 2026 \\* CHINESENUM3 '];
    await session.insertFields(instructions.map((instruction,index)=>({target:"p0",offset:5,instruction,result:["","","成立","索引","引文目录","二〇二六"][index]!})));
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {for(const token of ["XE","INDEX","TA ","TOA ","IF 2","CHINESENUM3"])expect(nativeText(bytes)).toContain(token);const next=await reopen(bytes,"wave2-fields-"+pass);try{const actual=[...next.session.getStyles().word.metadata.word!.fields,...next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.records.filter(record=>record.field==="fields").map(record=>record.value as unknown as {instruction:string}))].map(field=>field.instruction).join("\n");for(const instruction of instructions)expect(actual).toContain(instruction.trim());bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}}
  } finally {await session.dispose();}
});

it("MAC-WAVE2 picture bullets retain original numbering links, pStyle/isLgl, DrawingML/VML and Undo through two strict reopens",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">图片项目符号段落</p>');
  try {
    const before=session.getStyles().word.metadata;
    const png=Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==","base64"));
    await session.defineWordNumbering({numberingId:"10",name:"PicBulletScheme",multiLevelType:"hybridMultilevel",styleLink:"CustomListStyle",levels:[{level:0,start:1,format:"bullet",text:"•",suffix:"tab",pictureBullet:true,pictureBulletWidthPt:11,pictureBulletHeightPt:11,pStyle:"Heading1",isLgl:true}]},{bytes:png,mimeType:"image/png"},["p0"]);
    expect(session.getStyles().word.metadata.word!.numbering.find(n=>n.numberingId==="10")!.levels[0]).toMatchObject({pictureBulletWidthPt:11,pictureBulletHeightPt:11});
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const parts=unzipSync(bytes),xml=strFromU8(parts["word/numbering.xml"]!);
      for(const token of ["<w:numPicBullet","<w:drawing>",'<w:lvlPicBulletId w:val="0"/>','<w:pStyle w:val="Heading1"/>',"<w:isLgl/>",'<w:name w:val="PicBulletScheme"/>','<w:multiLevelType w:val="hybridMultilevel"/>','<w:styleLink w:val="CustomListStyle"/>'])expect(xml).toContain(token);
      expect(strFromU8(parts["word/_rels/numbering.xml.rels"]!)).toContain("media/");
      const next=await reopen(bytes,"wave2-picture-"+pass);try{const num=next.session.getStyles().word.metadata.word!.numbering.find(item=>item.name==="PicBulletScheme")!;expect(num).toMatchObject({name:"PicBulletScheme",multiLevelType:"hybridMultilevel",styleLink:"CustomListStyle"});expect(num.levels[0]).toMatchObject({pStyle:"Heading1",isLgl:true});expect(num.levels[0]!.pictureBulletAssetPath).toMatch(/^assets\//);bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    const parts=unzipSync(bytes),relationship=/Id="(rId\d+)"[^>]*relationships\/image/.exec(strFromU8(parts["word/_rels/numbering.xml.rels"]!));expect(relationship).toBeTruthy();
    parts["word/numbering.xml"]=strToU8(strFromU8(parts["word/numbering.xml"]!).replace(/<w:numPicBullet[\s\S]*?<\/w:numPicBullet>/,`<w:numPicBullet w:numPicBulletId="0"><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:10.5pt;height:10.5pt"><v:imagedata r:id="${relationship![1]}"/></v:shape></w:pict></w:numPicBullet>`));
    const vml=await reopen(zipSync(parts),"wave2-vml-picture");try{const level=vml.session.getStyles().word.metadata.word!.numbering.find(item=>item.name==="PicBulletScheme")!.levels[0]!;expect(level.pictureBulletAssetPath).toMatch(/^assets\//);expect(level.pictureBulletWidthPt).toBeCloseTo(10.5,1);expect(nativeText((await exportChunkedPackageToDocx(vml.store)).bytes,"word/numbering.xml")).toContain("<w:drawing>");}finally{await vml.session.dispose();}
    await session.undo();expect(session.getStyles().word.metadata).toEqual(before);expect(session.canUndo).toBe(false);
  } finally {await session.dispose();}
});

it("MAC-WAVE2 template links, four 31pt art borders and gradient/bevel/3D WordArt survive two strict native reopens, unsafe URI rejection and cover removal Undo",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">渐变三维艺术字标题</p>');
  try {
    expect(WORD_ART_PAGE_BORDER_STYLES.length).toBeGreaterThanOrEqual(16);
    await session.setWordOptions({template:{name:"AnnualReport.dotx",target:"AnnualReport.dotx",linkStyles:true},buildingBlocks:[{id:"bb-custom-1",name:"法律声明",gallery:"autoText",category:"法务",html:"<p>本报告版权归本公司所有。</p>"}]},{sections:[{sectionId:session.getStyles().word.metadata.sections[0]!.sectionId,changes:{pageBorders:{offsetFrom:"page",display:"allPages",zOrder:"front",top:{style:"stars",width:24,color:"2F5496",space:24},bottom:{style:"apples",width:31,color:"C00000",space:24},left:{style:"triple",width:6,color:"44546A",space:24},right:{style:"doubleWave",width:6,color:"548235",space:24}}}}]});
    await session.formatText("p0",0,9,{fontSize:28,bold:true,color:"#2f5496",textFillGradient:"135deg #ffc000 0% #ed7d31 55% #c00000 100%",textBevel:"circle 3pt 3pt",text3d:"orthographicFront"});
    const covers=await session.insertCoverPage({title:"年度报告封面",style:"banded"});
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const parts=unzipSync(bytes),xml=strFromU8(parts["word/document.xml"]!);
      expect(strFromU8(parts["word/settings.xml"]!)).toContain("<w:attachedTemplate ");expect(strFromU8(parts["word/settings.xml"]!)).toContain('<w:linkStyles w:val="1"/>');expect(strFromU8(parts["docProps/app.xml"]!)).toContain("<Template>AnnualReport.dotx</Template>");
      expect(xml).toMatch(/<w:top\b[^>]*w:val="stars"[^>]*w:sz="24"/);expect(xml).toMatch(/<w:bottom\b[^>]*w:val="apples"[^>]*w:sz="31"/);
      for(const token of ['w:val="triple"','w:val="doubleWave"',"<w14:textFill>","<w14:gradFill>","<w14:props3d>","<w14:bevelT","<w14:scene3d>",'<w:br w:type="page"/>'])expect(xml).toContain(token);
      const next=await reopen(bytes,"wave2-art-"+pass);try{const metadata=next.session.getStyles().word.metadata;expect(metadata.word!.template).toMatchObject({name:"AnnualReport.dotx",target:"AnnualReport.dotx",linkStyles:true});expect(metadata.sections[0]!.pageBorders!.top!.style).toBe("stars");expect(metadata.sections[0]!.pageBorders!.bottom!.width).toBe(31);const html=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks.map(node=>wordNodeHtml(node))).join("");for(const token of ["--word-text-fill-gradient","--word-text-bevel","--word-text-3d"])expect(html).toContain(token);bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    const unsafe=unzipSync(bytes);unsafe["word/_rels/settings.xml.rels"]=strToU8(strFromU8(unsafe["word/_rels/settings.xml.rels"]!).replace('Target="AnnualReport.dotx"','Target="javascript:alert(1)"'));await expect(importDocxToChunkedPackage(zipSync(unsafe),emptyStore("unsafe-template"),{documentId:"unsafe-template",unsupportedContent:"reject"})).rejects.toMatchObject({code:"UnsupportedFeature"});
    const before=session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("");await session.removeCoverPage();expect(covers.every(id=>!session.getChunk("s0.c0")!.nodes.has(id))).toBe(true);await session.undo();expect(session.getChunk("s0.c0")!.blocks.map(node=>wordNodeHtml(node)).join("")).toBe(before);
  } finally {await session.dispose();}
});

it("MAC-1TO1 page background, section line numbers, complete document properties, theme and protection strictly reopen twice and undo together",async()=>{
  const {session,store}=await dailyWord();
  try {
    const before=session.getStyles().word.metadata;
    await session.setWordOptions({title:"季度总结报告",pageBackground:{color:"FFF8E7"},protection:{edit:"trackedChanges",enforcement:true},automaticHyphenation:true,properties:{creator:"王明",subject:"年度规划",keywords:"Word, 排版, 对比",category:"内部文档",description:"1:1 Word 功能对齐测试文档"},theme:{name:"东方典雅",colorSchemeName:"暖橙",colors:{dk1:"1C1917",lt1:"FFFFFF",dk2:"57534E",lt2:"F5F5F4",accent1:"D95D39",accent2:"F0A202",accent3:"C44536",accent4:"E09F3E",accent5:"9E2A2B",accent6:"774936",hlink:"B45309",folHlink:"7C2D12"},fontSchemeName:"经典公文",majorLatin:"Times New Roman",minorLatin:"Times New Roman",majorEastAsia:"黑体",minorEastAsia:"宋体"}},{sections:[{sectionId:before.sections[0]!.sectionId,changes:{verticalAlign:"center",lineNumbers:{countBy:2,start:1,distance:18,restart:"newPage"}}}]});
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const xml=nativeText(bytes),settings=nativeText(bytes,"word/settings.xml"),core=nativeText(bytes,"docProps/core.xml"),theme=nativeText(bytes,"word/theme/theme1.xml");
      expect(xml).toContain('<w:background w:color="FFF8E7"');expect(xml).toMatch(/<w:lnNumType\b[^>]*w:countBy="2"[^>]*w:start="1"[^>]*w:restart="newPage"/);expect(xml).toContain('<w:vAlign w:val="center"/>');
      expect(settings).toContain('<w:displayBackgroundShape w:val="1"/>');expect(settings).toMatch(/<w:documentProtection\b[^>]*w:edit="trackedChanges"[^>]*w:enforcement="1"/);expect(settings).toContain('<w:autoHyphenation w:val="1"/>');
      for(const token of ["<dc:title>季度总结报告</dc:title>","<dc:creator>王明</dc:creator>","<dc:subject>年度规划</dc:subject>","<cp:keywords>Word, 排版, 对比</cp:keywords>"])expect(core).toContain(token);
      expect(theme).toContain('val="D95D39"');expect(theme).toContain('typeface="黑体"');
      const next=await reopen(bytes,"1to1-meta-"+pass);try{const metadata=next.session.getStyles().word.metadata;expect(metadata.title).toBe("季度总结报告");expect(metadata.word!.pageBackground!.color.toUpperCase()).toBe("FFF8E7");expect(metadata.word!.protection).toEqual({edit:"trackedChanges",enforcement:true});expect(metadata.word!.automaticHyphenation).toBe(true);expect(metadata.word!.properties).toMatchObject({creator:"王明",subject:"年度规划",keywords:"Word, 排版, 对比",category:"内部文档",description:"1:1 Word 功能对齐测试文档"});expect(metadata.word!.theme!.colors!.accent1!.toUpperCase()).toBe("D95D39");expect(metadata.word!.theme!.majorEastAsia).toBe("黑体");expect(metadata.sections[0]!.verticalAlign).toBe("center");expect(metadata.sections[0]!.lineNumbers).toMatchObject({countBy:2,start:1,restart:"newPage"});bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    await session.undo();expect(session.getStyles().word.metadata).toEqual(before);expect(session.canUndo).toBe(false);
  } finally {await session.dispose();}
});

it("MAC-1TO1 ruby options, exact drop-cap dimensions, native/w14 effects, East Asian compression and fitText preserve pure UTF-16 through two strict reopens",async()=>{
  const text="中文拼音指南与文字效果双行合一纵横2026调整宽度",{session,store}=await dailyWord(`<p data-node-id="p0">${text}</p>`);
  try {
    await session.formatNode("p0",{"--word-drop-cap":"drop","--word-drop-cap-lines":"3","--word-drop-cap-space":"6pt"});
    await session.insertRuby("p0",2,6,"pīn yīn zhǐ nán",{align:"distributeSpace",fontSize:6,raise:11,languageId:"zh-CN"});
    await session.formatText("p0",7,11,{textOutline:true,textShadow:true,textGlow:"6pt #4472c4",textOutlineEffect:"1pt #2f5496",textShadowEffect:"2pt 2pt 3pt #44546a",textReflection:true});
    await session.formatText("p0",11,15,{eastAsianCombine:"round"});await session.formatText("p0",17,21,{eastAsianVertical:"compress"});await session.formatText("p0",21,25,{fitText:60});
    expect((await session.readParagraph("p0")).text).toBe(text);
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const xml=nativeText(bytes);expect(xml).toMatch(/<w:framePr\b[^>]*w:dropCap="drop"[^>]*w:lines="3"[^>]*w:hSpace="120"/);
      for(const token of ["<w:ruby>","pīn yīn zhǐ nán","<w:outline","<w:shadow","<w14:glow","<w14:textOutline","<w14:shadow","<w14:reflection"])expect(xml).toContain(token);
      expect(xml).toMatch(/<w:eastAsianLayout\b[^>]*w:combine="1"[^>]*w:combineBrackets="round"/);expect(xml).toMatch(/<w:eastAsianLayout\b[^>]*w:vert="1"[^>]*w:vertCompress="1"/);expect(xml).toMatch(/<w:fitText\b[^>]*w:val="1200"/);
      const next=await reopen(bytes,"1to1-ruby-"+pass);try{const paragraphs=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks).filter(node=>node.kind==="paragraph");expect(paragraphs.map(node=>wordNativeText(node)).join("")).toBe(text);expect(wordNativeText(paragraphs[0]!)).toBe("中");const html=paragraphs.map(node=>wordNodeHtml(node)).join("");for(const token of ['data-word-ruby="true"','data-word-ruby-text="pīn yīn zhǐ nán"','data-word-ruby-align="distributeSpace"','data-word-ruby-size="6"','data-word-ruby-raise="11"','data-word-ruby-lang="zh-CN"'])expect(html).toContain(token);bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    const before=wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!);await session.removeRuby("p0",2,6);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).not.toContain('data-word-ruby="true"');await session.undo();expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get("p0")!)).toBe(before);
  } finally {await session.dispose();}
});

it("MAC-1TO1 two diagonal cell borders and independent split-table grids strictly reopen; vertical merges reject split and sort atomically",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">项目\t金额\n甲\t120\n乙\t380</p>');
  try {
    const id=await session.textToTable("p0"),table=session.getChunk("s0.c0")!.nodes.get(id)!,cell=table.children[0]!.children[0]!;
    await session.formatNode(cell.nodeId,{"--word-border-tl2br":"1pt solid #185abd","--word-border-tr2bl":"0.5pt dashed #aa0000"});
    await session.setTableColumnWidths(id,[72,144]);await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++){const xml=nativeText(bytes);expect(xml).toMatch(/<w:tl2br\b[^>]*w:color="185ABD"/i);expect(xml).toMatch(/<w:tr2bl\b[^>]*w:color="AA0000"/i);const next=await reopen(bytes,"1to1-diagonals-"+pass);try{expect(next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks.map(node=>wordNodeHtml(node))).join("")).toContain("--word-border-tl2br");bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}}
    const split=await session.splitTable(id,2);expect(session.getChunk("s0.c0")!.nodes.get(split)!.properties.grid).toEqual([72,144]);await session.flush();const next=await reopen((await exportChunkedPackageToDocx(store)).bytes,"1to1-split-grid");try{const tables=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks).filter(node=>node.kind==="table");expect(tables).toHaveLength(2);for(const table of tables)expect(table.properties.grid).toEqual([72,144]);}finally{await next.session.dispose();}
    await session.undo();expect(session.getChunk("s0.c0")!.nodes.has(split)).toBe(false);await session.mergeTableCells(id,0,0,1,0);const before=wordNodeHtml(session.getChunk("s0.c0")!.nodes.get(id)!);await expect(session.splitTable(id,1)).rejects.toThrow(/vertical|rowspan/i);expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get(id)!)).toBe(before);await expect(session.sortTable(id,1,{numeric:true,header:false})).rejects.toMatchObject({code:"InvalidOperation"});expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get(id)!)).toBe(before);
  } finally {await session.dispose();}
});

it("MAC-GAP selection names, hidden visibility and relativeHeight survive native reopen and restore both original layer values on Undo",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">对象</p>');
  try {
    const layout={mode:"floating" as const,horizontal:"column" as const,vertical:"paragraph" as const,wrap:"none" as const},geometry={x:20,y:20,width:80,height:60,rotation:0,flipH:false,flipV:false};
    const first=await session.insertWordDrawing("p0",0,{geometry,layout:{...layout,zOrder:10},object:{kind:"shape",preset:"rect",text:"A"}}),second=await session.insertWordDrawing("p0",0,{geometry:{...geometry,x:40,y:40},layout:{...layout,zOrder:20},object:{kind:"shape",preset:"ellipse",text:"B"}});
    await session.updateDrawings([{nodeId:first,changes:{name:"主徽标图形",hidden:true,zOrder:30}}]);await session.flush();const bytes=(await exportChunkedPackageToDocx(store)).bytes,xml=nativeText(bytes);for(const token of ['name="主徽标图形"','hidden="1"','relativeHeight="30"'])expect(xml).toContain(token);
    const next=await reopen(bytes,"gap-selection-pane");try{const drawing=next.session.getDrawings().find(item=>item.name==="主徽标图形")!;expect(drawing).toBeDefined();expect(drawing.layout.hidden).toBe(true);expect(drawing.layout.zOrder).toBe(30);}finally{await next.session.dispose();}
    await session.undo();const drawing=session.getDrawings().find(item=>item.nodeId===first)!;expect(drawing.name).toBeUndefined();expect(drawing.layout.hidden).toBeUndefined();expect(drawing.layout.zOrder).toBe(10);expect(session.getDrawings().find(item=>item.nodeId===second)!.layout.zOrder).toBe(20);
  } finally {await session.dispose();}
});

it("MAC-GAP sorted paragraphs, native table row order and text conversion preserve original Undo and strict reopen assertions",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">香蕉</p><p data-node-id="p1">苹果</p><p data-node-id="p2">樱桃</p>',64);
  try {
    await session.sortParagraphs(["p0","p1","p2"]);expect(session.getChunk("s0.c0")!.blocks.map(node=>node.text)).toEqual(["苹果","香蕉","樱桃"]);await session.undo();expect(session.getChunk("s0.c0")!.blocks.map(node=>node.text)).toEqual(["香蕉","苹果","樱桃"]);
    await session.replaceText("p0",0,2,"名称\t分数\n乙\t90\n甲\t100");const table=await session.textToTable("p0");await session.sortTable(table,1,{numeric:true,descending:true});await session.flush();const next=await reopen((await exportChunkedPackageToDocx(store)).bytes,"gap-sorted-table");try{const table=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks).find(node=>node.kind==="table")!;const text=(node:typeof table):string=>node.text!==undefined?wordNativeText(node):node.children.map(text).join("");expect(text(table)).toContain("名称分数甲100乙90");}finally{await next.session.dispose();}
    const paragraphs=await session.tableToText(table);expect(paragraphs.map(id=>session.getChunk("s0.c0")!.nodes.get(id)!.text)).toEqual(["名称\t分数","甲\t100","乙\t90"]);await session.undo();await session.mergeTableCells(table,1,0,2,0);const before=wordNodeHtml(session.getChunk("s0.c0")!.nodes.get(table)!);await expect(session.sortTable(table,1,{numeric:true})).rejects.toMatchObject({code:"InvalidOperation"});expect(wordNodeHtml(session.getChunk("s0.c0")!.nodes.get(table)!)).toBe(before);
  } finally {await session.dispose();}
});

it("MAC-GAP current Kernel comments create a reply, resolve to done=1, strictly reopen, reopen to done=0 and retain the reply",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">审阅目标文本</p>');
  try {
    const anchor=await session.createTextAnchor("p0",0,6),id=await session.addAnnotation(anchor,"请核对数值");await session.addAnnotation(anchor,"已核对无误",{replyTo:id});await session.updateAnnotation(id,{status:"resolved"});await session.flush();const bytes=(await exportChunkedPackageToDocx(store)).bytes;expect(nativeText(bytes,"word/commentsExtended.xml")).toContain('w15:done="1"');
    const next=await reopen(bytes,"gap-comments-resolved");try{const root=next.session.getAnnotations().find(annotation=>!annotation.replyTo)!;expect(root.status).toBe("resolved");expect(root.original!.replies).toHaveLength(1);await next.session.updateAnnotation(root.annotationId,{status:"open"});await next.session.flush();const opened=(await exportChunkedPackageToDocx(next.store)).bytes;expect(nativeText(opened,"word/commentsExtended.xml")).toContain('w15:done="0"');const last=await reopen(opened,"gap-comments-open");try{const root=last.session.getAnnotations().find(annotation=>!annotation.replyTo)!;expect(root.status).toBe("open");expect(root.original!.replies).toHaveLength(1);}finally{await last.session.dispose();}}finally{await next.session.dispose();}
  } finally {await session.dispose();}
});

it("MAC-1TO1 comparison preserves title, tracked revisions and the author through a strict native reopen and a single Undo",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">合同原文 old text</p>');
  try {
    await session.setWordOptions({title:"合同对比稿"});await session.compareText("合同原文 new text",{author:"法务"});expect(session.getStyles().word.metadata.word!.trackChanges).toBe(true);await session.flush();const bytes=(await exportChunkedPackageToDocx(store)).bytes;expect(nativeText(bytes)).toContain("<w:ins");expect(nativeText(bytes)).toContain("<w:del");const next=await reopen(bytes,"1to1-compare");try{expect(next.session.getStyles().word.metadata.title).toBe("合同对比稿");const revisions=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.records.filter(record=>record.field==="revisions"));expect(revisions.length).toBeGreaterThan(0);expect(revisions.every(record=>(record.value as unknown as {author:string}).author==="法务")).toBe(true);}finally{await next.session.dispose();}await session.undo();expect((await session.readParagraph("p0")).text).toBe("合同原文 old text");expect(session.getStyles().word.metadata.word!.trackChanges).toBeUndefined();
  } finally {await session.dispose();}
});

const withW14=(xml:string)=>xml.includes("xmlns:w14=")?xml:xml.replace(/<(w:(?:document|styles))\b/,'<$1 xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"');
it("MAC-GAP advanced character properties retain every exact original XML assertion after a current Kernel prefix edit, two strict reopens and Undo",async()=>{
  const input=mutateDocx("01-text-numbering.docx",{
    "word/styles.xml":()=>withW14(styles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/><w:style w:type="character" w:styleId="OpenTypeStyle"><w:rPr><w14:ligatures w14:val="standardContextual"/><w14:numForm w14:val="oldStyle"/><w14:numSpacing w14:val="tabular"/><w14:stylisticSets><w14:styleSet w14:id="1" w14:val="on"/><w14:styleSet w14:id="4" w14:val="on"/></w14:stylisticSets><w14:cntxtAlts w14:val="1"/></w:rPr></w:style>')),
    "word/document.xml":source=>body(source,"<w:p>"+[
      ['<w:dstrike/><w:u w:val="single" w:color="CC0000"/>',"DoubleStrikeUnderline"],['<w:vanish/>',"SecretText"],['<w:position w:val="12"/>',"Raised6pt"],['<w:position w:val="-8"/>',"Lowered4pt"],
      ['<w:em w:val="dot"/>',"着重圆点"],['<w:em w:val="comma"/>',"着重顿号"],['<w:em w:val="circle"/>',"着重空心圆"],['<w:em w:val="underDot"/>',"下圆点"],['<w:bdr w:val="single" w:sz="6" w:space="0" w:color="224466"/>',"Bordered"],
      ['<w:u w:val="words"/>',"Words Only"],['<w:u w:val="thick"/>',"ThickU"],['<w:u w:val="dotDash"/>',"DotDashU"],['<w:u w:val="wavyDouble"/>',"WavyDoubleU"],['<w:rStyle w:val="OpenTypeStyle"/>',"fi 1234"],
    ].map(([properties,text])=>`<w:r><w:rPr>${properties}</w:rPr><w:t>${text}</w:t></w:r>`).join("")+"</w:p>"),
  });
  const current=await reopen(input,"gap-characters");
  try {
    const paragraph=current.session.getChunk(current.session.loadedChunkIds[0]!)!.blocks[0]!,original=paragraph.text;
    await current.session.insertText(paragraph.nodeId,0,"Prefix-");await current.session.flush();let bytes=(await exportChunkedPackageToDocx(current.store)).bytes;
    for(let pass=0;pass<2;pass++) {
      const xml=nativeText(bytes),style=nativeText(bytes,"word/styles.xml");
      for(const token of ['<w:dstrike w:val="1"/>','<w:vanish w:val="1"/>','<w:position w:val="12"/>','<w:position w:val="-8"/>','<w:em w:val="dot"/>','<w:em w:val="comma"/>','<w:em w:val="circle"/>','<w:em w:val="underDot"/>','<w:u w:val="words"/>','<w:u w:val="thick"/>','<w:u w:val="dotDash"/>','<w:u w:val="wavyDouble"/>'])expect(xml).toContain(token);
      expect(xml.toLowerCase()).toContain('w:u w:val="single" w:color="cc0000"');expect(xml.toLowerCase()).toContain('<w:bdr w:val="single" w:sz="6" w:space="0" w:color="224466"/>');
      for(const token of ['mc:Ignorable="w14"','<w14:ligatures w14:val="standardContextual"/>','<w14:numForm w14:val="oldStyle"/>','<w14:numSpacing w14:val="tabular"/>','<w14:styleSet w14:id="1" w14:val="on"/>','<w14:styleSet w14:id="4" w14:val="on"/>','<w14:cntxtAlts w14:val="1"/>'])expect(style).toContain(token);
      for(const properties of xml.match(/<w:rPr>[\s\S]*?<\/w:rPr>/g)??[])expect((properties.match(/<w:dstrike\b/g)??[]).length).toBeLessThanOrEqual(1);
      const next=await reopen(bytes,"gap-characters-"+pass);try{bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
    await current.session.undo();expect((await current.session.readParagraph(paragraph.nodeId)).text).toBe(original);expect((await current.session.readParagraph(paragraph.nodeId)).text).not.toContain("Prefix-");expect((await current.session.readParagraph(paragraph.nodeId)).text).toContain("DoubleStrikeUnderline");
  } finally {await current.session.dispose();}
});

it("MAC-GAP invalid native position is rejected, while mixed unknown w14 content rejects strictly and preserves compatible native effects",async()=>{
  const invalid=mutateDocx("01-text-numbering.docx",{"word/document.xml":source=>body(source,'<w:p><w:r><w:rPr><w:position w:val="5000"/></w:rPr><w:t>Bad</w:t></w:r></w:p>')});
  await expect(importDocxToChunkedPackage(invalid,emptyStore("gap-bad-position"),{documentId:"gap-bad-position"})).rejects.toMatchObject({code:"InvalidDocument"});
  const mixed=mutateDocx("01-text-numbering.docx",{"word/document.xml":source=>withW14(body(source,'<w:p><w:r><w:rPr><w14:ligatures w14:val="all"/><w14:unknownEffect/></w:rPr><w:t>MixedW14</w:t></w:r></w:p>'))});
  await expect(importDocxToChunkedPackage(mixed,emptyStore("gap-strict-w14"),{documentId:"gap-strict-w14",unsupportedContent:"reject"})).rejects.toMatchObject({code:"UnsupportedFeature"});
  const store=emptyStore("gap-compatible-w14");await importDocxToChunkedPackage(mixed,store,{documentId:"gap-compatible-w14"});const session=createWordKernelSession({store,actorId:"compatible-edit",clientOptions:{inlineFallback:true}});await session.open();try{const paragraph=session.getChunk(session.loadedChunkIds[0]!)!.blocks[0]!;await session.insertText(paragraph.nodeId,0,"当前编辑-");await session.flush();const xml=nativeText((await exportChunkedPackageToDocx(store)).bytes);expect(xml).toMatch(/<w14:ligatures\b[^>]*w14:val="all"/);expect(xml).toContain("w14:unknownEffect");}finally{await session.dispose();}
});

it("MAC-FLOATING-TEXT current textbox stories remain editable at both Unicode ends through two strict native reopens and serialize clean source",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">正文锚点</p>');
  try {
    const id=await session.insertWordDrawing("p0",0,{geometry:{x:40,y:80,width:240,height:100,rotation:0,flipH:false,flipV:false},layout:{mode:"floating",horizontal:"column",vertical:"paragraph",wrap:"none"},object:{kind:"textBox",text:"合成文文本框"}});
    const drawing=session.getDrawings().find(drawing=>drawing.nodeId===id)!;expect(drawing.kind).toBe("textBox");
    const story=session.getStyles().word.metadata.word!.stories.find(story=>story.storyId===(drawing as {textStoryId:string}).textStoryId)!,root=session.getChunk("s0.c0")!.nodes.get(story.rootNodeId)!,paragraph=root.children[0]!;
    await session.insertText(paragraph.nodeId,0,"EDIT😀");await session.insertText(paragraph.nodeId,(await session.readParagraph(paragraph.nodeId)).text!.length,"尾部𠀀");await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++){
      const xml=nativeText(bytes);expect(xml).toContain("txbxContent");expect(xml).toContain("EDIT😀合成文文本框尾部𠀀");expect(xml).not.toMatch(/data-sdk|data-office-editor|sdk-run-width/);
      const next=await reopen(bytes,"floating-text-native-"+pass);try{
        const textbox=next.session.getDrawings().find(drawing=>drawing.kind==="textBox")!;expect(textbox).toBeDefined();const story=next.session.getStyles().word.metadata.word!.stories.find(story=>story.storyId===(textbox as {textStoryId:string}).textStoryId)!,view=next.session.loadedChunkIds.map(id=>next.session.getChunk(id)!).find(view=>view.nodes.has(story.rootNodeId))!,paragraph=view.nodes.get(story.rootNodeId)!.children[0]!;
        expect(wordNativeText(paragraph)).toBe("EDIT😀合成文文本框尾部𠀀");const before=wordNodeHtml(paragraph);await next.session.insertText(paragraph.nodeId,0,"首");const after=await next.session.readParagraph(paragraph.nodeId);await next.session.insertText(paragraph.nodeId,after.text!.length-1,"末");expect(wordNativeText(await next.session.readParagraph(paragraph.nodeId))).toBe("首EDIT😀合成文文本框尾部𠀀末");await next.session.undo();await next.session.undo();expect(wordNodeHtml(await next.session.readParagraph(paragraph.nodeId))).toBe(before);await next.session.flush();const html=next.session.loadedChunkIds.flatMap(id=>next.session.getChunk(id)!.blocks.map(node=>wordNodeHtml(node))).join("");expect(html).not.toMatch(/data-sdk|data-office-editor|sdk-run-width/);bytes=(await exportChunkedPackageToDocx(next.store)).bytes;
      }finally{await next.session.dispose();}
    }
  }finally{await session.dispose();}
});

it("MAC-COMP-01 emits the four exact Word extension MIME types and one reference per message across ranged and point threads through two strict reopens",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">正文😀漢</p>');
  try{
    const ranged=await session.createTextAnchor("p0",2,4),point=await session.createTextAnchor("p0",4,4),root=await session.addAnnotation(ranged,"原意见");
    await session.addAnnotation(ranged,"第一回复",{replyTo:root});await session.addAnnotation(ranged,"另一个回复",{replyTo:root});
    const second=await session.addAnnotation(point,"点批注");await session.addAnnotation(point,"点批注回复",{replyTo:second});
    await session.flush();let bytes=(await exportChunkedPackageToDocx(store)).bytes;
    for(let pass=0;pass<2;pass++){
      const types=nativeText(bytes,"[Content_Types].xml"),document=nativeText(bytes);
      for(const part of["commentsExtended","commentsIds","commentsExtensible","people"])expect(types).toContain('PartName="/word/'+part+'.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.'+part+'+xml"');
      const refs=[...document.matchAll(/<w:commentReference w:id="([^"]+)"\/>/g)].map(match=>match[1]);expect(refs).toHaveLength(5);expect(new Set(refs).size).toBe(5);
      expect(document.match(/<w:commentRangeStart\b/g)).toHaveLength(2);expect(document.match(/<w:commentRangeEnd\b/g)).toHaveLength(2);
      expect(nativeText(bytes,"word/commentsExtended.xml")).toContain("paraIdParent");expect(nativeText(bytes,"word/commentsIds.xml")).toContain("durableId");
      const next=await reopen(bytes,"mac-comp01-"+pass);try{const threads=next.session.getAnnotations().filter(annotation=>!annotation.replyTo);expect(threads.map(thread=>thread.original?.replies?.length??0).sort()).toEqual([1,2]);bytes=(await exportChunkedPackageToDocx(next.store)).bytes;}finally{await next.session.dispose();}
    }
  }finally{await session.dispose();}
});

it("MAC-COMP-01 imported text and empty-paragraph points remain permanent gaps that follow current edits and native reopens",async()=>{
  const {session,store}=await dailyWord('<p data-node-id="p0">甲😀乙</p><p data-node-id="p1"></p>',64);
  try{
    await session.addAnnotation(await session.createTextAnchor("p0",3,3),"emoji后的点");await session.addAnnotation(await session.createTextAnchor("p1",0,0),"空段点");await session.flush();const next=await reopen((await exportChunkedPackageToDocx(store)).bytes,"mac-point-edit");
    try{
      const points=next.session.getAnnotations().filter(annotation=>!annotation.replyTo);expect(points).toHaveLength(2);expect(points.every(point=>point.anchor.kind==="item-range"&&point.anchor.collapsed===true&&point.range?.from===point.range?.to),JSON.stringify(points)).toBe(true);
      const empty=points.find(point=>wordNativeText(next.session.getChunk(point.chunkId)!.nodes.get(point.range!.nodeId)!)==="")!,text=points.find(point=>point!==empty)!;expect(empty.range).toMatchObject({from:0,to:0});expect(text.range).toMatchObject({from:3,to:3});
      await next.session.insertText(text.range!.nodeId,0,"首");await next.session.insertText(empty.range!.nodeId,0,"空段输入");expect(next.session.getAnnotations().find(point=>point.annotationId===text.annotationId)!.range).toMatchObject({from:4,to:4});expect(next.session.getAnnotations().find(point=>point.annotationId===empty.annotationId)!.range).toMatchObject({from:4,to:4});await next.session.undo();expect(next.session.getAnnotations().find(point=>point.annotationId===empty.annotationId)!.range).toMatchObject({from:0,to:0});await next.session.redo();await next.session.flush();
      const last=await reopen((await exportChunkedPackageToDocx(next.store)).bytes,"mac-point-edit-again");try{const points=last.session.getAnnotations().filter(annotation=>!annotation.replyTo);expect(points).toHaveLength(2);expect(points.every(point=>point.anchor.kind==="item-range"&&point.anchor.collapsed===true&&point.range!.from===4&&point.range!.to===4)).toBe(true);}finally{await last.session.dispose();}
    }finally{await next.session.dispose();}
  }finally{await session.dispose();}
});

it("MAC-COMP-01 retains emoji range, rich reply paragraphs, authors, UTC dates and durable IDs through resolution and two strict reopens", async () => {
  const {session, store} = await dailyWord('<p data-node-id="p0">正文😀漢\u{e0100}</p>');
  try {
    const range = await session.createTextAnchor("p0", 2, 4);
    const root = await session.addAnnotation(range, "原意见");
    await session.addAnnotation(range, "第一回复", {replyTo: root});
    await session.flush();
    // Supply authoring data in native parts, independently of V3's plain-text command.
    const parts = unzipSync((await exportChunkedPackageToDocx(store)).bytes);
    let message = 0;
    parts["word/comments.xml"] = strToU8(strFromU8(parts["word/comments.xml"]!)
      .replace(/w:author="[^"]*"/g, () => message++ === 0
        ? 'w:author="甲" w:initials="A" w:date="2026-11-14T10:00:00+08:00"'
        : 'w:author="乙" w:date="2026-11-14T03:00:00Z"')
      .replace(/(<w:p\b[^>]*>)<w:r><w:t[^>]*>第一回复<\/w:t><\/w:r>/,
        '<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>第一回复</w:t></w:r></w:p>$1<w:r><w:t>第二段漢\u{e0100}</w:t></w:r>'));
    message = 0;
    parts["word/commentsExtensible.xml"] = strToU8(strFromU8(parts["word/commentsExtensible.xml"]!)
      .replace(/<w16cex:commentExtensible /g, () => '<w16cex:commentExtensible w16cex:dateUtc="' +
        (message++ === 0 ? "2026-11-14T02:00:00.000Z" : "2026-11-14T03:00:00.000Z") + '" '));
    let bytes: Uint8Array = zipSync(parts);
    const ids = (source: Uint8Array) => [...nativeText(source, "word/commentsIds.xml").matchAll(/w16cid:durableId="([^"]+)"/g)].map(m => m[1]);
    const initial = ids(bytes);
    expect(new Set(initial).size).toBe(2);
    for (let pass = 0; pass < 2; pass++) {
      const next = await reopen(bytes, "rich-thread-" + pass);
      try {
        const [thread] = next.session.getAnnotations();
        expect(thread!.range).toMatchObject({ from: 2, to: 4 });
        expect(thread!.status).toBe(pass ? "resolved" : "open");
        expect(thread!.original).toMatchObject({ author: {name: "甲"}, date: "2026-11-14T02:00:00.000Z",
          replies: [{ author: {name: "乙"}, date: "2026-11-14T03:00:00.000Z" }] });
        await next.session.resolveAnnotation(thread!.annotationId, !pass);
        await next.session.flush();
        bytes = (await exportChunkedPackageToDocx(next.store)).bytes;
        expect(ids(bytes)).toEqual(initial);
        const xml = nativeText(bytes, "word/comments.xml");
        expect(xml).toMatch(/<w:b\b[^>]*\/>.*?第一回复.*?<\/w:p><w:p\b.*?第二段漢\u{e0100}/su);
      } finally { await next.session.dispose(); }
    }
  } finally { await session.dispose(); }
});

it("distinguishes authored zero blur from native zero angle through DOCX reopen and wraps negative directions", async () => {
  const {session, store} = await dailyWord('<p data-node-id="p0">abc</p>');
  try {
    await session.formatText("p0",0,1,{textShadowEffect:"1pt 1pt 0 #112233"});
    await session.formatText("p0",1,2,{textShadowEffect:"2pt 3pt -45 #112233"});
    await session.flush();
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    const xml = nativeText(bytes);
    expect(xml).toContain('w14:blurRad="0" w14:dist="17961" w14:dir="2700000"');
    expect(xml).toContain('w14:blurRad="25400" w14:dist="38100" w14:dir="18900000"');
    const parts = unzipSync(bytes);
    parts["word/document.xml"] = strToU8(xml.replace('w14:dir="18900000"', 'w14:dir="0"'));
    const next = await reopen(zipSync(parts), "shadow-angle");
    try {
      const again = (await exportChunkedPackageToDocx(next.store)).bytes;
      expect(nativeText(again)).toContain('w14:blurRad="25400" w14:dist="38100" w14:dir="0"');
    } finally { await next.session.dispose(); }
  } finally { await session.dispose(); }
});
it("MAC-1TO1 splitting a styled table partitions native style bindings and rebases merged-cell continuations through undo, redo and strict reopen", async () => {
  const row = (left: string, right: string, merge: string, color: string) =>
    '<w:tr><w:tc><w:tcPr><w:vMerge w:val="' + merge + '"/><w:shd w:val="clear" w:fill="' + color + '"/></w:tcPr>' +
    (left ? '<w:p><w:r><w:t>' + left + '</w:t></w:r></w:p>' : '<w:p/>') +
    '</w:tc><w:tc><w:p><w:r><w:t>' + right + '</w:t></w:r></w:p></w:tc></w:tr>';
  const input = mutateDocx("04-styles-sections.docx", {
    "word/styles.xml": () => styles('<w:style w:type="paragraph" w:styleId="Normal" w:default="1"/>' +
      '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblStylePr w:type="firstRow">' +
      '<w:tcPr><w:shd w:val="clear" w:fill="4472C4"/></w:tcPr></w:tblStylePr></w:style>'),
    "word/document.xml": source => body(source,
      '<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:val="04A0"/></w:tblPr>' +
      '<w:tblGrid><w:gridCol w:w="1440"/><w:gridCol w:w="2880"/></w:tblGrid>' +
      row("A", "a1", "restart", "CCCCCC") + row("", "a2", "continue", "DDEEFF") +
      row("B", "b1", "restart", "EEEEEE") + row("", "b2", "continue", "FFFF88") +
      '</w:tbl><w:p/>'),
  });
  const { session, store } = await reopen(input, "split-styled-table");
  try {
    const chunkId = session.loadedChunkIds.find(id => session.getChunk(id)!.blocks.some(node => node.kind === "table"))!;
    const records = () => session.getChunk(chunkId)!.records.filter(r => r.field === "tables")
      .map(r => r.value as unknown as {nodeId: string; styleContexts: {kind: string; nodeId: string}[]; continuationFormats: {row: number}[]});
    const original = records()[0]!;
    expect(original.styleContexts.filter(c => c.kind === "run").length).toBeGreaterThanOrEqual(6);
    expect(original.continuationFormats.map(f => f.row)).toEqual([1, 3]);
    const second = await session.splitTable(original.nodeId, 2);
    const checkSplit = async () => {
      const tables = records();
      expect(tables.map(t => t.nodeId)).toEqual([original.nodeId, second]);
      for (const t of tables) {
        expect(t.styleContexts.find(c => c.kind === "table")?.nodeId).toBe(t.nodeId);
        expect(t.styleContexts.filter(c => c.kind === "run")).toHaveLength(3);
        expect(t.continuationFormats.map(f => f.row)).toEqual([1]);
      }
      expect(tables.flatMap(t => t.styleContexts.map(c => c.nodeId)).sort()).toEqual(
        [...original.styleContexts.map(c => c.nodeId), second].sort());
      await session.flush();
      const bytes = (await exportChunkedPackageToDocx(store)).bytes;
      const xml = nativeText(bytes);
      expect(xml.match(/<w:tblStyle w:val="Grid"/g)).toHaveLength(2);
      expect(xml).toMatch(/<\/w:tbl>\s*<w:p[\s\S]*?<w:tbl>/);
      const next = await reopen(bytes, "split-styled-reopen");
      try {
        const blocks = next.session.loadedChunkIds.flatMap(id => next.session.getChunk(id)!.blocks);
        expect(blocks.map(b => b.kind).slice(0, 3)).toEqual(["table", "paragraph", "table"]);
        expect(blocks.filter(b => b.kind === "table").map(n => wordTableLayout(n).rows.length)).toEqual([2, 2]);
        expect(wordNodeHtml(blocks[0]!)).toContain("a2");
        expect(wordNodeHtml(blocks[2]!)).toContain("b2");
      } finally { await next.session.dispose(); }
    };
    await checkSplit();
    await session.undo();
    expect(records()).toEqual([original]);
    await session.flush();
    expect(nativeText((await exportChunkedPackageToDocx(store)).bytes).match(/<w:tbl>/g)).toHaveLength(1);
    await session.redo();
    await checkSplit();
  } finally { await session.dispose(); }
});
