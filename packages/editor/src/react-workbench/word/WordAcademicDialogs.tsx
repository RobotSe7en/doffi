import { useState } from "react";
import type { ReactElement } from "react";
import { DocumentError, WordCitationSourceSchema, formatWordCitation } from "@doffi/core";
import type { WordBibliographyStyle, WordCitationSource } from "@doffi/core";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField, WordFlag, wordOptions } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

const quote=(value:string):string=>value.replace(/\\/g,"\\\\").replace(/"/g,'\\"');
function selectedText(r:WordWorkbenchRuntime):string {
  const range=r.editor.selection.ordered();
  if(!range||range[0].chunkId!==range[1].chunkId||range[0].nodeId!==range[1].nodeId)return "";
  return r.editor.session.getChunk(range[0].chunkId)?.nodes.get(range[0].nodeId)?.text?.slice(range[0].offset,range[1].offset)??"";
}
export function WordAcademicFieldDialog({runtime:r,kind}:{readonly runtime:WordWorkbenchRuntime;readonly kind:"insert-field"|"insert-citation"|"mark-index"|"mark-toa"}):ReactElement {
  const sources=r.editor.session.getStyles().word.metadata.word?.bibliography?.sources??[];
  const [value,setValue]=useState(kind==="insert-field"?"PAGE":kind==="insert-citation"?sources[0]?.tag??"":selectedText(r)),[cached,setCached]=useState(""),[pages,setPages]=useState(""),[suppressAuthor,setSuppressAuthor]=useState(false),[suppressYear,setSuppressYear]=useState(false),[subEntry,setSubEntry]=useState(""),[cross,setCross]=useState(""),[bold,setBold]=useState(false),[italic,setItalic]=useState(false),[category,setCategory]=useState("1"),[short,setShort]=useState("");
  const instruction=():string=>{
    if(!value.trim())throw new DocumentError("InvalidOperation","请输入域代码或标记文字。");
    if(kind==="insert-field")return value;
    if(kind==="insert-citation"){
      if(!sources.some(source=>source.tag===value))throw new DocumentError("InvalidOperation","请选择有效的引文源。");
      return 'CITATION '+value+(pages?' \\p "'+quote(pages)+'"':"")+(suppressAuthor?' \\n':"")+(suppressYear?' \\y':"");
    }
    if(kind==="mark-index")return ' XE "'+quote(value+(subEntry?":"+subEntry:""))+'"'+(cross?' \\t "'+quote(cross)+'"':"")+(bold?' \\b':"")+(italic?' \\i':"")+" ";
    return ' TA \\l "'+quote(value)+'"'+(short?' \\s "'+quote(short)+'"':"")+' \\c '+category+' ';
  };
  const insert=async():Promise<void>=>{
    const point=wordParityPoint(r),code=instruction(),bibliography=r.editor.session.getStyles().word.metadata.word?.bibliography;
    const result=kind==="insert-citation"?formatWordCitation(sources.find(source=>source.tag===value)!,bibliography?.style??"APA",{...(pages?{pages}:{}),suppressAuthor,suppressYear,ordinal:1}):cached;
    await r.editor.session.insertField(point,point.offset,code,result);
  };
  const markAll=async():Promise<void>=>{
    const code=instruction(),matches=await r.editor.find(value,{loadColdChunks:true,maxMatches:10000});
    if(!matches.matches.length)throw new DocumentError("InvalidOperation","未在文档中找到标记文字。");
    await r.editor.session.insertFields([...matches.matches].sort((a,b)=>a.chunkId===b.chunkId&&a.nodeId===b.nodeId?b.to-a.to:0).map(match=>({target:{chunkId:match.chunkId,nodeId:match.nodeId},offset:match.to,instruction:code,result:""})));
  };
  return <WordDialogFrame runtime={r} slot={kind} title={kind==="insert-field"?"域":kind==="insert-citation"?"插入引文":kind==="mark-index"?"标记索引项 (XE)":"标记引文目录条目 (TA)"} submitLabel={kind==="mark-index"||kind==="mark-toa"?"标记":"插入"} onSubmit={insert} {...(kind==="mark-index"||kind==="mark-toa"?{extraFooterButtons:[{label:"标记全部",run:()=>r.run(markAll)}]}:{})}>
    <WordField label={kind==="insert-field"?"域代码":kind==="insert-citation"?"引文源标记":kind==="mark-index"?"主索引项":"完整引文"} value={value} onChange={setValue} required>{kind==="insert-citation"?sources.map(source=><option key={source.tag} value={source.tag}>{source.tag+" — "+source.title}</option>):undefined}</WordField>
    {kind==="insert-field"&&<WordField label="域缓存结果" value={cached} onChange={setCached}/>}
    {kind==="insert-citation"&&<><WordField label="引文页码" value={pages} onChange={setPages}/><WordFlag label="隐藏作者" checked={suppressAuthor} onChange={setSuppressAuthor}/><WordFlag label="隐藏年份" checked={suppressYear} onChange={setSuppressYear}/><button type="button" onClick={()=>r.openDialog("citations")}>管理源…</button></>}
    {kind==="mark-index"&&<><WordField label="次索引项" value={subEntry} onChange={setSubEntry}/><WordField label="交叉引用" value={cross} onChange={setCross}/><WordFlag label="页码加粗" checked={bold} onChange={setBold}/><WordFlag label="页码斜体" checked={italic} onChange={setItalic}/></>}
    {kind==="mark-toa"&&<><WordField label="简短引文" value={short} onChange={setShort}/><WordField label="引文类别" value={category} onChange={setCategory}>{wordOptions(Array.from({length:7},(_,index)=>[String(index+1),String(index+1)]))}</WordField></>}
  </WordDialogFrame>;
}

export function WordDirectoryDialog({runtime:r,kind}:{readonly runtime:WordWorkbenchRuntime;readonly kind:"insert-bibliography"|"insert-index"|"insert-toa"}):ReactElement {
  const bibliography=r.editor.session.getStyles().word.metadata.word?.bibliography;
  const [style,setStyle]=useState<WordBibliographyStyle>(bibliography?.style??"APA"),[columns,setColumns]=useState("2"),[alpha,setAlpha]=useState(true),[separator,setSeparator]=useState(", "),[category,setCategory]=useState("1"),[passim,setPassim]=useState(true);
  return <WordDialogFrame runtime={r} slot={kind} title={kind==="insert-bibliography"?"书目":kind==="insert-index"?"索引":"引文目录"} onSubmit={async()=>{
    const point=wordParityPoint(r),instruction=kind==="insert-bibliography"?" BIBLIOGRAPHY ":kind==="insert-index"?' INDEX \\c "'+columns+'"'+(alpha?' \\h "A"':"")+(separator!==", "?' \\e "'+quote(separator)+'"':"")+" ":' TOA \\h \\c "'+category+'"'+(passim?' \\p':"")+" ";
    await r.editor.session.insertFields([{target:point,offset:point.offset,instruction,result:kind==="insert-index"?"索引":kind==="insert-toa"?"引文目录":"参考文献"}],kind==="insert-bibliography"?{documentOptions:{bibliography:{...bibliography,style,sources:(bibliography?.sources??[]).map(source=>({...source,authors:source.authors?.map(author=>({...author}))}))}}}:{});
  }}>
    {kind==="insert-bibliography"?<WordField label="书目样式" value={style} onChange={value=>setStyle(value as WordBibliographyStyle)}>{wordOptions(["APA","MLA","Chicago","IEEE","GB7714"].map(value=>[value,value]))}</WordField>:kind==="insert-index"?<><WordField label="索引栏数" value={columns} onChange={setColumns}>{wordOptions([["1","1 栏"],["2","2 栏"],["3","3 栏"]])}</WordField><WordFlag label="显示字母标题" checked={alpha} onChange={setAlpha}/><WordField label="页码分隔符" value={separator} onChange={setSeparator}/></>:<><WordField label="引文类别" value={category} onChange={setCategory}>{wordOptions(Array.from({length:7},(_,index)=>[String(index+1),String(index+1)]))}</WordField><WordFlag label="使用 passim" checked={passim} onChange={setPassim}/></>}
  </WordDialogFrame>;
}

const sourceFields=[
  ["city","出版城市"],["publisher","出版商"],["journalName","期刊名称"],["volume","卷"],["issue","期"],["pages","页码"],["url","网址"],["standardNumber","标准编号"],
] as const;
export function WordCitationsDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const existing=r.editor.session.getStyles().word.metadata.word?.bibliography;
  const [sources,setSources]=useState<WordCitationSource[]>(()=>existing?.sources.map(source=>({...source,authors:source.authors?.slice()}))??[]),[style,setStyle]=useState<WordBibliographyStyle>(existing?.style??"APA"),[tag,setTag]=useState(""),[title,setTitle]=useState(""),[author,setAuthor]=useState(""),[first,setFirst]=useState(""),[year,setYear]=useState(""),[type,setType]=useState<WordCitationSource["sourceType"]>("Book"),[fields,setFields]=useState<Record<string,string>>({}),[error,setError]=useState("");
  const save=():void=>{
    const cleanTag=tag.trim(), prior=sources.find(source=>source.tag===cleanTag),source=WordCitationSourceSchema.parse({...prior,tag:cleanTag,sourceType:type,title:title.trim(),authors:author?[{...prior?.authors?.[0],last:author,first},...prior?.authors?.slice(1)??[]]:prior?.authors,year:year||undefined,...Object.fromEntries(sourceFields.map(([key])=>[key,fields[key]||undefined]))});
    setSources([...sources.filter(value=>value.tag!==source.tag),source]);setTag("");setTitle("");setAuthor("");setFirst("");setYear("");setFields({});
  };
  return <WordDialogFrame runtime={r} slot={r.dialog??"citations"} title="管理源（引文管理器）" submitLabel="应用到文档" onSubmit={()=>r.editor.session.setWordOptions({bibliography:{style,sources}})}>
    <WordField label="书目样式" value={style} onChange={value=>setStyle(value as WordBibliographyStyle)}>{wordOptions(["APA","MLA","Chicago","IEEE","GB7714"].map(value=>[value,value]))}</WordField>
    <ul>{sources.map(source=><li key={source.tag}><button type="button" onClick={()=>{setTag(source.tag);setTitle(source.title);setAuthor(source.authors?.[0]?.last??"");setFirst(source.authors?.[0]?.first??"");setYear(source.year??"");setType(source.sourceType);setFields(Object.fromEntries(sourceFields.map(([key])=>[key,source[key]??""])));}}>{source.tag+" — "+source.title}</button><button type="button" aria-label={"删除引文源 "+source.tag} onClick={()=>setSources(sources.filter(item=>item.tag!==source.tag))}>删除</button></li>)}</ul>
    <WordField label="引文标记" value={tag} onChange={setTag}/><WordField label="文献标题" value={title} onChange={setTitle}/><WordField label="作者" value={author} onChange={setAuthor}/><WordField label="作者名字" value={first} onChange={setFirst}/><WordField label="年份" value={year} onChange={setYear}/><WordField label="文献类型" value={type} onChange={value=>setType(value as typeof type)}>{wordOptions(["Book","BookSection","JournalArticle","ArticleInAPeriodical","ConferenceProceedings","Report","InternetSite","DocumentFromInternetSite","ElectronicSource","Misc"].map(value=>[value,value]))}</WordField>
    {sourceFields.map(([key,label])=><WordField key={key} label={label} value={fields[key]??""} onChange={value=>setFields({...fields,[key]:value})}/>)}
    <button type="button" onClick={()=>{try{save();setError("");}catch(value){setError(String(value));}}}>保存引文源</button>{error&&<p role="alert">{error}</p>}
  </WordDialogFrame>;
}
