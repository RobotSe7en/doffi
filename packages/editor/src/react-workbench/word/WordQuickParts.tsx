import { useMemo, useState } from "react";
import type { ReactElement } from "react";
import { createOpaqueId, DocumentError } from "@doffi/core";
import type { WordBuildingBlock } from "@doffi/core";
import { evaluateWordV3FieldInstruction } from "@doffi/render";
import { loadWordV3AutoText, saveWordV3AutoText, resetWordV3AutoText, wordV3AutoTextBuildingBlock, WORD_V3_AUTOTEXT_KEY } from "../../editors/word/auto-text.js";
import type { WordV3AutoTextEntry } from "../../editors/word/auto-text.js";
import { WordDialogFrame } from "./WordParagraphDialogs.js";
import { WordField } from "./WordFields.js";
import { wordParityPoint } from "./word-parity-targets.js";
import type { WordWorkbenchRuntime } from "./WordWorkbench.js";

const BUILTIN_QUICK_PARTS: readonly WordBuildingBlock[] = [
  {
    id: "builtin-signature",
    name: "商务签名块",
    gallery: "autoText",
    category: "内置自动图文集",
    description: "包含致礼、签名人及日期占位。",
    html: "<p>此致<br>敬礼！</p><p>签名人：____________<br>日期：2026年11月27日</p>",
  },
  {
    id: "builtin-confidential",
    name: "机密声明栏",
    gallery: "autoText",
    category: "内置自动图文集",
    description: "用于报告或合同首页的内部保密声明。",
    html: '<p style="border:0.75pt solid #b7472a;padding:6pt;background-color:#fdf2ef;color:#7f2a17"><strong>机密声明：</strong>本文档仅供指定收件人审阅，未经书面许可禁止复制、转发或向第三方披露。</p>',
  },
  {
    id: "builtin-meeting-header",
    name: "会议纪要抬头",
    gallery: "quickParts",
    category: "常用文档部件",
    description: "标准会议时间、地点、参会人与议题摘要。",
    html: '<p style="border-bottom:1.5pt solid #2f5496;padding-bottom:4pt"><strong>会议纪要</strong>｜时间：____________　地点：____________　主持人：____________</p>',
  },
  {
    id: "builtin-approval-note",
    name: "审阅批准意见栏",
    gallery: "quickParts",
    category: "常用文档部件",
    description: "标准公文或制度审批栏。",
    html: '<p style="border:0.5pt solid #44546a;padding:6pt">审核意见：________________________　审批人：________　日期：________</p>',
  },
];

export function WordQuickPartsDialog({runtime:r}:{readonly runtime:WordWorkbenchRuntime}):ReactElement {
  const storage=():Storage=>{const view=r.hostElement.ownerDocument.defaultView;if(!view)throw new DocumentError("InvalidOperation","无法访问本地自动图文集。");return view.localStorage;};
  const [initial]=useState(()=>{try{return {entries:loadWordV3AutoText(storage()),error:""};}catch(failure){return {entries:[] as readonly WordV3AutoTextEntry[],error:failure instanceof Error?failure.message:String(failure)};}});
  const [local,setLocal]=useState(initial.entries),[error,setError]=useState(initial.error),[invalidLocal,setInvalidLocal]=useState(!!initial.error),[id,setId]=useState(BUILTIN_QUICK_PARTS[0]!.id),[name,setName]=useState("");
  const localBlocks = useMemo(() => local.map(wordV3AutoTextBuildingBlock), [local]);
  const blocks=[...new Map([...BUILTIN_QUICK_PARTS,...localBlocks,...r.editor.session.getStyles().word.metadata.word?.buildingBlocks??[]].map(block=>[block.id,block])).values()],selected=blocks.find(block=>block.id===id),builtin=new Set(BUILTIN_QUICK_PARTS.map(block=>block.id));
  const assertEditing=():void=>{if(r.disposed||!r.editor.editable||r.config.busy||r.state.composing)throw new DocumentError("InvalidOperation","当前不能保存或删除自动图文集。");};
  const act=(work:()=>Promise<void>):void=>{void r.run(work,true,false).then(()=>setError("")).catch(failure=>setError(failure instanceof Error?failure.message:String(failure)));};
  const update=async(next:readonly WordV3AutoTextEntry[],doc:readonly WordBuildingBlock[],changeDocument:boolean):Promise<void>=>{
    assertEditing();
    const target=storage(),previous=target.getItem(WORD_V3_AUTOTEXT_KEY);saveWordV3AutoText(target,next);
    try{if(changeDocument)await r.editor.session.setWordOptions({buildingBlocks:[...doc]});}
    catch(failure){try{if(previous===null)target.removeItem(WORD_V3_AUTOTEXT_KEY);else target.setItem(WORD_V3_AUTOTEXT_KEY,previous);}catch{throw new DocumentError("InvalidOperation","文档部件未保存，本地库回退失败。");}throw failure;}
    setLocal(next);setInvalidLocal(false);
  };
  return <WordDialogFrame runtime={r} slot="quick-parts" title="文档部件与自动图文集" submitLabel="插入所选部件" onSubmit={()=>{if(!selected)throw new DocumentError("InvalidOperation","请选择有效的文档部件。");return r.editor.session.insertBuildingBlock(wordParityPoint(r),selected);}}>
    <WordField label="文档部件" value={id} onChange={setId}>{blocks.map(block=><option key={block.id} value={block.id}>{block.name}</option>)}</WordField>
    <div role="group" aria-label="快速插入文档属性域">{[["作者","AUTHOR"],["标题","TITLE"],["主题","SUBJECT"],["关键字","KEYWORDS"],["备注","COMMENTS"],["模板","TEMPLATE"]].map(([label,instruction])=><button key={instruction} type="button" onClick={()=>act(async()=>{const point=wordParityPoint(r),code=" "+instruction+" ",result=evaluateWordV3FieldInstruction(code,{metadata:r.editor.session.getStyles().word.metadata})??"";await r.editor.session.insertField(point,point.offset,code,result);r.closeDialog("quick-parts");})}>{label}</button>)}</div>
    <WordField label="新建自动图文集名称" value={name} onChange={setName}/><button type="button" onClick={()=>act(async()=>{if(!name.trim())throw new DocumentError("InvalidOperation","请输入自动图文集名称。");const text=(await r.editor.selection.text()).trim();assertEditing();if(!text)throw new DocumentError("InvalidOperation","请先在文档中选中要保存的文本内容。");const entry={id:"at-"+createOpaqueId(),name:name.trim(),text},block=wordV3AutoTextBuildingBlock(entry),saved=loadWordV3AutoText(storage()),doc=r.editor.session.getStyles().word.metadata.word?.buildingBlocks??[];await update([...saved,entry],[...doc,block],true);setId(block.id);setName("");})}>将所选内容保存到自动图文集</button>
    <button type="button" disabled={!selected||builtin.has(id)||selected.gallery!=="autoText"} onClick={()=>act(async()=>{const saved=loadWordV3AutoText(storage()),doc=r.editor.session.getStyles().word.metadata.word?.buildingBlocks??[];await update(saved.filter(entry=>entry.id!==id),doc.filter(block=>block.id!==id),doc.some(block=>block.id===id));setId(BUILTIN_QUICK_PARTS[0]!.id);})}>删除所选自动图文集</button>
    {invalidLocal&&<button type="button" onClick={()=>{try{resetWordV3AutoText(storage());setLocal([]);setInvalidLocal(false);setError("");}catch(failure){setError(failure instanceof Error?failure.message:String(failure));}}}>清除无效本地库</button>}{error&&<p role="alert">{error}</p>}
  </WordDialogFrame>;
}
