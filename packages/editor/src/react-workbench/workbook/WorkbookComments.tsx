import {useEffect, useState} from "react";
import type {ReactElement} from "react";
import type {WorkbookV3CommentEdit,WorkbookV3CommentThread} from "@doffi/core";
import {WorkbookV3CellAddress} from "../../editors/workbook/state.js";
import type {WorkbookController} from "./workbook-controller.js";

type Thread=WorkbookV3CommentThread;
const location=(t:Thread) => {
  if (!t.range) return "待定位";
  const {from,to}=t.range, first=WorkbookV3CellAddress(from.row,from.column);
  return from.row===to.row && from.column===to.column ? first : first+":"+WorkbookV3CellAddress(to.row,to.column);
};
type Draft={kind:"edit"|"reply";replyId?:string;value:string;version:string;id:string}|{kind:"add";format:"classic"|"modern";value:string};

/** Only one thread and a bounded reply page are mounted, outside the canvas. */
export function WorkbookComments({controller:c}:{controller:WorkbookController}): ReactElement|null {
  const [draft,setDraft]=useState<Draft>(), [page,setPage]=useState(0);
  const [tip,setTip]=useState<{thread:Thread;x:number;y:number}>();
  const sheetId=c.state.activeSheetId, threads=c.comments(), panel=c.commentPanel;
  const active=panel && threads.find(t=>t.id===panel.id);
  const disabled=c.mode!=="edit" || !!c.config().busy || !!c.registry.queue.pending || c.composing;
  useEffect(()=>{
    setDraft(panel?.creating?{kind:"add",format:panel.creating,value:""}:undefined);
    setPage(0);setTip(undefined);
  },[sheetId,panel]);
  useEffect(()=>{
    if (panel || !threads.length) return;
    const surface=c.editor.surface, el=surface.element;
    const clear=()=>setTip(undefined);
    const move=(e:PointerEvent)=>{
      if (e.buttons || c.state.editing) {clear();return;}
      const box=el.getBoundingClientRect(), x=e.clientX-box.left,y=e.clientY-box.top;
      const hit=surface.hitTest(x/surface.screenScale,y/surface.screenScale);
      const thread=hit?.region==="cell" && c.commentAt(hit.row,hit.column);
      if (!thread) clear();
      else setTip(old=>old?.thread===thread ? old : {thread,x:Math.max(0,Math.min(x+12,box.width-264)),y:Math.max(0,Math.min(y+16,box.height-150))});
    };
    el.addEventListener("pointermove",move);el.addEventListener("pointerleave",clear);el.addEventListener("wheel",clear);
    return ()=>{el.removeEventListener("pointermove",move);el.removeEventListener("pointerleave",clear);el.removeEventListener("wheel",clear);};
  },[c,threads,panel]);
  if (!panel) return tip ? <div role="tooltip" className="wb-comment-tip" style={{left:tip.x,top:tip.y}}><b>{location(tip.thread)} · {tip.thread.root.author}</b><p>{tip.thread.root.text.slice(0,260)}</p></div>:null;
  const submit=(edit:WorkbookV3CommentEdit)=>{
    void c.run(async()=>{
      await c.session.editComment(sheetId,edit);
      if (edit.kind==="add") {
        const items=c.comments(); c.commentPanel={id:items[items.length-1]!.id};
      } else if (edit.kind==="delete" && !edit.replyId) c.commentPanel={};
      setDraft(undefined);
    }).catch(c.report);
  };
  const author=c.config().commentAuthor?.trim() || "作者";
  const start=(format:"classic"|"modern")=>setDraft({kind:"add",format,value:""});
  const target=active && {id:active.id,version:active.version};
  const canEdit=!disabled && active?.status!=="needs_reanchor";
  const entry=(t:Thread,m:Thread["root"],replyId?:string)=><article key={m.id}>
    <b>{m.author}</b><p>{m.text}</p>
    <button type="button" disabled={!canEdit} onClick={()=>setDraft({kind:"edit",id:t.id,version:t.version,value:m.text,...(replyId?{replyId}:{})})}>{replyId?"编辑回复":"编辑正文"}</button>
    <button type="button" disabled={disabled} onClick={()=>submit({kind:"delete",id:t.id,version:t.version,...(replyId?{replyId}:{})})}>{replyId?"删除回复":"删除批注"}</button>
  </article>;
  const offset=active ? Math.min(page*12,Math.floor(Math.max(0,active.replies.length-1)/12)*12):0;
  return <aside className="wb-comments" aria-label="批注与备注">
    <header><strong>批注与备注 ({threads.length})</strong>
      <button type="button" aria-label="关闭批注窗格" onClick={()=>{c.commentPanel=null;c.notify();}}>×</button></header>
    <div><button type="button" disabled={disabled} onClick={()=>start("modern")}>新建线程</button>
      <button type="button" disabled={disabled} onClick={()=>start("classic")}>新建备注</button>
      <button type="button" disabled={!threads.length} onClick={()=>void c.executeCommand("prevComment").catch(c.report)}>上一条</button>
      <button type="button" disabled={!threads.length} onClick={()=>void c.executeCommand("nextComment").catch(c.report)}>下一条</button>
    </div>
    {draft && <form onSubmit={event=>{
      event.preventDefault();if (!draft.value.trim() || disabled) return;
      if(draft.kind==="add"){
        const {from,to}=c.editor.selectionRanges()[0]!;
        submit({kind:"add",format:draft.format,range:{from,to},author,text:draft.value});
      } else submit(draft.kind==="reply"?{kind:"reply",id:draft.id,version:draft.version,text:draft.value,author}:
        {kind:"edit",id:draft.id,version:draft.version,text:draft.value,...(draft.replyId?{replyId:draft.replyId}:{})});
    }}>
      <label>{draft.kind==="reply"?"回复":draft.kind==="edit"?"修改正文":("format" in draft && draft.format==="classic"?"新备注":"新批注")+" · "+c.state.address}
        <textarea aria-label="批注正文" maxLength={32767} value={draft.value} onChange={e=>setDraft({...draft,value:e.currentTarget.value})}/></label>
      <button disabled={disabled || !draft.value.trim()} type="submit">保存批注</button>
      <button type="button" onClick={()=>setDraft(undefined)}>取消</button>
    </form>}
    {!draft && !active && <p>{threads.length?"选择上一条或下一条查看批注。":"当前工作表还没有批注。"}</p>}
    {active && target && <>
      <h3>{location(active)} · {active.format==="classic"?"备注":"批注"} · {active.status==="resolved"?"已解决":active.status==="needs_reanchor"?"需要重新定位":"未解决"}</h3>
      <button type="button" disabled={disabled} onClick={()=>{const {from,to}=c.editor.selectionRanges()[0]!;submit({kind:"reanchor",...target,range:{from,to}});}}>定位到当前选区</button>
      {entry(active,active.root)}
      {active.replies.slice(offset,offset+12).map(reply=>entry(active,reply,reply.id))}
      {active.replies.length>12 && <>
        <button type="button" disabled={!offset} onClick={()=>setPage(offset/12-1)}>上页回复</button>
        <button type="button" disabled={offset+12>=active.replies.length} onClick={()=>setPage(offset/12+1)}>下页回复</button>
      </>}
      {active.format==="modern" && <>
        <button type="button" disabled={!canEdit || active.status==="resolved"} onClick={()=>setDraft({kind:"reply",...target,value:""})}>回复</button>
        <button type="button" disabled={!canEdit} onClick={()=>submit({kind:"resolve",...target,resolved:active.status!=="resolved"})}>{active.status==="resolved"?"重新打开":"解决线程"}</button>
      </>}
    </>}
  </aside>;
}
