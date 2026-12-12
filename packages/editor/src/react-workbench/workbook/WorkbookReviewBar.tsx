import { useMemo,useState } from "react";
import type { ReactElement } from "react";
import { DocumentError,workbookV3SheetMetadata } from "@doffi/core";
import type { OpEnvelope,WorkbookRange,WorkbookStructureCommand } from "@doffi/core";
import { WorkbookV3CellAddress } from "../../workbook-v3/state.js";
import type { WorkbookPanelProps } from "./WorkbookPanels.js";

type Branch=`sug:${string}`;
const identity=(op:OpEnvelope)=>op.opId.actor+":"+op.opId.seq;
const within=(range:WorkbookRange,row:number,column:number)=>row>=range.from.row && row<=range.to.row && column>=range.from.column && column<=range.to.column;
const location=(range:WorkbookRange)=>WorkbookV3CellAddress(range.from.row,range.from.column)+":"+WorkbookV3CellAddress(range.to.row,range.to.column);
function cell(op:OpEnvelope) {
  return op.payload.kind==="map-set" && op.payload.key==="cell" ?
    op.payload.value as unknown as {sheetId:string;row:number;column:number}:undefined;
}
function description(op:OpEnvelope):string {
  const at=cell(op);
  if (at) return at.sheetId+" · "+WorkbookV3CellAddress(at.row,at.column);
  if (op.payload.kind!=="map-set" || op.payload.key!=="structure") return "工作簿";
  const command=op.payload.value as unknown as WorkbookStructureCommand;
  switch(command.kind) {
    case "comment":return "批注 · "+("range" in command.edit ? location(command.edit.range):command.edit.id);
    case "merge":return (command.merge?"合并 ":"取消合并 ")+location(command.range);
    case "axis":return (command.action==="insert"?"插入":"删除")+command.count+(command.axis==="row"?"行":"列")+" · "+(command.index+1);
    case "rename":return "工作表重命名 · "+command.name;
    case "freeze":return "冻结 "+command.rows+" 行 "+command.columns+" 列";
    case "deleteSheet":return "删除工作表 · "+command.sheetId;
    default:return "工作簿 · "+command.kind;
  }
}

export function WorkbookReviewBar({controller:c}:WorkbookPanelProps): ReactElement {
  const [selected,select]=useState(""),[scope,setScope]=useState("region"),[chosen,setChosen]=useState(""),[run,setRun]=useState("");
  const host=c.config().hostActions?.collaboration;
  const {all,branches}=useMemo(()=>{
    const all=c.session.suggestions();
    return {all,branches:Array.from(new Set(all.map(op=>op.branchId as Branch)))};
  },[c.session,c.session.suggestionVersion]);
  const runs=Array.from(new Set([...c.agentRuns,...all.flatMap(op=>op.agentRunId?[op.agentRunId]:[]),...(host?.runs?.map(r=>r.agentRunId)??[])]));
  const branch=branches.find(id=>id===selected) ?? branches[0];
  const pending=useMemo(()=>branch ? all.filter(op=>op.branchId===branch):[],[all,branch]);
  const ready=c.initialized && !c.config().busy && !c.registry.queue.pending && !c.composing && !c.state.composing;
  const editable=ready && c.mode==="edit";
  const areas=c.editor.selectionRanges(), range=areas[0]!,sheetId=c.state.activeSheetId;
  const sheet=branch && c.session.getStyles().workbook.sheets.find(s=>s.sheetId===sheetId);
  const table=sheet && workbookV3SheetMetadata(sheet).tables?.find(t=>within(t.range,range.from.row,range.from.column));
  const region=(op:OpEnvelope) => {
    const at=cell(op);
    return !!at && at.sheetId===sheetId && (scope==="table" && table ? within(table.range,at.row,at.column):areas.some(a=>within(a,at.row,at.column)));
  };
  const visible=scope==="global"?pending:pending.filter(region);
  const activeIndex=Math.max(0,visible.findIndex(op=>identity(op)===chosen));
  const current=visible[activeIndex];
  const pageSize=100, start=Math.floor(activeIndex/pageSize)*pageSize;
  const grant=host?.branches.find(b=>b.branchId===branch);
  const permissions=grant && new Map(grant.hunks.map(h=>[h.hunkId,h]));
  const canReview=(items:readonly OpEnvelope[])=>editable && items.length>0 && (!host || !!host.onReview && !!grant?.canReview &&
    items.every(item=>{const h=permissions?.get(identity(item));return !!h && !h.disabledReason;}));
  function review(items:readonly OpEnvelope[],accept:boolean) {
    if (!branch || !canReview(items)) return;
    const ids=items.map(identity);
    void c.run(async()=>{
      const live=c.config().hostActions?.collaboration;
      if (live!==host || c.mode!=="edit" || c.composing)
        throw new DocumentError("RevisionConflict","审阅权限已变化。");
      if (live) await live.onReview!(branch!,accept,ids);
      else await c.session.reviewSuggestions(branch!,accept,ids);
    }).catch(c.report);
  }
  const activeRun=runs.includes(run)?run:runs[0];
  const canRevert=editable && (!host || !!host.onRevertAgentRun && host.runs?.some(r=>r.agentRunId===activeRun && r.canRevert));
  const selectedIds=current ? [current]:[];
  const label=scope==="global"?"当前对象":scope==="table"?"当前表项":"当前格";
  return <div className="wb-book-review" data-doffi-workbook-review="" aria-label="建议与 Agent 审阅" hidden={!branches.length && !runs.length}>
    {branch && <>
      <select aria-label="建议分支" value={branch} disabled={!ready}
        onChange={e=>{select(e.currentTarget.value);setChosen("");}}>
        {branches.map(id=><option key={id} value={id}>{id}</option>)}
      </select>
      <select aria-label="建议作用域" value={scope} disabled={!ready} onChange={e=>{setScope(e.currentTarget.value);setChosen("");}}>
        <option value="region">区域 {location(range)}</option>
        <option value="table" disabled={!table}>智能表 {table?.name}</option>
        <option value="global">工作簿全局</option>
      </select>
      {grant && <span>{grant.scope}</span>}
      {visible.length>pageSize && <>
        <button type="button" disabled={!ready || !start} onClick={()=>setChosen(identity(visible[start-pageSize]!))}>上一组建议</button>
        <span>{start+1}–{Math.min(start+pageSize,visible.length)} / {visible.length}</span>
        <button type="button" disabled={!ready || start+pageSize>=visible.length} onClick={()=>setChosen(identity(visible[start+pageSize]!))}>下一组建议</button>
      </>}
      {!!visible.length && <select aria-label="审阅目标" disabled={!ready} value={identity(current!)} onChange={e=>setChosen(e.currentTarget.value)}>
        {visible.slice(start,start+pageSize).map(item=><option key={identity(item)} value={identity(item)}>{permissions?.get(identity(item))?.label ?? description(item)}</option>)}
      </select>}
      <button type="button" disabled={!canReview(pending)} onClick={()=>review(pending,true)}>接受整支</button>
      <button type="button" disabled={!canReview(pending)} onClick={()=>review(pending,false)}>拒绝整支</button>
      {current && <>
        <button type="button" disabled={!canReview(selectedIds)} onClick={()=>review(selectedIds,true)}>接受{label}</button>
        <button type="button" disabled={!canReview(selectedIds)} onClick={()=>review(selectedIds,false)}>拒绝{label}</button>
        {permissions?.get(identity(current))?.disabledReason}
      </>}
      {scope!=="global" && visible.length>1 && <>
        <button type="button" disabled={!canReview(visible)} onClick={()=>review(visible,true)}>接受范围 ({visible.length})</button>
        <button type="button" disabled={!canReview(visible)} onClick={()=>review(visible,false)}>拒绝范围</button>
      </>}
    </>}
    {!!runs.length && <>
      <select aria-label="撤回 Agent 任务ID" value={activeRun} onChange={e=>setRun(e.currentTarget.value)}>
        {runs.map(id=><option key={id} value={id}>{id}</option>)}
      </select>
      <button type="button" disabled={!canRevert} onClick={()=>{
        const id=activeRun!;
        void c.run(async()=>{
          if (!canRevert || c.composing || host!==c.config().hostActions?.collaboration || c.mode!=="edit")
            throw new DocumentError("RevisionConflict","撤回权限已变化。");
          if (host) await host.onRevertAgentRun!(id);
          else await c.editor.revertAgentRun(id);
          c.agentRuns=c.agentRuns.filter(value=>value!==id);c.notify();
        }).catch(c.report);
      }}>撤回任务</button>
    </>}
  </div>;
}
