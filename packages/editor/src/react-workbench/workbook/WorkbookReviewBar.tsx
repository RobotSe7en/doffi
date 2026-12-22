import { useMemo,useState } from "react";
import type { ReactElement } from "react";
import { DocumentError,workbookV3SheetMetadata } from "@doffi/core";
import type { OpEnvelope,WorkbookRange,WorkbookStructureCommand } from "@doffi/core";
import { WorkbookV3CellAddress } from "../../editors/workbook/state.js";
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
    case "table":return "智能表 · "+(command.edit.kind==="create"?location(command.edit.range):command.edit.tableId);
    case "drawing":return "绘图 · "+command.edit.nodeId;
    case "hyperlink":return "超链接 · "+(command.edit.kind==="cell"?location(command.edit.range):command.edit.nodeId);
    case "print":return "页面设置 · "+command.sheetId;
    case "definedName":return "名称 · "+(command.edit.kind==="define"?command.edit.definition.name:command.edit.nameId);
    case "rules":return (command.edit.kind==="validation"?"数据验证":"条件格式或规则")+" · "+("rule" in command.edit?command.edit.rule.ruleId:command.edit.ruleId);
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
  const runs=useMemo(()=>Array.from(new Set([...c.agentRuns,...all.flatMap(op=>op.agentRunId?[op.agentRunId]:[]),...(host?.runs?.map(r=>r.agentRunId)??[])])),[all,c.agentRuns,host?.runs]);
  const branch=branches.find(id=>id===selected) ?? branches[0];
  const pending=useMemo(()=>branch ? all.filter(op=>op.branchId===branch):[],[all,branch]);
  const ready=c.initialized && !c.config().busy && !c.registry.queue.pending && !c.composing && !c.state.composing;
  const editable=ready && c.mode==="edit";
  const areas=c.editor.selectionRanges(), range=areas[0]!,sheetId=c.state.activeSheetId;
  const data=branch ? c.session.getStyles().workbook:undefined;
  const sheet=data?.sheets.find(s=>s.sheetId===sheetId);
  const metadata=useMemo(()=>sheet && workbookV3SheetMetadata(sheet),[sheet]);
  const table=metadata?.tables?.find(t=>within(t.range,range.from.row,range.from.column));
  const visible=useMemo(()=>{
    if(scope==="global") return pending;
    if(scope==="table" && !table) return [];
    const selected=table && scope==="table"?table.range:range;
    const overlaps=(r:WorkbookRange)=>r.from.row<=selected.to.row && r.to.row>=selected.from.row &&
      r.from.column<=selected.to.column && r.to.column>=selected.from.column;
    return pending.filter(op=>{
      const at=cell(op);
      if(at) return at.sheetId===sheetId && within(selected,at.row,at.column);
      if(op.payload.kind!=="map-set" || op.payload.key!=="structure")return false;
      const change=op.payload.value as unknown as WorkbookStructureCommand;
      if(change.sheetId!==sheetId)return false;
      switch(change.kind) {
        case "merge": return overlaps(change.range);
        case "hyperlink":return change.edit.kind==="cell" && overlaps(change.edit.range);
        case "comment":return "range" in change.edit && overlaps(change.edit.range);
        case "table":{
          const edit=change.edit;
          if(edit.kind==="create")return overlaps(edit.range);
          const prior=metadata?.tables?.find(t=>t.tableId===edit.tableId);
          return !!prior && overlaps(prior.range) || edit.kind==="update" && !!edit.range && overlaps(edit.range);
        }
        case "rules":{
          const edit=change.edit;
          if("rule" in edit)return edit.rule.ranges.some(overlaps);
          if(edit.kind==="visual")return edit.ranges.some(overlaps);
          const rule=metadata?.conditionalRules?.find(r=>r.ruleId===edit.ruleId) ??
            metadata?.dataValidations?.find(r=>r.ruleId===edit.ruleId) ??
            data?.visualRules?.find(r=>r.sheetId===sheetId && r.ruleId===edit.ruleId);
          return rule?.ranges.some(overlaps) ?? false;
        }
        default:return false;
      }
    });
  },[scope,pending,table,sheetId,metadata,data?.visualRules,range.from.row,range.to.row,range.from.column,range.to.column]);
  const activeIndex=Math.max(0,visible.findIndex(op=>identity(op)===chosen));
  const current=visible[activeIndex];
  const pageSize=100, start=Math.floor(activeIndex/pageSize)*pageSize;
  const grant=host?.branches.find(b=>b.branchId===branch);
  const permissions=useMemo(()=>grant && new Map(grant.hunks.map(h=>[h.hunkId,h])),[grant]);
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
