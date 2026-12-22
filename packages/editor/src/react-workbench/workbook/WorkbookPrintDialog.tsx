import { useRef,useState } from "react";
import type {ReactElement} from "react";
import {defaultWorkbookPrint,DocumentError,workbookV3SheetMetadata} from "@doffi/core";
import type {WorkbookPrint} from "@doffi/core";
import {OfficeDialog} from "../OfficeDialog.js";
import {parseRange,rangeText} from "./workbook-ranges.js";
import {WorkbookV3CellAddress} from "../../editors/workbook/state.js";
import type {WorkbookPanelProps} from "./WorkbookPanels.js";

const mm=(w:number,h:number)=>({widthPt:w*72/25.4,heightPt:h*72/25.4});
const sizes=[["A4",mm(210,297)],["A3",mm(297,420)],["A5",mm(148,210)],["Letter",{widthPt:612,heightPt:792}],["Legal",{widthPt:612,heightPt:1008}]] as const;
const column=(i:number)=>WorkbookV3CellAddress(0,i).slice(0,-1);
const parts=(s:string)=>s.split(/[，,;；]/).map(t=>t.trim()).filter(Boolean);
const labels={left:"左",right:"右",top:"上",bottom:"下",header:"页眉",footer:"页脚"} as const;
const bools={headings:"打印行号列标",gridLines:"打印网格线",horizontalCentered:"水平居中",verticalCentered:"垂直居中",blackAndWhite:"黑白打印"} as const;
function title(value:string,axis:"row"|"column") {
  const [a,b,...extra]=value.replace(/\$/g,"").split(":");
  if (!a || extra.length) throw new DocumentError("InvalidOperation","请输入 1:2 或 A:B 格式的重复标题。");
  const input=(s:string)=>axis==="row"?"A"+s:s+"1";
  const r=parseRange(input(a)+":"+input(b??a));
  return {from:r.from[axis],to:r.to[axis]};
}

export function WorkbookPrintDialog({controller:c}:WorkbookPanelProps):ReactElement {
  const [sheet]=useState(()=>c.session.getStyles().workbook.sheets.find(s=>s.sheetId===c.state.activeSheetId)!);
  const [print]=useState(()=>workbookV3SheetMetadata(sheet).print??defaultWorkbookPrint());
  const margins=print.marginsPt??{left:54,right:54,top:54,bottom:54,header:24,footer:24};
  const fields=useRef<HTMLDivElement>(null);
  const [areas,setAreas]=useState(()=>print.areas.map(rangeText).join(", "));
  const [paper,setPaper]=useState(()=>sizes.find(([,p])=>print.paper && Math.abs(p.widthPt-print.paper.widthPt)<0.01 &&
    Math.abs(p.heightPt-print.paper.heightPt)<0.01)?.[0]??(print.paper?"自定义":"默认"));
  const [fit,setFit]=useState(print.scale.kind==="fit");
  const close=()=>{c.printDialog=false;c.notify();};
  const submit=async()=>{
    const field=(key:string)=>fields.current!.querySelector<HTMLInputElement>('[name="'+key+'"]')!;
    const value=(key:string)=>field(key).value.trim();
    const number=(key:string)=>{
      const text=value(key);
      if (!text || !Number.isFinite(Number(text))) throw new DocumentError("InvalidOperation","请填写有效数值。");
      return Number(text);
    };
    const size=sizes.find(s=>s[0]===paper)?.[1]??(paper==="自定义"?{widthPt:number("width"),heightPt:number("height")}:undefined);
    const {paper:_,repeatRows:_r,repeatColumns:_c,...base}=print;
    const breaks=(key:"rowBreaks"|"columnBreaks",max:number)=>parts(value(key)).map(n=>{
      const before=Number(n)-1;
      return print[key].find(b=>b.before===before)??{before,from:0,to:max};
    }).sort((a,b)=>a.before-b.before);
    const settings:WorkbookPrint={...base,areas:parts(areas).map(parseRange),...(size?{paper:size}:{}),
      orientation:value("orientation") as WorkbookPrint["orientation"], pageOrder:value("order") as WorkbookPrint["pageOrder"],
      ...(value("rows")?{repeatRows:title(value("rows"),"row")} :{}),
      ...(value("columns")?{repeatColumns:title(value("columns"),"column")} :{}),
      rowBreaks:breaks("rowBreaks",16383),columnBreaks:breaks("columnBreaks",1048575),
      marginsPt:{left:number("left"),right:number("right"),top:number("top"),bottom:number("bottom"),header:number("header"),footer:number("footer")},
      scale:fit?{kind:"fit",width:number("across"),height:number("down")}:{kind:"percent",percent:number("percent")}};
    for(const key of Object.keys(bools) as (keyof typeof bools)[]) settings[key]=field(key).checked;
    await c.run(async()=>{
      if(c.state.activeSheetId!==sheet.sheetId || c.mode!=="edit")throw new DocumentError("RevisionConflict","当前工作表已更改。");
      await c.session.setPrintSettings(sheet.sheetId,settings,sheet.printVersion??null);
    });
  };
  return <OfficeDialog open title="页面设置" width="570px" onClose={close} onSubmit={submit} restoreFocus={()=>c.focusGrid()}>
    <div className="wb-book-print" ref={fields}>
      <fieldset><legend>纸张</legend>
        <label>纸张大小<select value={paper} onChange={e=>setPaper(e.currentTarget.value)}>
          <option>默认</option>{sizes.map(([s])=><option key={s}>{s}</option>)}<option>自定义</option>
        </select></label>
        <label>打印方向<select name="orientation" defaultValue={print.orientation}><option value="default">默认</option><option value="portrait">纵向</option><option value="landscape">横向</option></select></label>
        <label>打印顺序<select name="order" defaultValue={print.pageOrder}><option value="downThenOver">先列后行</option><option value="overThenDown">先行后列</option></select></label>
        {paper==="自定义" && <><label>宽度 (pt)<input name="width" type="number" defaultValue={print.paper?.widthPt??612}/></label>
          <label>高度 (pt)<input name="height" type="number" defaultValue={print.paper?.heightPt??792}/></label></>}
      </fieldset>
      <fieldset><legend>页边距 (pt)</legend>
        {(Object.keys(labels) as (keyof typeof labels)[]).map(key=><label key={key}>{labels[key]}<input type="number" min="0" step="any" name={key} defaultValue={margins[key]}/></label>)}
      </fieldset>
      <fieldset><legend>缩放</legend>
        <label><input type="checkbox" checked={fit} onChange={e=>setFit(e.currentTarget.checked)}/>调整为指定页数</label>
        <label>比例 (%)<input type="number" name="percent" min="10" max="400" disabled={fit} defaultValue={print.scale.kind==="percent"?print.scale.percent:100}/></label>
        <label>宽 (页)<input type="number" name="across" min="0" disabled={!fit} defaultValue={print.scale.kind==="fit"?print.scale.width:1}/></label>
        <label>高 (页)<input type="number" name="down" min="0" disabled={!fit} defaultValue={print.scale.kind==="fit"?print.scale.height:0}/></label>
      </fieldset>
      <fieldset><legend>工作表</legend>
        <label>打印区域<input name="areas" value={areas} onChange={e=>setAreas(e.currentTarget.value)} placeholder="A1:F30, H1:M30"/></label>
        <button type="button" onClick={()=>setAreas(c.editor.selectionRanges().map(rangeText).join(", "))}>使用当前选区</button>
        <label>顶端标题行<input name="rows" placeholder="1:2" defaultValue={print.repeatRows?(print.repeatRows.from+1)+":"+(print.repeatRows.to+1):""}/></label>
        <label>左端标题列<input name="columns" placeholder="A:B" defaultValue={print.repeatColumns?column(print.repeatColumns.from)+":"+column(print.repeatColumns.to):""}/></label>
        <label>分页前行号<input name="rowBreaks" placeholder="21, 41" defaultValue={print.rowBreaks.map(b=>b.before+1).join(", ")}/></label>
        <label>分页前列号<input name="columnBreaks" placeholder="8, 15" defaultValue={print.columnBreaks.map(b=>b.before+1).join(", ")}/></label>
        {(Object.keys(bools) as (keyof typeof bools)[]).map(key=><label key={key}><input name={key} type="checkbox" defaultChecked={print[key]}/>{bools[key]}</label>)}
      </fieldset>
    </div>
  </OfficeDialog>;
}
