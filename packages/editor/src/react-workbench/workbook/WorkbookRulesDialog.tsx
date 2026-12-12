import {useRef, useState} from "react";
import type {ReactElement} from "react";
import {createOpaqueId,DocumentError,workbookRuleVersion,workbookV3SheetMetadata} from "@doffi/core";
import type {WorkbookConditionalRule,WorkbookDataValidation,WorkbookRuleEdit,WorkbookV3NativeVisualRule} from "@doffi/core";
import {OfficeDialog} from "../OfficeDialog.js";
import {parseRange,rangeText} from "./workbook-ranges.js";
import type {WorkbookPanelProps} from "./WorkbookPanels.js";

type Rule=WorkbookConditionalRule|WorkbookDataValidation|WorkbookV3NativeVisualRule;
type Compare=Extract<WorkbookConditionalRule,{kind:"cellIs"}>["operator"];
const comparisons:Record<Compare,string>={between:"介于",notBetween:"不介于",equal:"等于",notEqual:"不等于",
  lessThan:"小于",lessThanOrEqual:"小于或等于",greaterThan:"大于",greaterThanOrEqual:"大于或等于"};
const conditional={cellIs:"单元格值",expression:"使用公式",colorScale:"色阶",dataBar:"数据条",iconSet:"图标集"};
const validation={whole:"整数",decimal:"小数",list:"序列",date:"日期",time:"时间",textLength:"文本长度",custom:"自定义",none:"任何值"};
const labels={...conditional,...validation};
const formula=(input:string)=>input.startsWith("=")?input:"="+input;
const color=(style:string|undefined,fallback:string)=>style?.match(/^v3-rule-\w+-([0-9a-f]{6})$/i)?.[1]?"#"+style.slice(-6):fallback;

/** Draft fields are isolated in the dialog. Saving, removing or moving a
 * rule issues one version-checked command against the selected worksheet. */
export function WorkbookRulesDialog({controller:c}:WorkbookPanelProps):ReactElement {
  const [data]=useState(()=>c.session.getStyles().workbook);
  const [sheet]=useState(()=>data.sheets.find(s=>s.sheetId===c.state.activeSheetId)!);
  const [meta]=useState(()=>workbookV3SheetMetadata(sheet));
  const isValidation=c.rulesDialog==="validation";
  const [rules]=useState<readonly Rule[]>(()=>isValidation?meta.dataValidations??[]:
    [...meta.conditionalRules??[],...data.visualRules?.filter(rule=>rule.sheetId===sheet.sheetId)??[]].sort((a,b)=>a.priority-b.priority));
  const [id,select]=useState("");
  const initial=isValidation?"whole":"cellIs";
  const [kind,setKind]=useState<Rule["kind"]>(initial);
  const [op,setOp]=useState<Compare>("between");
  const [changedColor,setChangedColor]=useState(false);
  const fields=useRef<HTMLDivElement>(null);
  const current=rules.find(r=>r.ruleId===id);
  const prior=current && "allowBlank" in current?current:undefined;
  const currentPriority=current && "priority" in current?current.priority:undefined;
  const priorVisual=current && "dialect" in current?current:undefined;
  const scale=current?.kind==="colorScale"?current.stops:undefined;
  const version=current?workbookRuleVersion(sheet,current.ruleId):null;
  const close=()=>{c.rulesDialog=undefined;c.notify();};
  const send=async(edit:WorkbookRuleEdit)=>{
    await c.run(async()=>{
      if(c.mode!=="edit"||c.state.activeSheetId!==sheet.sheetId||c.composing)
        throw new DocumentError("RevisionConflict","工作表或输入状态已改变，请重新打开。");
      await c.session.editRule(sheet.sheetId,edit);
    });
  };
  const action=(edit:WorkbookRuleEdit)=>{void send(edit).then(close,c.report);};
  const pair=op==="between"||op==="notBetween";
  const numeric=!(["expression","list","custom","none","dataBar","colorScale","iconSet"] as string[]).includes(kind);
  const expression=current&&"expression" in current?current.expression:current&&"formulas" in current?current.formulas[0]:"";
  const submit=async()=>{
    const field=(name:string)=>fields.current!.querySelector<HTMLInputElement>('[name="'+name+'"]')!;
    const value=(name:string)=>field(name).value.trim();
    const flag=(name:string)=>field(name).checked;
    const ranges=value("areas").split(/[,，;；]/).map(parseRange);
    const ruleId=current?.ruleId??"rule-"+createOpaqueId();
    const base={ruleId,origin:ranges[0]!.from,ranges};
    const formulas=numeric?[formula(value("one")),...pair?[formula(value("two"))]:[]]:[];
    if (isValidation) {
      const props={...base,allowBlank:flag("blank"),showInputMessage:flag("input"),showErrorMessage:flag("error"),
        errorStyle:value("style") as WorkbookDataValidation["errorStyle"],errorTitle:value("errorTitle"),error:value("message"),
        promptTitle:value("promptTitle"),prompt:value("prompt")};
      let rule:WorkbookDataValidation;
      switch(kind) {
        case "none":rule={...props,kind};break;
        case "list":{
          const raw=value("one");
          const expression=raw.startsWith("=")?raw:'="'+raw.replaceAll('"','""')+'"';
          rule={...props,kind,expression,dropdown:flag("dropdown")};break;
        }
        case "custom":rule={...props,kind,expression:formula(value("one"))};break;
        case "whole":case "decimal":case "date":case "time":case "textLength":
          rule={...props,kind,operator:op,formulas};break;
        default:throw new Error("无效的数据验证类型。");
      }
      await send({kind:"validation",version,rule});
      return;
    }
    const priority=Number(value("priority"));
    if (kind==="dataBar"||kind==="iconSet") {
      await send({kind:"visual",ruleId,version,type:kind,ranges,priority,
        ...kind==="dataBar" && (changedColor||priorVisual?.kind!=="dataBar")?{color:value("fill")}:{},
        showValue:flag("show"),reverse:kind==="iconSet" && flag("reverse")});
      return;
    }
    const props={...base,priority,stopIfTrue:kind!=="colorScale" && flag("stop")};
    if(kind==="colorScale"){
      const colors=[value("low"),value("high")];
      const stops=[{kind:"min" as const,cssClass:"low"},{kind:"max" as const,cssClass:"high"}];
      const reuse=scale && !changedColor;
      await send({kind:"conditional",version,rule:{...props,kind,stops:reuse?scale:stops},...reuse?{}:{colors}});
      return;
    }
    const original=current && "cssClass" in current && !changedColor?current:undefined;
    const style=original?{...original.cssClass?{cssClass:original.cssClass}:{},...original.numberFormatId?{numberFormatId:original.numberFormatId}:{}}:{};
    const rule:WorkbookConditionalRule=kind==="expression"?{...props,...style,kind,expression:formula(value("one"))}:
      {...props,...style,kind:"cellIs",operator:op,formulas};
    await send({kind:"conditional",version,rule,...original?{}:{colors:[value("fill")]}});
  };
  return <OfficeDialog open title={isValidation?"数据验证":"条件格式规则管理器"} width="570px" onClose={close} onSubmit={submit} restoreFocus={()=>c.focusGrid()}>
    <div className="wb-book-print">
      <fieldset><legend>工作表规则</legend>
        <label>已有规则<select value={id} onChange={e=>{
          const next=rules.find(r=>r.ruleId===e.currentTarget.value);
          select(e.currentTarget.value);setChangedColor(false);setKind(next?.kind??initial);setOp(next && "operator" in next?next.operator:"between");
        }}>
          <option value="">新建规则</option>
          {rules.map(rule=><option key={rule.ruleId} value={rule.ruleId}>{"priority" in rule?rule.priority+" · ":""}{labels[rule.kind]} · {rule.ranges.map(rangeText).join(", ")}</option>)}
        </select></label>
        {current&&<>
          <button type="button" onClick={()=>action({kind:"remove",ruleId:id,version})}>删除规则</button>
          {!isValidation&&([-1,1] as const).map(offset=><button type="button" key={offset} disabled={!rules[rules.indexOf(current)+offset]}
            onClick={()=>action({kind:"move",offset,ruleId:id,version})}>{offset<0?"上移":"下移"}</button>)}
        </>}
      </fieldset>
      <div key={id} ref={fields}>
        <fieldset><legend>适用范围和条件</legend>
          <label>应用于<input required name="areas" defaultValue={(current?.ranges??c.editor.selectionRanges()).map(rangeText).join(", ")}/></label>
          <label>规则类型<select value={kind} onChange={e=>{setKind(e.currentTarget.value as Rule["kind"]);setChangedColor(true);}}>
            {Object.entries(isValidation?validation:conditional).map(([name,label])=><option key={name} value={name}>{label}</option>)}
          </select></label>
          {!isValidation&&<label>优先级<input name="priority" type="number" required min={1} defaultValue={currentPriority??rules.reduce((n,r)=>Math.max(n,"priority" in r?r.priority:0),0)+1}/></label>}
          {numeric&&<label>比较条件<select value={op} onChange={e=>setOp(e.currentTarget.value as Compare)}>
            {Object.entries(comparisons).map(([name,label])=><option key={name} value={name}>{label}</option>)}
          </select></label>}
          {(numeric||kind==="custom"||kind==="expression"||kind==="list")&&<label>{kind==="list"?"来源":numeric?pair?"最小值":"比较值":"公式"}
            <input required name="one" defaultValue={expression} placeholder={kind==="list"?"通过,待审 或 =$A$1:$A$3":""}/></label>}
          {numeric&&pair&&<label>最大值<input required name="two" defaultValue={current&&"formulas" in current?current.formulas[1]:""}/></label>}
          {kind==="list"&&<label><input type="checkbox" name="dropdown" defaultChecked={prior?.kind!=="list"||prior.dropdown}/>提供下拉箭头</label>}
          {isValidation&&<label><input type="checkbox" name="blank" defaultChecked={prior?.allowBlank??true}/>忽略空值</label>}
          {!isValidation && (kind==="colorScale"?<>
            <label>最小值颜色<input name="low" type="color" defaultValue={color(scale?.[0]?.cssClass,"#f8696b")} onChange={()=>setChangedColor(true)}/></label>
            <label>最大值颜色<input name="high" type="color" defaultValue={color(scale?.at(-1)?.cssClass,"#63be7b")} onChange={()=>setChangedColor(true)}/></label>
          </>:kind!=="iconSet"&&<label>填充颜色<input name="fill" type="color" onChange={()=>setChangedColor(true)}
            defaultValue={color(current&&"cssClass" in current?current.cssClass:priorVisual?.kind==="dataBar"?priorVisual.fillClass:undefined,"#ffeb9c")}/></label>)}
          {!isValidation && (kind==="cellIs"||kind==="expression") && <label><input name="stop" type="checkbox" defaultChecked={!!current&&"stopIfTrue" in current&&current.stopIfTrue}/>为真则停止</label>}
          {(kind==="dataBar"||kind==="iconSet")&&<label><input type="checkbox" name="show" defaultChecked={priorVisual?.showValue??true}/>显示数值</label>}
          {kind==="iconSet"&&<label><input type="checkbox" name="reverse" defaultChecked={priorVisual?.kind==="iconSet"&&priorVisual.reverse}/>反转图标顺序</label>}
        </fieldset>
        {isValidation&&<>
          <fieldset><legend>输入信息</legend>
            <label><input type="checkbox" name="input" defaultChecked={prior?.showInputMessage??true}/>选中时提示</label>
            <label>提示标题<input name="promptTitle" maxLength={32} defaultValue={prior?.promptTitle}/></label>
            <label>提示内容<input name="prompt" maxLength={255} defaultValue={prior?.prompt}/></label>
          </fieldset>
          <fieldset><legend>出错警告</legend>
            <label><input type="checkbox" name="error" defaultChecked={prior?.showErrorMessage??true}/>显示错误警告</label>
            <label>警告样式<select name="style" defaultValue={prior?.errorStyle??"stop"}><option value="stop">停止</option><option value="warning">警告</option><option value="information">信息</option></select></label>
            <label>警告标题<input name="errorTitle" maxLength={32} defaultValue={prior?.errorTitle}/></label>
            <label>警告内容<input name="message" maxLength={225} defaultValue={prior?.error}/></label>
          </fieldset>
        </>}
      </div>
    </div>
  </OfficeDialog>;
}
