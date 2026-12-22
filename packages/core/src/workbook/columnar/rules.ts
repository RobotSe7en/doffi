import {z} from "zod";
import {WorkbookConditionalRuleSchema, WorkbookDataValidationSchema, WorkbookRangeSchema} from "../../contracts/workbook.js";
import type {WorkbookConditionalRule, WorkbookDataValidation, WorkbookRange} from "../../contracts/workbook.js";
import {DocumentError} from "../../errors.js";
import {createOpaqueId} from "../../identifiers.js";
import {parseFormula} from "../formula.js";
import type {KernelValue} from "../../kernel/types.js";
import {workbookV3SheetMetadata} from "./structure.js";
import type {WorkbookV3Catalog} from "./structure.js";
import type {WorkbookV3NativeVisualRule} from "./visual-rules.js";
import type {WorkbookSheetDescriptor} from "./types.js";

const color = z.string().regex(/^#[\da-f]{6}$/i);
const version = z.string().min(1).nullable();
const ruleId = z.string().min(1).max(256);
export const ruleEditSchema = z.discriminatedUnion("kind", [
    z.strictObject({kind:z.literal("conditional"),version,rule:WorkbookConditionalRuleSchema,colors:z.array(color).min(1).max(3).optional()}),
    z.strictObject({kind:z.literal("validation"),version,rule:WorkbookDataValidationSchema}),
    z.strictObject({kind:z.literal("visual"),version,ruleId,type:z.enum(["dataBar","iconSet"]),ranges:z.array(WorkbookRangeSchema).min(1),
        color:color.optional(),showValue:z.boolean(),reverse:z.boolean(),priority:z.number().int().min(1)}),
    z.strictObject({kind:z.literal("remove"),version,ruleId}),
    z.strictObject({kind:z.literal("move"),version,ruleId,offset:z.union([z.literal(-1),z.literal(1)])}),
]);
export type WorkbookRuleEdit = z.infer<typeof ruleEditSchema>;
type Rule = WorkbookConditionalRule | WorkbookDataValidation | WorkbookV3NativeVisualRule;
export function workbookRuleVersion(sheet:WorkbookSheetDescriptor,id:string):string {
    return sheet.ruleVersions?.[id] ?? id;
}
function error(message:string):never { throw new DocumentError("InvalidOperation",message); }
export function containsValidation(sheet:WorkbookSheetDescriptor,row:number,column:number) {
    const rules=(sheet.metadata as unknown as {dataValidations?:WorkbookDataValidation[]})?.dataValidations;
    return rules?.find(rule=>rule.ranges.some(r=>row>=r.from.row && row<=r.to.row && column>=r.from.column && column<=r.to.column));
}
function overlaps(a:WorkbookRange,b:WorkbookRange):boolean {
    return a.from.row<=b.to.row && b.from.row<=a.to.row && a.from.column<=b.to.column && b.from.column<=a.to.column;
}
function checkRule(rule:Rule) {
    for (const r of rule.ranges)
        if (r.from.row>r.to.row || r.from.column>r.to.column) error("规则范围无效。");
    if ("formulas" in rule) {
        const pair=rule.operator==="between"||rule.operator==="notBetween";
        if (rule.formulas.length!==(pair?2:1)) error("请填写正确数量的比较条件。");
        for(const f of rule.formulas) parseFormula(f,rule.origin);
    }
    if ("expression" in rule) parseFormula(rule.expression,rule.origin);
    if (rule.kind==="colorScale") {
        if (rule.stopIfTrue) error("色阶不支持为真则停止。");
        for (const stop of rule.stops) if (stop.kind==="formula") parseFormula(stop.expression,rule.origin);
    }
}
export function changeRule(catalog:WorkbookV3Catalog,sheetId:string,edit:WorkbookRuleEdit):WorkbookV3Catalog {
    const sheet=catalog.sheets.find(s=>s.sheetId===sheetId) ?? error("工作表不存在。");
    const metadata=workbookV3SheetMetadata(sheet);
    const conditional=metadata.conditionalRules ?? [], validation=metadata.dataValidations ?? [];
    const visual=catalog.visualRules.filter(r=>r.sheetId===sheetId);
    const ordered=[...conditional,...visual].sort((a,b)=>a.priority-b.priority);
    const id="rule" in edit?edit.rule.ruleId:edit.ruleId;
    const prior=validation.find(r=>r.ruleId===id) ?? ordered.find(r=>r.ruleId===id);
    if ((prior?workbookRuleVersion(sheet,id):null)!==edit.version)
        throw new DocumentError("RevisionConflict","此规则已经由其他人更新。");
    const versions={...sheet.ruleVersions};
    let themeCss=catalog.themeCss ?? "";
    const style=(hex:string,scale:boolean)=>{
        const name="v3-rule-"+(scale?"scale-":"fill-")+hex.slice(1).toUpperCase();
        if (!themeCss.includes("."+name+"{")) themeCss+="\n."+name+"{"+(scale?"--office-scale-color":"background-color")+":"+hex+"}";
        return name;
    };
    if (edit.kind==="remove" || edit.kind==="move") {
        if (!prior) error("规则不存在。");
        if (edit.kind==="move") {
            const at=ordered.findIndex(r=>r.ruleId===id), other=ordered[at+edit.offset];
            if (at<0 || !other) error("不能继续移动规则。");
            const current=ordered[at]!;
            ordered[at]={...current,priority:other.priority};
            ordered[at+edit.offset]={...other,priority:current.priority};
            versions[other.ruleId]=createOpaqueId();
        } else {
            const at=ordered.findIndex(r=>r.ruleId===id);
            if (at>=0) ordered.splice(at,1);
        }
    } else if (edit.kind==="validation") {
        checkRule(edit.rule);
        if (prior && !("allowBlank" in prior)) error("规则类型不匹配。");
        if (validation.some(r=>r.ruleId!==id && r.ranges.some(a=>edit.rule.ranges.some(b=>overlaps(a,b)))))
            error("验证区域与已有规则重叠。请编辑已有规则或清除重叠部分。");
    } else {
        if (prior && "allowBlank" in prior) error("规则类型不匹配。");
        let rule:typeof ordered[number];
        if (edit.kind==="conditional") {
            const r=edit.rule, colors=edit.colors;
            if (r.kind==="colorScale") {
                if (colors && colors.length!==r.stops.length) error("请为每个色阶端点指定颜色。");
                rule=colors ? {...r,stops:r.stops.map((s,i)=>({...s,cssClass:style(colors[i]!,true)}))}:r;
            } else rule=colors?{...r,cssClass:style(colors[0]!,false)}:r;
        } else {
            const common={ruleId:id,sheetId,ranges:edit.ranges,origin:edit.ranges[0]!.from,priority:edit.priority,
                dialect:"legacy" as const,showValue:edit.showValue,stopIfTrue:false};
            if (prior && "dialect" in prior && prior.kind === edit.type) {
                const target={ranges:edit.ranges,origin:common.origin,priority:edit.priority,showValue:edit.showValue};
                rule=prior.kind==="dataBar"
                    ? {...prior,...target,fillClass:edit.color?style(edit.color,true):prior.fillClass}
                    : {...prior,...target,reverse:edit.reverse};
            } else rule=edit.type==="dataBar"?{...common,kind:"dataBar",minLength:10,maxLength:90,
                fillClass:style(edit.color??"#0088cc",true),gradient:true,border:false,direction:"context",axisPosition:"none",
                negativeBarColorSameAsPositive:true,negativeBarBorderColorSameAsPositive:true,
                thresholds:[{type:"min",gte:true},{type:"max",gte:true}]}:
                {...common,kind:"iconSet",iconSet:"3Arrows",percent:true,reverse:edit.reverse,
                    thresholds:[0,33,67].map(value=>({type:"percent",value,gte:true}))};
        }
        checkRule(rule);
        if (ordered.some(r=>r.ruleId!==id && r.priority===rule.priority)) error("规则优先级重复。");
        const at=ordered.findIndex(r=>r.ruleId===id);
        if (at<0) ordered.push(rule); else ordered[at]=rule;
    }
    if (edit.kind==="remove") delete versions[id]; else versions[id]=createOpaqueId();
    metadata.dataValidations=validation.filter(r=>r.ruleId!==id);
    if(edit.kind==="validation") metadata.dataValidations.push(edit.rule);
    metadata.conditionalRules=ordered.filter((r):r is WorkbookConditionalRule=>!("dialect" in r));
    return {...catalog,themeCss,visualRules:[...catalog.visualRules.filter(r=>r.sheetId!==sheetId),
        ...ordered.filter((r):r is WorkbookV3NativeVisualRule=>"dialect" in r)],
        sheets:catalog.sheets.map(s=>s!==sheet?s:{...s,metadata:metadata as unknown as KernelValue,rulesChanged:true,ruleVersions:versions})};
}
