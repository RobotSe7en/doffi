import {DocumentError, SourceStyleResolver} from "@doffi/core";
import type {WorkbookConditionalRule, WorkbookDataValidation, WorkbookV3NativeVisualRule, WorkbookSharedData, DocumentReadLimits, WorkbookSheet} from "@doffi/core";
import {rangeRef,xstring} from "../../xlsx-export/xml.js";
import {escapeXml,escapeXmlAttr as esc} from "../../ooxml/xml-escape.js";
import {themeSlots} from "../colors.js";
import {S,attr,child,elements,text} from "../../ooxml/xml.js";
import type {XmlNode} from "../../ooxml/xml.js";
import {serializeXml} from "../../ooxml/serialize.js";

const x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", xm="http://schemas.microsoft.com/office/excel/2006/main";
const fail=(why:string):never=>{throw new DocumentError("InvalidDocument",why);};
const attrText=(key:string,value:string)=>value?' '+key+'="'+esc(xstring(value))+'"':"";
const flag=(value:boolean)=>value?"1":"0";
const ref=(r:{ranges:readonly Parameters<typeof rangeRef>[0][]})=>r.ranges.map(range=>rangeRef(range)).join(" ");
const formula=(f:string,tag:string)=>"<"+tag+">"+escapeXml(f.slice(1))+"</"+tag+">";
function validation(rule:WorkbookDataValidation) {
    const op="operator" in rule?' operator="'+rule.operator+'"':"";
    const drop=rule.kind==="list"?' showDropDown="'+flag(!rule.dropdown)+'"':"";
    const formulas="formulas" in rule?rule.formulas:"expression" in rule?[rule.expression]:[];
    return '<dataValidation type="'+rule.kind+'" sqref="'+ref(rule)+'" errorStyle="'+rule.errorStyle+'"'+op+drop+
        ' allowBlank="'+flag(rule.allowBlank)+'" showErrorMessage="'+flag(rule.showErrorMessage)+'" showInputMessage="'+flag(rule.showInputMessage)+'"'+
        attrText("errorTitle",rule.errorTitle)+attrText("error",rule.error)+attrText("promptTitle",rule.promptTitle)+attrText("prompt",rule.prompt)+'>'+
        formulas.map((f,i)=>formula(f,"formula"+(i+1))).join("")+"</dataValidation>";
}

/** Only the direct rule children and extension list are materialized. Sheet
 * rows continue through the streaming worksheet adapter. */
export class WorkbookRuleWriter {
    private readonly resolver: SourceStyleResolver;
    constructor(readonly shared:WorkbookSharedData,css:string,limits:DocumentReadLimits,private readonly dxfs:ReadonlyMap<string,number>) {
        this.resolver=new SourceStyleResolver([css],limits);
    }
    private color(name:string) {
        const style=this.resolver.specifiedClass(name);
        const value=style["--office-scale-color"] ?? "";
        const tint=Number(style["--office-scale-tint"] ?? 0);
        const alpha=Number(style["--office-scale-native-alpha"] ?? "");
        const generic=/^var\(--office-(theme|indexed|system)-([\w]+)\)$/.exec(value);
        const id=generic?.[2] ?? "";
        const source=/^#[\da-fA-F]{6}$/.test(value)?'rgb="'+(Number.isInteger(alpha)&&style["--office-scale-native-alpha"]?alpha.toString(16).padStart(2,"0"):"FF")+value.slice(1)+'"':
            generic?.[1]==="theme" && themeSlots.includes(id)?'theme="'+themeSlots.indexOf(id)+'"':
            generic?.[1]==="indexed" && /^\d+$/.test(id)?'indexed="'+id+'"':
            generic?.[1]==="system"?'indexed="'+(id==="foreground"?64:65)+'"':fail("Missing color for the workbook rule "+name);
        return "<color "+source+(tint?' tint="'+tint+'"':"")+"/>";
    }
    private scalar(rule:WorkbookConditionalRule) {
        if (rule.kind==="colorScale") {
            const stops=rule.stops.map(s=>{
                const val="expression" in s?s.expression.slice(1):"value" in s?String(s.value):undefined;
                return '<cfvo type="'+(s.kind==="number"?"num":s.kind)+'"'+(val!==undefined?' val="'+esc(val)+'"':"")+'/>';
            });
            return '><colorScale>'+stops.join("")+rule.stops.map(s=>this.color(s.cssClass)).join("")+"</colorScale>";
        }
        const original=/^xlsx-dxf-(\d+)$/.exec(rule.cssClass??"");
        const index=original?Number(original[1]):this.dxfs.get(rule.cssClass??"");
        if (rule.cssClass && index===undefined) fail("Unknown workbook rule style.");
        return (index===undefined?"":' dxfId="'+index+'"')+(rule.kind==="cellIs"?' operator="'+rule.operator+'">'+rule.formulas.map(f=>formula(f,"formula")).join(""):">"+formula(rule.expression,"formula"));
    }
    private visual(rule:WorkbookV3NativeVisualRule) {
        const values=rule.thresholds.map(t=>{
            const val="expression" in t?t.expression.slice(1):"value" in t?String(t.value):undefined;
            return '<cfvo type="'+t.type+'" gte="'+flag(t.gte)+'"'+(val===undefined?"":' val="'+esc(val)+'"')+'/>';
        }).join("");
        return rule.kind==="dataBar"?'><dataBar minLength="'+rule.minLength+'" maxLength="'+rule.maxLength+'" showValue="'+flag(rule.showValue)+'">'+values+this.color(rule.fillClass)+"</dataBar>":
            '><iconSet iconSet="'+esc(rule.iconSet)+'" showValue="'+flag(rule.showValue)+'" percent="'+flag(rule.percent)+'" reverse="'+flag(rule.reverse)+'">'+values+"</iconSet>";
    }
    private patchVisual(node:XmlNode, rule:WorkbookV3NativeVisualRule):XmlNode {
        const target=child(node,rule.kind,node.uri);
        if (!target) return node;
        const attrs=new Map(target.attrs);
        attrs.set(" showValue",flag(rule.showValue));
        if (rule.kind==="iconSet") attrs.set(" reverse",flag(rule.reverse));
        const color=rule.kind==="dataBar" && /^v3-rule-scale-([a-f0-9]{6})$/i.exec(rule.fillClass);
        if (color) {
            const name=node.uri===x14?"fillColor":"color";
            const paint=child(target,name,node.uri);
            const next={...target,name,content:[],attrs:new Map([[" rgb","FF"+color[1]]])};
            if(paint) target.content[target.content.indexOf(paint)]=next;
            else target.content.splice(target.content.indexOf(elements(target,"cfvo",node.uri).at(-1)!)+1,0,next);
        }
        node.content[node.content.indexOf(target)]={...target,attrs};
        return node;
    }
    write(sheet:WorkbookSheet, root:XmlNode):{conditional:string;validations:string;extension?:string} {
        const visual=this.shared.visualRules?.filter(r=>r.sheetId===sheet.sheetId)??[];
        const extensions=new Map(visual.filter(r=>r.dialect==="x14").map(r=>[r.ruleId,r]));
        const wrap=(ranges:string,xml:string)=>'<conditionalFormatting xmlns="'+S+'" sqref="'+esc(ranges)+'">'+xml+'</conditionalFormatting>';
        const conditional=[...sheet.conditionalRules??[],...visual.filter(r=>r.dialect==="legacy")].map(r=>
            wrap(ref(r),'<cfRule type="'+r.kind+'" priority="'+r.priority+'" stopIfTrue="'+flag(r.stopIfTrue)+'"'+
                ("dialect" in r?this.visual(r):this.scalar(r))+"</cfRule>"));
        // Paired x14 visual rules retain all native appearance and fallback
        // definitions. Apply only the current scope and priority to both.
        const ext=child(root,"extLst",S), links=new Map<string,string>();
        let ordinal=0;
        for (const block of elements(root,"conditionalFormatting",S)) for(const item of elements(block,"cfRule",S)) {
            if (!["dataBar","iconSet"].includes(attr(item,"type","")??"")) continue;
            const id=sheet.sheetId+"-visual-"+(++ordinal);
            const guid=text(child(child(child(item,"extLst",S),"ext",S),"id",x14)).trim().toUpperCase();
            if (!guid) continue;
            links.set(guid,id);
            const r=extensions.get(id);
            if (r) {
                const attrs=new Map(item.attrs);attrs.set(" priority",String(r.priority));
                conditional.push(wrap(ref(r),serializeXml(this.patchVisual({...item,attrs},r),undefined,S)));
            }
        }
        let changedExt=false;
        for(const container of elements(ext,"ext",S)) for(const list of elements(container,"conditionalFormattings",x14)) {
            for(const block of elements(list,"conditionalFormatting",x14)) {
                const item=child(block,"cfRule",x14);if(!item)continue;
                const guid=attr(item,"id","")?.toUpperCase();
                if (attr(item,"priority","")===undefined && (!guid || !links.has(guid))) continue;
                const id=(guid && links.get(guid)) || sheet.sheetId+"-visual-"+(ordinal+1);
                ordinal++;
                const rule=extensions.get(id);
                changedExt=true;
                if(!rule){list.content.splice(list.content.indexOf(block),1);continue;}
                this.patchVisual(item,rule);
                const sqref=child(block,"sqref",xm)!;
                sqref.content.splice(0,Infinity,ref(rule));
                if(attr(item,"priority","")!==undefined){
                    const attrs=new Map(item.attrs);attrs.set(" priority",String(rule.priority));
                    block.content[block.content.indexOf(item)]={...item,attrs};
                }
            }
            if (!elements(list,"conditionalFormatting",x14).length)ext!.content.splice(ext!.content.indexOf(container),1);
        }
        const rules=sheet.dataValidations??[];
        return {conditional:conditional.join(""),validations:rules.length?'<dataValidations xmlns="'+S+'" count="'+rules.length+'" disablePrompts="'+flag(!!sheet.disableValidationPrompts)+'">'+rules.map(validation).join("")+"</dataValidations>":"",
            ...(changedExt?{extension:elements(ext,"ext",S).length?serializeXml(ext!,undefined,S):""}:{})};
    }
}
