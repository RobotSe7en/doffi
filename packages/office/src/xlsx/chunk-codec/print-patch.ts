import type {WorkbookPrint,WorkbookPrintBand} from "@doffi/core";
import { nativePaperSize } from "../print.js";
import { columnName,address,xstring } from "../../xlsx-export/xml.js";
import { escapeXml } from "../../ooxml/xml-escape.js";
import { child,S,setXmlAttr } from "../../ooxml/xml.js";
import type { XmlNode } from "../../ooxml/xml.js";
import { serializeXml } from "../../ooxml/serialize.js";

export function builtInPrintNames(name:string,p:WorkbookPrint):readonly [string,string][] {
    const prefix="'"+name.replace(/'/g,"''")+"'!";
    const areas=p.areas.map(r=>prefix+address(r.from,true)+":"+address(r.to,true));
    const titles:string[]=[];
    if (p.repeatColumns) titles.push(prefix+"$"+columnName(p.repeatColumns.from)+":$"+columnName(p.repeatColumns.to));
    if (p.repeatRows) titles.push(prefix+"$"+(p.repeatRows.from+1)+":$"+(p.repeatRows.to+1));
    return [["_xlnm.Print_Area",areas.join(",")],["_xlnm.Print_Titles",titles.join(",")]];
}
function band(value:WorkbookPrintBand):string {
    const codes={page:"P",pages:"N",sheet:"A",file:"F",path:"Z",date:"D",time:"T"};
    return escapeXml(xstring((["left","center","right"] as const).map(side=>value[side].length ?
        "&"+side.charAt(0).toUpperCase()+value[side].map(run=>run.kind==="text"?run.text.replace(/&/g,"&&"):"&"+codes[run.field]).join(""):"").join("")));
}
export function writePrintProperties(properties:XmlNode,p:WorkbookPrint):string {
    let setup=child(properties,"pageSetUpPr",S);
    if (!setup) {
        setup={name:"pageSetUpPr",uri:S,attrs:new Map(),namespaces:properties.namespaces,part:properties.part,content:[]};
        properties.content.push(setup);
    }
    setXmlAttr(setup," fitToPage",String(Number(p.scale.kind==="fit")));
    return serializeXml(properties,undefined,S);
}
export function writePrintOptions(p:WorkbookPrint,prefix:string,replace:(name:string,text:string)=>void):void {
    const empty=(name:string,attrs:Record<string,string|number|boolean>)=>"<"+prefix+name+Object.entries(attrs).map(([k,v])=>' '+k+'="'+(typeof v==="boolean"?Number(v):v)+'"').join("")+"/>";
    replace("printOptions",empty("printOptions",{horizontalCentered:p.horizontalCentered,verticalCentered:p.verticalCentered,
        headings:p.headings,gridLines:p.gridLines,gridLinesSet:true}));
    const margins=p.marginsPt;
    replace("pageMargins",margins?empty("pageMargins",Object.fromEntries(Object.entries(margins).map(([key,n])=>[key,n/72]))):"");
    const size=p.paper && nativePaperSize(p.paper);
    replace("pageSetup",empty("pageSetup",{orientation:p.orientation,pageOrder:p.pageOrder,blackAndWhite:p.blackAndWhite,
        ...(size?{paperSize:size}:p.paper?{paperWidth:p.paper.widthPt+"pt",paperHeight:p.paper.heightPt+"pt"}:{}),
        ...(p.scale.kind==="fit"?{fitToWidth:p.scale.width,fitToHeight:p.scale.height}:{scale:p.scale.percent}),
        ...(p.firstPage?{firstPageNumber:p.firstPage,useFirstPageNumber:true}:{})}));
    const hf=p.headerFooter;
    const bands=(["oddHeader","oddFooter","evenHeader","evenFooter","firstHeader","firstFooter"] as const)
        .map(key=>hf[key]?"<"+prefix+key+">"+band(hf[key]!)+"</"+prefix+key+">":"").join("");
    replace("headerFooter",empty("headerFooter",{differentFirst:hf.differentFirst,differentOddEven:hf.differentOddEven,
        scaleWithDoc:hf.scaleWithDocument,alignWithMargins:hf.alignWithMargins}).slice(0,-2)+">"+bands+"</"+prefix+"headerFooter>");
    for (const key of ["rowBreaks","colBreaks"] as const) {
        const breaks=key==="rowBreaks"?p.rowBreaks:p.columnBreaks;
        replace(key,breaks.length?empty(key,{count:breaks.length,manualBreakCount:breaks.length}).slice(0,-2)+">"+
            breaks.map(b=>empty("brk",{id:b.before,min:b.from,max:b.to,man:true})).join("")+"</"+prefix+key+">":"");
    }
}
