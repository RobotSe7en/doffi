import { WorkbookPrintSchema } from "../../contracts/workbook.js";
import type { WorkbookPrint } from "../../contracts/workbook.js";
import type { KernelValue } from "../../kernel/types.js";
import { DocumentError } from "../../errors.js";
import { createOpaqueId } from "../../identifiers.js";
import { validatePrint } from "../metadata.js";
import { workbookV3SheetMetadata, workbookV3ShiftIndex, workbookV3ShiftRange } from "./structure.js";
import type { WorkbookV3Catalog, WorkbookV3AxisEdit } from "./structure.js";

export function defaultWorkbookPrint():WorkbookPrint {
    const band=()=>({left:[],center:[],right:[]});
    return {areas:[],orientation:"default",pageOrder:"downThenOver",scale:{kind:"percent",percent:100},
        horizontalCentered:false,verticalCentered:false,gridLines:false,headings:false,blackAndWhite:false,
        rowBreaks:[],columnBreaks:[],headerFooter:{differentFirst:false,differentOddEven:false,scaleWithDocument:true,
            alignWithMargins:true,oddHeader:band(),oddFooter:band()}};
}
export function changePrint(catalog:WorkbookV3Catalog, sheetId:string, print:WorkbookPrint, version:string|null):WorkbookV3Catalog {
    const sheet=catalog.sheets.find(s=>s.sheetId===sheetId);
    if (!sheet || (sheet.printVersion??null)!==version) throw new DocumentError("RevisionConflict","Page settings changed.");
    const settings=WorkbookPrintSchema.parse(print);
    validatePrint(settings,()=>{throw new DocumentError("UnsupportedFeature","Native print bands use plain text and fields.");});
    const paper=settings.paper??{widthPt:612,heightPt:792};
    const w=settings.orientation==="landscape"?Math.max(paper.widthPt,paper.heightPt):settings.orientation==="portrait"?Math.min(paper.widthPt,paper.heightPt):paper.widthPt;
    const h=paper.widthPt+paper.heightPt-w, m=settings.marginsPt??{left:54,right:54,top:54,bottom:54,header:0,footer:0};
    if (m.left+m.right>=w || m.top+m.bottom>=h || m.header>=h || m.footer>=h)
        throw new DocumentError("InvalidOperation","页边距必须小于纸张尺寸。");
    return {...catalog,sheets:catalog.sheets.map(s=>s!==sheet?s:{...s,printVersion:createOpaqueId(),
        metadata:{...workbookV3SheetMetadata(sheet),print:settings} as unknown as KernelValue})};
}
export function shiftWorkbookPrint(print:WorkbookPrint,edit:WorkbookV3AxisEdit):WorkbookPrint {
    const span=(first:number,last:number)=>{
        const range=workbookV3ShiftRange({from:{row:first,column:first},to:{row:last,column:last}},edit);
        return range && {from:range.from[edit.axis],to:range.to[edit.axis]};
    };
    const next={...print,areas:print.areas.flatMap(a=>workbookV3ShiftRange(a,edit)??[])};
    const titles=edit.axis==="row"?"repeatRows":"repeatColumns";
    const prior=print[titles];
    if(prior){const mapped=span(prior.from,prior.to); if(mapped)next[titles]=mapped;else delete next[titles];}
    for (const axis of ["row","column"] as const) {
        const breaks=axis==="row"?"rowBreaks":"columnBreaks",last=axis==="row"?16383:1048575;
        next[breaks]=print[breaks].flatMap(item=>{
            if (axis===edit.axis) {
                const before=workbookV3ShiftIndex(item.before,edit);
                return before?[{...item,before}]:[];
            }
            if (!item.from && item.to===last) return [item];
            const mapped=span(item.from,item.to);
            return mapped?[{...item,...mapped,to:Math.min(last,mapped.to)}]:[];
        });
    }
    return next;
}
