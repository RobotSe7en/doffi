import { ident, parse, walk } from "css-tree";
import { WorkbookPrintSchema } from "../../contracts/workbook.js";
import type { WorkbookPrint, WorkbookRange, WorkbookSheet } from "../../contracts/workbook.js";
import type { KernelValue } from "../../kernel/types.js";
import { DocumentError } from "../../errors.js";
import { createOpaqueId } from "../../identifiers.js";
import { invalid } from "../../document/validation.js";
import { workbookSheetMetadata, workbookShiftIndex, workbookShiftRange } from "./structure.js";
import type { WorkbookCatalog, WorkbookAxisEdit } from "./structure.js";

export function defaultWorkbookPrint():WorkbookPrint {
    const band=()=>({left:[],center:[],right:[]});
    return {areas:[],orientation:"default",pageOrder:"downThenOver",scale:{kind:"percent",percent:100},
        horizontalCentered:false,verticalCentered:false,gridLines:false,headings:false,blackAndWhite:false,
        rowBreaks:[],columnBreaks:[],headerFooter:{differentFirst:false,differentOddEven:false,scaleWithDocument:true,
            alignWithMargins:true,oddHeader:band(),oddFooter:band()}};
}
export function changePrint(catalog:WorkbookCatalog, sheetId:string, print:WorkbookPrint, version:string|null):WorkbookCatalog {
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
        metadata:{...workbookSheetMetadata(sheet),print:settings} as unknown as KernelValue})};
}
export function shiftWorkbookPrint(print:WorkbookPrint,edit:WorkbookAxisEdit):WorkbookPrint {
    const span=(first:number,last:number)=>{
        const range=workbookShiftRange({from:{row:first,column:first},to:{row:last,column:last}},edit);
        return range && {from:range.from[edit.axis],to:range.to[edit.axis]};
    };
    const next={...print,areas:print.areas.flatMap(a=>workbookShiftRange(a,edit)??[])};
    const titles=edit.axis==="row"?"repeatRows":"repeatColumns";
    const prior=print[titles];
    if(prior){const mapped=span(prior.from,prior.to); if(mapped)next[titles]=mapped;else delete next[titles];}
    for (const axis of ["row","column"] as const) {
        const breaks=axis==="row"?"rowBreaks":"columnBreaks",last=axis==="row"?16383:1048575;
        next[breaks]=print[breaks].flatMap(item=>{
            if (axis===edit.axis) {
                const before=workbookShiftIndex(item.before,edit);
                return before?[{...item,before}]:[];
            }
            if (!item.from && item.to===last) return [item];
            const mapped=span(item.from,item.to);
            return mapped?[{...item,...mapped,to:Math.min(last,mapped.to)}]:[];
        });
    }
    return next;
}

/** Stored settings bypass changePrint. Admit them once when projecting a
 * print source, including band styles referenced by the persisted runs. */
export function validateStoredPrint(sheets: readonly WorkbookSheet[], themeCss: string): void {
  let classes: Set<string> | undefined;
  const classExists = (name: string) => {
    if (!classes) {
      classes = new Set();
      walk(parse(themeCss), node => { if (node.type === "ClassSelector") classes!.add(ident.decode(node.name)); });
    }
    if (!classes.has(name) || /[\t\n\f\r ]/.test(name)) invalid("A workbook print style is not defined.");
  };
  for (const sheet of sheets) if (sheet.print !== undefined) {
    const settings = WorkbookPrintSchema.safeParse(sheet.print);
    if (!settings.success) invalid("Invalid stored workbook print settings.");
    validatePrint(settings.data, classExists);
  }
}

function checkPrintRange(range: WorkbookRange): void {
  if (range.from.row > range.to.row || range.from.column > range.to.column) invalid("Workbook ranges must be ordered.");
}

export function validatePrint(print: WorkbookPrint, classExists: (name: string) => void): number {
  let items = print.areas.length + print.rowBreaks.length + print.columnBreaks.length + 1;
  for (const area of print.areas) checkPrintRange(area);
  for (const span of [print.repeatRows, print.repeatColumns]) if (span && span.from > span.to) invalid("Print title ranges must be ordered.");
  if (print.paper && print.marginsPt && print.orientation !== "default") {
    const width = print.orientation === "portrait" ? print.paper.widthPt : print.paper.heightPt;
    const height = print.orientation === "portrait" ? print.paper.heightPt : print.paper.widthPt;
    if (print.marginsPt.left + print.marginsPt.right >= width || print.marginsPt.top + print.marginsPt.bottom >= height
      || print.marginsPt.header >= height || print.marginsPt.footer >= height) invalid("Print margins leave no page content area.");
  }
  for (const breaks of [print.rowBreaks, print.columnBreaks]) {
    let previous = -1;
    for (const pageBreak of breaks) {
      if (pageBreak.before <= previous || pageBreak.from > pageBreak.to) invalid("Print breaks must have ordered positions and valid spans.");
      previous = pageBreak.before;
    }
  }
  for (const key of ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"] as const) {
    const band = print.headerFooter[key]; if (!band) continue;
    for (const runs of [band.left, band.center, band.right]) for (const run of runs) {
      items++; if (run.cssClass !== undefined) classExists(run.cssClass);
    }
  }
  return items;
}
