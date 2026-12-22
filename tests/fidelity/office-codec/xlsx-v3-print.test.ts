import {readFileSync} from "node:fs";
import {expect,it} from "vitest";
import {createWorkbookKernelSession,InMemoryWorkbookChunkStore,workbookV3SheetMetadata,defaultWorkbookPrint} from "@doffi/core";
import {importXlsxToChunkedPackage,exportChunkedPackageToXlsx} from "../../../packages/office/src/xlsx/chunk-codec/codec.js";
import {unzipSync,strFromU8} from "fflate";
async function open(bytes:Uint8Array) {
    const store=new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook-v3"});
    const session=createWorkbookKernelSession({store,actorId:"print",clientOptions:{inlineFallback:true}});
    await session.open();
    const sheet=()=>session.getStyles().workbook.sheets[0]!;
    const settings=()=>workbookV3SheetMetadata(sheet()).print!;
    const save=async()=>{await session.flush();return (await exportChunkedPackageToXlsx(store)).bytes;};
    return {session,sheet,settings,save};
}
const example=(name:string)=>new Uint8Array(readFileSync(new URL("../../../examples/xlsx/"+name+".xlsx",import.meta.url)));
it.each(["11-print-layout","01-values-text"])("persists print layout, names and manual breaks without consuming cell history on %s",async name=>{
    const {sheet,session,settings,save}=await open(example(name)),original=settings();
    const id=sheet().sheetId,print={...original,paper:{widthPt:612,heightPt:792},orientation:"landscape" as const,gridLines:true,headings:true,
        areas:[{from:{row:1,column:1},to:{row:15,column:6}}],repeatRows:{from:0,to:1},repeatColumns:{from:0,to:0},
        rowBreaks:[{before:8,from:0,to:16383}],columnBreaks:[{before:3,from:0,to:1048575}],
        marginsPt:{left:36,right:36,top:36,bottom:36,header:18,footer:18},scale:{kind:"fit" as const,width:2,height:1}};
    await session.setPrintSettings(id,print);
    expect(settings()).toEqual(print);
    await expect(session.setPrintSettings(id,print,null)).rejects.toMatchObject({code:"RevisionConflict"});
    await session.undo();expect(settings()).toEqual(original);
    await session.redo();expect(settings()).toEqual(print);
    const bytes=await save(), parts=unzipSync(bytes);
    expect(strFromU8(parts["xl/workbook.xml"]!).match(/_xlnm.Print_Area/g)).toHaveLength(1);
    const next=await open(bytes);
    expect(next.settings()).toEqual(print);
    await next.session.insertRows(id,1,2);
    const again=await open(await next.save());
    expect(again.settings()).toMatchObject({rowBreaks:[{before:10}],repeatRows:{from:0,to:3},areas:[{from:{row:3},to:{row:17}}]});
    await again.session.dispose();await next.session.dispose();await session.dispose();
});
it("rejects invalid margins and unordered repeat titles before editing",async()=>{
    const b=await open(example("01-values-text")),id=b.sheet().sheetId;
    const print=defaultWorkbookPrint();
    await expect(b.session.setPrintSettings(id,{...print,repeatRows:{from:5,to:2}})).rejects.toThrow();
    await expect(b.session.setPrintSettings(id,{...print,marginsPt:{left:350,right:350,top:5,bottom:5,header:0,footer:0}})).rejects.toThrow();
    expect(b.session.canUndo).toBe(false);
    await b.session.dispose();
});
