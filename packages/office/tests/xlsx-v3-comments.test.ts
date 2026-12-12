import { readFileSync } from "node:fs";
import { unzipSync,strFromU8,zipSync,strToU8 } from "fflate";
import { it,expect } from "vitest";
import { InMemoryWorkbookChunkStore,createWorkbookKernelSession,workbookCommentThreads } from "@doffi/core";
import { importXlsxToChunkedPackage,exportChunkedPackageToXlsx } from "../src/xlsx-v3/codec.js";

const fixture=(name:string)=>new Uint8Array(readFileSync(new URL("../../../examples/xlsx/"+name+".xlsx",import.meta.url)));
async function open(bytes:Uint8Array) {
    const store=new InMemoryWorkbookChunkStore();
    await importXlsxToChunkedPackage(bytes,store,{documentId:"workbook-v3"});
    const session=createWorkbookKernelSession({actorId:"human",store,clientOptions:{inlineFallback:true}});
    await session.open();
    const threads=()=>{const data=session.getStyles().workbook;return workbookCommentThreads(data.sheets[0]!,data.axisEdits);};
    const sheetId=session.getStyles().workbook.sheets[0]!.sheetId;
    const save=async(repairThreadPlaceholders=false)=>{await session.flush();return (await exportChunkedPackageToXlsx(store,{repairThreadPlaceholders})).bytes;};
    return {store,session,threads,sheetId,save};
}
const range={from:{row:5,column:4},to:{row:6,column:5}};
it("adds exactly one legacy placeholder per native top-level thread on unmodified XLSX export",async()=>{
    const book=await open(fixture("10-modern-threads"));
    const source=book.threads();
    expect(source).toHaveLength(2);
    const bytes=await book.save(true), files=unzipSync(bytes);
    const xml=(path:string)=>strFromU8(files[path]!);
    const comments=xml("xl/comments1.xml");
    expect(comments.match(/<comment ref=/g)).toHaveLength(2);
    for(const t of source){
        expect(comments).toContain("tc="+t.root.id);
        expect(comments).toContain('xr:uid="'+t.root.id+'"');
        expect(comments).toContain(t.root.text);
    }
    expect(xml("xl/drawings/vmlDrawing1.vml").match(/ObjectType="Note"/g)).toHaveLength(2);
    expect(xml("xl/worksheets/sheet1.xml")).toContain("legacyDrawing");
    expect(xml("xl/worksheets/_rels/sheet1.xml.rels")).toContain("/comments");
    expect(xml("[Content_Types].xml")).toContain("vmlDrawing");
    const next=await open(bytes);
    expect(next.threads()).toEqual(source);
    expect((await open(await next.save())).threads()).toEqual(source);
    await next.session.dispose();await book.session.dispose();
});
it("round trips a new thread alongside the original classic rich note, undo and reply edits",async()=>{
    const book=await open(fixture("09-classic-notes")),s=book.session,id=book.sheetId;
    await s.editComment(id,{kind:"add",format:"modern",text:"预算 & 费用",author:"李",range});
    const head=()=>book.threads().find(t=>t.format==="modern")!;
    const target=()=>({id:head().id,version:head().version});
    const stale=target();
    await s.editComment(id,{kind:"reply",...target(),author:"王",text:"待核实"});
    await expect(s.editComment(id,{kind:"delete",...stale})).rejects.toMatchObject({code:"RevisionConflict"});
    await s.editComment(id,{kind:"edit",...target(),replyId:head().replies[0]!.id,text:"核实完成"});
    await s.editComment(id,{kind:"resolve",...target(),resolved:true});
    await s.undo();expect(head().status).toBe("open");
    await s.redo();expect(head().status).toBe("resolved");
    const bytes=await book.save();
    expect(strFromU8(unzipSync(bytes)["xl/comments/comment1.xml"]!)).toContain("Noto Sans CJK SC");
    expect(strFromU8(unzipSync(bytes)["xl/drawings/comments.vml"]!)).toContain("margin-left:80pt;margin-top:30pt;width:150pt;height:75pt");
    const reopened=await open(bytes);
    expect(reopened.threads()).toHaveLength(2);
    expect(reopened.threads().find(t=>t.format==="modern")).toMatchObject({status:"resolved",root:{text:"预算 & 费用"},replies:[{text:"核实完成"}]});
    await reopened.session.dispose();await s.dispose();
});
it("relocates surviving ranges, marks deleted targets and requires an explicit reanchor",async()=>{
    const book=await open(fixture("10-modern-threads")),s=book.session,id=book.sheetId;
    const original=book.threads()[0]!;
    await s.deleteRows(id,1,1);
    expect(book.threads()[0]!.status).toBe("needs_reanchor");
    expect(book.threads()[1]!.range?.from.row).toBe(1);
    await s.editComment(id,{kind:"reanchor",id:original.id,version:original.version,range});
    expect(book.threads()[0]!.status).toBe("resolved");
    const next=await open(await book.save());
    expect(next.threads()[0]!.range?.from).toEqual(range.from);
    expect(next.threads()[1]!.range?.from.row).toBe(1);
    await next.session.dispose();await s.dispose();
});

it("reads Excel 16.114.1 palette suffixes on VML notes, rejecting arbitrary palette syntax",async()=>{
    const parts=unzipSync(fixture("09-classic-notes")),name="xl/drawings/comments.vml";
    const native=strFromU8(parts[name]!).replaceAll("#ffffe1","#ffffe1 [80]").replace('color="black"','color="none [81]"').replace('fillcolor=', 'strokecolor="none [81]" fillcolor=');
    parts[name]=strToU8(native);
    const book=await open(zipSync(parts));
    expect(book.threads()[0]?.root.text).toContain("预算");
    await book.session.dispose();
    parts[name]=strToU8(native.replace("[80]","[800]"));
    await expect(open(zipSync(parts))).rejects.toMatchObject({code:"UnsupportedFeature"});
});
it("keeps the host in charge of proposals and protects a thread from stale edits",async()=>{
    const book=await open(fixture("10-modern-threads")), s=book.session, item=book.threads()[1]!;
    const agent=createWorkbookKernelSession({store:book.store,actorId:"bot",actorKind:"agent",clientOptions:{inlineFallback:true}});
    await agent.open();
    await agent.editComment(book.sheetId,{kind:"reply",id:item.id,version:item.version,author:"Agent",text:"reply"});
    await s.applyRemoteOps(agent.suggestions());
    expect(book.threads()[1]!.replies).toHaveLength(0);
    await s.editComment(book.sheetId,{kind:"edit",id:item.id,version:item.version,text:"human"});
    await expect(s.acceptBranch("sug:bot")).rejects.toMatchObject({code:"RevisionConflict"});
    expect(book.threads()[1]!.root.text).toBe("human");
    await agent.dispose();await s.dispose();
});
