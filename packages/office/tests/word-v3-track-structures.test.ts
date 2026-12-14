import { expect, it, vi } from "vitest";
import { projectWordRevisionView, type WordChunkView, type WordRevision } from "@doffi/core";
import { exportChunkedPackageToDocx } from "@doffi/office";
import { dailyWord } from "../../core/tests/word-v3-parity-fixture.js";
import { strFromU8, unzipSync } from "../../../tests/office-parity-v3/word-zip.js";

const revisions=(view:WordChunkView)=>view.records.flatMap(r=>r.field==="revisions"?[r.value as unknown as WordRevision]:[]);
const rows=(view:WordChunkView)=>[...view.nodes.values()].filter(n=>n.tagName==="tr");
const columns=(view:WordChunkView,table:string)=>view.nodes.get(table)?.properties.grid;

it("keeps pending paragraph and row inverses, source positions, and per-revision approval independent",async()=>{
 const {session,store}=await dailyWord();
 try{
   const read=vi.spyOn(store,"readChunk");
   const source=()=>session.getChunk("s0.c0")!;
   const table=await session.insertTable("p0",2,2);
   const oldRow=rows(source())[0]!.nodeId;
   await session.setWordOptions({trackChanges:true});
   await session.setParagraphProperties("p0",{align:"right",lineHeight:"32pt"});
   await session.setParagraphProperties("p0",{indent:"12pt"});
   const row=await session.insertTableRow(table,1);
   await session.deleteTableRow(table,0);
   await session.insertText("p0",2,"新增");
   await session.deleteText("p0",0,2);
   const view=source(),pending=revisions(view);
   expect(pending.map(r=>r.kind).sort()).toEqual(["delete","format","insert","rowDelete","rowInsert"]);
   const all=projectWordRevisionView(view,"all"),original=projectWordRevisionView(view,"original");
   const simple=projectWordRevisionView(view,"simple"),final=projectWordRevisionView(view,"none");
   const visible=(v:WordChunkView)=>v.nodes.get("p0")!.runs!.map(run=>run.text).join("");
   expect(all).toBe(view);
   expect(visible(all)).toBe("ab新增𠀀 CD. next word");
   expect(visible(final)).toBe("新增𠀀 CD. next word");
   expect(visible(simple)).toBe(visible(final));
   expect(visible(original)).toBe("ab𠀀 CD. next word");
   expect(final.nodes.get("p0")!.runs![0]!.from).toBe(2);
   expect(original.nodes.get("p0")!.attributes.style).toBeUndefined();
   expect(final.nodes.get("p0")!.attributes.style).toContain("32pt");
   expect(rows(all)).toHaveLength(3);
   expect(rows(original)).toHaveLength(2);
   expect(rows(final)).toHaveLength(2);
   expect(original.nodes.has(row)).toBe(false);
   expect(final.nodes.has(oldRow)).toBe(false);
   expect(simple.nodes.get("p0")!.attributes["data-word-simple-revision"]).toBe("true");
   expect(read.mock.calls.some(([id])=>id==="s0.c2")).toBe(false);
   await session.flush();
   const xml=strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!);
   for(const token of ["w:pPrChange","w:ins","w:del","w:trPr"])expect(xml).toContain(token);
   await session.reviewRevisions([pending.find(r=>r.kind==="format")!.revisionId!],"reject");
   expect(source().nodes.get("p0")!.attributes.style).toBeUndefined();
   expect(revisions(source())).toHaveLength(4);
   await session.reviewRevisions("all","accept");
   expect(rows(source())).toHaveLength(2);
   expect(source().nodes.has(oldRow)).toBe(false);
   expect(source().nodes.get("p0")!.text).toBe(visible(final));
   expect(revisions(source())).toHaveLength(0);
   await session.undo();
   expect(rows(source())).toHaveLength(3);
   expect(revisions(source())).toHaveLength(4);
   await session.redo();
   expect(revisions(source())).toHaveLength(0);
 }finally{await session.dispose();}
});

it("tracks a complete table grid as one review group and reverses each axis without reading unrelated chunks",async()=>{
 const {session,store}=await dailyWord();
 try{
   const source=()=>session.getChunk("s0.c0")!;
   const table=await session.insertTable("p0",2,2);
   const old=columns(source(),table);
   await session.setWordOptions({trackChanges:true});
   await session.insertTableColumn(table,1);
   expect(columns(source(),table)).toHaveLength(3);
   const history=revisions(source());
   expect(history.filter(entry=>entry.kind==="cellInsert")).toHaveLength(2);
   expect(history.find(entry=>entry.property==="tableGrid")?.before?.grid).toEqual(old);
   expect(columns(projectWordRevisionView(source(),"original"),table)).toEqual(old);
   expect(session.loadedChunkIds).not.toContain("s0.c2");
   await session.flush();
   const xml=strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/document.xml"]!);
   expect(xml).toContain("w:tblGridChange");
   expect(xml).toContain("w:cellIns");
   await session.reviewRevisions([history.at(-1)!.revisionId!],"reject");
   expect(columns(source(),table)).toEqual(old);
   expect(revisions(source())).toHaveLength(0);
   await session.deleteTableColumn(table,0);
   expect(columns(source(),table)).toHaveLength(2);
   expect(columns(projectWordRevisionView(source(),"none"),table)).toHaveLength(1);
   await session.reviewRevisions("all","accept");
   expect(columns(source(),table)).toHaveLength(1);
   await session.undo();
   expect(columns(source(),table)).toEqual(old);
   await session.reviewRevisions("all","reject");
   expect(revisions(source())).toHaveLength(0);
 }finally{await session.dispose();}
});
