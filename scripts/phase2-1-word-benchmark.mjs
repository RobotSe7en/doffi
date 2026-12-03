// Run after pnpm build:packages. Optional authorized source: DOFFI_STRESS_DOCX=/path/file.docx.
import { readFileSync } from "node:fs";
import { basename } from "node:path";
import { createWordDocument, openDocument, createWordKernelSession, InMemoryChunkStore } from "@doffi/core";
import { exportDocx, importDocx, importDocxToChunkedPackage, exportChunkedPackageToDocx } from "@doffi/office";
const encoder=new TextEncoder(),decoder=new TextDecoder(),path=process.env.DOFFI_STRESS_DOCX;
let bytes;
if(path)bytes=new Uint8Array(readFileSync(path));else{
 const files=new Map(createWordDocument({documentId:"phase2-1-benchmark"})),metadata=JSON.parse(decoder.decode(files.get("metadata.json")));
 metadata.word.revisions=Array.from({length:220},(_,i)=>({nodeId:`change-${i}`,sourceId:String(i),revisionId:`revision-${i}`,kind:i%2?"delete":"insert",author:"Benchmark"}));
 const paragraphs=Array.from({length:2000},(_,i)=>`<p data-node-id="p-${i}" data-word-style="Normal" class="word-normal" style="break-before:page">${i<220?`<${i%2?"del":"ins"} data-node-id="change-${i}">修订</${i%2?"del":"ins"}>`:""}<span data-node-id="r-${i}">${"正文ABC中文𠀀 ".repeat(12)}${i}</span></p>`).join("");
 files.set("content.html",encoder.encode(decoder.decode(files.get("content.html")).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/,paragraphs)));files.set("metadata.json",encoder.encode(JSON.stringify(metadata)));bytes=exportDocx(openDocument(files,{kind:"document"})).bytes;
}
const store=new InMemoryChunkStore({formatVersion:2,documentId:"phase2-1-benchmark",kind:"document",outline:[],chunkIndex:{},assetIndex:{},versionVector:{}});
let start=performance.now();const imported=await importDocxToChunkedPackage(bytes,store,{documentId:"phase2-1-benchmark",blocksPerChunk:20});const importMs=performance.now()-start;
const reads=[],mediaReads=[],read=store.readChunk.bind(store),range=store.readRange.bind(store);store.readChunk=async id=>{reads.push(id);return read(id);};store.readRange=async(...args)=>{mediaReads.push(args[0]);return range(...args);};
const session=createWordKernelSession({actorId:"benchmark-human",store,clientOptions:{inlineFallback:true}});start=performance.now();await session.open();const coldOpenMs=performance.now()-start,initialReads=[...reads],initialMediaReads=mediaReads.length,initialLoaded=session.loadedChunkIds.length;
const paragraph=[...session.getChunk(session.loadedChunkIds[0]).nodes.values()].find(node=>node.text!==undefined&&!node.attributes["data-word-native-object"]);if(!paragraph)throw new Error("No editable first-chunk paragraph.");
const samples=[];for(let i=0;i<100;i++){start=performance.now();if(i%3===0)await session.insertText(paragraph.nodeId,0,"x");else if(i%3===1)await session.formatText(paragraph.nodeId,0,1,{bold:i%2===0,eastAsia:'"FandolSong"'});else await session.setParagraphProperties(paragraph.nodeId,{align:i%2?"left":"right"});samples.push(performance.now()-start);}
const table=await session.insertTable(paragraph.nodeId,2,2);for(let i=0;i<20;i++){start=performance.now();await session.setTableColumnWidths(table,[72+i,80+i]);samples.push(performance.now()-start);}
const undo=[],redo=[];for(let i=0;i<25;i++){start=performance.now();await session.undo();undo.push(performance.now()-start);}for(let i=0;i<25;i++){start=performance.now();await session.redo();redo.push(performance.now()-start);}
const revisions=Object.keys(session.getStyles().word.revisionChunks).slice(0,220);start=performance.now();await session.reviewRevisions(revisions,"accept");const reviewMs=performance.now()-start;await session.flush();start=performance.now();const output=await exportChunkedPackageToDocx(store),exportMs=performance.now()-start;start=performance.now();const reopened=openDocument(importDocx(output.bytes,{documentId:"phase2-1-reopen"}),{kind:"document"}),reopenMs=performance.now()-start;
const average=values=>values.reduce((a,b)=>a+b,0)/values.length,result={source:path?basename(path):"synthetic-2000-page-break-blocks",runtime:process.version,platform:process.platform,architecture:process.arch,chunkCount:imported.chunkIds.length,importMs,coldOpenMs,initialLoaded,initialReads,initialMediaReads,editSteps:samples.length,editAverageMs:average(samples),undoAverageMs:average(undo),redoAverageMs:average(redo),reviewedRevisions:revisions.length,reviewMs,exportMs,reopenMs,remainingRevisions:reopened.snapshot().metadata.word.revisions.length};
result.passed=coldOpenMs<150&&initialLoaded>=1&&initialReads.every(id=>id===initialReads[0]||id.startsWith("story.hdr.")||id.startsWith("story.ftr."))&&initialMediaReads===0&&result.editAverageMs<5&&result.undoAverageMs<5&&result.redoAverageMs<5;
console.log(JSON.stringify(result,null,2));await session.dispose();if(!result.passed)process.exitCode=1;
