import { expect,it } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { createWordKernelSession } from "../../../packages/core/src/index.js";
import { assembleWordPackage, openDocument } from "../../../packages/core/src/internal.js";

it("moves the explicit invalidated thread and live replies to a new source once and persists the new directory",async()=>{
 const {session,store}=await dailyWord();
 let root="",reply="";
 try{
   const anchor=await session.createTextAnchor("p0",0,2);
   root=await session.addAnnotation(anchor,"批注");
   reply=await session.addAnnotation(anchor,"回复",{replyTo:root});
   await session.flush();
   const target=await session.createTextAnchor("p2",0,2);
   await expect(session.reanchorAnnotation(root,target)).rejects.toThrow();
   await session.deleteText("p0",0,2);
   expect(session.getAnnotations().every(annotation=>annotation.status==="needs_reanchor")).toBe(true);
   await expect(session.reanchorAnnotation(root,anchor)).rejects.toThrow();
   await session.reanchorAnnotation(root,target);
   expect(session.getAnnotations("s0.c0")).toHaveLength(0);
   expect(session.getAnnotations("s0.c2")).toHaveLength(2);
   expect(session.getAnnotations().find(annotation=>annotation.annotationId===reply)).toMatchObject({
     anchor:target,range:{nodeId:"p2",from:0,to:2},replyTo:root,status:"open"
   });
   expect(session.loadedChunkIds).not.toContain("s0.c1");
   await session.undo();
   expect(session.getAnnotations("s0.c0")).toHaveLength(2);
   expect(session.getAnnotations("s0.c2")).toHaveLength(0);
   await session.redo();
   await session.updateAnnotation(reply,{body:"新回复"});
   await session.flush();
 }finally{await session.dispose();}
 const next=createWordKernelSession({store,actorId:"reanchor",clientOptions:{inlineFallback:true}});
 await next.open();
 try{
   expect(next.getStyles().word.annotationChunks[root]).toBe("s0.c2");
   await next.ensureChunksLoaded(["s0.c2"]);
   expect(next.getAnnotations().find(a=>a.annotationId===reply)?.body).toBe("新回复");
   await next.removeAnnotation(root);
   expect(next.getAnnotations()).toHaveLength(0);
   await next.undo();
   expect(next.getAnnotations()).toHaveLength(2);
 }finally{await next.dispose();}
});

it("keeps physical page rectangles tied to a permanent owner, including package assembly", async()=>{
 const {session}=await dailyWord();
 try{
   const surfaceId=session.getStyles().word.metadata.sections[0]!.rootNodeId;
   const region={kind:"region" as const,surfaceId,layoutKey:"word-pages",pageId:"0",nodeIds:["p0"],rect:{x:10,y:20,width:32,height:24}};
   const anchor={kind:"node-item" as const,nodeId:"p0"};
   await expect(session.addAnnotation(anchor,"区域",{region:{...region,surfaceId:"bad"}})).rejects.toThrow();
   await expect(session.addAnnotation(anchor,"区域",{region:{...region,rect:{...region.rect,width:0}}})).rejects.toThrow();
   const id=await session.addAnnotation(anchor,"区域",{region});
   await session.updateAnnotation(id,{body:"区域批注"});
   expect(session.getAnnotations()[0]).toMatchObject({region,anchor,status:"open"});
   const views=await session.ensureChunksLoaded(session.getStyles().word.chunks.map(c=>c.chunkId));
   const files=assembleWordPackage("daily-word",session.getStyles(),views,new Map());
   const model=openDocument(files,{kind:"document"});
   expect(model.snapshot().annotations[0]).toMatchObject({anchor:region,instruction:"区域批注"});
 }finally{await session.dispose();}
});
