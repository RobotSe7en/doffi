import { createWordKernelSession, encodeChunkSnapshot, InMemoryChunkStore } from "../../../packages/core/src/index.js";
import { createWordDocumentSource, openDocument, createWordChunkPlan } from "../../../packages/core/src/internal.js";
const encode=(s:string)=>new TextEncoder().encode(s),decode=(b:Uint8Array)=>new TextDecoder().decode(b);
export async function dailyWord(html = '<p data-node-id="p0">ab𠀀 CD. next word</p><p data-node-id="p1">second</p><p data-node-id="p2">cold</p>', blocksPerChunk = 1, source?: (files:Map<string,Uint8Array>)=>void) {
    const files = new Map(createWordDocumentSource({ documentId: "daily-word" }));
    files.set("content.html", encode(decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
    source?.(files);
    const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk }), store = new InMemoryChunkStore(plan.manifest);
    await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
    for (const snapshot of plan.snapshots)
        await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
    const session = createWordKernelSession({ store, actorId: "daily-word", clientOptions: { inlineFallback: true } });
    await session.open();
    return { session, store, plan };
}
