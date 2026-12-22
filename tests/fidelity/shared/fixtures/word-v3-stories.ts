import { InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";

/** Deliberately interleave non-body descriptors between two section chunks. */
export async function wordV3StoryStore(): Promise<InMemoryChunkStore> {
  const enc = new TextEncoder(), dec = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "story-selection" }));
  const metadata = JSON.parse(dec.decode(files.get("metadata.json")!));
  metadata.sections[0].headers = { default: "header" }; metadata.sections[0].footers = { default: "footer" };
  metadata.sections.push({ ...metadata.sections[0], sectionId: "section-2", rootNodeId: "section-root-2" });
  metadata.word.stories.push({ storyId: "header", kind: "header", rootNodeId: "header-root" }, { storyId: "footer", kind: "footer", rootNodeId: "footer-root" });
  files.set("metadata.json", enc.encode(JSON.stringify(metadata)));
  files.set("content.html", enc.encode(dec.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<p data-node-id="body-1">第一节𠀀</p>').replace('</section>', '</section><section data-node-id="section-root-2"><p data-node-id="body-2">第二节</p></section>').replace('</article>', '<div data-node-id="header-root" data-office-story="header"><p data-node-id="header-p">页眉保留</p></div><div data-node-id="footer-root" data-office-story="footer"><p data-node-id="footer-p">页脚保留</p></div></article>')));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 });
  const chunks = [...plan.styles.word.chunks].sort((a, b) => (a.chunkId === "s0.c0" ? -1 : a.chunkId === "s1.c0" ? 1 : 0) - (b.chunkId === "s0.c0" ? -1 : b.chunkId === "s1.c0" ? 1 : 0));
  const store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles({ ...plan.styles.tokens, word: { format: "doffi-word-chunks", version: 2, data: { ...plan.styles.word, chunks } as never } }, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock)));
  return store;
}
