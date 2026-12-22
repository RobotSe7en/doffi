import { expect, it } from "vitest";
import { InMemoryChunkStore, encodeChunkSnapshot, createWordKernelSession } from "../../../packages/core/src/index.js";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "../../../packages/core/src/internal.js";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "../../../packages/office/src/docx-chunk-codec.js";

it("keeps native run shading and highlight distinct through DOCX export and reopen", async () => {
  const files = new Map(createWordDocumentSource({ documentId: "shading-highlight" })), plan = createWordChunkPlan(openDocument(files, { kind: "document" })), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  const session = createWordKernelSession({ store, actorId: "shading-native", clientOptions: { inlineFallback: true } }); await session.open();
  try {
    await session.insertText("paragraph-1", 0, "Highlight and shading");
    await session.formatText("paragraph-1", 0, 20, { runShading: "#bbccdd", background: "#ffff00" });
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    const reopened = new InMemoryChunkStore({ formatVersion: 2, documentId: "native-shading-reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, reopened, { documentId: "native-shading-reopen" });
    const next = createWordKernelSession({ store: reopened, actorId: "read-shading", clientOptions: { inlineFallback: true } }); await next.open();
    try {
      const run = next.loadedChunkIds.flatMap(id => [...next.getChunk(id)!.nodes.values()].flatMap(node => node.runs ?? [])).find(run => run.text.includes("Highlight"))!;
      const format = { ...run.sourceMarks, ...run.marks };
      expect(String(format.runShading).toLowerCase()).toBe("#bbccdd");
      expect(String(format.background).toLowerCase()).toBe("#ffff00");
    } finally { await next.dispose(); }
  } finally { await session.dispose(); }
});
