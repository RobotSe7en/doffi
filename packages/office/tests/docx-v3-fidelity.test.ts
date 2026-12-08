import { expect, it } from "vitest";
import { createWordDocument, createWordChunkPlan, createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot, openDocument } from "@doffi/core";
import { exportChunkedPackageToDocx, importDocxToChunkedPackage } from "../src/docx-chunk-codec.js";

it.each([false, true])("exports built-in lists through two reopens (numbering-free import: %s)", async imported => {
  const plan = createWordChunkPlan(openDocument(createWordDocument({ documentId: "lists" }), { kind: "document" }));
  let store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const chunk of plan.snapshots) await store.commitChunkSnapshot(chunk.chunkId, encodeChunkSnapshot(chunk), 0);
  if (imported) {
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "unlisted", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "unlisted" });
  }
  for (let pass = 0; pass < 3; pass++) {
    const s = createWordKernelSession({ store, actorId: "list-" + pass, clientOptions: { inlineFallback: true } });
    await s.open();
    const p = s.getChunk(s.loadedChunkIds[0]!)!.blocks[0]!;
    const numberingId = pass === 0 ? "doffi-bullet" : "doffi-decimal";
    await s.setListNumbering(p.nodeId, numberingId, 1);
    if (pass === 0) await s.insertText(p.nodeId, 0, "原生列表𠀀");
    await s.flush(); await s.dispose();
    const bytes = (await exportChunkedPackageToDocx(store)).bytes;
    store = new InMemoryChunkStore({ formatVersion: 2, documentId: "reopen", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
    await importDocxToChunkedPackage(bytes, store, { documentId: "reopen" });
    const reopened = createWordKernelSession({ store, actorId: "check", clientOptions: { inlineFallback: true } });
    await reopened.open();
    const block = reopened.getChunk(reopened.loadedChunkIds[0]!)!.blocks[0]!;
    const id = block.attributes["data-word-numbering"];
    expect(block.text!.replace(/\ufffc/g, "")).toBe("原生列表𠀀");
    expect(reopened.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === id)!.levels[1]!.format).toBe(pass === 0 ? "bullet" : "decimal");
    await reopened.dispose();
  }
});
