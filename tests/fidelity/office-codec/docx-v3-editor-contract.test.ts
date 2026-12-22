import * as internal from "@doffi/core/internal";
import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { InMemoryChunkStore, createWordKernelSession } from "@doffi/core";
import { openDocument } from "@doffi/core/internal";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../../../packages/office/src/docx-chunk-codec.js";
import { importDocx } from "../../../packages/office/src/docx-import.js";
import { strFromU8, unzipSync } from "fflate";

it("edits an imported comment body through the same Word v3 transaction and native export", async () => {
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "comment-edit", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} });
  await importDocxToChunkedPackage(new Uint8Array(readFileSync(new URL("../../../examples/docx/08-comments-revisions.docx", import.meta.url))), store, { documentId: "comment-edit" });
  const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
  await session.open();
  const comment = session.getAnnotations()[0]!;
  expect(comment).toBeDefined();
  await session.updateAnnotation(comment.annotationId, { body: "更新的原生批注𠀀", status: "resolved" });
  const output = await exportChunkedPackageToDocx(store);
  const xml = strFromU8(unzipSync(output.bytes)["word/comments.xml"]!);
  expect(xml).toContain("更新的原生批注𠀀");
  const model = openDocument(importDocx(output.bytes, { documentId: "comment-reopen" }), { kind: "document" });
  expect(model.snapshot().annotations[0]!.status).toBe("resolved");
  await session.undo();
  const restored = strFromU8(unzipSync((await exportChunkedPackageToDocx(store)).bytes)["word/comments.xml"]!);
  expect(restored).not.toContain("更新的原生批注𠀀");
  await session.dispose();
});

it("keeps paragraph marks directly owned by paragraphs when a whole imported paragraph is formatted and linked", async () => {
  const core = await import("@doffi/core"), initial = internal.createWordChunkPlan(internal.openDocument(internal.createWordDocumentSource({ documentId: "mark-seed" }), { kind: "document" })), seed = new core.InMemoryChunkStore(initial.manifest);
  await seed.writeStyles(initial.styles.tokens, initial.styles.themeCss); for (const snapshot of initial.snapshots) await seed.commitChunkSnapshot(snapshot.chunkId, core.encodeChunkSnapshot(snapshot), 0);
  const first = core.createWordKernelSession({ store: seed, actorId: "seed", clientOptions: { inlineFallback: true } }); await first.open(); await first.insertText("paragraph-1", 0, "Paragraph link𠀀"); await first.flush();
  const native = await exportChunkedPackageToDocx(seed); await first.dispose();
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "mark-edit", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }); await importDocxToChunkedPackage(native.bytes, store, { documentId: "mark-edit" });
  const session = createWordKernelSession({ store, actorId: "human", clientOptions: { inlineFallback: true } }); await session.open();
  try {
    const node = session.getChunk(session.loadedChunkIds[0]!)!.blocks.find(block => block.text?.includes("Paragraph link"))!;
    expect(node.runs?.some(run => run.embed?.kind === "paragraph-mark")).toBe(true);
    await session.formatText(node.nodeId, 0, node.text!.length, { bold: true, hyperlink: "https://example.com/paragraph" }); await session.flush();
    const output = await exportChunkedPackageToDocx(store), reopened = openDocument(importDocx(output.bytes, { documentId: "mark-reopen" }), { kind: "document" });
    expect(reopened.snapshot().metadata.word?.hyperlinks.some(link => link.target === "https://example.com/paragraph")).toBe(true);
    expect(strFromU8(unzipSync(output.bytes)["word/document.xml"]!)).toContain("<w:b");
    await session.undo(); await session.flush(); const undone = await exportChunkedPackageToDocx(store); expect(() => openDocument(importDocx(undone.bytes, { documentId: "mark-undo" }), { kind: "document" })).not.toThrow();
    await session.redo(); await session.flush(); const redone = await exportChunkedPackageToDocx(store); expect(() => openDocument(importDocx(redone.bytes, { documentId: "mark-redo" }), { kind: "document" })).not.toThrow();
  } finally { await session.dispose(); }
});
