import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { InMemoryChunkStore, createWordKernelSession, openDocument } from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "../src/docx-chunk-codec.js";
import { importDocx } from "../src/docx-import.js";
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
