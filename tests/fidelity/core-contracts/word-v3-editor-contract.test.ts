import { expect, it, vi } from "vitest";
import { createWordDocumentSource } from "../../../packages/core/src/word/create-document.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { encode, decodeText } from "../../../packages/core/src/document/package.js";
import { createWordChunkPlan, createWordKernelSession } from "../../../packages/core/src/word/index.js";
import { InMemoryChunkStore } from "../../../packages/core/src/chunk-package/memory-store.js";
import { encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import * as digest from "../../../packages/core/src/document/assets.js";

async function setup(capacity = 1) {
  const files = new Map(createWordDocumentSource({ documentId: "editor-contract" }));
  files.set("content.html", encode(decodeText(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/,
    '<p data-node-id="p0">中文ABC</p><p data-node-id="p1">第二段</p><p data-node-id="p2">末段𠀀</p>')));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: capacity });
  const store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snap of plan.snapshots) await store.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), Math.max(snap.stateCheckpoint?.clock ?? 0, ...snap.operations.map(op => op.clock)));
  const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
  await session.open(); return { session, store };
}
it("validates a multi-chunk edit before applying and compensates it in one undo without hot digests", async () => {
  const { session } = await setup(), sha = vi.spyOn(digest, "assetDigest"), changed = vi.fn(), unsubscribe = session.subscribe(changed);
  try {
    await expect(session.replaceTextRanges([{ target: "p0", from: 0, to: 2 }, { target: "p2", from: 3, to: 4 }])).rejects.toThrow();
    expect((await session.readParagraph("p0")).text).toBe("中文ABC");
    expect(changed).not.toHaveBeenCalled();
    await session.replaceTextRanges([{ target: "p0", from: 0, to: 2, text: "首" }, { target: "p2", from: 0, to: 2, text: "尾" }]);
    expect(changed).toHaveBeenCalledOnce();
    expect(new Set(changed.mock.calls[0]![0])).toEqual(new Set(["s0.c0", "s0.c2"]));
    expect((await session.readParagraph("p0")).text).toBe("首ABC");
    expect((await session.readParagraph("p2")).text).toBe("尾𠀀");
    await session.undo();
    expect((await session.readParagraph("p0")).text).toBe("中文ABC");
    expect((await session.readParagraph("p2")).text).toBe("末段𠀀");
    expect(await session.undo()).toBe(false);
    await session.redo();
    expect((await session.readParagraph("p2")).text).toBe("尾𠀀");
    unsubscribe(); const calls = changed.mock.calls.length;
    await session.insertText("p0", 0, "x"); expect(changed).toHaveBeenCalledTimes(calls);
    expect(sha).not.toHaveBeenCalled();
  } finally { sha.mockRestore(); await session.dispose(); }
});
it("updates a permanent annotation body/status with compensating history and persistence", async () => {
  const { session, store } = await setup();
  const anchor = await session.createTextAnchor("p0", 0, 2), id = await session.addAnnotation(anchor, "before");
  await session.updateAnnotation(id, { body: "after", status: "closed" });
  expect(session.getAnnotations()[0]).toMatchObject({ body: "after", status: "closed", anchor });
  await session.undo(); expect(session.getAnnotations()[0]).toMatchObject({ body: "before", status: "open" });
  await session.redo(); await session.flush(); await session.dispose();
  const reopened = createWordKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } });
  await reopened.open(); expect(reopened.getAnnotations()[0]).toMatchObject({ body: "after", status: "closed", anchor });
  await reopened.dispose();
});
it.each([1, 3])("joins selected paragraph chains with one atomic delete and undo (capacity %s)", async capacity => {
  const { session } = await setup(capacity);
  await session.replaceTextRanges([
    { target: "p0", from: 2, to: 5 },
    { target: "p1", from: 0, to: 3 },
    { target: "p2", from: 0, to: 2 },
  ], { joinParagraphs: true });
  expect((await session.readParagraph("p0")).text).toBe("中文𠀀");
  await session.undo();
  expect((await session.readParagraph("p0")).text).toBe("中文ABC");
  expect((await session.readParagraph("p1")).text).toBe("第二段");
  expect((await session.readParagraph("p2")).text).toBe("末段𠀀");
  expect(await session.undo()).toBe(false); await session.dispose();
});
it("validates and formats a cross-chunk selection with one undo step", async () => {
  const { session } = await setup();
  await expect(session.formatTextRanges([{ target: "p0", from: 0, to: 2 }, { target: "p2", from: 3, to: 4 }], { bold: true })).rejects.toThrow();
  expect((await session.readParagraph("p0")).runs!.some(run => run.marks.bold === true)).toBe(false);
  await session.formatTextRanges([{ target: "p0", from: 0, to: 2 }, { target: "p2", from: 0, to: 2 }], { bold: true, eastAsia: "宋体" });
  for (const id of ["p0", "p2"]) expect((await session.readParagraph(id)).runs!.some(run => run.marks.bold === true && run.marks.eastAsia === "宋体")).toBe(true);
  await session.undo();
  for (const id of ["p0", "p2"]) expect((await session.readParagraph(id)).runs!.some(run => run.marks.bold === true)).toBe(false);
  expect(await session.undo()).toBe(false); await session.dispose();
});
