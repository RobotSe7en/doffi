import { expect, it, vi } from "vitest";
import { createWordKernelSession, InMemoryChunkStore } from "@doffi/core";
import { importDocxToChunkedPackage } from "@doffi/office";
import { completeDocxV3Fixture } from "../shared/docx-v3-complete-fixture.js";

async function reviewSource(revisions: number, blocksPerChunk: number) {
  const documentId = "revision-window";
  const store = new InMemoryChunkStore({
    formatVersion: 2,
    documentId,
    kind: "document",
    outline: [],
    chunkIndex: {},
    assetIndex: {},
    versionVector: {},
  });
  await importDocxToChunkedPackage(
    completeDocxV3Fixture({ headings: 10, pages: 200, revisions, tableRows: 2 }),
    store,
    { documentId, blocksPerChunk },
  );
  const session = createWordKernelSession({ store, actorId: "review-window", clientOptions: { inlineFallback: true } });
  await session.open();
  const index = session.getStyles().word.revisionChunks,
    owners = [...new Set(Object.values(index).flat())];
  const pending = () =>
    session.loadedChunkIds.flatMap(
      (id) => session.getChunk(id)?.records.filter((record) => record.field === "revisions") ?? [],
    );
  const reads = vi.spyOn(store, "readChunk");
  return { session, owners, index, reads, pending };
}
it("keeps already projected pending reviews through paint eviction and releases review ownership after acceptance", async () => {
  const { session, owners, reads, pending } = await reviewSource(220, 20);
  try {
    await session.ensureChunksLoaded(owners);
    const before = session.loadedChunkIds.length;
    expect(pending()).toHaveLength(220);
    await session.releaseReadChunks(owners);
    expect(session.loadedChunkIds).toHaveLength(before);
    expect(pending()).toHaveLength(220);
    await session.reviewRevisions("all", "accept");
    expect(pending()).toHaveLength(0);
    expect(await session.undo()).toBe(true);
    expect(pending()).toHaveLength(220);
    expect(await session.redo()).toBe(true);
    expect(pending()).toHaveLength(0);
    expect(reads.mock.calls.map((call) => call[0])).toEqual(owners);
  } finally {
    await session.dispose();
  }
});
it("bounds the review window and resolves one evicted change by its owner without reading any other chunk", async () => {
  const { session, owners, index, reads, pending } = await reviewSource(56, 1);
  try {
    const initial = session.loadedChunkIds;
    for (const id of owners) {
      await session.ensureChunksLoaded([id]);
      await session.releaseReadChunks([id]);
    }
    expect(session.loadedChunkIds.filter(id => owners.includes(id))).toHaveLength(32);
    expect(session.loadedChunkIds.filter(id => !owners.includes(id))).toEqual(initial);
    const [revision, ids] = Object.entries(index).find(([, chunkIds]) =>
      chunkIds.every((id) => !session.getChunk(id)),
    )!;
    reads.mockClear();
    await session.reviewRevisions([revision], "reject");
    expect(reads.mock.calls.map((call) => call[0])).toEqual(ids);
    reads.mockClear();
    await session.reviewRevisions("all", "accept");
    expect(pending()).toHaveLength(0);
    expect(reads.mock.calls.every(([id]) => owners.includes(id))).toBe(true);
  } finally {
    await session.dispose();
  }
});
