import { expect, it, vi } from "vitest";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { createWordKernelSession, encodeChunkSnapshot, InMemoryChunkStore, InMemorySyncRelay, readWordStyles } from "../../../packages/core/src/index.js";
import type { WordChunkPlan } from "../../../packages/core/src/internal.js";
import * as digest from "../../../packages/core/src/document/assets.js";

const html = '<p data-node-id="p0">first</p><p data-node-id="p1">anchor</p><p data-node-id="p2">body</p>';
async function clone(plan: WordChunkPlan): Promise<InMemoryChunkStore> {
  const store = new InMemoryChunkStore(plan.manifest); await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return store;
}
const storedHint = async (store: InMemoryChunkStore, id = "s0.c1"): Promise<boolean | undefined> => { const raw = await store.readStyles(); return readWordStyles(raw.tokens, raw.themeCss).word.chunks.find(chunk => chunk.chunkId === id)?.mayHaveTables; };

it("MAC-WORD-HINT paragraph typing, Enter and history keep proven negatives without style writes or asset digests", async () => {
  const { session, store } = await dailyWord(html), writes = vi.spyOn(store, "writeStyles"), hashes = vi.spyOn(digest, "assetDigest");
  try {
    expect(session.getStyles().word.chunks.map(chunk => chunk.mayHaveTables)).toEqual([false, false, false]);
    await session.insertText("p0", 0, "typed"); expect(writes).not.toHaveBeenCalled(); const tail = await session.splitParagraph("p0", 2); expect(writes).not.toHaveBeenCalled(); await session.undo(); expect(writes).not.toHaveBeenCalled(); await session.redo(); expect(writes).not.toHaveBeenCalled(); await session.insertText(tail, 0, "next");
    expect(session.getStyles().word.chunks[0]!.mayHaveTables).toBe(false); expect(writes).not.toHaveBeenCalled(); expect(hashes).not.toHaveBeenCalled();
  } finally { writes.mockRestore(); hashes.mockRestore(); await session.dispose(); }
});

it("MAC-WORD-HINT persists a newly introduced table before its op log and discovers floating formatting after reopen without flush", async () => {
  const { session, store } = await dailyWord(html), events: string[] = [], writeStyles = store.writeStyles.bind(store), writeDelta = store.writeChunkDelta.bind(store);
  store.writeStyles = async (...args) => { events.push("styles"); return writeStyles(...args); }; store.writeChunkDelta = async (...args) => { events.push("delta"); return writeDelta(...args); };
  const id = await session.insertTable("p1", 1, 1); await session.formatNode(id, { "--word-table-floating": "1", "--word-table-position-x-align": "center", "--word-table-position-v-anchor": "text" });
  expect(events.indexOf("styles")).toBeGreaterThanOrEqual(0); expect(events.indexOf("styles")).toBeLessThan(events.indexOf("delta")); expect(await storedHint(store)).toBe(true); await session.dispose();
  const next = createWordKernelSession({ store, actorId: "hint-reopen", clientOptions: { inlineFallback: true } }); await next.open();
  try { expect(next.getChunk("s0.c1")).toBeUndefined(); expect(next.getStyles().word.chunks[1]!.mayHaveTables).toBe(true); await next.ensureChunksLoaded(["s0.c1"]); expect(next.getChunk("s0.c1")!.nodes.get(id)!.attributes.style).toContain("--word-table-floating:1"); }
  finally { await next.dispose(); }
});

it("MAC-WORD-HINT restores a table after a durable negative and keeps its resurrection safe across another reopen", async () => {
  const { session, store } = await dailyWord(html), id = await session.insertTable("p1", 1, 1); await session.tableToText(id); await session.flush(); expect(await storedHint(store)).toBe(false);
  await session.undo(); expect(session.getChunk("s0.c1")!.nodes.has(id)).toBe(true); expect(await storedHint(store)).toBe(true); await session.dispose();
  const next = createWordKernelSession({ store, actorId: "hint-undo-reopen", clientOptions: { inlineFallback: true } }); await next.open(); try { expect(next.getStyles().word.chunks[1]!.mayHaveTables).toBe(true); await next.ensureChunksLoaded(["s0.c1"]); expect(next.getChunk("s0.c1")!.nodes.get(id)?.kind).toBe("table"); } finally { await next.dispose(); }
});

it("MAC-WORD-HINT cold remote table creation and resurrection promote persisted negatives without warming the receiver chunk", async () => {
  const fixture = await dailyWord(html); await fixture.session.dispose(); const sourceStore = fixture.store, receiverStore = await clone(fixture.plan), relay = new InMemorySyncRelay();
  const source = createWordKernelSession({ store: sourceStore, actorId: "hint-sender", transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), receiver = createWordKernelSession({ store: receiverStore, actorId: "hint-receiver", transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
  await source.open(); await receiver.open(); const reads = vi.spyOn(receiverStore, "readChunk"), settle = async (): Promise<void> => { for (let i = 0; i < 5; i++) { await source.idle(); await receiver.idle(); } };
  try {
    const id = await source.insertTable("p1", 1, 1); await settle(); expect(await storedHint(receiverStore)).toBe(true); expect(receiver.getChunk("s0.c1")).toBeUndefined(); expect(reads).not.toHaveBeenCalled();
    await source.tableToText(id); await settle(); await receiver.ensureChunksLoaded(["s0.c1"]); await receiver.flush(); expect(await storedHint(receiverStore)).toBe(false); await receiver.dispose();
    const cold = createWordKernelSession({ store: receiverStore, actorId: "hint-receiver-cold", transport: relay.createTransport(), clientOptions: { inlineFallback: true } }); await cold.open(); reads.mockClear();
    try { await source.undo(); for (let i = 0; i < 5; i++) { await source.idle(); await cold.idle(); } expect(await storedHint(receiverStore)).toBe(true); expect(cold.getChunk("s0.c1")).toBeUndefined(); expect(reads).not.toHaveBeenCalled(); }
    finally { await cold.dispose(); }
  } finally { reads.mockRestore(); await source.dispose(); if (receiver.loadedChunkIds.length) await receiver.dispose(); }
});
