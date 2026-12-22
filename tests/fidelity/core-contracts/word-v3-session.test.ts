import { checkTiming } from "../../performance/shared/timing-budget.js";
import { reviewWordTableStructures } from "../../../packages/core/src/word-v3/table-review.js";
import { tinyPng } from "../shared/tiny-png.js";
import { describe, expect, it, vi } from "vitest";
import { createWordDocumentSource } from "../../../packages/core/src/word.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { encode, decodeText } from "../../../packages/core/src/document/package.js";
import { createWordChunkPlan, createWordKernelSession, assembleWordPackage } from "../../../packages/core/src/word-v3/index.js";
import { InMemoryChunkStore, InMemorySyncRelay } from "../../../packages/core/src/chunk-package/memory-store.js";
import { readWordStyles } from "../../../packages/core/src/word-v3/storage.js";
import { dailyWord } from "../shared/word-v3-parity-fixture.js";
import { decodeChunkManifest, encodeChunkSnapshot, encodeOpLogFrame } from "../../../packages/core/src/chunk-package/codec.js";
import { AssetCacheManager } from "../../../packages/core/src/chunk-package/asset-cache.js";
import * as digest from "../../../packages/core/src/document/assets.js";
import { createKernelWorkerServer } from "../../../packages/core/src/worker/kernel-worker-server.js";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";
import type { WordChunkPlan, WordKernelSession, WordNodeView } from "../../../packages/core/src/word-v3/index.js";
function plan(count = 3, capacity = 64): WordChunkPlan {
  const files = new Map(createWordDocumentSource({ documentId: "word-v3" }));
  const html = decodeText(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: count }, (_, i) => `<p data-node-id="p${i}" data-word-style="Normal" class="word-normal" style="break-before:page"><span data-node-id="r${i}">中文ABC𠀀-${i}</span></p>`).join(""));
  files.set("content.html", encode(html));
  return createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: capacity });
}
async function store(source: WordChunkPlan): Promise<InMemoryChunkStore> {
  const target = new InMemoryChunkStore(source.manifest);
  await target.writeStyles(source.styles.tokens, source.styles.themeCss);
  for (const snapshot of source.snapshots)
    await target.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock)));
  return target;
}
const paragraph = (s: WordKernelSession, id = "p0"): WordNodeView => s.getChunk("s0.c0")!.nodes.get(id)!;
class Port implements KernelMessageEndpoint {
  peer!: Port;
  readonly listeners = new Set<(event: {
    readonly data: unknown;
  }) => void>();
  transfers = 0;
  postMessage(message: unknown, transfer: readonly ArrayBuffer[] = []): void {
    this.transfers += transfer.length;
    const data = structuredClone(message, { transfer: [...transfer] });
    queueMicrotask(() => this.peer.listeners.forEach(listener => listener({ data })));
  }
  addEventListener(_type: "message", listener: (event: {
    readonly data: unknown;
  }) => void): void {
    this.listeners.add(listener);
  }
  removeEventListener(_type: "message", listener: (event: {
    readonly data: unknown;
  }) => void): void {
    this.listeners.delete(listener);
  }
}
describe("Word v3 chunk session", () => {
  it.each(["changed", "registered"])("rehydrates a chunk when a reader is %s during worker release", async kind => {
    const target = await store(plan(3, 1)), id = "s0.c1";
    const session = createWordKernelSession({ actorId: "reader", store: target, clientOptions: { inlineFallback: true } });
    const release = session.client.releaseChunk.bind(session.client);
    let owner = new Set<string>();
    const collect = () => new Set(owner);
    let unpin = kind === "changed" ? session.protectReadChunks(collect) : undefined;
    try {
      await session.open();
      await session.ensureChunksLoaded([id, "s0.c2"]);
      const read = vi.spyOn(target, "readChunk");
      vi.spyOn(session.client, "releaseChunk").mockImplementationOnce(async chunk => {
        const dropped = await release(chunk);
        expect(dropped).toBe(true);
        owner = new Set([chunk]);
        if (kind === "registered") unpin = session.protectReadChunks(collect);
        return dropped;
      });
      expect(await session.releaseReadChunks([id, "s0.c2"])).toEqual(["s0.c2"]);
      expect(read.mock.calls).toEqual([[id]]);
      expect(session.loadedChunkIds).toEqual(["s0.c0", id]);
      await session.insertText("p1", 0, "新");
      expect(session.getChunk(id)?.nodes.get("p1")?.text).toBe("新中文ABC𠀀-1");
    } finally {
      unpin?.();
      await session.dispose();
    }
  });
  it("opens 100 chunks / 2,000 page blocks without cold chunks or media", async () => {
    const target = await store(plan(2000, 20)), read = vi.spyOn(target, "readChunk"), media = vi.spyOn(target, "readRange"), session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), start = performance.now();
    await session.open();
    const elapsed = performance.now() - start;
    console.log(`word-v3 cold-open ${elapsed.toFixed(2)} ms`);
    checkTiming("Word cold open", elapsed, 150);
    expect(session.loadedChunkIds).toEqual(["s0.c0"]);
    expect(read.mock.calls.map(c => c[0])).toEqual(["s0.c0"]);
    expect(media).not.toHaveBeenCalled();
    await Promise.all([session.ensureChunksLoaded(["s0.c50"]), session.ensureChunksLoaded(["s0.c50"])]);
    expect(read.mock.calls.filter(c => c[0] === "s0.c50")).toHaveLength(1);
    await session.dispose();
  });
  it("edits UTF-16, fonts, paragraphs, outline and preserves permanent annotations", async () => {
    const target = await store(plan()), session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    const anchor = await session.createTextAnchor("p0", 2, 5), comment = await session.addAnnotation(anchor, "review");
    await session.insertText("p0", 0, "前");
    expect(session.getAnnotations()[0]!.range).toEqual({ nodeId: "p0", from: 3, to: 6 });
    await session.formatText("p0", 3, 6, { bold: true, ascii: '"Arial"', hAnsi: '"Liberation Serif"', eastAsia: '"FandolSong"', cs: '"Noto Sans"' });
    expect(paragraph(session).runs!.some(run => run.marks.eastAsia === '"FandolSong"')).toBe(true);
    const id = await session.splitParagraph("p0", 3);
    expect(paragraph(session).text).toBe("前中文");
    expect(paragraph(session, id).text).toBe("ABC𠀀-0");
    await session.mergeParagraphs("p0", id);
    expect(paragraph(session).text).toBe("前中文ABC𠀀-0");
    await session.setParagraphStyle("p0", "Heading1");
    expect(session.readOutline()[0]).toMatchObject({ nodeId: "p0", level: 1, title: "前中文ABC𠀀-0" });
    await session.setParagraphProperties("p0", { align: "center", lineHeight: 1.5, indent: 24 });
    expect(paragraph(session).properties["css:text-align"]).toBe("center");
    await session.replaceText("p0", 6, 8, "中");
    await session.resolveAnnotation(comment);
    expect(session.getAnnotations()[0]!.status).toBe("resolved");
    await session.deleteText("p0", 3, 6);
    expect(session.getAnnotations()[0]!.status).toBe("needs_reanchor");
    await session.removeAnnotation(comment);
    expect(session.getAnnotations()).toHaveLength(0);
    await session.flush();
    const files = assembleWordPackage("word-v3", session.getStyles(), session.loadedChunkIds.map(id => session.getChunk(id)!), new Map());
    expect(() => openDocument(files, { kind: "document" })).not.toThrow();
    await session.dispose();
  });
  it("supports table structure, dimensions, merge/split and 20 compensation undo/redo steps without hot hashes", async () => {
    const target = await store(plan()), session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    const sha = vi.spyOn(digest, "assetDigest"), start = performance.now();
    for (let i = 0; i < 25; i++)
      await session.insertText("p0", 0, String(i % 10));
    for (let i = 0; i < 25; i++)
      await session.undo();
    expect(paragraph(session).text).toBe("中文ABC𠀀-0");
    for (let i = 0; i < 25; i++)
      await session.redo();
    const table = await session.insertTable("p0", 2, 2);
    await session.insertTableRow(table, 1);
    await session.insertTableColumn(table, 1, 80);
    await session.setTableColumnWidths(table, [60, 80, 90]);
    let node = paragraph(session, table);
    expect(node.children).toHaveLength(3);
    await session.setTableRowHeight(node.children[0]!.nodeId, 30, "exact");
    await session.mergeTableCells(table, 0, 0, 1, 1);
    node = paragraph(session, table);
    const merged = node.children[0]!.children[0]!;
    expect(merged.attributes).toMatchObject({ colspan: "2", rowspan: "2" });
    await session.splitTableCell(merged.nodeId);
    await session.deleteTableColumn(table, 1);
    await session.deleteTableRow(table, 1);
    expect(paragraph(session, table).properties.grid).toEqual([60, 90]);
    await session.formatText("p0", 0, 2, { italic: true });
    for (let i = 0; i < 20; i++)
      await session.setParagraphProperties("p0", { lineHeight: 1 + i / 100 });
    const elapsed = performance.now() - start;
    console.log(`word-v3 edit/undo/redo ${(elapsed / 105).toFixed(3)} ms/step`);
    checkTiming("Word edit/undo/redo per step", elapsed / 105, 5);
    expect(sha).not.toHaveBeenCalled();
    sha.mockRestore();
    await session.flush();
    const files = assembleWordPackage("word-v3", session.getStyles(), session.loadedChunkIds.map(id => session.getChunk(id)!), new Map());
    expect(() => openDocument(files, { kind: "document" })).not.toThrow();
    await session.dispose();
  });
  it("uses CAS images on demand and observes the host LRU budget", async () => {
    const target = await store(plan()), revoke = vi.fn(), cache = new AssetCacheManager({ maxBytes: 128, objectUrls: { createObjectURL: () => "blob:test", revokeObjectURL: revoke } }), session = createWordKernelSession({ actorId: "human", store: target, assetCache: cache, clientOptions: { inlineFallback: true } });
    await session.open();
    const read = vi.spyOn(target, "readRange");
    const first = await session.insertImage("p0", 0, tinyPng(), "image/png"), second = await session.insertImage("p0", 1, tinyPng(1), "image/png");
    expect(read).not.toHaveBeenCalled();
    await session.loadAsset(first);
    await session.loadAsset(second);
    expect(cache.residentBytes).toBe(tinyPng(1).length);
    expect(revoke).toHaveBeenCalledOnce();
    await session.insertPageBreak("p0", 2);
    await session.insertField("p0", 3, " TOC ", "目录");
    await session.dispose();
  });
  it("merges an adjacent chunk boundary without losing text or annotation identities", async () => {
    const target = await store(plan(2, 1)), session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } });
    await session.open();
    await session.ensureChunksLoaded(["s0.c1"]);
    const anchor = await session.createTextAnchor("p1", 2, 5);
    await session.addAnnotation(anchor, "move");
    await session.mergeParagraphs("p0", "p1");
    expect((await session.readParagraph("p0")).text).toBe("中文ABC𠀀-0中文ABC𠀀-1");
    expect(session.getAnnotations()).toHaveLength(1);
    expect(session.getAnnotations()[0]!.range?.nodeId).toBe("p0");
    await session.undo();
    expect(paragraph(session).text).toBe("中文ABC𠀀-0");
    expect(session.getAnnotations()[0]!.range?.nodeId).toBe("p1");
    await session.dispose();
  });
  it("runs the Word session over transferable Worker RPC", async () => {
    const target = await store(plan()), a = new Port(), b = new Port();
    a.peer = b;
    b.peer = a;
    const server = createKernelWorkerServer(b), session = createWordKernelSession({ actorId: "worker-human", store: target, clientOptions: { createWorker: () => a } });
    await session.open();
    await session.insertText("p0", 0, "Worker");
    await session.undo();
    await session.redo();
    expect(paragraph(session).text).toContain("Worker");
    await session.flush();
    expect(a.transfers).toBeGreaterThan(0);
    expect(b.transfers).toBeGreaterThan(0);
    await session.dispose();
    server.dispose();
  });
  it("synchronizes humans and two agents across loaded/cold chunks and offline reconnects", async () => {
    const source = plan(51, 1), relay = new InMemorySyncRelay(), sa = await store(source), sb = await store(source), sc = await store(source), sd = await store(source);
    const a = createWordKernelSession({ actorId: "human-a", store: sa, allowDirectCommit: true, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), b = createWordKernelSession({ actorId: "human-b", store: sb, allowDirectCommit: true, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), agent = createWordKernelSession({ actorId: "agent-a", actorKind: "agent", agentRunId: "run-a", store: sc, allowDirectCommit: true, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), direct = createWordKernelSession({ actorId: "agent-b", actorKind: "agent", agentRunId: "run-b", collaborationMode: "direct_commit", store: sd, allowDirectCommit: true, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    for (const session of [a, b, agent, direct])
      await session.open();
    const settle = async () => {
      for (let i = 0; i < 5; i++)
        for (const s of [a, b, agent, direct])
          await s.idle();
    };
    const anchor = await a.createTextAnchor("p0", 2, 5);
    await a.addAnnotation(anchor, "keep");
    await a.insertText("p0", 0, "人");
    await agent.insertText("p0", 0, "建议");
    await agent.insertText("p50", 0, "远建议");
    await direct.insertText("p50", 0, "直写");
    await settle();
    expect(a.loadedChunkIds).toEqual(["s0.c0"]);
    await a.ensureChunksLoaded(["s0.c50"]);
    await settle();
    const hunk = a.getChunk("s0.c0")!.suggestions.find(h => h.status === "pending")!;
    await a.acceptHunk("sug:run-a", hunk.hunkId);
    await a.rejectBranch("sug:run-a");
    await a.revertAgentRun("run-b");
    await settle();
    a.disconnect();
    await a.insertText("p0", 0, "离线A");
    await b.insertText("p0", 0, "在线B");
    await a.connect();
    await settle();
    for (const session of [a, b, agent, direct])
      await session.ensureChunksLoaded(["s0.c50"]);
    await settle();
    const texts = [a, b, agent, direct].map(s => [s.getChunk("s0.c0")!.nodes.get("p0")!.text, s.getChunk("s0.c50")!.nodes.get("p50")!.text]);
    expect(texts).toEqual([texts[0], texts[0], texts[0], texts[0]]);
    expect(texts[0]![1]).toBe("中文ABC𠀀-50");
    expect(a.getAnnotations()[0]!.status).toBe("open");
    a.sendPresence({ chunkId: "s0.c0", status: "typing" });
    expect(b.getPresence()[0]!.actorId).toBe("human-a");
    await a.flush();
    const reload = createWordKernelSession({ actorId: "reload", store: sa, allowDirectCommit: true, clientOptions: { inlineFallback: true } });
    await reload.open();
    expect(reload.getChunk("s0.c0")!.nodes.get("p0")!.text).toBe(texts[0]![0]);
    await reload.dispose();
    for (const session of [a, b, agent, direct])
      await session.dispose();
  });
});
it("accepts a compound Agent paragraph split with permanent item references and survives reload", async () => {
  const source = plan(2), relay = new InMemorySyncRelay(), humanStore = await store(source), agentStore = await store(source), human = createWordKernelSession({ actorId: "h", store: humanStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), agent = createWordKernelSession({ actorId: "a", actorKind: "agent", agentRunId: "split-run", store: agentStore, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
  await human.open();
  await agent.open();
  const newId = await agent.splitParagraph("p0", 2);
  await agent.insertText(newId, 0, "建议");
  await agent.setParagraphStyle(newId, "Heading6");
  expect(agent.getStyles().word.metadata.word!.styles.some(style => style.styleId === "Heading6")).toBe(false);
  for (let i = 0; i < 3; i++) {
    await human.idle();
    await agent.idle();
  }
  const hunk = human.getChunk("s0.c0")!.suggestions.find(h => h.operation.payload.kind === "tree-create")!;
  await human.acceptHunk("sug:split-run", hunk.hunkId);
  expect(paragraph(human).text).toBe("中文");
  expect(paragraph(human, newId).text).toBe("ABC𠀀-0");
  await human.acceptBranch("sug:split-run");
  expect(human.getStyles().word.metadata.word!.styles.some(style => style.styleId === "Heading6")).toBe(true);
  expect(paragraph(human, newId).text).toBe("建议ABC𠀀-0");
  await human.flush();
  const reload = createWordKernelSession({ actorId: "r", store: humanStore, clientOptions: { inlineFallback: true } });
  await reload.open();
  expect(paragraph(reload, newId).text).toBe("建议ABC𠀀-0");
  const files = assembleWordPackage("word-v3", reload.getStyles(), reload.loadedChunkIds.map(id => reload.getChunk(id)!), new Map());
  expect(() => openDocument(files, { kind: "document" })).not.toThrow();
  await reload.dispose();
  await human.dispose();
  await agent.dispose();
});
it("keeps late remote edits and annotations when paragraphs join across chunks", async () => {
  const source = plan(2, 1), relay = new InMemorySyncRelay(), sa = await store(source), sb = await store(source), ta = relay.createTransport(), tb = relay.createTransport(), a = createWordKernelSession({ actorId: "join-a", store: sa, transport: ta, clientOptions: { inlineFallback: true } }), b = createWordKernelSession({ actorId: "join-b", store: sb, transport: tb, clientOptions: { inlineFallback: true } });
  await a.open();
  await b.open();
  await a.ensureChunksLoaded(["s0.c1"]);
  await b.ensureChunksLoaded(["s0.c1"]);
  const anchor = await b.createTextAnchor("p1", 2, 5);
  await b.addAnnotation(anchor, "late");
  await a.idle();
  b.disconnect();
  await b.insertText("p1", 0, "迟到");
  await a.mergeParagraphs("p0", "p1");
  await b.connect();
  for (let i = 0; i < 4; i++) {
    await a.idle();
    await b.idle();
  }
  expect((await a.readParagraph("p0")).text).toBe((await b.readParagraph("p0")).text);
  expect((await a.readParagraph("p0")).text).toContain("迟到");
  expect(a.getAnnotations()[0]!.range).toEqual({ nodeId: "p0", from: 13, to: 16 });
  await a.insertText("p0", 13, "追加");
  await a.formatText("p0", 8, 16, { italic: true });
  await a.flush();
  const files = assembleWordPackage("word-v3", a.getStyles(), a.loadedChunkIds.map(id => a.getChunk(id)!), new Map()), model = openDocument(files, { kind: "document" });
  expect(model.getNode("p1")).toBeUndefined();
  expect(model.getNode("p0")!.text).toContain("迟到");
  expect(model.snapshot().annotations).toHaveLength(1);
  await a.dispose();
  await b.dispose();
});

it("keeps strict fractional positions through 100 same-place paragraph and row inserts", async () => {
  const target = await store(plan(2)), session = createWordKernelSession({ actorId: "fraction", store: target, clientOptions: { inlineFallback: true } });
  await session.open();
  const positions = async () => new Map((await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!.nodes.map(node => [node.nodeId, node.position]));
  const inserted: string[] = [];
  for (let i = 0; i < 100; i++) {
    const right = session.getChunk("s0.c0")!.blocks[1]!.nodeId, before = await positions(), id = await session.splitParagraph("p0", 0), after = await positions();
    expect(after.get(id)! > before.get("p0")!).toBe(true);
    expect(after.get(id)! < before.get(right)!).toBe(true);
    expect(/^[!-~]+$/.test(after.get(id)!)).toBe(true);
    inserted.unshift(id);
    expect(session.getChunk("s0.c0")!.blocks.map(node => node.nodeId)).toEqual(["p0", ...inserted, "p1"]);
  }
  const tableId = await session.insertTable("p0", 2, 1), rows = (): WordNodeView[] => {
    const visit = (node: WordNodeView): WordNodeView[] => node.kind === "row" ? [node] : node.children.flatMap(visit);
    return visit(session.getChunk("s0.c0")!.nodes.get(tableId)!);
  }, first = rows()[0]!.nodeId, last = rows()[1]!.nodeId, added: string[] = [];
  for (let i = 0; i < 100; i++) {
    const right = rows()[1]!.nodeId, before = await positions(), id = await session.insertTableRow(tableId, 1), after = await positions();
    expect(after.get(first)! < after.get(id)! && after.get(id)! < before.get(right)!).toBe(true);
    added.unshift(id);
    expect(rows().map(row => row.nodeId)).toEqual([first, ...added, last]);
  }
  await session.dispose();
});

it("exchanges no redundant opBatch on a current stateVector and recovers persisted history after reopen", async () => {
  const { decodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js");
  const source = plan(2, 1), sa = await store(source), sb = await store(source), relay = new InMemorySyncRelay(), ta = relay.createTransport(), tb = relay.createTransport(), sendA = vi.spyOn(ta, "sendSyncFrame"), sendB = vi.spyOn(tb, "sendSyncFrame");
  const options = { clientOptions: { inlineFallback: true } }, a = createWordKernelSession({ actorId: "sync-a", store: sa, transport: ta, ...options }), b = createWordKernelSession({ actorId: "sync-b", store: sb, transport: tb, ...options });
  await a.open(); await b.open();
  const settle = async () => { for (let i = 0; i < 6; i++) { await a.idle(); await b.idle(); } };
  await a.insertText("p0", 0, "online"); await settle();
  sendA.mockClear(); sendB.mockClear();
  await a.connect(); await settle();
  expect([...sendA.mock.calls, ...sendB.mock.calls].map(call => decodeSyncFrame(call[0])).filter(frame => frame.kind === "opBatch")).toEqual([]);
  b.disconnect();
  await a.insertText("p1", 0, "persisted-cold"); await a.flush(); await a.dispose();
  const replacement = createWordKernelSession({ actorId: "sync-a-new", store: sa, transport: relay.createTransport(), ...options });
  await replacement.open();
  await b.connect();
  for (let i = 0; i < 8; i++) { await replacement.idle(); await b.idle(); }
  await b.ensureChunksLoaded(["s0.c1"]);
  expect(b.getChunk("s0.c1")!.nodes.get("p1")!.text).toContain("persisted-cold");
  await replacement.dispose(); await b.dispose();
});

it("rejects malformed images before any CAS or manifest write and avoids redundant indexed-store manifest IO", async () => {
  const target = await store(plan()), session = createWordKernelSession({ actorId: "image-validation", store: target, clientOptions: { inlineFallback: true } });
  await session.open();
  const original = await target.readManifest(), put = vi.spyOn(target, "putAsset"), write = vi.spyOn(target, "writeManifest"), read = vi.spyOn(target, "readManifest");
  await expect(session.insertImage("p0", 0, tinyPng(), "image/jpeg")).rejects.toThrow();
  await expect(session.insertImage("p0", 0, tinyPng().subarray(0, 24), "image/png")).rejects.toThrow();
  expect(put).not.toHaveBeenCalled(); expect(write).not.toHaveBeenCalled();
  expect(await target.readManifest()).toEqual(original);
  await expect(target.readRange(digest.assetDigest(tinyPng().subarray(0, 24)), 0, 1)).rejects.toThrow();
  read.mockClear();
  await session.insertImage("p0", 0, tinyPng(), "image/png");
  expect(read).not.toHaveBeenCalled(); expect(write).not.toHaveBeenCalled();
  await session.dispose();
});

it("bounds the sync resend window while retaining exact out-of-order identity intervals", async () => {
  const { WordSyncHistory } = await import("../../../packages/core/src/word-v3/sync-history.js");
  const history = new WordSyncHistory(), operation = (seq: number) => ({ opId: { actor: "actor", seq }, clock: seq, chunkId: "s0.c0", actorKind: "human" as const, branchId: "main" as const, payload: { kind: "text-insert" as const, left: null, right: null, text: "x" } });
  history.observe(operation(2)); expect(history.vector().actor).toBeUndefined();
  history.observe(operation(1)); expect(history.vector().actor).toBe(2);
  for (let seq = 3; seq <= 1200; seq++) history.observe(operation(seq));
  expect(history.missing({})).toHaveLength(1024);
  expect(history.contains(operation(1))).toBe(true);
  expect(history.needsStore({}, {})).toBe(true);
  expect(history.missing({ actor: 1200 })).toEqual([]);
  const prefixed = new WordSyncHistory(); prefixed.seed({ "word-import:human": 1200 });
  expect(prefixed.needsStore({}, {})).toBe(true);
});

async function nativeTableSession(rows: string, grid: number[], revisions: import("../../../packages/core/src/contracts/word-revision.js").WordRevision[], continuationFormats: import("../../../packages/core/src/contracts/word.js").WordMetadata["tables"][number]["continuationFormats"] = [], extraTables: import("../../../packages/core/src/contracts/word.js").WordMetadata["tables"] = [], positions: Readonly<Record<string, string>> = {}) {
  const files = new Map(createWordDocumentSource({ documentId: "table-review-v3" }));
  files.set("content.html", encode(decodeText(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, '<table data-node-id="t"><tbody data-node-id="body">' + rows + '</tbody></table>')));
  const metadata = JSON.parse(decodeText(files.get("metadata.json")!));
  metadata.word.tables = [{ nodeId: "t", grid, continuationFormats }, ...extraTables]; metadata.word.revisions = revisions;
  files.set("metadata.json", encode(JSON.stringify(metadata)));
  const source = createWordChunkPlan(openDocument(files, { kind: "document" }));
  const target = await store({ ...source, snapshots: source.snapshots.map(snapshot => {
    const base = snapshot.stateCheckpoint!;
    const tree = base.tree!.map(node => {
      const [id, parent, position, kind, deleted, actor, seq, clock] = node;
      return [id, parent, positions[id] ?? position, kind, deleted, actor, seq, clock] as const;
    });
    return { ...snapshot, stateCheckpoint: { ...base, tree } };
  }) });
  const session = createWordKernelSession({ actorId: "review", store: target, clientOptions: { inlineFallback: true } }); await session.open(); return session;
}
const tableCell = (id: string, attrs = ""): string => `<td data-node-id="${id}" ${attrs}><p data-node-id="${id}-p">${id}</p></td>`;
const tableRow = (id: string, cells: string): string => `<tr data-node-id="${id}">${cells}</tr>`;
const tableRevision = (nodeId: string, kind: "rowDelete" | "cellDelete" | "cellInsert"): import("../../../packages/core/src/contracts/word-revision.js").WordRevision => ({ nodeId, kind, sourceId: nodeId + "-source", revisionId: nodeId + "-revision" });
describe("Word v3 native structural revision review", () => {
  it("removes a table when every row or every column is deleted and undoes atomically", async () => {
    for (const kind of ["rowDelete", "cellDelete"] as const) {
      const session = await nativeTableSession(tableRow("r0", tableCell("a")) + tableRow("r1", tableCell("b")), [100], [tableRevision(kind === "rowDelete" ? "r0" : "a", kind), tableRevision(kind === "rowDelete" ? "r1" : "b", kind)]);
      try { await session.reviewRevisions("all", "accept"); expect(session.getChunk("s0.c0")!.nodes.has("t")).toBe(false); await session.undo(); expect(session.getChunk("s0.c0")!.nodes.has("t")).toBe(true); await session.redo(); expect(session.getChunk("s0.c0")!.nodes.has("t")).toBe(false); } finally { await session.dispose(); }
    }
  });
  it("moves a vertical merge into the next surviving row and reduces its rowspan", async () => {
    const session = await nativeTableSession(tableRow("r0", tableCell("a", 'rowspan="2"') + tableCell("b")) + tableRow("r1", tableCell("c")), [50, 50], [tableRevision("r0", "rowDelete")], [{ row: 1, column: 0, cellCssClass: "word-normal" }]);
    try { await session.reviewRevisions("all", "accept"); const view = session.getChunk("s0.c0")!; expect(view.nodes.has("r0")).toBe(false); expect(view.nodes.get("r1")!.children.map(n => n.nodeId)).toEqual(["a", "c"]); expect(view.nodes.get("a")!.attributes.rowspan).toBeUndefined(); expect(view.nodes.has("a-p")).toBe(true); expect((view.records.find(r => r.field === "tables")!.value as any).continuationFormats).toEqual([{ row: 0, column: 0, cellCssClass: "word-normal" }]); await session.undo(); expect(session.getChunk("s0.c0")!.nodes.get("a")!.attributes.rowspan).toBe("2"); } finally { await session.dispose(); }
  });
  it("uses colspan history to recognize full-column deletion through expanded cells", async () => {
    const session = await nativeTableSession(tableRow("r0", tableCell("a", 'colspan="2"')) + tableRow("r1", tableCell("b") + tableCell("c")), [40, 60], [{ nodeId: "a", kind: "format", property: "cell", sourceId: "a-f", before: { attributes: { colspan: null } } }, tableRevision("c", "cellDelete")]);
    try { await session.reviewRevisions(["c-revision"], "accept"); const view = session.getChunk("s0.c0")!; expect(view.nodes.get("t")!.properties.grid).toEqual([100]); expect(view.nodes.has("c")).toBe(false); expect(view.nodes.get("a")!.attributes.colspan).toBeUndefined(); } finally { await session.dispose(); }
  });
  it("recomputes native gap widths for full-column deletion and expands a trailing single-cell omission", async () => {
    const rows = tableRow("r0", tableCell("a") + tableCell("b") + tableCell("c")) + tableRow("r1", '<td data-node-id="gap-before" data-word-grid-gap="before" colspan="2" style="width:70pt"></td>' + tableCell("d"));
    const session = await nativeTableSession(rows, [30, 40, 50], [tableRevision("a", "cellDelete")]);
    try { await session.reviewRevisions("all", "accept"); const view = session.getChunk("s0.c0")!, gap = view.nodes.get("gap-before")!; expect(gap.attributes.colspan).toBeUndefined(); expect(gap.attributes.style).toContain("width:"); expect(view.nodes.get("r1")!.attributes["data-word-before-width-value"]).toBe(String(Math.round(40 * 120 / 90 * 20))); } finally { await session.dispose(); }
    const single = await nativeTableSession(tableRow("r0", tableCell("a") + tableCell("b") + '<td data-node-id="tail" data-word-grid-gap="after"></td>') + tableRow("r1", tableCell("d") + tableCell("e") + tableCell("f")), [30, 40, 50], [tableRevision("b", "cellDelete")]);
    try { await single.reviewRevisions("all", "accept"); const view = single.getChunk("s0.c0")!; expect(view.nodes.get("tail")!.attributes.colspan).toBe("2"); expect(view.nodes.get("tail")!.attributes.style).toContain("90pt"); expect(view.nodes.get("r0")!.attributes["data-word-after-width-value"]).toBe("1800"); } finally { await single.dispose(); }
  });
  it("rejects single-cell deletion intersecting a vertical merge without changing source", async () => {
    const session = await nativeTableSession(tableRow("r0", tableCell("a", 'rowspan="2"') + tableCell("b")) + tableRow("r1", tableCell("c")), [50, 50], [tableRevision("b", "cellDelete")]);
    try { await expect(session.reviewRevisions("all", "accept")).rejects.toMatchObject({ code: "UnsupportedFeature" }); expect(session.getChunk("s0.c0")!.nodes.has("b")).toBe(true); } finally { await session.dispose(); }
  });
  it("rejects grid insertion using native cell/gap history and migrates continuation formats", async () => {
    const session = await nativeTableSession(tableRow("r0", tableCell("a", 'colspan="2"') + tableCell("b")) + tableRow("r1", tableCell("c") + tableCell("inserted") + tableCell("d")), [30, 40, 50], [
      { nodeId: "t", kind: "format", property: "tableGrid", sourceId: "grid-history", revisionId: "grid-history", before: { grid: [30, 50], inheritNativeProperties: true } },
      { nodeId: "a", kind: "format", property: "cell", sourceId: "span-history", before: { attributes: { colspan: null } } }, tableRevision("inserted", "cellInsert"),
    ], [{ row: 1, column: 2, cellCssClass: "word-normal" }]);
    try { await session.reviewRevisions(["grid-history"], "reject"); const view = session.getChunk("s0.c0")!; expect(view.nodes.get("t")!.properties.grid).toEqual([30, 50]); expect(view.nodes.has("inserted")).toBe(false); expect(view.nodes.get("a")!.attributes.colspan).toBeUndefined(); const info = view.records.find(r => r.field === "tables")!.value as unknown as import("../../../packages/core/src/contracts/word.js").WordMetadata["tables"][number]; expect(info.continuationFormats?.[0]).toMatchObject({ row: 1, column: 1 }); } finally { await session.dispose(); }
  });
});
it("reviews nested table revisions only in their owning table", async () => {
  const inner = '<table data-node-id="inner"><tbody data-node-id="inner-body">' + tableRow("inner-row", tableCell("inner-cell")) + '</tbody></table>';
  const session = await nativeTableSession(tableRow("r0", tableCell("outer-cell").replace('</td>', inner + '</td>')), [100], [tableRevision("inner-row", "rowDelete")], [], [{ nodeId: "inner", grid: [50] }]);
  try { await session.reviewRevisions("all", "accept"); const view = session.getChunk("s0.c0")!; expect(view.nodes.has("t")).toBe(true); expect(view.nodes.get("t")!.properties.grid).toEqual([100]); expect(view.nodes.has("outer-cell")).toBe(true); expect(view.nodes.has("inner")).toBe(false); await session.undo(); expect(session.getChunk("s0.c0")!.nodes.has("inner")).toBe(true); } finally { await session.dispose(); }
});

it("normalizes cell width styles and keeps zero-width grids finite during column review", async () => {
  for (const grid of [[0, 0], [10, 0], [40, 60]]) {
    const revisions = [tableRevision("a", "cellDelete")];
    const session = await nativeTableSession(tableRow("r0", tableCell("a") + tableCell("b")) + tableRow("r1", tableCell("c", 'style="padding:1pt;"') + tableCell("d", 'style="padding:1pt;"')), [40, 60], [...revisions, tableRevision("c", "cellDelete")]);
    try {
      const all = [...revisions, tableRevision("c", "cellDelete")];
      const view = session.getChunk("s0.c0")!;
      // Degenerate kernel geometry is exercised below the native metadata
      // boundary, whose strict schema correctly requires positive widths.
      const nodes = new Map(view.nodes);
      nodes.set("t", { ...nodes.get("t")!, properties: { ...nodes.get("t")!.properties, grid } });
      const result = reviewWordTableStructures({ ...view, nodes }, all, all, "accept", () => "gap")[0]!;
      expect(result.nodes.find(node => node.nodeId === "b")!.attributes.style).toBe(`width:${grid[1] === 0 ? 0 : 100}pt`);
      expect(result.nodes.find(node => node.nodeId === "d")!.attributes.style).toMatch(/^padding:1pt;width:/);
      expect(result.nodes.map(node => node.attributes.style ?? "").join(" ")).not.toMatch(/NaN|Infinity|;;/);
      await session.reviewRevisions("all", "accept");
      expect(result.table.grid).toEqual([grid[1] === 0 ? 0 : 100]);
      expect(session.getChunk("s0.c0")!.nodes.get("t")!.properties.grid).toEqual([100]);
      await session.undo(); expect(session.getChunk("s0.c0")!.nodes.has("a")).toBe(true);
    } finally { await session.dispose(); }
  }
});

it("preserves custom positions and all descendants inside surviving cells during outer review", async () => {
  const inner = '<table data-node-id="inner"><tbody data-node-id="inner-body">' + tableRow("inner-row", tableCell("inner-cell")) + '</tbody></table>';
  const positions = { inner: "custom-table", "inner-body": "custom-body", "inner-row": "custom-row", "inner-cell": "custom-cell", "inner-cell-p": "custom-paragraph", "live-p": "custom-live" };
  const session = await nativeTableSession(tableRow("removed", tableCell("gone")) + tableRow("kept", tableCell("live").replace('</td>', inner + '</td>')), [100], [tableRevision("removed", "rowDelete")], [], [{ nodeId: "inner", grid: [50] }], positions);
  try {
    const before = (await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!.nodes.filter(n => n.nodeId in positions);
    const apply = vi.spyOn(session.client, "applyLocalOps");
    await session.reviewRevisions("all", "accept");
    const view = session.getChunk("s0.c0")!;
    for (const id of Object.keys(positions)) expect(view.nodes.has(id)).toBe(true);
    const after = (await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!.nodes.filter(n => n.nodeId in positions);
    expect(after).toEqual(before);
    expect(apply.mock.calls.flatMap(([ops]) => ops).filter(op => op.payload.kind === "tree-move" && op.payload.nodeId in positions)).toEqual([]);
    const files = assembleWordPackage("table-review-v3", session.getStyles(), [view], new Map());
    expect(() => openDocument(files, { kind: "document" })).not.toThrow();
    await session.undo(); expect(session.getChunk("s0.c0")!.nodes.has("gone-p")).toBe(true);
  } finally { await session.dispose(); }
});

it("reviews outer row deletion before inner cell revisions without orphan gaps and undoes the batch atomically", async () => {
  const inner = '<table data-node-id="inner"><tbody data-node-id="inner-body">' + tableRow("inner-r0", tableCell("inner-a") + tableCell("inner-b")) + tableRow("inner-r1", tableCell("inner-c") + tableCell("inner-d")) + '</tbody></table>';
  const session = await nativeTableSession(tableRow("removed", tableCell("gone").replace('</td>', inner + '</td>')) + tableRow("kept", tableCell("live")), [100], [tableRevision("removed", "rowDelete"), tableRevision("inner-b", "cellDelete")], [], [{ nodeId: "inner", grid: [25, 25] }]);
  try {
    const before = (await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!.nodes;
    await session.reviewRevisions("all", "accept");
    const projection = (await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!;
    for (const node of projection.nodes) if (node.parentId !== null) expect(projection.nodes.some(parent => parent.nodeId === node.parentId)).toBe(true);
    expect(projection.nodes.filter(node => !before.some(old => old.nodeId === node.nodeId))).toEqual([]);
    expect(session.getChunk("s0.c0")!.nodes.has("inner")).toBe(false);
    expect(session.getChunk("s0.c0")!.records.filter(record => record.field === "revisions")).toHaveLength(0);
    await session.undo();
    expect((await session.client.querySemanticSlice({ chunkIds: ["s0.c0"] })).chunks[0]!.nodes).toEqual(before);
    expect(session.getChunk("s0.c0")!.records.filter(record => record.field === "revisions")).toHaveLength(2);
    await session.redo(); expect(session.getChunk("s0.c0")!.nodes.has("inner")).toBe(false);
  } finally { await session.dispose(); }
});

it("registers built-in numbering lazily, keeps custom validation and persists definitions", async () => {
  const target = await store(plan()), s = createWordKernelSession({ actorId: "lists", store: target, clientOptions: { inlineFallback: true } });
  await s.open();
  await expect(s.setListNumbering("p0", "unknown-list")).rejects.toMatchObject({ code: "InvalidOperation" });
  await s.setListNumbering("p0", "doffi-bullet", 2);
  expect(paragraph(s).attributes["data-word-numbering"]).toBe("doffi-bullet");
  expect(s.getStyles().word.metadata.word!.numbering.find(n => n.numberingId === "doffi-bullet")!.levels).toHaveLength(9);
  await s.undo(); expect(paragraph(s).attributes["data-word-numbering"]).toBeUndefined();
  await s.redo(); await s.setListNumbering("p1", "doffi-decimal");
  await s.flush(); await s.dispose();
  const reopened = createWordKernelSession({ actorId: "lists-reopen", store: target, clientOptions: { inlineFallback: true } });
  await reopened.open();
  expect(reopened.getStyles().word.metadata.word!.numbering.filter(n => n.numberingId.startsWith("doffi-"))).toHaveLength(2);
  const model = openDocument(assembleWordPackage("word-v3", reopened.getStyles(), reopened.loadedChunkIds.map(id => reopened.getChunk(id)!), new Map()), { kind: "document" });
  expect(model.snapshot().metadata.word!.numbering.filter(n => n.numberingId.startsWith("doffi-"))).toHaveLength(2);
  await reopened.dispose();
});

it("exposes history and persists combined strike/underline/highlight through the shared projection", async () => {
  const target = await store(plan()), s = createWordKernelSession({ actorId: "marks", store: target, clientOptions: { inlineFallback: true } }); await s.open();
  expect(s.canUndo).toBe(false); expect(s.canRedo).toBe(false);
  await s.formatText("p0", 0, 2, { underline: true, strike: true, background: "#ffff00" });
  expect(s.canUndo).toBe(true);
  const { wordNodeHtml } = await import("../../../packages/core/src/word-v3/block-projection.js");
  const html = wordNodeHtml(paragraph(s));
  expect(html).toContain("text-decoration-line:underline line-through"); expect(html).toContain("background-color:#ffff00");
  await s.undo(); expect(s.canRedo).toBe(true); expect(wordNodeHtml(paragraph(s))).not.toContain("line-through");
  await s.redo(); await s.flush(); await s.dispose();
  const next = createWordKernelSession({ actorId: "reopen-marks", store: target, clientOptions: { inlineFallback: true } }); await next.open();
  expect(wordNodeHtml(paragraph(next))).toContain("background-color:#ffff00"); await next.dispose();
});

it("Wave 0 routes a cold cross-page Word command by any member without reading the rest of its branch", async () => {
  const source = await store(plan(100, 2)), clientOptions = { inlineFallback: true };
  const agent = createWordKernelSession({ store: source, clientOptions, actorId: "bot", actorKind: "agent", agentRunId: "pages" });
  await agent.open({ initialChunkIds: [] });
  await agent.replaceTextRanges([
    { target: "p0", from: 0, to: 2, text: "甲" },
    { target: "p37", from: 0, to: 2, text: "乙" },
  ]);
  await agent.insertText("p99", 0, "丙");
  const member = agent.getChunk("s0.c18")!.suggestions[0]!.hunkId;
  const other = agent.getChunk("s0.c49")!.suggestions[0]!.hunkId;
  await agent.flush();
  await agent.dispose();
  const session = createWordKernelSession({ store: source, actorId: "reviewer", clientOptions });
  await session.open({ initialChunkIds: [] });
  const read = vi.spyOn(source, "readChunk"), snapshot = vi.spyOn(session.client, "exportChunkSnapshot");
  const review = vi.spyOn(session.client, "manageSuggestionBranch"), hash = vi.spyOn(digest, "assetDigest");
  try {
    await session.acceptHunk("sug:pages", member);
    expect(review).toHaveBeenCalledTimes(1);
    expect(read.mock.calls.map(([id]) => id).sort()).toEqual(["s0.c0", "s0.c18"]);
    expect(session.getChunk("s0.c0")!.nodes.get("p0")!.text).toMatch(/^甲ABC/);
    expect(session.getChunk("s0.c18")!.nodes.get("p37")!.text).toMatch(/^乙ABC/);
    expect(session.getChunk("s0.c49")).toBeUndefined();
    read.mockClear();
    await session.rejectHunk("sug:pages", other);
    expect(read.mock.calls.map(([id]) => id)).toEqual(["s0.c49"]);
    expect(session.getChunk("s0.c49")!.nodes.get("p99")!.text).toMatch(/^中文/);
    expect(snapshot).not.toHaveBeenCalled();
    expect(hash).not.toHaveBeenCalled();
    console.log("Wave 0 Word command", { acceptedChunks: 2, rejectedChunks: 1, resident: session.loadedChunkIds.length,
      snapshots: snapshot.mock.calls.length, assetDigest: hash.mock.calls.length });
  } finally { hash.mockRestore(); await session.dispose(); }
});

it("Wave 0 projects only the requested paragraph, including split permanent runs, on one resident chunk", async () => {
  const source = await store(plan(200, 10)), read = vi.spyOn(source, "readChunk");
  const session = createWordKernelSession({ store: source, actorId: "local", clientOptions: { inlineFallback: true } });
  await session.open({ initialChunkIds: ["s0.c19"] });
  try {
    await session.insertText("p199", 1, "甲");
    const query = { targets: [{ kind: "paragraph", chunkId: "s0.c19", nodeId: "p199" }] } as const;
    const [slice] = (await session.client.querySemanticSlice(query)).chunks;
    expect(slice!.text).toBe("中甲文ABC𠀀-199");
    expect(slice!.runs.map(run => run.text).join("")).toBe(slice!.text);
    expect(slice!.properties).not.toHaveProperty("p198");
    expect(slice!.nodes.map(node => node.nodeId)).toContain("p199");
    expect(read.mock.calls.map(([id]) => id)).toEqual(["s0.c19"]);
    expect(session.loadedChunkIds).toEqual(["s0.c19"]);
  } finally { await session.dispose(); }
});

describe("incremental Word saves", () => {
  const persisted = async (target: InMemoryChunkStore) => {
    const { tokens, themeCss } = await target.readStyles();
    return readWordStyles(tokens, themeCss);
  };
  it("writes nothing for a clean session and snapshots just the edited body chunk without shared writes", async () => {
    const { session, store: target } = await dailyWord();
    try {
      await session.ensureChunksLoaded(["s0.c1", "s0.c2"]);
      const exportChunk = vi.spyOn(session.client, "exportChunkSnapshot"), commit = vi.spyOn(target, "commitChunkSnapshot");
      const styles = vi.spyOn(target, "writeStyles"), manifest = vi.spyOn(target, "writeManifest");
      const initial = session.getStyles(), outline = session.readOutline();
      await session.flush();
      expect(exportChunk).not.toHaveBeenCalled();
      expect(commit).not.toHaveBeenCalled();
      await session.insertText("p1", 1, "A");
      await session.replaceText("p1", 1, 2, "B");
      await session.flush();
      await session.flush();
      expect(exportChunk.mock.calls).toEqual([["s0.c1"]]);
      expect(commit.mock.calls.map(([id]) => id)).toEqual(["s0.c1"]);
      expect(styles).not.toHaveBeenCalled();
      expect(manifest).not.toHaveBeenCalled();
      expect(session.getStyles()).toBe(initial);
      expect(session.readOutline()).toBe(outline);
      expect((await target.readChunk("s0.c1")).opLog).toBeUndefined();
      const read = createWordKernelSession({ actorId: "read", store: target, clientOptions: { inlineFallback: true } });
      try {
        await read.open({ initialChunkIds: ["s0.c1"] });
        expect(read.getChunk("s0.c1")!.nodes.get("p1")!.text).toBe("sBecond");
      } finally { await read.dispose(); }
    } finally { await session.dispose(); }
  });

  it("persists tied tab records in document order when their chunks load in reverse", async () => {
    const { session, store: target } = await dailyWord();
    try {
      for (const i of [2, 1]) {
        const { chunkId, rootNodeId } = session.getStyles().word.chunks[i]!;
        const op = session.allocate(chunkId, { kind: "map-set", nodeId: rootNodeId, key: "record:tabs:0",
          value: { field: "tabs", index: 0, value: { paragraphNodeId: "p" + i, defaultInterval: 48, stops: [] } } });
        await target.writeChunkDelta(chunkId, encodeOpLogFrame([op]));
        await session.ensureChunksLoaded([chunkId]);
      }
      const live = session.getStyles().word.metadata.word!.tabs;
      expect(live.map(tab => tab.paragraphNodeId)).toEqual(["p1", "p2"]);
      await session.flush();
      expect((await persisted(target)).word.metadata.word!.tabs).toEqual(live);
    } finally { await session.dispose(); }
  });

  it("keeps clean definition and annotation owners while replacing another chunk's directories", async () => {
    const { session, store: target } = await dailyWord();
    try {
      await session.setWordOptions({ theme: { fontSchemeName: "Office", majorLatin: "Aptos Display", minorLatin: "Aptos" } });
      await session.setParagraphStyle("p0", "Heading1");
      const note = await session.addAnnotation(await session.createTextAnchor("p0", 0, 1), "kept");
      await session.flush();
      const prior = await persisted(target), commit = vi.spyOn(target, "commitChunkSnapshot");
      const added = await session.splitParagraph("p2", 2);
      await session.setListNumbering("p2", "doffi-bullet");
      await session.flush();
      const saved = await persisted(target);
      expect(commit.mock.calls.map(([id]) => id)).toEqual(["s0.c2"]);
      expect(saved.word.metadata.word!.theme!.minorLatin).toBe("Aptos");
      expect(saved.word.metadata.word!.styles).toEqual(prior.word.metadata.word!.styles);
      expect(saved.word.metadata.word!.numbering.some(rule => rule.numberingId === "doffi-bullet")).toBe(true);
      expect(saved.word.nodeChunks).toMatchObject({ p0: "s0.c0", p1: "s0.c1", p2: "s0.c2", [added]: "s0.c2" });
      expect(saved.word.annotationChunks[note]).toBe("s0.c0");
      expect(saved.word.annotationFragments![note]).toEqual(["s0.c0"]);
      expect(decodeChunkManifest(await target.readManifest()).outline[0]!.title).toBe("ab𠀀 CD. next word");
    } finally { await session.dispose(); }
  });

  it("retires and restores inline IDs for text-only deletion and undo of objects and source runs", async () => {
    const { session, store: target } = await dailyWord('<p data-node-id="p0"><span data-node-id="inline">A</span></p>');
    try {
      await session.insertPageBreak("p0", 1);
      const id = paragraph(session).runs!.find(run => run.embed)!.embed!.source.attributes["data-node-id"]!;
      await session.flush();
      expect((await persisted(target)).word.nodeChunks[id]).toBe("s0.c0");
      await session.deleteText("p0", 1, 2);
      await session.flush();
      expect((await persisted(target)).word.nodeChunks[id]).toBeUndefined();
      await session.deleteText("p0", 0, 1);
      await session.flush();
      expect((await persisted(target)).word.nodeChunks.inline).toBeUndefined();
      await session.undo();
      await session.flush();
      expect((await persisted(target)).word.nodeChunks.inline).toBe("s0.c0");
      await session.undo();
      await session.flush();
      expect((await persisted(target)).word.nodeChunks[id]).toBe("s0.c0");
    } finally { await session.dispose(); }
  });

  it("refreshes a clean heading's full title from an edit confined to its continuation", async () => {
    const { session, store: target } = await dailyWord('<p data-node-id="p0">前</p><p data-node-id="p1">后</p>');
    try {
      await session.setParagraphStyle("p0", "Heading1");
      await session.mergeParagraphs("p0", "p1");
      await session.flush();
      expect(decodeChunkManifest(await target.readManifest()).outline[0]!.title).toBe("前后");
      const commits = vi.spyOn(target, "commitChunkSnapshot");
      await session.insertText("p0", 2, "续");
      await session.flush();
      expect(commits.mock.calls.map(([id]) => id)).toEqual(["s0.c1"]);
      expect(decodeChunkManifest(await target.readManifest()).outline[0]!.title).toBe("前后续");
      expect(session.readOutline()[0]!.title).toBe("前后续");
    } finally { await session.dispose(); }
  });

  it("commits a cold remote log on hydration without resaving unrelated resident chunks", async () => {
    const relay = new InMemorySyncRelay(), source = plan(3, 1), target = await store(source);
    const sender = createWordKernelSession({ actorId: "sender", store: await store(source), transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    const receiver = createWordKernelSession({ actorId: "receiver", store: target, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    try {
      await sender.open();
      await receiver.open();
      const commits = vi.spyOn(target, "commitChunkSnapshot");
      await sender.setParagraphStyle("p2", "Heading1");
      await sender.insertText("p2", 0, "远");
      await receiver.idle();
      expect(receiver.getChunk("s0.c2")).toBeUndefined();
      expect((await target.readChunk("s0.c2")).opLog).toBeDefined();
      await receiver.flush();
      expect(commits.mock.calls.map(([id]) => id)).not.toContain("s0.c2");
      commits.mockClear();
      await receiver.ensureChunksLoaded(["s0.c2"]);
      await receiver.flush();
      expect(commits.mock.calls.map(([id]) => id)).toEqual(["s0.c2"]);
      expect((await target.readChunk("s0.c2")).opLog).toBeUndefined();
      expect(decodeChunkManifest(await target.readManifest()).outline[0]!.title).toBe("远中文ABC𠀀-2");
    } finally { await sender.dispose(); await receiver.dispose(); }
  });

  it("retries each failed store boundary without redoing completed writes", async () => {
    const { session, store: target } = await dailyWord();
    try {
      await session.setParagraphStyle("p0", "Heading1");
      const commit = vi.spyOn(target, "commitChunkSnapshot").mockRejectedValueOnce(new Error("snapshot"));
      const styles = vi.spyOn(target, "writeStyles").mockRejectedValueOnce(new Error("styles"));
      const manifest = vi.spyOn(target, "writeManifest").mockRejectedValueOnce(new Error("manifest"));
      for (const stage of ["snapshot", "styles", "manifest"]) await expect(session.flush()).rejects.toThrow(stage);
      await session.flush();
      await session.flush();
      expect(commit).toHaveBeenCalledTimes(2);
      expect(styles).toHaveBeenCalledTimes(2);
      expect(manifest).toHaveBeenCalledTimes(2);
      expect(decodeChunkManifest(await target.readManifest()).outline[0]!.nodeId).toBe("p0");
      expect((await persisted(target)).word.metadata.word!.styles.some(style => style.styleId === "Heading1")).toBe(true);
    } finally { await session.dispose(); }
  });
});

it("persists a direct Agent run's routing even for a text-only edit and reverts it from a cold reopen", async () => {
  const target = await store(plan(2, 1)), clientOptions = { inlineFallback: true };
  const agent = createWordKernelSession({ store: target, clientOptions, actorId: "writer", actorKind: "agent",
    agentRunId: "direct", collaborationMode: "direct_commit", allowDirectCommit: true });
  try {
    await agent.open();
    await agent.insertText("p1", 0, "改");
    await agent.flush();
  } finally { await agent.dispose(); }
  const reviewer = createWordKernelSession({ store: target, clientOptions, actorId: "reader", allowDirectCommit: true });
  try {
    await reviewer.open();
    expect(reviewer.getStyles().word.collaboration?.agentRunChunks?.direct).toEqual(["s0.c1"]);
    expect(reviewer.getChunk("s0.c1")).toBeUndefined();
    await reviewer.revertAgentRun("direct");
    expect(reviewer.getChunk("s0.c1")!.nodes.get("p1")!.text).toBe("中文ABC𠀀-1");
    await reviewer.flush();
  } finally { await reviewer.dispose(); }
});

it("hydrates imported paragraph tab stops without shared writes and persists explicit tab edits", async () => {
  const stops = [{ position: 72, alignment: "right", leader: "dot" }];
  const tabs = [{ paragraphNodeId: "p0", defaultInterval: 36, stops: [] }, { paragraphNodeId: "p1", defaultInterval: 48, stops }];
  const { session, store: target, plan } = await dailyWord('<p data-node-id="p0">甲</p><p data-node-id="p1">乙</p>', 1, files => {
    const metadata = JSON.parse(decodeText(files.get("metadata.json")!));
    metadata.word.tabs = tabs;
    files.set("metadata.json", encode(JSON.stringify(metadata)));
  });
  try {
    expect(plan.styles.word.metadata.word!.tabs).toEqual([]);
    const styles = vi.spyOn(target, "writeStyles"), manifest = vi.spyOn(target, "writeManifest");
    const commit = vi.spyOn(target, "commitChunkSnapshot");
    expect(session.getStyles().word.metadata.word!.tabs).toEqual(tabs.slice(0, 1));
    await session.flush();
    await session.ensureChunksLoaded(["s0.c1"]);
    expect(session.getStyles().word.metadata.word!.tabs).toEqual(tabs);
    await session.flush();
    expect(commit).not.toHaveBeenCalled();
    await session.insertText("p1", 1, "正文");
    await session.flush();
    expect(commit.mock.calls.map(([id]) => id)).toEqual(["s0.c1"]);
    expect(styles).not.toHaveBeenCalled();
    expect(manifest).not.toHaveBeenCalled();
    await session.setParagraphTabStops("p1", { defaultInterval: 54, stops: [] });
    await session.flush();
    expect(styles).toHaveBeenCalledOnce();
    const saved = await target.readStyles();
    expect(readWordStyles(saved.tokens, saved.themeCss).word.metadata.word!.tabs).toEqual([
      tabs[0], { paragraphNodeId: "p1", defaultInterval: 54, stops: [] },
    ]);
  } finally { await session.dispose(); }
});
