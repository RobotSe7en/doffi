import { tinyPng } from "../../../tests/tiny-png.js";
import { describe, expect, it, vi } from "vitest";
import { createWordDocument } from "../src/word.js";
import { openDocument } from "../src/document-model.js";
import { encode, decodeText } from "../src/document/package.js";
import { createWordChunkPlan, createWordKernelSession, assembleWordPackage } from "../src/word-v3/index.js";
import { InMemoryChunkStore, InMemorySyncRelay } from "../src/chunk-package/memory-store.js";
import { encodeChunkSnapshot } from "../src/chunk-package/codec.js";
import { AssetCacheManager } from "../src/chunk-package/asset-cache.js";
import * as digest from "../src/document/assets.js";
import { createKernelWorkerServer } from "../src/worker/kernel-worker-server.js";
import type { KernelMessageEndpoint } from "../src/worker/protocol.js";
import type { WordChunkPlan, WordKernelSession, WordNodeView } from "../src/word-v3/index.js";
function plan(count = 3, capacity = 64): WordChunkPlan {
  const files = new Map(createWordDocument({ documentId: "word-v3" }));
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
  it("opens 100 chunks / 2,000 page blocks without cold chunks or media", async () => {
    const target = await store(plan(2000, 20)), read = vi.spyOn(target, "readChunk"), media = vi.spyOn(target, "readRange"), session = createWordKernelSession({ actorId: "human", store: target, clientOptions: { inlineFallback: true } }), start = performance.now();
    await session.open();
    const elapsed = performance.now() - start;
    console.log(`word-v3 cold-open ${elapsed.toFixed(2)} ms`);
    expect(elapsed).toBeLessThan(150);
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
    expect(elapsed / 105).toBeLessThan(5);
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
