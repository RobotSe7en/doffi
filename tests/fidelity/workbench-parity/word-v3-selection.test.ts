import { expect, it, vi } from "vitest";
import { createWordKernelSession, InMemoryChunkStore, encodeChunkSnapshot } from "@doffi/core";
import { createWordDocumentSource, createWordChunkPlan, openDocument } from "@doffi/core/internal";
import { WordV3Selection } from "../../../packages/editor/src/editors/word/selection.js";
import { WordV3Commands } from "../../../packages/editor/src/editors/word/commands.js";
import * as digest from "../../../packages/core/dist/document/assets.js";
async function setup(count = 501) {
  const enc = new TextEncoder(), dec = new TextDecoder(), files = new Map(createWordDocumentSource({ documentId: "selection" }));
  files.set("content.html", enc.encode(dec.decode(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, Array.from({ length: count }, (_, i) => `<p data-node-id="p${i}">中文𠀀-${i}</p>`).join(""))));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snap of plan.snapshots) await store.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), 0);
  const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open(); return { session, store };
}
it("selects 501 cold logical blocks and copies precise UTF-16 without any DOM or SHA", async () => {
  const { session, store } = await setup(), reads = vi.spyOn(store, "readChunk"), sha = vi.spyOn(digest, "assetDigest"), selection = new WordV3Selection(session);
  await selection.selectAll(); expect(reads).toHaveBeenCalledTimes(1);
  expect(selection.clipboardText()).toBeUndefined();
  expect(await selection.text()).toBe(Array.from({ length: 501 }, (_, i) => `中文𠀀-${i}`).join("\n"));
  expect(selection.clipboardText()).toBe(await selection.text()); expect(sha).not.toHaveBeenCalled();
  sha.mockRestore(); await session.dispose();
});
it("keeps permanent selection endpoints while human inserts before them", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session);
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 2 }, { chunkId: "s0.c0", nodeId: "p0", offset: 4 });
  await session.insertText("p0", 0, "前"); expect(selection.range?.anchor.offset).toBe(3); expect(selection.range?.focus.offset).toBe(5); expect(await selection.text()).toBe("𠀀");
  await session.dispose();
});
it("deletes across cold blocks and paragraph boundaries in one compensating undo step", async () => {
  const { session } = await setup(3), selection = new WordV3Selection(session); await session.ensureChunksLoaded(["s0.c2"]);
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 2 }, { chunkId: "s0.c2", nodeId: "p2", offset: 4 });
  const before = await selection.text(); await selection.delete(); expect((await session.readParagraph("p0")).text).toBe("中文-2");
  expect(await session.undo()).toBe(true); expect((await session.readParagraph("p0")).text).toBe("中文𠀀-0"); expect(session.getChunk("s0.c2")!.nodes.get("p2")!.text).toBe("中文𠀀-2");
  expect(before).toBe("𠀀-0\n中文𠀀-1\n中文𠀀"); await session.dispose();
});
it("routes typography, table, revision and permanent annotation commands through the session", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session), commands = new WordV3Commands(session, selection, work => work());
  selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c0", nodeId: "p0", offset: 2 });
  await commands.format({ bold: true, eastAsia: '"宋体"', ascii: '"Arial"', hAnsi: '"Arial"', cs: '"Noto Sans"' });
  expect(session.getChunk("s0.c0")!.nodes.get("p0")!.runs!.some(r => r.marks.bold)).toBe(true);
  const anchor = await session.createTextAnchor("p0", 0, 2), id = await commands.addAnnotation(anchor, "old"); await commands.updateAnnotation(id, { body: "new", status: "resolved" });
  expect(session.getAnnotations()[0]).toMatchObject({ annotationId: id, body: "new", status: "resolved" });
  const table = await commands.insertTable("p0", 2, 2); await commands.setTableColumnWidths(table, [90, 120]); await commands.undo(); await commands.redo();
  await commands.removeAnnotation(id); expect(session.getAnnotations()).toHaveLength(0); await session.dispose();
});

it("moves a permanent endpoint out of an undone split paragraph", async () => {
  const { session } = await setup(2), selection = new WordV3Selection(session), id = await session.splitParagraph("p0", 2);
  selection.set({ chunkId: "s0.c0", nodeId: id, offset: 1 });
  await session.undo(); expect(selection.range?.focus).toMatchObject({ nodeId: "p0", offset: 3 });
  await session.redo(); expect(selection.range?.focus.nodeId).toBe(id); await session.dispose();
});

it("keeps interleaved header/footer stories out of body copy, replacement, deletion and undo", async () => {
  const { wordV3StoryStore } = await import("../shared/fixtures/word-v3-stories.js"), store = await wordV3StoryStore();
  const session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } }); await session.open();
  const selection = new WordV3Selection(session), reads = vi.spyOn(store, "readChunk");
  try {
    await selection.selectAll();
    expect(selection.clipboardText()).toBe("第一节𠀀\n第二节");
    expect(await selection.text()).toBe("第一节𠀀\n第二节");
    expect(reads.mock.calls.every(([id]) => !id.startsWith("story."))).toBe(true);
    await session.ensureChunksLoaded(session.getStyles().word.chunks.filter(d => d.sectionIndex === undefined).map(d => d.chunkId));
    const stories = () => session.getStyles().word.chunks.filter(d => d.sectionIndex === undefined).map(d => session.getChunk(d.chunkId));
    const before = stories();
    await selection.replace("替换"); expect((await session.readParagraph("body-1")).text).toBe("替换"); expect(stories()).toEqual(before);
    await session.undo(); await selection.selectAll(); await selection.delete(); expect((await session.readParagraph("body-1")).text).toBe(""); expect(stories()).toEqual(before);
    await session.undo(); expect((await session.readParagraph("body-2")).text).toBe("第二节"); expect(stories()).toEqual(before);
    await session.redo(); await session.flush();
    const reopened = createWordKernelSession({ actorId: "reopen", store, clientOptions: { inlineFallback: true } }); await reopened.open();
    try { expect((await reopened.readParagraph("header-p")).text).toBe("页眉保留"); expect((await reopened.readParagraph("footer-p")).text).toBe("页脚保留"); expect((await reopened.readParagraph("body-1")).text).toBe(""); }
    finally { await reopened.dispose(); }
  } finally { await session.dispose(); }
});

it("warms only up to four body chunks and stops an obsolete prefetch between reads", async () => {
  const { session } = await setup(10), selection = new WordV3Selection(session), ensure = vi.spyOn(session, "ensureChunksLoaded");
  try {
    await selection.selectAll(); ensure.mockClear();
    await selection.prepareClipboard(4, () => false); expect(ensure).not.toHaveBeenCalled();
    await session.ensureChunksLoaded(["s0.c3"]);
    selection.set({ chunkId: "s0.c0", nodeId: "p0", offset: 0 }, { chunkId: "s0.c3", nodeId: "p3", offset: 1 });
    ensure.mockClear(); let cancelled = false;
    ensure.mockImplementationOnce(async () => { cancelled = true; return []; });
    await selection.prepareClipboard(4, () => cancelled); expect(ensure).toHaveBeenCalledTimes(1);
    ensure.mockClear();
    ensure.mockImplementationOnce(async () => { selection.clear(); return []; });
    await selection.prepareClipboard(4, () => false); expect(ensure).toHaveBeenCalledTimes(1);
  } finally { await session.dispose(); }
});

it("refreshes paragraph order after structural edits replace a chunk view", async () => {
  const { session } = await setup(1), selection = new WordV3Selection(session), first = { chunkId: "s0.c0", nodeId: "p0", offset: 0 };
  try {
    expect(selection.compare(first, { ...first, offset: 1 })).toBeLessThan(0);
    const id = await session.splitParagraph("p0", 2), second = { ...first, nodeId: id };
    expect(selection.compare(first, second)).toBeLessThan(0);
    expect(selection.compare(second, first)).toBeGreaterThan(0);
    await session.undo(); await session.redo(); expect(selection.compare(first, second)).toBeLessThan(0);
  } finally { await session.dispose(); }
});

it("protects just the unmounted anchor and focus through batched projection eviction", async () => {
  const { session } = await setup(100), selection = new WordV3Selection(session);
  const ids = Array.from({ length: 99 }, (_, i) => "s0.c" + (i + 1));
  await session.ensureChunksLoaded(ids);
  const pinned = new Set(["s0.c10"]), collect = vi.fn(() => new Set(pinned));
  const live = vi.fn((id: string) => pinned.has(id)), off = session.protectReadChunks(collect, live);
  try {
    const point = (i: number) => ({ chunkId: "s0.c" + i, nodeId: "p" + i, offset: 2 });
    selection.set(point(98), point(3));
    const released = await session.releaseReadChunks(ids);
    expect(collect).toHaveBeenCalledTimes(1);
    expect(live.mock.calls.map(([id]) => id)).toEqual(released);
    expect(released).toHaveLength(96);
    expect(session.loadedChunkIds).toEqual(["s0.c0", "s0.c3", "s0.c10", "s0.c98"]);
    expect(selection.ordered()).toMatchObject([point(3), point(98)]);
    await session.insertText("p3", 0, "前");
    expect(selection.range?.focus.offset).toBe(3);
    selection.clear();
    expect(await session.releaseReadChunks(ids)).toEqual(["s0.c98"]);
  } finally { off(); await session.dispose(); }
});

it("restores the worker before committing to a caret claimed during a release", async () => {
  const { session } = await setup(3), selection = new WordV3Selection(session);
  try {
    await session.ensureChunksLoaded(["s0.c1", "s0.c2"]);
    const release = session.client.releaseChunk.bind(session.client);
    vi.spyOn(session.client, "releaseChunk").mockImplementationOnce(async id => {
      const dropped = await release(id);
      expect(dropped).toBe(true);
      selection.set({ chunkId: id, nodeId: "p1", offset: 0 });
      await session.ensureChunksLoaded(["s0.c2"]);
      return dropped;
    });
    expect(await session.releaseReadChunks(["s0.c1", "s0.c2"])).toEqual([]);
    await selection.replace("新");
    expect((await session.readParagraph("p1")).text).toBe("新中文𠀀-1");
    expect(session.getChunk("s0.c2")).toBeDefined();
    expect(await session.undo()).toBe(true);
    expect((await session.readParagraph("p1")).text).toBe("中文𠀀-1");
  } finally { await session.dispose(); }
});
