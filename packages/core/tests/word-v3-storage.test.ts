import { describe, expect, it, vi } from "vitest";
import { createWordDocument } from "../src/word.js";
import { openDocument } from "../src/document-model.js";
import { decodeText, encode } from "../src/document/package.js";
import { decodeChunkManifest, decodeChunkSnapshot, encodeChunkSnapshot, encodeStyleTokens } from "../src/chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../src/chunk-package/sync-codec.js";
import { InMemoryChunkStore, InMemorySyncRelay } from "../src/chunk-package/memory-store.js";
import {
  createWordChunkPlan, createWordKernelSession, createWordNodeChunkIndex, materializeWordNodeChunks, readWordStyles,
  setWordStyles, validateWordNodeChunkIndex, wordNodeChunk, type WordKernelSession,
} from "../src/word-v3/index.js";

function plan(html = '<p data-node-id="p0">first</p><p data-node-id="p1">second</p>') {
  const files = new Map(createWordDocument({ documentId: "word-checkpoints" }));
  files.set("content.html", encode(decodeText(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
  return createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 });
}
async function store() {
  const source = plan(), target = new InMemoryChunkStore(source.manifest);
  await target.writeStyles(source.styles.tokens, source.styles.themeCss);
  for (const snap of source.snapshots) await target.commitChunkSnapshot(snap.chunkId, encodeChunkSnapshot(snap), 0);
  return target;
}
const clientOptions = { inlineFallback: true };
async function settle(...sessions: WordKernelSession[]) {
  for (let i = 0; i < 5; i++) for (const session of sessions) await session.idle();
}

describe("Word v3 initial snapshots and compact directories", () => {
  it("assigns one contiguous UTF-16 run beyond the envelope limit and no run for an empty section", () => {
    const body = "𠀀".repeat(500001);
    const snap = plan('<p data-node-id="p"><span data-node-id="inner" style="font-weight:bold">' + body + '</span></p>').snapshots[0]!;
    expect(snap.operations).toEqual([]);
    expect(snap.stateCheckpoint!.text!.runs).toHaveLength(1);
    expect(snap.stateCheckpoint!.text!.runs[0]!.length).toBe(body.length + 2);
    expect(snap.stateCheckpoint!.marks!).toContainEqual([0, expect.any(Number), 1, 0, 2, 0, body.length + 1, "bold", true]);
    const empty = plan("").snapshots[0]!;
    expect(empty.operations).toEqual([]);
    expect(empty.stateCheckpoint!.text).toBeUndefined();
  });
  it("keeps leading zeros and unsafe integer suffixes literal, and omits the runtime facade on the wire", () => {
    const owners = { "0":"a", p0:"a", p1:"a", p001:"b", p2:"b", p3:"b", p9007199254740991:"a", p9007199254740992:"b", caption:"a" };
    const nodeChunkIndex = createWordNodeChunkIndex(owners);
    expect(validateWordNodeChunkIndex(nodeChunkIndex, new Set(["a", "b"]))).toBe(true);
    expect(nodeChunkIndex.b?.singles).toEqual(["p001", "p9007199254740992"]);
    expect(nodeChunkIndex.a?.ranges?.p).toEqual([[0, 1], [Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER]]);
    for (const [id, chunk] of Object.entries(owners)) expect(wordNodeChunk({ nodeChunkIndex }, id)).toBe(chunk);
    expect(wordNodeChunk({ nodeChunkIndex }, "p01")).toBeUndefined();
    expect(materializeWordNodeChunks(nodeChunkIndex)).toEqual(owners);
    const styles = plan().styles, assets = {};
    const next = setWordStyles(styles.tokens, styles.themeCss, { ...styles.word, assets });
    expect(next.word.assets).toBe(assets);
    expect(next.tokens.word!.data).not.toHaveProperty("nodeChunks");
    expect(decodeText(encodeStyleTokens(next.tokens))).not.toContain('"nodeChunks"');
    const restored = readWordStyles(next.tokens, next.themeCss);
    expect(restored.word.assets).toBe(assets);
    expect(Object.getOwnPropertyDescriptor(restored.word, "nodeChunks")).toMatchObject({ enumerable: false, get: expect.any(Function) });
    expect(restored.word.nodeChunks).toEqual(styles.word.nodeChunks);
  });
  it("rejects ambiguous, unsafe and amplifying ranges without expanding them", () => {
    const a = { ranges: { p: [[1, 4]] } }, chunks = new Set(["a", "b"]);
    for (const index of [
      { a, b: { ranges: { p: [[4, 10]] } } }, { a, b: { singles: ["p2"] } }, { a: { ranges: { p1: [[0, 1]] } } },
      { a: { ranges: { p: [[2, 1]] } } }, { a: { ranges: { p: [[3, 7], [1, 2]] } } },
      { a: { ranges: { p: [[1, 3], [3, 4]] } } }, { a: { ranges: { p: [[-1, 2]] } } },
      { a: { singles: ["p", "p"] } }, { a: { singles: ["q"] }, b: { singles: ["q"] } },
      { a: { ranges: { ["p".repeat(1024)]: [[1, 2]] } } }, { a: { singles: ["__proto__"] } },
      { a: { ranges: { constructor: [[0, 0]] } } }, { a: Object.create({ singles: ["foo"] }) },
      { a: { ranges: { p: [[0, 2_500_000]] } }, b: { ranges: { q: [[0, 2_500_000]] } } },
    ]) expect(validateWordNodeChunkIndex(index, chunks)).toBe(false);
    expect(() => materializeWordNodeChunks({ a: { ranges: { p: [[0, 1e9]] } } })).toThrow();
  });
  it("updates one bucket without moving the shared section root or copying unrelated review directories", async () => {
    const session = createWordKernelSession({ store: await store(), actorId: "editor", clientOptions });
    await session.open();
    try {
      for (const i of [0, 1]) {
        const previous = session.getStyles().word, cold = "s0.c" + (1 - i);
        const id = await session.splitParagraph("p" + i, 1);
        await session.flush();
        const current = session.getStyles().word;
        expect(wordNodeChunk(current, current.chunks[0]!.ownerNodeId)).toBe("s0.c0");
        expect(wordNodeChunk(current, id)).toBe("s0.c" + i);
        expect(current.nodeChunkIndex[cold]).toBe(previous.nodeChunkIndex[cold]);
        expect(current.annotationChunks).toBe(previous.annotationChunks);
        expect(current.annotationFragments).toBe(previous.annotationFragments);
        expect(current.revisionChunks).toBe(previous.revisionChunks);
      }
    } finally { await session.dispose(); }
  });
});

describe("Word snapshot recovery and protected history", () => {
  it.each([true, false])("merges offline edits on the hot chunk (flush before reconnect = %s)", async flush => {
    const relay = new InMemorySyncRelay(), ta = relay.createTransport(), tb = relay.createTransport();
    const left = await store(), right = await store();
    const a = createWordKernelSession({ store: left, actorId: "a", clientOptions, transport: ta });
    const b = createWordKernelSession({ store: right, actorId: "b", clientOptions, transport: tb });
    await a.open(); await b.open();
    try {
      await settle(a, b); b.disconnect();
      await a.insertText("p0", 0, "甲"); await a.formatText("p0", 0, 1, { bold: true });
      await b.insertText("p0", 5, "乙");
      await a.compact(a.getVersionVector()); if (flush) await a.flush();
      const sent = vi.spyOn(ta, "sendSyncFrame"), changed = vi.fn();
      b.subscribe(changed);
      await b.connect(); await settle(a, b);
      expect(sent.mock.calls.some(([bytes]) => decodeSyncFrame(bytes).kind === "chunkSnapshot")).toBe(true);
      expect(changed).toHaveBeenCalledWith(["s0.c0"]);
      expect((await b.readParagraph("p0")).text).toBe("甲first乙");
      expect((await b.readParagraph("p0")).runs!.some(r => r.marks.bold)).toBe(true);
      expect(await a.client.exportChunkSnapshot("s0.c0")).toEqual(await b.client.exportChunkSnapshot("s0.c0"));
      expect(a.getVersionVector()).toEqual(b.getVersionVector());
      const m = decodeChunkManifest(await right.readManifest());
      expect(m.chunkIndex["s0.c0"]!.compactedVector!.a).toBe(2);
      expect(m.chunkIndex["s0.c0"]!.compactedClock).toBeGreaterThanOrEqual(3);
    } finally { await a.dispose(); await b.dispose(); }
  });
  it("keeps a cold snapshot out of the worker until navigation and does not dirty styles while responding", async () => {
    const relay = new InMemorySyncRelay(), left = await store(), right = await store();
    const writer = createWordKernelSession({ store: left, actorId: "writer", clientOptions });
    await writer.open(); await writer.insertText("p1", 0, "远"); await writer.compact(writer.getVersionVector());
    await writer.flush(); await writer.dispose();
    const a = createWordKernelSession({ store: left, actorId: "a", clientOptions, transport: relay.createTransport() });
    const b = createWordKernelSession({ store: right, actorId: "b", clientOptions, transport: relay.createTransport() });
    await a.open();
    try {
      const styles = vi.spyOn(left, "writeStyles"), load = vi.spyOn(b.client, "loadChunk"), apply = vi.spyOn(b.client, "applyRemoteFrame");
      await b.open(); await settle(a, b); await a.flush();
      expect(styles).not.toHaveBeenCalled();
      expect(load.mock.calls.map(([id]) => id)).toEqual(["s0.c0"]);
      expect(apply).not.toHaveBeenCalled();
      expect(b.loadedChunkIds).toEqual(["s0.c0"]);
      const saved = decodeChunkSnapshot((await right.readChunk("s0.c1")).snapshot!);
      expect(saved.stateCheckpoint!.actors).toContain("writer");
      expect((await b.readParagraph("p1")).text).toBe("远second");
      expect(b.getVersionVector().writer).toBe(1);
    } finally { await a.dispose(); await b.dispose(); }
  });
  it("waits for the inbound cold snapshot if navigation starts while its commit is in flight", async () => {
    const relay = new InMemorySyncRelay(), left = await store(), right = await store();
    const a = createWordKernelSession({ store: left, actorId: "a", clientOptions, transport: relay.createTransport() });
    const b = createWordKernelSession({ store: right, actorId: "b", clientOptions, transport: relay.createTransport() });
    await a.open(); await a.insertText("p1", 6, "!"); await a.compact(a.getVersionVector());
    try {
      let reading: ReturnType<typeof b.readParagraph> | undefined;
      const commit = right.commitChunkSnapshot.bind(right);
      vi.spyOn(right, "commitChunkSnapshot").mockImplementationOnce(async (...args) => {
        reading = b.readParagraph("p1");
        await Promise.resolve();
        await commit(...args);
      });
      await b.open(); await settle(a, b);
      expect((await reading)?.text).toBe("second!");
      expect((await b.readParagraph("p1")).text).toBe("second!");
    } finally { await a.dispose(); await b.dispose(); }
  });
  it("retains a deleted formatted span and the original annotation through both stacks and a failed commit", async () => {
    const target = await store(), s = createWordKernelSession({ store: target, actorId: "writer", clientOptions });
    await s.open();
    try {
      const anchor = await s.createTextAnchor("p0", 1, 4);
      await s.addAnnotation(anchor, "note");
      await s.formatText("p0", 0, 5, { bold: true });
      await s.deleteText("p0", 0, 5);
      const compact = vi.spyOn(s.client, "compact");
      await s.compact(s.getVersionVector());
      expect(compact.mock.calls[0]![0]!.activeAnchors).toContainEqual(anchor);
      expect(compact.mock.calls[0]![0]!.protectedSpans!.some(span => span.length === 5)).toBe(true);
      const save = vi.spyOn(target, "commitChunkSnapshot").mockRejectedValueOnce(new Error("commit"));
      await expect(s.flush()).rejects.toThrow("commit"); await s.flush();
      expect(save).toHaveBeenCalledTimes(2);
      await s.undo();
      expect((await s.readParagraph("p0")).text).toBe("first");
      expect((await s.readParagraph("p0")).runs!.every(r => r.marks.bold)).toBe(true);
      expect(s.getAnnotations()[0]).toMatchObject({ anchor, range: { from: 1, to: 4, nodeId: "p0" } });
      await s.compact(s.getVersionVector()); await s.redo(); await s.undo();
      expect((await s.readParagraph("p0")).text).toBe("first");
    } finally { await s.dispose(); }
  });
  it("retries a failed manifest refresh without repeating a committed text snapshot", async () => {
    const target = await store(), s = createWordKernelSession({ store: target, actorId: "writer", clientOptions });
    await s.open();
    try {
      await s.insertText("p0", 0, "!");
      const save = vi.spyOn(target, "commitChunkSnapshot");
      const manifest = vi.spyOn(target, "readManifest").mockRejectedValueOnce(new Error("manifest"));
      await expect(s.flush()).rejects.toThrow("manifest");
      await s.flush();
      expect(manifest).toHaveBeenCalledTimes(2);
      expect(save).toHaveBeenCalledTimes(1);
    } finally { await s.dispose(); }
  });
  it("surfaces a resynchronization requirement to the host", async () => {
    const relay = new InMemorySyncRelay(), peer = relay.createTransport();
    const session = createWordKernelSession({ actorId: "b", store: await store(), clientOptions, transport: relay.createTransport() });
    await session.open(); await peer.connect("word-checkpoints");
    peer.sendSyncFrame(encodeSyncFrame({ kind: "resyncRequired", chunkIds: ["s0.c0"], compactedVector: { a: 10 } }));
    await expect(session.idle()).rejects.toThrow(/resynchronization/);
    await expect(session.dispose()).rejects.toThrow(/resynchronization/);
    peer.disconnect();
  });
});
