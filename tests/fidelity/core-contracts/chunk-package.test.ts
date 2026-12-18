import { describe, expect, it, vi } from "vitest";
import * as assets from "../../../packages/core/src/document/assets.js";
import { encode } from "../../../packages/core/src/document/package.js";
import type { KernelChunkSnapshot, OpEnvelope } from "../../../packages/core/src/kernel/types.js";
import { AssetCacheManager } from "../../../packages/core/src/chunk-package/asset-cache.js";
import { InMemoryChunkStore, readChunkPackage } from "../../../packages/core/src/chunk-package/memory-store.js";
import { ChunkManifestSchema, SuggestionBranchIdSchema } from "../../../packages/core/src/chunk-package/schema.js";
import type { ChunkManifest } from "../../../packages/core/src/chunk-package/schema.js";
import { decodeChunkManifest, decodeChunkSnapshot, decodeKernelValue, decodeOpLogFrame, decodeStyleTokens, decodeThemeCss, encodeChunkManifest, encodeChunkSnapshot, encodeKernelValue, encodeOpLogFrame, encodeStyleTokens, encodeSuggestionOverlay, encodeThemeCss, validateKernelValue } from "../../../packages/core/src/chunk-package/codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";

function manifest(): ChunkManifest { return { formatVersion: 2, documentId: "test", kind: "document", outline: [{ nodeId: "p", chunkId: "one", title: "中文", level: 0 }], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin", opLogPath: "chunks/one.oplog.bin" }, two: { snapshotPath: "chunks/two.snap.bin" } }, assetIndex: {}, versionVector: {} }; }
function op(seq = 1, text = "文😀\ud800"): OpEnvelope { return { opId: { actor: "a", seq }, clock: seq, chunkId: "one", branchId: "main", actorKind: "human", payload: { kind: "text-insert", left: null, right: null, text } }; }
function snapshot(): KernelChunkSnapshot { return { formatVersion: 3, chunkId: "one", operations: [op()], versionVector: { a: 4 } }; }

describe("bounded shared binary string references", () => {
  it("shares keys and values deterministically, preserving isolated UTF-16 units and null prototypes", () => {
    const first = [{ ab: "ab" }, { ab: "ab" }];
    expect([...encodeKernelValue(first)]).toEqual([6, 2, 9, 1, 0, 2, 97, 98, 8, 0, 9, 1, 1, 8, 0]);
    const text = ["\ud800x", "x\udc00", "\ud800x", "x\udc00", "a", "a", "", "ab"];
    const wire = encodeKernelValue({ text, ab: first });
    expect(wire).toEqual(encodeKernelValue({ ab: first, text }));
    const decoded = decodeKernelValue(wire);
    expect(Object.getPrototypeOf(decoded)).toBeNull();
    expect(decoded).toEqual({ text, ab: first });
    // Literal keys in a tag 7 object never contribute a dictionary slot.
    expect(decodeKernelValue(new Uint8Array([6, 2, 7, 1, 2, 97, 98, 5, 2, 99, 100, 8, 0]))).toEqual([{ ab: "cd" }, "cd"]);
    expect(decodeKernelValue(new Uint8Array([6, 4, 5, 2, 97, 98, 5, 2, 97, 98, 5, 2, 99, 100, 8, 1]))).toEqual(["ab", "ab", "cd", "cd"]);
  });
  it("stops adding slots at 65,536 and still resolves earlier and boundary-length strings", () => {
    const a = "a".repeat(256), b = "b".repeat(257);
    const strings = [a, b, ...Array.from({ length: 65_535 }, (_, i) => "v" + i), "extra", "extra", a, "v65534"];
    const encoded = encodeKernelValue(strings);
    expect([...encoded.slice(-13)]).toEqual([5, 5, 101, 120, 116, 114, 97, 8, 0, 8, 255, 255, 3]);
    expect(decodeKernelValue(encoded)).toEqual(strings);
  });
  it("rejects out-of-range references, duplicate pooled keys, truncated literals and incomplete references", () => {
    for (const bytes of [[8, 0], [9, 1, 1, 0], [6, 2, 5, 2, 97, 98, 8, 1],
      [9, 2, 0, 2, 97, 98, 0, 1, 0], [9, 1, 0, 2, 97], [8, 128], [9, 1, 128]]) {
      expect(() => decodeKernelValue(new Uint8Array(bytes))).toThrowError(expect.objectContaining({ code: "InvalidDocument" }));
    }
  });
  it("charges each literal or reference exactly once on either side, including repeated keys", () => {
    const large = "z".repeat(200), limit = expect.objectContaining({ code: "ResourceLimitExceeded" });
    for (const value of [Array(10).fill(large), Array.from({ length: 10 }, () => ({ [large]: 0 }))]) {
      const encoded = encodeKernelValue(value, { maxBytes: 2000 });
      expect(encoded.length).toBeLessThan(300);
      expect(decodeKernelValue(encoded, { maxBytes: 2000 })).toEqual(value);
      expect(() => encodeKernelValue(value, { maxBytes: 1999 })).toThrowError(limit);
      expect(() => decodeKernelValue(encoded, { maxBytes: 1999 })).toThrowError(limit);
    }
  });
  it("shares expansion and value budgets across appended frames with independent dictionaries", () => {
    const operation: OpEnvelope = { ...op(), payload: { kind: "map-set", nodeId: "p", key: "label", value: Array(10).fill("x".repeat(200)) } };
    const frame = encodeOpLogFrame([operation]), joined = new Uint8Array([...frame, ...frame]);
    expect(joined.length).toBeLessThan(3000);
    expect(decodeOpLogFrame(frame, { maxBytes: 3000 })).toEqual([operation]);
    expect(decodeOpLogFrame(joined)).toEqual([operation, operation]);
    expect(() => decodeOpLogFrame(joined, { maxBytes: 3000 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    const empty = encodeOpLogFrame([]);
    expect(() => decodeOpLogFrame(new Uint8Array([...empty, ...empty]), { maxValues: 1 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  });
});

describe("formatVersion 2 chunk package", () => {
  it("round trips strict manifests, UTF-16 snapshots, appended op frames and compact run checkpoints", () => {
    expect(decodeChunkManifest(encodeChunkManifest(manifest()))).toEqual(manifest());
    expect(decodeChunkSnapshot(encodeChunkSnapshot(snapshot()))).toEqual(snapshot());
    const first = encodeOpLogFrame([op(1)]), second = encodeOpLogFrame([op(5, "后")]), joined = new Uint8Array(first.length + second.length); joined.set(first); joined.set(second, first.length);
    expect(decodeOpLogFrame(joined)).toEqual([op(1), op(5, "后")]);
    const checkpoint: KernelChunkSnapshot = { ...snapshot(), operations: [], stateCheckpoint: { actors: ["a", "b"], seen: [[0, 1, 3]], clock: 8, text: { runs: [{ start: [0, 1], text: "中😀", parent: null, side: "right", rightOrigin: null, leftOrigin: null, deletions: [], compacted: true }], restoredDeletions: [], restoredRanges: [{ deletion: [1, 7], spans: [[0, 1, 1]] }] } } };
    expect(decodeChunkSnapshot(encodeChunkSnapshot(checkpoint))).toEqual(checkpoint);
    expect(encodeKernelValue({ b: 2, a: 1 })).toEqual(encodeKernelValue({ a: 1, b: 2 }));
    const mark: OpEnvelope = { ...op(5), payload: { kind: "mark", start: { actor: "a", seq: 1 }, end: { actor: "a", seq: 4 }, key: "bold", value: true, expand: "both", context: [{ start: { actor: "a", seq: 1 }, length: 4 }] } };
    expect(decodeOpLogFrame(encodeOpLogFrame([mark]))).toEqual([mark]);
  });
  it("rejects unknown fields, V1, traversal paths, mismatched chunks and oversized identities", () => {
    for (const invalid of [{ ...manifest(), unknown: true }, { ...manifest(), formatVersion: 1 }, { ...manifest(), chunkIndex: { one: { snapshotPath: "../one" } } }, { ...manifest(), outline: [{ nodeId: "x", chunkId: "missing", title: "", level: 0 }] }, { ...manifest(), allocationHighWater: { actors: { A: 3 }, clock: 1, unknown: true } }, { ...manifest(), allocationHighWater: { actors: { A: -1 }, clock: 1 } }]) expect(() => decodeChunkManifest(encode(JSON.stringify(invalid)))).toThrow();
    expect(() => encodeChunkSnapshot({ ...snapshot(), extra: 1 } as KernelChunkSnapshot)).toThrow();
    expect(() => encodeChunkSnapshot({ ...snapshot(), operations: [{ ...op(), chunkId: "two" }] })).toThrow();
    expect(() => encodeOpLogFrame([{ ...op(), opId: { actor: "a", seq: Number.MAX_SAFE_INTEGER } }])).toThrow();
    expect(() => encodeOpLogFrame([{ ...op(1, "ab"), opId: { actor: "a", seq: Number.MAX_SAFE_INTEGER } }])).toThrow();
    expect(() => encodeOpLogFrame([{ ...op(), payload: { kind: "text-delete", spans: [{ start: { actor: "a", seq: Number.MAX_SAFE_INTEGER }, length: 2 }] } }])).toThrow();
    expect(() => encodeOpLogFrame([{ ...op(), payload: { ...op().payload, bogus: true } } as unknown as OpEnvelope])).toThrow();
    for (const valid of ["sug:中文任务", "sug:agent@example", "sug:run:uuid", "sug:a%2Fb"]) expect(SuggestionBranchIdSchema.safeParse(valid).success).toBe(true);
    for (const invalid of ["sug:", "sug:.", "sug:..", "sug:a/b", "sug:a\\b", "sug:a\u0000b", "sug:a?b"]) expect(SuggestionBranchIdSchema.safeParse(invalid).success).toBe(false);
  });
  it("preserves named style tokens, four font roles, overlays and inert CSS", async () => {
    const tokens = { colors: { accent: "#123456" }, fonts: { body: { ascii: "Calibri", hAnsi: "Arial", eastAsia: "宋体", cs: "Arial" } }, styles: { normal: { properties: { bold: true } }, title: { basedOn: "normal", properties: { fontSize: 24 } } }, numbering: { decimal: [1, 2] } };
    expect(decodeStyleTokens(encodeStyleTokens(tokens))).toEqual(tokens);
    expect(() => decodeStyleTokens(encode(JSON.stringify({ ...tokens, unknown: {} })))).toThrow();
    const css = ":root { --accent: #123456; } .title { font-weight: bold; } @media print { .title { color: black; } }";
    expect(decodeThemeCss(encodeThemeCss(css))).toBe(css);
    for (const unsafe of ["@import 'https://evil.invalid/style.css';", ".x{background:url(https://evil.invalid/x)}", ".x{background:image-set('https://evil.invalid/x' 1x)}", ".x{width:expression(alert(1))}", ".x{behavior:url(x)}"]) expect(() => encodeThemeCss(unsafe)).toThrow();
    const store = new InMemoryChunkStore(manifest()); await store.writeStyles(tokens, css); expect(await store.readStyles()).toEqual({ tokens, themeCss: css });
    const suggested = { ...op(), branchId: "sug:run" as const, actorKind: "agent" as const, agentRunId: "run" }, overlay = encodeSuggestionOverlay({ branchId: "sug:run", operations: [suggested] });
    await store.writeOverlay("sug:run", overlay); expect(await store.listOverlays()).toEqual(["sug:run"]); expect(await store.readOverlay("sug:run")).toEqual(overlay);
    await expect(store.writeOverlay("sug:other", overlay)).rejects.toThrow();
  });
  it("bounds binary depth, values, bytes, cycles, headers, trailing data and truncation before schemas", () => {
    const cycle: unknown[] = []; cycle.push(cycle); expect(() => encodeKernelValue(cycle)).toThrow();
    expect(() => encodeKernelValue(() => 1)).toThrow(); expect(() => encodeKernelValue(Infinity)).toThrow();
    expect(() => encodeKernelValue("abcdef", { maxBytes: 3 })).toThrow(); expect(() => encodeKernelValue([1, 2, 3], { maxValues: 2 })).toThrow();
    const sparse = Array(1_000_000_000) as unknown[];
    expect(() => validateKernelValue(sparse, { maxBytes: 1024, maxValues: 100 })).toThrow(); expect(() => encodeKernelValue(sparse)).toThrow();
    let deep: unknown = 1; for (let i = 0; i < 80; i++) deep = [deep];
    expect(() => encodeKernelValue(deep)).toThrow(); expect(() => decodeKernelValue(encodeKernelValue(deep, { maxDepth: 100 }))).toThrow();
    expect(() => decodeKernelValue(new Uint8Array([7, 2, 1, 97, 0, 1, 97, 0]))).toThrow();
    const encoded = encodeChunkSnapshot(snapshot()); for (const malformed of [encoded.subarray(1), encoded.subarray(0, encoded.length - 1), new Uint8Array([...encoded, 0])]) expect(() => decodeChunkSnapshot(malformed)).toThrow();
    expect(() => decodeKernelValue(new Uint8Array([3, 128]))).toThrow(); expect(() => decodeKernelValue(new Uint8Array([255]))).toThrow();
  });
  it("encodes four sync frame kinds and rejects unknown or malicious frames", () => {
    const frames = [{ kind: "opBatch" as const, operations: [op()] }, { kind: "stateVector" as const, versionVector: { a: 4 } }, { kind: "chunkRequest" as const, chunkIds: ["one"] }, { kind: "presence" as const, presence: { actorId: "a", actorKind: "human" as const, anchor: { kind: "item-range" as const, chunkId: "one", start: { actor: "a", seq: 1 }, end: { actor: "a", seq: 1 }, bias: "after" as const, quoteFallback: "文" } } }];
    for (const frame of frames) expect(decodeSyncFrame(encodeSyncFrame(frame))).toEqual(frame);
    expect(() => encodeSyncFrame({ ...frames[0]!, extra: true } as unknown as typeof frames[0])).toThrow();
    expect(() => decodeSyncFrame(new Uint8Array([1, 2, 3]))).toThrow(); expect(() => decodeSyncFrame(encodeSyncFrame(frames[0]!), { maxBytes: 8 })).toThrow();
  });
  it("opens only manifest plus requested chunks and never prefetches CAS bytes", async () => {
    const store = new InMemoryChunkStore(manifest()); await store.commitChunkSnapshot("one", encodeChunkSnapshot(snapshot()), 1);
    const readChunk = vi.spyOn(store, "readChunk"), readRange = vi.spyOn(store, "readRange");
    expect((await readChunkPackage(store)).chunks).toEqual([]); expect(readChunk).not.toHaveBeenCalled();
    expect((await readChunkPackage(store, ["one"])).chunks).toEqual([snapshot()]); expect(readChunk).toHaveBeenCalledExactlyOnceWith("one"); expect(readRange).not.toHaveBeenCalled();
    await expect(readChunkPackage(store, ["missing"])).rejects.toThrow();
  });
  it("hashes once at putAsset and once at commitSnapshot, with zero hashes in 100 local operations", async () => {
    const { createDocumentKernel } = await import("../../../packages/core/src/kernel/document-kernel.js");
    const digest = vi.spyOn(assets, "assetDigest"), store = new InMemoryChunkStore(manifest()), kernel = createDocumentKernel({ actorId: "a" });
    digest.mockClear(); let left = null;
    for (let index = 0; index < 100; index++) { const operation = kernel.createLocalOp("one", { kind: "text-insert", left, right: null, text: "a" }); kernel.applyLocalOps([operation]); left = operation.opId; }
    expect(digest).toHaveBeenCalledTimes(0);
    const bytes = new Uint8Array([1, 2, 3]), asset = await store.putAsset(bytes, "application/octet-stream"); expect(digest).toHaveBeenCalledTimes(1); expect(await store.readRange(asset.sha256, 1, 2)).toEqual(new Uint8Array([2, 3]));
    await store.commitChunkSnapshot("one", encodeChunkSnapshot(kernel.exportChunk("one")), 100); expect(digest).toHaveBeenCalledTimes(2);
    await readChunkPackage(store, ["one"]); await store.readRange(asset.sha256, 0, 3); expect(digest).toHaveBeenCalledTimes(2); digest.mockRestore();
  });
  it("retains post-snapshot deltas and rejects stale compaction without modifying storage", async () => {
    const store = new InMemoryChunkStore(manifest()), first = op(1, "A"), next = op(2, "B");
    await store.writeChunkDelta("one", encodeOpLogFrame([first, next])); await store.commitChunkSnapshot("one", encodeChunkSnapshot({ ...snapshot(), operations: [first], versionVector: { a: 1 } }), 1);
    const opened = await readChunkPackage(store, ["one"]); expect(opened.chunks[0]!.operations).toEqual([first, next]);
    const before = await store.readManifest(); await expect(store.commitChunkSnapshot("one", encodeChunkSnapshot(snapshot()), 0)).rejects.toThrow(); expect(await store.readManifest()).toEqual(before);
    await expect(store.writeChunkDelta("two", encodeOpLogFrame([first]))).rejects.toThrow();
    expect(ChunkManifestSchema.parse(decodeChunkManifest(await store.readManifest())).chunkIndex.one!.sha256).toMatch(/^[a-f0-9]{64}$/);
  });
  it("does not acknowledge missing actor sequences while reading an out-of-order durable tail", async () => {
    const store = new InMemoryChunkStore(manifest()), missing = op(2, "B"), later = op(3, "C");
    await store.commitChunkSnapshot("one", encodeChunkSnapshot({ ...snapshot(), operations: [op(1, "A")], versionVector: { a: 1 } }), 1);
    await store.writeChunkDelta("one", encodeOpLogFrame([later])); expect((await readChunkPackage(store, ["one"])).chunks[0]!.versionVector).toEqual({ a: 1 });
    await store.writeChunkDelta("one", encodeOpLogFrame([missing])); expect((await readChunkPackage(store, ["one"])).chunks[0]!.versionVector).toEqual({ a: 3 });
  });
  it("persists allocation and Lamport high-water separately from received vectors across lazy actor resumes", async () => {
    const { createDocumentKernel } = await import("../../../packages/core/src/kernel/document-kernel.js");
    const source = createDocumentKernel({ actorId: "A", initialClock: 99 }), store = new InMemoryChunkStore(manifest());
    source.insertText("one", 0, "1"); const first = source.exportChunk("one"); source.insertText("two", 0, "2");
    await store.commitChunkSnapshot("one", encodeChunkSnapshot(first), 100); await store.commitChunkSnapshot("two", encodeChunkSnapshot(source.exportChunk("two")), 101);
    const firstManifest = decodeChunkManifest(await store.readManifest()), firstWater = firstManifest.allocationHighWater!;
    expect(firstWater).toEqual({ actors: { A: 2 }, clock: 101 });
    const resumed = createDocumentKernel({ actorId: "A", initialSequence: firstWater.actors.A!, initialClock: firstWater.clock });
    resumed.loadChunk((await readChunkPackage(store, ["one"])).chunks[0]!); expect(resumed.versionVector()).toEqual({ A: 1 });
    const third = resumed.insertText("one", 1, "3"); expect(third.opId.seq).toBe(3); expect(third.clock).toBe(102);
    await store.writeChunkDelta("one", encodeOpLogFrame([third]));
    const secondManifest = decodeChunkManifest(await store.readManifest()); expect(secondManifest.versionVector).toEqual({ A: 2 }); expect(secondManifest.allocationHighWater).toEqual({ actors: { A: 3 }, clock: 102 });
    const secondWater = secondManifest.allocationHighWater!, next = createDocumentKernel({ actorId: "A", initialSequence: secondWater.actors.A!, initialClock: secondWater.clock });
    next.loadChunk((await readChunkPackage(store, ["two"])).chunks[0]!); expect(next.versionVector()).toEqual({});
    const fourth = next.insertText("two", 1, "4"); expect(fourth.opId.seq).toBe(4); expect(fourth.clock).toBe(103);
  });
  it("appends 100 durable deltas without serializing the full manifest until its read boundary", async () => {
    const store = new InMemoryChunkStore(manifest()), frames = Array.from({ length: 100 }, (_, index) => encodeOpLogFrame([op(index + 1, "a")])), stringify = vi.spyOn(JSON, "stringify");
    try {
      for (const frame of frames) await store.writeChunkDelta("one", frame);
      expect(stringify).not.toHaveBeenCalled();
      const bytes = await store.readManifest(); expect(stringify).toHaveBeenCalledTimes(1);
      expect(decodeChunkManifest(bytes).allocationHighWater).toEqual({ actors: { a: 100 }, clock: 100 });
      await store.readManifest(); expect(stringify).toHaveBeenCalledTimes(1);
    } finally { stringify.mockRestore(); }
  });
});

describe("CAS asset resident budget", () => {
  it("runs over LAN HTTP without crypto and evicts 200 MiB input within a strict 128 MiB budget", async () => {
    vi.stubGlobal("crypto", undefined); vi.stubGlobal("isSecureContext", false);
    let urls = 0;
    const revoke = vi.fn(), released = vi.fn(), cache = new AssetCacheManager({ objectUrls: { createObjectURL: (_bytes, _mime): string => `blob:test-${urls++}`, revokeObjectURL: revoke }, onRelease: released });
    const media = new Uint8Array(10 * 1024 * 1024), first = "0".repeat(64), unpin = cache.pin(first);
    try {
      for (let index = 0; index < 20; index++) { cache.add(index.toString(16).padStart(64, "0"), media, "image/png"); expect(cache.residentBytes).toBeLessThanOrEqual(128 * 1024 * 1024); }
      expect(cache.get(first)).toBeDefined(); expect(cache.residentBytes).toBe(120 * 1024 * 1024); expect(revoke).toHaveBeenCalledTimes(8); expect(released).toHaveBeenCalledTimes(8);
      unpin(); unpin(); expect(cache.evict(first)).toBe(true); cache.dispose(); expect(cache.residentBytes).toBe(0); expect(revoke).toHaveBeenCalledTimes(20);
      const store = new InMemoryChunkStore(manifest()), uploaded = await store.putAsset(new Uint8Array([1, 2]), "image/png"); expect(uploaded.sha256).toHaveLength(64);
    } finally { cache.dispose(); vi.unstubAllGlobals(); }
  });
  it("counts multiple pins, rejects impossible allocations, releases URLs and deduplicates inflight loads", async () => {
    const revoke = vi.fn(), cache = new AssetCacheManager({ maxBytes: 4, objectUrls: { createObjectURL: () => "blob:one", revokeObjectURL: revoke } }), a = "a".repeat(64), b = "b".repeat(64);
    cache.add(a, new Uint8Array(4), "image/png"); const release1 = cache.pin(a), release2 = cache.pin(a); release1();
    expect(() => cache.add(b, new Uint8Array(1), "image/png")).toThrow(); expect(cache.residentBytes).toBe(4); expect(cache.evict(a)).toBe(false);
    release2(); expect(cache.evict(a)).toBe(true); expect(revoke).toHaveBeenCalledExactlyOnceWith("blob:one");
    const provider = { readRange: vi.fn(async () => new Uint8Array(2)), putAsset: vi.fn() };
    const [one, two] = await Promise.all([cache.load(b, "image/png", 2, provider), cache.load(b, "image/png", 2, provider)]); expect(one).toBe(two); expect(provider.readRange).toHaveBeenCalledTimes(1);
    expect(() => cache.add(a, new Uint8Array(5), "image/png")).toThrow(); cache.dispose(); expect(() => cache.get(a)).toThrow();
  });
  it("releases every URL even when a host release callback throws", () => {
    const revoke = vi.fn(() => { throw new Error("Host failure"); }), cache = new AssetCacheManager({ maxBytes: 4, objectUrls: { createObjectURL: () => "blob:test", revokeObjectURL: revoke } });
    cache.add("a".repeat(64), new Uint8Array(2), "image/png"); cache.add("b".repeat(64), new Uint8Array(2), "image/png");
    expect(() => cache.dispose()).toThrow("Host failure"); expect(revoke).toHaveBeenCalledTimes(2); expect(cache.residentBytes).toBe(0); cache.dispose();
  });
});


it("budgets sparse array lengths before recursive operation schemas", () => {
  expect(() => encodeOpLogFrame(new Array(1_000_000_000), { maxBytes: 1024, maxValues: 100 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => encodeOpLogFrame(new Array(8))).toThrow(/dense/);
});

import { BoundedSyncHistory } from "../../../packages/core/src/chunk-package/sync-history.js";
import { respondToStateVector } from "../../../packages/core/src/chunk-package/snapshot-sync.js";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import { createInitialChunkSnapshotBuilder } from "../../../packages/core/src/kernel/initial-snapshot.js";

describe("S05 checkpoint high-water recovery", () => {
  it("sends a snapshot across the retained accepted copy at 1 and folded interval 2..20", async () => {
    const store = new InMemoryChunkStore(manifest()), k = createDocumentKernel({ actorId: "system" });
    const copy = op(1, "a"), folded = op(2, "b".repeat(19));
    const status: OpEnvelope = { ...op(), opId: { actor: "review", seq: 1 }, clock: 30,
      payload: { kind: "suggestion-status", status: "accepted", branchId: "sug:run", hunkIds: ["h"], acceptedOps: [{ hunkId: "h", opId: copy.opId }] } };
    k.applyRemoteOps([copy, folded, status]); k.compact({ confirmedVector: k.versionVector() });
    const compacted = k.exportChunk("one");
    expect(compacted.stateCheckpoint?.seen).toEqual([[0, 2, 19]]);
    expect(compacted.operations).toContainEqual(copy);
    await store.writeChunkDelta("one", encodeOpLogFrame([copy, folded]));
    await store.commitChunkSnapshot("one", encodeChunkSnapshot(compacted), 0);
    await store.writeManifest(encodeChunkManifest(manifest()));
    const m = decodeChunkManifest(await store.readManifest());
    expect(m.chunkIndex.one!.compactedVector).toEqual({ a: 20 });
    expect(m.allocationHighWater?.clock).toBe(30);
    expect((await store.readChunk("one")).opLog).toBeUndefined();
    await store.writeChunkDelta("one", encodeOpLogFrame([folded]));
    const history = new BoundedSyncHistory(), frames: Uint8Array[] = [];
    history.observeSpan("a", 21, 1); history.observeSpan("a", 2, 19);
    expect(history.vector().a).toBeUndefined();
    await respondToStateVector({ store, history, peer: { a: 1 }, importPrefix: "word-import:", unflushed: new Set(),
      loadedSnapshot: () => undefined, send: bytes => frames.push(bytes) });
    expect(history.vector().a).toBe(21);
    expect(frames.map(bytes => decodeSyncFrame(bytes))).toEqual([{ kind: "chunkSnapshot", snapshot: compacted }]);
  });
  it.each(["literal", "references"])("explicitly requests resynchronization when a valid durable snapshot exceeds 32 MiB via %s", async mode => {
    const store = new InMemoryChunkStore(manifest()), builder = createInitialChunkSnapshotBuilder({ actorId: "a", chunkId: "one" });
    builder.setProperty("n", "large", mode === "literal" ? "x".repeat(32 * 1024 * 1024) : Array(131072).fill("x".repeat(256)));
    const bytes = encodeChunkSnapshot(builder.build());
    if (mode === "references") expect(bytes.length).toBeLessThan(300_000);
    await store.commitChunkSnapshot("one", bytes, 0);
    const frames: Uint8Array[] = [];
    await respondToStateVector({ store, history: new BoundedSyncHistory(), peer: {}, importPrefix: "presentation-import:", unflushed: new Set(),
      loadedSnapshot: () => undefined, send: bytes => frames.push(bytes) });
    expect(frames.map(bytes => decodeSyncFrame(bytes))).toEqual([{ kind: "resyncRequired", chunkIds: ["one"], compactedVector: { a: 1 } }]);
  });
});
