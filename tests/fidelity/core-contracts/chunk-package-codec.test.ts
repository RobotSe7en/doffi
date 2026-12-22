import { describe, expect, it, vi } from "vitest";
import * as codec from "../../../packages/core/src/chunk-package/codec.js";
import * as values from "../../../packages/core/src/chunk-package/kernel-value.js";
import { decodeSyncFrame, encodeSyncFrame, KernelSyncFrameSchema } from "../../../packages/core/src/chunk-package/sync-codec.js";
import { KernelValueSchema, OpEnvelopeSchema, StyleTokensSchema } from "../../../packages/core/src/chunk-package/schema.js";
import { InMemoryChunkStore } from "../../../packages/core/src/chunk-package/memory-store.js";
import { createWordDocumentSource } from "../../../packages/core/src/word/create-document.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { createWordChunkPlan, readWordStyles } from "../../../packages/core/src/word/index.js";
import type { KernelChunkSnapshot, OpEnvelope } from "../../../packages/core/src/kernel/types.js";

const op = (value: unknown): OpEnvelope => ({ opId: { actor: "a", seq: 1 }, clock: 1, chunkId: "one", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "p", key: "origins", value: value as never } });
const snapshot = (operation: OpEnvelope): KernelChunkSnapshot => ({ formatVersion: 3, chunkId: "one", operations: [operation], versionVector: { a: 1 } });
describe("lightweight strict chunk values", () => {
  it("checks opaque sync payloads once in the binary codec and keeps the public schema strict", () => {
    const validation = vi.spyOn(values, "validateKernelValue");
    const frame = { kind: "opBatch", operations: [op({ nested: ["value"] })] } as const;
    try {
      expect(decodeSyncFrame(encodeSyncFrame(frame))).toEqual(frame);
      expect(validation).not.toHaveBeenCalled();
      const malformed = { ...frame, operations: [op({ nested: [undefined] })] };
      expect(KernelSyncFrameSchema.safeParse(malformed).success).toBe(false);
      expect(validation).toHaveBeenCalledTimes(1);
      expect(() => encodeSyncFrame(malformed)).toThrow();
      const missing = { ...op(null), payload: { kind: "map-set", nodeId: "p", key: "missing" } };
      const body = codec.encodeKernelValue({ kind: "opBatch", operations: [missing] });
      expect(() => decodeSyncFrame(new Uint8Array([68, 83, 89, 50, 1, ...body]))).toThrow(/synchronization frame/);
    } finally { validation.mockRestore(); }
  });
  it("separates large persisted dictionaries from operation budgets and honors smaller host limits", () => {
    const data = { label: "x".repeat(32 * 1024 * 1024) };
    const tokens = { colors: {}, fonts: {}, styles: {}, numbering: {},
      workbook: { format: "doffi-workbook-chunks" as const, version: 1 as const, data } };
    expect(StyleTokensSchema.safeParse(tokens).success).toBe(true);
    expect(KernelValueSchema.safeParse(data).success).toBe(false);
    expect(() => codec.encodeStyleTokens(tokens, { maxBytes: 1024 })).toThrow(/budget/);
    const small = { ...tokens, workbook: { ...tokens.workbook, data: { label: "标题" } } };
    const bytes = codec.encodeStyleTokens(small);
    expect(codec.decodeStyleTokens(bytes, { maxBytes: bytes.length })).toEqual(small);
    expect(() => codec.decodeStyleTokens(bytes, { maxBytes: bytes.length - 1 })).toThrow(/budget/);
    expect(() => codec.encodeStyleTokens(small, { maxValues: 4 })).toThrow(/budget/);
  });
  it("rejects binary snapshots and oplogs missing map-set.value", () => {
    const operation = op(null);
    delete (operation.payload as { value?: unknown }).value;
    for (const kind of [1, 2]) {
      const body = codec.encodeKernelValue(kind === 1 ? snapshot(operation) : [operation]);
      const bytes = new Uint8Array(body.length + 9);
      bytes.set([68, 79, 70, 50, kind]);
      new DataView(bytes.buffer).setUint32(5, body.length, true);
      bytes.set(body, 9);
      expect(() => kind === 1 ? codec.decodeChunkSnapshot(bytes) : codec.decodeOpLogFrame(bytes)).toThrow();
    }
  });
  it("preserves opaque value identity without recursive Zod clones", () => {
    const value = { origins: Array.from({ length: 1000 }, (_, i) => ({ text: `中文${i}`, nested: [i, true, null] })) }, operation = op(value);
    expect(KernelValueSchema.parse(value)).toBe(value);
    expect((OpEnvelopeSchema.parse(operation).payload as { value: unknown }).value).toBe(value);
    expect(codec.decodeChunkSnapshot(codec.encodeChunkSnapshot(snapshot(operation)))).toEqual(snapshot(operation));
  });
  it("retains cycle, prototype, sparse, nonfinite, depth, byte and strict-field rejection", () => {
    const cycle: unknown[] = []; cycle.push(cycle);
    let deep: unknown = null; for (let i = 0; i < 80; i++) deep = { value: deep };
    for (const value of [cycle, new Date(), Infinity, new Array(3), undefined, () => 1, deep]) {
      expect(KernelValueSchema.safeParse(value).success).toBe(false);
      expect(() => codec.encodeChunkSnapshot(snapshot(op(value)))).toThrow();
    }
    const deeper = codec.encodeChunkSnapshot(snapshot(op(deep)), { maxDepth: 100 });
    expect(() => codec.decodeChunkSnapshot(deeper, { maxDepth: 100 })).not.toThrow();
    const extra = [1] as number[] & { extra?: number }; extra.extra = 2;
    expect(() => codec.encodeOpLogFrame([op(extra)])).toThrow();
    expect(() => codec.encodeChunkSnapshot({ ...snapshot(op(null)), extra: 1 } as KernelChunkSnapshot)).toThrow();
    expect(() => codec.encodeChunkSnapshot(snapshot(op("x".repeat(200))), { maxBytes: 100 })).toThrow();
    const raw = codec.encodeKernelValue({ ...snapshot(op(null)), extra: true }), bytes = new Uint8Array(raw.length + 9);
    bytes.set([68,79,70,50,1]); new DataView(bytes.buffer).setUint32(5, raw.length, true); bytes.set(raw, 9);
    expect(() => codec.decodeChunkSnapshot(bytes)).toThrow();
  });
  it("defers manifest serialization until readManifest after snapshot commits", async () => {
    const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "lazy", kind: "document", outline: [], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" } }, assetIndex: {}, versionVector: {} }), encode = vi.spyOn(codec, "encodeChunkManifest");
    for (let i = 1; i <= 5; i++) await store.commitChunkSnapshot("one", codec.encodeChunkSnapshot(snapshot(op(null))), i);
    expect(encode).not.toHaveBeenCalled();
    expect(codec.decodeChunkManifest(await store.readManifest()).chunkIndex.one!.compactedClock).toBe(5);
    expect(encode).not.toHaveBeenCalled(); encode.mockRestore();
  });
  it("validates compact Word indices with strict fields, safe keys and declared chunks", () => {
    const plan = createWordChunkPlan(openDocument(createWordDocumentSource({ documentId: "styles" }), { kind: "document" }));
    const id = plan.styles.word.chunks[0]!.chunkId, nodeChunkIndex = { [id]: { ranges: { "node-": [[0, 74_999]] } } };
    const data = { ...plan.styles.word, nodeChunkIndex };
    const tokens = { ...plan.styles.tokens, word: { format: "doffi-word-chunks" as const, version: 2 as const, data: data as never } };
    const { word } = readWordStyles(tokens, "");
    expect(Object.keys(word)).not.toContain("nodeChunks");
    expect(word.nodeChunks["node-74999"]).toBe(id);
    expect(Object.keys(word.nodeChunks)).toHaveLength(75_000);
    expect(word.nodeChunks).toBe(word.nodeChunks);
    expect(() => readWordStyles({ ...tokens, word: { ...tokens.word, version: 1 as never } }, "")).toThrow();
    for (const change of [{ unknown: true }, { nodeChunks: {} }, { nodeChunkIndex: { "../invalid": {} } }, { nodeChunkIndex: { missing: {} } },
      { nodeChunkIndex: JSON.parse('{"__proto__":{}}') }, { nodeChunkIndex: { [id]: { ranges: { n: [[0, 1e9]] } } } },
      { nodeChunkIndex: { [id]: { ranges: { n1: [[0, 1]] } } } }, { revisionChunks: { r: ["missing"] } },
      { annotationChunks: Object.create({ inherited: id }) }, { annotationFragments: { a: [null] } }]) {
      expect(() => readWordStyles({ ...tokens, word: { ...tokens.word, data: { ...data, ...change } as never } }, "")).toThrow();
    }
  });
});

it("detaches opaque values at external local-op and snapshot ownership boundaries", async () => {
  const { createDocumentKernel } = await import("../../../packages/core/src/kernel/document-kernel.js");
  const local = createDocumentKernel({ actorId: "a" }), first = { nested: [1] };
  local.applyLocalOps([op(first)]); first.nested[0] = 99;
  expect(local.projectChunk("one").properties.p!.origins).toEqual({ nested: [1] });
  const loaded = createDocumentKernel({ actorId: "b" }), second = { nested: [2] };
  loaded.loadChunk(snapshot(op(second))); second.nested[0] = 88;
  expect(loaded.projectChunk("one").properties.p!.origins).toEqual({ nested: [2] });
  loaded.compact({ confirmedVector: loaded.versionVector() });
  const borrowed = loaded.exportChunkForCodec("one"), detached = loaded.exportChunk("one");
  expect(loaded.exportChunkForCodec("one").stateCheckpoint).toBe(borrowed.stateCheckpoint);
  expect(detached).toEqual(borrowed);
  const reader = createDocumentKernel({ actorId: "reader" });
  reader.registerChunk("one");
  reader.rehydrateCompactedChunk(detached);
  const value = detached.stateCheckpoint!.map![0]![1][0]![5] as { nested: number[] };
  value.nested[0] = 33;
  expect(loaded.projectChunk("one").properties.p!.origins).toEqual({ nested: [2] });
  expect(reader.projectChunk("one").properties.p!.origins).toEqual({ nested: [2] });
});

it("returns independent CSS declaration views on cache hits", async () => {
  const { wordCssProperties } = await import("../../../packages/core/src/word/chunk-model.js"), style = "color:red;--word-font-eastAsia:宋体";
  const first = wordCssProperties(style), second = wordCssProperties(style);
  first.color = "blue";
  expect(second.color).toBe("red");
  expect(wordCssProperties(style).color).toBe("red");
});
