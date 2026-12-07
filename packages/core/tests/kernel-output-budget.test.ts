import { expect, it } from "vitest";
import { createDocumentKernel } from "../src/kernel/document-kernel.js";
import { createKernelClient } from "../src/worker/kernel-worker-client.js";
import { createKernelEngine } from "../src/worker/kernel-engine-ts.js";
import { checkKernelMessage, copyKernelSemanticSlice, consumeKernelOutputBudget, kernelTransportConfig } from "../src/worker/protocol.js";
import { encodeChunkManifest, encodeChunkSnapshot } from "../src/chunk-package/codec.js";
import type { ChunkProjectionSnapshot } from "../src/kernel/types.js";

const source = () => {
  const kernel = createDocumentKernel({ actorId: "host" });
  for (const chunkId of ["one", "two"]) {
    const op = kernel.createLocalOp(chunkId, { kind: "map-set", nodeId: "p", key: "data", value: { words: ["中文", "", "𠀀"], nested: { first: true, second: [null, 1, false] } } });
    kernel.applyLocalOps([op]); kernel.insertText(chunkId, 0, "中文𠀀");
  }
  return { chunks: [kernel.projectChunk("one"), kernel.projectChunk("two")] };
};
const outcome = (work: () => unknown): string => { try { work(); return "ok"; } catch (error) { return (error as { code: string }).code; } };
it("fuses projection ownership with the exact complete-response byte/depth budgets", () => {
  const value = source();
  for (const maxMessageBytes of [1, 32, 64, 128, 256, 512, 1024, 2048, 4096, 8192]) for (const maxMessageDepth of [1, 2, 3, 4, 5, 6, 7, 8, 16, 64]) {
    const config = kernelTransportConfig({ maxMessageBytes, maxMessageDepth });
    expect(outcome(() => copyKernelSemanticSlice(value, config))).toBe(outcome(() => checkKernelMessage(value, config)));
  }
  const config = kernelTransportConfig(), copied = copyKernelSemanticSlice(value, config);
  expect(copied).toEqual(value);
  expect(Object.keys(copied.chunks[0]!.properties.p!.data as object)).toEqual(["words", "nested"]);
  (copied.chunks[0]!.properties.p!.data as { words: string[] }).words[0] = "changed";
  expect((value.chunks[0]!.properties.p!.data as { words: string[] }).words[0]).toBe("中文");
  expect(consumeKernelOutputBudget(copied, config)).toBe(true);
  expect(consumeKernelOutputBudget(copied, config)).toBe(false);
  const other = copyKernelSemanticSlice(value, config);
  expect(consumeKernelOutputBudget(other, kernelTransportConfig())).toBe(false);
  expect(consumeKernelOutputBudget(other, config)).toBe(false);
});
it("keeps inline semantic slices isolated and applies one budget across all requested chunks", async () => {
  const kernel = createDocumentKernel({ actorId: "host" }), client = createKernelClient({ inlineFallback: true, maxMessageBytes: 8192 });
  try {
    await client.openPackage(encodeChunkManifest({ formatVersion: 2, documentId: "budget", kind: "document", outline: [], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" }, two: { snapshotPath: "chunks/two.snap.bin" } }, assetIndex: {}, versionVector: {} }));
    for (const chunkId of ["one", "two"]) {
      kernel.insertText(chunkId, 0, "x".repeat(500));
      await client.loadChunk(chunkId, encodeChunkSnapshot(kernel.exportChunk(chunkId)));
    }
    const one = await client.querySemanticSlice({ chunkIds: ["one"] });
    (one.chunks[0]!.runs[0]!.start as { actor: string }).actor = "mutated";
    expect((await client.querySemanticSlice({ chunkIds: ["one"] })).chunks[0]!.runs[0]!.start.actor).toBe("host");
    await expect(client.querySemanticSlice({ chunkIds: ["one", "two"] })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
  } finally { await client.dispose(); }
});
it("keeps custom inline engine outputs behind full external response validation", async () => {
  const client = createKernelClient({ inlineFallback: true, codecKind: "wasm-single-thread", wasmFactory: () => {
    const engine = createKernelEngine(); Object.defineProperty(engine, "codecKind", { value: "wasm-single-thread" });
    engine.querySemanticSlice = async () => ({ chunks: new Array(1) as ChunkProjectionSnapshot[] }); return engine;
  } });
  try { await expect(client.querySemanticSlice({ chunkIds: [] })).rejects.toMatchObject({ code: "InvalidOperation" }); }
  finally { await client.dispose(); }
});
