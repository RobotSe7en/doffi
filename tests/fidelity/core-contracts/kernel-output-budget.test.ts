import { expect, it } from "vitest";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import { createKernelClient } from "../../../packages/core/src/worker/kernel-worker-client.js";
import { createKernelEngine } from "../../../packages/core/src/worker/kernel-engine-ts.js";
import { encodeChunkManifest, encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import type { ChunkProjectionSnapshot } from "../../../packages/core/src/kernel/types.js";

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
