import { expect, it, vi } from "vitest";
import { InMemoryChunkStore } from "../../../packages/core/src/chunk-package/memory-store.js";
import { InMemoryWorkbookChunkStore } from "../../../packages/core/src/workbook/columnar/storage.js";
import { ChunkManifestSchema } from "../../../packages/core/src/chunk-package/schema.js";
import type { ChunkManifest } from "../../../packages/core/src/chunk-package/schema.js";
import { decodeChunkManifest, encodeChunkManifest } from "../../../packages/core/src/chunk-package/codec.js";

for (const kind of ["document", "workbook"] as const) it(`serializes owned dirty ${kind} manifests once without revalidating the index`, async () => {
  const manifest: ChunkManifest = { formatVersion: 2, documentId: "owned-manifest", kind, outline: [], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" } }, assetIndex: {}, versionVector: {} };
  const store = kind === "workbook" ? new InMemoryWorkbookChunkStore(manifest) : new InMemoryChunkStore(manifest);
  await store.writeManifest(encodeChunkManifest({ ...manifest, versionVector: { host: 2 } }));
  const parse = vi.spyOn(ChunkManifestSchema, "safeParse"), stringify = vi.spyOn(JSON, "stringify");
  let first: Uint8Array;
  try {
    first = await store.readManifest(); const second = await store.readManifest();
    expect(first).toEqual(second); expect(parse).not.toHaveBeenCalled(); expect(stringify).toHaveBeenCalledTimes(1);
    first.fill(0); expect(await store.readManifest()).toEqual(second);
  } finally { parse.mockRestore(); stringify.mockRestore(); }
  expect(decodeChunkManifest(await store.readManifest()).versionVector).toEqual({ host: 2 });
  const invalid = new TextEncoder().encode(JSON.stringify({ ...manifest, extra: true }));
  await expect(store.writeManifest(invalid)).rejects.toThrow();
});

it("preserves external JSON byte/depth/value limits, strict fields and nonfinite rejection", () => {
  const base: ChunkManifest = { formatVersion: 2, documentId: "json-boundary", kind: "document", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} };
  const bytes = encodeChunkManifest(base);
  expect(() => decodeChunkManifest(bytes, { maxBytes: bytes.length - 1 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => decodeChunkManifest(bytes, { maxValues: 3 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => decodeChunkManifest(bytes, { maxDepth: 1 })).not.toThrow();
  const nested = { ...base, chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" } } };
  expect(() => decodeChunkManifest(new TextEncoder().encode(JSON.stringify(nested)), { maxDepth: 1 })).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
  expect(() => decodeChunkManifest(new TextEncoder().encode(JSON.stringify({ ...base, unknown: true })))).toThrowError(expect.objectContaining({ code: "InvalidDocument" }));
  expect(() => decodeChunkManifest(new TextEncoder().encode(JSON.stringify(base).replace('"versionVector":{}', '"versionVector":{"host":1e400}')))).toThrowError(expect.objectContaining({ code: "InvalidDocument" }));
});

it("enforces the owned manifest UTF-8 byte budget after typed index growth", async () => {
  const { serializeOwnedManifest } = await import("../../../packages/core/src/chunk-package/codec.js");
  const title = "中".repeat(16384), manifest: ChunkManifest = { formatVersion: 2, documentId: "byte-budget", kind: "document", outline: Array.from({ length: 1000 }, (_, index) => ({ nodeId: "n" + index, chunkId: "one", level: 0, title })), chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" } }, assetIndex: {}, versionVector: {} };
  expect(() => serializeOwnedManifest(manifest)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

it("keeps proven-JSON budget results identical to the general boundary validator", async () => {
  const { validateKernelValue } = await import("../../../packages/core/src/chunk-package/kernel-value.js");
  const values = [JSON.parse('{"__proto__":{"x":1},"items":["中文😀",0,true,null,{"deep":[1,2,3]}]}') as unknown, [[], {}, "text"], 42, JSON.parse("1e400"), JSON.parse('{"x":-1e400}')];
  const outcome = (run: () => void): string => { try { run(); return "ok"; } catch (error) { return (error as { code: string }).code; } };
  for (const value of values) for (const maxDepth of [1, 2, 8]) for (const maxValues of [1, 5, 100]) for (const maxBytes of [1, 16, 256]) {
    const options = { maxDepth, maxValues, maxBytes };
    expect(outcome(() => validateKernelValue(value, options, true))).toBe(outcome(() => validateKernelValue(value, options)));
  }
  const deep = JSON.parse("[".repeat(4096) + "0" + "]".repeat(4096)) as unknown;
  expect(() => validateKernelValue(deep, { maxDepth: 4096, maxValues: 5000, maxBytes: 20000 }, true)).not.toThrow();
  expect(() => validateKernelValue(deep, undefined, true)).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
});

it("rejects invalid manifest keys, identities, paths, outlines and allocation values at the JSON boundary", () => {
  const entry = { snapshotPath: "chunks/one.snap.bin", opLogPath: "chunks/one.oplog.bin", sha256: "a".repeat(64) };
  const base: ChunkManifest = { formatVersion: 2, documentId: "manifest-boundaries", kind: "document", outline: [{ nodeId: "n", chunkId: "one", title: "中文😀", level: 0 }], chunkIndex: { one: entry }, assetIndex: {}, versionVector: {} };
  const cases = [
    { ...base, chunkIndex: { one: JSON.parse('{"snapshotPath":"chunks/one.snap.bin","__proto__":{}}') } },
    { ...base, chunkIndex: { "../one": entry } },
    { ...base, chunkIndex: { one: { ...entry, opLogPath: "chunks/two.oplog.bin" } } },
    { ...base, chunkIndex: { one: { ...entry, sha256: "A".repeat(64) } } },
    { ...base, assetIndex: { invalid: { mimeType: "image/png", byteLength: 1 } } },
    { ...base, outline: [{ ...base.outline[0]!, chunkId: "missing" }] },
    { ...base, versionVector: { host: -1 } },
    { ...base, allocationHighWater: { actors: { host: 1 }, clock: -1 } },
  ];
  expect(decodeChunkManifest(new TextEncoder().encode(JSON.stringify(base)))).toEqual(base);
  for (const value of cases) {
    expect(ChunkManifestSchema.safeParse(value).success).toBe(false);
    expect(() => decodeChunkManifest(new TextEncoder().encode(JSON.stringify(value)))).toThrowError(expect.objectContaining({ code: "InvalidDocument" }));
  }
});
