import { expect, it } from "vitest";
import { ChunkManifestSchema, ChunkManifestJsonSchema } from "../src/chunk-package/schema.js";
import { decodeChunkManifest } from "../src/chunk-package/codec.js";

const manifest = (entry: unknown) => ({ formatVersion: 2, documentId: "json-entry", kind: "document", outline: [{ nodeId: "n", chunkId: "one", title: "中文😀", level: 0 }], chunkIndex: { one: entry }, assetIndex: {}, versionVector: {} });
const entry = { snapshotPath: "chunks/one.snap.bin", opLogPath: "chunks/one.oplog.bin", sha256: "a".repeat(64), byteLength: 0, compactedClock: Number.MAX_SAFE_INTEGER };
it("keeps decoder entries identical to the public strict schema for every field and JSON type", () => {
  const cases: unknown[] = [entry, { snapshotPath: entry.snapshotPath }, null, [], false, 1, "entry", { ...entry, unknown: true }, JSON.parse('{"snapshotPath":"chunks/one.snap.bin","__proto__":{}}')];
  for (const key of Object.keys(entry)) for (const value of [null, false, 0, -1, .5, Number.MAX_SAFE_INTEGER + 1, "", "a".repeat(63), "A".repeat(64), "../outside", [], {}]) cases.push({ ...entry, [key]: value });
  for (const value of cases) {
    const source = manifest(value), expected = ChunkManifestSchema.safeParse(source), actual = ChunkManifestJsonSchema.safeParse(source);
    expect(actual.success).toBe(expected.success);
    if (expected.success && actual.success) expect(actual.data).toEqual(expected.data);
    const bytes = new TextEncoder().encode(JSON.stringify(source));
    if (expected.success) expect(decodeChunkManifest(bytes)).toEqual(expected.data);
    else expect(() => decodeChunkManifest(bytes)).toThrow();
  }
});
it("preserves outer, identity, path, outline, vector and allocation refinements", () => {
  const valid = manifest(entry);
  for (const source of [{ ...valid, unknown: true }, { ...valid, formatVersion: 3 }, { ...valid, chunkIndex: { "../one": entry } }, { ...valid, chunkIndex: { one: { ...entry, opLogPath: "chunks/two.oplog.bin" } } }, { ...valid, outline: [{ nodeId: "n", chunkId: "missing", title: "", level: 0 }] }, { ...valid, versionVector: { host: -1 } }, { ...valid, allocationHighWater: { actors: { host: 1 }, clock: -1 } }]) {
    expect(ChunkManifestSchema.safeParse(source).success).toBe(false);
    expect(ChunkManifestJsonSchema.safeParse(source).success).toBe(false);
  }
});
it("avoids cloning the newly parsed private JSON index entries", () => {
  const source = manifest(entry), parsed = ChunkManifestJsonSchema.parse(source);
  expect(parsed.chunkIndex.one).toBe(entry);
  expect(ChunkManifestSchema.parse(source).chunkIndex.one).not.toBe(entry);
});
