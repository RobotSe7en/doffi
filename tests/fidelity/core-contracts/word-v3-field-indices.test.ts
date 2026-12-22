import { describe, expect, it, vi } from "vitest";
import { createWordDocumentSource } from "../../../packages/core/src/word/create-document.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { encode, decodeText } from "../../../packages/core/src/document/package.js";
import { createWordChunkPlan, createWordKernelSession, readWordStyles, setWordStyles, createWordFieldLinesResult, planWordFieldRefresh } from "../../../packages/core/src/word/index.js";
import { InMemoryChunkStore } from "../../../packages/core/src/chunk-package/memory-store.js";
import { encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import type { WordMetadata } from "../../../packages/core/src/contracts/word.js";
async function source(html: string, fields: WordMetadata["fields"], bookmarks: WordMetadata["bookmarks"] = []) {
  const files = new Map(createWordDocumentSource({ documentId: "field-indices" })), metadata = JSON.parse(decodeText(files.get("metadata.json")!));
  metadata.word.fields = fields; metadata.word.bookmarks = bookmarks;
  files.set("metadata.json", encode(JSON.stringify(metadata))); files.set("content.html", encode(decodeText(files.get("content.html")!).replace(/<p data-node-id="paragraph-1"[^>]*><\/p>/, html)));
  const plan = createWordChunkPlan(openDocument(files, { kind: "document" }), { blocksPerChunk: 1 }), store = new InMemoryChunkStore(plan.manifest);
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss); for (const snapshot of plan.snapshots) await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), 0);
  return { plan, store };
}
const field = (id: string, instruction: string) => ({ nodeId: id, instruction, resultState: "cached" as const });
const embed = (id: string) => `<span data-node-id="${id}" data-word-field="simple">cached</span>`;
describe("Word v3 derived field indices and atomic directories", () => {
  it("propagates SEQ increments and resets through unloaded chunks and invalidates only affected starts", async () => {
    const { store } = await source(Array.from({ length: 5 }, (_, i) => `<p data-node-id="p${i}">${embed(`f${i}`)}</p>`).join(""), [field("f0", "SEQ Figure"), field("f1", "SEQ Figure \\c"), field("f2", "SEQ Figure \\r 5"), field("f3", "SEQ Figure"), field("f4", "SEQ Figure")]);
    const read = vi.spyOn(store, "readChunk"), session = createWordKernelSession({ actorId: "indices", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const starts = () => session.getStyles().word.chunks.map(chunk => chunk.seqStart?.Figure ?? 0), changes: string[][] = []; session.subscribe(ids => changes.push([...ids]));
      expect(starts()).toEqual([0, 1, 1, 5, 6]); expect(session.getStyles().word.chunks[2]!.seqEffects).toEqual({ Figure: { reset: 5, increment: 0 } });
      await session.insertField("p0", 0, "SEQ Figure"); expect(starts()).toEqual([0, 2, 2, 5, 6]); expect(changes.at(-1)).toEqual(["s0.c0", "s0.c1", "s0.c2"]); expect(read.mock.calls.map(call => call[0])).toEqual(["s0.c0"]);
      await session.undo(); expect(starts()).toEqual([0, 1, 1, 5, 6]); await session.redo(); expect(starts()).toEqual([0, 2, 2, 5, 6]);
      await session.ensureChunksLoaded(["s0.c2"]); await session.deleteText("p2", 0, 1); expect(starts()).toEqual([0, 2, 2, 2, 3]); expect(session.loadedChunkIds).toEqual(["s0.c0", "s0.c2"]);
      await session.undo(); expect(starts()).toEqual([0, 2, 2, 5, 6]); await session.flush();
      const stored = await store.readStyles(); expect(readWordStyles(stored.tokens, stored.themeCss).word.chunks.map(chunk => chunk.seqStart?.Figure ?? 0)).toEqual([0, 2, 2, 5, 6]);
    } finally { await session.dispose(); }
  });
  it("keeps negative resets and repeat-before-reset semantics consistent across chunks", async () => {
    const { store } = await source([0, 1, 2, 3].map(i => `<p data-node-id="p${i}">${embed(`f${i}`)}</p>`).join(""), [field("f0", "SEQ Fig \\r -1"), field("f1", "SEQ Fig \\r 5 \\c"), field("f2", "SEQ Fig"), field("f3", "SEQ Fig")]);
    const session = createWordKernelSession({ actorId: "negative-seq", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const starts = () => session.getStyles().word.chunks.map(chunk => chunk.seqStart?.Fig ?? 0);
      expect(starts()).toEqual([0, -1, -1, 0]);
      await session.ensureChunksLoaded(["s0.c1", "s0.c2", "s0.c3"]); expect(starts()).toEqual([0, -1, -1, 0]);
      await session.flush(); const stored = await store.readStyles(); expect(readWordStyles(stored.tokens, stored.themeCss).word.chunks.map(chunk => chunk.seqStart?.Fig ?? 0)).toEqual([0, -1, -1, 0]);
    } finally { await session.dispose(); }
  });
  it("preserves constructor bookmarks through flush and schema reopening", async () => {
    const { store } = await source('<p data-node-id="p0"><span data-node-id="bm" data-word-bookmark="start"></span>text<span data-node-id="bm-end" data-word-bookmark="end"></span></p>', [], [{ bookmarkId: "b", name: "constructor", startNodeId: "bm", endNodeId: "bm-end" }]);
    const session = createWordKernelSession({ actorId: "prototype-bookmark", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const styles = session.getStyles(); await session.insertText("p0", 2, "Z"); expect(session.getStyles()).toBe(styles);
      await session.flush(); const stored = await store.readStyles(), reopened = readWordStyles(stored.tokens, stored.themeCss);
      expect(Object.prototype.hasOwnProperty.call(reopened.word.bookmarkTargets, "constructor")).toBe(true);
      expect(reopened.word.bookmarkTargets!.constructor).toEqual({ startNodeId: "bm", blockNodeId: "p0", chunkId: "s0.c0" });
    } finally { await session.dispose(); }
  });
  it("counts nested embed SEQ definitions before flush assigns their nodeChunks owner", async () => {
    const { store } = await source(`<p data-node-id="p0"><span data-node-id="outer" data-word-field="simple">${embed("inner")}</span></p><p data-node-id="p1">tail</p>`, [field("outer", "QUOTE nested"), field("inner", "SEQ Fig")]);
    const session = createWordKernelSession({ actorId: "nested-seq", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      expect(session.getStyles().word.nodeChunks.inner).toBeUndefined();
      expect(session.getStyles().word.chunks[0]!.seqEffects).toEqual({ Fig: { increment: 1 } });
      expect(session.getStyles().word.chunks[1]!.seqStart).toEqual({ Fig: 1 });
      await session.insertField("p0", 0, "SEQ Fig"); expect(session.getStyles().word.chunks[1]!.seqStart).toEqual({ Fig: 2 });
      await session.undo(); expect(session.getStyles().word.chunks[1]!.seqStart).toEqual({ Fig: 1 });
    } finally { await session.dispose(); }
  });
  it("does not scan or rebuild styles for a cold chunk owned by no SEQ definition", async () => {
    const { store } = await source(`<p data-node-id="p0">${embed("f0")}</p><p data-node-id="p1">cold</p>`, [field("f0", "SEQ Fig")]);
    const stored = await store.readStyles(), shared = readWordStyles(stored.tokens, stored.themeCss);
    const stylesWithSharedField = setWordStyles(shared.tokens, shared.themeCss, { ...shared.word, metadata: { ...shared.word.metadata, word: { ...shared.word.metadata.word!, fields: [field("f0", "SEQ Fig")] } } });
    await store.writeStyles(stylesWithSharedField.tokens, stylesWithSharedField.themeCss);
    const session = createWordKernelSession({ actorId: "cold-seq", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const styles = session.getStyles(); await session.ensureChunksLoaded(["s0.c1"]); expect(session.getStyles()).toBe(styles);
      const view = session.getChunk("s0.c1")!;
      const cold = { ...view, get blocks(): typeof view.blocks { throw new Error("Unnecessary cold tree scan"); } };
      (session as unknown as { updateFieldIndices(view: typeof cold): void }).updateFieldIndices(cold); expect(session.getStyles()).toBe(styles);
    } finally { await session.dispose(); }
  });
  it("indexes an inline bookmark in a cold table block, removes its deleted marker and restores through undo and flush", async () => {
    const html = '<p data-node-id="p0">first</p><table data-node-id="table"><tbody data-node-id="tbody"><tr data-node-id="row"><td data-node-id="cell"><p data-node-id="target"><span data-node-id="bookmark-start" data-word-bookmark="start"></span>target<span data-node-id="bookmark-end" data-word-bookmark="end"></span></p></td></tr></tbody></table>';
    const { plan, store } = await source(html, [], [{ bookmarkId: "b", name: "Target", startNodeId: "bookmark-start", endNodeId: "bookmark-end" }]);
    const expected = { Target: { startNodeId: "bookmark-start", blockNodeId: "table", chunkId: "s0.c1" } }; expect(plan.styles.word.bookmarkTargets).toEqual(expected);
    const session = createWordKernelSession({ actorId: "bookmark", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      expect(session.loadedChunkIds).toEqual(["s0.c0"]); expect(session.getStyles().word.bookmarkTargets).toEqual(expected);
      await session.ensureChunksLoaded(["s0.c1"]); await session.deleteText("target", 0, 1); expect(session.getStyles().word.bookmarkTargets).toEqual({});
      await session.undo(); expect(session.getStyles().word.bookmarkTargets).toEqual(expected); await session.redo(); expect(session.getStyles().word.bookmarkTargets).toEqual({}); await session.undo(); await session.flush();
      const stored = await store.readStyles(); expect(readWordStyles(stored.tokens, stored.themeCss).word.bookmarkTargets).toEqual(expected);
      expect(() => readWordStyles({ ...stored.tokens, word: { format: "doffi-word-chunks", version: 2, data: { ...plan.styles.word, bookmarkTargets: { Target: { ...expected.Target, chunkId: "missing" } } } } } as any, stored.themeCss)).toThrow(/semantic/);
    } finally { await session.dispose(); }
  });
  it("retires cross-chunk cached paragraphs and nested fields atomically while preserving surrounding text", async () => {
    const html = '<p data-node-id="begin-p">prefix<span data-node-id="directory-field" data-word-field="begin"></span></p><p data-node-id="cache-p"><span data-node-id="old-result" data-word-field-result="directory-field">old cache<span data-node-id="nested" data-word-field="simple">3</span></span></p><p data-node-id="end-p"><span data-node-id="directory-end" data-word-field-end="directory-field"></span>suffix</p><p data-node-id="caption">Figure 1</p>';
    const { store } = await source(html, [{ ...field("directory-field", "INDEX"), endNodeId: "directory-end", resultNodeIds: ["old-result"] }, field("nested", "PAGE")]);
    const session = createWordKernelSession({ actorId: "complex-index", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      await session.ensureChunksLoaded(["s0.c1", "s0.c2"]); const before = ["s0.c0", "s0.c1", "s0.c2"].map(id => session.getChunk(id)!.blocks);
      await session.refreshDirectoryField("directory-field", [{ text: "entry", targetNodeId: "caption", pageLabel: "2" }]);
      expect(session.getChunk("s0.c0")!.nodes.get("begin-p")!.text).toBe("prefix\ufffc"); expect(session.getChunk("s0.c1")!.blocks).toEqual([]); expect(session.getChunk("s0.c2")!.nodes.get("end-p")!.text).toBe("suffix");
      const records = session.getChunk("s0.c0")!.records; expect(records.find(record => record.field === "fieldRemovals")!.value).toEqual(["nested"]); expect((records.find(record => record.field === "fields")!.value as any).endNodeId).toBeUndefined();
      await session.undo(); expect(["s0.c0", "s0.c1", "s0.c2"].map(id => session.getChunk(id)!.blocks)).toEqual(before); await session.redo(); expect(session.getChunk("s0.c1")!.blocks).toEqual([]);
      expect(session.loadedChunkIds).not.toContain("s0.c3");
    } finally { await session.dispose(); }
  });
  it.each(["INDEX", "TOA", "TOC \\c Figure", "BIBLIOGRAPHY"])("refreshes %s results in one undo step with optional links and page labels", async instruction => {
    const { store } = await source(`<p data-node-id="directory">${embed("directory-field")}</p><p data-node-id="caption">Figure 1</p>`, [field("directory-field", instruction)]);
    const session = createWordKernelSession({ actorId: "directory", store, clientOptions: { inlineFallback: true } }); await session.open();
    try {
      const lines = [{ text: "正文题注", targetNodeId: "caption", pageLabel: "iv", level: 2 }, { text: "Bibliographic entry" }], before = session.getChunk("s0.c0")!;
      expect(planWordFieldRefresh([before], before.records.find(record => record.field === "fields")!.value as any, lines).changes).toHaveLength(1);
      await session.refreshDirectoryField("directory-field", lines); const after = session.getChunk("s0.c0")!, result = after.nodes.get("directory")!.runs![0]!.embed!.source;
      expect(result.attributes.class).toContain("sdk-field-lines"); expect(result.children).toHaveLength(2); expect(JSON.stringify(result)).toContain("正文题注");
      await session.undo(); expect(session.getChunk("s0.c0")!.blocks).toEqual(before.blocks); await session.redo(); expect(session.getChunk("s0.c0")!.blocks).toEqual(after.blocks);
      await expect(session.refreshDirectoryField("directory-field", [{ text: "bad", targetNodeId: "missing" }])).rejects.toThrow(/unknown target/);
      expect(() => createWordFieldLinesResult(result, [{ text: "bad", level: 0 }])).toThrow(/Invalid directory/);
    } finally { await session.dispose(); }
  });
});
