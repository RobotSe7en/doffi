import * as office from "@doffi/office";
import { describe, expect, it, vi } from "vitest";
import { readFile } from "node:fs/promises";
import { decodeChunkManifest, decodeOpLogFrame, decodeSyncFrame, DocumentError, createDocumentKernel, createWordKernelSession, createPresentationKernelSession, decodeChunkSnapshot, encodeOpLogFrame } from "@doffi/core";
import type { OpEnvelope } from "@doffi/core";
import * as digest from "../../../packages/core/dist/document/assets.js";
import { detectOfficeKind, exportChunkedPackageToOffice, importOfficeToChunkedPackage } from "../../../packages/node/src/chunked/codec.js";
import { readDocumentOutline, readSemanticChunk, buildOpsFromAgentPatch } from "../../../packages/node/src/chunked/agent-bridge.js";
import type { SemanticNode } from "../../../packages/node/src/chunked/agent-bridge.js";
import { emptyChunkPackage, readChunkedPackageEnvelope, writeChunkedPackageEnvelope } from "../../../packages/node/src/chunked/package-io.js";
import { nativeStore, appendOps } from "../shared/v3-fixtures.js";
function flatten(nodes: readonly SemanticNode[]): SemanticNode[] { return nodes.flatMap(node => [node, ...flatten(node.children)]); }
describe("Node v3 codecs and Agent bridge", () => {
    it.each(["docx", "xlsx", "pptx"] as const)("imports, outlines without body/digest, slices, patches and reopens %s", async (kind) => {
        const store = await nativeStore(kind), read = vi.spyOn(store, "readChunk"), hash = vi.spyOn(digest, "assetDigest"), outline = await readDocumentOutline(store);
        expect(outline.kind).toBe(kind === "docx" ? "document" : kind === "xlsx" ? "workbook" : "presentation");
        expect(read).not.toHaveBeenCalled();
        expect(hash).not.toHaveBeenCalled();
        hash.mockRestore();
        read.mockRestore();
        const manifest = decodeChunkManifest(await store.readManifest()), selector = kind === "xlsx" ? { cells: { sheetId: outline.sheets![0]!.sheetId, row: 0, column: 0, rows: 2, columns: 2 } } : { chunkIds: [outline.chunks[0]!.chunkId] }, probe = vi.spyOn(store, "readChunk"), hot = vi.spyOn(digest, "assetDigest"), slice = await readSemanticChunk(store, selector);
        expect(probe.mock.calls.length).toBeLessThanOrEqual(1);
        expect(hot).not.toHaveBeenCalled();
        hot.mockRestore();
        probe.mockRestore();
        const text = flatten(slice.chunks[0]?.nodes ?? []).find(node => node.itemIds?.length && node.text), operation = kind === "xlsx" ? { op: "cell" as const, sheetId: outline.sheets![0]!.sheetId, row: 0, column: 0, cell: { value: "Agent 中文" } } : { op: "replaceText" as const, nodeId: text!.nodeId, chunkId: outline.chunks[0]!.chunkId, from: 0, to: 0, text: "Agent 中文 " };
        const before = await writeChunkedPackageEnvelope(store), write = vi.spyOn(store, "writeChunkDelta"), snapshot = vi.spyOn(store, "commitChunkSnapshot");
        const suggestion = await buildOpsFromAgentPatch(store, { documentId: manifest.documentId, versionVector: manifest.versionVector, operations: [operation] }, { actorId: "agent-s", agentRunId: "s1", mode: "suggestion_overlay" });
        expect(suggestion.operations.length).toBeGreaterThan(0);
        expect(suggestion.operations.every(op => op.branchId === "sug:s1" && op.agentRunId === "s1" && op.actorKind === "agent")).toBe(true);
        expect(decodeOpLogFrame(suggestion.opLogFrame)).toEqual(suggestion.operations);
        expect(decodeSyncFrame(suggestion.syncFrame).kind).toBe("opBatch");
        expect(write).not.toHaveBeenCalled();
        expect(snapshot).not.toHaveBeenCalled();
        const direct = await buildOpsFromAgentPatch(store, { documentId: manifest.documentId, versionVector: manifest.versionVector, operations: [operation] }, { actorId: "agent-d", agentRunId: "d1", mode: "direct_commit", allowDirectCommit: true });
        expect(direct.operations.every(op => op.branchId === "main" && op.actorKind === "agent" && op.agentRunId === "d1")).toBe(true);
        expect(await writeChunkedPackageEnvelope(store)).toEqual(before);
        write.mockRestore();
        snapshot.mockRestore();
        await appendOps(store, direct.operations);
        const updated = await readSemanticChunk(store, selector);
        expect(kind === "xlsx" ? updated.cells![0]!.cell.value : flatten(updated.chunks[0]!.nodes).map(node => node.text ?? "").join(" ")).toContain("Agent 中文");
        const exported = await exportChunkedPackageToOffice(store, { verifyReopen: true });
        expect(exported.kind).toBe(kind);
        expect(detectOfficeKind(exported.bytes)).toBe(kind);
        const reopened = emptyChunkPackage(manifest.kind, manifest.documentId);
        await importOfficeToChunkedPackage(exported.bytes, reopened, { documentId: manifest.documentId });
        const reoutline = await readDocumentOutline(reopened);
        const afterNative = await readSemanticChunk(reopened, kind === "xlsx" ? { cells: { sheetId: reoutline.sheets![0]!.sheetId, row: 0, column: 0, rows: 1, columns: 1 } } : { chunkIds: [reoutline.chunks[0]!.chunkId] });
        expect(kind === "xlsx" ? afterNative.cells![0]!.cell.value : flatten(afterNative.chunks[0]!.nodes).map(node => node.text ?? "").join(" ")).toContain("Agent 中文");
        expect(kind === "xlsx" ? reoutline.sheets?.length : kind === "pptx" ? reoutline.slides?.length : reoutline.sections?.length).toBe(kind === "xlsx" ? outline.sheets?.length : kind === "pptx" ? outline.slides?.length : outline.sections?.length);
    });
    it("detects renamed native roots from bounded content-type metadata", async () => { expect(detectOfficeKind(new Uint8Array(await readFile(new URL("../../../examples/pptx/17-renamed-parts.pptx", import.meta.url))))).toBe("pptx"); });
    it("refuses malformed, oversized and mismatched archives without store writes", async () => { const store = emptyChunkPackage("document", "bad"), write = vi.spyOn(store, "writeManifest"), data = new Uint8Array(await readFile(new URL("../../../examples/docx/08-comments-revisions.docx", import.meta.url))); await expect(importOfficeToChunkedPackage(data, store, { documentId: "bad", maxInputBytes: 1 })).rejects.toBeInstanceOf(DocumentError); await expect(importOfficeToChunkedPackage(data, store, { documentId: "bad", kind: "xlsx" })).rejects.toBeInstanceOf(DocumentError); await expect(importOfficeToChunkedPackage(new Uint8Array(30), store, { documentId: "bad" })).rejects.toBeInstanceOf(DocumentError); expect(write).not.toHaveBeenCalled(); });
    it("rejects stale, unauthorized, invalid-node and partially invalid patches atomically", async () => { const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), node = flatten(slice.chunks[0]!.nodes).find(node => node.itemIds?.length && node.text)!, base = { documentId: outline.documentId, versionVector: outline.versionVector }, before = await writeChunkedPackageEnvelope(store), valid = { op: "replaceText" as const, nodeId: node.nodeId, from: 0, to: 0, text: "candidate" }; await expect(buildOpsFromAgentPatch(store, { ...base, versionVector: { unknown: 1 }, operations: [valid] }, { actorId: "a", agentRunId: "r" })).rejects.toMatchObject({ code: "RevisionConflict" }); await expect(buildOpsFromAgentPatch(store, { ...base, operations: [valid] }, { actorId: "a", agentRunId: "r", mode: "direct_commit" })).rejects.toBeInstanceOf(DocumentError); await expect(buildOpsFromAgentPatch(store, { ...base, operations: [valid, { ...valid, nodeId: "missing" }] }, { actorId: "a", agentRunId: "r" })).rejects.toBeInstanceOf(DocumentError); expect(await writeChunkedPackageEnvelope(store)).toEqual(before); });
    it("requires exact version-bound Word page mappings and keeps selected reads bounded", async () => { const store = await nativeStore("docx"), outline = await readDocumentOutline(store), read = vi.spyOn(store, "readChunk"); await expect(readSemanticChunk(store, { pageRange: { from: 0, to: 0 } })).rejects.toMatchObject({ code: "UnsupportedFeature" }); expect(read).not.toHaveBeenCalled(); const selected = await readSemanticChunk(store, { pageRange: { from: 0, to: 0 }, layout: { documentId: outline.documentId, versionVector: outline.versionVector, pages: [{ pageIndex: 0, chunkIds: [outline.chunks[0]!.chunkId] }] } }); expect(selected.chunks).toHaveLength(1); expect(read).toHaveBeenCalledTimes(1); await expect(readSemanticChunk(store, { pageRange: { from: 0, to: 0 }, layout: { documentId: outline.documentId, versionVector: { stale: 1 }, pages: [] } })).rejects.toMatchObject({ code: "RevisionConflict" }); });
    it("keeps ItemId identities exact across a direct text replacement", async () => { const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), node = flatten(slice.chunks[0]!.nodes).find(node => node.itemIds?.length && node.text)!, first = node.itemIds![0]!.start; const patch = await buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "replaceText", nodeId: node.nodeId, from: 0, to: 0, text: "new" }] }, { actorId: "agent", agentRunId: "r", mode: "direct_commit", allowDirectCommit: true }); await appendOps(store, patch.operations); const after = await readSemanticChunk(store, { nodeIds: [node.nodeId] }); expect(after.chunks[0]!.nodes[0]!.itemIds!.some(run => run.start.actor === first.actor && run.start.seq === first.seq)).toBe(true); });
    it("reads multi-MiB assets and enforces exact decoded envelope quotas", async () => {
        const store = emptyChunkPackage("document", "large-asset"), size = 4 * 1024 * 1024 + 1;
        const { sha256 } = await store.putAsset(new Uint8Array(size).fill(42), "image/png");
        const envelope = await writeChunkedPackageEnvelope(store);
        const total = Buffer.byteLength(envelope.manifestBase64, "base64") + Buffer.byteLength(JSON.stringify(envelope.tokens) + envelope.themeCss) + size;
        const restored = await readChunkedPackageEnvelope(envelope, total);
        expect(await restored.readRange(sha256, size - 1, 1)).toEqual(Uint8Array.of(42));
        await expect(readChunkedPackageEnvelope(envelope, total - 1)).rejects.toThrow(/byte budget/);
        for (const bytesBase64 of ["AB=", "AA=A", "A===", "AB C", "AA\n="])
            await expect(readChunkedPackageEnvelope({ ...envelope, assets: [{ ...envelope.assets[0]!, bytesBase64 }] })).rejects.toThrow(/Envelope binary/);
    });
    it("round-trips bounded explicit envelopes and rejects missing or tampered resources", async () => { const store = await nativeStore("docx"), envelope = await writeChunkedPackageEnvelope(store), copy = await readChunkedPackageEnvelope(envelope); expect(await readDocumentOutline(copy)).toEqual(await readDocumentOutline(store)); await expect(readChunkedPackageEnvelope({ ...envelope, chunks: [] })).rejects.toBeInstanceOf(DocumentError); await expect(readChunkedPackageEnvelope({ ...envelope, manifestBase64: "bad!" })).rejects.toBeInstanceOf(DocumentError); });
    it("reverses a direct Agent run using ordinary permanent-identity kernel operations", async () => { const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), node = flatten(slice.chunks[0]!.nodes).find(node => node.itemIds?.length && node.text)!, patch = await buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "replaceText", nodeId: node.nodeId, from: 0, to: 0, text: "AGENT" }] }, { actorId: "agent", agentRunId: "r", mode: "direct_commit", allowDirectCommit: true }), chunkId = outline.chunks[0]!.chunkId, base = (await store.readChunk(chunkId)).snapshot!, kernel = createDocumentKernel({ actorId: "host", allowDirectCommit: true }); kernel.loadChunk(decodeChunkSnapshot(base)); kernel.applyRemoteOps(patch.operations); expect(kernel.projectChunk(chunkId).text).toContain("AGENT"); kernel.revertAgentRun("r"); expect(kernel.projectChunk(chunkId).text).not.toContain("AGENT"); expect(encodeOpLogFrame(kernel.exportChunk(chunkId).operations as OpEnvelope[]).length).toBeGreaterThan(0); });
    it("rejects illegal formula references, style IDs, coordinates and structure without source writes", async () => {
        const store = await nativeStore("xlsx"), outline = await readDocumentOutline(store), sheetId = outline.sheets![0]!.sheetId, before = await writeChunkedPackageEnvelope(store);
        for (const cell of [{ value: null, formula: "=MissingSheet!A1" }, { value: null, formula: "=UnknownName+1" }, { value: 1, styleId: 99999 }])
            await expect(buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "cell", sheetId, row: 0, column: 0, cell }] }, { actorId: "agent", agentRunId: "invalid" })).rejects.toBeInstanceOf(DocumentError);
        await expect(readSemanticChunk(store, { cells: { sheetId, row: -1, column: 0, rows: 1, columns: 1 } })).rejects.toBeInstanceOf(DocumentError);
        expect(await writeChunkedPackageEnvelope(store)).toEqual(before);
    });
    it("rejects a Word target in another chunk and unknown patch fields", async () => {
        const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), node = flatten(slice.chunks[0]!.nodes).find(node => node.itemIds?.length && node.text)!;
        await expect(buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "replaceText", nodeId: node.nodeId, chunkId: "wrong-chunk", from: 0, to: 0, text: "x" }] }, { actorId: "agent", agentRunId: "bad-chunk" })).rejects.toBeInstanceOf(DocumentError);
        await expect(buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "replaceText", nodeId: node.nodeId, from: 0, to: 0, text: "x", unknown: 1 } as never] }, { actorId: "agent", agentRunId: "bad-shape" })).rejects.toBeInstanceOf(DocumentError);
    });
    it("returns exact rich-text marks and permanent run identities for an Agent's semantic context", async () => {
        const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), node = flatten(slice.chunks[0]!.nodes).find(node => node.itemIds?.length && node.text)!;
        const patch = await buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "formatText", nodeId: node.nodeId, from: 0, to: 1, format: { bold: true } }] }, { actorId: "agent", agentRunId: "rich", mode: "direct_commit", allowDirectCommit: true });
        await appendOps(store, patch.operations);
        const result = await readSemanticChunk(store, { nodeIds: [node.nodeId] }), current = result.chunks[0]!.nodes[0]!;
        expect(current.properties).toBeDefined();
        expect(current.marks?.some(mark => mark.key === "bold" && mark.value === true)).toBe(true);
        expect(current.runs?.some(run => run.marks.bold === true)).toBe(true);
        expect(current.itemIds).toEqual(node.itemIds);
    });
    it("keeps a host Buffer snapshot immutable while projecting a pending cell edit", async () => {
        const store = await nativeStore("xlsx"), outline = await readDocumentOutline(store), sheetId = outline.sheets![0]!.sheetId, id = outline.chunks[0]!.chunkId, snapshot = Buffer.from((await store.readChunk(id)).snapshot!), before = Buffer.from(snapshot), op = { opId: { actor: "test", seq: 1 }, clock: 999, chunkId: id, branchId: "main" as const, actorKind: "human" as const, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId, row: 0, column: 0, cell: { value: 1234567 } } } };
        const proxy = new Proxy(store, { get(target, key) { if (key === "readChunk")
                return async () => ({ snapshot, opLog: encodeOpLogFrame([op]) }); const value = Reflect.get(target, key); return typeof value === "function" ? value.bind(target) : value; } });
        const result = await readSemanticChunk(proxy, { cells: { sheetId, row: 0, column: 0, rows: 1, columns: 1 } });
        expect(result.cells![0]!.cell.value).toBe(1234567);
        expect(snapshot).toEqual(before);
    });
    it("reads a Workbook block lazily and enforces the raw chunk byte budget", async () => {
        const store = await nativeStore("xlsx"), outline = await readDocumentOutline(store), read = vi.spyOn(store, "readChunk"), result = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] });
        expect(result.cells!.length).toBeGreaterThan(0);
        expect(read).toHaveBeenCalledTimes(1);
        await expect(readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId], maxBytes: 1 })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    });
    it("returns a hierarchical Word outline without loading heading bodies", async () => {
        const store = await nativeStore("docx"), outline = await readDocumentOutline(store), slice = await readSemanticChunk(store, { chunkIds: [outline.chunks[0]!.chunkId] }), nodes = flatten(slice.chunks[0]!.nodes).filter(node => node.itemIds?.length && node.text).slice(0, 2), session = createWordKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
        expect(nodes).toHaveLength(2);
        await session.open();
        await session.setParagraphStyle(nodes[0]!.nodeId, "Heading1");
        await session.setParagraphStyle(nodes[1]!.nodeId, "Heading2");
        await session.flush();
        await session.dispose();
        const read = vi.spyOn(store, "readChunk"), result = await readDocumentOutline(store);
        expect(read).not.toHaveBeenCalled();
        expect(result.outlineTree?.[0]?.nodeId).toBe(nodes[0]!.nodeId);
        expect(result.outlineTree?.[0]?.children[0]?.nodeId).toBe(nodes[1]!.nodeId);
    });
    it("orders the slide outline and slide-index semantic selector by current CRDT position", async () => {
        const store = await nativeStore("pptx", "pptx/13-multi-slide.pptx"), session = createPresentationKernelSession({ actorId: "human", store, clientOptions: { inlineFallback: true } });
        await session.open();
        const slides = session.getSlides(), last = slides[slides.length - 1]!;
        await session.reorderSlide(last.chunkId, slides[0]!.chunkId);
        await session.flush();
        await session.dispose();
        const result = await readDocumentOutline(store);
        expect(result.slides![0]!.chunkId).toBe(last.chunkId);
        expect((await readSemanticChunk(store, { slideRange: { from: 0, to: 0 } })).chunks[0]!.chunkId).toBe(last.chunkId);
    });
    it("awaits explicit asynchronous XLSX reopen verification and never performs it by default", async () => {
        const store = await nativeStore("xlsx"), expected = new DocumentError("InvalidDocument", "reopen verification failed"), reopen = vi.spyOn(office, "importXlsxToChunkedPackage").mockImplementation(async () => { await Promise.resolve(); throw expected; });
        try { await exportChunkedPackageToOffice(store); expect(reopen).not.toHaveBeenCalled(); await expect(exportChunkedPackageToOffice(store, { verifyReopen: true })).rejects.toBe(expected); expect(reopen).toHaveBeenCalledTimes(1); } finally { reopen.mockRestore(); }
    });
    it("breaks equal-position slide ties identically across outline and semantic slideRange selectors", async () => {
        const store = await nativeStore("pptx", "pptx/13-multi-slide.pptx"), styles = await store.readStyles();
        const tokenPresentation = styles.tokens.presentation!;
        const data = tokenPresentation.data as unknown as { slides: Array<{ chunkId: string; position: string; deleted?: boolean }> };
        expect(data.slides.length).toBeGreaterThanOrEqual(2);
        const reordered = data.slides.map((slide, index) => ({ ...slide, position: index < 2 ? "0" : slide.position })).reverse();
        await store.writeStyles({ ...styles.tokens, presentation: { ...tokenPresentation, data: { ...data, slides: reordered } as typeof tokenPresentation.data } }, styles.themeCss);
        const outline = await readDocumentOutline(store), expected = outline.slides!.slice(0, 2).map(slide => slide.chunkId);
        expect(expected).toEqual([data.slides[0]!.chunkId, data.slides[1]!.chunkId].sort());
        expect((await readSemanticChunk(store, { slideRange: { from: 0, to: 1 } })).chunks.map(chunk => chunk.chunkId)).toEqual(expected);
    });

});
