import { describe, expect, it, vi } from "vitest";
import { ColumnarWorkbookStore, decodeWorkbookTile, encodeWorkbookTile, InMemoryWorkbookChunkStore, createInitialChunkSnapshotBuilder, createDocumentKernel, encodeChunkSnapshot, decodeChunkSnapshot, encodeOpLogFrame, decodeOpLogFrame, decodeChunkManifest, createWorkbookKernelSession, readWorkbookV3Styles, DocumentError } from "@doffi/core";
import type { WorkbookSharedData } from "@doffi/core";
import * as digest from "../../../packages/core/dist/document/assets.js";
import { mergeOpLogs, compactChunkSnapshot } from "../../../packages/node/src/chunked/compaction.js";
import { buildOpsFromAgentPatch, readSemanticChunk, readDocumentOutline } from "../../../packages/node/src/chunked/agent-bridge.js";
import { nativeStore, appendOps } from "../shared/v3-fixtures.js";
describe("Node v3 pure merge and confirmed compaction", () => {
    it("carries the compacted base clock to the store without changing the public merge shape", async () => {
        const store = await nativeStore("docx"), [chunkId] = Object.keys(decodeChunkManifest(await store.readManifest()).chunkIndex);
        const builder = createInitialChunkSnapshotBuilder({ chunkId: chunkId!, actorId: "import", clock: 700 });
        builder.appendText("clock");
        const bytes = encodeChunkSnapshot(builder.build());
        const result = mergeOpLogs(bytes, []);
        expect(Object.keys(result).sort()).toEqual(["retainedOperations", "snapshotBytes", "versionVector"]);
        expect(result.snapshotBytes).toEqual(bytes);
        await store.commitChunkSnapshot(chunkId!, bytes, 1);
        const commit = vi.spyOn(store, "commitChunkSnapshot");
        await compactChunkSnapshot(store, {}, { chunkIds: [chunkId!] });
        expect(commit).toHaveBeenCalledWith(chunkId, expect.any(Uint8Array), 700);
    });
    it("merges disordered duplicate text/tree envelopes deterministically", () => { const author = createDocumentKernel({ actorId: "a" }), empty = encodeChunkSnapshot({ formatVersion: 3, chunkId: "c", operations: [], versionVector: {} }), a = author.createLocalOp("c", { kind: "text-insert", left: null, right: null, text: "abc" }); author.applyLocalOps([a]); const b = author.createLocalOp("c", { kind: "text-delete", spans: [{ start: { actor: "a", seq: 2 }, length: 1 }] }), node = author.createLocalOp("c", { kind: "tree-create", nodeId: "p", parentId: null, position: "0", nodeKind: "paragraph" }), frames = [encodeOpLogFrame([b, node]), encodeOpLogFrame([a]), encodeOpLogFrame([a, b])], first = mergeOpLogs(empty, frames), second = mergeOpLogs(empty, [frames[2]!, frames[1]!, frames[0]!]); const k1 = createDocumentKernel({ actorId: "read" }), k2 = createDocumentKernel({ actorId: "read" }); k1.loadChunk(decodeChunkSnapshot(first.snapshotBytes)); k2.loadChunk(decodeChunkSnapshot(second.snapshotBytes)); expect(k1.projectChunk("c")).toEqual(k2.projectChunk("c")); expect(k1.projectChunk("c").text).toBe("ac"); expect(first.versionVector).toEqual(second.versionVector); });
    it("preserves gaps and rejects operation-identity conflicts", () => { const empty = encodeChunkSnapshot({ formatVersion: 3, chunkId: "c", operations: [], versionVector: {} }), op = { opId: { actor: "a", seq: 2 }, clock: 1, chunkId: "c", branchId: "main" as const, actorKind: "human" as const, payload: { kind: "map-set" as const, nodeId: "n", key: "x", value: 1 } }; expect(mergeOpLogs(empty, [encodeOpLogFrame([op])]).versionVector.a ?? 0).toBe(0); expect(() => mergeOpLogs(empty, [encodeOpLogFrame([op, { ...op, payload: { ...op.payload, value: 2 } }])])).toThrow(DocumentError); });
    it("retains permanent identity skeletons and unconfirmed tail envelopes", () => { const k = createDocumentKernel({ actorId: "a" }), a = k.createLocalOp("c", { kind: "text-insert", left: null, right: null, text: "abc" }); k.applyLocalOps([a]); const b = k.createLocalOp("c", { kind: "text-delete", spans: [{ start: { actor: "a", seq: 2 }, length: 1 }] }), late = { ...b, opId: { actor: "b", seq: 1 }, clock: 99, payload: { kind: "text-insert" as const, left: { actor: "a", seq: 2 }, right: { actor: "a", seq: 3 }, text: "L" } }, merged = mergeOpLogs(encodeChunkSnapshot({ formatVersion: 3, chunkId: "c", operations: [], versionVector: {} }), [encodeOpLogFrame([late, b, a])], { confirmedVector: { a: 4 } }), snap = decodeChunkSnapshot(merged.snapshotBytes); expect(snap.stateCheckpoint?.text?.runs.some(run => snap.stateCheckpoint!.actors[run.start[0]] === "a")).toBe(true); expect(merged.retainedOperations).toEqual([late]); const reopened = createDocumentKernel({ actorId: "read" }); reopened.loadChunk(snap); reopened.applyRemoteOps(merged.retainedOperations); expect(reopened.projectChunk("c").text).toContain("L"); });
    it("compacts one text chunk at exactly one digest boundary and retains unconfirmed delta", async () => { const store = await nativeStore("docx"), outline = await readDocumentOutline(store), id = outline.chunks[0]!.chunkId, original = (await store.readChunk(id)).snapshot!, k = createDocumentKernel({ actorId: "human" }); k.loadChunk(decodeChunkSnapshot(original)); const op = k.createLocalOp(id, { kind: "map-set", nodeId: "probe", key: "x", value: 1 }); await appendOps(store, [op]); const hash = vi.spyOn(digest, "assetDigest"); await compactChunkSnapshot(store, outline.versionVector, { chunkIds: [id] }); expect(hash).toHaveBeenCalledTimes(1); hash.mockRestore(); expect(decodeOpLogFrame((await store.readChunk(id)).opLog!)).toContainEqual(op); await expect(compactChunkSnapshot(store, { notReceived: 9 }, { chunkIds: [id] })).rejects.toMatchObject({ code: "RevisionConflict" }); });
    it("merges new Tile strings/formulas and compacts then reopens current values", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), outline = await readDocumentOutline(store), sheetId = outline.sheets![0]!.sheetId, patch = await buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "cell", sheetId, row: 0, column: 0, cell: { value: "new string" } }, { op: "cell", sheetId, row: 0, column: 1, cell: { value: null, formula: "=2+3" } }] }, { actorId: "agent", agentRunId: "run", mode: "direct_commit", allowDirectCommit: true });
        await appendOps(store, patch.operations);
        const manifest = decodeChunkManifest(await store.readManifest()), id = patch.operations[0]!.chunkId, source = await store.readChunk(id), styles = await store.readStyles(), shared = readWorkbookV3Styles(styles.tokens), a = mergeOpLogs(source.snapshot!, [source.opLog!], { chunkId: id, workbook: shared, versionVector: outline.versionVector }), b = mergeOpLogs(source.snapshot!, [source.opLog!, source.opLog!], { chunkId: id, workbook: shared, versionVector: outline.versionVector });
        expect(a.snapshotBytes).toEqual(b.snapshotBytes);
        expect(a.workbook!.strings).toContain("new string");
        const hash = vi.spyOn(digest, "assetDigest");
        await compactChunkSnapshot(store, manifest.versionVector, { chunkIds: [id] });
        expect(hash).toHaveBeenCalledTimes(1);
        hash.mockRestore();
        const session = createWorkbookKernelSession({ actorId: "read", store, allowDirectCommit: true, clientOptions: { inlineFallback: true } });
        try {
            await session.open();
            expect((await session.getCell(sheetId, 0, 0)).value).toBe("new string");
            expect((await session.getCell(sheetId, 0, 1)).formula).toBe("=2+3");
            expect((await session.getCell(sheetId, 0, 1)).value).toBe(5);
        }
        finally {
            await session.dispose();
        }
    });
    it("keeps unconfirmed Tile strings and suggestion frames in their tail", async () => { const store = await nativeStore("xlsx"), outline = await readDocumentOutline(store), sheetId = outline.sheets![0]!.sheetId, patch = await buildOpsFromAgentPatch(store, { documentId: outline.documentId, versionVector: outline.versionVector, operations: [{ op: "cell", sheetId, row: 0, column: 0, cell: { value: "pending" } }] }, { actorId: "agent", agentRunId: "pending" }); await appendOps(store, patch.operations); await compactChunkSnapshot(store, outline.versionVector, { chunkIds: [patch.operations[0]!.chunkId] }); expect(decodeOpLogFrame((await store.readChunk(patch.operations[0]!.chunkId)).opLog!)).toEqual(patch.operations); const read = await readSemanticChunk(store, { cells: { sheetId, row: 0, column: 0, rows: 1, columns: 1 } }); expect(read.cells![0]!.cell.value).not.toBe("pending"); });
    it("converges Tile string pools and formula directory after a losing formula is replaced", async () => {
        const store = await nativeStore("xlsx", "xlsx/01-values-text.xlsx"), outline = await readDocumentOutline(store), sheetId = outline.sheets![0]!.sheetId, id = outline.chunks[0]!.chunkId, source = (await store.readChunk(id)).snapshot!, shared = readWorkbookV3Styles((await store.readStyles()).tokens);
        const base = { chunkId: id, branchId: "main" as const, actorKind: "human" as const }, a = { ...base, opId: { actor: "a", seq: 1 }, clock: 1, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId, row: 0, column: 0, cell: { value: null, formula: "=2+2" } } } }, b = { ...base, opId: { actor: "b", seq: 1 }, clock: 2, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId, row: 0, column: 0, cell: { value: "winner" } } } }, c = { ...base, opId: { actor: "c", seq: 1 }, clock: 3, payload: { kind: "map-set" as const, nodeId: "1.0", key: "cell", value: { sheetId, row: 1, column: 0, cell: { value: "second" } } } };
        const first = mergeOpLogs(source, [encodeOpLogFrame([c, b, a])], { chunkId: id, workbook: shared }), second = mergeOpLogs(source, [encodeOpLogFrame([a, c, b, b])], { chunkId: id, workbook: shared });
        expect(first.snapshotBytes).toEqual(second.snapshotBytes);
        expect(first.workbook!.strings).toEqual(second.workbook!.strings);
        expect(first.workbook!.formulaIndex?.some(formula => formula.sheetId === sheetId && formula.row === 0 && formula.column === 0)).toBe(false);
        const model = new ColumnarWorkbookStore(first.workbook!);
        model.tiles.set(id, decodeWorkbookTile(first.snapshotBytes));
        expect(model.getCell(sheetId, 0, 0).value).toBe("winner");
    });
    it("never mutates Buffer or misaligned byte-view snapshots supplied to pure Tile merge", async () => {
        const store = await nativeStore("xlsx"), outline = await readDocumentOutline(store), id = outline.chunks[0]!.chunkId, snapshot = (await store.readChunk(id)).snapshot!, shared = readWorkbookV3Styles((await store.readStyles()).tokens), sheetId = outline.sheets![0]!.sheetId, op = { opId: { actor: "test", seq: 1 }, clock: 999, chunkId: id, branchId: "main" as const, actorKind: "human" as const, payload: { kind: "map-set" as const, nodeId: "0.0", key: "cell", value: { sheetId, row: 0, column: 0, cell: { value: 1234567 } } } };
        const buffer = Buffer.from(snapshot), before = Buffer.from(buffer);
        mergeOpLogs(buffer, [encodeOpLogFrame([op])], { chunkId: id, workbook: shared });
        expect(buffer).toEqual(before);
        const outer = new Uint8Array(snapshot.length + 2);
        outer.set(snapshot, 1);
        const view = outer.subarray(1, outer.length - 1), original = outer.slice();
        mergeOpLogs(view, [encodeOpLogFrame([op])], { chunkId: id, workbook: shared });
        expect(outer).toEqual(original);
    });
    it("compacts multiple workbook tiles with one writeStyles call and no post-commit readChunk when zero operations are retained", async () => {
        const sheetId = "s", shared: WorkbookSharedData = { sheets: [{ sheetId, name: "Sheet1", rowCount: 600, columnCount: 20, tileIds: ["s.t0.0", "s.t1.0"] }], strings: [""], styles: [null], dateSystem: "1900" }, engine = new ColumnarWorkbookStore(shared);
        engine.setCell(sheetId, 0, 0, { value: "initial-0" });
        engine.setCell(sheetId, 300, 0, { value: "initial-1" });
        const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "multi-tile-compact", kind: "workbook", outline: [], chunkIndex: { "s.t0.0": { snapshotPath: "chunks/s.t0.0.snap.bin" }, "s.t1.0": { snapshotPath: "chunks/s.t1.0.snap.bin" } }, assetIndex: {}, versionVector: {} });
        await store.writeStyles({ colors: {}, fonts: {}, styles: {}, numbering: {}, workbook: { format: "doffi-workbook-chunks", version: 1, data: { ...shared, strings: engine.strings.snapshot(), styles: engine.styles.snapshot() } as never } }, "");
        for (const [id, tile] of engine.tiles) await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
        const outline = await readDocumentOutline(store);
        const patch = await buildOpsFromAgentPatch(store, {
            documentId: outline.documentId,
            versionVector: outline.versionVector,
            operations: [
                { op: "cell", sheetId, row: 0, column: 0, cell: { value: "multi-tile-0" } },
                { op: "cell", sheetId, row: 300, column: 0, cell: { value: "multi-tile-1" } }
            ]
        }, { actorId: "agent", agentRunId: "multi-tile", mode: "direct_commit", allowDirectCommit: true });
        await appendOps(store, patch.operations);
        const manifest = decodeChunkManifest(await store.readManifest()), chunkIds = [...new Set(patch.operations.map(op => op.chunkId))];
        expect(chunkIds).toHaveLength(2);
        const readSpy = vi.spyOn(store, "readChunk"), stylesSpy = vi.spyOn(store, "writeStyles");
        try {
            await compactChunkSnapshot(store, manifest.versionVector, { chunkIds });
            expect(stylesSpy.mock.calls.length).toBeLessThanOrEqual(1);
            for (const id of chunkIds) {
                expect(readSpy.mock.calls.filter(([chunkId]) => chunkId === id)).toHaveLength(1);
            }
        } finally {
            readSpy.mockRestore();
            stylesSpy.mockRestore();
        }
        const session = createWorkbookKernelSession({ actorId: "read-multi", store, allowDirectCommit: true, clientOptions: { inlineFallback: true } });
        try {
            await session.open();
            expect((await session.getCell(sheetId, 0, 0)).value).toBe("multi-tile-0");
            expect((await session.getCell(sheetId, 300, 0)).value).toBe("multi-tile-1");
        } finally {
            await session.dispose();
        }
    });
});

it.each([false, true])("merges compensated Excel styles across a confirmed frontier (snapshot %s)", async precompact => {
    const store = await nativeStore("xlsx", "xlsx/02-styles-dates.xlsx");
    const session = createWorkbookKernelSession({ actorId: "writer", store, clientOptions: { inlineFallback: true } });
    await session.open();
    const sheet = session.getStyles().workbook.sheets[0]!, id = sheet.tileIds[0]!, at = { row: 0, column: 0 };
    const before = await session.getCell(sheet.sheetId, 0, 0);
    await session.formatRanges([{ sheetId: sheet.sheetId, from: at, to: at }], { color: "#123456" });
    await session.flush();
    const confirmed = session.getManifest().versionVector;
    if (precompact) await compactChunkSnapshot(store, confirmed);
    await session.undo(); await session.flush();
    const data = await store.readChunk(id);
    const merged = mergeOpLogs(data.snapshot!, [data.opLog!], { workbook: session.getStyles().workbook, chunkId: id, confirmedVector: confirmed });
    expect(merged.retainedOperations.some(op => op.payload.kind === "map-set" && op.payload.key === "cell" && op.opId.seq > confirmed.writer!)).toBe(true);
    await compactChunkSnapshot(store, confirmed);
    await compactChunkSnapshot(store, session.getManifest().versionVector);
    await session.dispose();
    const next = createWorkbookKernelSession({ actorId: "reader", store, clientOptions: { inlineFallback: true } });
    await next.open();
    expect(await next.getCell(sheet.sheetId, 0, 0)).toEqual(before);
    await next.dispose();
});

it("preserves the pre-agent value through confirmed compaction after its style is retired", async () => {
    const source = await nativeStore("xlsx"), store = await nativeStore("xlsx");
    const clientOptions = { inlineFallback: true };
    const author = createWorkbookKernelSession({ actorId: "writer", store: source, clientOptions });
    const editor = createWorkbookKernelSession({ actorId: "editor", store, clientOptions });
    await author.open(); await editor.open();
    const sheet = author.getStyles().workbook.sheets[0]!, sheetId = sheet.sheetId, id = sheet.tileIds[0]!;
    const at = { row: 0, column: 0 };
    await author.formatRanges([{ sheetId, from: at, to: at }], { color: "#123456" });
    await author.flush();
    const styleId = (await author.getCell(sheetId, 0, 0)).styleId!;
    await editor.applyRemoteOps(decodeOpLogFrame((await source.readChunk(id)).opLog!));
    await editor.setCell(sheetId, 1, 0, { value: 100, styleId });
    await editor.flush(); await editor.dispose();
    const agent = createWorkbookKernelSession({ actorId: "robot", actorKind: "agent", allowDirectCommit: true, store, clientOptions });
    await agent.open();
    await agent.setCell(sheetId, 1, 0, { value: 200 }, { branchId: "main", agentRunId: "update" });
    await author.undo(); await author.flush(); await author.dispose();
    await agent.applyRemoteOps(decodeOpLogFrame((await source.readChunk(id)).opLog!));
    await agent.flush();
    const confirmed = agent.getManifest().versionVector;
    await agent.dispose();
    await compactChunkSnapshot(store, confirmed);
    const reader = createWorkbookKernelSession({ actorId: "reader", store, clientOptions });
    await reader.open();
    expect(await reader.getCell(sheetId, 1, 0)).toEqual({ value: 200 });
    await reader.revertAgentRun("update");
    expect(await reader.getCell(sheetId, 1, 0)).toEqual({ value: 100 });
    await reader.flush();
    expect(reader.getStyles().workbook.retiredAgentStyles).toBeUndefined();
    await reader.dispose();
});

it("does not fold a confirmed move across an earlier unconfirmed move in a separate delta", () => {
    const builder = createInitialChunkSnapshotBuilder({ actorId: "seed", chunkId: "c" });
    for (const id of ["a", "b"]) builder.addTreeNode(id, null, id, "p");
    const base = builder.build();
    const move = (actor: string, clock: number, nodeId: string, parentId: string) => ({
        chunkId: "c", actorKind: "human", branchId: "main", clock, opId: { actor, seq: 1 },
        payload: { kind: "tree-move", nodeId, parentId, position: nodeId },
    } as const);
    const first = move("offline", 2, "a", "b"), last = move("online", 3, "b", "a");
    const result = mergeOpLogs(encodeChunkSnapshot(base), [encodeOpLogFrame([last]), encodeOpLogFrame([first])],
        { confirmedVector: { seed: 2, online: 1 } });
    expect(result.retainedOperations).toEqual([first]);
    expect(result.versionVector).toEqual({ seed: 2, online: 1 });
    const kernel = createDocumentKernel({ actorId: "reader" });
    kernel.loadChunk(decodeChunkSnapshot(result.snapshotBytes));
    kernel.applyRemoteOps(result.retainedOperations);
    expect(kernel.projectChunk("c").nodes.map(n => [n.nodeId, n.parentId])).toEqual([["a", "b"], ["b", null]]);
});
