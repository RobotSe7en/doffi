import { afterEach, expect, it, vi } from "vitest";
import { createPresentationKernelSession, createWordKernelSession, createWorkbookKernelSession, decodeOpLogFrame, decodeSyncFrame } from "@doffi/core";
import type { ChunkPackageStore } from "@doffi/core";
import * as digest from "../../../packages/core/dist/document/assets.js";
import { syntheticWordV3EditorStore } from "../../performance/stress/word-editor-benchmark.mjs";
import { readSemanticChunk, readDocumentOutline, buildOpsFromAgentPatch, validateAgentPatchForCommit } from "../../../packages/node/src/chunked/agent-bridge.js";
import type { SemanticNode } from "../../../packages/node/src/chunked/agent-bridge.js";
import { DetachedChunkStore } from "../../../packages/node/src/chunked/detached-store.js";
import { appendOps, nativeStore } from "../shared/v3-fixtures.js";

const clientOptions = { inlineFallback: true }, scoped = { concurrency: "scoped" } as const;
const agent = { actorId: "bot", agentRunId: "one" };
function flatten(nodes: readonly SemanticNode[]): SemanticNode[] { return nodes.flatMap(n => [n, ...flatten(n.children)]); }
afterEach(() => vi.restoreAllMocks());

it("Wave 0 scopes generation and commit to page 200 as a human edits page 1 and inserts a prefix during generation", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(200);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open({ initialChunkIds: ["s0.c0", "s0.c9"] });
    const read = await readSemanticChunk(store, { nodeIds: ["p199"] }, scoped);
    const patch = { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "replaceText", nodeId: "p199", from: 1, to: 2, text: "字" }] } as const;
    const options = { ...agent, ...scoped, scope: read.scope };
    await human.insertText("p0", 0, "人");
    await human.flush();
    await expect(buildOpsFromAgentPatch(store, patch, agent)).rejects.toMatchObject({ code: "RevisionConflict" });
    await expect(buildOpsFromAgentPatch(store, patch, { ...options, mode: "direct_commit" })).rejects.toMatchObject({ code: "InvalidOperation" });
    const hash = vi.spyOn(digest, "assetDigest"), original = store.readChunk.bind(store);
    const probe = vi.spyOn(store, "readChunk").mockImplementationOnce(async id => {
        const current = await original(id);
        await human.insertText("p199", 0, "前");
        // insertText already persists its delta. Explicit snapshot saves are outside this hot path.
        return current;
    });
    const result = await buildOpsFromAgentPatch(store, patch, { ...options, frames: "none" });
    expect(result).not.toHaveProperty("opLogFrame");
    expect(result).not.toHaveProperty("syncFrame");
    await validateAgentPatchForCommit(store, patch, options);
    expect(new Set(probe.mock.calls.map(([id]) => id))).toEqual(new Set(["s0.c9"]));
    expect(hash).not.toHaveBeenCalled();
    await appendOps(store, result.operations);
    await human.dispose();
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    await reviewer.open({ initialChunkIds: ["s0.c0", "s0.c9"] });
    await reviewer.acceptBranch("sug:one");
    expect(reviewer.getChunk("s0.c9")!.nodes.get("p199")!.text).toMatch(/^前中字 /);
    expect(reviewer.getChunk("s0.c0")!.nodes.get("p0")!.text).toMatch(/^人中文/);
    await reviewer.dispose();
});

it("Wave 0 rebases before generation and rejects partial replacement both at submission and at review", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(5);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open();
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const patch = { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "replaceText", nodeId: "p0", from: 0, to: 2, text: "改" }] } as const;
    const options = { ...agent, ...scoped, scope: read.scope };
    await human.insertText("p0", 0, "前");
    await human.flush();
    const result = await buildOpsFromAgentPatch(store, patch, { ...options, frames: "opLog" });
    expect(result).not.toHaveProperty("syncFrame");
    expect(decodeOpLogFrame(result.opLogFrame)).toEqual(result.operations);
    const removal = result.operations.find(op => op.payload.kind === "text-delete")!;
    expect(removal.condition?.spans?.[0]?.start).toEqual(read.chunks[0]!.nodes[0]!.itemIds![0]!.start);
    await human.replaceTextRanges([{ target: "p0", from: 2, to: 3, text: "人" }]);
    await human.flush();
    await expect(validateAgentPatchForCommit(store, patch, options)).rejects.toMatchObject({ code: "RevisionConflict" });
    await expect(buildOpsFromAgentPatch(store, patch, options)).rejects.toMatchObject({ code: "RevisionConflict" });
    await human.dispose();
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    await reviewer.open();
    await expect(reviewer.acceptBranch("sug:one")).rejects.toMatchObject({ code: "RevisionConflict" });
    expect(reviewer.getChunk("s0.c0")!.nodes.get("p0")!.text).toMatch(/^前中人/);
    await reviewer.rejectBranch("sug:one");
    await reviewer.dispose();
});

it("Wave 0 protects a later human object edit when reverting a direct PPT run and when reviewing a stale proposal", async () => {
    const store = await nativeStore("pptx"), { chunks } = await readDocumentOutline(store);
    const chunkId = chunks[0]!.chunkId;
    const view = await readSemanticChunk(store, { chunkIds: [chunkId] });
    const object = flatten(view.chunks[0]!.nodes).find(n => n.attributes["data-office-x"] !== undefined)!;
    const nodeId = object.nodeId, selection = { objects: { chunkId, nodeIds: [nodeId] } };
    const read = await readSemanticChunk(store, selection, scoped);
    const patch = { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "object", chunkId, nodeId, properties: { x: 123, y: 234 } }] } as const;
    const options = { ...agent, ...scoped, scope: read.scope };
    const direct = await buildOpsFromAgentPatch(store, patch, { ...options, mode: "direct_commit", allowDirectCommit: true, frames: "sync" });
    expect(direct).not.toHaveProperty("opLogFrame");
    expect(decodeSyncFrame(direct.syncFrame)).toMatchObject({ operations: direct.operations });
    await appendOps(store, direct.operations);
    const later = await readSemanticChunk(store, selection, scoped);
    const proposal = await buildOpsFromAgentPatch(store, { ...patch, versionVector: later.versionVector },
        { ...options, actorId: "other", agentRunId: "two", scope: later.scope });
    await appendOps(store, proposal.operations);
    const session = createPresentationKernelSession({ actorId: "human", clientOptions, store, allowDirectCommit: true });
    await session.open({ initialChunkIds: [chunkId] });
    await session.setObjectProperties({ chunkId, nodeId }, { x: 333 });
    await expect(session.acceptBranch("sug:two")).rejects.toMatchObject({ code: "RevisionConflict" });
    const probe = vi.spyOn(store, "readChunk"), snapshot = vi.spyOn(session.client, "exportChunkSnapshot");
    await session.revertAgentRun("one");
    const attributes = session.getSlide(chunkId)!.nodes.get(nodeId)!.attributes;
    expect(attributes["data-office-x"]).toBe("333");
    expect(attributes["data-office-y"]).toBe(object.attributes["data-office-y"]);
    expect(probe).not.toHaveBeenCalled();
    expect(snapshot).not.toHaveBeenCalled();
    await session.dispose();
});

it("Wave 0 scopes Excel to exact cell clocks, including blank cells and unrelated writes in the same tile", async () => {
    const store = await nativeStore("xlsx"), sheetId = (await readDocumentOutline(store)).sheets![0]!.sheetId;
    const read = await readSemanticChunk(store, { cells: { sheetId, row: 5, column: 3, rows: 1, columns: 1 } }, scoped);
    const patch = { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "cell", sheetId, row: 5, column: 3, cell: { value: 123 } }] } as const;
    const options = { ...agent, ...scoped, scope: read.scope };
    const human = createWorkbookKernelSession({ actorId: "human", store, clientOptions });
    await human.open();
    await human.setCell(sheetId, 5, 4, { value: 42 });
    await human.flush();
    const result = await buildOpsFromAgentPatch(store, patch, options);
    expect(decodeOpLogFrame(result.opLogFrame)).toEqual(result.operations);
    expect(decodeSyncFrame(result.syncFrame)).toMatchObject({ operations: result.operations });
    await human.applyRemoteOps(result.operations);
    await human.setCell(sheetId, 5, 3, { value: 456 });
    await human.flush();
    await expect(validateAgentPatchForCommit(store, patch, options)).rejects.toMatchObject({ code: "RevisionConflict" });
    await expect(human.acceptBranch("sug:one")).rejects.toMatchObject({ code: "RevisionConflict" });
    expect((await human.getCell(sheetId, 5, 3)).value).toBe(456);
    await human.rejectBranch("sug:one");
    await human.dispose();
});

it("Wave 0 reuses immutable style branches, isolates writes and projects a definition without body reads", async () => {
    const store = await nativeStore("xlsx"), shared = await store.readStyles();
    const source = vi.spyOn(store, "readStyles").mockResolvedValue(shared);
    const candidate = new DetachedChunkStore(store);
    expect((await candidate.readStyles()).tokens).toBe(shared.tokens);
    expect((await candidate.readStyles()).tokens).toBe(shared.tokens);
    await candidate.writeStyles({ ...shared.tokens }, "candidate");
    expect((await candidate.readStyles()).tokens).not.toBe(shared.tokens);
    expect(shared.themeCss).not.toBe("candidate");
    expect(source).toHaveBeenCalledTimes(1);
    const body = vi.spyOn(store, "readChunk");
    expect((await readSemanticChunk(store, { definition: { kind: "style", id: "0" } })).definition).toBeDefined();
    expect(body).not.toHaveBeenCalled();
});

it("Wave 0 scopes formatting by property and interval through acceptance", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open();
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const patch = { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "formatText", nodeId: "p0", from: 0, to: 2, format: { bold: true } }] } as const;
    const options = { ...agent, ...scoped, scope: read.scope };
    await human.formatText("p0", 0, 2, { italic: true });
    await human.formatText("p0", 3, 4, { bold: true });
    await human.flush();
    const result = await buildOpsFromAgentPatch(store, patch, options);
    await human.formatText("p0", 0, 1, { bold: false });
    await human.flush();
    await expect(validateAgentPatchForCommit(store, patch, options)).rejects.toMatchObject({ code: "RevisionConflict" });
    await human.dispose();
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    await reviewer.open();
    await expect(reviewer.acceptBranch("sug:one")).rejects.toMatchObject({ code: "RevisionConflict" });
    await reviewer.dispose();
});

it.each([
    ["suggestion_overlay", "甲乙", 2],
    ["direct_commit", "甲乙", 2],
    ["suggestion_overlay", "甲乙", 4],
    ["suggestion_overlay", "比原段落更长的一整段替换内容𠀀", 0],
] as const)("formats the result of a scoped %s replacement of two characters with %s (end %i)", async (mode, text, end) => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const to = end || text.length;
    const patch = { documentId: read.documentId, versionVector: read.versionVector, operations: [
        { op: "replaceText", nodeId: "p0", from: 0, to: 2, text },
        { op: "formatText", nodeId: "p0", from: 0, to, format: { bold: true } },
    ] } as const;
    const result = await buildOpsFromAgentPatch(store, patch, { ...agent, ...scoped, scope: read.scope, mode, allowDirectCommit: true });
    const mark = result.operations.find(op => op.payload.kind === "mark")!;
    expect(mark.condition?.spans?.reduce((total, span) => total + span.length, 0) ?? 0).toBe(to - text.length);
    expect(decodeOpLogFrame(result.opLogFrame)).toEqual(result.operations);
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store, allowDirectCommit: true });
    try {
        await reviewer.open();
        if (mode === "suggestion_overlay") await reviewer.acceptBranch("sug:one");
        const node = reviewer.getChunk("s0.c0")!.nodes.get("p0")!;
        expect(node.text).toBe(text + read.chunks[0]!.nodes[0]!.text!.slice(2));
        expect(node.runs!.filter(run => run.marks.bold).map(run => run.text).join("")).toBe(node.text!.slice(0, to));
    } finally { await reviewer.dispose(); }
});

it.each(["format", "replace"] as const)("protects old characters around a longer replacement against a concurrent %s at commit and review", async action => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open();
    await human.formatText("p0", 0, 4, { bold: true });
    await human.flush();
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const options = { ...agent, ...scoped, scope: read.scope };
    const patch = { documentId: read.documentId, versionVector: read.versionVector, operations: [
        { op: "replaceText", nodeId: "p0", from: 1, to: 2, text: "更长的内容" },
        { op: "formatText", nodeId: "p0", from: 2, to: 8, format: { bold: false } },
    ] } as const;
    await human.insertText("p0", 0, "前");
    await human.flush();
    const result = await buildOpsFromAgentPatch(store, patch, options);
    const mark = result.operations.find(op => op.payload.kind === "mark")!;
    expect(mark.condition?.marks).toHaveLength(1);
    expect(mark.condition?.spans).toMatchObject([{ length: 2 }]);
    if (action === "format") await human.formatText("p0", 4, 5, { bold: false });
    else await human.replaceText("p0", 4, 5, "改");
    await human.flush();
    await expect(validateAgentPatchForCommit(store, patch, options)).rejects.toMatchObject({ code: "RevisionConflict" });
    await human.dispose();
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    try {
        await reviewer.open();
        await expect(reviewer.acceptBranch("sug:one")).rejects.toMatchObject({ code: "RevisionConflict" });
        expect(reviewer.getChunk("s0.c0")!.nodes.get("p0")!.text).toMatch(/^前中文/);
    } finally { await reviewer.dispose(); }
});

it("rebases subsequent replacement and comment coordinates in patch order without persisting temporary identities", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open();
    await human.insertText("p0", 0, "前");
    await human.flush();
    await human.dispose();
    const patch = { documentId: read.documentId, versionVector: read.versionVector, operations: [
        { op: "replaceText", nodeId: "p0", from: 0, to: 2, text: "一二三四五六七八九十一二三四五六七" },
        { op: "replaceText", nodeId: "p0", from: 15, to: 17, text: "新尾" },
        { op: "wordComment", nodeId: "p0", from: 15, to: 17, body: "备注" },
        { op: "formatText", nodeId: "p0", from: 14, to: 19, format: { bold: true } },
    ] } as const;
    const result = await buildOpsFromAgentPatch(store, patch, { ...agent, ...scoped, scope: read.scope });
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    try {
        await reviewer.open();
        await reviewer.acceptBranch("sug:one");
        const view = reviewer.getChunk("s0.c0")!;
        expect(view.nodes.get("p0")!.text).toMatch(/^前一二三四五六七八九十一二三四五新尾 ABC/);
        expect(view.annotations[0]).toMatchObject({ body: "备注", range: { nodeId: "p0", from: 16, to: 18 } });
        expect(view.nodes.get("p0")!.runs!.filter(r => r.marks.bold).map(r => r.text).join("")).toBe("五新尾 A");
    } finally { await reviewer.dispose(); }
});

it("protects a prior insertion by the same actor when that actor formats new and existing text", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const first = await buildOpsFromAgentPatch(store, { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "replaceText", nodeId: "p0", from: 0, to: 0, text: "旧" }] },
        { ...agent, mode: "direct_commit", allowDirectCommit: true });
    await appendOps(store, first.operations);
    const next = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const result = await buildOpsFromAgentPatch(store, { documentId: next.documentId, versionVector: next.versionVector, operations: [
        { op: "replaceText", nodeId: "p0", from: 0, to: 0, text: "新" },
        { op: "formatText", nodeId: "p0", from: 0, to: 2, format: { bold: true } },
    ] }, { ...agent, ...scoped, agentRunId: "two", scope: next.scope });
    for (const op of result.operations.filter(op => op.payload.kind === "text-insert" || op.payload.kind === "mark"))
        expect(op.condition?.spans).toEqual([{ start: first.operations[0]!.opId, length: 1 }]);
});

it("accepts scoped Word insertion at the seam of removed characters", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    await human.open();
    await human.deleteText("p0", 1, 3);
    await human.flush();
    await human.dispose();
    const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
    const result = await buildOpsFromAgentPatch(store, { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "replaceText", nodeId: "p0", from: 1, to: 1, text: "新" }] }, { ...agent, ...scoped, scope: read.scope });
    await appendOps(store, result.operations);
    const reviewer = createWordKernelSession({ actorId: "reviewer", clientOptions, store });
    try {
        await reviewer.open();
        await reviewer.acceptBranch("sug:one");
        expect(reviewer.getChunk("s0.c0")!.nodes.get("p0")!.text).toMatch(/^中新ABC/);
    } finally { await reviewer.dispose(); }
});

it("accepts scoped PPT insertion at the seam of removed characters", async () => {
    const store = await nativeStore("pptx"), chunkId = (await readDocumentOutline(store)).chunks[0]!.chunkId;
    const slice = await readSemanticChunk(store, { chunkIds: [chunkId] });
    const node = flatten(slice.chunks[0]!.nodes).find(n => n.itemIds?.length && (n.text?.length ?? 0) >= 4)!;
    const nodeId = node.nodeId;
    const human = createPresentationKernelSession({ actorId: "human", clientOptions, store });
    await human.open({ initialChunkIds: [chunkId] });
    await human.deleteText({ chunkId, nodeId }, 1, 3);
    await human.flush();
    await human.dispose();
    const read = await readSemanticChunk(store, { objects: { chunkId, nodeIds: [nodeId] } }, scoped);
    const result = await buildOpsFromAgentPatch(store, { documentId: read.documentId, versionVector: read.versionVector,
        operations: [{ op: "replaceText", chunkId, nodeId, from: 1, to: 1, text: "新" }] }, { ...agent, ...scoped, scope: read.scope });
    await appendOps(store, result.operations);
    const reviewer = createPresentationKernelSession({ actorId: "reviewer", clientOptions, store });
    try {
        await reviewer.open({ initialChunkIds: [chunkId] });
        await reviewer.acceptBranch("sug:one");
        expect(reviewer.getSlide(chunkId)!.nodes.get(nodeId)!.text).toBe(node.text!.slice(0, 1) + "新" + node.text!.slice(3));
    } finally { await reviewer.dispose(); }
});

it("reviews a PPT replacement and format spanning its newly generated and original text", async () => {
    const store = await nativeStore("pptx"), chunkId = (await readDocumentOutline(store)).chunks[0]!.chunkId;
    const slice = await readSemanticChunk(store, { chunkIds: [chunkId] });
    const node = flatten(slice.chunks[0]!.nodes).find(n => n.itemIds?.length && (n.text?.length ?? 0) >= 4)!;
    const nodeId = node.nodeId, selector = { objects: { chunkId, nodeIds: [nodeId] } };
    const read = await readSemanticChunk(store, selector, scoped);
    const result = await buildOpsFromAgentPatch(store, { documentId: read.documentId, versionVector: read.versionVector,
        operations: [
            { op: "replaceText", chunkId, nodeId, from: 1, to: 2, text: "修改" },
            { op: "formatText", chunkId, nodeId, from: 0, to: 4, format: { bold: true } },
        ] }, { ...agent, ...scoped, scope: read.scope });
    const mark = result.operations.find(op => op.payload.kind === "mark")!;
    expect(mark.condition?.spans).toMatchObject([{ length: 1 }, { length: 1 }]);
    await appendOps(store, result.operations);
    const reviewer = createPresentationKernelSession({ actorId: "reviewer", clientOptions, store });
    try {
        await reviewer.open({ initialChunkIds: [chunkId] });
        await reviewer.acceptBranch("sug:one");
        await reviewer.flush();
        const edited = (await readSemanticChunk(store, selector)).chunks[0]!.nodes[0]!;
        expect(edited.text).toBe(node.text!.slice(0, 1) + "修改" + node.text!.slice(2));
        expect(edited.marks).toContainEqual({ key: "bold", from: 0, to: 4, value: true });
    } finally { await reviewer.dispose(); }
});

it("rechecks source deltas written while generating a scoped patch even if the manifest vector is unchanged", async () => {
    const store: ChunkPackageStore = await syntheticWordV3EditorStore(1);
    const human = createWordKernelSession({ actorId: "human", clientOptions, store });
    try {
        await human.open();
        const read = await readSemanticChunk(store, { nodeIds: ["p0"] }, scoped);
        const original = store.readChunk.bind(store);
        vi.spyOn(store, "readChunk").mockImplementationOnce(async id => {
            const current = await original(id);
            await human.deleteText("p0", 1, 2);
            return current;
        });
        const result = buildOpsFromAgentPatch(store, { documentId: read.documentId, versionVector: read.versionVector,
            operations: [{ op: "replaceText", nodeId: "p0", from: 0, to: 2, text: "修改" }] }, { ...agent, ...scoped, scope: read.scope });
        await expect(result).rejects.toMatchObject({ code: "RevisionConflict" });
        expect((await readDocumentOutline(store)).versionVector).toEqual(read.versionVector);
    } finally { await human.dispose(); }
});
