import { afterEach, describe, expect, it, vi } from "vitest";
import { createPresentationSource } from "../../../packages/core/src/presentation/create-presentation.js";
import { openDocument } from "../../../packages/core/src/document-model.js";
import { createPresentationChunkPlan, createPresentationKernelSession, assemblePresentationPackage, presentationPositionBetween } from "../../../packages/core/src/presentation/index.js";
import { InMemoryChunkStore, InMemorySyncRelay } from "../../../packages/core/src/chunk-package/memory-store.js";
import { encodeChunkSnapshot, decodeChunkManifest } from "../../../packages/core/src/chunk-package/codec.js";
import { decodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
import * as digest from "../../../packages/core/src/document/assets.js";
import type { PresentationChunkPlan } from "../../../packages/core/src/presentation/index.js";
afterEach(() => vi.restoreAllMocks());
function plan(slides = 3, firstText?: string): PresentationChunkPlan {
    const files = new Map(createPresentationSource({ documentId: "presentation-v3" }));
    const metadata = JSON.parse(new TextDecoder().decode(files.get("metadata.json")!));
    metadata.presentation.slides = Array.from({ length: slides }, (_, i) => ({ slideId: `slide-${i}`, rootNodeId: `root-${i}`, layoutId: "layout-blank" }));
    metadata.presentation.objects.push(...Array.from({ length: slides }, (_, i) => ({ kind: "text", nodeId: `box-${i}` })));
    const html = new TextDecoder().decode(files.get("content.html")!).replace(/<section data-node-id="slide-root-1"[\s\S]*?<\/section>/, Array.from({ length: slides }, (_, i) => `<section data-node-id="root-${i}" data-office-kind="slide" data-office-story="slide"><div data-node-id="box-${i}" data-office-kind="text" data-office-x="10" data-office-y="20" data-office-width="300" data-office-height="100"><p data-node-id="p-${i}"><span data-node-id="run-${i}">中文A𠀀-${i}</span></p></div></section>`).join(""));
    files.set("metadata.json", new TextEncoder().encode(JSON.stringify(metadata)));
    files.set("content.html", new TextEncoder().encode(firstText === undefined ? html : html.replace("中文A𠀀-0", firstText)));
    return createPresentationChunkPlan(openDocument(files, { kind: "presentation" }));
}
async function store(source = plan()): Promise<InMemoryChunkStore> { const result = new InMemoryChunkStore(source.manifest); await result.writeStyles(source.styles.tokens, source.styles.themeCss); for (const snapshot of source.snapshots)
    await result.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock))); return result; }
const session = (target: InMemoryChunkStore, actorId = "human") => createPresentationKernelSession({ actorId, store: target, clientOptions: { inlineFallback: true } });
describe("presentation v3 independent slide state", () => {
    it("publishes definition impact from the catalog without reading cold slides, including history and reopen", async () => {
        const target = await store(plan(500)), read = vi.spyOn(target, "readChunk"), s = session(target);
        await s.open();
        await s.loadSlide(231);
        const hits: boolean[][] = [];
        s.onDefinitionsChange(affects => hits.push([affects("slide.0"), affects("slide.231"), affects("slide.499")]));
        const size = { unit: "pt", width: 720, height: 540 } as const;
        const original = s.getStyles().presentation.metadata.presentation.size;
        await s.editDefinition("slide.231", { kind: "size", size });
        expect(s.getStyles().presentation.metadata.presentation.size).toEqual(size);
        await s.undo();
        expect(s.getStyles().presentation.metadata.presentation.size).toEqual(original);
        await s.redo();
        expect(hits).toEqual(Array.from({length: 3}, () => [true, true, true]));
        const theme = { kind: "theme", themeId: "theme-default", colors: { accent1: "#cffede" }, fonts: { "major-ascii": "Georgia" } } as const;
        expect(s.definitionImpact(theme)).toHaveLength(500);
        await s.editDefinition("slide.231", theme);
        expect(s.getStyles().themeCss).toContain("--office-theme-accent1:#cffede");
        await expect(s.editDefinition("slide.231", { ...theme, colors: { accent1: "url(evil)" } })).rejects.toThrow();
        expect(read.mock.calls.map(call => call[0])).toEqual(["slide.0", "slide.231"]);
        await s.flush();
        await s.dispose();
        read.mockClear();
        const reopened = session(target, "reopened");
        await reopened.open();
        expect(reopened.getStyles().presentation.metadata.presentation.size).toEqual(size);
        expect(reopened.getStyles().themeCss.match(/--office-theme-accent1:#cffede/g)).toHaveLength(1);
        expect(read.mock.calls.map(call => call[0])).toEqual(["slide.0"]);
        await reopened.dispose();
    });
    it("opens only manifest/styles/slide zero and sends original cold snapshot bytes to the client", async () => {
        const target = await store(), read = vi.spyOn(target, "readChunk"), media = vi.spyOn(target, "readRange"), s = session(target), load = vi.spyOn(s.client, "loadChunk"), sha = vi.spyOn(digest, "assetDigest");
        await s.open();
        expect(read.mock.calls.map(c => c[0])).toEqual(["slide.0"]);
        expect(s.loadedChunkIds).toEqual(["slide.0"]);
        const raw = await target.readChunk("slide.2");
        read.mockResolvedValueOnce(raw);
        await s.loadSlide(2);
        expect(load.mock.calls[1]![1]).toBe(raw.snapshot);
        expect(media).not.toHaveBeenCalled();
        expect(sha).not.toHaveBeenCalled();
        await s.dispose();
    });
    it("edits geometry and exact UTF-16, compensates history, and persists only at explicit flush", async () => {
        const target = await store(), s = session(target);
        await s.open();
        const sha = vi.spyOn(digest, "assetDigest"), object = { chunkId: "slide.0", nodeId: "box-0" };
        await s.moveObject(object, 40, 60);
        await s.insertText(object, 2, "人类");
        await s.formatText(object, 2, 4, { bold: true, ascii: '"Arial"', hAnsi: '"Arial"', eastAsia: '"宋体"', cs: '"Arial"' });
        expect(s.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("中文人类A𠀀-0");
        expect(s.getSlide("slide.0")!.nodes.get("box-0")!.properties.x).toBe(40);
        await s.undo();
        await s.undo();
        expect(s.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("中文A𠀀-0");
        await s.redo();
        expect(sha).not.toHaveBeenCalled();
        await s.flush();
        expect(sha).toHaveBeenCalledTimes(1);
        await s.dispose();
        const reopened = session(target, "reopened");
        await reopened.open();
        expect(reopened.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("中文人类A𠀀-0");
        await reopened.dispose();
    });
    it("retains source markup, shared theme/master/layout and source identity through assembly", async () => { const target = await store(), s = session(target); await s.open(); await s.ensureChunksLoaded(["slide.1", "slide.2"]); const output = assemblePresentationPackage("presentation-v3", s.getStyles(), s.loadedChunkIds.map(id => s.getSlide(id)!)), model = openDocument(output, { kind: "presentation" }); expect(model.snapshot().metadata.presentation!.slides).toHaveLength(3); expect(model.getNode("box-2")!.text).toBe("中文A𠀀-2"); expect(model.snapshot().metadata.presentation!.layouts.length).toBeGreaterThan(0); await s.dispose(); });
    it("keeps ASCII fractional order collision free through 100 repeated insertions", () => { let upper = presentationPositionBetween(); const keys: string[] = []; for (let i = 0; i < 100; i++) {
        const next = presentationPositionBetween(undefined, upper);
        expect(next < upper).toBe(true);
        expect(next).toMatch(/^[!-~]+$/);
        expect(next.endsWith("!")).toBe(false);
        keys.push(next);
        upper = next;
    } expect(new Set(keys).size).toBe(100); });
    it("adds, duplicates, reorders and deletes pages without hot digests, and reopens current pages", async () => { const target = await store(), s = session(target); await s.open(); const sha = vi.spyOn(digest, "assetDigest"), created = await s.addSlide({ name: "Added" }); await s.insertTextBox(created, "新增", { x: 1, y: 2, width: 100, height: 50 }); const copied = await s.duplicateSlide("slide.0"); await s.reorderSlide(copied, "slide.0"); expect(s.getSlides()[0]!.chunkId).toBe(copied); await s.deleteSlide(created); await s.undo(); expect(s.getSlides()).toHaveLength(5); expect(sha).not.toHaveBeenCalled(); await s.flush(); await s.dispose(); const again = session(target); await again.open(); expect(again.getSlides()).toHaveLength(5); expect(decodeChunkManifest(await target.readManifest()).chunkIndex[copied]).toBeDefined(); await again.dispose(); });
    it("rejects malformed uploads before putAsset and supports permanent annotations", async () => { const target = await store(), s = session(target); await s.open(); const put = vi.spyOn(target, "putAsset"); await expect(s.insertImage("slide.0", new Uint8Array([1, 2, 3]), "image/png", { x: 0, y: 0, width: 100, height: 100 })).rejects.toThrow(); expect(put).not.toHaveBeenCalled(); const anchor = await s.createTextAnchor({ chunkId: "slide.0", nodeId: "box-0" }, 0, 2), id = await s.addAnnotation("slide.0", anchor, "批注"); await s.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "前"); expect(s.getSlide("slide.0")!.annotations.find(a => a.annotationId === id)!.range).toMatchObject({ from: 1, to: 3 }); await s.removeAnnotation("slide.0", id); expect(s.getSlide("slide.0")!.annotations).toHaveLength(0); await s.dispose(); });
    it("exchanges only version-vector deltas and preserves cold operations through reconnect/reopen", async () => { const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay(), lt = relay.createTransport(), rt = relay.createTransport(), frames = vi.spyOn(lt, "sendSyncFrame"), a = createPresentationKernelSession({ actorId: "a", store: left, clientOptions: { inlineFallback: true }, transport: lt }), b = createPresentationKernelSession({ actorId: "b", store: right, clientOptions: { inlineFallback: true }, transport: rt }); await a.open(); await b.open(); await a.idle(); await b.idle(); expect(frames.mock.calls.map(c => decodeSyncFrame(c[0]).kind)).not.toContain("opBatch"); await a.insertText({ chunkId: "slide.2", nodeId: "box-2" }, 0, "远端"); await b.idle(); expect(b.loadedChunkIds).toEqual(["slide.0"]); await b.loadSlide(2); expect(b.getSlide("slide.2")!.nodes.get("box-2")!.text).toContain("远端"); await b.dispose(); await a.dispose(); const reopened = session(right); await reopened.open(); await reopened.loadSlide(2); expect(reopened.getSlide("slide.2")!.nodes.get("box-2")!.text).toContain("远端"); await reopened.dispose(); });
    it("reviews agent overlays and reverts direct runs while preserving adjacent human text", async () => { const target = await store(), s = createPresentationKernelSession({ actorId: "agent", actorKind: "agent", agentRunId: "run", store: target, clientOptions: { inlineFallback: true } }); await s.open(); await s.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "建议"); expect(s.getSlide("slide.0")!.suggestions.some(h => h.status === "pending")).toBe(true); await s.dispose(); const human = session(target); await human.open(); await human.acceptBranch("sug:run"); expect(human.getSlide("slide.0")!.nodes.get("box-0")!.text).toContain("建议"); await human.dispose(); const direct = createPresentationKernelSession({ actorId: "direct", actorKind: "agent", allowDirectCommit: true, collaborationMode: "direct_commit", agentRunId: "direct-run", store: target, clientOptions: { inlineFallback: true } }); await direct.open(); await direct.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "AI"); await direct.dispose(); const h = createPresentationKernelSession({ actorId: "human2", allowDirectCommit: true, store: target, clientOptions: { inlineFallback: true } }); await h.open(); await h.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "人"); await h.revertAgentRun("direct-run"); expect(h.getSlide("slide.0")!.nodes.get("box-0")!.text).toContain("人"); expect(h.getSlide("slide.0")!.nodes.get("box-0")!.text).not.toContain("AI"); await h.dispose(); });
});
it("updates remote cold slide order/deletion without loading it and persists the catalog", async () => {
    const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay();
    const a = createPresentationKernelSession({ actorId: "a", store: left, clientOptions: { inlineFallback: true }, transport: relay.createTransport() }), b = createPresentationKernelSession({ actorId: "b", store: right, clientOptions: { inlineFallback: true }, transport: relay.createTransport() });
    await a.open();
    await b.open();
    await a.reorderSlide("slide.2", "slide.0");
    await b.idle();
    expect(b.getSlides()[0]!.chunkId).toBe("slide.2");
    expect(b.loadedChunkIds).toEqual(["slide.0"]);
    await a.deleteSlide("slide.2");
    await b.idle();
    expect(b.getSlides().map(s => s.chunkId)).toEqual(["slide.0", "slide.1"]);
    expect(b.loadedChunkIds).toEqual(["slide.0"]);
    await b.dispose();
    await a.dispose();
    const again = session(right);
    await again.open();
    expect(again.getSlides().map(s => s.chunkId)).toEqual(["slide.0", "slide.1"]);
    await again.dispose();
});
it("composes rotated group geometry during ungroup and undoes the whole command", async () => {
    const target = await store(), s = session(target);
    await s.open();
    const extra = await s.insertTextBox("slide.0", "B", { x: 350, y: 10, width: 80, height: 60 }), group = await s.groupObjects("slide.0", ["box-0", extra]);
    await s.moveObject({ chunkId: "slide.0", nodeId: group }, 30, 40);
    await s.rotateObject({ chunkId: "slide.0", nodeId: group }, 90);
    await s.ungroupObject({ chunkId: "slide.0", nodeId: group });
    expect(s.getSlide("slide.0")!.nodes.has(group)).toBe(false);
    expect(s.getSlide("slide.0")!.nodes.get("box-0")!.properties.rotation).toBeCloseTo(90);
    await s.undo();
    expect(s.getSlide("slide.0")!.nodes.has(group)).toBe(true);
    await s.dispose();
});
it("edits merged table grids, chart constants and notes through one compensation boundary", async () => {
    const target = await store(), s = session(target);
    await s.open();
    const sha = vi.spyOn(digest, "assetDigest"), id = await s.insertTable("slide.0", 2, 2, { x: 30, y: 100, width: 200, height: 100 }), table = { chunkId: "slide.0", nodeId: id };
    await s.setTableCellText(table, 0, 0, "表格A");
    await s.setTableCellText(table, 1, 1, "表格B");
    await s.mergeTableCells(table, 0, 0, 1, 1);
    await s.splitTableCell(table, 0, 0);
    await s.insertTableRow(table, 1);
    await s.insertTableColumn(table, 1, 40);
    await s.deleteTableRow(table, 1);
    await s.deleteTableColumn(table, 1);
    await s.setTableColumnWidths(table, [80, 120]);
    await s.setTableRowHeight(table, 0, 60);
    const chart = await s.insertChart("slide.0", "column", { categories: ["node-id-literal"], series: [{ seriesId: "series-1", name: "系列", values: [1] }] }, { x: 300, y: 100, width: 300, height: 200 });
    await s.setChartData("slide.0", chart, { categories: ["node-id-literal"], series: [{ seriesId: "series-1", name: "系列", values: [2] }] });
    await s.setNotes("slide.0", "演讲者备注𠀀");
    await s.undo();
    await s.redo();
    expect(sha).not.toHaveBeenCalled();
    await s.ensureChunksLoaded(["slide.1", "slide.2"]);
    const model = openDocument(assemblePresentationPackage("presentation-v3", s.getStyles(), s.loadedChunkIds.map(id => s.getSlide(id)!)), { kind: "presentation" });
    expect(model.snapshot().metadata.presentation!.charts).toHaveLength(1);
    expect(model.snapshot().metadata.presentation!.stories.some(story => story.kind === "notes")).toBe(true);
    expect(model.getNode(id)!.text).toContain("表格A");
    await s.dispose();
});
it("copies chart/data identities while preserving literal category strings", async () => { const target = await store(), s = session(target); await s.open(); await s.insertChart("slide.0", "column", { categories: ["box-0"], series: [{ seriesId: "series-1", name: "box-0", values: [1] }] }, { x: 20, y: 20, width: 200, height: 100 }); const copied = await s.duplicateSlide("slide.0"); await s.ensureChunksLoaded(["slide.1", "slide.2"]); const model = openDocument(assemblePresentationPackage("presentation-v3", s.getStyles(), s.loadedChunkIds.map(id => s.getSlide(id)!)), { kind: "presentation" }); expect(model.snapshot().metadata.presentation!.charts).toHaveLength(2); expect(new Set(model.snapshot().metadata.presentation!.dataSets.map(d => d.dataSetId)).size).toBe(2); expect(model.snapshot().metadata.presentation!.dataSets.map(d => d.categories[0])).toEqual(["box-0", "box-0"]); expect(s.getSlides().some(slide => slide.chunkId === copied)).toBe(true); await s.dispose(); });
it("accepts a multi-operation suggestion hunk atomically and retains new text identities", async () => {
    const target = await store(), agent = createPresentationKernelSession({ actorId: "agent", actorKind: "agent", agentRunId: "object-run", store: target, clientOptions: { inlineFallback: true } });
    await agent.open();
    const id = await agent.insertTextBox("slide.0", "建议对象𠀀", { x: 5, y: 6, width: 80, height: 50 }), first = agent.getSlide("slide.0")!.suggestions.find(h => h.operation.payload.kind === "tree-create")!;
    await agent.dispose();
    const human = session(target);
    await human.open();
    await human.acceptHunk("sug:object-run", first.hunkId);
    expect(human.getSlide("slide.0")!.nodes.get(id)!.text).toBe("建议对象𠀀");
    expect(human.getSlide("slide.0")!.suggestions.filter(h => h.branchId === "sug:object-run").every(h => h.status === "accepted")).toBe(true);
    await human.insertText({ chunkId: "slide.0", nodeId: id }, 0, "人");
    expect(human.getSlide("slide.0")!.nodes.get(id)!.text).toBe("人建议对象𠀀");
    await human.flush();
    await human.dispose();
    const reopened = session(target);
    await reopened.open();
    expect(reopened.getSlide("slide.0")!.nodes.get(id)!.text).toBe("人建议对象𠀀");
    await reopened.dispose();
});
it("preserves independent concurrent geometry registers", async () => {
    const source = plan(), relay = new InMemorySyncRelay(), a = createPresentationKernelSession({ actorId: "a", store: await store(source), transport: relay.createTransport(), clientOptions: { inlineFallback: true } }), b = createPresentationKernelSession({ actorId: "b", store: await store(source), transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    await a.open();
    await b.open();
    const target = { chunkId: "slide.0", nodeId: "box-0" };
    await Promise.all([a.moveObject(target, 80, 90), b.resizeObject(target, 420, 200)]);
    await a.idle();
    await b.idle();
    expect(a.getSlide("slide.0")!.nodes.get("box-0")!.properties).toMatchObject({ x: 80, y: 90, width: 420, height: 200 });
    expect(b.getSlide("slide.0")!.nodes.get("box-0")!.properties).toMatchObject({ x: 80, y: 90, width: 420, height: 200 });
    await a.dispose();
    await b.dispose();
});
it("transfers original snapshot bytes through the Worker RPC boundary", async () => {
    const { createKernelWorkerServer } = await import("../../../packages/core/src/worker/kernel-worker-server.js");
    class Port {
        peer!: Port;
        transfers = 0;
        readonly listeners = new Set<(event: {
            readonly data: unknown;
        }) => void>();
        postMessage(message: unknown, transfer: readonly ArrayBuffer[] = []): void { this.transfers += transfer.length; const data = structuredClone(message, { transfer: [...transfer] }); queueMicrotask(() => this.peer.listeners.forEach(listener => listener({ data }))); }
        addEventListener(_type: "message", listener: (event: {
            readonly data: unknown;
        }) => void): void { this.listeners.add(listener); }
        removeEventListener(_type: "message", listener: (event: {
            readonly data: unknown;
        }) => void): void { this.listeners.delete(listener); }
    }
    const a = new Port(), b = new Port();
    a.peer = b;
    b.peer = a;
    const server = createKernelWorkerServer(b), target = await store(), s = createPresentationKernelSession({ actorId: "rpc", store: target, clientOptions: { createWorker: () => a } });
    await s.open();
    const sha = vi.spyOn(digest, "assetDigest");
    await s.loadSlide(2);
    await s.insertText({ chunkId: "slide.2", nodeId: "box-2" }, 0, "Worker");
    const viewport = await s.client.projectViewport({ chunkIds: ["slide.2"] });
    expect(viewport.frame.length).toBeGreaterThan(0);
    expect(a.transfers).toBeGreaterThan(0);
    expect(b.transfers).toBeGreaterThan(0);
    expect(sha).not.toHaveBeenCalled();
    await s.dispose();
    server.dispose();
    expect(a.listeners.size + b.listeners.size).toBe(0);
});
it("rejects unsafe unknown remote slide batches before touching the package", async () => {
    const { encodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js"), target = await store(), relay = new InMemorySyncRelay(), sender = relay.createTransport(), s = createPresentationKernelSession({ actorId: "receiver", store: target, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
    await s.open();
    await sender.connect("presentation-v3");
    const writeManifest = vi.spyOn(target, "writeManifest"), writeStyles = vi.spyOn(target, "writeStyles"), before = await target.readManifest();
    const descriptor = { chunkId: "slide.bad", slideId: "bad", rootNodeId: "bad-root", position: "P", slide: { slideId: "bad", rootNodeId: "bad-root", layoutId: "layout-blank" }, unknown: true }, op = { opId: { actor: "bad", seq: 1 }, clock: 100, actorKind: "human" as const, branchId: "main" as const, chunkId: "slide.bad", payload: { kind: "map-set" as const, nodeId: "bad-root", key: "slide", value: descriptor } };
    sender.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: [op] }));
    await expect(s.idle()).rejects.toThrow();
    expect(writeManifest).not.toHaveBeenCalled();
    expect(writeStyles).not.toHaveBeenCalled();
    expect(await target.readManifest()).toEqual(before);
    await expect(s.dispose()).rejects.toThrow();
    expect(s.loadedChunkIds).toEqual([]);
});

it("rejects individual hunks and whole branches without committing suggested content", async () => {
    const target = await store(), agent = createPresentationKernelSession({ actorId: "agent-reject", actorKind: "agent", agentRunId: "reject-run", store: target, clientOptions: { inlineFallback: true } });
    await agent.open();
    await agent.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "拒绝的文字");
    const hunk = agent.getSlide("slide.0")!.suggestions.find(h => h.operation.payload.kind === "text-insert")!;
    const objectId = await agent.insertTextBox("slide.0", "拒绝的对象", { x: 1, y: 2, width: 80, height: 40 });
    await agent.dispose();
    const human = session(target);
    await human.open();
    const sha = vi.spyOn(digest, "assetDigest");
    await human.rejectHunk("sug:reject-run", hunk.hunkId);
    await human.rejectBranch("sug:reject-run");
    expect(human.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("中文A𠀀-0");
    expect(human.getSlide("slide.0")!.nodes.has(objectId)).toBe(false);
    expect(human.getSlide("slide.0")!.suggestions.every(h => h.status === "rejected")).toBe(true);
    expect(sha).not.toHaveBeenCalled();
    await human.dispose();
});

it.each([false, true])("uses transaction-local register values for set/remove compensation (initially present: %s)", async present => {
  const s = session(await store()); await s.open();
  type Tx = { set(chunk: string, node: string, field: string, value: string): void; remove(chunk: string, node: string, field: string): void };
  const edit = (work: (tx: Tx) => void) => (s as unknown as { edit(work: (tx: Tx) => Promise<void>): Promise<void> }).edit(async tx => work(tx));
  const value = () => s.getSlide("slide.0")!.nodes.get("box-0")!.properties["audit-register"];
  try {
    if (present) await edit(tx => tx.set("slide.0", "box-0", "audit-register", "before"));
    for (const order of ["set-remove", "remove-set"]) {
      const before = value(), after = order === "set-remove" ? undefined : "after";
      await edit(tx => { if (order === "set-remove") { tx.set("slide.0", "box-0", "audit-register", "temporary"); tx.remove("slide.0", "box-0", "audit-register"); } else { tx.remove("slide.0", "box-0", "audit-register"); tx.set("slide.0", "box-0", "audit-register", "after"); } });
      expect(value()).toBe(after);
      for (let i = 0; i < 2; i++) { expect(await s.undo()).toBe(true); expect(value()).toBe(before); expect(await s.redo()).toBe(true); expect(value()).toBe(after); }
      await s.undo();
    }
  } finally { await s.dispose(); }
});

it("caches a cold slide once after its tail and shares the text index with projection", async () => {
  const target = await store(), first = session(target, "first"); await first.open(); await first.loadSlide(2); await first.moveObject({ chunkId: "slide.2", nodeId: "box-2" }, 66, 77); await first.dispose();
  const s = session(target, "second"), projection = await import("../../../packages/core/src/presentation/slide-projection.js"), project = vi.spyOn(projection, "projectSlideChunk");
  const cache = vi.spyOn(s as unknown as { cache(projection: unknown): unknown }, "cache");
  try {
    await s.open(); cache.mockClear(); project.mockClear(); await s.loadSlide(2);
    expect(cache).toHaveBeenCalledTimes(1); expect(project).toHaveBeenCalledTimes(1); expect(project.mock.calls[0]![2]).toBe(s.loadedChunk("slide.2").index);
    expect(s.getSlide("slide.2")!.nodes.get("box-2")!.properties.x).toBe(66);
    await s.flush();
  } finally { await s.dispose(); }
});

it("writes collaboration metadata only when a branch/run gains a chunk", async () => {
  const target = await store(), s = createPresentationKernelSession({ actorId: "agent", actorKind: "agent", agentRunId: "one", store: target, clientOptions: { inlineFallback: true } }); await s.open();
  const write = vi.spyOn(target, "writeStyles"), object = { chunkId: "slide.0", nodeId: "box-0" };
  try {
    await s.moveObject(object, 20, 30); expect(write).toHaveBeenCalledTimes(1);
    await s.moveObject(object, 30, 40); expect(write).toHaveBeenCalledTimes(1);
    await s.loadSlide(1); await s.moveObject({ chunkId: "slide.1", nodeId: "box-1" }, 40, 50); expect(write).toHaveBeenCalledTimes(2);
    await s.flush();
    expect(s.getStyles().presentation.collaboration!.branchChunks["sug:one"]).toEqual(["slide.0", "slide.1"]);
  } finally { await s.dispose(); }
});

it("persists validated paint and clones mixed live objects with one undo and no hashes", async () => {
    const target = await store(), s = session(target); await s.open();
    const { tinyPng } = await import("../shared/tiny-png.js");
    const shape = await s.insertObject("slide.0", { object: { kind: "geometry", nodeId: "paint-shape", preset: "rightArrow" }, geometry: { x: 5, y: 8, width: 80, height: 40 } });
    const table = await s.insertTable("slide.0", 2, 2, { x: 10, y: 80, width: 150, height: 60 });
    const image = await s.insertImage("slide.0", tinyPng(), "image/png", { x: 200, y: 80, width: 30, height: 30 });
    await s.formatText({ chunkId: "slide.0", nodeId: "box-0" }, 0, 2, { bold: true });
    const sha = vi.spyOn(digest, "assetDigest");
    for (const properties of [{ fillColor: "red; color:blue" }, { fillOpacity: 2 }, { strokeWidth: -1 }, { unknown: true }]) await expect(s.setObjectProperties({ chunkId: "slide.0", nodeId: shape }, properties)).rejects.toMatchObject({ code: "InvalidOperation" });
    await s.setObjectProperties({ chunkId: "slide.0", nodeId: shape }, { fillColor: "#123456", fillOpacity: 0.4, strokeColor: "rgb(255,0,0)", strokeWidth: 3 });
    expect(s.getSlide("slide.0")!.nodes.get(shape)!.attributes.style).toContain("--office-fill-alpha:0.4");
    const ids = await s.cloneObjects("slide.0", ["box-0", shape, table, image], "slide.1", { x: 12, y: 16 });
    const cloned = s.getSlide("slide.1")!;
    expect(ids).toHaveLength(4); expect(cloned.nodes.get(ids[0]!)!.text).toBe("中文A𠀀-0");
    expect(cloned.projection.marks.some(m => m.key === "bold" && m.value === true)).toBe(true);
    expect(cloned.nodes.get(ids[1]!)!.properties.x).toBe(17);
    expect(cloned.nodes.get(ids[3]!)!.properties.asset).toEqual(s.getSlide("slide.0")!.nodes.get(image)!.properties.asset);
    expect(sha).not.toHaveBeenCalled(); await s.undo(); expect(ids.every(id => !s.getSlide("slide.1")!.nodes.has(id))).toBe(true);
    await s.redo(); expect(ids.every(id => s.getSlide("slide.1")!.nodes.has(id))).toBe(true);
    sha.mockRestore(); await s.flush(); await s.dispose();
});

it("Wave 0 adds a slide without reloading previous slides and reviews a cold object command by ID", async () => {
    const data = await store(plan(24)), agent = createPresentationKernelSession({ actorId: "robot", actorKind: "agent",
        agentRunId: "boxes", store: data, clientOptions: { inlineFallback: true } });
    await agent.open();
    const first = await agent.insertTextBox("slide.0", "first", { x: 0, y: 0, width: 80, height: 25 });
    await agent.insertTextBox("slide.23", "last", { x: 0, y: 0, width: 80, height: 25 });
    const hunk = agent.getSlide("slide.23")!.suggestions[0]!;
    await agent.flush(); await agent.dispose();
    const human = session(data);
    await human.open({ initialChunkIds: ["slide.2", "slide.3"] });
    const save = vi.spyOn(human.client, "exportChunkSnapshot"), load = vi.spyOn(human.client, "loadChunk");
    const open = vi.spyOn(human.client, "openPackage"), read = vi.spyOn(data, "readChunk");
    const id = await human.addSlide();
    expect(open).not.toHaveBeenCalled();
    expect(load.mock.calls.map(c => c[0])).toEqual([id]);
    await human.acceptHunk(hunk.branchId, hunk.hunkId);
    expect(read.mock.calls.map(c => c[0])).toEqual([id, "slide.23"]);
    expect(human.getSlide("slide.23")!.suggestions.every(h => h.status === "accepted")).toBe(true);
    expect(human.getSlide("slide.0")).toBeUndefined();
    expect(save).not.toHaveBeenCalled();
    await human.rejectBranch("sug:boxes");
    expect(human.getSlide("slide.0")!.nodes.has(first)).toBe(false);
    await human.dispose();
});
it("requires definition authority and projects an accepted global edit only after review and reopen", async () => {
    const data = await store(), size = { unit: "pt", width: 810, height: 600 } as const;
    const agent = (actorId: string, allowDefinitionEdits: boolean, direct = false) => createPresentationKernelSession({
        actorId, actorKind: "agent", agentRunId: actorId, allowDefinitionEdits, store: data, clientOptions: { inlineFallback: true },
        ...(direct ? { allowDirectCommit: true, collaborationMode: "direct_commit" as const } : {}),
    });
    const local = agent("local",false);
    await local.open();
    await expect(local.editDefinition("slide.0", { kind:"size", size })).rejects.toThrow(/permission/);
    await local.dispose();
    const a = agent("global",true);
    await a.open();
    await a.editDefinition("slide.0", { kind:"size", size });
    expect(a.getStyles().presentation.metadata.presentation.size).not.toEqual(size);
    const hunk = a.getSlide("slide.0")!.suggestions.find(h => a.reviewDefinition(h));
    expect(a.reviewDefinition(hunk!)!.affectedPages).toEqual([1,2,3]);
    await a.dispose();
    const blocked = createPresentationKernelSession({ actorId:"restricted", store:data, allowDefinitionEdits:false, clientOptions:{inlineFallback:true} });
    await blocked.open();
    await expect(blocked.acceptBranch("sug:global")).rejects.toThrow(/permission/);
    await blocked.dispose();
    const human = session(data);
    await human.open();
    await human.acceptHunk("sug:global",hunk!.hunkId);
    expect(human.getStyles().presentation.metadata.presentation.size).toEqual(size);
    await human.undo();
    expect(human.getStyles().presentation.metadata.presentation.size).not.toEqual(size);
    await human.redo();
    expect(human.getStyles().presentation.metadata.presentation.size).toEqual(size);
    await human.flush(); await human.dispose();
    const direct = agent("direct",true,true);
    await direct.open();
    expect(direct.getStyles().presentation.metadata.presentation.size).toEqual(size);
    await direct.editDefinition("slide.0", { kind:"size",size:{...size,width:1234} });
    expect(direct.getStyles().presentation.metadata.presentation.size.width).toEqual(1234);
    await direct.dispose();
    const denied = createPresentationKernelSession({ actorId:"limited", allowDirectCommit:true, allowDefinitionEdits:false, store:data, clientOptions:{inlineFallback:true} });
    await denied.open();
    expect(denied.runAffectsDefinitions("direct")).toBe(true);
    await expect(denied.revertAgentRun("direct")).rejects.toThrow(/permission/);
    expect(denied.getStyles().presentation.metadata.presentation.size.width).toBe(1234);
    await denied.dispose();
    const reviewer = createPresentationKernelSession({ actorId:"reviewer", allowDirectCommit:true, store:data, clientOptions:{inlineFallback:true} });
    await reviewer.open();
    await reviewer.revertAgentRun("direct");
    expect(reviewer.getStyles().presentation.metadata.presentation.size).toEqual(size);
    await reviewer.dispose();
});
it("rejects stale edits only within their affected definition and preserves unrelated human edits", async () => {
    const target = await store();
    const agent = createPresentationKernelSession({ actorId:"assistant", actorKind:"agent", agentRunId:"scope", allowDefinitionEdits:true, store:target,clientOptions:{inlineFallback:true} });
    await agent.open();
    const size = { kind:"size",size:{width:810,height:540,unit:"pt"} } as const;
    const theme = { kind:"theme",themeId:"theme-default", colors:{ accent1:"#fedcba" } } as const;
    await agent.editDefinition("slide.0",size);
    await agent.editDefinition("slide.0",theme);
    const [resize, scheme] = [size, theme].map(edit => agent.getSlide("slide.0")!.suggestions.find(h => agent.reviewDefinition(h)?.edit.kind === edit.kind)!);
    await agent.dispose();
    const human = session(target);
    await human.open();
    await human.editDefinition("slide.2",{...size,size:{...size.size,width:710}}, {expectedDefinitionVersion:null});
    await expect(human.editDefinition("slide.0",size,{expectedDefinitionVersion:null})).rejects.toMatchObject({code:"RevisionConflict"});
    await expect(human.acceptHunk("sug:scope",resize!.hunkId)).rejects.toMatchObject({code:"RevisionConflict"});
    await human.acceptHunk("sug:scope",scheme!.hunkId);
    expect(human.getStyles().presentation.metadata.presentation.size.width).toBe(710);
    expect(human.getStyles().themeCss).toContain("#fedcba");
    await human.dispose();
});
it("refuses a forged media store and never edits the destination slide on a partial transfer", async () => {
    const {tinyPng}=await import("../shared/tiny-png.js");
    const source=await store(), target=await store(), a=session(source,"source"), b=session(target,"receiver");
    await a.open();await b.open();
    const geometry={x:0,y:0,width:100,height:100};
    const first=await a.insertImage("slide.0",tinyPng(),"image/png",geometry);
    const second=await a.insertImage("slide.0",tinyPng(1),"image/png",geometry);
    const ids=[first,second], snapshot=a.captureObjects("slide.0",ids);
    const before=b.getSlide("slide.0");
    const receive=()=>b.cloneObjects("slide.0",ids,"slide.0",{x:0,y:0},{snapshot});
    const original=source.readRange.bind(source), puts=vi.spyOn(target,"putAsset");
    vi.spyOn(source,"readRange").mockImplementation(async (sha,offset,size)=>{
        const bytes=await original(sha,offset,size);
        return size===tinyPng(1).length?bytes.slice(1):bytes;
    });
    await expect(receive()).rejects.toMatchObject({code:"AssetUnavailable"});
    expect(puts).not.toHaveBeenCalled();
    expect(b.getSlide("slide.0")).toBe(before);
    expect(b.canUndo).toBe(false);
    vi.restoreAllMocks();
    const storeBytes=target.putAsset.bind(target);
    vi.spyOn(target,"putAsset").mockImplementation(async (...args)=>({...await storeBytes(...args),sha256:"0".repeat(64)}));
    await expect(receive()).rejects.toMatchObject({code:"InvalidDocument"});
    expect(b.getSlide("slide.0")).toBe(before);
    expect(b.canUndo).toBe(false);
    await a.dispose();await b.dispose();
});
it("guards queued chart writes per dataset through unrelated edits, undo, duplication and reopen", async () => {
    const target = await store(), s = session(target);
    await s.open();
    const chunk="slide.0", geometry={x:20,y:20,width:240,height:100};
    const values=(amount:number)=>({categories:["Q1"],series:[{seriesId:"sales",name:"Sales",values:[amount]}]});
    const a=await s.insertChart(chunk,"column",values(10),geometry);
    const b=await s.insertChart(chunk,"line",values(15),geometry);
    const current=(id=chunk)=>s.getSlide(id)!;
    const ids=(current().records.charts as unknown as {dataSetId:string}[]).map(c=>c.dataSetId);
    const version=()=>current().chartDataVersions?.get(ids[0]!)??null;
    const amounts=(id=chunk)=>(current(id).records.dataSets as unknown as {series:{values:number[]}[]}[]).map(d=>d.series[0]!.values[0]);
    await s.setChartData(chunk,a,values(11),{expectedDataVersion:null});
    const base=version();
    expect(base).toBeTruthy();
    await s.setChartData(chunk,b,values(17));
    await s.insertText({chunkId:chunk,nodeId:"box-0"},0,"X");
    expect(version()).toBe(base);
    const same=s.setChartData(chunk,a,values(12),{expectedDataVersion:base});
    const stale=s.setChartData(chunk,a,values(19),{expectedDataVersion:base});
    await same;
    await expect(stale).rejects.toMatchObject({code:"RevisionConflict"});
    expect(amounts()).toEqual([12,17]);
    const after=version();
    await s.undo();
    expect(version()).toBe(base);
    expect(amounts()).toEqual([11,17]);
    await s.redo();
    expect(version()).toBe(after);
    const copy=await s.duplicateSlide(chunk);
    expect(amounts(copy)).toEqual([12,17]);
    await s.flush();await s.dispose();
    const reopened=session(target,"chart-review");
    await reopened.open();
    expect(reopened.getSlide(chunk)!.chartDataVersions?.get(ids[0]!)).toBe(after);
    expect(reopened.getSlide(chunk)!.records.dataSets).toMatchObject([values(12),values(17)]);
    await reopened.dispose();
});

describe("Presentation v3 checkpoint storage and read leases", () => {
    it("builds a single contiguous UTF-16 run and never replays import envelopes", async () => {
        const source = plan(2);
        for (const [i, snapshot] of source.snapshots.entries()) {
            expect(snapshot.formatVersion).toBe(3);
            expect(snapshot.operations).toEqual([]);
            expect(snapshot.stateCheckpoint?.text?.runs).toEqual([expect.objectContaining({ start: [0, 1], text: "\u001e中文A𠀀-" + i + "\u001f" })]);
            expect(snapshot.stateCheckpoint?.seen).toEqual([[0, 1, snapshot.versionVector["presentation-import:" + snapshot.chunkId]]]);
        }
        const empty = createPresentationChunkPlan(openDocument(createPresentationSource({ documentId: "empty" }), { kind: "presentation" }));
        expect(empty.snapshots[0]!.stateCheckpoint?.text).toBeUndefined();
    });
    it("writes only dirty snapshots and resumes at the first uncommitted boundary", async () => {
        const target = await store(plan(100)), s = session(target);
        await s.open({ initialChunkIds: Array.from({ length: 100 }, (_, i) => "slide." + i) });
        const commit = vi.spyOn(target, "commitChunkSnapshot"), styles = vi.spyOn(target, "writeStyles"), manifest = vi.spyOn(target, "writeManifest");
        try {
            await s.flush();
            expect(commit).not.toHaveBeenCalled();
            expect(styles).not.toHaveBeenCalled();
            expect(manifest).not.toHaveBeenCalled();
            await s.insertText({ chunkId: "slide.47", nodeId: "box-47" }, 0, "a");
            await s.flush();
            expect(commit.mock.calls.map(c => c[0])).toEqual(["slide.47"]);
            expect(styles).not.toHaveBeenCalled();
            expect(manifest).not.toHaveBeenCalled();
            const baseCommit = commit.getMockImplementation()!;
            await s.moveObject({ chunkId: "slide.4", nodeId: "box-4" }, 2, 3);
            await s.moveObject({ chunkId: "slide.7", nodeId: "box-7" }, 4, 5);
            commit.mockImplementationOnce(baseCommit).mockRejectedValueOnce(new Error("interrupted"));
            await expect(s.flush()).rejects.toThrow("interrupted");
            await s.flush();
            expect(commit.mock.calls.map(c => c[0])).toEqual(["slide.47", "slide.4", "slide.7", "slide.7"]);
            const annotation = await s.addAnnotation("slide.6", { kind: "node-item", nodeId: "box-6" }, "one");
            styles.mockRejectedValueOnce(new Error("styles interrupted"));
            await expect(s.flush()).rejects.toThrow("styles interrupted");
            await s.flush();
            expect(s.getStyles().presentation.slides[6]?.commentCount).toBe(1);
            expect(commit.mock.calls.filter(c => c[0] === "slide.6")).toHaveLength(1);
            await s.removeAnnotation("slide.6", annotation); await s.flush();
            expect(s.getStyles().presentation.slides[6]?.commentCount).toBe(0);
            await s.reorderSlide("slide.8", "slide.0");
            manifest.mockRejectedValueOnce(new Error("manifest interrupted"));
            await expect(s.flush()).rejects.toThrow("manifest interrupted");
            const prior = [commit.mock.calls.length, styles.mock.calls.length];
            await s.flush(); await s.flush();
            expect([commit.mock.calls.length, styles.mock.calls.length]).toEqual(prior);
            expect(decodeChunkManifest(await target.readManifest()).outline[0]!.chunkId).toBe("slide.8");
        } finally { await s.dispose(); }
    });
    it("skips manifest I/O for text and retries a failed outline read without resubmitting the snapshot", async () => {
        const target = await store(), s = session(target);
        await s.open();
        try {
            await s.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "x");
            const commit = vi.spyOn(target, "commitChunkSnapshot");
            const read = vi.spyOn(target, "readManifest"), write = vi.spyOn(target, "writeManifest");
            await s.flush();
            expect(commit).toHaveBeenCalledTimes(1);
            expect(read).not.toHaveBeenCalled();
            expect(write).not.toHaveBeenCalled();
            await s.setSlideOptions("slide.0", { name: "Renamed" });
            commit.mockClear(); read.mockClear().mockRejectedValueOnce(new Error("refresh interrupted"));
            await expect(s.flush()).rejects.toThrow("refresh interrupted");
            await s.flush();
            await s.flush();
            expect(commit).toHaveBeenCalledTimes(1);
            expect(read).toHaveBeenCalledTimes(2);
            expect(write).toHaveBeenCalledTimes(1);
            expect(decodeChunkManifest(await target.readManifest()).outline[0]?.title).toBe("Renamed");
        } finally { await s.dispose(); }
    });
    it("keeps the projected comment count when a cold checkpoint also updates the slide descriptor", async () => {
        const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay();
        const a = createPresentationKernelSession({ actorId: "left", store: left, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        const b = createPresentationKernelSession({ actorId: "right", store: right, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        await a.open();
        try {
            await a.setSlideOptions("slide.2", { name: "Cold" });
            await a.addAnnotation("slide.2", { kind: "node-item", nodeId: "box-2" }, "peer");
            await a.compact(decodeChunkManifest(await left.readManifest()).allocationHighWater!.actors);
            await b.open(); await a.idle(); await b.idle(); await b.flush();
            expect(b.loadedChunkIds).toEqual(["slide.0"]);
        } finally { await a.dispose(); await b.dispose(); }
        const reopened = session(right); await reopened.open();
        try {
            expect(reopened.getSlides()[2]).toMatchObject({ commentCount: 1, slide: { name: "Cold" } });
            expect(reopened.loadedChunkIds).toEqual(["slide.0"]);
        } finally { await reopened.dispose(); }
    });
    it("reclaims a peer deletion inside mark context while retaining both format history endpoints", async () => {
        const relay = new InMemorySyncRelay(), size = 50 * 1024, source = plan(1, "A" + "x".repeat(size) + "Z");
        const target = await store(source), t = { chunkId: "slide.0", nodeId: "box-0" };
        const s = createPresentationKernelSession({ store: target, actorId: "me", transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        const peer = createPresentationKernelSession({ store: await store(source), actorId: "peer", transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        await s.open(); await peer.open();
        try {
            await s.formatText(t, 0, size + 2, { bold: true }); await peer.idle();
            await peer.deleteText(t, 1, size + 1); await s.idle();
            const before = await s.client.exportChunkSnapshot(t.chunkId);
            const result = await s.compact(decodeChunkManifest(await target.readManifest()).allocationHighWater!.actors);
            expect(result.tombstonesRemoved).toBeGreaterThan(0);
            expect((await s.client.exportChunkSnapshot(t.chunkId)).length).toBeLessThan(before.length / 4);
            expect(await s.undo()).toBe(true);
            expect(s.getSlide(t.chunkId)!.projection.marks).toEqual([]);
            expect(await s.redo()).toBe(true);
            const slide = s.getSlide(t.chunkId)!;
            expect(slide.nodes.get(t.nodeId)?.text).toBe("AZ");
            expect(slide.projection.marks).toEqual([{ key: "bold", from: 1, to: 3, value: true }]);
        } finally { await s.dispose(); await peer.dispose(); }
    });
    it("reclaims a read pin acquired while awaiting release and rehydrates evicted clean slides", async () => {
        const target = await store(), s = session(target), read = vi.spyOn(target, "readChunk");
        await s.open({ initialChunkIds: ["slide.0", "slide.1", "slide.2"] });
        const protectedIds = new Set(["slide.0"]), unpin = s.protectReadChunks(() => new Set(protectedIds), id => protectedIds.has(id));
        const release = s.client.releaseChunk.bind(s.client);
        const spy = vi.spyOn(s.client, "releaseChunk").mockImplementationOnce(async id => {
            const dropped = await release(id);
            expect(dropped).toBe(true);
            protectedIds.add(id);
            return dropped;
        });
        const view = s.getSlide("slide.1")!;
        try {
            await s.insertText({ chunkId: "slide.2", nodeId: "box-2" }, 0, "dirty");
            expect(await s.releaseReadChunks(s.loadedChunkIds)).toEqual([]);
            expect(spy.mock.calls).toEqual([["slide.1"]]);
            expect(read.mock.calls.filter(([id]) => id === "slide.1")).toHaveLength(2);
            expect(s.getSlide("slide.1")!.projection).toEqual(view.projection);
            unpin();
            expect(await s.releaseReadChunks(s.loadedChunkIds)).toEqual(["slide.0", "slide.1"]);
            expect(s.loadedChunkIds).toEqual(["slide.2"]);
            expect((await s.loadSlide("slide.1")).projection).toEqual(view.projection);
            expect(s.getSlide("slide.2")?.nodes.get("box-2")?.text).toContain("dirty");
        } finally { await s.dispose(); }
    });
    it("retains active comment identities and undoable deleted formatting through compaction", async () => {
        const target = await store(), s = session(target);
        const t = { chunkId: "slide.0", nodeId: "box-0" }, current = () => s.getSlide(t.chunkId)!;
        await s.open();
        try {
            await s.formatText(t, 0, 2, { bold: true, color: "#112233" });
            const anchor = await s.createTextAnchor(t, 0, 2);
            await s.addAnnotation(t.chunkId, anchor, "保存格式");
            const before = current();
            await s.deleteText(t, 0, 2);
            const confirmed = decodeChunkManifest(await target.readManifest()).allocationHighWater!.actors;
            await s.compact(confirmed);
            await s.flush();
            expect(await s.undo()).toBe(true);
            expect(current().nodes.get(t.nodeId)?.text).toBe(before.nodes.get(t.nodeId)?.text);
            expect(current().projection.marks).toEqual(before.projection.marks);
            expect(current().annotations[0]?.range).toEqual(before.annotations[0]?.range);
            expect(await s.redo()).toBe(true);
            expect(await s.undo()).toBe(true);
            await s.flush();
        } finally { await s.dispose(); }
        const reopened = session(target); await reopened.open();
        expect(reopened.getSlide(t.chunkId)?.annotations[0]?.range).toMatchObject({ from: 0, to: 2 });
        expect(reopened.getSlide(t.chunkId)?.projection.marks.map(m => m.key)).toEqual(["bold", "color"]);
        await reopened.dispose();
    });
    it.each([false, true])("recovers compacted edits with a cold page and concurrent local changes (flushed %s)", async flushed => {
        const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay();
        const ta = relay.createTransport(), tb = relay.createTransport(), sent = vi.spyOn(ta, "sendSyncFrame");
        const a = createPresentationKernelSession({ actorId: "left", store: left, transport: ta, clientOptions: { inlineFallback: true } });
        const b = createPresentationKernelSession({ actorId: "right", store: right, transport: tb, clientOptions: { inlineFallback: true } });
        const hot = { chunkId: "slide.0", nodeId: "box-0" }, cold = { chunkId: "slide.2", nodeId: "box-2" };
        const settle = async () => { for (let i = 0; i < 4; i++) { await a.idle(); await b.idle(); } };
        await a.open(); await b.open(); await settle(); b.disconnect();
        try {
            await a.insertText(hot, 0, "前"); await a.insertText(cold, 0, "冷");
            await a.editDefinition(cold.chunkId, { kind: "size", size: { width: 800, height: 600, unit: "pt" } });
            await a.reorderSlide(cold.chunkId, hot.chunkId);
            await b.insertText(hot, 2, "后");
            const vector = decodeChunkManifest(await left.readManifest()).allocationHighWater!.actors;
            await a.compact(vector);
            if (flushed) await a.flush();
            const load = vi.spyOn(b.client, "loadChunk"), apply = vi.spyOn(b.client, "applyRemoteFrame");
            await b.connect(); await settle();
            expect(sent.mock.calls.map(([bytes]) => decodeSyncFrame(bytes).kind)).toContain("chunkSnapshot");
            expect(load).not.toHaveBeenCalled();
            expect(apply.mock.calls.filter(([bytes]) => decodeSyncFrame(bytes).kind === "chunkSnapshot")).toHaveLength(1);
            expect(b.loadedChunkIds).toEqual([hot.chunkId]);
            expect(b.getSlides()[0]?.chunkId).toBe(cold.chunkId);
            expect(b.getStyles().presentation.metadata.presentation.size.width).toBe(800);
            await b.loadSlide(cold.chunkId);
            for (const t of [hot, cold]) {
                expect(b.getSlide(t.chunkId)?.projection).toEqual(a.getSlide(t.chunkId)?.projection);
                expect(await b.client.exportChunkSnapshot(t.chunkId)).toEqual(await a.client.exportChunkSnapshot(t.chunkId));
            }
            expect(b.getSlide(hot.chunkId)?.nodes.get(hot.nodeId)?.text).toContain("前中文后");
            expect(b.getSlide(cold.chunkId)?.nodes.get(cold.nodeId)?.text).toContain("冷");
            await b.flush();
        } finally { await a.dispose(); await b.dispose(); }
        const reopened = session(right); await reopened.open();
        expect(reopened.getSlides()[0]?.chunkId).toBe(cold.chunkId);
        expect(reopened.getSlide(cold.chunkId)?.nodes.get(cold.nodeId)?.text).toContain("冷");
        await reopened.dispose();
    });
    it("registers a valid new cold slide and preserves a concurrent catalog deletion at the checkpoint boundary", async () => {
        const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay();
        const a = createPresentationKernelSession({ actorId: "left", store: left, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        const b = createPresentationKernelSession({ actorId: "right", store: right, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        await a.open(); await b.open(); await a.idle(); await b.idle(); b.disconnect();
        try {
            const added = await a.duplicateSlide("slide.0");
            await a.deleteSlide("slide.2");
            await a.compact(decodeChunkManifest(await left.readManifest()).allocationHighWater!.actors);
            await a.flush();
            await b.connect(); await a.idle(); await b.idle();
            expect(b.loadedChunkIds).toEqual(["slide.0"]);
            expect(b.getSlides().map(s => s.chunkId)).toEqual(a.getSlides().map(s => s.chunkId));
            expect((await b.loadSlide(added)).projection).toEqual(a.getSlide(added)?.projection);
            expect((await b.loadSlide("slide.2")).descriptor.deleted).toBe(true);
            await b.flush();
        } finally { await a.dispose(); await b.dispose(); }
    });
    it.each(["attr:onclick", "tagName", "presentation-definition:bad", "chart-data:bad", "record:dataSets"])("rejects unsafe folded %s before publishing a new slide", async key => {
        const { createDocumentKernel } = await import("../../../packages/core/src/kernel/document-kernel.js");
        const { encodeSyncFrame } = await import("../../../packages/core/src/chunk-package/sync-codec.js");
        const target = await store(plan(1)), relay = new InMemorySyncRelay(), sender = relay.createTransport();
        const receiver = createPresentationKernelSession({ actorId: "receiver", store: target, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        await receiver.open(); await sender.connect("presentation-v3");
        const before = await target.readManifest(), initial = plan(2).snapshots[1]!, k = createDocumentKernel({ actorId: "writer" });
        k.loadChunk(initial);
        k.applyLocalOps([k.createLocalOp("slide.1", { kind: "map-set", nodeId: "root-1", key, value: "script" })]);
        k.compact({ confirmedVector: k.versionVector() });
        const snapshot = k.exportChunk("slide.1");
        expect(snapshot.operations).toHaveLength(0);
        sender.sendSyncFrame(encodeSyncFrame({ kind: "chunkSnapshot", snapshot }));
        await expect(receiver.idle()).rejects.toThrow();
        expect(await target.readManifest()).toEqual(before);
        expect(receiver.getSlides()).toHaveLength(1);
        expect(receiver.loadedChunkIds).toEqual(["slide.0"]);
        await expect(receiver.dispose()).rejects.toThrow();
    });
});

describe("new slide history on late peers", () => {
    it.each([false, true])("replays every root and no transient live page across reconnect (compacted %s)", async compacted => {
        const source = plan(), left = await store(source), right = await store(source), relay = new InMemorySyncRelay();
        const ta = relay.createTransport(), tb = relay.createTransport(), sent = vi.spyOn(ta, "sendSyncFrame");
        const a = createPresentationKernelSession({ actorId: "writer", store: left, transport: ta, clientOptions: { inlineFallback: true } });
        const b = createPresentationKernelSession({ actorId: "reader", store: right, transport: tb, clientOptions: { inlineFallback: true } });
        const settle = async () => { await a.idle(); await b.idle(); };
        const ids = (s: typeof a) => s.getSlides().map(slide => slide.chunkId);
        await a.open(); await b.open(); await settle();
        try {
            await a.setNotes("slide.0", "speaker notes");
            await a.insertTable("slide.0", 5, 5, { x: 1, y: 2, width: 240, height: 128 });
            await a.formatText({ chunkId: "slide.0", nodeId: "box-0" }, 0, 2, { bold: true });
            await settle();
            b.disconnect();
            const original = ids(a), added = await a.addSlide(), copy = await a.duplicateSlide("slide.0");
            const before = a.getSlide(copy)!;
            const roots = before.roots.map(n => n.nodeId).sort();
            expect(roots).toHaveLength(2);
            expect(before.projection.marks.length).toBeGreaterThan(0);
            await a.setSlideOptions(copy, { name: "temporary" });
            await a.reorderSlide(copy, "slide.0");
            await a.deleteSlide(added);
            const edited = ids(a);
            for (let i = 0; i < 5; i++) expect(await a.undo()).toBe(true);
            expect(ids(a)).toEqual(original);
            const hidden = a.getSlide(copy)!.projection;
            expect(hidden.nodes.every(n => n.deleted)).toBe(true);
            expect(hidden.properties).toEqual(before.projection.properties);
            expect(hidden.text).toBe(before.projection.text);
            expect(hidden.marks).toEqual(before.projection.marks);
            if (compacted) {
                await a.flush();
                await a.compact(decodeChunkManifest(await left.readManifest()).allocationHighWater!.actors);
                await a.flush();
            }
            sent.mockClear();
            const visible: string[][] = [];
            const write = right.writeStyles.bind(right);
            const watch = vi.spyOn(right, "writeStyles").mockImplementation(async (...args) => {
                visible.push(ids(b));
                await write(...args);
            });
            await b.connect(); await settle();
            watch.mockRestore();
            expect(visible.length).toBeGreaterThan(0);
            for (const pages of visible) expect(pages).toEqual(original);
            expect(ids(b)).toEqual(original);
            const replay = sent.mock.calls.map(([bytes]) => decodeSyncFrame(bytes));
            if (compacted) {
                expect(replay.some(f => f.kind === "chunkSnapshot" && f.snapshot.chunkId === copy)).toBe(true);
            } else {
                const batches = replay.flatMap(f => f.kind === "opBatch" && f.operations[0]?.chunkId === copy ? [f.operations] : []);
                expect(batches.length).toBeGreaterThan(1);
                const writes = batches.flat().filter(op => op.payload.kind === "map-set" && op.payload.key === "slide");
                expect(writes).toHaveLength(3);
                expect(writes[0]!.clock).toBe(Math.max(...writes.map(op => op.clock)));
                expect(batches[0]!.filter(op => op.payload.kind === "map-set" && op.payload.key === "slide")).toEqual([writes[0]]);
                const deletes = batches.flat().flatMap(op => op.payload.kind === "tree-delete" ? [op.payload.nodeId] : []);
                expect(deletes.sort()).toEqual(roots);
                expect(batches[0]!.some(({ payload: p }) => p.kind === "tree-delete" && p.nodeId === before.descriptor.rootNodeId && p.deleted)).toBe(true);
            }
            for (const [bytes] of [...sent.mock.calls]) ta.sendSyncFrame(bytes);
            await settle();
            expect((await b.loadSlide(copy)).projection).toEqual(hidden);
            sent.mockClear();
            b.disconnect(); await b.connect(); await settle();
            expect(sent.mock.calls.map(([bytes]) => decodeSyncFrame(bytes).kind)).not.toContain("opBatch");
            for (let i = 0; i < 5; i++) {
                expect(await a.redo()).toBe(true);
                await settle();
                expect(ids(b)).toEqual(ids(a));
            }
            expect(ids(b)).toEqual(edited);
            expect(b.getSlide(copy)!.roots.map(n => n.nodeId).sort()).toEqual(roots);
            expect(b.getSlide(copy)!.projection.text).toContain("speaker notes");
            expect(b.getSlide(copy)!.projection.marks).toEqual(before.projection.marks);
        } finally { await a.dispose(); await b.dispose(); }
    });

    it("undoes an accepted new page together with independent edits and a definition", async () => {
        const source = plan(), data = await store(source), relay = new InMemorySyncRelay();
        const agent = createPresentationKernelSession({ actorId: "agent", actorKind: "agent", agentRunId: "pages", allowDefinitionEdits: true,
            store: data, clientOptions: { inlineFallback: true } });
        await agent.open();
        const id = await agent.addSlide({ name: "suggestion" });
        await agent.insertText({ chunkId: "slide.0", nodeId: "box-0" }, 0, "prefix");
        const size = { unit: "pt", width: 820, height: 580 } as const;
        await agent.editDefinition(id, { kind: "size", size });
        await agent.flush(); await agent.dispose();
        const a = createPresentationKernelSession({ actorId: "reviewer", store: data, transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        const b = createPresentationKernelSession({ actorId: "reader", store: await store(source), transport: relay.createTransport(), clientOptions: { inlineFallback: true } });
        await a.open();
        try {
            const original = a.getStyles().presentation.metadata.presentation.size;
            await a.acceptBranch("sug:pages");
            expect(a.getSlides()).toHaveLength(4);
            expect(a.getStyles().presentation.metadata.presentation.size).toEqual(size);
            await a.undo();
            expect(a.getSlides()).toHaveLength(3);
            expect(a.getStyles().presentation.metadata.presentation.size).toEqual(original);
            expect(a.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("中文A𠀀-0");
            await b.open(); await a.idle(); await b.idle();
            expect(b.getSlides()).toHaveLength(3);
            const page = await b.loadSlide(id);
            expect(page.projection.properties[page.descriptor.rootNodeId]?.["attr:data-office-kind"]).toBe("slide");
            await a.redo(); await b.idle();
            expect(b.getSlides()).toHaveLength(4);
            expect(b.getStyles().presentation.metadata.presentation.size).toEqual(size);
            expect(b.getSlide("slide.0")!.nodes.get("box-0")!.text).toBe("prefix中文A𠀀-0");
        } finally { await a.dispose(); await b.dispose(); }
    });
});
