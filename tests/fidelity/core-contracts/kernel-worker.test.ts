import { describe, expect, it, vi } from "vitest";
import { readFileSync } from "node:fs";
import { mkdtemp, readFile, rm, writeFile, stat } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import vm from "node:vm";
import { build } from "vite";
import { createKernelClient, DEFAULT_KERNEL_WORKER_URL, resolveDefaultKernelWorkerUrl } from "../../../packages/core/src/worker/kernel-worker-client.js";
import { createKernelEngine } from "../../../packages/core/src/worker/kernel-engine-ts.js";
import { createKernelWorkerServer } from "../../../packages/core/src/worker/kernel-worker-server.js";
import { DOFFI_KERNEL_PROTOCOL, checkKernelMessage, kernelTransportConfig, kernelTransferables, prepareKernelMessage, parseKernelRequest, parseKernelResponse } from "../../../packages/core/src/worker/protocol.js";
import type { KernelMessageEndpoint } from "../../../packages/core/src/worker/protocol.js";
import { createDocumentKernel, DocumentKernelState } from "../../../packages/core/src/kernel/document-kernel.js";
import { encodeChunkManifest, encodeChunkSnapshot, decodeChunkSnapshot, decodeKernelValue } from "../../../packages/core/src/chunk-package/codec.js";
import { encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";

class MemoryEndpoint implements KernelMessageEndpoint {
  peer!: MemoryEndpoint;
  readonly listeners = new Set<(event: { readonly data: unknown }) => void>();
  readonly transfers: readonly ArrayBuffer[][] = [];
  readonly sent: unknown[] = [];
  terminated = false;
  postMessage(message: unknown, transferables: readonly ArrayBuffer[] = []): void {
    (this.transfers as ArrayBuffer[][]).push([...transferables]); this.sent.push(message);
    const data: unknown = structuredClone(message, { transfer: [...transferables] });
    queueMicrotask(() => { for (const listener of this.peer.listeners) listener({ data }); });
  }
  addEventListener(_type: "message", listener: (event: { readonly data: unknown }) => void): void { this.listeners.add(listener); }
  removeEventListener(_type: "message", listener: (event: { readonly data: unknown }) => void): void { this.listeners.delete(listener); }
  terminate(): void { this.terminated = true; }
}
function channel(): [MemoryEndpoint, MemoryEndpoint] { const a = new MemoryEndpoint(), b = new MemoryEndpoint(); a.peer = b; b.peer = a; return [a, b]; }
function manifest(): Uint8Array { return encodeChunkManifest({ formatVersion: 2, documentId: "test", kind: "document", outline: [{ nodeId: "p", chunkId: "one", title: "One", level: 1 }], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin" }, two: { snapshotPath: "chunks/two.snap.bin" } }, assetIndex: {}, versionVector: {} }); }

describe("route C kernel engine and classic Worker", () => {
  it("uses the decoded resync and borrowed export boundaries without exposing the server's snapshot", async () => {
    const source = createDocumentKernel({ actorId: "author" });
    source.insertText("one", 0, "ABC");
    source.compact({ confirmedVector: source.versionVector() });
    source.insertText("one", 3, "D");
    const snapshot = source.exportChunk("one"), engine = createKernelEngine({ actorId: "reader" });
    const exported = vi.spyOn(DocumentKernelState.prototype, "exportChunk");
    const rehydrated = vi.spyOn(DocumentKernelState.prototype, "rehydrateCompactedChunk");
    try {
      await engine.openPackage(manifest());
      const frame = encodeSyncFrame({ kind: "chunkSnapshot", snapshot });
      await expect(engine.applyRemoteFrame(frame)).rejects.toThrow(/loaded/);
      await engine.loadChunk("one", encodeChunkSnapshot({ formatVersion: 3, chunkId: "one", versionVector: {}, operations: [] }));
      expect((await engine.applyRemoteFrame(frame)).operations).toEqual(snapshot.operations);
      const bytes = await engine.exportChunkSnapshot("one");
      expect(decodeChunkSnapshot(bytes)).toEqual(snapshot);
      bytes.fill(0); frame.fill(0);
      expect(decodeChunkSnapshot(await engine.exportChunkSnapshot("one"))).toEqual(snapshot);
      expect(exported).not.toHaveBeenCalled();
      expect(rehydrated).not.toHaveBeenCalled();
    } finally { exported.mockRestore(); rehydrated.mockRestore(); await engine.dispose(); }
  });
  it("rejects sparse-array lengths before schema traversal or transfer", () => {
    expect(() => checkKernelMessage(new Array(1_000_000_000), kernelTransportConfig({ maxMessageBytes: 1024 }))).toThrowError(expect.objectContaining({ code: "ResourceLimitExceeded" }));
    expect(() => checkKernelMessage(new Array(8), kernelTransportConfig())).toThrow(/dense/);
  });
  it.each([true, false])("uses identical request/response behavior inline=%s", async inline => {
    const [clientPort, serverPort] = channel(), server = createKernelWorkerServer(serverPort);
    const client = createKernelClient({ actorId: "human", inlineFallback: inline, createWorker: () => clientPort });
    expect(client.codecKind).toBe("ts-pure"); expect((await client.openPackage(manifest())).chunkIds).toEqual(["one", "two"]);
    const source = createDocumentKernel({ actorId: "human" }), op = source.createLocalOp("one", { kind: "text-insert", left: null, right: null, text: "人类A" });
    source.applyLocalOps([op]);
    const snapshot = encodeChunkSnapshot(source.exportChunk("one"));
    expect((await client.loadChunk("one", snapshot)).text).toBe("人类A");
    if (!inline) expect(snapshot.byteLength).toBe(0);
    expect((await client.readOutline())[0]?.title).toBe("One");
    const op2 = source.createLocalOp("one", { kind: "text-insert", left: { actor: "human", seq: 3 }, right: null, text: "B" });
    expect((await client.applyLocalOps([op2])).applied).toBe(1);
    expect((await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: [op2] }))).applied).toBe(0);
    expect((await client.querySemanticSlice({ chunkIds: ["one"] })).chunks[0]?.text).toBe("人类AB");
    const projection = await client.projectViewport({ chunkIds: ["one"] });
    expect((decodeKernelValue(projection.frame) as { chunks: { text: string }[] }).chunks[0]?.text).toBe("人类AB");
    expect(projection.chunkIds).toEqual(["one"]);
    expect(decodeChunkSnapshot(await client.exportChunkSnapshot("one")).chunkId).toBe("one");
    if (!inline) { expect(clientPort.transfers.some(list => list.length > 0)).toBe(true); expect(serverPort.transfers.some(list => list.length > 0)).toBe(true); }
    await client.dispose(); server.dispose();
    await expect(client.readOutline()).rejects.toMatchObject({ code: "InvalidOperation" });
  });
  it("handles offset binary views without changing their byte window", async () => {
    const [a, b] = channel(), server = createKernelWorkerServer(b), client = createKernelClient({ createWorker: () => a });
    const bytes = manifest(), padded = new Uint8Array(bytes.length + 10); padded.set(bytes, 5);
    expect((await client.openPackage(padded.subarray(5, 5 + bytes.length))).documentId).toBe("test");
    expect(padded.byteLength).toBe(bytes.length + 10); expect(padded[0]).toBe(0); await client.dispose(); server.dispose();
  });
  it("dispatches overlay review, authorized direct compensation and chunk compaction", async () => {
    const [a, b] = channel(), server = createKernelWorkerServer(b), client = createKernelClient({ actorId: "human", allowDirectCommit: true, createWorker: () => a });
    await client.openPackage(manifest());
    const human = createDocumentKernel({ actorId: "human" }), base = human.createLocalOp("one", { kind: "text-insert", left: null, right: null, text: "base" }); human.applyLocalOps([base]);
    await client.loadChunk("one", encodeChunkSnapshot(human.exportChunk("one")));
    const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent", allowDirectCommit: true });
    agent.applyRemoteOps([base]);
    const suggestion = agent.createLocalOp("one", { kind: "text-insert", left: { actor: "human", seq: 4 }, right: null, text: "!" }, { agentRunId: "suggestion" });
    await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: [suggestion] }));
    const pending = (await client.querySemanticSlice({ chunkIds: ["one"] })).chunks[0]!;
    expect(pending.text).toBe("base"); expect(pending.suggestions).toHaveLength(1);
    await client.manageSuggestionBranch({ kind: "acceptHunk", branchId: "sug:suggestion", hunkId: pending.suggestions[0]!.hunkId });
    const direct = agent.createLocalOp("one", { kind: "text-insert", left: { actor: "human", seq: 4 }, right: null, text: "D" }, { branchId: "main", agentRunId: "direct" });
    await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: [direct] }));
    expect((await client.querySemanticSlice({ chunkIds: ["one"] })).chunks[0]!.text).toContain("D");
    expect((await client.revertAgentRun("direct")).applied).toBeGreaterThan(0);
    expect((await client.querySemanticSlice({ chunkIds: ["one"] })).chunks[0]!.text).toBe("base!");
    expect((await client.compact({ confirmedVector: {}, activeAnchors: [{ kind: "item-range", chunkId: "one", start: { actor: "human", seq: 1 }, end: { actor: "human", seq: 4 }, bias: "after", quoteFallback: "base", originalSpans: [{ start: { actor: "human", seq: 1 }, length: 4 }] }] })).runsAfter).toBeGreaterThan(0);
    await expect(client.querySemanticSlice({ chunkIds: ["two"] })).rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(client.request("loadChunk", [123, new Uint8Array()] as unknown as [string, Uint8Array])).rejects.toMatchObject({ code: "InvalidOperation" });
    await client.dispose(); server.dispose();
  });
  it("supports static/default classic Worker URL and host factory priority", async () => {
    const [a, b] = channel(), server = createKernelWorkerServer(b); const calls: unknown[][] = [];
    class FakeWorker { constructor(...args: unknown[]) { calls.push(args); return a; } }
    vi.stubGlobal("Worker", FakeWorker);
    try {
      const normal = createKernelClient(); await normal.readOutline(); expect(calls[0]).toEqual([resolveDefaultKernelWorkerUrl()]);
      expect(DEFAULT_KERNEL_WORKER_URL).toBe("./kernel-worker.js"); expect(new URL(resolveDefaultKernelWorkerUrl()).pathname.endsWith("/worker/kernel-worker.js")).toBe(true); await normal.dispose(); server.dispose();
      const [c, d] = channel(), otherServer = createKernelWorkerServer(d); const injected = createKernelClient({ workerUrl: "/ignored.js", createWorker: () => c });
      await injected.readOutline(); expect(calls).toHaveLength(1); await injected.dispose(); otherServer.dispose();
      const [e, f] = channel(), staticServer = createKernelWorkerServer(f); vi.stubGlobal("Worker", class { constructor(...args: unknown[]) { calls.push(args); return e; } });
      const custom = createKernelClient({ workerUrl: "https://host/kernel.js" }); await custom.readOutline(); expect(calls[1]).toEqual(["https://host/kernel.js"]); await custom.dispose(); staticServer.dispose();
    } finally { vi.unstubAllGlobals(); }
  });
  it("reports a missing WASM implementation explicitly", async () => {
    expect(() => createKernelEngine({ actorId: "a", codecKind: "wasm-single-thread" })).toThrow(expect.objectContaining({ code: "UnsupportedFeature" }));
    const injected = createKernelEngine({ actorId: "a", codecKind: "wasm-single-thread", wasmFactory: () => { const engine = createKernelEngine(); Object.defineProperty(engine, "codecKind", { value: "wasm-single-thread" }); return engine; } });
    expect(injected.codecKind).toBe("wasm-single-thread");
  });
  it("cancels and times out pending RPCs without delivering late values", async () => {
    const [a, b] = channel(), engine = createKernelEngine(); let finish: ((value: readonly []) => void) | undefined;
    engine.readOutline = () => new Promise(resolve => { finish = resolve; });
    const server = createKernelWorkerServer(b, engine), client = createKernelClient({ createWorker: () => a });
    const abort = new AbortController(), pending = client.request("readOutline", [], { signal: abort.signal });
    await new Promise(resolve => setTimeout(resolve, 0)); abort.abort();
    await expect(pending).rejects.toMatchObject({ code: "OperationCancelled" }); finish?.([]);
    await expect(client.request("readOutline", [], { timeoutMs: 5 })).rejects.toMatchObject({ code: "OperationCancelled" }); finish?.([]);
    const lateResponses = b.sent.filter(value => (value as { value?: unknown }).value !== undefined); expect(lateResponses).toEqual([]);
    await client.dispose(); expect(a.terminated).toBe(true); server.dispose();
  });
  it("applies message budgets before parsing, rejects invalid methods and foreign values", () => {
    const config = kernelTransportConfig({ maxMessageBytes: 1024, maxMessageDepth: 4 });
    for (const value of [() => 1, { x: Number.NaN }, new Map(), { x: new Uint8Array(2048) }, { a: { b: { c: { d: { e: 1 } } } } }]) expect(() => checkKernelMessage(value, config)).toThrow();
    const cyclic: { next?: unknown } = {}; cyclic.next = cyclic; expect(() => checkKernelMessage(cyclic, config)).toThrow();
    expect(() => parseKernelRequest({ protocol: DOFFI_KERNEL_PROTOCOL, kind: "request", requestId: 1, method: "unknown", args: [] }, config)).toThrow();
    expect(() => parseKernelRequest({ protocol: DOFFI_KERNEL_PROTOCOL, kind: "cancel", requestId: 1, extra: true }, config)).toThrow();
    expect(() => parseKernelResponse({ protocol: DOFFI_KERNEL_PROTOCOL, kind: "response", requestId: 1, value: "x", error: { code: "Bad", message: "bad" } }, config)).toThrow();
    expect(() => parseKernelResponse({ protocol: "foreign", kind: "response", requestId: 1 }, config)).toThrow();
  });
  it("bounds the entire call while initialization is unresponsive", async () => {
    const [a] = channel(), client = createKernelClient({ createWorker: () => a });
    const controller = new AbortController(), aborted = client.request("readOutline", [], { signal: controller.signal }); controller.abort();
    await expect(aborted).rejects.toMatchObject({ code: "OperationCancelled" });
    await expect(client.request("readOutline", [], { timeoutMs: 5 })).rejects.toMatchObject({ code: "OperationCancelled" });
    expect(a.sent).toHaveLength(1); await client.dispose(); expect(a.terminated).toBe(true);
  });
  it("transfers large arrays without a call-stack spread and isolates partial backing stores", () => {
    const backing = new Uint8Array(2 * 1024 * 1024); backing.set([3, 4, 5], 100);
    const prepared = prepareKernelMessage({ view: backing.subarray(100, 103) }, kernelTransportConfig({ maxMessageBytes: 1024 }));
    expect(prepared.transferables[0]?.byteLength).toBe(3);
    const received = structuredClone(prepared.message, { transfer: prepared.transferables }) as { view: Uint8Array };
    expect([...received.view]).toEqual([3, 4, 5]); expect(received.view.buffer.byteLength).toBe(3); expect(backing.byteLength).toBe(2 * 1024 * 1024);
    expect(kernelTransferables({ array: Array.from({ length: 200_000 }, () => 1), bytes: new Uint8Array(1) })).toHaveLength(1);
  });
  it("bounds direct engine data before recursive schema validation", async () => {
    const engine = createKernelEngine(); let deep: unknown = null;
    for (let i = 0; i < 2000; i++) deep = { nested: deep };
    const malicious = [{ opId: { actor: "kernel", seq: 1 }, clock: 1, chunkId: "one", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "p", key: "x", value: deep } }];
    await expect(engine.applyLocalOps(malicious as Parameters<typeof engine.applyLocalOps>[0])).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    await engine.dispose();
  });
  it.each([true, false])("seeds actor high water before lazy chunk loading inline=%s", async inline => {
    const [a, b] = channel(), server = createKernelWorkerServer(b);
    const client = createKernelClient({ actorId: "human", initialSequence: 25, initialClock: 90, inlineFallback: inline, createWorker: () => a });
    await client.openPackage(encodeChunkManifest({ formatVersion: 2, documentId: "lazy", kind: "document", outline: [], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin", compactedClock: 80 }, two: { snapshotPath: "chunks/two.snap.bin" } }, assetIndex: {}, versionVector: { human: 20 }, allocationHighWater: { actors: { human: 40 }, clock: 120 } }));
    const source = createDocumentKernel({ actorId: "human" }), base = source.createLocalOp("one", { kind: "text-insert", left: null, right: null, text: "x" }); source.applyLocalOps([base]);
    await client.loadChunk("one", encodeChunkSnapshot(source.exportChunk("one")));
    const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" }), suggestion = agent.createLocalOp("one", { kind: "text-insert", left: base.opId, right: null, text: "!" }, { agentRunId: "lazy" });
    await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: [suggestion] }));
    const accepted = await client.manageSuggestionBranch({ kind: "acceptBranch", branchId: "sug:lazy" });
    expect(accepted.operations.every(op => op.opId.actor === "human" && op.opId.seq > 40 && op.clock > 120)).toBe(true);
    expect(accepted.versionVector.human).toBe(1); // Reserved identities were never acknowledged as received.
    await client.dispose(); server.dispose();
  });
  it("bundles the published ESM default as a separate static asset under self-only CSP", async () => {
    const directory = await mkdtemp(join(tmpdir(), "doffi-worker-consumer-"));
    try {
      const entry = join(directory, "entry.mjs"), outDir = join(directory, "dist");
      const publicCore = fileURLToPath(new URL("../../../packages/core/dist/index.js", import.meta.url));
      await writeFile(entry, `export {resolveDefaultKernelWorkerUrl} from ${JSON.stringify(publicCore)};`);
      await build({ root: directory, configFile: false, logLevel: "silent", base: "./", build: { outDir, target: "es2019", minify: false, lib: { entry, formats: ["es"], fileName: () => "client.mjs" } } });
      const source = await readFile(join(outDir, "client.mjs"), "utf8");
      expect(source).not.toContain("data:text/javascript");
      const consumer = await import(pathToFileURL(join(outDir, "client.mjs")).href) as { resolveDefaultKernelWorkerUrl(): string };
      const workerUrl = consumer.resolveDefaultKernelWorkerUrl();
      expect(workerUrl.startsWith("file:")).toBe(true);
      const workerFile = fileURLToPath(workerUrl); expect((await stat(workerFile)).isFile()).toBe(true);
      expect((await readFile(workerFile, "utf8")).startsWith("/*! @license")).toBe(true);
    } finally { await rm(directory, { recursive: true, force: true }); }
  });
  it("boots the actual self-contained IIFE in a secure-context-free Worker-like realm", async () => {
    const [a, b] = channel();
    const context = vm.createContext({ Uint8Array, ArrayBuffer, DataView, TextEncoder, TextDecoder, console, setTimeout, clearTimeout, isSecureContext: false, postMessage: b.postMessage.bind(b) });
    // Real Workers clone plain objects into the receiver's realm. VM has no
    // structured-clone bridge, so reproduce that realm behavior explicitly.
    const cloneInRealm = vm.runInContext("(function clone(value){if(value instanceof Uint8Array||value instanceof ArrayBuffer||!value||typeof value!=='object')return value;const result=Array.isArray(value)?[]:{};for(const key of Object.keys(value))result[key]=clone(value[key]);return result})", context) as (value: unknown) => unknown;
    const bridges = new Map<(event: { data: unknown }) => void, (event: { data: unknown }) => void>();
    context.addEventListener = (_type: "message", listener: (event: { data: unknown }) => void): void => { const bridge = (event: { data: unknown }): void => listener({ data: cloneInRealm(event.data) }); bridges.set(listener, bridge); b.addEventListener("message", bridge); };
    context.removeEventListener = (_type: "message", listener: (event: { data: unknown }) => void): void => { const bridge = bridges.get(listener); if (bridge) b.removeEventListener("message", bridge); };
    vm.runInContext(readFileSync(new URL("../../../packages/core/dist/worker/kernel-worker.js", import.meta.url), "utf8"), context);
    const client = createKernelClient({ createWorker: () => a });
    expect((await client.openPackage(manifest())).documentId).toBe("test"); await client.dispose();
  });
});

it("Wave 0 registers one additional chunk and reviews exact multi-hunk commands over Worker RPC", async () => {
  const [a, b] = channel(), engine = createKernelEngine({ actorId: "review" }), server = createKernelWorkerServer(b, engine);
  const client = createKernelClient({ actorId: "review", createWorker: () => a });
  try {
    await client.openPackage(manifest());
    const kernel = createDocumentKernel({ actorId: "editor" });
    kernel.insertText("one", 0, "A");
    await client.loadChunk("one", encodeChunkSnapshot(kernel.exportChunk("one")));
    const load = vi.spyOn(engine, "loadChunk"), save = vi.spyOn(engine, "exportChunkSnapshot"), open = vi.spyOn(engine, "openPackage");
    await client.registerChunk("three");
    await expect(client.registerChunk("three")).rejects.toThrow();
    await expect(client.registerChunk("../bad")).rejects.toThrow();
    expect([open, load, save].map(spy => spy.mock.calls.length)).toEqual([0, 0, 0]);
    await client.loadChunk("three", encodeChunkSnapshot(kernel.exportChunk("three")));
    const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" });
    const operations = ["one", "three", "one"].map((chunkId, i) =>
      agent.createLocalOp(chunkId, { kind: "map-set", nodeId: "p", key: "x" + i, value: i }));
    await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations }));
    const ids = operations.map(op => "5:agent:" + op.opId.seq);
    const command = { kind: "acceptHunk", branchId: "sug:agent" } as const;
    await expect(client.manageSuggestionBranch({ ...command, hunkIds: [ids[0]!, "missing"] })).rejects.toThrow();
    const query = { chunkIds: ["one", "three"] };
    expect((await client.querySemanticSlice(query)).chunks.every(c => !c.properties.p)).toBe(true);
    const result = await client.manageSuggestionBranch({ ...command, hunkIds: ids.slice(0, 2) });
    expect(result.changedChunkIds).toEqual(["one", "three"]);
    expect((await client.querySemanticSlice(query)).chunks.map(c => c.properties.p)).toEqual([{ x0: 0 }, { x1: 1 }]);
    expect(save).not.toHaveBeenCalled();
    expect(load.mock.calls.map(call => call[0])).toEqual(["three"]);
  } finally { await client.dispose(); server.dispose(); }
});

it("Wave 0 scopes Worker object subtrees, exact cells and five definition kinds without touching a cold chunk", async () => {
  const [a, b] = channel(), engine = createKernelEngine(), server = createKernelWorkerServer(b, engine);
  const client = createKernelClient({ actorId: "reader", createWorker: () => a });
  try {
    await client.openPackage(manifest());
    const source = createDocumentKernel({ actorId: "source" });
    const kinds = ["style", "name", "table", "rule", "master"] as const;
    source.applyLocalOps([
      ...["shape", "child", "outside"].map(nodeId => source.createLocalOp("one", { kind: "tree-create", nodeId,
        parentId: nodeId === "child" ? "shape" : null, nodeKind: "shape", position: nodeId })),
      ...kinds.map(kind => source.createLocalOp("one", { kind: "map-set", nodeId: "root", key: "record:" + kind + ":shared", value: { kind } })),
      source.createLocalOp("one", { kind: "map-set", nodeId: "root", key: "record:style:excluded", value: "cold" }),
      source.createLocalOp("one", { kind: "map-set", nodeId: "child", key: "width", value: 125 }),
      ...[0, 1].map(row => source.createLocalOp("one", { kind: "map-set", nodeId: row + ".0", key: "cell", value: { sheetId: "s", row } })),
    ]);
    await client.loadChunk("one", encodeChunkSnapshot(source.exportChunk("one")));
    const load = vi.spyOn(engine, "loadChunk");
    const { chunks: [slice] } = await client.querySemanticSlice({ targets: [
      { kind: "object", chunkId: "one", nodeId: "shape" },
      { kind: "cells", chunkId: "one", sheetId: "s", row: 1, column: 0, rows: 1, columns: 1 },
      ...kinds.map(definition => ({ kind: "definition" as const, chunkId: "one", definition, id: "shared" })),
    ] });
    expect(slice!.nodes.map(node => node.nodeId).sort()).toEqual(["child", "shape"]);
    expect(slice!.properties.child).toEqual({ width: 125 });
    expect(slice!.properties["1.0"]).toEqual({ cell: { sheetId: "s", row: 1 } });
    expect(slice!.properties["0.0"]).toBeUndefined();
    expect(Object.keys(slice!.properties.root!)).toEqual(kinds.map(kind => "record:" + kind + ":shared"));
    await expect(client.querySemanticSlice({ targets: [{ kind: "paragraph", chunkId: "two", nodeId: "cold" }] })).rejects.toMatchObject({ code: "InvalidOperation" });
    await expect(client.querySemanticSlice({ targets: [{ kind: "cells", chunkId: "one", sheetId: "s", row: 0, column: 0, rows: 500000, columns: 10 }] })).rejects.toMatchObject({ code: "ResourceLimitExceeded" });
    expect(load).not.toHaveBeenCalled();
  } finally { await client.dispose(); server.dispose(); }
});

it("evicts only clean bases, keeps received identities and rehydrates exactly once over RPC", async () => {
  const [a, b] = channel(), engine = createKernelEngine({ actorId: "reader" }), server = createKernelWorkerServer(b, engine);
  const client = createKernelClient({ actorId: "reader", createWorker: () => a });
  try {
    await client.openPackage(manifest());
    const base = createDocumentKernel({ actorId: "source" });
    base.insertText("one", 0, "甲乙");
    base.insertText("two", 0, "丙");
    const bytes = () => encodeChunkSnapshot(base.exportChunk("one"));
    await client.loadChunk("one", bytes());
    await client.loadChunk("two", encodeChunkSnapshot(base.exportChunk("two")));
    const save = vi.spyOn(engine, "exportChunkSnapshot");
    expect(await client.releaseChunk("one")).toBe(true);
    expect(await client.releaseChunk("one")).toBe(false);
    expect((await client.applyLocalOps([])).versionVector).toEqual({ source: 3 });
    await expect(client.querySemanticSlice({ chunkIds: ["one"] })).rejects.toThrow();
    await expect(client.loadChunk("one", encodeChunkSnapshot({ formatVersion: 3, chunkId: "one", operations: [], versionVector: {} }))).rejects.toThrow();
    expect((await client.loadChunk("one", bytes())).text).toBe("甲乙");
    expect(save).not.toHaveBeenCalled();
    await client.applyRemoteFrame(encodeSyncFrame({ kind: "opBatch", operations: [base.insertText("one", 1, "编")] }));
    expect(await client.releaseChunk("one")).toBe(false);
    expect((await client.querySemanticSlice({ chunkIds: ["one", "two"] })).chunks.map(c => c.text)).toEqual(["甲编乙", "丙"]);
  } finally { await client.dispose(); server.dispose(); }
});
