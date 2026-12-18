import { describe, expect, it } from "vitest";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import type { ActorPresence, DocumentKernel, KernelOpPayload, OpEnvelope, SyncTransport } from "../../../packages/core/src/kernel/types.js";
import type { ChunkManifest } from "../../../packages/core/src/chunk-package/schema.js";
import { InMemoryChunkStore, InMemorySyncRelay, readChunkPackage } from "../../../packages/core/src/chunk-package/memory-store.js";
import { decodeSyncFrame, encodeSyncFrame } from "../../../packages/core/src/chunk-package/sync-codec.js";
import { encodeChunkSnapshot, encodeOpLogFrame } from "../../../packages/core/src/chunk-package/codec.js";

describe("three-client memory collaboration", () => {
  it("streams human typing, presence and Agent overlays, partially accepts, reconnects and reloads identical chunks", async () => {
    const relay = new InMemorySyncRelay();
    interface Client { readonly kernel: DocumentKernel; readonly transport: SyncTransport; readonly journal: OpEnvelope[]; readonly presence: ActorPresence[] }
    async function client(actorId: string, actorKind: "human" | "agent"): Promise<Client> {
      const kernel = createDocumentKernel({ actorId, actorKind }), transport = relay.createTransport(), journal: OpEnvelope[] = [], presence: ActorPresence[] = [];
      transport.onSyncFrame(bytes => {
        const frame = decodeSyncFrame(bytes);
        if (frame.kind === "opBatch") { kernel.applyRemoteOps(frame.operations); journal.push(...frame.operations); }
        if (frame.kind === "presence") presence.push(frame.presence);
        if (frame.kind === "stateVector") {
          const missing = journal.filter(op => op.opId.seq > (frame.versionVector[op.opId.actor] ?? 0));
          if (missing.length) transport.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations: missing }));
        }
      });
      transport.onPresence(value => presence.push(value)); await transport.connect("test-doc"); return { kernel, transport, journal, presence };
    }
    const [a, b, c] = await Promise.all([client("A", "human"), client("B", "human"), client("C", "agent")]);
    function send(client: Client, operations: readonly OpEnvelope[]): void { client.journal.push(...operations); client.transport.sendSyncFrame(encodeSyncFrame({ kind: "opBatch", operations })); }
    function local(client: Client, chunkId: string, payload: KernelOpPayload, branch?: `sug:${string}`): OpEnvelope {
      const operation = client.kernel.createLocalOp(chunkId, payload, branch ? { branchId: branch, agentRunId: "run" } : undefined); client.kernel.applyLocalOps([operation]); send(client, [operation]); return operation;
    }
    const hello = local(a, "one", { kind: "text-insert", left: null, right: null, text: "Hello" });
    expect([a, b, c].map(peer => peer.kernel.projectChunk("one").text)).toEqual(["Hello", "Hello", "Hello"]);
    const end = { actor: hello.opId.actor, seq: hello.opId.seq + 4 };
    local(c, "one", { kind: "text-insert", left: end, right: null, text: " AI" }, "sug:run");
    local(c, "two", { kind: "text-insert", left: null, right: null, text: "Second block" }, "sug:run");
    local(b, "one", { kind: "text-insert", left: end, right: null, text: "!" });
    expect(a.kernel.projectChunk("one").text).toBe("Hello!");
    expect(a.kernel.projectChunk("one", "sug:run").text).toContain(" AI");
    expect(a.kernel.projectChunk("one", "sug:run").text).toContain("!");
    a.transport.sendPresence({ actorId: "A", actorKind: "human", chunkId: "one", status: "typing" });
    c.transport.sendSyncFrame(encodeSyncFrame({ kind: "presence", presence: { actorId: "C", actorKind: "agent", chunkId: "two", agentRunId: "run", status: "thinking" } }));
    expect(b.presence.map(p => [p.actorId, p.status])).toEqual([["A", "typing"], ["C", "thinking"]]);
    const hunk = a.kernel.projectChunk("one").suggestions.find(h => h.status === "pending")!;
    const accepted = a.kernel.manageSuggestionBranch({ kind: "acceptHunk", branchId: "sug:run", hunkId: hunk.hunkId }); send(a, accepted.operations);
    expect(a.kernel.projectChunk("one").text).toContain(" AI"); expect(a.kernel.projectChunk("one").text).toContain("!");
    expect(a.kernel.projectChunk("two").text).toBe(""); expect(a.kernel.projectChunk("two").suggestions.some(h => h.status === "pending")).toBe(true);

    // Offline input uses the same local kernel; reconnection is a host-owned exchange of frames.
    b.transport.disconnect();
    const offline = b.kernel.createLocalOp("two", { kind: "text-insert", left: null, right: null, text: "Offline human" }); b.kernel.applyLocalOps([offline]); b.journal.push(offline);
    local(a, "one", { kind: "text-insert", left: null, right: hello.opId, text: "人" });
    await b.transport.connect("test-doc"); send(b, [offline]); b.transport.sendSyncFrame(encodeSyncFrame({ kind: "stateVector", versionVector: b.kernel.versionVector() }));
    for (const peer of [b, c]) for (const chunkId of ["one", "two"]) expect(peer.kernel.projectChunk(chunkId)).toEqual(a.kernel.projectChunk(chunkId));

    const rejected = a.kernel.manageSuggestionBranch({ kind: "rejectBranch", branchId: "sug:run" }); send(a, rejected.operations);
    expect(a.kernel.projectChunk("two").text).toBe("Offline human");
    const manifest: ChunkManifest = { formatVersion: 2, documentId: "test-doc", kind: "document", outline: [], chunkIndex: { one: { snapshotPath: "chunks/one.snap.bin", opLogPath: "chunks/one.oplog.bin" }, two: { snapshotPath: "chunks/two.snap.bin", opLogPath: "chunks/two.oplog.bin" } }, assetIndex: {}, versionVector: a.kernel.versionVector() };
    const store = new InMemoryChunkStore(manifest);
    for (const chunkId of ["one", "two"]) {
      const chunk = a.kernel.exportChunk(chunkId), clock = Math.max(0, ...chunk.operations.map(op => op.clock));
      await store.writeChunkDelta(chunkId, encodeOpLogFrame(chunk.operations)); await store.commitChunkSnapshot(chunkId, encodeChunkSnapshot(chunk), clock);
    }
    const reopened = createDocumentKernel({ actorId: "reopened" }); for (const chunk of (await readChunkPackage(store, ["one", "two"])).chunks) reopened.loadChunk(chunk);
    for (const chunkId of ["one", "two"]) expect(reopened.projectChunk(chunkId)).toEqual(a.kernel.projectChunk(chunkId));
    for (const peer of [a, b, c]) peer.transport.disconnect();
  });
  it("isolates authorized document channels and disconnects listeners", async () => {
    const relay = new InMemorySyncRelay(), a = relay.createTransport(), b = relay.createTransport(), outsider = relay.createTransport(), received: Uint8Array[] = [];
    await a.connect("allowed"); await b.connect("allowed"); await outsider.connect("different");
    const remove = b.onSyncFrame(frame => received.push(frame)); outsider.onSyncFrame(() => { throw new Error("Cross-document leak"); });
    const frame = encodeSyncFrame({ kind: "chunkRequest", chunkIds: ["one"] }); a.sendSyncFrame(frame); expect(received).toEqual([frame]); expect(received[0]).not.toBe(frame);
    remove(); a.sendSyncFrame(frame); expect(received).toHaveLength(1); a.disconnect(); expect(() => a.sendSyncFrame(frame)).toThrow(); b.disconnect(); outsider.disconnect();
  });
});

import { BoundedSyncHistory } from "../../../packages/core/src/chunk-package/sync-history.js";
import { respondToStateVector } from "../../../packages/core/src/chunk-package/snapshot-sync.js";

it("passes a whole unsliced delta to format-specific framing so page headers can go first", async () => {
  const source = createDocumentKernel({ actorId: "a" }), history = new BoundedSyncHistory();
  const store = new InMemoryChunkStore({ formatVersion: 2, documentId: "deck", kind: "presentation",
    chunkIndex: { page: { snapshotPath: "chunks/page.snap.bin" } }, outline: [], assetIndex: {}, versionVector: {} });
  const ops = Array.from({ length: 300 }, (_, i) => source.createLocalOp("page", {
    kind: "map-set", nodeId: "root", key: i === 299 ? "slide" : "key-" + i, value: i,
  }));
  for (const op of ops) history.observe(op);
  const batches: (readonly OpEnvelope[])[] = [], sent: Uint8Array[] = [];
  await respondToStateVector({ store, history, peer: {}, unflushed: new Set(), importPrefix: "presentation-import:",
    loadedSnapshot: () => undefined, send: data => sent.push(data), sendDelta: delta => batches.push(delta) });
  expect(batches).toEqual([ops]); expect(sent).toHaveLength(0);
});
