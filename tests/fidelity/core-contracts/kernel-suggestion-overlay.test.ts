import { checkTiming } from "../../performance/shared/timing-budget.js";
import { OpEnvelopeSchema } from "../../../packages/core/src/chunk-package/schema.js";
import { describe, expect, it, vi } from "vitest";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import { utf16RangeToItemAnchor, itemAnchorToUtf16Range } from "../../../packages/core/src/kernel/anchors.js";
import { encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import * as assets from "../../../packages/core/src/document/assets.js";
import type { KernelChunkSnapshot, OpEnvelope } from "../../../packages/core/src/kernel/types.js";

function local(kernel: ReturnType<typeof createDocumentKernel>, payload: OpEnvelope["payload"], chunkId = "c"): OpEnvelope { const op = kernel.createLocalOp(chunkId, payload); kernel.applyLocalOps([op]); return op; }

describe("concurrent suggestions, exact compensation and compaction", () => {
  it("borrows the same main projection before and after a conflicting suggestion decision", () => {
    const a = createDocumentKernel({ actorId: "A" }), b = createDocumentKernel({ actorId: "B" });
    const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" });
    const base = a.insertText("c", 0, "X");
    local(a, { kind: "tree-create", nodeId: "p", parentId: null, position: "0", nodeKind: "paragraph" });
    local(a, { kind: "map-set", nodeId: "p", key: "style", value: { color: "red" } });
    local(a, { kind: "mark", start: base.opId, end: base.opId, key: "bold", value: true, expand: "none" });
    expect(a.projectChunkBorrowed("c")).toEqual(a.projectChunk("c"));
    agent.applyRemoteOps([base]);
    a.applyRemoteOps([agent.deleteText("c", 0, 1, { agentRunId: "r" })]);
    b.loadChunk(a.exportChunk("c"));
    a.acceptBranch("sug:r");
    expect(a.projectChunkBorrowed("c").text).toBe("");
    local(b, { kind: "map-set", nodeId: "other", key: "x", value: 1 }, "other");
    a.applyRemoteOps(b.rejectBranch("sug:r").operations);
    const restored = a.projectChunkBorrowed("c");
    expect(restored.text).toBe("X");
    expect(restored).toEqual(a.projectChunk("c"));
  });
  it("parses external envelopes once and skips schema walks for minted local operations", () => {
    const parse = vi.spyOn(OpEnvelopeSchema, "parse"), k = createDocumentKernel({ actorId: "h" });
    try {
      const minted = k.insertText("c", 0, "typed"); expect(parse).not.toHaveBeenCalled();
      const external = { ...minted, opId: { actor: "outside", seq: 1 } }; k.applyRemoteOps([external]); expect(parse).toHaveBeenCalledTimes(1);
      const receipt = k.applyLocalOps([{ ...minted, opId: { actor: "h", seq: 6 }, payload: { kind: "text-insert", left: null, right: null, text: "external" } }]); expect(receipt.applied).toBe(1); expect(parse).toHaveBeenCalledTimes(2);
    } finally { parse.mockRestore(); }
  });
  it("limits generated mark context to the target chunk's observed identities", () => {
    const k = createDocumentKernel({ actorId: "h" });
    const target = k.insertText("target", 0, "abc"); for (let index = 0; index < 200; index++) k.insertText(`other${index}`, 0, "unrelated");
    const mark = k.createLocalOp("target", { kind: "mark", start: target.opId, end: { actor: "h", seq: 3 }, key: "bold", value: true, expand: "both" });
    expect(mark.payload.kind === "mark" && mark.payload.context).toEqual([{ start: target.opId, length: 3 }]);
  });
  it("requires a Boolean host authorization even for JavaScript callers", () => {
    expect(() => createDocumentKernel({ actorId: "agent", actorKind: "agent", allowDirectCommit: "false" as unknown as boolean })).toThrow(/Boolean/);
  });
  it("defaults authorized Agents to independent overlays while human typing continues on the main branch", () => {
    const human = createDocumentKernel({ actorId: "h" }), a = createDocumentKernel({ actorId: "a", actorKind: "agent", allowDirectCommit: true }), b = createDocumentKernel({ actorId: "b", actorKind: "agent" });
    const base = human.insertText("c", 0, "人类正文"); a.applyRemoteOps([base]); b.applyRemoteOps([base]);
    const one = a.insertText("c", 4, "建议甲", { agentRunId: "one" }), two = b.insertText("c", 4, "建议乙", { agentRunId: "two" }), other = b.insertText("other", 0, "另一块", { agentRunId: "two" });
    expect(one.branchId).toBe("sug:one"); human.applyRemoteOps([one, two, other]);
    human.insertText("c", 0, "继续"); expect(human.projectChunk("c").text).toBe("继续人类正文");
    expect(human.projectChunk("c", "sug:one").text).toBe("继续人类正文建议甲");
    expect(human.projectChunk("c", "sug:two").text).toBe("继续人类正文建议乙");
    human.acceptBranch("sug:one"); human.rejectHunk("sug:two", human.projectChunk("other").suggestions[0]!.hunkId);
    expect(human.projectChunk("c").text).toBe("继续人类正文建议甲");
    expect(human.projectChunk("other").suggestions[0]!.status).toBe("rejected"); human.rejectBranch("sug:two"); expect(human.projectChunk("c").suggestions.every(h => h.status !== "pending")).toBe(true);
    expect(() => b.createLocalOp("c", { kind: "text-insert", left: null, right: null, text: "unsafe" }, { branchId: "main", agentRunId: "unsafe" })).toThrow(/authorization/);
  });

  it("accepts streamed dependent hunks separately across reload and splits deletion spans across accepted aliases", () => {
    const human = createDocumentKernel({ actorId: "h" }), agent = createDocumentKernel({ actorId: "a", actorKind: "agent" });
    const base = human.insertText("c", 0, "X"); agent.applyRemoteOps([base]);
    const A = agent.insertText("c", 1, "A", { agentRunId: "r" }), B = agent.insertText("c", 2, "B", { agentRunId: "r" }); human.applyRemoteOps([B, A]);
    const hunks = human.projectChunk("c").suggestions; human.acceptHunk("sug:r", hunks[0]!.hunkId);
    const reloaded = createDocumentKernel({ actorId: "h" }); reloaded.loadChunk(human.exportChunk("c")); reloaded.acceptHunk("sug:r", hunks[1]!.hunkId);
    expect(reloaded.projectChunk("c").text).toBe("XAB");
    const removal = agent.deleteText("c", 1, 3, { agentRunId: "r" }); expect(removal.payload.kind === "text-delete" && removal.payload.spans[0]!.length).toBe(2);
    reloaded.applyRemoteOps([removal]); reloaded.acceptBranch("sug:r"); expect(reloaded.projectChunk("c").text).toBe("X");
  });

  it("deduplicates concurrent human accepts deterministically and preserves typing attached to either accepted identity", () => {
    const seed = createDocumentKernel({ actorId: "seed" }), op = seed.insertText("c", 0, "X"), agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" }); agent.applyRemoteOps([op]); const suggestion = agent.insertText("c", 1, "S", { agentRunId: "r" });
    const a = createDocumentKernel({ actorId: "a" }), b = createDocumentKernel({ actorId: "b" }); a.applyRemoteOps([op, suggestion]); b.applyRemoteOps([op, suggestion]);
    const acceptA = a.acceptBranch("sug:r"), acceptB = b.acceptBranch("sug:r"), typeA = a.insertText("c", 2, "!"), typeB = b.insertText("c", 2, "?");
    a.applyRemoteOps([typeB, ...acceptB.operations].reverse()); b.applyRemoteOps([...acceptA.operations, typeA]);
    expect(a.projectChunk("c").text).toBe(b.projectChunk("c").text); expect([...a.projectChunk("c").text].sort().join("")).toBe("!?SX"); expect(a.projectChunk("c").suggestions[0]!.status).toBe("accepted");
  });

  it("rebases human insert/delete intent when another concurrent acceptance wins", () => {
    for (const remove of [false, true]) {
      const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" }), suggestion = agent.insertText("c", 0, "X", { agentRunId: "r" });
      const a = createDocumentKernel({ actorId: "A" }), b = createDocumentKernel({ actorId: "B" }); a.applyRemoteOps([suggestion]); b.applyRemoteOps([suggestion]);
      const acceptedA = a.acceptBranch("sug:r"), anchor = utf16RangeToItemAnchor({ chunkId: "c", text: a.text("c") }, 0, 1), acceptedB = b.acceptBranch("sug:r"), edit = remove ? a.deleteText("c", 0, 1) : a.insertText("c", 1, "Y");
      a.applyRemoteOps(acceptedB.operations); b.applyRemoteOps([...acceptedA.operations, edit].reverse()); expect(a.projectChunk("c").text).toBe(remove ? "" : "XY"); expect(b.projectChunk("c").text).toBe(a.projectChunk("c").text);
      expect(itemAnchorToUtf16Range({ chunkId: "c", text: a.text("c") }, anchor)).toEqual(remove ? { status: "needs_reanchor", quoteFallback: "X" } : { status: "ok", from: 0, to: 1 });
      a.compact({ confirmedVector: a.versionVector() }); const reloaded = createDocumentKernel({ actorId: "R" }); reloaded.loadChunk(a.exportChunk("c")); expect(reloaded.projectChunk("c").text).toBe(remove ? "" : "XY");
    }
  });

  it("removes an accepted deletion when a concurrent rejection wins", () => {
    const seed = createDocumentKernel({ actorId: "seed" }), base = seed.insertText("c", 0, "base"), agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" }); agent.applyRemoteOps([base]); const suggestion = agent.deleteText("c", 0, 4, { agentRunId: "r" });
    const a = createDocumentKernel({ actorId: "A" }), b = createDocumentKernel({ actorId: "B" }); a.applyRemoteOps([base, suggestion]); b.applyRemoteOps([base, suggestion]); const accept = a.acceptBranch("sug:r"); local(b, { kind: "map-set", nodeId: "unrelated", key: "x", value: 1 }, "other"); const reject = b.rejectBranch("sug:r");
    a.applyRemoteOps(reject.operations); b.applyRemoteOps(accept.operations); expect(a.projectChunk("c").suggestions[0]!.status).toBe("rejected"); expect(a.projectChunk("c").text).toBe("base"); expect(b.projectChunk("c").text).toBe("base");
  });

  it("compensates direct text edits locally, retaining subsequent human insertion and overlapping human deletion", () => {
    const human = createDocumentKernel({ actorId: "h", allowDirectCommit: true }), agent = createDocumentKernel({ actorId: "a", actorKind: "agent", allowDirectCommit: true });
    const base = human.insertText("c", 0, "ABCD"); agent.applyRemoteOps([base]);
    const deletion = agent.deleteText("c", 1, 3, { branchId: "main", agentRunId: "r" }), insertion = agent.insertText("c", 1, "X", { branchId: "main", agentRunId: "r" }); human.applyRemoteOps([insertion, deletion]);
    const typing = human.insertText("c", 2, "!"), overlapping = local(human, { kind: "text-delete", spans: [{ start: { actor: "h", seq: 2 }, length: 1 }] });
    agent.applyRemoteOps([typing, overlapping]); const inverse = human.revertAgentRun("r"); agent.applyRemoteOps(inverse.operations);
    expect(human.projectChunk("c").text).toBe(agent.projectChunk("c").text); expect([...human.projectChunk("c").text].sort().join("")).toBe("!ACD");
    expect(inverse.operations.every(item => item.payload.kind === "text-delete" || item.payload.kind === "text-restore")).toBe(true);
  });

  it("restores absent map properties and only the Agent-owned parts of overlapping rich text", () => {
    const h = createDocumentKernel({ actorId: "h", allowDirectCommit: true }), a = createDocumentKernel({ actorId: "a", actorKind: "agent", allowDirectCommit: true });
    const base = h.insertText("c", 0, "abcd"); a.applyRemoteOps([base]);
    const map = a.createLocalOp("c", { kind: "map-set", nodeId: "p", key: "align", value: "center" }, { branchId: "main", agentRunId: "r" }), mark = a.createLocalOp("c", { kind: "mark", start: base.opId, end: { actor: "h", seq: 4 }, key: "bold", value: true, expand: "both" }, { branchId: "main", agentRunId: "r" }); a.applyLocalOps([map, mark]); h.applyRemoteOps([map, mark]);
    local(h, { kind: "map-set", nodeId: "p", key: "spacing", value: 1.5 });
    local(h, { kind: "mark", start: { actor: "h", seq: 2 }, end: { actor: "h", seq: 3 }, key: "bold", value: false, expand: "none" });
    h.revertAgentRun("r"); const projection = h.projectChunk("c"); expect(projection.properties.p).toEqual({ spacing: 1.5 }); expect(projection.marks).toEqual([{ from: 1, to: 3, key: "bold", value: false }]);
  });

  it("resolves concurrent mark/unmark and all four boundary expansion policies over merged runs", () => {
    for (const expand of ["none", "before", "after", "both"] as const) {
      const writer = createDocumentKernel({ actorId: "w" }), marker = createDocumentKernel({ actorId: "m" });
      const base = writer.insertText("c", 0, "ab"); marker.applyRemoteOps([base]);
      const mark = local(marker, { kind: "mark", start: base.opId, end: { actor: "w", seq: 2 }, key: "bold", value: true, expand });
      const after = writer.insertText("c", 2, "YZ"), before = writer.insertText("c", 0, "X"); writer.applyRemoteOps([mark]); marker.applyRemoteOps([before, after]);
      const from = expand === "before" || expand === "both" ? 0 : 1, to = expand === "after" || expand === "both" ? 5 : 3;
      expect(writer.projectChunk("c").marks).toEqual([{ from, to, key: "bold", value: true }]); expect(marker.projectChunk("c").marks).toEqual(writer.projectChunk("c").marks);
      const unmark = local(writer, { kind: "mark", start: { actor: "w", seq: 1 }, end: { actor: "w", seq: 2 }, key: "bold", value: false, expand: "none" }); marker.applyRemoteOps([unmark]); expect(marker.projectChunk("c").marks.some(span => span.from === 1 && span.to === 3 && span.value === false)).toBe(true);
    }
    const k = createDocumentKernel({ actorId: "k" }); k.insertText("c", 0, "ab"); k.insertText("c", 1, "X"); const b = k.text("c").itemAt(2); local(k, { kind: "mark", start: b, end: b, key: "eastAsia", value: "宋体", expand: "both" }); expect(k.projectChunk("c").marks).toEqual([{ from: 2, to: 3, key: "eastAsia", value: "宋体" }]);
  });

  it("preserves partial restore intent under either delivery order and snapshot compaction", () => {
    const author = createDocumentKernel({ actorId: "a" }), base = author.insertText("c", 0, "ABCD"), deletion = author.deleteText("c", 0, 4), restoration = author.createLocalOp("c", { kind: "text-restore", deletion: deletion.opId, spans: [{ start: { actor: "a", seq: 2 }, length: 1 }] });
    const one = createDocumentKernel({ actorId: "one" }), two = createDocumentKernel({ actorId: "two" }); one.applyRemoteOps([base, deletion, restoration]); two.applyRemoteOps([restoration, base, deletion]); expect(one.projectChunk("c").text).toBe("B"); expect(two.projectChunk("c").text).toBe("B");
    two.compact({ confirmedVector: two.versionVector() }); const third = createDocumentKernel({ actorId: "third" }); third.loadChunk(two.exportChunk("c")); third.applyRemoteOps([deletion, restoration]); expect(third.projectChunk("c").text).toBe("B");
    let checkpoint = third.exportChunk("c");
    for (let cycle = 0; cycle < 4; cycle++) {
      const reopened = createDocumentKernel({ actorId: "third" }); reopened.loadChunk(checkpoint); reopened.compact({ confirmedVector: reopened.versionVector() }); const next = reopened.exportChunk("c");
      expect(next.stateCheckpoint!.text!.restoredRanges).toEqual(checkpoint.stateCheckpoint!.text!.restoredRanges); checkpoint = next;
    }
  });

  it("does not reanchor a fully deleted original quote to replacement text between its dead endpoints", () => {
    const k = createDocumentKernel({ actorId: "a" }), base = k.insertText("c", 0, "ABC"), anchor = utf16RangeToItemAnchor({ chunkId: "c", text: k.text("c") }, 0, 3), original = k.text("c").deletePayload(0, 3); k.insertText("c", 1, "replacement"); local(k, original);
    expect(k.projectChunk("c").text).toBe("replacement"); expect(itemAnchorToUtf16Range({ chunkId: "c", text: k.text("c") }, anchor)).toEqual({ status: "needs_reanchor", quoteFallback: "ABC" }); expect(base.payload.kind).toBe("text-insert");
  });

  it("compresses snapshot envelopes, retires confirmed tombstones and preserves exact anchored/causal continuation", () => {
    const k = createDocumentKernel({ actorId: "a" }); for (let i = 0; i < 1000; i++) k.insertText("c", i, "x");
    const anchor = utf16RangeToItemAnchor({ chunkId: "c", text: k.text("c") }, 400, 410), deletion = k.deleteText("c", 400, 410), before = encodeChunkSnapshot(k.exportChunk("c")).length;
    const pinned = k.compact({ confirmedVector: k.versionVector(), activeAnchors: [anchor] }); expect(pinned.tombstonesRemoved).toBe(0);
    k.insertText("expired", 0, "retire"); k.deleteText("expired", 0, 6);
    const retired = k.compact({ confirmedVector: k.versionVector(), activeAnchors: [anchor] }); expect(retired.tombstonesRemoved).toBeGreaterThan(0);
    const compacted = k.exportChunk("c"); expect(encodeChunkSnapshot(compacted).length).toBeLessThan(before / 10); expect(compacted.operations).toHaveLength(0);
    const clone = createDocumentKernel({ actorId: "b" }); clone.loadChunk(compacted); expect(itemAnchorToUtf16Range({ chunkId: "c", text: clone.text("c") }, anchor).status).toBe("needs_reanchor");
    const restore = clone.createLocalOp("c", { kind: "text-restore", spans: deletion.payload.kind === "text-delete" ? deletion.payload.spans : [], deletion: deletion.opId }); clone.applyLocalOps([restore]); k.applyRemoteOps([restore]); expect(k.projectChunk("c")).toEqual(clone.projectChunk("c")); expect(itemAnchorToUtf16Range({ chunkId: "c", text: clone.text("c") }, anchor)).toEqual({ status: "ok", from: 400, to: 410 });
  });

  it("rejects malformed checkpoint graphs atomically and respects unloaded-chunk actor high-water marks", () => {
    const root = createDocumentKernel({ actorId: "a" }); root.insertText("c", 0, "AB"); root.insertText("other", 0, "C"); const snapshot = root.exportChunk("c"), lazy = createDocumentKernel({ actorId: "a" }); lazy.loadChunk(snapshot); expect(lazy.insertText("c", 2, "D").opId.seq).toBe(4);
    root.compact({ confirmedVector: root.versionVector() }); const checkpoint = root.exportChunk("c");
    const malformed: KernelChunkSnapshot = { ...checkpoint, stateCheckpoint: { ...checkpoint.stateCheckpoint!, text: { ...checkpoint.stateCheckpoint!.text!, runs: [{ start: [0, 1], text: "X", parent: [0, 2], side: "right", rightOrigin: null, leftOrigin: [0, 2], deletions: [] }, { start: [0, 2], text: "Y", parent: [0, 1], side: "right", rightOrigin: null, leftOrigin: [0, 1], deletions: [] }] } } };
    const target = createDocumentKernel({ actorId: "target" }); expect(() => target.loadChunk(malformed)).toThrow(/cycle/); expect(target.chunkIds()).toEqual([]);
    const overlap: KernelChunkSnapshot = { ...checkpoint, stateCheckpoint: { ...checkpoint.stateCheckpoint!, text: { ...checkpoint.stateCheckpoint!.text!, runs: [{ ...checkpoint.stateCheckpoint!.text!.runs[0]! }, { ...checkpoint.stateCheckpoint!.text!.runs[0]!, start: [0, 2] }] } } }; expect(() => target.loadChunk(overlap)).toThrow(); expect(target.chunkIds()).toEqual([]);
  });

  it("replays cycle-forming moves safely and keeps separate property registers", () => {
    const a = createDocumentKernel({ actorId: "a" }), b = createDocumentKernel({ actorId: "b" }); const nodes = [local(a, { kind: "tree-create", nodeId: "A", parentId: null, position: "a", nodeKind: "paragraph" }), local(a, { kind: "tree-create", nodeId: "B", parentId: null, position: "b", nodeKind: "paragraph" })]; b.applyRemoteOps(nodes);
    const left = local(a, { kind: "tree-move", nodeId: "A", parentId: "B", position: "a" }), right = local(b, { kind: "tree-move", nodeId: "B", parentId: "A", position: "b" }), align = local(a, { kind: "map-set", nodeId: "A", key: "align", value: "center" }), space = local(b, { kind: "map-set", nodeId: "A", key: "spacing", value: 2 }); a.applyRemoteOps([right, space]); b.applyRemoteOps([align, left]); expect(a.projectChunk("c")).toEqual(b.projectChunk("c")); expect(a.projectChunk("c").nodes.map(node => [node.nodeId, node.parentId])).toEqual([["A", "B"], ["B", null]]); expect(a.projectChunk("c").properties.A).toEqual({ align: "center", spacing: 2 });
  });

  it("performs no asset digest across 100 local hot-path edits and projections", () => {
    const digest = vi.spyOn(assets, "assetDigest"), kernel = createDocumentKernel({ actorId: "hot" });
    for (let i = 0; i < 100; i++) { kernel.insertText("c", i, "x"); kernel.projectChunk("c"); }
    expect(digest).toHaveBeenCalledTimes(0); digest.mockRestore();
  });

  it("buffers huge missing spans with bounded interval work and keeps opaque Agent branches path-safe", () => {
    const k = createDocumentKernel({ actorId: "h" }), started = performance.now(); local(k, { kind: "text-delete", spans: [{ start: { actor: "missing", seq: 1 }, length: 1_000_000_000_000 }] }); checkTiming("Kernel missing span", performance.now() - started, 50);
    const one = createDocumentKernel({ actorId: "x/y", actorKind: "agent" }), two = createDocumentKernel({ actorId: "x%2Fy", actorKind: "agent" }); expect(one.insertText("c", 0, "X").branchId).toBe("sug:x%2Fy"); expect(two.insertText("c", 0, "X").branchId).toBe("sug:x%252Fy");
  });

  it("isolates mutable projections while returning the SDK-owned readonly local envelope", () => {
    const kernel = createDocumentKernel({ actorId: "h" }), op = kernel.createLocalOp("c", { kind: "map-set", nodeId: "p", key: "data", value: { nested: [1] } }), receipt = kernel.applyLocalOps([op]);
    const projection = kernel.projectChunk("c"); (projection.properties.p!.data as { nested: number[] }).nested[0] = 99;
    expect(receipt.operations[0]).toBe(op);
    const external: OpEnvelope = { ...op, opId: { actor: "remote", seq: 1 }, clock: 2, payload: { kind: "map-set", nodeId: "p", key: "data", value: { nested: [1] } } }; kernel.applyRemoteOps([external]);
    (external.payload as unknown as { value: { nested: number[] } }).value.nested[0] = 88; expect(kernel.projectChunk("c").properties.p!.data).toEqual({ nested: [1] });
  });
});
