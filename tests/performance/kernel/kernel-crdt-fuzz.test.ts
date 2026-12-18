import { checkTiming } from "../shared/timing-budget.js";
import { describe, expect, it } from "vitest";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import { KernelPeritext } from "../../../packages/core/src/kernel/peritext.js";
import { itemKey } from "../../../packages/core/src/kernel/fugue-text.js";
import { itemAnchorToUtf16Range, utf16RangeToItemAnchor } from "../../../packages/core/src/kernel/anchors.js";
import { encodeChunkSnapshot, decodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import type { OpEnvelope } from "../../../packages/core/src/kernel/types.js";

function random(seed: number): () => number { let x = seed; return () => { x ^= x << 13; x ^= x >>> 17; x ^= x << 5; return (x >>> 0) / 4294967296; }; }
function shuffle<T>(input: readonly T[], rand: () => number): T[] { const output = [...input]; for (let i = output.length - 1; i; i--) { const at = Math.floor(rand() * (i + 1)); [output[i], output[at]] = [output[at]!, output[i]!]; } return output; }

describe("first-party run-compressed FugueMax kernel", () => {
  it("orders reverse right origins (the FugueMax AXYBC anomaly) and concurrent forward/backward runs", () => {
    const a = createDocumentKernel({ actorId: "a" }), b = createDocumentKernel({ actorId: "b" }), c = createDocumentKernel({ actorId: "c" });
    const A = a.insertText("c", 0, "A"), B = b.insertText("c", 0, "B"), C = c.insertText("c", 0, "C");
    const x = createDocumentKernel({ actorId: "x" }), y = createDocumentKernel({ actorId: "y" });
    x.applyRemoteOps([A, C]); y.applyRemoteOps([A, B]);
    const X = x.insertText("c", 1, "X"), Y = y.insertText("c", 1, "Y");
    for (const order of [[X, Y, C, A, B], [Y, B, A, X, C], [C, B, A, Y, X]]) {
      const replica = createDocumentKernel({ actorId: "replica" }); replica.applyRemoteOps(order); expect(replica.projectChunk("c").text).toBe("AXYBC");
    }
    const forwards = [createDocumentKernel({ actorId: "left" }), createDocumentKernel({ actorId: "right" })];
    const operations: OpEnvelope[] = [];
    for (const [i, text] of ["abc", "XYZ"].entries()) for (const char of text) operations.push(forwards[i]!.insertText("f", forwards[i]!.text("f").length, char));
    for (const replica of forwards) { replica.applyRemoteOps([...operations].reverse()); expect(replica.projectChunk("f").text).toBe("abcXYZ"); }
    const backwards = [createDocumentKernel({ actorId: "left" }), createDocumentKernel({ actorId: "right" })], backOps: OpEnvelope[] = [];
    for (const [i, text] of ["cba", "ZYX"].entries()) for (const char of text) backOps.push(backwards[i]!.insertText("b", 0, char));
    for (const replica of backwards) { replica.applyRemoteOps([...backOps].reverse()); expect(replica.projectChunk("b").text).toBe("abcXYZ"); }
  });

  it("runs >=10,000 seeded operations over 5 partitioned human/Agent replicas under 2 seconds", () => {
    const seed = 0x51f0a23, rand = random(seed), started = performance.now();
    const replicas = [0, 1, 2, 3, 4].map(i => createDocumentKernel({ actorId: `peer${i}`, actorKind: i < 3 ? "human" : "agent" }));
    const operations: OpEnvelope[] = [], queues: OpEnvelope[][] = replicas.map(() => []);
    const broadcast = (source: number, op: OpEnvelope): void => { operations.push(op); for (let i = 0; i < replicas.length; i++) if (i !== source) { queues[i]!.push(op); if (rand() < .15) queues[i]!.push(op); } };
    for (let i = 0; i < 16; i++) {
      const op = replicas[0]!.createLocalOp("tree", { kind: "tree-create", nodeId: `n${i}`, parentId: null, position: `${i}`.padStart(2, "0"), nodeKind: "paragraph" });
      replicas[0]!.applyLocalOps([op]); broadcast(0, op);
    }
    for (let step = 0; step < 10_000; step++) {
      const actorIndex = Math.floor(rand() * replicas.length), kernel = replicas[actorIndex]!, chunkId = `text${Math.floor(rand() * 32)}`, chance = rand();
      let op: OpEnvelope;
      if (actorIndex >= 3) {
        // Independent hunks pin main identities; two live Agent branches share every text chunk.
        const text = kernel.text(chunkId), at = Math.floor(rand() * (text.length + 1));
        op = kernel.createLocalOp(chunkId, text.insertPayload(at, String.fromCharCode(97 + step % 26)), { agentRunId: `run${actorIndex}` }); kernel.applyLocalOps([op]);
      } else if (chance < .48 || kernel.text(chunkId).length === 0) {
        const text = kernel.text(chunkId); op = kernel.insertText(chunkId, Math.floor(rand() * (text.length + 1)), step % 71 === 0 ? "中😀" : String.fromCharCode(65 + step % 26));
      } else if (chance < .64) {
        const text = kernel.text(chunkId), from = Math.floor(rand() * text.length); op = kernel.deleteText(chunkId, from, Math.min(text.length, from + 1 + Math.floor(rand() * 3)));
      } else if (chance < .78) {
        const text = kernel.text(chunkId), from = Math.floor(rand() * text.length), to = Math.min(text.length, from + 1 + Math.floor(rand() * 7));
        op = kernel.createLocalOp(chunkId, { kind: "mark", start: text.itemAt(from), end: text.itemAt(to - 1), key: step % 2 ? "bold" : "eastAsia", value: step % 2 ? step % 3 !== 0 : "宋体", expand: ["none", "before", "after", "both"][step % 4] as "none" | "before" | "after" | "both" }); kernel.applyLocalOps([op]);
      } else if (chance < .9) {
        const node = Math.floor(rand() * 16), parent = Math.floor(rand() * 16);
        op = kernel.createLocalOp("tree", { kind: "tree-move", nodeId: `n${node}`, parentId: `n${parent}`, position: `${step}` }); kernel.applyLocalOps([op]);
      } else {
        op = kernel.createLocalOp("tree", { kind: "map-set", nodeId: `n${Math.floor(rand() * 16)}`, key: step % 2 ? "align" : "lineSpacing", value: step % 2 ? "center" : step }); kernel.applyLocalOps([op]);
      }
      broadcast(actorIndex, op);
      if (step % 13 === 0) {
        const receiver = Math.floor(rand() * replicas.length);
        // The middle 5,000 ops split peers into disconnected groups.
        const eligible = queues[receiver]!.filter(frame => step < 2000 || step > 7000 || (Number(frame.opId.actor.slice(4)) < 3) === (receiver < 3));
        if (eligible.length) {
          const delivery = eligible[Math.floor(rand() * eligible.length)]!, index = queues[receiver]!.indexOf(delivery); queues[receiver]!.splice(index, 1); replicas[receiver]!.applyRemoteOps([delivery]);
        }
      }
      if (step % 251 === 0 && actorIndex < 3) {
        const branch = `sug:run${3 + step % 2}` as const, hunk = kernel.projectChunk(chunkId).suggestions.find(h => h.branchId === branch && h.status === "pending");
        if (hunk && hunk.operation.payload.kind === "text-insert" && [hunk.operation.payload.left, hunk.operation.payload.right].every(id => id === null || kernel.text(chunkId).has(id))) {
          const result = step % 2 ? kernel.acceptHunk(branch, hunk.hunkId) : kernel.rejectHunk(branch, hunk.hunkId);
          for (const generated of result.operations) broadcast(actorIndex, generated);
        }
      }
    }
    const generatedAt = performance.now();
    // Reconnect in independently shuffled order, with arbitrary duplicate frames.
    for (let i = 0; i < replicas.length; i++) {
      const delivery = shuffle(queues[i]!, rand); for (let offset = 0; offset < delivery.length; offset += 128) replicas[i]!.applyRemoteOps(delivery.slice(offset, offset + 128));
    }
    const mergedAt = performance.now();
    for (const chunkId of replicas[0]!.chunkIds()) {
      const canonical = replicas[0]!.projectChunk(chunkId), snapshot = encodeChunkSnapshot(replicas[0]!.exportChunk(chunkId));
      for (const replica of replicas.slice(1)) {
        expect(JSON.stringify(replica.projectChunk(chunkId))).toBe(JSON.stringify(canonical));
        const bytes = encodeChunkSnapshot(replica.exportChunk(chunkId)); expect(bytes.length === snapshot.length && bytes.every((value, index) => value === snapshot[index])).toBe(true);
      }
    }
    for (const replica of replicas) {
      const nodes = replica.projectChunk("tree").nodes, ids = new Set(nodes.map(node => node.nodeId));
      for (const node of nodes) {
        const visited = new Set([node.nodeId]); let parent = node.parentId;
        while (parent !== null) { expect(ids.has(parent)).toBe(true); expect(visited.has(parent)).toBe(false); visited.add(parent); parent = nodes.find(candidate => candidate.nodeId === parent)!.parentId; }
      }
    }
    const elapsed = performance.now() - started;
    console.info(`kernel fuzz seed=0x${seed.toString(16)} generated=${operations.length} replicas=5 elapsedMs=${elapsed.toFixed(2)} generateMs=${(generatedAt-started).toFixed(2)} mergeMs=${(mergedAt-generatedAt).toFixed(2)}`);
    expect(operations.length).toBeGreaterThanOrEqual(10_000); checkTiming("CRDT 10k operations", elapsed, 2000);
  });

  it("compresses sequential characters into runs and precisely splits only edited boundaries", () => {
    const kernel = createDocumentKernel({ actorId: "writer" }), started = performance.now(), rand = random(0x7347);
    for (let i = 0; i < 10_000; i++) kernel.insertText("c", i, "字");
    expect(kernel.text("c").runCount).toBe(1);
    for (let i = 0; i < 100; i++) {
      const at = 1 + Math.floor(rand() * (kernel.text("c").length - 2));
      if (i % 2) kernel.deleteText("c", at, at + 1); else kernel.insertText("c", at, "😀");
    }
    const elapsed = performance.now() - started, average = elapsed / 10100;
    console.info(`kernel sequential+middle ops=10100 elapsedMs=${elapsed.toFixed(2)} averageMs=${average.toFixed(6)} runs=${kernel.text("c").runCount}`);
    checkTiming("CRDT average edit", average, .1); expect(kernel.text("c").runCount).toBeLessThan(400);
  });

  it("keeps UTF-16 anchors exact across insert/delete, partial deletion, checkpoint and causal continuation", () => {
    const kernel = createDocumentKernel({ actorId: "a" }); kernel.insertText("c", 0, "前😀目标后");
    const anchor = utf16RangeToItemAnchor({ chunkId: "c", text: kernel.text("c") }, 3, 5);
    for (let i = 0; i < 100; i++) { kernel.insertText("c", 0, "前"); kernel.insertText("c", kernel.text("c").length, "后"); }
    expect(itemAnchorToUtf16Range({ chunkId: "c", text: kernel.text("c") }, anchor)).toEqual({ status: "ok", from: 103, to: 105 });
    kernel.deleteText("c", 103, 104);
    expect(itemAnchorToUtf16Range({ chunkId: "c", text: kernel.text("c") }, anchor)).toEqual({ status: "ok", from: 103, to: 104 });
    kernel.compact({ confirmedVector: kernel.versionVector(), activeAnchors: [anchor] });
    const clone = createDocumentKernel({ actorId: "b" }); clone.loadChunk(kernel.exportChunk("c"));
    expect(itemAnchorToUtf16Range({ chunkId: "c", text: clone.text("c") }, anchor)).toEqual({ status: "ok", from: 103, to: 104 });
    const future = clone.insertText("c", 103, "续"); kernel.applyRemoteOps([future]); expect(kernel.projectChunk("c")).toEqual(clone.projectChunk("c"));
    kernel.deleteText("c", 104, 105);
    expect(itemAnchorToUtf16Range({ chunkId: "c", text: kernel.text("c") }, anchor)).toEqual({ status: "needs_reanchor", quoteFallback: "目标" });
  });

  it("keeps vector holes until the missing causal span arrives and handles a reversed 10k dependency chain", () => {
    const writer = createDocumentKernel({ actorId: "w" }), ops: OpEnvelope[] = [];
    for (let i = 0; i < 10_000; i++) ops.push(writer.insertText("c", i, "x"));
    const replica = createDocumentKernel({ actorId: "r" }); replica.applyRemoteOps([...ops].reverse().slice(0, -1));
    expect(replica.versionVector().w).toBeUndefined(); replica.applyRemoteOps([ops[0]!]);
    expect(replica.projectChunk("c").text).toBe("x".repeat(10_000)); expect(replica.versionVector().w).toBe(10_000);
    expect(itemKey(replica.text("c").itemAt(9999))).toBe(itemKey(ops[9999]!.opId));
  });
  it("keeps 5,000 random middle edits plus 200 Peritext marks below 250ms", () => {
    const k = createDocumentKernel({ actorId: "middle" }), rand = random(0x15f00d), marks = new KernelPeritext(); k.insertText("c", 0, "seed".repeat(1024));
    let expected = "seed".repeat(1024); const started = performance.now();
    for (let step = 0; step < 5000; step++) {
      const block = k.text("c"), at = 1 + Math.floor(rand() * (block.length - 2));
      if (step % 2) { k.deleteText("c", at, at + 1); expected = expected.slice(0, at) + expected.slice(at + 1); } else { k.insertText("c", at, "字"); expected = expected.slice(0, at) + "字" + expected.slice(at); }
      if (step % 25 === 0) {
        const text = k.text("c"), from = Math.floor(rand() * (text.length - 16)), op = k.createLocalOp("c", { kind: "mark", start: text.itemAt(from), end: text.itemAt(from + 15), key: step % 50 ? "bold" : "eastAsia", value: step % 50 ? true : "宋体", expand: "both" });
        k.applyLocalOps([op]); marks.apply(op); marks.project(text);
      }
    }
    const elapsed = performance.now() - started;
    console.info(`kernel middle edits=5000 marks=200 seed=0x15f00d elapsedMs=${elapsed.toFixed(2)} runs=${k.text("c").runCount}`);
    expect(k.projectChunk("c").text).toBe(expected);
    expect(marks.project(k.text("c"))).toEqual(k.projectChunk("c").marks);
    expect(marks.project(k.text("c"))).toBe(marks.project(k.text("c"))); expect(marks.segments(k.text("c"))).toBe(marks.segments(k.text("c")));
    checkTiming("CRDT 5k middle edits with 200 marks", elapsed, 250);
  });

  it("erases 50KiB confirmed ordinary text while retaining Agent inverses and offline origins", () => {
    const k = createDocumentKernel({ actorId: "human", allowDirectCommit: true }), agent = createDocumentKernel({ actorId: "agent", actorKind: "agent", allowDirectCommit: true });
    const token = "PHASE15-ERASE-ME-0123456789-", secret = token.repeat(Math.ceil(50 * 1024 / token.length)).slice(0, 50 * 1024), body = secret + "keepAGENT-UNDO";
    const base = k.insertText("c", 0, body); agent.applyRemoteOps([base]);
    const agentDeletion = agent.deleteText("c", secret.length + 4, body.length, { branchId: "main", agentRunId: "delete-run" }); k.applyRemoteOps([agentDeletion]);
    const ordinaryDeletion = k.deleteText("c", 0, secret.length), before = encodeChunkSnapshot(k.exportChunk("c")); expect(new TextDecoder().decode(before)).toContain(token);
    k.compact({ confirmedVector: {} }); expect(new TextDecoder().decode(encodeChunkSnapshot(k.exportChunk("c")))).toContain(token);
    k.compact({ confirmedVector: k.versionVector() });
    const bytes = encodeChunkSnapshot(k.exportChunk("c")), snapshot = decodeChunkSnapshot(bytes), clone = createDocumentKernel({ actorId: "clone", allowDirectCommit: true });
    expect(new TextDecoder().decode(bytes)).not.toContain(token); expect(JSON.stringify(snapshot)).not.toContain(token);
    expect(bytes.length).toBeLessThan(before.length / 10); expect(snapshot.stateCheckpoint!.text!.runs.some(run => run.text === "" && run.length === secret.length)).toBe(true);
    clone.loadChunk(snapshot);
    const offline = createDocumentKernel({ actorId: "offline" }); offline.applyRemoteOps([base]); const insertion = offline.insertText("c", 127, "并发");
    k.applyRemoteOps([insertion]); clone.applyRemoteOps([insertion]); expect(k.projectChunk("c").text).toBe("并发keep"); expect(clone.projectChunk("c").text).toBe("并发keep");
    const inverse = clone.revertAgentRun("delete-run"); k.applyRemoteOps(inverse.operations); expect(k.projectChunk("c").text).toBe("并发keepAGENT-UNDO"); expect(clone.projectChunk("c").text).toBe("并发keepAGENT-UNDO");
    expect(k.text("c").has(base.opId)).toBe(true); expect(ordinaryDeletion.payload.kind).toBe("text-delete");
    console.info(`kernel erasedBytes=51200 snapshotBefore=${before.length} snapshotAfter=${bytes.length}`);
  });

});

import { createInitialChunkSnapshotBuilder } from "../../../packages/core/src/kernel/initial-snapshot.js";
import type { KernelChunkSnapshot, KernelOpPayload } from "../../../packages/core/src/kernel/types.js";

describe("stable four-CRDT checkpoints", () => {
  const id = (seq: number) => ({ actor: "seed", seq });
  const mark = { kind: "mark", start: id(1), end: id(4), key: "bold", value: true, expand: "none" } as const;
  function seed() {
    const builder = createInitialChunkSnapshotBuilder({ chunkId: "c", actorId: "seed" });
    expect(builder.appendText("A😀")).toEqual({ startSeq: 1, chunkTextOffset: 0 });
    builder.addTreeNode("n", null, "1", "p");
    builder.setProperty("n", "attr", 0);
    builder.setProperty("n", "attr", { x: 1 });
    expect(builder.appendText("B")).toEqual({ startSeq: 4, chunkTextOffset: 3 });
    builder.addTreeNode("child", "n", "2", "p");
    builder.addMark(1, 4, "bold", true);
    return builder.build();
  }
  function load(actorId: string, snapshot = seed()) {
    const k = createDocumentKernel({ actorId, allowDirectCommit: true });
    k.loadChunk(snapshot); return k;
  }
  function local(k: ReturnType<typeof load>, payload: KernelOpPayload) {
    const op = k.createLocalOp("c", payload); k.applyLocalOps([op]); return op;
  }
  it("shares checkpoint mark tuples and keeps key-specific views stable across projection and refolding", () => {
    const base = seed().stateCheckpoint!, marks = new KernelPeritext(), k = load("writer");
    marks.loadCheckpoint(base, "c");
    expect(marks.checkpoint()).toBe(base.marks);
    expect(marks.baseMarksByKey("italic")).toEqual([]);
    const previous = marks.baseMarksByKey("bold");
    expect(previous).toMatchObject([{ chunkId: "c", payload: mark }]);
    marks.project(k.text("c"));
    expect(marks.baseMarksByKey("bold")).toEqual(previous);
    const op = local(k, { ...mark, key: "italic", expand: "both" });
    marks.apply(op);
    expect(marks.checkpoint()).toBe(base.marks);
    marks.compact(k.text("c"), k.versionVector(), new Set());
    expect(marks.checkpoint()).toHaveLength(2);
    expect(marks.baseMarksByKey("bold")).toEqual(previous);
    expect(marks.baseMarksByKey("italic")[0]?.payload).toEqual(op.payload);
    expect(marks.project(k.text("c"))).toEqual(k.projectChunk("c").marks);
  });
  it("agrees with staged operations down to register, mark, item and continuation identities", () => {
    const source = createDocumentKernel({ actorId: "seed" });
    source.insertText("c", 0, "A😀B");
    local(source, { kind: "tree-create", nodeId: "n", parentId: null, position: "1", nodeKind: "p" });
    local(source, { kind: "tree-create", nodeId: "child", parentId: "n", position: "2", nodeKind: "p" });
    local(source, { kind: "map-set", nodeId: "n", key: "attr", value: { x: 1 } });
    local(source, mark);
    source.compact({ confirmedVector: source.versionVector() });
    const direct = load("writer"), replay = load("writer", source.exportChunk("c"));
    for (const phase of [0, 1]) {
      if (phase) for (const k of [direct, replay]) {
        k.insertText("c", 1, "续"); local(k, { ...mark, value: false });
        local(k, { kind: "map-delete", key: "attr", nodeId: "n" });
      }
      expect(direct.versionVector()).toEqual(replay.versionVector());
      expect(direct.projectChunk("c")).toEqual(replay.projectChunk("c"));
      expect(direct.registerVersions("c", "n")).toEqual(replay.registerVersions("c", "n"));
      expect(direct.markVersions("c", id(1), id(4))).toEqual(replay.markVersions("c", id(1), id(4)));
    }
    expect(createInitialChunkSnapshotBuilder({ actorId: "a", chunkId: "c" }).build()).not.toHaveProperty("stateCheckpoint");
  });
  it("preserves local offline inserts, deletes, moves, marks and registers under duplicate resync and reordering", () => {
    const rand = random(0xc0ffee);
    for (let i = 0; i < 24; i++) {
      const a = load("a"), b = load("b");
      const anchor = utf16RangeToItemAnchor({ chunkId: "c", text: a.text("c") }, 1, 3);
      for (const [k, actor] of [[a, "a"], [b, "b"]] as const) {
        k.deleteText("c", actor === "a" ? 0 : 3, actor === "a" ? 1 : 4);
        k.insertText("c", rand() > 0.5 ? 0 : 3, actor);
        local(k, { kind: "map-set", nodeId: "n", key: "attr", value: actor });
        local(k, { kind: "tree-move", nodeId: "child", parentId: null, position: actor });
        local(k, { ...mark, value: actor === "a" });
      }
      const offline = b.exportChunk("c").operations;
      a.compact({ confirmedVector: a.versionVector(), activeAnchors: [anchor] });
      const wire = decodeChunkSnapshot(encodeChunkSnapshot(a.exportChunk("c")));
      b.rehydrateCompactedChunk(wire); b.rehydrateCompactedChunk(wire);
      a.applyRemoteOps(shuffle([...offline, ...offline], rand));
      expect(a.projectChunk("c")).toEqual(b.projectChunk("c"));
      expect(itemAnchorToUtf16Range(b.text("c"), anchor).status).toBe("ok");
      expect(encodeChunkSnapshot(a.exportChunk("c"))).toEqual(encodeChunkSnapshot(b.exportChunk("c")));
    }
  });
  it("protects Agent predecessors, the ordered tree suffix, parent touches and hidden descendants", () => {
    const human = load("h");
    local(human, { kind: "tree-delete", nodeId: "n", deleted: true });
    human.compact({ confirmedVector: human.versionVector() });
    const base = human.exportChunk("c");
    const ops: KernelOpPayload[] = [
      { kind: "tree-delete", nodeId: "n", deleted: false },
      { kind: "tree-move", nodeId: "n", parentId: null, position: "0" },
      { kind: "map-set", nodeId: "n", key: "attr", value: 22 }, { ...mark, value: false },
      { kind: "tree-create", nodeId: "agent", parentId: null, nodeKind: "p", position: "a" },
    ];
    const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent", allowDirectCommit: true });
    agent.loadChunk(base);
    const direct = ops.map(p => agent.createLocalOp("c", p, { agentRunId: "run", branchId: "main" }));
    human.applyRemoteOps(direct);
    expect(human.projectChunk("c").nodes.find(n => n.nodeId === "child")?.deleted).toBe(false);
    const later = local(human, { kind: "tree-move", nodeId: "child", parentId: "agent", position: "c" });
    human.compact({ confirmedVector: human.versionVector() });
    const snapshot = human.exportChunk("c");
    expect(snapshot.operations).toContainEqual(later);
    const fresh = load("reviewer", base);
    fresh.rehydrateCompactedChunk(snapshot); fresh.rehydrateCompactedChunk(snapshot);
    expect(fresh.revertAgentRun("run").operations).toHaveLength(4);
    const v = fresh.projectChunk("c");
    expect(v.properties.n?.attr).toEqual({ x: 1 });
    expect(v.marks).toEqual([{ from: 0, to: 4, key: "bold", value: true }]);
    expect(v.nodes.find(n => n.nodeId === "n")).toMatchObject({ deleted: true, position: "1" });
    expect(v.nodes.find(n => n.nodeId === "agent")?.deleted).toBe(false);
  });
  it("retains protected deleted formatting, expandable marks and dependent unconfirmed tails after release", () => {
    const k = load("h");
    const deletion = k.deleteText("c", 0, 4);
    if (deletion.payload.kind !== "text-delete") throw Error();
    k.compact({ confirmedVector: k.versionVector(), protectedSpans: deletion.payload.spans });
    const r = load("r", k.exportChunk("c"));
    local(r, { kind: "text-restore", deletion: deletion.opId, spans: deletion.payload.spans });
    expect(r.projectChunk("c").marks[0]?.value).toBe(true);
    local(r, { ...mark, expand: "both" }); local(r, { ...mark, value: false });
    r.compact({ confirmedVector: r.versionVector() });
    expect(r.exportChunk("c").stateCheckpoint!.marks!.some(m => m[9] === 3)).toBe(true);
    const u = load("u"); u.insertText("c", 4, "X");
    const dependent = load("d", u.exportChunk("c")); dependent.insertText("c", 5, "Y");
    dependent.compact({ confirmedVector: { d: 1, seed: 8 } });
    const saved = dependent.exportChunk("c");
    expect(saved.operations).toHaveLength(2);
    const reader = load("read", saved);
    expect(reader.releaseChunk("c")).toBe(true); reader.loadChunk(saved);
    expect(reader.projectChunk("c").text).toEqual("A😀BXY");
  });
  it.each([false, true])("prunes covered marks across a skeleton only after irreversible erasure (protected %s)", protectedText => {
    const k = createDocumentKernel({ actorId: "seed" });
    k.insertText("c", 0, "ABC");
    expect(k.text("c").intervalState(id(3), id(1))).toBe("erased");
    local(k, { ...mark, end: id(3) });
    const deletion = k.deleteText("c", 1, 2);
    if (deletion.payload.kind !== "text-delete") throw Error();
    const protectedSpans = protectedText ? deletion.payload.spans : [];
    const compact = () => k.compact({ confirmedVector: k.versionVector(), protectedSpans });
    compact();
    const runs = k.exportChunk("c").stateCheckpoint!.text!.runs;
    expect(runs.some(run => run.compacted && run.text === "")).toBe(!protectedText);
    expect(k.text("c").intervalState(id(3), id(1))).toBe("erased");
    expect(k.text("c").intervalState(id(1), id(3))).toBe(protectedText ? "mixed" : "live");
    const beforeOverride = k.exportChunk("c");
    local(k, { ...mark, end: id(3), value: false });
    compact();
    const saved = k.exportChunk("c");
    expect(saved.stateCheckpoint!.marks!.some(row => row[8] === true)).toBe(protectedText);
    if (protectedText) {
      // A full A..C write would also cover B upon restore. Overwrite only
      // the two live selections to check B's own preserved formatting.
      const visible = load("visible", beforeOverride);
      for (const seq of [1, 3]) local(visible, { ...mark, start: id(seq), end: id(seq), value: false });
      visible.compact({ confirmedVector: visible.versionVector(), protectedSpans });
      const reopened = load("restore", visible.exportChunk("c"));
      local(reopened, { kind: "text-restore", deletion: deletion.opId, spans: deletion.payload.spans });
      expect(reopened.projectChunk("c").marks).toContainEqual({ key: "bold", from: 1, to: 2, value: true });
    }
  });
  it("rejects corrupt checkpoints before publishing any receipt, allocator, branch, or state change", () => {
    const s = seed(), k = load("k"), before = k.exportChunk("c");
    const c = s.stateCheckpoint!;
    for (const bad of [
      { ...s, formatVersion: 2 }, { ...s, stateCheckpoint: { ...c, seen: [[1, 1, 8]] } },
      { ...s, stateCheckpoint: { ...c, seen: [[0, 1, 8], [0, 7, 1]] } },
      { ...s, stateCheckpoint: { ...c, marks: [[0, 8, 1, 0, 1, 0, 4, "unknown", true]] } },
      { ...s, stateCheckpoint: { ...c, marks: [[0, 8, 1, 0, 1, 0, 4, "kerning", {}]] } },
      { ...s, stateCheckpoint: { ...c, tree: [["n", "n", "1", "p", 0, 0, 5, 1]] } },
      { ...s, stateCheckpoint: { ...c, tree: [["n", null, "1", "p", 0, 0, 5, 1, undefined]] } },
      { ...s, operations: [{ opId: id(3), chunkId: "c", branchId: "main", actorKind: "human", clock: 99,
        payload: { kind: "text-insert", left: null, right: null, text: "overlapping" } }] },
    ]) {
      expect(() => k.rehydrateCompactedChunk(bad as KernelChunkSnapshot)).toThrow();
      expect(k.exportChunk("c")).toEqual(before);
    }
    expect(k.insertText("c", 0, "ok").clock).toBe(2);
    const cold = createDocumentKernel({ actorId: "c" });
    expect(() => cold.rehydrateCompactedChunk(s)).toThrow(); expect(cold.chunkIds()).toEqual([]);
  });
});
