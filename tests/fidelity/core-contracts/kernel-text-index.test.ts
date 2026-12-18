import { expect, it } from "vitest";
import { decodeChunkSnapshot, encodeChunkSnapshot } from "../../../packages/core/src/chunk-package/codec.js";
import { itemAnchorToUtf16Range } from "../../../packages/core/src/kernel/anchors.js";
import { FugueText } from "../../../packages/core/src/kernel/fugue-text.js";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import type { ItemId, KernelOpPayload, OpEnvelope } from "../../../packages/core/src/kernel/types.js";

it("keeps block boundary offsets exact across invisible blocks, run splits, restores and checkpoint reopen", () => {
  const text = new FugueText(), ids: ItemId[] = [], apply = (actor: string, seq: number, payload: KernelOpPayload): OpEnvelope => {
    const op: OpEnvelope = { opId: { actor, seq }, clock: seq, chunkId: "c", branchId: "main", actorKind: "human", payload };
    expect(text.apply(op)).toBe(true); return op;
  };
  let expected = "";
  for (let index = 0; index < 512; index++) {
    const value = String.fromCharCode(65 + index % 26), id = { actor: "seed", seq: index * 2 + 1 };
    apply(id.actor, id.seq, { kind: "text-insert", text: value, left: ids[index - 1] ?? null, right: null }); ids.push(id); expected += value;
  }
  const removed = text.deletePayload(64, 448), deletion = apply("delete", 1, removed);
  expect(text.text()).toBe(expected.slice(0, 64) + expected.slice(448));
  expect(text.itemAt(64)).toEqual(ids[448]);
  expect(text.positions(ids[64]!, ids[447]!)).toEqual({ from: 64, to: 64, live: 0 });
  apply("insert", 1, text.insertPayload(32, "😀"));
  expect(text.itemAt(66)).toEqual(ids[448]);
  expect(text.positions(ids[63]!, ids[63]!)).toEqual({ from: 65, to: 66, live: 1 });
  apply("delete", 2, { kind: "text-restore", spans: removed.spans, deletion: deletion.opId });
  expected = expected.slice(0, 32) + "😀" + expected.slice(32);
  const checkpoint = text.checkpoint(), reopened = new FugueText(); reopened.loadCheckpoint(checkpoint);
  for (const source of [text, reopened]) {
    expect(source.text()).toBe(expected);
    expect(source.itemAt(450)).toEqual(ids[448]);
    expect(source.positions(ids[64]!, ids[447]!)).toEqual({ from: 66, to: 450, live: 384 });
  }
});

it("joins causal holes on both sides of variable-width identities and deduplicates replay", () => {
  const writer = createDocumentKernel({ actorId: "writer" }), reader = createDocumentKernel({ actorId: "reader" });
  const seed = writer.insertText("c", 0, "abcd"), remove = writer.deleteText("c", 1, 2);
  const mark = writer.createLocalOp("c", { kind: "mark", start: writer.text("c").itemAt(0), end: writer.text("c").itemAt(1), key: "bold", value: true, expand: "both" });
  writer.applyLocalOps([mark]); const tail = writer.insertText("c", writer.text("c").length, "ef");
  reader.applyRemoteOps([tail, remove]); expect(reader.versionVector().writer).toBeUndefined();
  reader.applyRemoteOps([seed]); expect(reader.versionVector().writer).toBe(5);
  reader.applyRemoteOps([mark]); expect(reader.versionVector().writer).toBe(8);
  expect(reader.applyRemoteOps([tail, seed, remove, mark]).applied).toBe(0);
  expect(reader.projectChunk("c")).toEqual(writer.projectChunk("c"));
});

it("detaches exported structural data while keeping opaque prototype keys inert", () => {
  const kernel = createDocumentKernel({ actorId: "reader" }), value = JSON.parse('{"__proto__":{"polluted":true},"constructor":"opaque","text":"source"}') as { text: string };
  const op: OpEnvelope = { opId: { actor: "host", seq: 1 }, clock: 1, chunkId: "c", branchId: "main", actorKind: "human", payload: { kind: "map-set", nodeId: "node", key: "data", value } };
  kernel.applyRemoteOps([op]); value.text = "external mutation";
  const snapshot = kernel.exportChunk("c"), payload = snapshot.operations[0]!.payload;
  if (payload.kind !== "map-set") throw new Error("Expected map value.");
  const saved = payload.value as Record<string, unknown>;
  expect(saved.text).toBe("source"); expect(Object.prototype.hasOwnProperty.call(saved, "__proto__")).toBe(true);
  expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  saved.text = "snapshot mutation";
  expect((kernel.projectChunk("c").properties.node!.data as Record<string, unknown>).text).toBe("source");
});

it("keeps deleted text in mark boundary context after a checkpoint reopen", () => {
  const writer = createDocumentKernel({ actorId: "writer" }); writer.insertText("c", 0, "abc");
  const deletion = writer.deleteText("c", 1, 2);
  const metadata = writer.createLocalOp("c", { kind: "map-set", nodeId: "n", key: "align", value: "center" }); writer.applyLocalOps([metadata]);
  writer.compact({ confirmedVector: {} });
  const reader = createDocumentKernel({ actorId: "reader" }); reader.loadChunk(writer.exportChunk("c"));
  const end = reader.text("c").itemAt(1), mark = reader.createLocalOp("c", { kind: "mark", start: end, end, key: "bold", value: true, expand: "both" }); reader.applyLocalOps([mark]);
  if (deletion.payload.kind !== "text-delete") throw new Error("Expected deletion.");
  const restore = reader.createLocalOp("c", { kind: "text-restore", deletion: deletion.opId, spans: deletion.payload.spans }); reader.applyLocalOps([restore]);
  expect(reader.projectChunk("c").text).toBe("abc");
  expect(reader.projectChunk("c").marks).toEqual([{ from: 2, to: 3, key: "bold", value: true }]);
});

it("keeps 50,000 alternating same-gap operations bounded and reopens their original and compacted snapshots", () => {
  const writer = createDocumentKernel({ actorId: "churn" }), elapsed: number[] = [];
  for (let batch = 0; batch < 200; batch++) {
    const start = performance.now(), ops: OpEnvelope[] = [];
    for (let i = 0; i < 125; i++) {
      const add = writer.createLocalOp("c", { kind: "text-insert", left: null, right: null, text: "字" });
      ops.push(add, writer.createLocalOp("c", { kind: "text-delete", spans: [{ start: add.opId, length: 1 }] }));
    }
    writer.applyLocalOps(ops);
    elapsed.push(performance.now() - start);
    expect(writer.text("c").length).toBe(0);
  }
  // Compare windows to keep GC pauses outside the algorithmic scaling check.
  const median = (window: number[]) => window.sort((a, b) => a - b)[Math.floor(window.length / 2)]!;
  expect(median(elapsed.slice(-15))).toBeLessThan(6 * median(elapsed.slice(0, 15)));
  expect(writer.text("c").runCount).toBe(25_000);
  const reopen = () => {
    const next = createDocumentKernel({ actorId: "reader" });
    next.loadChunk(decodeChunkSnapshot(encodeChunkSnapshot(writer.exportChunk("c"))));
    return next;
  };
  const original = reopen();
  writer.compact({ confirmedVector: writer.versionVector() });
  const compacted = reopen();
  const late = writer.insertText("c", 0, "续");
  for (const reader of [original, compacted]) {
    expect(reader.text("c").text()).toBe("");
    expect(reader.text("c").positions({ actor: "churn", seq: 1 }, { actor: "churn", seq: 49_999 })).toEqual({ from: 0, to: 0, live: 0 });
    reader.applyRemoteOps([late, late]);
    expect(reader.text("c").text()).toBe("续");
    expect(reader.text("c").itemAt(0)).toEqual(late.opId);
  }
});

it("matches every UTF-16 item and anchor across padded tree growth, middle splits, merges and shuffled siblings", () => {
  const text = new FugueText();
  const reference: { id: ItemId; unit: string; deleted: boolean }[] = [];
  const apply = (actor: string, seq: number, payload: KernelOpPayload) => {
    const op: OpEnvelope = { opId: { actor, seq }, clock: seq, chunkId: "c", branchId: "main", actorKind: "human", payload };
    expect(text.apply(op)).toBe(true);
    return op;
  };
  const add = (at: number, actor: string, seq: number, value: string) => {
    reference.splice(at, 0, ...value.split("").map((unit, i) => ({ id: { actor, seq: seq + i }, unit, deleted: false })));
  };
  const verify = (source: FugueText) => {
    const live = reference.filter(value => !value.deleted);
    expect(source.text()).toBe(live.map(value => value.unit).join(""));
    expect(live.map((_, i) => source.itemAt(i))).toEqual(live.map(value => value.id));
    const actual = reference.map(({ id, unit }) => itemAnchorToUtf16Range(source, {
      kind: "item-range", chunkId: "c", start: id, end: id, bias: "after", quoteFallback: unit,
    }));
    let i = 0;
    expect(actual).toEqual(reference.map(({ deleted, unit }) => deleted
      ? { status: "needs_reanchor", quoteFallback: unit } : { status: "ok", from: i, to: ++i }));
  };
  for (let i = 0; i < 271; i++) {
    const seq = i * 5 + 1, value = i % 2 ? "甲𠀀乙" : "abc";
    apply("base", seq, { kind: "text-insert", left: null, right: null, text: value });
    add(reference.length, "base", seq, value);
    // Force an incremental lookup on each block append, including capacity crossings.
    expect(text.itemAt(text.length - 1)).toEqual(reference[reference.length - 1]!.id);
  }
  const removal = text.deletePayload(113, 751), originalCount = text.runCount;
  const deletion = apply("erase", 1, removal);
  reference.slice(113, 751).forEach(value => { value.deleted = true; });
  verify(text);
  apply("erase", 2, { kind: "text-restore", spans: removal.spans, deletion: deletion.opId });
  reference.forEach(value => { value.deleted = false; });
  expect(text.runCount).toBe(originalCount);
  verify(text);
  const gap = text.insertPayload(323, "x");
  for (const seq of [9, 1, 5, 7, 3]) apply("middle", seq, { ...gap, text: String(seq) });
  for (const seq of [9, 7, 5, 3, 1]) add(323, "middle", seq, String(seq));
  verify(text);
  const saved = text.checkpoint(), reader = new FugueText();
  reader.loadCheckpoint(saved);
  expect(reader.checkpoint()).toEqual(saved);
  verify(reader);
});

it("detaches compacted opaque register and mark values on load", () => {
  const source = createDocumentKernel({ actorId: "a" });
  const { opId } = source.insertText("c", 0, "z");
  source.applyLocalOps([
    source.createLocalOp("c", { kind: "map-set", nodeId: "n", key: "data", value: { key: "stored" } }),
    source.createLocalOp("c", { kind: "mark", start: opId, end: opId, key: "hyperlink", value: { key: "stored" }, expand: "none" }),
  ]);
  source.compact({ confirmedVector: source.versionVector() });
  const next = createDocumentKernel({ actorId: "reader" }), snapshot = source.exportChunk("c");
  next.loadChunk(snapshot);
  const base = snapshot.stateCheckpoint!;
  (base.map![0]![1][0]![5] as { key: string }).key = "mutated";
  (base.marks![0]![8] as { key: string }).key = "mutated";
  expect(next.projectChunk("c")).toEqual(source.projectChunk("c"));
});
