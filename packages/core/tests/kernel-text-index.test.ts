import { expect, it } from "vitest";
import { FugueText } from "../src/kernel/fugue-text.js";
import { createDocumentKernel } from "../src/kernel/document-kernel.js";
import type { ItemId, KernelOpPayload, OpEnvelope } from "../src/kernel/types.js";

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
