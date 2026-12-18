import { checkTiming } from "../shared/timing-budget.js";
import { expect, it, vi } from "vitest";
import { createDocumentKernel } from "../../../packages/core/src/kernel/document-kernel.js";
import { itemKey } from "../../../packages/core/src/kernel/fugue-text.js";
import { KernelMovableTree } from "../../../packages/core/src/kernel/movable-tree.js";
import { KernelPeritext } from "../../../packages/core/src/kernel/peritext.js";
import { KernelSuggestionOverlay } from "../../../packages/core/src/kernel/suggestion-overlay.js";
import * as digest from "../../../packages/core/src/document/assets.js";
import { CollaborationSamples } from "./wave0-observations.js";

it("Wave 0 keeps single reviews and run compensation indexed during 2,000 rounds with unrelated history", () => {
  const kernel = createDocumentKernel({ actorId: "reviewer", allowDirectCommit: true });
  const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent", allowDirectCommit: true });
  const put = (value: number) => ({ kind: "map-set", nodeId: "shape", key: "x", value } as const);
  const ids = Array.from({ length: 2000 }, (_, i) => "page-" + i);
  for (const id of ids) kernel.registerChunk(id);
  const owner = ids[0]!;
  kernel.applyRemoteOps(ids.slice(1).map(id => agent.createLocalOp(id, put(-1))));
  const resident = kernel.chunkIds().length;
  const state = kernel as unknown as { chunks: Map<string, { operations: Map<string, unknown> }> };
  const table = state.chunks, history = table.get(owner)!.operations;
  const review = new CollaborationSamples(), revert = new CollaborationSamples(), input = new CollaborationSamples();
  const forbidden = () => { throw Error("Global history traversal or snapshot on collaboration path"); };
  const spies = [
    vi.spyOn(table, Symbol.iterator).mockImplementation(forbidden), vi.spyOn(table, "values").mockImplementation(forbidden),
    vi.spyOn(table, "keys").mockImplementation(forbidden), vi.spyOn(history, "values").mockImplementation(forbidden),
    vi.spyOn(history, Symbol.iterator).mockImplementation(forbidden), vi.spyOn(kernel, "exportChunk").mockImplementation(forbidden),
    vi.spyOn(kernel, "loadChunk").mockImplementation(forbidden), vi.spyOn(KernelSuggestionOverlay.prototype, "hunks").mockImplementation(forbidden),
    vi.spyOn(digest, "assetDigest").mockImplementation(forbidden),
  ];
  try {
    for (let i = 0; i < 2000; i++) {
      const proposal = agent.createLocalOp(owner, put(i));
      kernel.applyRemoteOps([proposal]);
      let start = performance.now();
      const accepted = kernel.acceptHunk("sug:agent", itemKey(proposal.opId));
      review.add(performance.now() - start);
      // The Agent clock must follow the reviewer's previous committed write.
      const run = "direct-" + i;
      const direct = { ...agent.createLocalOp(owner, put(-i), { agentRunId: run, branchId: "main" }), clock: accepted.operations[1]!.clock + 1 };
      kernel.applyRemoteOps([direct]);
      start = performance.now();
      const inverse = kernel.revertAgentRun(run);
      revert.add(performance.now() - start);
      if (inverse.operations.length !== 1 || inverse.operations[0]?.payload.kind !== "map-set" || inverse.operations[0].payload.value !== i)
        throw Error("An unrelated register was compensated.");
      start = performance.now();
      kernel.applyLocalOps([kernel.createLocalOp(owner, { ...put(i), key: "y" })]);
      input.add(performance.now() - start);
    }
    const measurements = { input: input.summary(), review: review.summary(), revert: revert.summary() };
    console.log("Wave 0 Kernel", { resident, ownerHistory: history.size, unrelated: 1999, ...measurements, forbiddenCalls: spies.map(s => s.mock.calls.length) });
    expect(spies.every(s => !s.mock.calls.length)).toBe(true);
    for (const [name, sample] of Object.entries(measurements)) {
      checkTiming(`Kernel ${name} P95`, sample.p95Ms, 30);
      checkTiming(`Kernel ${name} last 100 P95`, sample.last100P95Ms, sample.first100P95Ms + 1);
    }
  } finally { for (const spy of spies) spy.mockRestore(); }
  expect(kernel.projectChunk(owner).properties.shape).toEqual({ x: 1999, y: 1999 });
});

it("indexes target liveness and each chunk's mark segments once per scoped batch", () => {
  const kernel = createDocumentKernel({ actorId: "reviewer" });
  const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" });
  for (const id of ["first", "second"]) {
    const root = kernel.createLocalOp(id, { kind: "tree-create", nodeId: "root", parentId: null, nodeKind: "p", position: "1" });
    const text = kernel.createLocalOp(id, { kind: "text-insert", left: null, right: null, text: "abcd" });
    const item = (offset: number) => ({ actor: text.opId.actor, seq: text.opId.seq + offset });
    const mark = { kind: "mark", key: "bold", start: item(0), end: item(3), value: true, expand: "none" } as const;
    const original = kernel.createLocalOp(id, mark);
    kernel.applyLocalOps([root, text, original]);
    kernel.applyRemoteOps(["bold", "italic", "bold", "italic"].map((key, i) => ({
      ...agent.createLocalOp(id, { ...mark, key: key as "bold" | "italic", start: item(i), end: item(i), value: false }),
      condition: { nodeId: "root", spans: [{ start: item(i), length: 1 }], marks: key === "bold" ? [original.opId] : [] },
    })));
  }
  const tree = vi.spyOn(KernelMovableTree.prototype, "project"), marks = vi.spyOn(KernelPeritext.prototype, "segments");
  try {
    expect(kernel.acceptBranch("sug:agent").operations.filter(op => op.payload.kind === "mark")).toHaveLength(8);
    expect(tree).toHaveBeenCalledTimes(2);
    expect(marks).toHaveBeenCalledTimes(2);
  } finally { tree.mockRestore(); marks.mockRestore(); }
});

it("invalidates live descendants on deletion and restoration before a scoped review", () => {
  const kernel = createDocumentKernel({ actorId: "reviewer" });
  const agent = createDocumentKernel({ actorId: "agent", actorKind: "agent" });
  kernel.applyLocalOps(["root", "child"].map((nodeId, i) => kernel.createLocalOp("c", {
    kind: "tree-create", nodeId, parentId: i ? "root" : null, nodeKind: "p", position: "1",
  })));
  const suggest = (value: number) => kernel.applyRemoteOps([{
    ...agent.createLocalOp("c", { kind: "map-set", nodeId: "child", key: "x", value }), condition: { nodeId: "child" },
  }]);
  suggest(1);
  kernel.acceptBranch("sug:agent");
  suggest(2);
  const remove = (deleted: boolean) => kernel.applyLocalOps([kernel.createLocalOp("c", { kind: "tree-delete", nodeId: "root", deleted })]);
  remove(true);
  expect(() => kernel.acceptBranch("sug:agent")).toThrow(expect.objectContaining({ code: "RevisionConflict" }));
  remove(false);
  kernel.acceptBranch("sug:agent");
  expect(kernel.projectChunk("c").properties.child).toEqual({ x: 2 });
});
