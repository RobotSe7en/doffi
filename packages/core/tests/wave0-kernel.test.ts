import { expect, it, vi } from "vitest";
import { createDocumentKernel } from "../src/kernel/document-kernel.js";
import { itemKey } from "../src/kernel/fugue-text.js";
import { KernelSuggestionOverlay } from "../src/kernel/suggestion-overlay.js";
import * as digest from "../src/document/assets.js";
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
    for (const sample of Object.values(measurements)) {
      expect(sample.p95Ms).toBeLessThan(30);
      expect(sample.last100P95Ms).toBeLessThan(sample.first100P95Ms + 1);
    }
  } finally { for (const spy of spies) spy.mockRestore(); }
  expect(kernel.projectChunk(owner).properties.shape).toEqual({ x: 1999, y: 1999 });
});
