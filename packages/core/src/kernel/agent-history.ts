import { compareOperations } from "./fugue-text.js";
import type { OpEnvelope } from "./types.js";

interface Register { winner: OpEnvelope; prior?: OpEnvelope }
function sameRun(a: OpEnvelope, b: OpEnvelope): boolean {
  return a.actorKind === "agent" && b.actorKind === "agent" && a.agentRunId === b.agentRunId;
}
/** Keep just the latest write and the best predecessor outside its run.
 * A late delivery may improve either slot without replaying the register. */
function record(state: Register | undefined, op: OpEnvelope): Register {
  if (!state) return { winner: op };
  if (compareOperations(state.winner, op) < 0) {
    if (!sameRun(state.winner, op)) state.prior = state.winner;
    state.winner = op;
  } else if (!sameRun(state.winner, op) && (!state.prior || compareOperations(state.prior, op) < 0)) {
    state.prior = op;
  }
  return state;
}

export class AgentHistory {
  private readonly prior = new Map<OpEnvelope, OpEnvelope>();
  private readonly moves = new Map<string, Register>();
  private readonly deletions = new Map<string, Register>();
  private readonly human = new Map<string, OpEnvelope>();
  private readonly marks = new Map<string, OpEnvelope[]>();
  private touch(id: string, op: OpEnvelope): void {
    const last = this.human.get(id);
    if (!last || compareOperations(last, op) < 0) this.human.set(id, op);
  }
  observe(op: OpEnvelope, winner?: OpEnvelope, tree?: import("./movable-tree.js").KernelMovableTree): void {
    const p = op.payload;
    if (p.kind === "mark") {
      let list = this.marks.get(p.key);
      if (!list) this.marks.set(p.key, list = []);
      list.push(op);
    }
    if (!("nodeId" in p)) return;
    if ((p.kind === "tree-move" || p.kind === "tree-delete") && !this.moves.has(p.nodeId)) {
      const base = tree?.baseState(p.nodeId);
      if (base) {
        const common = { chunkId: op.chunkId, actorKind: "system", branchId: "main" } as const;
        this.moves.set(p.nodeId, { winner: { ...common, ...(base.moveOp ?? base.createOp),
          payload: { kind: "tree-move", nodeId: p.nodeId, parentId: base.parentId, position: base.position } } });
        this.deletions.set(p.nodeId, { winner: { ...common, ...(base.deleteOp ?? base.createOp),
          payload: { kind: "tree-delete", nodeId: p.nodeId, deleted: base.deleted } } });
      }
    }
    if (op.actorKind === "human") {
      this.touch(p.nodeId, op);
      if ("parentId" in p && p.parentId) this.touch(p.parentId, op);
    }
    if (p.kind === "tree-move" || p.kind === "tree-create") this.moves.set(p.nodeId, record(this.moves.get(p.nodeId), op));
    else if (p.kind === "tree-delete") this.deletions.set(p.nodeId, record(this.deletions.get(p.nodeId), op));
    else if (winner && (op.actorKind === "agent" || winner.actorKind === "agent")) {
      const prior = this.prior.get(winner);
      const next = record({ winner, ...(prior ? { prior } : {}) }, op);
      if (next.winner !== winner) this.prior.delete(winner);
      if (next.winner.actorKind === "agent" && next.prior) this.prior.set(next.winner, next.prior);
    }
  }
  previous(op: OpEnvelope): OpEnvelope | undefined { return this.prior.get(op); }
  humanAfter(nodeId: string, op: OpEnvelope): boolean {
    const last = this.human.get(nodeId);
    return !!last && compareOperations(last, op) > 0;
  }
  tree(nodeId: string, kind: "tree-move" | "tree-delete"): Register | undefined {
    return (kind === "tree-move" ? this.moves : this.deletions).get(nodeId);
  }
  formatting(key: string): readonly OpEnvelope[] { return this.marks.get(key) ?? []; }
}
