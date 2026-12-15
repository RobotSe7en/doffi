import type { KernelChunkStateCheckpoint, KernelTreeCheckpointNode, KernelTreeNode, OpEnvelope } from "./types.js";
import { compareOperations, itemKey } from "./fugue-text.js";
import { readStamp, type CheckpointWriter, type Stamp } from "./checkpoint.js";
import { DocumentError } from "../errors.js";

interface Node extends KernelTreeNode { createOp: Stamp; moveOp?: Stamp; deleteOp?: Stamp }
/** Moves are replayed in Lamport order. A stable prefix may be frozen only
 * before the first retained tree op, since safe-parent decisions are ordered. */
export class KernelMovableTree {
  private readonly baseNodes = new Map<string, Node>();
  private readonly tailOps = new Map<string, OpEnvelope>();
  private cached: readonly KernelTreeNode[] | undefined;
  private live: Set<string> | undefined;
  baseState(nodeId: string): Node | undefined { return this.baseNodes.get(nodeId); }
  loadCheckpoint({ tree, actors }: KernelChunkStateCheckpoint): void {
    for (const [nodeId, parentId, position, nodeKind, deleted, i, seq, clock, move, del] of tree ?? []) {
      if (this.baseNodes.has(nodeId)) throw new DocumentError("InvalidOperation", "Duplicate tree identity.");
      this.baseNodes.set(nodeId, { nodeId, parentId, position, nodeKind, deleted: !!deleted, createOp: readStamp(actors, i, seq, clock),
        ...(move ? { moveOp: readStamp(actors, ...move) } : {}), ...(del ? { deleteOp: readStamp(actors, ...del) } : {}) });
    }
    const done = new Set<string>();
    for (const node of this.baseNodes.values()) {
      if (done.has(node.nodeId)) continue;
      let at: string | null = node.nodeId;
      const path = new Set<string>();
      while (at !== null && !done.has(at)) {
        if (path.has(at) || !this.baseNodes.has(at)) throw new DocumentError("InvalidOperation", "Tree checkpoint cycle or missing parent.");
        path.add(at);
        at = this.baseNodes.get(at)!.parentId;
      }
      for (const id of path) done.add(id);
    }
  }
  checkpoint(writer: CheckpointWriter): KernelTreeCheckpointNode[] {
    const nodes = this.replay();
    return [...nodes.keys()].sort().map(id => {
      const n = nodes.get(id)!;
      const row = [id, n.parentId, n.position, n.nodeKind, n.deleted ? 1 : 0, ...writer.stamp(n.createOp)] as const;
      const move = n.moveOp ? writer.stamp(n.moveOp) : null;
      return n.deleteOp ? [...row, move, writer.stamp(n.deleteOp)] : move ? [...row, move] : row;
    });
  }
  hasLive(nodeId: string): boolean {
    if (!this.live) {
      const live = new Set<string>();
      for (const node of this.project()) if (!node.deleted) live.add(node.nodeId);
      this.live = live;
    }
    return this.live.has(nodeId);
  }
  apply(op: OpEnvelope): void { if (op.payload.kind.startsWith("tree-")) { this.tailOps.set(itemKey(op.opId), op); this.cached = undefined; this.live = undefined; } }
  private replay(): Map<string, Node> {
    if (!this.tailOps.size) return this.baseNodes;
    const nodes = new Map(this.baseNodes), ordered = [...this.tailOps.values()].sort(compareOperations);
    for (const op of ordered) if (op.payload.kind === "tree-create" && !nodes.has(op.payload.nodeId)) {
      const p = op.payload;
      nodes.set(p.nodeId, { nodeId: p.nodeId, parentId: null, position: p.position, nodeKind: p.nodeKind, deleted: false, createOp: op });
    }
    for (const op of ordered) {
      const p = op.payload;
      if (p.kind !== "tree-delete" && p.kind !== "tree-create" && p.kind !== "tree-move") continue;
      const node = nodes.get(p.nodeId);
      if (!node) continue;
      if (p.kind === "tree-delete") {
        if (!node.deleteOp || compareOperations(node.deleteOp, op) < 0) nodes.set(p.nodeId, { ...node, deleted: p.deleted, deleteOp: op });
        continue;
      }
      if (p.kind === "tree-create" && node.createOp !== op || node.moveOp && compareOperations(node.moveOp, op) >= 0) continue;
      if (p.parentId !== null && !nodes.has(p.parentId)) continue;
      let parent = p.parentId;
      while (parent !== null && parent !== p.nodeId) parent = nodes.get(parent)!.parentId;
      if (parent === null) nodes.set(p.nodeId, { ...node, parentId: p.parentId, position: p.position, ...(p.kind === "tree-move" ? { moveOp: op } : {}) });
    }
    return nodes;
  }
  project(): readonly KernelTreeNode[] {
    if (this.cached) return this.cached;
    const nodes = this.replay(), result: KernelTreeNode[] = [], hidden = new Map<string, boolean>();
    for (const node of nodes.values()) {
      let ancestor: Node | undefined = node;
      const path: Node[] = [];
      while (ancestor && !hidden.has(ancestor.nodeId)) {
        path.push(ancestor);
        ancestor = ancestor.parentId === null ? undefined : nodes.get(ancestor.parentId);
      }
      let deleted = ancestor ? hidden.get(ancestor.nodeId)! : false;
      for (let i = path.length - 1; i >= 0; i--) { deleted ||= path[i]!.deleted; hidden.set(path[i]!.nodeId, deleted); }
      const { nodeId, parentId, position, nodeKind } = node;
      result.push({ nodeId, parentId, position, nodeKind, deleted });
    }
    result.sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId < b.nodeId ? -1 : a.nodeId > b.nodeId ? 1 : 0);
    this.cached = result; return result;
  }
}
