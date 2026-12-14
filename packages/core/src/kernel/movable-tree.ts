import type { KernelTreeNode, OpEnvelope } from "./types.js";
import { compareOperations, itemKey } from "./fugue-text.js";

/**
 * Timestamp-ordered move replay implements the Kleppmann safe-parent rule.
 * A move that would create a cycle retains the previous safe parent. Missing
 * parents stay at the invisible root until their creation is delivered.
 */
export class KernelMovableTree {
  private readonly operations = new Map<string, OpEnvelope>();
  private cached: readonly KernelTreeNode[] | undefined;
  private live: Set<string> | undefined;
  hasLive(nodeId: string): boolean {
    if (!this.live) {
      const live = new Set<string>();
      for (const node of this.project()) if (!node.deleted) live.add(node.nodeId);
      this.live = live;
    }
    return this.live.has(nodeId);
  }
  apply(op: OpEnvelope): void { if (op.payload.kind.startsWith("tree-")) { this.operations.set(itemKey(op.opId), op); this.cached = undefined; this.live = undefined; } }
  project(): readonly KernelTreeNode[] {
    if (this.cached) return this.cached;
    const nodes = new Map<string, { nodeId: string; parentId: string | null; position: string; nodeKind: string; deleted: boolean }>();
    const ordered = [...this.operations.values()].sort(compareOperations);
    // Creation identities exist for the entire replay; out-of-order creation delivery cannot make dangling links.
    for (const op of ordered) if (op.payload.kind === "tree-create" && !nodes.has(op.payload.nodeId)) {
      const p = op.payload; nodes.set(p.nodeId, { nodeId: p.nodeId, parentId: null, position: p.position, nodeKind: p.nodeKind, deleted: false });
    }
    for (const op of ordered) {
      const p = op.payload; if (!p.kind.startsWith("tree-")) continue;
      if (p.kind === "tree-delete") { const node = nodes.get(p.nodeId); if (node) node.deleted = p.deleted; continue; }
      if (p.kind !== "tree-create" && p.kind !== "tree-move") continue;
      const node = nodes.get(p.nodeId); if (!node) continue;
      if (p.parentId !== null && !nodes.has(p.parentId)) continue;
      let parent = p.parentId, cycle = false;
      while (parent !== null) { if (parent === p.nodeId) { cycle = true; break; } parent = nodes.get(parent)?.parentId ?? null; }
      if (!cycle) { node.parentId = p.parentId; node.position = p.position; }
    }
    const result: KernelTreeNode[] = [];
    // A deleted parent hides descendants without moving or losing their permanent identities.
    for (const node of nodes.values()) {
      let parent = node.parentId, hidden = node.deleted;
      while (parent !== null) { const ancestor = nodes.get(parent)!; hidden ||= ancestor.deleted; parent = ancestor.parentId; }
      result.push({ ...node, deleted: hidden });
    }
    result.sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId < b.nodeId ? -1 : a.nodeId > b.nodeId ? 1 : 0);
    this.cached = result; return result;
  }
}
