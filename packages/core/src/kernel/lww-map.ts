import type { KernelValue, OpEnvelope } from "./types.js";
import { compareOperations } from "./fugue-text.js";

/** Each property has its own register; disjoint concurrent edits never overwrite. */
export class KernelLwwMap {
  private readonly nodes = new Map<string, Map<string, OpEnvelope>>();
  apply(op: OpEnvelope): void {
    if (op.payload.kind !== "map-set" && op.payload.kind !== "map-delete") return;
    let node = this.nodes.get(op.payload.nodeId); if (!node) { node = new Map(); this.nodes.set(op.payload.nodeId, node); }
    const current = node.get(op.payload.key);
    if (!current || compareOperations(current, op) < 0) node.set(op.payload.key, op);
  }
  get(nodeId: string, key: string): OpEnvelope | undefined { return this.nodes.get(nodeId)?.get(key); }
  project(): Readonly<Record<string, Readonly<Record<string, KernelValue>>>> {
    const result: Record<string, Record<string, KernelValue>> = Object.create(null) as Record<string, Record<string, KernelValue>>;
    for (const id of [...this.nodes.keys()].sort()) {
      const node: Record<string, KernelValue> = Object.create(null) as Record<string, KernelValue>;
      for (const key of [...this.nodes.get(id)!.keys()].sort()) { const p = this.nodes.get(id)!.get(key)!.payload; if (p.kind === "map-set") node[key] = p.value; }
      if (Object.keys(node).length) result[id] = node;
    }
    return result;
  }
}
