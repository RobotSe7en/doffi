import type { KernelValue, OpEnvelope } from "./types.js";
import { compareOperations } from "./fugue-text.js";

/** Each property has its own register; disjoint concurrent edits never overwrite. */
export class KernelLwwMap {
  private readonly nodes = new Map<string, Map<string, OpEnvelope>>();
  private readonly records = new Map<string, Set<string>>();
  recordOwners(name: string): Iterable<string> { return this.records.get(name) ?? []; }
  has(nodeId: string): boolean { return this.nodes.has(nodeId); }
  apply(op: OpEnvelope): void {
    if (op.payload.kind !== "map-set" && op.payload.kind !== "map-delete") return;
    let node = this.nodes.get(op.payload.nodeId); if (!node) { node = new Map(); this.nodes.set(op.payload.nodeId, node); }
    const current = node.get(op.payload.key);
    if (!current && op.payload.key.startsWith("record:")) {
      let ids = this.records.get(op.payload.key);
      if (!ids) this.records.set(op.payload.key, ids = new Set());
      ids.add(op.payload.nodeId);
    }
    if (!current || compareOperations(current, op) < 0) node.set(op.payload.key, op);
  }
  get(nodeId: string, key: string): OpEnvelope | undefined { return this.nodes.get(nodeId)?.get(key); }
  versions(nodeId: string): Readonly<Record<string, import("./types.js").ItemId>> {
    return Object.fromEntries(Array.from(this.nodes.get(nodeId) ?? [], ([key, op]) => [key, { ...op.opId }]));
  }
  projectNode(id: string): Record<string, KernelValue> {
    const node: Record<string, KernelValue> = Object.create(null);
    const data = this.nodes.get(id);
    if (data) for (const key of [...data.keys()].sort()) {
      const p = data.get(key)!.payload;
      if (p.kind === "map-set") node[key] = p.value;
    }
    return node;
  }
  project(): Readonly<Record<string, Readonly<Record<string, KernelValue>>>> {
    const result: Record<string, Record<string, KernelValue>> = Object.create(null) as Record<string, Record<string, KernelValue>>;
    for (const id of [...this.nodes.keys()].sort()) {
      const node = this.projectNode(id);
      if (Object.keys(node).length) result[id] = node;
    }
    return result;
  }
}
