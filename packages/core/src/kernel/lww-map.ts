import type { ItemId, KernelChunkStateCheckpoint, KernelLwwRegisterTuple, KernelValue, OpEnvelope } from "./types.js";
import { compareOperations } from "./fugue-text.js";
import { readStamp, type CheckpointWriter } from "./checkpoint.js";

/** Imported registers share their wire tuple. Only reads that need provenance
 * (optimistic checks and agent compensation) synthesize a full envelope. */
type Register = KernelLwwRegisterTuple | OpEnvelope;
export class KernelLwwMap {
  private readonly nodes = new Map<string, Map<string, Register>>();
  private readonly records = new Map<string, Set<string>>();
  private actors: readonly string[] = [];
  private chunkId = "";
  private base: NonNullable<KernelChunkStateCheckpoint["map"]> = [];
  recordOwners(name: string): Iterable<string> { return this.records.get(name) ?? []; }
  has(nodeId: string): boolean { return this.nodes.has(nodeId); }
  private put(nodeId: string, key: string, register: Register): void {
    let node = this.nodes.get(nodeId);
    if (!node) this.nodes.set(nodeId, node = new Map());
    if (key.startsWith("record:")) {
      let ids = this.records.get(key);
      if (!ids) this.records.set(key, ids = new Set());
      ids.add(nodeId);
    }
    node.set(key, register);
  }
  loadCheckpoint(base: KernelChunkStateCheckpoint, chunkId: string): void {
    this.actors = base.actors; this.chunkId = chunkId; this.base = base.map ?? [];
    for (const [id, registers] of base.map ?? []) for (const r of registers) this.put(id, r[0], r);
  }
  checkpoint(): NonNullable<KernelChunkStateCheckpoint["map"]> { return this.base; }
  /** Only the isolated stable fold can promote winning tail registers. */
  fold(writer: CheckpointWriter): NonNullable<KernelChunkStateCheckpoint["map"]> {
    return [...this.nodes.keys()].sort().map(id => [id, [...this.nodes.get(id)!.keys()].sort().map((key): KernelLwwRegisterTuple => {
      const op = this.get(id, key)!;
      return op.payload.kind === "map-set" ? [key, ...writer.stamp(op), 1, op.payload.value] : [key, ...writer.stamp(op), 0];
    })]);
  }
  apply(op: OpEnvelope): void {
    if (op.payload.kind !== "map-set" && op.payload.kind !== "map-delete") return;
    const { nodeId, key } = op.payload, current = this.nodes.get(nodeId)?.get(key);
    if (!current || compareOperations("opId" in current ? current : readStamp(this.actors, current[1], current[2], current[3]), op) < 0) this.put(nodeId, key, op);
  }
  get(nodeId: string, key: string): OpEnvelope | undefined {
    const r = this.nodes.get(nodeId)?.get(key);
    if (!r || "opId" in r) return r;
    return { ...readStamp(this.actors, r[1], r[2], r[3]), actorKind: "system", branchId: "main", chunkId: this.chunkId,
      payload: r[4] ? { kind: "map-set", nodeId, key, value: r[5] } : { kind: "map-delete", nodeId, key } };
  }
  versions(nodeId: string): Readonly<Record<string, ItemId>> {
    return Object.fromEntries(Array.from(this.nodes.get(nodeId) ?? [], ([key, r]) => [key, "opId" in r ? { ...r.opId } : { actor: this.actors[r[1]]!, seq: r[2] }]));
  }
  projectNode(id: string): Record<string, KernelValue> {
    const node: Record<string, KernelValue> = Object.create(null);
    const data = this.nodes.get(id);
    if (data) for (const key of [...data.keys()].sort()) {
      const r = data.get(key)!;
      if ("opId" in r) { if (r.payload.kind === "map-set") node[key] = r.payload.value; }
      else if (r[4]) node[key] = r[5];
    }
    return node;
  }
  project(): Readonly<Record<string, Readonly<Record<string, KernelValue>>>> {
    const result: Record<string, Record<string, KernelValue>> = Object.create(null);
    for (const id of [...this.nodes.keys()].sort()) {
      const node = this.projectNode(id);
      if (Object.keys(node).length) result[id] = node;
    }
    return result;
  }
}
