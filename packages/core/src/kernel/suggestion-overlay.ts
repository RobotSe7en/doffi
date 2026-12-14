import type { BranchId, ItemId, OpEnvelope, SuggestionHunk } from "./types.js";
import { compareOperations, itemKey, operationWidth, sameItem } from "./fugue-text.js";

export function suggestionHunkId(op: OpEnvelope): string { return itemKey(op.opId); }
type Alias = { source: ItemId; target: ItemId; length: number };

/** Non-overlapping actor intervals. A tentative review only allocates its own
 * intervals and falls through to the committed index for earlier decisions. */
export class ItemAliases {
  private readonly actors = new Map<string, Alias[]>();
  constructor(private readonly parent?: ItemAliases) {}
  private lowerBound(list: readonly Alias[], seq: number): number {
    let lo = 0, hi = list.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (list[mid]!.source.seq < seq) lo = mid + 1;
      else hi = mid;
    }
    return lo;
  }
  set(source: ItemId, length: number, target?: ItemId): void {
    let list = this.actors.get(source.actor);
    if (!list) {
      if (!target) return;
      this.actors.set(source.actor, list = []);
    }
    const i = this.lowerBound(list, source.seq), found = list[i]?.source.seq === source.seq;
    if (target) list.splice(i, found ? 1 : 0, { source, target, length });
    else if (found) list.splice(i, 1);
  }
  at(actor: string, seq: number): Alias | undefined {
    const list = this.actors.get(actor);
    const value = list?.[this.lowerBound(list, seq + 1) - 1];
    return value && seq < value.source.seq + value.length ? value : this.parent?.at(actor, seq);
  }
  next(actor: string, seq: number, end: number): number {
    const list = this.actors.get(actor);
    const boundary = Math.min(end, list?.[this.lowerBound(list, seq + 1)]?.source.seq ?? end);
    return this.parent?.next(actor, seq, boundary) ?? boundary;
  }
  values(): Alias[] { return [...this.actors.values()].flat(); }
}

export class KernelSuggestionOverlay {
  private readonly operations = new Map<string, OpEnvelope>();
  private readonly statuses = new Map<string, OpEnvelope>();
  private readonly byChunk = new Map<string, Map<string, OpEnvelope>>();
  private readonly byBranch = new Map<BranchId, Map<string, OpEnvelope>>();
  private readonly open = new Map<BranchId, Map<string, OpEnvelope>>();
  private readonly openChunks = new Map<BranchId, Map<string, Map<string, OpEnvelope>>>();
  private readonly accepted = new Map<string, ItemId>();
  private readonly copies = new Map<string, Map<OpEnvelope, ItemId>>();
  private readonly hidden = new Map<string, Map<string, OpEnvelope>>();
  private readonly conflicts = new Map<string, ItemAliases>();
  readonly aliases = new ItemAliases();

  private add(index: Map<string, Map<string, OpEnvelope>>, group: string, key: string, op: OpEnvelope): void {
    let list = index.get(group);
    if (!list) index.set(group, list = new Map());
    list.set(key, op);
  }
  apply(op: OpEnvelope): void {
    if (op.branchId !== "main") {
      const key = itemKey(op.opId);
      this.operations.set(key, op);
      this.add(this.byChunk, op.chunkId, key, op);
      this.add(this.byBranch, op.branchId, key, op);
      if (!this.statuses.has(key)) {
        this.add(this.open, op.branchId, key, op);
        let chunks = this.openChunks.get(op.branchId);
        if (!chunks) this.openChunks.set(op.branchId, chunks = new Map());
        this.add(chunks, op.chunkId, key, op);
      }
      else this.updateAliases(key);
    }
    const p = op.payload;
    if (p.kind !== "suggestion-status") return;
    const entries = new Map(p.acceptedOps?.map(item => [item.hunkId, item.opId]));
    for (const id of p.hunkIds) {
      const current = this.statuses.get(id), target = entries.get(id);
      if (target) {
        let copies = this.copies.get(id);
        if (!copies) this.copies.set(id, copies = new Map());
        copies.set(op, target);
      }
      if (!current || compareOperations(current, op) < 0) {
        this.statuses.set(id, op);
        const open = this.open.get(p.branchId), chunks = this.openChunks.get(p.branchId);
        open?.delete(id);
        const group = chunks?.get(op.chunkId);
        group?.delete(id);
        if (!group?.size) chunks?.delete(op.chunkId);
        if (!open?.size) { this.open.delete(p.branchId); this.openChunks.delete(p.branchId); }
        if (p.status === "accepted" && target) this.accepted.set(id, target);
        else this.accepted.delete(id);
      }
      this.updateAliases(id);
    }
  }
  private updateAliases(id: string): void {
    const original = this.operations.get(id), target = this.accepted.get(id);
    if (original) this.aliases.set(original.opId, operationWidth(original), target);
    for (const [decision, copy] of this.copies.get(id) ?? []) {
      if (decision === this.statuses.get(id)) continue;
      this.add(this.hidden, decision.chunkId, itemKey(copy), decision);
      if (original?.payload.kind !== "text-insert") continue;
      let index = this.conflicts.get(decision.chunkId);
      if (!index) this.conflicts.set(decision.chunkId, index = new ItemAliases());
      index.set(copy, operationWidth(original), target && !sameItem(copy, target) ? target : undefined);
    }
  }
  suppressed(chunkId: string): ReadonlyMap<string, OpEnvelope> | undefined { return this.hidden.get(chunkId); }
  decisionAliases(chunkId: string): ItemAliases | undefined { return this.conflicts.get(chunkId); }
  hunks(chunkId?: string, branchId?: BranchId): readonly SuggestionHunk[] {
    const source = chunkId ? this.byChunk.get(chunkId) : branchId ? this.byBranch.get(branchId) : this.operations;
    return [...source?.values() ?? []].filter(op => !branchId || op.branchId === branchId).sort(compareOperations).map(op => {
      const hunkId = itemKey(op.opId), p = this.statuses.get(hunkId)?.payload;
      return { hunkId, branchId: op.branchId as `sug:${string}`, chunkId: op.chunkId, operation: op, status: p?.kind === "suggestion-status" ? p.status : "pending" };
    });
  }
  hasPending(branchId: BranchId, chunkId: string): boolean { return this.openChunks.get(branchId)?.has(chunkId) ?? false; }
  pending(branchId: `sug:${string}`, ids?: readonly string[], chunkId?: string): readonly OpEnvelope[] {
    const open = this.open.get(branchId);
    if (!open) return [];
    if (ids) return ids.flatMap(id => open.get(id) ?? []).sort(compareOperations);
    const source = chunkId ? this.openChunks.get(branchId)?.get(chunkId) : open;
    return [...source?.values() ?? []].sort(compareOperations);
  }
  statusOperation(hunkId: string): OpEnvelope | undefined { return this.statuses.get(hunkId); }
}
