import { DocumentError } from "../errors.js";
import type { ItemId, ItemSpan, KernelOpPayload, KernelTextRun, OpEnvelope } from "./types.js";

export function itemKey(id: ItemId): string { return `${id.actor.length}:${id.actor}:${id.seq}`; }
export function compareItemIds(a: ItemId, b: ItemId): number { return a.actor < b.actor ? -1 : a.actor > b.actor ? 1 : a.seq - b.seq; }
export function sameItem(a: ItemId | null, b: ItemId | null): boolean { return a === b || a !== null && b !== null && a.actor === b.actor && a.seq === b.seq; }
export function compareOperations(a: Pick<OpEnvelope, "opId" | "clock">, b: Pick<OpEnvelope, "opId" | "clock">): number { return a.clock - b.clock || compareItemIds(a.opId, b.opId); }
export function operationWidth(op: OpEnvelope): number { return op.payload.kind === "text-insert" ? Math.max(1, op.payload.text.length) : 1; }
type Side = "left" | "right";
interface Run {
  start: ItemId; text: string; length: number; orderIndex: number; parent: Run | null; side: Side; rightOrigin: ItemId | null; leftOrigin: ItemId | null;
  left: Run[]; right: Run[]; deletions: Map<string, ItemId>; compacted: boolean;
}
export interface FugueCheckpointRun {
  readonly start: ItemId; readonly text: string; readonly length?: number; readonly parent: ItemId | null; readonly side: Side;
  readonly rightOrigin: ItemId | null; readonly leftOrigin: ItemId | null; readonly deletions: readonly ItemId[]; readonly compacted?: boolean;
}
export interface FugueCheckpoint { readonly runs: readonly FugueCheckpointRun[]; readonly restoredDeletions: readonly ItemId[]; readonly restoredRanges?: readonly { readonly deletion: ItemId; readonly spans: readonly ItemSpan[] }[] }
interface Located { run: Run; offset: number }
const emptyChildren: Run[] = [];
const ORDER_BLOCK_SIZE = 32;
function visibleWeight(run: Run | undefined): number { return run && !run.deletions.size ? run.length : 0; }
function runIndex(runs: readonly Run[], seq: number): number {
  let lo = 0, hi = runs.length;
  while (lo < hi) { const mid = lo + (hi - lo >> 1); if (runs[mid]!.start.seq < seq) lo = mid + 1; else hi = mid; }
  return lo;
}
function endId(run: Run): ItemId { return { actor: run.start.actor, seq: run.start.seq + run.length - 1 }; }
function invalid(message: string): never { throw new DocumentError("InvalidOperation", message); }
function unionSpans(input: readonly ItemSpan[]): ItemSpan[] {
  const spans = [...input].sort((a, b) => compareItemIds(a.start, b.start) || a.length - b.length), result: ItemSpan[] = [];
  for (const span of spans) {
    const prior = result[result.length - 1];
    if (prior && prior.start.actor === span.start.actor && span.start.seq - prior.start.seq <= prior.length) result[result.length - 1] = { start: prior.start, length: Math.max(prior.length, span.start.seq - prior.start.seq + span.length) };
    else result.push({ start: span.start, length: span.length });
  }
  return result;
}

/**
 * First-party run-compressed FugueMax (Weidner/Kleppmann, IV-C/IV-E).
 * A run encodes an implicit right-child chain. Only branching or deletion
 * boundaries allocate nodes; appending 10,000 characters retains one node.
 * Origins determine parent/side independently of concurrent delivery order.
 */
export class FugueText {
  private readonly actors = new Map<string, Run[]>();
  private readonly root: Run = { start: { actor: "", seq: 0 }, text: "", length: 0, orderIndex: -1, parent: null, side: "right", rightOrigin: null, leftOrigin: null, left: [], right: [], deletions: new Map(), compacted: false };
  private readonly pendingSkeletons = new Map<string, { length: number; deletions: readonly ItemId[] }>();
  private readonly pending = new Map<string, OpEnvelope>();
  private readonly waiting = new Map<string, Set<string>>();
  private readonly restored = new Map<string, ItemId>();
  private readonly restoredRanges = new Map<string, { deletion: ItemId; spans: ItemSpan[] }>();
  private readonly readyOperations: OpEnvelope[] = [];
  private draining = false;
  private visibleLength = 0;
  private changed = 0;
  private cachedOrder: Run[] | undefined;
  private blockWeights: number[] = [];
  private blockCount = 0;
  private fenwick = new Float64Array(2);
  private fenwickDirty = true;
  private identityAliases: readonly { readonly source: ItemId; readonly target: ItemId; readonly length: number }[] = [];

  get length(): number { return this.visibleLength; }
  get revision(): number { return this.changed; }
  get runCount(): number { let count = 0; for (const runs of this.actors.values()) count += runs.length; return count; }
  get pendingCount(): number { return this.pending.size; }
  setIdentityAliases(aliases: readonly { readonly source: ItemId; readonly target: ItemId; readonly length: number }[]): void { this.identityAliases = aliases; this.changed++; }
  private resolveIdentity(id: ItemId): ItemId {
    if (!this.identityAliases.length) return id;
    for (let pass = 0; pass <= this.identityAliases.length; pass++) {
      const alias = this.identityAliases.find(item => item.source.actor === id.actor && id.seq >= item.source.seq && id.seq < item.source.seq + item.length);
      if (!alias) return id;
      id = { actor: alias.target.actor, seq: alias.target.seq + id.seq - alias.source.seq };
    }
    return invalid("Cyclic materialization aliases.");
  }

  private find(id: ItemId): Located | undefined {
    id = this.resolveIdentity(id);
    const runs = this.actors.get(id.actor); if (!runs) return undefined;
    let lo = 0, hi = runs.length;
    while (lo < hi) { const mid = lo + (hi - lo >> 1); if (runs[mid]!.start.seq <= id.seq) lo = mid + 1; else hi = mid; }
    const run = runs[lo - 1]; return run && id.seq < run.start.seq + run.length ? { run, offset: id.seq - run.start.seq } : undefined;
  }
  has(id: ItemId): boolean { return this.find(id) !== undefined; }
  private register(run: Run): void {
    let runs = this.actors.get(run.start.actor); if (!runs) { runs = []; this.actors.set(run.start.actor, runs); }
    if (!runs.length || runs[runs.length - 1]!.start.seq < run.start.seq) runs.push(run);
    else runs.splice(runIndex(runs, run.start.seq), 0, run);
  }
  private split(run: Run, at: number): Run {
    if (at === 0) return run;
    if (at >= run.length) invalid("Run split is outside its item range.");
    const suffix: Run = {
      start: { actor: run.start.actor, seq: run.start.seq + at }, text: run.text.slice(at), length: run.length - at, orderIndex: -1, parent: run, side: "right",
      rightOrigin: run.rightOrigin, leftOrigin: { actor: run.start.actor, seq: run.start.seq + at - 1 },
      left: [], right: run.right, deletions: new Map(run.deletions), compacted: run.compacted,
    };
    for (const child of suffix.right) child.parent = suffix;
    run.text = run.text.slice(0, at); run.length = at; run.right = [suffix];
    this.adjustWeight(run, run.deletions.size ? 0 : -suffix.length);
    this.register(suffix); this.spliceOrder(run.orderIndex + 1, 0, suffix);
    return suffix;
  }
  private tail(id: ItemId): Run {
    const found = this.find(id); if (!found) invalid("Text item dependency is unavailable.");
    if (found.offset < found.run.length - 1) this.split(found.run, found.offset + 1);
    return found.run;
  }
  private head(id: ItemId): Run {
    const found = this.find(id); if (!found) invalid("Text item dependency is unavailable.");
    return this.split(found.run, found.offset);
  }
  private physicalOrder(): Run[] {
    if (this.cachedOrder) return this.cachedOrder;
    const result: Run[] = [], stack: Run[] = [this.root], own: boolean[] = [false];
    while (stack.length) {
      const run = stack.pop()!;
      if (own.pop()) { if (run !== this.root) result.push(run); continue; }
      for (let i = run.right.length - 1; i >= 0; i--) { stack.push(run.right[i]!); own.push(false); }
      stack.push(run); own.push(true);
      for (let i = run.left.length - 1; i >= 0; i--) { stack.push(run.left[i]!); own.push(false); }
    }
    this.blockWeights = [];
    for (let i = 0; i < result.length; i++) {
      const run = result[i]!; run.orderIndex = i;
      const block = Math.floor(i / ORDER_BLOCK_SIZE);
      this.blockWeights[block] = (this.blockWeights[block] ?? 0) + (run.deletions.size ? 0 : run.length);
    }
    this.blockCount = this.blockWeights.length;
    this.fenwickDirty = true; this.cachedOrder = result; return result;
  }
  private order(): Run[] { return this.physicalOrder(); }
  /** The tree includes zero padding up to a power of two. Appending a block
   * can reuse its existing prefix, and doubling needs only one new root. */
  private fenwickAdd(block: number, delta: number): void {
    if (this.fenwickDirty) return;
    if (this.blockCount >= this.fenwick.length) {
      const capacity = this.fenwick.length - 1, next = new Float64Array(capacity * 2 + 1);
      next.set(this.fenwick);
      next[capacity * 2] = this.fenwick[capacity]!;
      this.fenwick = next;
    }
    for (let i = block + 1; i < this.fenwick.length; i += i & -i) this.fenwick[i]! += delta;
  }
  private adjustWeight(run: Run, delta: number): void {
    if (!this.cachedOrder || !delta) return;
    const block = Math.floor(run.orderIndex / ORDER_BLOCK_SIZE);
    this.blockWeights[block]! += delta;
    this.fenwickAdd(block, delta);
  }
  /** Middle splices already shift block boundaries. Fold the new weights
   * into their parents once, only when a visible position is requested. */
  private ensureFenwick(): void {
    if (!this.fenwickDirty) return;
    let capacity = 1;
    while (capacity < this.blockCount) capacity *= 2;
    if (this.fenwick.length !== capacity + 1) this.fenwick = new Float64Array(capacity + 1);
    else this.fenwick.fill(0);
    for (let i = 1; i <= capacity; i++) {
      this.fenwick[i]! += this.blockWeights[i - 1] ?? 0;
      const parent = i + (i & -i);
      if (parent <= capacity) this.fenwick[parent]! += this.fenwick[i]!;
    }
    this.fenwickDirty = false;
  }
  private prefixAt(index: number): number {
    const order = this.order(), block = Math.floor(index / ORDER_BLOCK_SIZE);
    this.ensureFenwick();
    let offset = 0;
    for (let i = block; i > 0; i -= i & -i) offset += this.fenwick[i]!;
    for (let at = block * ORDER_BLOCK_SIZE; at < index; at++) { const run = order[at]!; if (!run.deletions.size) offset += run.length; }
    return offset;
  }
  private spliceOrder(index: number, remove: number, insert?: Run): void {
    const order = this.cachedOrder; if (!order) return;
    const firstBlock = Math.floor(index / ORDER_BLOCK_SIZE), count = Math.ceil((order.length + (insert ? 1 : -remove)) / ORDER_BLOCK_SIZE), limit = Math.max(count, this.blockCount);
    this.blockCount = count;
    let previous = visibleWeight(insert ?? order[index]);
    if (index + remove === order.length) {
      const delta = insert ? previous : -previous;
      this.blockWeights[firstBlock] = (this.blockWeights[firstBlock] ?? 0) + delta;
      this.blockWeights.length = count;
      this.fenwickAdd(firstBlock, delta);
      if (insert) { insert.orderIndex = index; order.push(insert); }
      else order.pop();
      return;
    }
    const edge = insert ? 1 : 0, direction = insert ? 1 : -1;
    for (let block = firstBlock; block < limit; block++) {
      const boundary = visibleWeight(order[(block + 1) * ORDER_BLOCK_SIZE - edge]);
      this.blockWeights[block] = (this.blockWeights[block] ?? 0) + (previous - boundary) * direction;
      previous = boundary;
    }
    this.blockWeights.length = count; this.fenwickDirty = true;
    if (insert) order.splice(index, remove, insert); else order.splice(index, remove);
    for (let i = index; i < order.length; i++) order[i]!.orderIndex = i;
  }
  private subtreeEdge(run: Run, end: boolean): number {
    if (end) { while (run.right.length) run = run.right[run.right.length - 1]!; return run.orderIndex + 1; }
    while (run.left.length) run = run.left[0]!; return run.orderIndex;
  }
  private visibleAt(index: number): { run: Run; offset: number } {
    const order = this.order();
    this.ensureFenwick();
    let block = 0, offset = index;
    for (let step = 1 << (31 - Math.clz32(this.blockCount)); step; step >>>= 1) {
      const next = block + step;
      if (next <= this.blockCount && this.fenwick[next]! <= offset) {
        block = next;
        offset -= this.fenwick[next]!;
      }
    }
    for (let at = block * ORDER_BLOCK_SIZE; at < order.length; at++) {
      const run = order[at]!; if (run.deletions.size) continue;
      if (offset < run.length) return { run, offset }; offset -= run.length;
    }
    return invalid("UTF-16 item index is outside the text.");
  }

  /** Walk adjacent visible runs once; Peritext boundary expansion never restarts a lookup. */
  *itemsFrom(index: number, direction: 1 | -1): IterableIterator<{ id: ItemId; left: ItemId | null; right: ItemId | null }> {
    if (index < 0 || index >= this.visibleLength) return;
    const first = this.visibleAt(index), order = this.order(); let at = first.run.orderIndex, offset = first.offset;
    while (at >= 0 && at < order.length) {
      const run = order[at]!;
      if (!run.deletions.size) for (; offset >= 0 && offset < run.length; offset += direction) yield { id: { actor: run.start.actor, seq: run.start.seq + offset }, left: offset ? { actor: run.start.actor, seq: run.start.seq + offset - 1 } : run.leftOrigin, right: run.rightOrigin };
      at += direction; offset = direction === 1 ? 0 : (order[at]?.length ?? 0) - 1;
    }
  }
  /** Existing item order is immutable; no serialization or hash is involved. */
  compare(a: ItemId | null, b: ItemId | null): number {
    if (sameItem(a, b)) return 0;
    if (a === null) return 1; if (b === null) return -1; // null right-origin is the end sentinel.
    const one = this.find(a), two = this.find(b); if (!one || !two) invalid("Text order dependency is unavailable.");
    if (one.run === two.run) return one.offset - two.offset;
    this.physicalOrder(); return one.run.orderIndex - two.run.orderIndex;
  }
  private descendant(right: Located, left: Located | undefined): boolean {
    if (!left) return true;
    if (right.run === left.run) return right.offset > left.offset;
    let run: Run | null = right.run;
    while (run && run !== this.root) {
      const parent: Run | null = run.parent;
      if (parent === left.run) return true;
      run = parent;
    }
    return false;
  }
  private dependencies(op: OpEnvelope): ItemId[] {
    const p = op.payload;
    if (p.kind === "text-insert") return [p.left, p.right].filter((id): id is ItemId => id !== null && !this.has(id));
    if (p.kind === "text-delete" || p.kind === "text-restore") {
      const missing: ItemId[] = [];
      for (const span of p.spans) {
        let seq = span.start.seq, remaining = span.length;
        while (remaining) {
          const found = this.find({ actor: span.start.actor, seq });
          if (!found) { missing.push({ actor: span.start.actor, seq }); break; }
          const take = Math.min(remaining, found.run.length - found.offset); seq += take; remaining -= take;
        }
      }
      return missing;
    }
    return [];
  }
  canApply(op: OpEnvelope): boolean { return !this.dependencies(op).length; }
  /** Returns false while a causally earlier insertion is still in flight. */
  apply(op: OpEnvelope): boolean {
    if (!op.payload.kind.startsWith("text-")) return true;
    const missing = this.dependencies(op), key = itemKey(op.opId);
    if (missing.length) {
      this.pending.set(key, op);
      for (const id of missing) { const dependency = itemKey(id); let wait = this.waiting.get(dependency); if (!wait) { wait = new Set(); this.waiting.set(dependency, wait); } wait.add(key); }
      return false;
    }
    this.pending.delete(key);
    const p = op.payload;
    if (p.kind === "text-insert") { const skeleton = this.pendingSkeletons.get(key); this.integrateInsert(op, p, skeleton?.length, skeleton?.deletions); this.pendingSkeletons.delete(key); }
    else if (p.kind === "text-delete" || p.kind === "text-restore") this.integrateDeletion(op, p);
    this.order(); return true;
  }
  /** Cold projection replay of an already retired checkpoint identity range. */
  applySkeleton(op: OpEnvelope, length: number, deletions: readonly ItemId[]): void {
    if (op.payload.kind !== "text-insert" || !deletions.length) invalid("An erased skeleton must remain deleted.");
    this.pendingSkeletons.set(itemKey(op.opId), { length, deletions }); this.apply(op);
  }
  private integrateInsert(op: OpEnvelope, p: Extract<KernelOpPayload, { kind: "text-insert" }>, length = p.text.length, deletions: readonly ItemId[] = []): void {
    if (!length || this.has(op.opId)) return;
    const left = p.left === null ? undefined : this.find(p.left), right = p.right === null ? undefined : this.find(p.right);
    const side: Side = right && this.descendant(right, left) ? "left" : "right";
    const parent = side === "left" ? this.head(p.right!) : p.left === null ? this.root : this.tail(p.left);
    if (parent[side] === emptyChildren) parent[side] = [];
    const siblings = parent[side];
    const before = (sibling: Run): boolean =>
      ((side === "right" ? -this.compare(p.right, sibling.rightOrigin) : 0) || compareItemIds(op.opId, sibling.start)) < 0;
    let at = siblings.length;
    if (at && before(siblings[at - 1]!)) {
      let lo = 0, hi = at - 1;
      while (lo < hi) {
        const mid = lo + (hi - lo >> 1);
        if (before(siblings[mid]!)) hi = mid; else lo = mid + 1;
      }
      at = lo;
    }
    const run: Run = { start: op.opId, text: p.text, length, orderIndex: -1, parent, side, rightOrigin: p.right, leftOrigin: p.left, left: [], right: [], deletions: new Map(deletions.map(id => [itemKey(id), id])), compacted: p.text.length !== length };
    const index = !this.cachedOrder ? 0 : at < siblings.length ? this.subtreeEdge(siblings[at]!, false) : side === "left" ? parent.orderIndex : siblings.length ? this.subtreeEdge(siblings[siblings.length - 1]!, true) : parent === this.root ? 0 : parent.orderIndex + 1;
    if (at === siblings.length) siblings.push(run); else siblings.splice(at, 0, run);
    this.register(run); this.visibleLength += deletions.length ? 0 : length; this.changed++; this.spliceOrder(index, 0, run);
    this.mergeAround(run);
    // Wake only operations that reference this range, rather than scanning the pending log.
    const wake = new Set<string>();
    if (length < this.waiting.size) {
      for (let i = 0; i < length; i++) {
        const dependency = itemKey({ actor: op.opId.actor, seq: op.opId.seq + i }), wait = this.waiting.get(dependency);
        if (wait) { for (const waiting of wait) wake.add(waiting); this.waiting.delete(dependency); }
      }
    } else if (this.waiting.size) {
      const prefix = `${op.opId.actor.length}:${op.opId.actor}:`;
      for (const [key, wait] of this.waiting) if (key.startsWith(prefix)) {
        const seq = Number(key.slice(prefix.length));
        if (seq >= op.opId.seq && seq - op.opId.seq < length) { for (const waiting of wait) wake.add(waiting); this.waiting.delete(key); }
      }
    }
    for (const pending of wake) { const waiting = this.pending.get(pending); if (waiting) this.readyOperations.push(waiting); }
    if (!this.draining) {
      this.draining = true;
      try { while (this.readyOperations.length) { const waiting = this.readyOperations.pop()!; if (this.pending.has(itemKey(waiting.opId))) this.apply(waiting); } }
      finally { this.draining = false; }
    }
  }
  private integrateDeletion(op: OpEnvelope, p: Extract<KernelOpPayload, { kind: "text-delete" | "text-restore" }>): void {
    const deletion = p.kind === "text-delete" ? op.opId : p.deletion, key = itemKey(deletion);
    if (p.kind === "text-restore") {
      let ranges = this.restoredRanges.get(key); if (!ranges) { ranges = { deletion, spans: [] }; this.restoredRanges.set(key, ranges); }
      const combined = [...ranges.spans]; for (const span of p.spans) combined.push(span); ranges.spans = unionSpans(combined);
    }
    for (const span of p.spans) {
      let seq = span.start.seq, remaining = span.length;
      while (remaining) {
        const found = this.find({ actor: span.start.actor, seq }); if (!found) invalid("Deletion dependency is unavailable.");
        let run = this.split(found.run, found.offset); let take = Math.min(remaining, run.length), restored = this.restored.has(key);
        if (p.kind === "text-delete") for (const span of this.restoredRanges.get(key)?.spans ?? []) {
          if (span.start.actor !== run.start.actor) continue;
          if (seq >= span.start.seq && seq < span.start.seq + span.length) { restored = true; take = Math.min(take, span.start.seq + span.length - seq); }
          else if (span.start.seq > seq) take = Math.min(take, span.start.seq - seq);
        }
        if (take < run.length) this.split(run, take);
        const wasDeleted = run.deletions.size > 0;
        const present = p.kind === "text-delete" && !restored, changes = run.deletions.has(key) !== present;
        if (changes) {
          if (run.compacted) run.deletions = new Map(run.deletions);
          if (present) run.deletions.set(key, deletion); else if (run.text.length === run.length) run.deletions.delete(key);
          run.compacted = run.text.length !== run.length;
        }
        if (wasDeleted !== (run.deletions.size > 0)) { const delta = wasDeleted ? take : -take; this.visibleLength += delta; this.adjustWeight(run, delta); }
        seq += take; remaining -= take;
        this.mergeAround(run);
      }
    }
    this.changed++;
  }
  private mergeAround(run: Run): Run {
    const parent = run.parent;
    if (parent && parent !== this.root && run.side === "right" && parent.right.length === 1 && run.left.length === 0 && parent.deletions.size === run.deletions.size && [...parent.deletions.keys()].every(key => run.deletions.has(key)) && parent.start.actor === run.start.actor && parent.start.seq + parent.length === run.start.seq && sameItem(parent.rightOrigin, run.rightOrigin) && (parent.text.length === 0) === (run.text.length === 0) && parent.compacted === run.compacted) {
      parent.text += run.text; parent.length += run.length; parent.right = run.right;
      this.adjustWeight(parent, run.deletions.size ? 0 : run.length);
      for (const child of parent.right) child.parent = parent;
      const runs = this.actors.get(run.start.actor)!;
      if (runs[runs.length - 1] === run) runs.pop();
      else runs.splice(runIndex(runs, run.start.seq), 1);
      this.spliceOrder(run.orderIndex, 1);
      return this.mergeAround(parent);
    }
    if (run.right.length === 1) {
      const child = run.right[0]!;
      if (child.start.actor === run.start.actor && child.start.seq === run.start.seq + run.length && child.left.length === 0 && sameItem(run.rightOrigin, child.rightOrigin) && (run.text.length === 0) === (child.text.length === 0) && run.deletions.size === child.deletions.size && [...run.deletions.keys()].every(key => child.deletions.has(key)) && run.compacted === child.compacted) return this.mergeAround(child);
    }
    return run;
  }
  text(): string { return this.order().filter(run => !run.deletions.size).map(run => run.text).join(""); }
  runs(): readonly KernelTextRun[] { return this.order().map(run => ({ start: { ...run.start }, text: run.text, deleted: run.deletions.size > 0, ...(run.text.length === run.length ? {} : { length: run.length }) })); }
  itemAt(index: number): ItemId {
    if (!Number.isSafeInteger(index) || index < 0 || index >= this.visibleLength) invalid("UTF-16 item index is outside the text.");
    const found = this.visibleAt(index); return { actor: found.run.start.actor, seq: found.run.start.seq + found.offset };
  }
  insertPayload(index: number, text: string): Extract<KernelOpPayload, { kind: "text-insert" }> {
    if (!Number.isSafeInteger(index) || index < 0 || index > this.visibleLength || !text.length) invalid("Insertion requires a nonempty string and a valid UTF-16 index.");
    const predecessor = index ? this.visibleAt(index - 1) : undefined, left = predecessor ? { actor: predecessor.run.start.actor, seq: predecessor.run.start.seq + predecessor.offset } : null;
    // The immediate physical successor includes tombstones, as specified by Fugue.
    let right: ItemId | null = null;
    const order = this.order();
    if (left === null) right = order[0]?.start ?? null;
    else {
      const located = predecessor!;
      if (located.offset + 1 < located.run.length) right = { actor: left.actor, seq: left.seq + 1 };
      else right = order[located.run.orderIndex + 1]?.start ?? null;
    }
    return { kind: "text-insert", left, right, text };
  }
  visibleRuns(from: number, to: number): KernelTextRun[] {
    return this.deletePayload(from, to).spans.map(({ start, length }) => {
      const { run, offset } = this.find(start)!;
      return { start, deleted: false, text: run.text.slice(offset, offset + length) };
    });
  }
  deletePayload(from: number, to: number): Extract<KernelOpPayload, { kind: "text-delete" }> {
    if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to <= from || to > this.visibleLength) invalid("Deletion requires a nonempty UTF-16 range.");
    const spans: ItemSpan[] = [], found = this.visibleAt(from), order = this.order();
    let nextOffset = this.prefixAt(found.run.orderIndex);
    for (let at = found.run.orderIndex; at < order.length; at++) {
      const run = order[at]!, offset = nextOffset;
      if (offset >= to) break; if (run.deletions.size) continue; nextOffset += run.length;
      const start = Math.max(0, from - offset), end = Math.min(run.length, to - offset);
      if (start < end) spans.push({ start: { actor: run.start.actor, seq: run.start.seq + start }, length: end - start });
    }
    return { kind: "text-delete", spans };
  }
  /** Full order positions retain deleted identities, so partial deletion never guesses a new quote. */
  positions(start: ItemId, end: ItemId): { from: number; to: number; live: number } | undefined {
    const one = this.find(start), two = this.find(end); if (!one || !two) return undefined;
    this.order(); if (one.run.orderIndex > two.run.orderIndex || one.run === two.run && one.offset > two.offset) return undefined;
    const from = this.prefixAt(one.run.orderIndex) + (one.run.deletions.size ? 0 : one.offset), to = this.prefixAt(two.run.orderIndex) + (two.run.deletions.size ? 0 : two.offset + 1);
    return { from, to, live: to - from };
  }
  /** Deleted but undoable runs are distinct from permanently erased skeletons. */
  intervalState(start: ItemId, end: ItemId): "erased" | "live" | "mixed" {
    const first = this.find(start), last = this.find(end);
    if (!first || !last) return "mixed";
    const order = this.order();
    if (first.run.orderIndex > last.run.orderIndex || first.run === last.run && first.offset > last.offset) return "erased";
    let live = false;
    for (let i = first.run.orderIndex; i <= last.run.orderIndex; i++) {
      const run = order[i]!;
      if (!run.deletions.size) live = true;
      else if (!run.compacted || run.text !== "") return "mixed";
    }
    return live ? "live" : "erased";
  }
  originOf(id: ItemId): { left: ItemId | null; right: ItemId | null } | undefined {
    id = this.resolveIdentity(id);
    const found = this.find(id); if (!found) return undefined;
    return { left: found.offset ? { actor: id.actor, seq: id.seq - 1 } : found.run.leftOrigin, right: found.run.rightOrigin };
  }
  visibleItems(): readonly { readonly start: ItemId; readonly length: number; readonly from: number }[] {
    const result: { start: ItemId; length: number; from: number }[] = []; let from = 0;
    for (const run of this.order()) if (!run.deletions.size) { result.push({ start: run.start, length: run.length, from }); from += run.length; }
    return result;
  }
  /** Unlike a surviving annotation anchor, a replacement must still own
   * every item in the original interval, in order, without an insertion. */
  matchesInterval(span: ItemSpan): boolean {
    const { start, length } = span;
    const range = this.positions(start, { actor: start.actor, seq: start.seq + length - 1 });
    if (!range || range.live !== length) return false;
    let seq = start.seq;
    for (const part of this.deletePayload(range.from, range.to).spans) {
      if (part.start.actor !== start.actor || part.start.seq !== seq) return false;
      seq += part.length;
    }
    return true;
  }
  isSpanVisible(span: ItemSpan): boolean {
    let seq = span.start.seq, remaining = span.length;
    while (remaining) {
      const original = { actor: span.start.actor, seq }, resolved = this.resolveIdentity(original), found = this.find(original);
      const alias = this.identityAliases.find(item => item.source.actor === original.actor && original.seq >= item.source.seq && original.seq < item.source.seq + item.length);
      const nextAlias = this.identityAliases.filter(item => item.source.actor === original.actor && item.source.seq > seq).reduce((minimum, item) => Math.min(minimum, item.source.seq), seq + remaining);
      const length = alias ? Math.min(remaining, alias.source.seq + alias.length - seq) : Math.min(remaining, nextAlias - seq);
      if (found) {
        const order = this.order(), start = found.run.orderIndex;
        for (let at = start; at < order.length; at++) { const run = order[at]!; if (run.start.actor === resolved.actor && run.start.seq < resolved.seq + length && resolved.seq < run.start.seq + run.length && !run.deletions.size) return true; }
      }
      seq += length; remaining -= length;
    }
    return false;
  }
  pendingOperations(): readonly OpEnvelope[] { return [...this.pending.values()]; }
  /** Projection-only attribution mask; it never changes permanent restore intent. */
  maskDeletion(deletion: ItemId, spans: readonly ItemSpan[], present: boolean): void {
    const key = itemKey(deletion);
    for (const span of spans) {
      let seq = span.start.seq, remaining = span.length;
      while (remaining) {
        const found = this.find({ actor: span.start.actor, seq });
        if (!found) break;
        const run = this.split(found.run, found.offset), take = Math.min(remaining, run.length); if (take < run.length) this.split(run, take);
        const wasDeleted = run.deletions.size > 0; if (run.compacted) { run.deletions = new Map(run.deletions); run.compacted = run.text.length !== run.length; }
        if (present) run.deletions.set(key, deletion); else if (run.text.length === run.length) run.deletions.delete(key);
        if (wasDeleted !== (run.deletions.size > 0)) { const delta = wasDeleted ? take : -take; this.visibleLength += delta; this.adjustWeight(run, delta); }
        seq += take; remaining -= take;
      }
    }
    this.changed++; this.order();
  }
  checkpoint(): FugueCheckpoint {
    return { runs: this.order().map(run => ({ start: run.start, text: run.text, ...(run.text.length === run.length ? {} : { length: run.length }), parent: run.parent === this.root || !run.parent ? null : run.side === "left" ? run.parent.start : endId(run.parent), side: run.side, rightOrigin: run.rightOrigin, leftOrigin: run.leftOrigin, deletions: [...run.deletions.values()].sort(compareItemIds), ...(run.compacted ? { compacted: true } : {}) })), restoredDeletions: [...this.restored.values()].sort(compareItemIds), restoredRanges: [...this.restoredRanges.values()].sort((a, b) => compareItemIds(a.deletion, b.deletion)).map(range => ({ deletion: range.deletion, spans: [...range.spans].sort((a, b) => compareItemIds(a.start, b.start) || a.length - b.length) })) };
  }
  loadCheckpoint(checkpoint: FugueCheckpoint): void {
    if (this.runCount) invalid("Text checkpoint requires an empty block.");
    const candidate = new FugueText(); candidate.installCheckpoint(checkpoint);
    for (const [actor, runs] of candidate.actors) this.actors.set(actor, runs);
    for (const [key, value] of candidate.restored) this.restored.set(key, value);
    for (const [key, value] of candidate.restoredRanges) this.restoredRanges.set(key, value);
    this.root.left = candidate.root.left; this.root.right = candidate.root.right;
    for (const child of [...this.root.left, ...this.root.right]) child.parent = this.root;
    this.visibleLength = candidate.visibleLength; this.cachedOrder = undefined; this.changed++; this.order();
  }
  private installCheckpoint(checkpoint: FugueCheckpoint): void {
    for (const id of checkpoint.restoredDeletions) this.restored.set(itemKey(id), id);
    for (const range of checkpoint.restoredRanges ?? []) {
      const current = this.restoredRanges.get(itemKey(range.deletion)), combined = current ? [...current.spans] : []; for (const span of range.spans) combined.push(span);
      this.restoredRanges.set(itemKey(range.deletion), { deletion: range.deletion, spans: unionSpans(combined) });
    }
    // Checkpoint order is traversal order, which may put left children before parents.
    const pending: { source: FugueCheckpointRun; run: Run }[] = [];
    for (const source of checkpoint.runs) {
      const run: Run = { start: source.start, text: source.text, length: source.length ?? source.text.length, orderIndex: -1, parent: null, side: source.side, rightOrigin: source.rightOrigin, leftOrigin: source.leftOrigin, left: [], right: [], deletions: new Map(source.deletions.map(id => [itemKey(id), id])), compacted: source.compacted ?? false };
      if (!run.length || !Number.isSafeInteger(run.length) || run.text.length !== run.length && (run.text !== "" || !run.deletions.size) || run.length - 1 > Number.MAX_SAFE_INTEGER - run.start.seq || this.has(run.start)) invalid("Invalid text checkpoint run.");
      this.register(run); pending.push({ source, run }); if (!run.deletions.size) this.visibleLength += run.length;
    }
    for (const { source, run } of pending) {
      const located = source.parent === null ? undefined : this.find(source.parent);
      const parent = source.parent === null ? this.root : located?.run;
      if (!parent || parent === run) invalid("Invalid text checkpoint parent.");
      if (located && located.offset !== (source.side === "left" ? 0 : parent.length - 1)) invalid("Checkpoint parent must be at the encoded run boundary.");
      run.parent = parent; parent[run.side].push(run);
    }
    for (const runs of this.actors.values()) for (let i = 1; i < runs.length; i++) if (runs[i - 1]!.start.seq + runs[i - 1]!.length > runs[i]!.start.seq) invalid("Checkpoint item ranges overlap.");
    const complete = new Set<Run>();
    for (const { run } of pending) {
      const chain = new Set<Run>(); let node: Run | null = run;
      while (node && node !== this.root && !complete.has(node)) { if (chain.has(node)) invalid("Text checkpoint parent cycle."); chain.add(node); node = node.parent; }
      for (const item of chain) complete.add(item);
    }
    const order = this.order();
    if (order.length !== pending.length || order.some((run, index) => !sameItem(run.start, checkpoint.runs[index]!.start))) invalid("Text checkpoint is not in canonical traversal order.");
    for (const { run } of pending) {
      if (run.leftOrigin !== null && (!this.has(run.leftOrigin) || this.compare(run.leftOrigin, run.start) >= 0) || run.rightOrigin !== null && (!this.has(run.rightOrigin) || this.compare(endId(run), run.rightOrigin) >= 0)) invalid("Text checkpoint origin is dangling or unordered.");
      if (run.side === "right" && !sameItem(run.leftOrigin, run.parent === this.root ? null : endId(run.parent!)) || run.side === "left" && !sameItem(run.rightOrigin, run.parent!.start)) invalid("Text checkpoint origins disagree with its parent.");
      for (let i = 1; i < run.left.length; i++) if (compareItemIds(run.left[i - 1]!.start, run.left[i]!.start) >= 0) invalid("Text checkpoint left siblings are unordered.");
      for (let i = 1; i < run.right.length; i++) {
        const a = run.right[i - 1]!, b = run.right[i]!, compare = -this.compare(a.rightOrigin, b.rightOrigin) || compareItemIds(a.start, b.start);
        if (compare >= 0) invalid("Text checkpoint right siblings are unordered.");
      }
    }
    const sharedDeletions = new Map<string, Map<string, ItemId>>();
    for (const { run } of pending) if (run.compacted) {
      if (!run.left.length) run.left = emptyChildren; if (!run.right.length) run.right = emptyChildren;
      const key = [...run.deletions.keys()].sort().join("|"), shared = sharedDeletions.get(key); if (shared) run.deletions = shared; else sharedDeletions.set(key, run.deletions);
    }
    this.changed++;
  }
  /** Compact deleted payloads into run skeletons; identities and selective restoration remain exact. */
  compact(confirmed: Readonly<Record<string, number>>, protectedItems: ReadonlySet<string> & { intersects?: (start: ItemId, length: number) => boolean }): { before: number; after: number; tombstones: number } {
    const before = this.runCount; let tombstones = 0;
    const sharedDeletions = new Map<string, Map<string, ItemId>>();
    for (const run of this.order()) {
      if (!run.deletions.size || run.compacted && !run.text.length || (confirmed[run.start.actor] ?? 0) < run.start.seq + run.length - 1 || [...run.deletions.values()].some(id => (confirmed[id.actor] ?? 0) < id.seq)) continue;
      let protectedRun = protectedItems.intersects?.(run.start, run.length) ?? false;
      if (!protectedItems.intersects) for (let offset = 0; offset < run.length && !protectedRun; offset++) protectedRun = protectedItems.has(itemKey({ actor: run.start.actor, seq: run.start.seq + offset }));
      if (!protectedRun) {
        // Confirmation retires unprotected ordinary undo text. Origins keep a
        // length-only skeleton; active anchors/branches/Agent inverses pin payloads.
        run.text = "";
        if (!run.left.length) run.left = emptyChildren;
        if (!run.right.length) run.right = emptyChildren;
        const deletionKey = [...run.deletions.keys()].sort().join("|");
        const shared = sharedDeletions.get(deletionKey);
        if (shared) run.deletions = shared; else sharedDeletions.set(deletionKey, run.deletions);
        run.compacted = true; tombstones++;
      }
    }
    // Detach retained UTF-16 slices from retired backing strings at this cold boundary.
    if (tombstones) for (const run of this.order()) if (run.text.length) run.text = run.text.split("").join("");
    for (const run of [...this.order()].reverse()) if (this.find(run.start)?.run === run) this.mergeAround(run);
    this.order(); return { before, after: this.runCount, tombstones };
  }
}
