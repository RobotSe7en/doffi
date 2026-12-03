import { DocumentError } from "../errors.js";
import type { ItemId, ItemSpan, KernelOpPayload, KernelTextRun, OpEnvelope } from "./types.js";

export function itemKey(id: ItemId): string { return `${id.actor.length}:${id.actor}:${id.seq}`; }
export function compareItemIds(a: ItemId, b: ItemId): number { return a.actor < b.actor ? -1 : a.actor > b.actor ? 1 : a.seq - b.seq; }
export function sameItem(a: ItemId | null, b: ItemId | null): boolean { return a === b || a !== null && b !== null && a.actor === b.actor && a.seq === b.seq; }
export function compareOperations(a: OpEnvelope, b: OpEnvelope): number { return a.clock - b.clock || compareItemIds(a.opId, b.opId); }
export function operationWidth(op: OpEnvelope): number { return op.payload.kind === "text-insert" ? Math.max(1, op.payload.text.length) : 1; }
type Side = "left" | "right";
interface Run {
  start: ItemId; text: string; parent: Run | null; side: Side; rightOrigin: ItemId | null; leftOrigin: ItemId | null;
  left: Run[]; right: Run[]; deletions: Map<string, ItemId>; compacted: boolean;
}
export interface FugueCheckpointRun {
  readonly start: ItemId; readonly text: string; readonly parent: ItemId | null; readonly side: Side;
  readonly rightOrigin: ItemId | null; readonly leftOrigin: ItemId | null; readonly deletions: readonly ItemId[]; readonly compacted?: boolean;
}
export interface FugueCheckpoint { readonly runs: readonly FugueCheckpointRun[]; readonly restoredDeletions: readonly ItemId[]; readonly restoredRanges?: readonly { readonly deletion: ItemId; readonly spans: readonly ItemSpan[] }[] }
interface Located { run: Run; offset: number }
const emptyChildren: Run[] = [];
function endId(run: Run): ItemId { return { actor: run.start.actor, seq: run.start.seq + run.text.length - 1 }; }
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
  private readonly root: Run = { start: { actor: "", seq: 0 }, text: "", parent: null, side: "right", rightOrigin: null, leftOrigin: null, left: [], right: [], deletions: new Map(), compacted: false };
  private readonly pending = new Map<string, OpEnvelope>();
  private readonly waiting = new Map<string, Set<string>>();
  private readonly restored = new Map<string, ItemId>();
  private readonly restoredRanges = new Map<string, { deletion: ItemId; spans: ItemSpan[] }>();
  private readonly readyOperations: OpEnvelope[] = [];
  private draining = false;
  private visibleLength = 0;
  private changed = 0;
  private cachedOrder: Run[] | undefined;
  private identityAliases: readonly { readonly source: ItemId; readonly target: ItemId; readonly length: number }[] = [];

  get length(): number { return this.visibleLength; }
  get revision(): number { return this.changed; }
  get runCount(): number { let count = 0; for (const runs of this.actors.values()) count += runs.length; return count; }
  get pendingCount(): number { return this.pending.size; }
  setIdentityAliases(aliases: readonly { readonly source: ItemId; readonly target: ItemId; readonly length: number }[]): void { this.identityAliases = aliases; }
  private resolveIdentity(id: ItemId): ItemId {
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
    const run = runs[lo - 1]; return run && id.seq < run.start.seq + run.text.length ? { run, offset: id.seq - run.start.seq } : undefined;
  }
  has(id: ItemId): boolean { return this.find(id) !== undefined; }
  private register(run: Run): void {
    let runs = this.actors.get(run.start.actor); if (!runs) { runs = []; this.actors.set(run.start.actor, runs); }
    let lo = 0, hi = runs.length;
    while (lo < hi) { const mid = lo + (hi - lo >> 1); if (runs[mid]!.start.seq < run.start.seq) lo = mid + 1; else hi = mid; }
    runs.splice(lo, 0, run);
  }
  private split(run: Run, at: number): Run {
    if (at === 0) return run;
    if (at >= run.text.length) invalid("Run split is outside its item range.");
    const suffix: Run = {
      start: { actor: run.start.actor, seq: run.start.seq + at }, text: run.text.slice(at), parent: run, side: "right",
      rightOrigin: run.rightOrigin, leftOrigin: { actor: run.start.actor, seq: run.start.seq + at - 1 },
      left: [], right: run.right, deletions: new Map(run.deletions), compacted: run.compacted,
    };
    for (const child of suffix.right) child.parent = suffix;
    run.text = run.text.slice(0, at); run.right = [suffix]; this.register(suffix); this.cachedOrder = undefined;
    return suffix;
  }
  private tail(id: ItemId): Run {
    const found = this.find(id); if (!found) invalid("Text item dependency is unavailable.");
    if (found.offset < found.run.text.length - 1) this.split(found.run, found.offset + 1);
    return found.run;
  }
  private head(id: ItemId): Run {
    const found = this.find(id); if (!found) invalid("Text item dependency is unavailable.");
    return this.split(found.run, found.offset);
  }
  private order(): Run[] {
    if (this.cachedOrder) return this.cachedOrder;
    const result: Run[] = [], stack: { run: Run; own: boolean }[] = [{ run: this.root, own: false }];
    while (stack.length) {
      const { run, own } = stack.pop()!;
      if (own) { if (run !== this.root) result.push(run); continue; }
      for (let i = run.right.length - 1; i >= 0; i--) stack.push({ run: run.right[i]!, own: false });
      stack.push({ run, own: true });
      for (let i = run.left.length - 1; i >= 0; i--) stack.push({ run: run.left[i]!, own: false });
    }
    this.cachedOrder = result; return result;
  }
  /** Existing item order is immutable; no serialization or hash is involved. */
  compare(a: ItemId | null, b: ItemId | null): number {
    if (sameItem(a, b)) return 0;
    if (a === null) return 1; if (b === null) return -1; // null right-origin is the end sentinel.
    const one = this.find(a), two = this.find(b); if (!one || !two) invalid("Text order dependency is unavailable.");
    if (one.run === two.run) return one.offset - two.offset;
    const order = this.order(); return order.indexOf(one.run) - order.indexOf(two.run);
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
          const take = Math.min(remaining, found.run.text.length - found.offset); seq += take; remaining -= take;
        }
      }
      return missing;
    }
    return [];
  }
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
    if (p.kind === "text-insert") this.integrateInsert(op, p);
    else if (p.kind === "text-delete" || p.kind === "text-restore") this.integrateDeletion(op, p);
    return true;
  }
  private integrateInsert(op: OpEnvelope, p: Extract<KernelOpPayload, { kind: "text-insert" }>): void {
    if (!p.text.length || this.has(op.opId)) return;
    const left = p.left === null ? undefined : this.find(p.left), right = p.right === null ? undefined : this.find(p.right);
    const side: Side = right && this.descendant(right, left) ? "left" : "right";
    const parent = side === "left" ? this.head(p.right!) : p.left === null ? this.root : this.tail(p.left);
    if (parent[side] === emptyChildren) parent[side] = [];
    const siblings = parent[side];
    let at = 0;
    while (at < siblings.length) {
      const sibling = siblings[at]!;
      const order = side === "right" ? -this.compare(p.right, sibling.rightOrigin) : 0;
      if (order < 0 || order === 0 && compareItemIds(op.opId, sibling.start) < 0) break;
      at++;
    }
    const run: Run = { start: op.opId, text: p.text, parent, side, rightOrigin: p.right, leftOrigin: p.left, left: [], right: [], deletions: new Map(), compacted: false };
    siblings.splice(at, 0, run); this.register(run); this.visibleLength += p.text.length; this.changed++; this.cachedOrder = undefined;
    this.mergeAround(run);
    // Wake only operations that reference this range, rather than scanning the pending log.
    const wake = new Set<string>();
    for (let i = 0; i < p.text.length; i++) {
      const dependency = itemKey({ actor: op.opId.actor, seq: op.opId.seq + i }), wait = this.waiting.get(dependency);
      if (wait) { for (const waiting of wait) wake.add(waiting); this.waiting.delete(dependency); }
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
        let run = this.split(found.run, found.offset); let take = Math.min(remaining, run.text.length), restored = this.restored.has(key);
        if (p.kind === "text-delete") for (const span of this.restoredRanges.get(key)?.spans ?? []) {
          if (span.start.actor !== run.start.actor) continue;
          if (seq >= span.start.seq && seq < span.start.seq + span.length) { restored = true; take = Math.min(take, span.start.seq + span.length - seq); }
          else if (span.start.seq > seq) take = Math.min(take, span.start.seq - seq);
        }
        if (take < run.text.length) this.split(run, take);
        const wasDeleted = run.deletions.size > 0;
        const present = p.kind === "text-delete" && !restored, changes = run.deletions.has(key) !== present;
        if (changes) {
          if (run.compacted) run.deletions = new Map(run.deletions);
          if (present) run.deletions.set(key, deletion); else run.deletions.delete(key);
          run.compacted = false;
        }
        if (wasDeleted !== (run.deletions.size > 0)) this.visibleLength += wasDeleted ? take : -take;
        seq += take; remaining -= take;
        this.mergeAround(run);
      }
    }
    this.changed++; this.cachedOrder = undefined;
  }
  private mergeAround(run: Run): Run {
    const parent = run.parent;
    if (parent && parent !== this.root && run.side === "right" && parent.right.length === 1 && run.left.length === 0 && parent.deletions.size === run.deletions.size && [...parent.deletions.keys()].every(key => run.deletions.has(key)) && parent.start.actor === run.start.actor && parent.start.seq + parent.text.length === run.start.seq && sameItem(parent.rightOrigin, run.rightOrigin) && parent.compacted === run.compacted) {
      parent.text += run.text; parent.right = run.right;
      for (const child of parent.right) child.parent = parent;
      const runs = this.actors.get(run.start.actor)!; runs.splice(runs.indexOf(run), 1); this.cachedOrder = undefined; return this.mergeAround(parent);
    }
    if (run.right.length === 1) {
      const child = run.right[0]!;
      if (child.start.actor === run.start.actor && child.start.seq === run.start.seq + run.text.length && child.left.length === 0 && sameItem(run.rightOrigin, child.rightOrigin) && run.deletions.size === child.deletions.size && [...run.deletions.keys()].every(key => child.deletions.has(key)) && run.compacted === child.compacted) return this.mergeAround(child);
    }
    return run;
  }
  text(): string { return this.order().filter(run => !run.deletions.size).map(run => run.text).join(""); }
  runs(): readonly KernelTextRun[] { return this.order().map(run => ({ start: { ...run.start }, text: run.text, deleted: run.deletions.size > 0 })); }
  itemAt(index: number): ItemId {
    if (!Number.isSafeInteger(index) || index < 0 || index >= this.visibleLength) invalid("UTF-16 item index is outside the text.");
    for (const run of this.order()) if (!run.deletions.size) { if (index < run.text.length) return { actor: run.start.actor, seq: run.start.seq + index }; index -= run.text.length; }
    return invalid("UTF-16 item index is outside the text.");
  }
  insertPayload(index: number, text: string): Extract<KernelOpPayload, { kind: "text-insert" }> {
    if (!Number.isSafeInteger(index) || index < 0 || index > this.visibleLength || !text.length) invalid("Insertion requires a nonempty string and a valid UTF-16 index.");
    const left = index ? this.itemAt(index - 1) : null;
    // The immediate physical successor includes tombstones, as specified by Fugue.
    let right: ItemId | null = null;
    const order = this.order();
    if (left === null) right = order[0]?.start ?? null;
    else {
      const located = this.find(left)!;
      if (located.offset + 1 < located.run.text.length) right = { actor: left.actor, seq: left.seq + 1 };
      else right = order[order.indexOf(located.run) + 1]?.start ?? null;
    }
    return { kind: "text-insert", left, right, text };
  }
  deletePayload(from: number, to: number): Extract<KernelOpPayload, { kind: "text-delete" }> {
    if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to <= from || to > this.visibleLength) invalid("Deletion requires a nonempty UTF-16 range.");
    const spans: ItemSpan[] = []; let offset = 0;
    for (const run of this.order()) {
      if (run.deletions.size) continue;
      const start = Math.max(0, from - offset), end = Math.min(run.text.length, to - offset);
      if (start < end) spans.push({ start: { actor: run.start.actor, seq: run.start.seq + start }, length: end - start });
      offset += run.text.length; if (offset >= to) break;
    }
    return { kind: "text-delete", spans };
  }
  /** Full order positions retain deleted identities, so partial deletion never guesses a new quote. */
  positions(start: ItemId, end: ItemId): { from: number; to: number; live: number } | undefined {
    start = this.resolveIdentity(start); end = this.resolveIdentity(end);
    if (!this.has(start) || !this.has(end) || this.compare(start, end) > 0) return undefined;
    let offset = 0, from = -1, to = -1, live = 0, inside = false;
    for (const run of this.order()) {
      const startAt = start.actor === run.start.actor && start.seq >= run.start.seq && start.seq < run.start.seq + run.text.length ? start.seq - run.start.seq : -1;
      const endAt = end.actor === run.start.actor && end.seq >= run.start.seq && end.seq < run.start.seq + run.text.length ? end.seq - run.start.seq : -1;
      if (startAt >= 0) { inside = true; from = offset + (run.deletions.size ? 0 : startAt); }
      if (inside && !run.deletions.size) { const a = startAt >= 0 ? startAt : 0, b = endAt >= 0 ? endAt + 1 : run.text.length; live += b - a; }
      if (endAt >= 0) { to = offset + (run.deletions.size ? 0 : endAt + 1); break; }
      if (!run.deletions.size) offset += run.text.length;
    }
    return from >= 0 && to >= 0 ? { from, to, live } : undefined;
  }
  originOf(id: ItemId): { left: ItemId | null; right: ItemId | null } | undefined {
    id = this.resolveIdentity(id);
    const found = this.find(id); if (!found) return undefined;
    return { left: found.offset ? { actor: id.actor, seq: id.seq - 1 } : found.run.leftOrigin, right: found.run.rightOrigin };
  }
  visibleItems(): readonly { readonly start: ItemId; readonly length: number; readonly from: number }[] {
    const result: { start: ItemId; length: number; from: number }[] = []; let from = 0;
    for (const run of this.order()) if (!run.deletions.size) { result.push({ start: run.start, length: run.text.length, from }); from += run.text.length; }
    return result;
  }
  isSpanVisible(span: ItemSpan): boolean {
    let seq = span.start.seq, remaining = span.length;
    while (remaining) {
      const original = { actor: span.start.actor, seq }, resolved = this.resolveIdentity(original), found = this.find(original);
      const alias = this.identityAliases.find(item => item.source.actor === original.actor && original.seq >= item.source.seq && original.seq < item.source.seq + item.length);
      const nextAlias = this.identityAliases.filter(item => item.source.actor === original.actor && item.source.seq > seq).reduce((minimum, item) => Math.min(minimum, item.source.seq), seq + remaining);
      const length = alias ? Math.min(remaining, alias.source.seq + alias.length - seq) : Math.min(remaining, nextAlias - seq);
      if (found) {
        const order = this.order(), start = order.indexOf(found.run);
        for (let at = start; at < order.length; at++) { const run = order[at]!; if (run.start.actor === resolved.actor && run.start.seq < resolved.seq + length && resolved.seq < run.start.seq + run.text.length && !run.deletions.size) return true; }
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
        const run = this.split(found.run, found.offset), take = Math.min(remaining, run.text.length); if (take < run.text.length) this.split(run, take);
        const wasDeleted = run.deletions.size > 0; if (run.compacted) { run.deletions = new Map(run.deletions); run.compacted = false; }
        if (present) run.deletions.set(key, deletion); else run.deletions.delete(key);
        if (wasDeleted !== (run.deletions.size > 0)) this.visibleLength += wasDeleted ? take : -take;
        seq += take; remaining -= take;
      }
    }
    this.changed++;
  }
  checkpoint(): FugueCheckpoint {
    return { runs: this.order().map(run => ({ start: run.start, text: run.text, parent: run.parent === this.root || !run.parent ? null : run.side === "left" ? run.parent.start : endId(run.parent), side: run.side, rightOrigin: run.rightOrigin, leftOrigin: run.leftOrigin, deletions: [...run.deletions.values()].sort(compareItemIds), ...(run.compacted ? { compacted: true } : {}) })), restoredDeletions: [...this.restored.values()].sort(compareItemIds), restoredRanges: [...this.restoredRanges.values()].sort((a, b) => compareItemIds(a.deletion, b.deletion)).map(range => ({ deletion: range.deletion, spans: [...range.spans].sort((a, b) => compareItemIds(a.start, b.start) || a.length - b.length) })) };
  }
  loadCheckpoint(checkpoint: FugueCheckpoint): void {
    if (this.runCount) invalid("Text checkpoint requires an empty block.");
    const candidate = new FugueText(); candidate.installCheckpoint(checkpoint);
    for (const [actor, runs] of candidate.actors) this.actors.set(actor, runs);
    for (const [key, value] of candidate.restored) this.restored.set(key, value);
    for (const [key, value] of candidate.restoredRanges) this.restoredRanges.set(key, value);
    this.root.left = candidate.root.left; this.root.right = candidate.root.right;
    for (const child of [...this.root.left, ...this.root.right]) child.parent = this.root;
    this.visibleLength = candidate.visibleLength; this.cachedOrder = candidate.cachedOrder; this.changed++;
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
      const run: Run = { start: source.start, text: source.text, parent: null, side: source.side, rightOrigin: source.rightOrigin, leftOrigin: source.leftOrigin, left: [], right: [], deletions: new Map(source.deletions.map(id => [itemKey(id), id])), compacted: source.compacted ?? false };
      if (!run.text.length || run.text.length - 1 > Number.MAX_SAFE_INTEGER - run.start.seq || this.has(run.start)) invalid("Invalid text checkpoint run.");
      this.register(run); pending.push({ source, run }); if (!run.deletions.size) this.visibleLength += run.text.length;
    }
    for (const { source, run } of pending) {
      const located = source.parent === null ? undefined : this.find(source.parent);
      const parent = source.parent === null ? this.root : located?.run;
      if (!parent || parent === run) invalid("Invalid text checkpoint parent.");
      if (located && located.offset !== (source.side === "left" ? 0 : parent.text.length - 1)) invalid("Checkpoint parent must be at the encoded run boundary.");
      run.parent = parent; parent[run.side].push(run);
    }
    for (const runs of this.actors.values()) for (let i = 1; i < runs.length; i++) if (runs[i - 1]!.start.seq + runs[i - 1]!.text.length > runs[i]!.start.seq) invalid("Checkpoint item ranges overlap.");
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
      if (!run.deletions.size || run.compacted || (confirmed[run.start.actor] ?? 0) < run.start.seq + run.text.length - 1 || [...run.deletions.values()].some(id => (confirmed[id.actor] ?? 0) < id.seq)) continue;
      let protectedRun = protectedItems.intersects?.(run.start, run.text.length) ?? false;
      if (!protectedItems.intersects) for (let offset = 0; offset < run.text.length && !protectedRun; offset++) protectedRun = protectedItems.has(itemKey({ actor: run.start.actor, seq: run.start.seq + offset }));
      if (!protectedRun) {
        // Retire per-record empty child arrays and identical deletion maps. Exact
        // identity/text remain as the minimum skeleton for offline origins and undo.
        if (!run.left.length) run.left = emptyChildren;
        if (!run.right.length) run.right = emptyChildren;
        const deletionKey = [...run.deletions.keys()].sort().join("|");
        const shared = sharedDeletions.get(deletionKey);
        if (shared) run.deletions = shared; else sharedDeletions.set(deletionKey, run.deletions);
        run.compacted = true; tombstones++;
      }
    }
    for (const run of [...this.order()].reverse()) if (this.find(run.start)?.run === run) this.mergeAround(run);
    return { before, after: this.runCount, tombstones };
  }
}
