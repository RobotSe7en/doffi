import { expansions, readSpan, readStamp, CheckpointWriter } from "./checkpoint.js";
import type { KernelMarkProjection, OpEnvelope, KernelPeritextMarkTuple, KernelChunkStateCheckpoint, VersionVector } from "./types.js";
import { compareOperations, FugueText, itemKey } from "./fugue-text.js";

/** Item-bound marks resolve per property and per interval using timestamp order. */
export class KernelPeritext {
  private readonly tailOps = new Map<string, OpEnvelope>();
  private baseMarks: readonly KernelPeritextMarkTuple[] = [];
  private actors: readonly string[] = [];
  private chunkId = "";
  private projectedBase: readonly OpEnvelope[] | undefined;
  loadCheckpoint({ actors, marks }: KernelChunkStateCheckpoint, chunkId: string): void {
    this.baseMarks = marks ?? []; this.actors = actors; this.chunkId = chunkId;
    this.projectedBase = undefined;
    this.marksVersion++;
  }
  checkpoint(): readonly KernelPeritextMarkTuple[] { return this.baseMarks; }
  private readMark([i, seq, clock, a, start, b, end, key, value, expand, context]: KernelPeritextMarkTuple): OpEnvelope {
    const { actors, chunkId } = this;
    return { ...readStamp(actors, i, seq, clock), actorKind: "system", branchId: "main", chunkId,
      payload: { kind: "mark", start: { actor: actors[a]!, seq: start }, end: { actor: actors[b]!, seq: end },
        key, value, expand: expansions[expand ?? 0], ...(context ? { context: context.map(s => readSpan(actors, s)) } : {}) } };
  }
  baseMarksByKey(key: string): readonly OpEnvelope[] {
    const result: OpEnvelope[] = [];
    for (let i = 0; i < this.baseMarks.length; i++) {
      const row = this.baseMarks[i]!;
      if (row[7] === key) result.push(this.projectedBase?.[i] ?? this.readMark(row));
    }
    return result;
  }
  compact(text: FugueText, confirmed: VersionVector, protectedIds: ReadonlySet<string>, writer = new CheckpointWriter()): void {
    // Project only the stable set. A pending or reversible winner cannot retire
    // a predecessor that may be needed when that winner is removed.
    const stable = new KernelPeritext();
    for (const row of this.baseMarks) stable.apply(this.readMark(row));
    for (const [id, op] of this.tailOps) {
      if (protectedIds.has(id) || (confirmed[op.opId.actor] ?? 0) < op.opId.seq) continue;
      stable.apply(op); this.tailOps.delete(id);
    }
    const winners = new Set(stable.segments(text).map(s => s.operation));
    const kept: OpEnvelope[] = [];
    for (const op of stable.tailOps.values()) {
      const p = op.payload;
      if (p.kind !== "mark") continue;
      if (p.expand !== "none" || protectedIds.has(itemKey(op.opId)) || winners.has(op) ||
          text.intervalState(p.start, p.end) === "mixed") kept.push(op);
    }
    this.baseMarks = kept.sort(compareOperations).map((op): KernelPeritextMarkTuple => {
      const p = op.payload as Extract<OpEnvelope["payload"], { kind: "mark" }>;
      const row = [...writer.stamp(op), ...writer.id(p.start), ...writer.id(p.end), p.key, p.value] as const;
      const expand = expansions.indexOf(p.expand) as 0 | 1 | 2 | 3;
      return p.context ? [...row, expand, p.context.map(writer.span)] : expand ? [...row, expand] : row;
    });
    this.chunkId = kept[0]?.chunkId ?? this.chunkId;
    this.actors = writer.actors;
    this.projectedBase = undefined;
    this.marksVersion++;
  }
  private marksVersion = 0;
  private readonly cache = new WeakMap<FugueText, { revision: number; version: number; segments: readonly { readonly from: number; readonly to: number; readonly operation: OpEnvelope }[]; projection?: readonly KernelMarkProjection[] }>();
  apply(op: OpEnvelope): void { if (op.payload.kind === "mark" && !this.tailOps.has(itemKey(op.opId))) { this.tailOps.set(itemKey(op.opId), op); this.marksVersion++; } }
  segments(text: FugueText): readonly { readonly from: number; readonly to: number; readonly operation: OpEnvelope }[] {
    const cached = this.cache.get(text); if (cached?.revision === text.revision && cached.version === this.marksVersion) return cached.segments;
    // Keep loaded marks in their wire tuples until the first projection. Reuse
    // the immutable views when a text edit invalidates only the segment sweep.
    const base = this.projectedBase ??= this.baseMarks.map(row => this.readMark(row));
    const ordered = base.length ? this.tailOps.size ? [...base, ...this.tailOps.values()] : base : this.tailOps.values(), result: { from: number; to: number; operation: OpEnvelope }[] = [];
    // Sweep sparse interval boundaries rather than allocating a mark object for every character.
    const byKey = new Map<string, { op: OpEnvelope; from: number; to: number }[]>();
    for (const op of ordered) {
      const p = op.payload; if (p.kind !== "mark") continue;
      const range = text.positions(p.start, p.end); if (!range || !range.live) continue;
      let from = range.from, to = range.to;
      const before = p.expand === "before" || p.expand === "both", after = p.expand === "after" || p.expand === "both";
      // An insertion at an exact outer boundary is identified by its causal origin,
      // including a chain of typing at that boundary; concurrent delivery is irrelevant.
      const known = (item: { actor: string; seq: number }): boolean => p.context?.some(span => span.start.actor === item.actor && item.seq >= span.start.seq && item.seq < span.start.seq + span.length) ?? false;
      if (before) {
        const boundary = new Set([itemKey(p.start)]);
        for (const candidate of text.itemsFrom(from - 1, -1)) {
          if (known(candidate.id) || !candidate.right || !boundary.has(itemKey(candidate.right))) break;
          boundary.add(itemKey(candidate.id)); from--;
        }
      }
      if (after) {
        const boundary = new Set([itemKey(p.end)]);
        for (const candidate of text.itemsFrom(to, 1)) {
          if (known(candidate.id) || !candidate.left || !boundary.has(itemKey(candidate.left))) break;
          boundary.add(itemKey(candidate.id)); to++;
        }
      }
      let marks = byKey.get(p.key); if (!marks) { marks = []; byKey.set(p.key, marks); } marks.push({ op, from, to });
    }
    for (const key of [...byKey.keys()].sort()) {
      const marks = byKey.get(key)!.sort((a, b) => a.from - b.from || compareOperations(a.op, b.op)), boundaries = [...new Set(marks.flatMap(mark => [mark.from, mark.to]))].sort((a, b) => a - b);
      const heap: typeof marks = []; let next = 0;
      const push = (mark: typeof marks[number]): void => { let at = heap.length; heap.push(mark); while (at) { const parent = at - 1 >> 1; if (compareOperations(heap[parent]!.op, mark.op) >= 0) break; heap[at] = heap[parent]!; at = parent; } heap[at] = mark; };
      const pop = (): void => {
        const last = heap.pop(); if (!heap.length || !last) return; let at = 0;
        while (at * 2 + 1 < heap.length) { let child = at * 2 + 1; if (child + 1 < heap.length && compareOperations(heap[child]!.op, heap[child + 1]!.op) < 0) child++; if (compareOperations(last.op, heap[child]!.op) >= 0) break; heap[at] = heap[child]!; at = child; } heap[at] = last;
      };
      for (let i = 0; i + 1 < boundaries.length; i++) {
        const from = boundaries[i]!, to = boundaries[i + 1]!;
        while (next < marks.length && marks[next]!.from <= from) push(marks[next++]!);
        while (heap.length && heap[0]!.to <= from) pop();
        const winner = heap[0]?.op;
        if (!winner || winner.payload.kind !== "mark") continue;
        const last = result[result.length - 1];
        if (last && last.operation === winner && last.to === from) last.to = to;
        else result.push({ from, to, operation: winner });
      }
    }
    this.cache.set(text, { revision: text.revision, version: this.marksVersion, segments: result });
    return result;
  }
  project(text: FugueText): readonly KernelMarkProjection[] {
    const segments = this.segments(text), cached = this.cache.get(text)!; if (cached.projection) return cached.projection;
    const result: KernelMarkProjection[] = [];
    for (const segment of segments) {
      const p = segment.operation.payload; if (p.kind !== "mark" || p.value === null) continue;
      const last = result[result.length - 1];
      if (last && last.key === p.key && last.to === segment.from && last.value === p.value) result[result.length - 1] = { ...last, to: segment.to };
      else result.push({ from: segment.from, to: segment.to, key: p.key, value: p.value });
    }
    cached.projection = result; return result;
  }
}
