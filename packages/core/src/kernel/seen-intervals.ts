import type { ItemId, ItemSpan, VersionVector } from "./types.js";

export class SeenIntervals {
  private readonly actors = new Map<string, [number, number][]>();
  contains(id: ItemId, length = 1): boolean {
    const ranges = this.actors.get(id.actor); if (!ranges) return false;
    let lo = 0, hi = ranges.length;
    while (lo < hi) { const mid = lo + (hi - lo >> 1); if (ranges[mid]![0] <= id.seq) lo = mid + 1; else hi = mid; }
    return lo > 0 && ranges[lo - 1]![1] >= id.seq + length - 1;
  }
  overlaps(id: ItemId, length: number): boolean {
    const ranges = this.actors.get(id.actor);
    if (!ranges) return false;
    let lo = 0, hi = ranges.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (ranges[mid]![1] < id.seq) lo = mid + 1; else hi = mid;
    }
    return lo < ranges.length && ranges[lo]![0] - id.seq < length;
  }
  add(id: ItemId, length: number): void {
    let ranges = this.actors.get(id.actor); if (!ranges) { ranges = []; this.actors.set(id.actor, ranges); }
    let from = id.seq, to = from + length - 1, at = 0, hi = ranges.length;
    while (at < hi) { const mid = at + (hi - at >> 1); if (ranges[mid]![1] < from - 1) at = mid + 1; else hi = mid; }
    const start = at;
    while (at < ranges.length && ranges[at]![0] <= to + 1) { from = Math.min(from, ranges[at]![0]); to = Math.max(to, ranges[at]![1]); at++; }
    if (at === start) ranges.splice(start, 0, [from, to]);
    else {
      ranges[start]![0] = from; ranges[start]![1] = to;
      if (at > start + 1) ranges.splice(start + 1, at - start - 1);
    }
  }
  get spanCount(): number { let count = 0; for (const ranges of this.actors.values()) count += ranges.length; return count; }
  spans(): readonly ItemSpan[] { return [...this.actors.keys()].sort().flatMap(actor => this.actors.get(actor)!.map(([from, to]) => ({ start: { actor, seq: from }, length: to - from + 1 }))); }
  vector(): VersionVector { const result: Record<string, number> = Object.create(null) as Record<string, number>; for (const actor of [...this.actors.keys()].sort()) { const first = this.actors.get(actor)![0]; if (first?.[0] === 1) result[actor] = first[1]; } return result; }
}
