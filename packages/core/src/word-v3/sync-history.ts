import type { OpEnvelope, VersionVector } from "../kernel/types.js";

export const wordVectorSeq = (vector: VersionVector, actor: string): number => Object.prototype.hasOwnProperty.call(vector, actor) ? vector[actor]! : 0;
export const wordOpEnd = (op: OpEnvelope): number => op.opId.seq + (op.payload.kind === "text-insert" ? op.payload.text.length : 1) - 1;
export const wordImportOp = (op: OpEnvelope): boolean => op.actorKind === "system" && op.opId.actor.startsWith("word-import:");
const key = (op: OpEnvelope): string => JSON.stringify([op.opId.actor, op.opId.seq]);
/** Keep only a bounded resend window. Identity intervals retain duplicate/gap
 * information without retaining every historical payload. Older data lives in the store. */
export class WordSyncHistory {
  private readonly recent = new Map<string, OpEnvelope>();
  private readonly imports = new Set<string>();
  private readonly ranges = new Map<string, [number, number][]>();
  seed(vector: VersionVector, importActors: readonly string[] = []): void {
    for (const actor of importActors) this.imports.add(actor);
    for (const [actor, seq] of Object.entries(vector)) if (seq) this.ranges.set(actor, [[1, seq]]);
  }
  contains(op: OpEnvelope): boolean {
    return (this.ranges.get(op.opId.actor) ?? []).some(([from, to]) => from <= op.opId.seq && to >= wordOpEnd(op));
  }
  observe(op: OpEnvelope): void {
    const ranges = this.ranges.get(op.opId.actor) ?? [];
    let from = op.opId.seq, to = wordOpEnd(op), i = ranges.length;
    while (i > 0 && ranges[i - 1]![1] >= from - 1) i--;
    let j = i;
    while (j < ranges.length && ranges[j]![0] <= to + 1) { from = Math.min(from, ranges[j]![0]); to = Math.max(to, ranges[j]![1]); j++; }
    ranges.splice(i, j - i, [from, to]); this.ranges.set(op.opId.actor, ranges);
    if (!wordImportOp(op)) {
      this.recent.set(key(op), op);
      if (this.recent.size > 1024) this.recent.delete(this.recent.keys().next().value!);
    }
  }
  vector(): VersionVector {
    const vector: Record<string, number> = Object.create(null) as Record<string, number>;
    for (const [actor, ranges] of this.ranges) if (ranges[0]?.[0] === 1) vector[actor] = ranges[0][1];
    return vector;
  }
  missing(peer: VersionVector): OpEnvelope[] {
    return [...this.recent.values()].filter(op => wordOpEnd(op) > wordVectorSeq(peer, op.opId.actor));
  }
  needsStore(peer: VersionVector, persisted: VersionVector): boolean {
    const actors = new Set([...Object.keys(persisted), ...this.ranges.keys()]);
    for (const actor of actors) {
      if (this.imports.has(actor)) continue;
      const ranges = this.ranges.get(actor), high = Math.max(wordVectorSeq(persisted, actor), ranges?.[ranges.length - 1]?.[1] ?? 0);
      let cursor = wordVectorSeq(peer, actor);
      if (cursor >= high) continue;
      const recent = [...this.recent.values()].filter(op => op.opId.actor === actor).sort((a, b) => a.opId.seq - b.opId.seq);
      for (const op of recent) { if (op.opId.seq > cursor + 1) break; cursor = Math.max(cursor, wordOpEnd(op)); }
      if (cursor < high) return true;
    }
    return false;
  }
  clear(): void { this.recent.clear(); this.ranges.clear(); this.imports.clear(); }
}
