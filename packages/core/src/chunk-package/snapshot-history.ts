import { DocumentError } from "../errors.js";
import { operationWidth } from "../kernel/fugue-text.js";
import { SeenIntervals } from "../kernel/seen-intervals.js";
import type { KernelChunkSnapshot, KernelChunkStateCheckpoint, OpEnvelope, VersionVector } from "../kernel/types.js";

export function mergeVector(previous: VersionVector = {}, incoming: VersionVector = {}): Record<string, number> {
  const merged: Record<string, number> = Object.assign(Object.create(null), previous);
  for (const [actor, seq] of Object.entries(incoming)) merged[actor] = Math.max(merged[actor] ?? 0, seq);
  return merged;
}
/** A high-water mark is not an acknowledgement. A gap below it still requires recovery. */
export function checkpointVector(base?: KernelChunkStateCheckpoint, previous?: VersionVector): Record<string, number> {
  const high = mergeVector(previous);
  if (base) for (const [i, seq, length] of base.seen) {
    const actor = base.actors[i]!;
    high[actor] = Math.max(high[actor] ?? 0, seq + length - 1);
  }
  return high;
}
export function filterSnapshotTail(snapshot: KernelChunkSnapshot, input: readonly OpEnvelope[]): OpEnvelope[] {
  if (!input.length) return [];
  const seen = new SeenIntervals(), base = snapshot.stateCheckpoint;
  if (base) for (const [i, seq, length] of base.seen) seen.add({ actor: base.actors[i]!, seq }, length);
  for (const op of snapshot.operations) seen.add(op.opId, operationWidth(op));
  return input.filter(op => {
    const length = operationWidth(op);
    if (seen.contains(op.opId, length)) return false;
    if (seen.overlaps(op.opId, length)) throw new DocumentError("InvalidDocument", "Partially covered delta operation.");
    seen.add(op.opId, length);
    return true;
  });
}
