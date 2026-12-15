import type { CheckpointId, CheckpointSpan, CheckpointStamp, ItemId, ItemSpan, KernelChunkStateCheckpoint, KernelTextCheckpointV3 } from "./types.js";
import type { FugueCheckpoint } from "./fugue-text.js";

export interface Stamp { readonly opId: ItemId; readonly clock: number }
export const expansions = ["none", "before", "after", "both"] as const;
export function readStamp(actors: readonly string[], actor: number, seq: number, clock: number): Stamp {
  return { opId: { actor: actors[actor]!, seq }, clock };
}
export function readSpan(actors: readonly string[], [actor, seq, length]: CheckpointSpan): ItemSpan {
  return { start: { actor: actors[actor]!, seq }, length };
}
export function readText({ actors, text }: KernelChunkStateCheckpoint): FugueCheckpoint {
  const id = ([actor, seq]: CheckpointId): ItemId => ({ actor: actors[actor]!, seq });
  return {
    runs: text!.runs.map(run => ({ ...run, start: id(run.start), parent: run.parent && id(run.parent),
      leftOrigin: run.leftOrigin && id(run.leftOrigin), rightOrigin: run.rightOrigin && id(run.rightOrigin), deletions: run.deletions.map(id) })),
    restoredDeletions: text!.restoredDeletions.map(id),
    restoredRanges: (text!.restoredRanges ?? []).map(r => ({ deletion: id(r.deletion), spans: r.spans.map(s => readSpan(actors, s)) })),
  };
}
/** Populate from sorted receipt intervals first, then deterministic traversal of any external references. */
export class CheckpointWriter {
  readonly actors: string[] = [];
  private readonly indices = new Map<string, number>();
  actor(actor: string): number {
    let index = this.indices.get(actor);
    if (index === undefined) { index = this.actors.length; this.indices.set(actor, index); this.actors.push(actor); }
    return index;
  }
  id = (id: ItemId): CheckpointId => [this.actor(id.actor), id.seq];
  span = (s: ItemSpan): CheckpointSpan => [this.actor(s.start.actor), s.start.seq, s.length];
  stamp(op: Stamp): CheckpointStamp { return [this.actor(op.opId.actor), op.opId.seq, op.clock]; }
  text(source: FugueCheckpoint): KernelTextCheckpointV3 {
    return {
      runs: source.runs.map(run => ({ ...run, start: this.id(run.start), parent: run.parent && this.id(run.parent),
        leftOrigin: run.leftOrigin && this.id(run.leftOrigin), rightOrigin: run.rightOrigin && this.id(run.rightOrigin), deletions: run.deletions.map(this.id) })),
      restoredDeletions: source.restoredDeletions.map(this.id),
      ...(source.restoredRanges?.length ? { restoredRanges: source.restoredRanges.map(r => ({ deletion: this.id(r.deletion), spans: r.spans.map(this.span) })) } : {}),
    };
  }
}
