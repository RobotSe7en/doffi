import type { KernelMarkProjection, OpEnvelope } from "./types.js";
import { compareOperations, FugueText, itemKey } from "./fugue-text.js";

/** Item-bound marks resolve per property and per interval using timestamp order. */
export class KernelPeritext {
  private readonly operations = new Map<string, OpEnvelope>();
  apply(op: OpEnvelope): void { if (op.payload.kind === "mark") this.operations.set(itemKey(op.opId), op); }
  segments(text: FugueText): readonly { readonly from: number; readonly to: number; readonly operation: OpEnvelope }[] {
    const ordered = [...this.operations.values()].sort(compareOperations), result: { from: number; to: number; operation: OpEnvelope }[] = [];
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
        while (from > 0) {
          const candidate = text.itemAt(from - 1), origin = text.originOf(candidate);
          if (known(candidate) || !origin?.right || !boundary.has(itemKey(origin.right))) break;
          boundary.add(itemKey(candidate)); from--;
        }
      }
      if (after) {
        const boundary = new Set([itemKey(p.end)]);
        while (to < text.length) {
          const candidate = text.itemAt(to), origin = text.originOf(candidate);
          if (known(candidate) || !origin?.left || !boundary.has(itemKey(origin.left))) break;
          boundary.add(itemKey(candidate)); to++;
        }
      }
      let marks = byKey.get(p.key); if (!marks) { marks = []; byKey.set(p.key, marks); } marks.push({ op, from, to });
    }
    for (const key of [...byKey.keys()].sort()) {
      const marks = byKey.get(key)!, boundaries = [...new Set(marks.flatMap(mark => [mark.from, mark.to]))].sort((a, b) => a - b);
      for (let i = 0; i + 1 < boundaries.length; i++) {
        const from = boundaries[i]!, to = boundaries[i + 1]!;
        let winner: OpEnvelope | undefined;
        for (const mark of marks) if (mark.from <= from && mark.to >= to && (!winner || compareOperations(winner, mark.op) < 0)) winner = mark.op;
        if (!winner || winner.payload.kind !== "mark") continue;
        const last = result[result.length - 1];
        if (last && last.operation === winner && last.to === from) last.to = to;
        else result.push({ from, to, operation: winner });
      }
    }
    return result;
  }
  project(text: FugueText): readonly KernelMarkProjection[] {
    const result: KernelMarkProjection[] = [];
    for (const segment of this.segments(text)) {
      const p = segment.operation.payload; if (p.kind !== "mark" || p.value === null) continue;
      const last = result[result.length - 1];
      if (last && last.key === p.key && last.to === segment.from && last.value === p.value) result[result.length - 1] = { ...last, to: segment.to };
      else result.push({ from: segment.from, to: segment.to, key: p.key, value: p.value });
    }
    return result;
  }
}
