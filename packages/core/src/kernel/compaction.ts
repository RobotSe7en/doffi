import type { ItemId, ItemRangeAnchor, ItemSpan, OpEnvelope } from "./types.js";
import { itemKey } from "./fugue-text.js";

/** References from pending suggestions and live annotations pin their exact items. */
export class ProtectedKernelItems extends Set<string> {
  private readonly ranges = new Map<string, ItemSpan[]>();
  addSpan(span: ItemSpan): void { let spans = this.ranges.get(span.start.actor); if (!spans) { spans = []; this.ranges.set(span.start.actor, spans); } spans.push(span); }
  intersects(start: ItemId, length: number): boolean { return (this.ranges.get(start.actor) ?? []).some(span => start.seq < span.start.seq + span.length && span.start.seq < start.seq + length); }
}
export function protectedKernelItems(anchors: readonly ItemRangeAnchor[], operations: readonly OpEnvelope[]): ProtectedKernelItems {
  const result = new ProtectedKernelItems();
  const add = (id: ItemId): void => { result.add(itemKey(id)); result.addSpan({ start: id, length: 1 }); };
  for (const anchor of anchors) {
    add(anchor.start); add(anchor.end);
    for (const span of anchor.originalSpans ?? []) result.addSpan(span);
  }
  for (const op of operations) {
    const p = op.payload;
    if (p.kind === "text-insert") { if (op.actorKind === "agent" && op.agentRunId) result.addSpan({ start: op.opId, length: p.text.length }); if (p.left) add(p.left); if (p.right) add(p.right); }
    else if (p.kind === "text-delete" || p.kind === "text-restore") for (const span of p.spans) result.addSpan(span);
    else if (p.kind === "mark") { add(p.start); add(p.end); }
  }
  return result;
}
