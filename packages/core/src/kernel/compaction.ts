import type { ItemId, ItemRangeAnchor, ItemSpan, KernelCompactionOptions, OpEnvelope } from "./types.js";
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

export function compactionProtection(chunkId: string, operations: readonly OpEnvelope[], pending: readonly OpEnvelope[], options: KernelCompactionOptions) {
  const protectedIds = new Set<string>(), agentNodes = new Set<string>();
  const references = [...pending];
  for (const op of pending) {
    if (op.condition?.previous) protectedIds.add(itemKey(op.condition.previous));
    for (const id of op.condition?.marks ?? []) protectedIds.add(itemKey(id));
  }
  for (const op of operations) {
    const p = op.payload;
    if (p.kind === "suggestion-status") for (const accepted of p.acceptedOps ?? []) protectedIds.add(itemKey(accepted.opId));
    if (op.actorKind === "agent" && op.branchId === "main" && p.kind === "tree-create") agentNodes.add(p.nodeId);
    if (op.actorKind === "agent" || p.kind === "suggestion-status" || p.kind === "text-restore") protectedIds.add(itemKey(op.opId));
  }
  for (const op of operations) {
    const p = op.payload;
    if (op.actorKind === "human" && ("nodeId" in p && agentNodes.has(p.nodeId) || "parentId" in p && p.parentId && agentNodes.has(p.parentId)))
      protectedIds.add(itemKey(op.opId));
    if (protectedIds.has(itemKey(op.opId))) references.push(op);
  }
  const items = protectedKernelItems(options.activeAnchors?.filter(a => a.chunkId === chunkId) ?? [], references);
  for (const span of options.protectedSpans ?? []) items.addSpan(span);
  for (const op of pending) for (const span of op.condition?.spans ?? []) items.addSpan(span);
  return { protectedIds, items };
}
