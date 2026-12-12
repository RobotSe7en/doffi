import type { DocumentKernelState } from "./document-kernel.js";
import type { FugueText } from "./fugue-text.js";
import type { KernelLwwMap } from "./lww-map.js";
import type { KernelMovableTree } from "./movable-tree.js";
import type { KernelPeritext } from "./peritext.js";
import { z } from "zod";
import { ChunkIdSchema, SuggestionBranchIdSchema } from "../chunk-package/schema.js";
import { DocumentError } from "../errors.js";
import type { BranchId, ChunkProjectionSnapshot, ItemId, KernelMarkProjection, KernelTextRun, KernelValue, SemanticTarget } from "./types.js";

const id = z.string().min(1).max(1024), coordinate = z.number().int().nonnegative();
export const semanticSelection = z.strictObject({
  branchId: z.union([z.literal("main"), SuggestionBranchIdSchema]).optional(),
  targets: z.array(z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.enum(["paragraph", "object"]), chunkId: ChunkIdSchema, nodeId: id }),
    z.strictObject({ kind: z.literal("definition"), chunkId: ChunkIdSchema, definition: z.enum(["style", "name", "table", "rule", "master"]), id, sheetId: id.optional() }),
    z.strictObject({ kind: z.literal("cells"), chunkId: ChunkIdSchema, sheetId: id, row: coordinate, column: coordinate,
      rows: coordinate.positive(), columns: coordinate.positive() }),
  ])).min(1).max(256),
});
function limit(): never { throw new DocumentError("ResourceLimitExceeded", "Semantic targets exceed the selection budget."); }

/** Restrict the result to selected subtrees and the referenced text intervals.
 * A target is addressed by its owner, never by searching other loaded chunks. */
export function selectSemanticTargets(kernel: DocumentKernelState, targets: readonly SemanticTarget[], branch?: BranchId): ChunkProjectionSnapshot[] {
  const groups = new Map<string, SemanticTarget[]>();
  let budget = 25_000;
  for (const target of targets) {
    if (target.kind === "cells" && (target.row + target.rows > 1048576 || target.column + target.columns > 16384 ||
      (budget -= target.rows * target.columns) < 0)) limit();
    let group = groups.get(target.chunkId);
    if (!group) groups.set(target.chunkId, group = []);
    group.push(target);
  }
  const remaining = { nodes: budget, text: 1_000_000 };
  return Array.from(groups, ([chunkId, group]) => kernel.projectChunk(chunkId, branch, { group, remaining }));
}

export interface SemanticSelection {
  group: readonly SemanticTarget[];
  remaining: { nodes: number; text: number };
}

export function projectSelection(chunkId: string, { group, remaining }: SemanticSelection, tree: KernelMovableTree,
  map: KernelLwwMap, text: FugueText, formatting: KernelPeritext): ChunkProjectionSnapshot {
  const live = group.some(t => "nodeId" in t) ? tree.project().filter(n => !n.deleted) : [];
  const children = new Map<string, string[]>();
  for (const node of live) if (node.parentId) {
    let list = children.get(node.parentId);
    if (!list) children.set(node.parentId, list = []);
    list.push(node.nodeId);
  }
  const selected = new Set<string>(), properties: Record<string, Record<string, KernelValue>> = Object.create(null);
  const intervals: { from: number; to: number }[] = [];
  for (const target of group) {
    if (target.kind === "cells") {
      for (let r = target.row; r < target.row + target.rows; r++) for (let c = target.column; c < target.column + target.columns; c++) {
        const key = r + "." + c, p = map.get(key, "cell")?.payload;
        if (p?.kind === "map-set" && p.value && (p.value as { sheetId?: string }).sheetId === target.sheetId)
          properties[key] = { cell: p.value };
      }
      continue;
    }
    if (target.kind === "definition") {
      const keys = ["record:" + target.definition + ":" + target.id, "record:" + fields[target.definition] + ":" + target.id];
      for (const name of keys) for (const owner of map.recordOwners(name)) {
        const p = map.get(owner, name)?.payload;
        if (p?.kind === "map-set") (properties[owner] ??= Object.create(null))[name] = p.value;
      }
      const p = map.get(target.id, target.definition)?.payload;
      if (p?.kind === "map-set") (properties[target.id] ??= Object.create(null))[target.definition] = p.value;
      continue;
    }
    if (!live.some(n => n.nodeId === target.nodeId) && !map.has(target.nodeId))
      throw new DocumentError("InvalidOperation", "Unknown semantic node.");
    const pending = [target.nodeId];
    while (pending.length) {
      const id = pending.pop()!;
      if (selected.has(id)) continue;
      if (--remaining.nodes < 0) limit();
      selected.add(id);
      for (const child of children.get(id) ?? []) pending.push(child);
      const values = map.projectNode(id);
      properties[id] = { ...properties[id], ...values };
      const range = values.textRange as unknown as { start: ItemId; end: ItemId } | undefined;
      const start = range?.start ?? values.textStart as unknown as ItemId, end = range?.end ?? values.textEnd as unknown as ItemId;
      if (!start || !end) continue;
      const position = text.positions(start, end);
      if (position && position.live > 2) intervals.push({ from: position.from + 1, to: position.to - 1 });
    }
  }
  const runs: KernelTextRun[] = [], marks: KernelMarkProjection[] = [];
  const projected = intervals.length ? formatting.project(text) : [];
  let offset = 0, last = 0;
  for (const interval of intervals.sort((a, b) => a.from - b.from)) {
    const from = Math.max(last, interval.from), to = interval.to;
    if (to <= from) continue;
    if ((remaining.text -= to - from) < 0) limit();
    for (const run of text.visibleRuns(from, to)) runs.push(run);
    for (const mark of projected) if (mark.from < to && mark.to > from)
      marks.push({ ...mark, from: offset + Math.max(mark.from, from) - from, to: offset + Math.min(to, mark.to) - from });
    offset += to - from;
    last = to;
  }
  return { chunkId, nodes: live.filter(n => selected.has(n.nodeId)), properties, text: runs.map(r => r.text).join(""), runs, marks, suggestions: [] };
}
const fields = { style: "styleDefinitions", name: "definedNames", table: "tables", rule: "conditionalRules", master: "masters" };
