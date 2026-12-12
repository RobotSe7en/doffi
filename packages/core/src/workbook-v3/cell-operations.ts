import { DocumentError } from "../errors.js";
import type { OpEnvelope, KernelValue } from "../kernel/types.js";
import { checkWorkbookCell } from "./types.js";
import type { WorkbookV3Cell, WorkbookCellValue } from "./types.js";
type Tuple = readonly [offset: number, value: WorkbookCellValue, styleId: number, formula: string | null, error: boolean];
export interface WorkbookV3CellOperationValue { readonly sheetId: string; readonly row: number; readonly column: number; readonly cell: WorkbookV3Cell }
/** The packed form removes repeated envelopes, never the per-coordinate LWW
 * clock or full-batch safety budgets. Each tuple stays inside one 256×32 tile. */
export function unpackWorkbookCellOperation(op: OpEnvelope): readonly WorkbookV3CellOperationValue[] {
  if (op.payload.kind !== "map-set") return [];
  if (op.payload.key === "cell") return [op.payload.value as unknown as WorkbookV3CellOperationValue];
  if (op.payload.key !== "cells") return [];
  const value = op.payload.value as unknown as { sheetId: string; cells: readonly Tuple[] }, match = /^(.*)\.t(\d+)\.(\d+)$/.exec(op.chunkId);
  if (!value || Object.keys(value).sort().join() !== "cells,sheetId" || typeof value.sheetId !== "string" || !match || match[1] !== value.sheetId || op.payload.nodeId !== "workbook-cells" || op.branchId !== "main" || op.actorKind === "agent" || !Array.isArray(value.cells) || value.cells.length > 8192) throw new DocumentError("InvalidOperation", "Invalid packed workbook cell batch.");
  const seen = new Set<number>();
  return value.cells.map(tuple => {
    if (!Array.isArray(tuple) || tuple.length !== 5 || !Number.isSafeInteger(tuple[0]) || tuple[0] < 0 || tuple[0] >= 8192 || seen.has(tuple[0]) || typeof tuple[4] !== "boolean" || tuple[3] !== null && typeof tuple[3] !== "string") throw new DocumentError("InvalidOperation", "Invalid packed workbook coordinate.");
    seen.add(tuple[0]); const cell: WorkbookV3Cell = { value: tuple[1], styleId: tuple[2], ...(tuple[3] === null ? {} : { formula: tuple[3] }), ...(tuple[4] ? { error: true } : {}) }; checkWorkbookCell(cell);
    return { sheetId: value.sheetId, row: Number(match[2]) * 256 + tuple[0] % 256, column: Number(match[3]) * 32 + Math.floor(tuple[0] / 256), cell };
  });
}
export function packWorkbookCellOperations(ops: readonly OpEnvelope[]): { readonly operations: readonly OpEnvelope[]; readonly replacement: ReadonlyMap<OpEnvelope, OpEnvelope> } {
  const replacement = new Map<OpEnvelope, OpEnvelope>(); if (ops.length <= 1024) return { operations: ops, replacement };
  const groups = new Map<string, OpEnvelope[]>(), others: OpEnvelope[] = [];
  for (const op of ops) { if (op.payload.kind !== "map-set" || op.payload.key !== "cell" || op.branchId !== "main" || op.actorKind === "agent") { others.push(op); continue; } const key = op.chunkId; if (!groups.has(key)) groups.set(key, []); groups.get(key)!.push(op); }
  for (const group of groups.values()) {
    if (group.length < 64) { others.push(...group); continue; }
    const last = group[group.length - 1]!, cells = group.map(op => { const value = (op.payload as Extract<OpEnvelope["payload"], { kind: "map-set" }>).value as unknown as WorkbookV3CellOperationValue; return [value.row % 256 + value.column % 32 * 256, value.cell.value, value.cell.styleId ?? 0, value.cell.formula ?? null, value.cell.error ?? false] as Tuple; }), first = (group[0]!.payload as Extract<OpEnvelope["payload"], { kind: "map-set" }>).value as unknown as WorkbookV3CellOperationValue;
    const packed: OpEnvelope = { ...last, payload: { kind: "map-set", nodeId: "workbook-cells", key: "cells", value: { sheetId: first.sheetId, cells } as unknown as KernelValue } };
    for (const op of group) replacement.set(op, packed); others.push(packed);
  }
  others.sort((a, b) => a.clock - b.clock || a.opId.seq - b.opId.seq);
  // Assign contiguous identities only to envelopes actually sent. Retain
  // logical clocks and redirect the undo stamps of all packed coordinates.
  const assigned = new Map<OpEnvelope, OpEnvelope>();
  for (const [index, op] of others.entries()) {
    const seq = ops[0]!.opId.seq + index;
    if (op.opId.seq === seq) continue;
    const next = { ...op, opId: { actor: op.opId.actor, seq } };
    others[index] = next;
    assigned.set(op, next);
  }
  for (const op of ops) {
    const next = assigned.get(replacement.get(op) ?? op);
    if (next) replacement.set(op, next);
  }
  return { operations: others, replacement };
}
