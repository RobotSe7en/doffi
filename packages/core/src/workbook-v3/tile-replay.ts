import type { OpEnvelope } from "../kernel/types.js";
import { parseFormula } from "../workbook/formula.js";
import { unpackWorkbookCellOperation } from "./cell-operations.js";
import type { WorkbookV3CellOperationValue } from "./cell-operations.js";
import { decodeTileFrame, decodeWorkbookTile } from "./codec.js";
import { tileOffset } from "./tile.js";
import { checkWorkbookCell, checkWorkbookCoordinate, workbookTileId } from "./types.js";

export function winsCell(op: OpEnvelope, prior: { clock: number; actor: string; seq: number }): boolean {
  if (op.clock !== prior.clock) return op.clock > prior.clock;
  if (op.opId.actor !== prior.actor) return op.opId.actor > prior.actor;
  return op.opId.seq > prior.seq;
}

/** A raw tile must satisfy the current pools. Only replay with a catalog and
 * a proven same-cell successor can retire a stamped historical style. */
export function prepareWorkbookTileReplay(snapshot: Uint8Array, chunkId: string, operations: readonly OpEnvelope[],
  pools: { strings: number; styles: number; hasCatalog: boolean }) {
  let offsets: Set<number> | undefined;
  const tile = pools.hasCatalog && operations.length
    ? decodeTileFrame(snapshot, pools, at => (offsets ??= new Set()).add(at))
    : decodeWorkbookTile(snapshot, pools);
  const cells = new Map<OpEnvelope, readonly WorkbookV3CellOperationValue[]>();
  let retired = !!offsets;
  let closed: Map<string, Set<string>> | undefined;
  for (const op of operations) {
    if (op.chunkId !== chunkId) throw new Error("Tile delta identity mismatch.");
    if (op.payload.kind !== "map-set" || (op.payload.key !== "cell" && op.payload.key !== "cells")) continue;
    const writes = unpackWorkbookCellOperation(op);
    for (const value of writes) {
      if (!value || typeof value.sheetId !== "string" || Object.keys(value).sort().join() !== "cell,column,row,sheetId"
        || workbookTileId(value.sheetId, tile.tileRow, tile.tileCol) !== chunkId
        || value.row >>> 8 !== tile.tileRow || value.column >>> 5 !== tile.tileCol) throw new Error("Invalid persisted cell coordinate.");
      checkWorkbookCoordinate(value.row, value.column);
      if (op.payload.key === "cell") checkWorkbookCell(value.cell);
      if (value.cell.formula) parseFormula(value.cell.formula, value);
      if ((value.cell.styleId ?? 0) < pools.styles) continue;
      if (!pools.hasCatalog) throw new Error("Unknown style ID.");
      if (op.branchId !== "main") {
        const hunk = op.opId.actor + ":" + op.opId.seq;
        if (!closed) {
          closed = new Map();
          for (const { payload } of operations) if (payload.kind === "suggestion-status") {
            let ids = closed.get(payload.branchId);
            if (!ids) closed.set(payload.branchId, ids = new Set());
            for (const id of payload.hunkIds) ids.add(id);
          }
        }
        if (!closed.get(op.branchId)?.has(hunk)) throw new Error("Unknown style ID.");
      } else retired = true;
    }
    cells.set(op, writes);
  }
  if (retired) {
    const winners = new Map(tile.clocks), invalid = new Set(offsets);
    for (const [op, writes] of cells) if (op.branchId === "main") {
      for (const { row, column, cell } of writes) {
        const at = tileOffset(row, column), old = winners.get(at);
        if (old && !winsCell(op, old)) continue;
        winners.set(at, { clock: op.clock, ...op.opId });
        if ((cell.styleId ?? 0) >= pools.styles) invalid.add(at);
        else invalid.delete(at);
      }
    }
    if (invalid.size) throw new Error("Unknown style ID.");
    if (offsets) for (const at of offsets) tile.styleIds[at] = 0;
  }
  return { tile, cells, retired };
}
