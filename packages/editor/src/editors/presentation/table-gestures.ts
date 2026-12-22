import { DocumentError } from "@doffi/core";
import type { PresentationAtomicEdit, PresentationKernelSession, SlideChunkView } from "@doffi/core";
import { presentationV3TableCells } from "./state.js";
import type { PresentationV3TableCellRef as Cell } from "./state.js";

export interface TableBoundary {
  readonly axis: "row" | "column";
  readonly index: number;
  readonly size: number;
}

/** A common divider can be hit from either adjacent cell. The top and left
 * outside edges remain available for moving the entire table. */
export function tableBoundary(
  cell: HTMLTableCellElement, point: PointerEvent, ref: Cell, scale: number,
): TableBoundary | "move" | undefined {
  const rect = cell.getBoundingClientRect();
  const dx = point.clientX - rect.left, dy = point.clientY - rect.top;
  const threshold = 4;
  if (dx < threshold && !ref.column || dy < threshold && !ref.row) return "move";
  if (dx < threshold || rect.width - dx < threshold) {
    const left = dx < threshold;
    return { axis: "column", index: left ? ref.column - 1 : ref.column + ref.colSpan - 1,
      size: 0 };
  }
  if (dy < threshold || rect.height - dy < threshold) {
    const top = dy < threshold;
    const index = top ? ref.row - 1 : ref.row + ref.rowSpan - 1;
    const row = cell.closest("table")?.rows[index];
    if (row) return { axis: "row", index,
      size: row.getBoundingClientRect().height / scale * .75 };
  }
  return undefined;
}

export function gridCursor(cell: HTMLTableCellElement, point: PointerEvent): void {
  const rect = cell.getBoundingClientRect();
  cell.style.cursor = Math.min(rect.right - point.clientX, point.clientX - rect.left) < 4 ? "col-resize"
    : Math.min(rect.bottom - point.clientY, point.clientY - rect.top) < 4 ? "row-resize" : "";
}

export function resizeTable(
  session: PresentationKernelSession, view: SlideChunkView, cell: Cell, edge: TableBoundary, delta: number,
): Promise<void> {
  const target = { chunkId: view.chunkId, nodeId: cell.tableNodeId };
  const table = view.objects.find(object => object.nodeId === cell.tableNodeId);
  if (table?.kind !== "table" || session.getSlide(view.chunkId) !== view)
    throw new DocumentError("RevisionConflict", "Table changed during resize.");
  const { index } = edge;
  if (edge.axis === "row")
    return session.setTableCellProperties(target, index, cell.column, { height: Math.max(1, edge.size + delta) });
  const widths = [...table.grid];
  const current = widths[index]!, next = widths[index + 1];
  if (next === undefined)
    return session.setTableCellProperties(target, cell.row, index, { width: Math.max(1, current + delta) });
  const change = Math.max(1 - current, Math.min(next - 1, delta));
  widths[index] = current + change;
  widths[index + 1] = next - change;
  return session.setTableColumnWidths(target, widths);
}

/** Store IDs rather than DOM indexes. A merged cell occurs only once. */
export function selectedCells(view: SlideChunkView, anchor: Cell, endId: string | undefined): readonly Cell[] {
  if (!endId || anchor.cellNodeId === endId) return [anchor];
  const cells = presentationV3TableCells(view, anchor.tableNodeId);
  const end = cells.find(ref => ref.cellNodeId === endId);
  if (!end) return [anchor];
  const left = Math.min(anchor.column, end.column), top = Math.min(anchor.row, end.row);
  const right = Math.max(anchor.column + anchor.colSpan, end.column + end.colSpan);
  const bottom = Math.max(anchor.row + anchor.rowSpan, end.row + end.rowSpan);
  return cells.filter(ref => ref.column < right && ref.column + ref.colSpan > left &&
    ref.row < bottom && ref.row + ref.rowSpan > top);
}

export function copyCells(view: SlideChunkView, cells: readonly Cell[]): string {
  const rows = new Map<number, string[]>();
  const first = cells.reduce((left, c) => Math.min(left, c.column), Infinity);
  for (const cell of cells) {
    const row = rows.get(cell.row) ?? [];
    row[cell.column - first] = (view.nodes.get(cell.cellNodeId)?.text ?? "").replace(/[\r\n\t]/g, " ");
    rows.set(cell.row, row);
  }
  return [...rows.values()].map(row => row.join("\t")).join("\n");
}

/** One paste is one transaction. A rectangular paste must fit the actual
 * table grid. No truncation, or double writes to covered merged cells. */
export function cellEdits(view: SlideChunkView, cells: readonly Cell[], text: string): PresentationAtomicEdit[] {
  const edits: PresentationAtomicEdit[] = [];
  const replace = (cell: Cell, value: string) => {
    const before = view.nodes.get(cell.cellNodeId)?.text ?? "";
    if (before !== value) edits.push({ kind: "replaceText", target: { chunkId: view.chunkId, nodeId: cell.cellNodeId },
      from: 0, to: before.length, text: value });
  };
  if (text.length > 1_000_000) throw new DocumentError("ResourceLimitExceeded", "Table paste is too large.");
  const value = text.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  if (!/[\n\t]/.test(value)) {
    if (cells.length * value.length > 1_000_000) throw new DocumentError("ResourceLimitExceeded", "Table paste is too large.");
    for (const cell of cells) replace(cell, value);
  } else {
    const grid = new Map(presentationV3TableCells(view, cells[0]!.tableNodeId).map(c => [c.row + ":" + c.column, c]));
    const left = cells.reduce((column, c) => Math.min(column, c.column), Infinity), top = cells[0]!.row;
    for (const [y, row] of value.split("\n").entries()) {
      for (const [x, item] of row.split("\t").entries()) {
        const target = grid.get((top + y) + ":" + (left + x));
        if (!target) throw new DocumentError("InvalidOperation", "粘贴区域超出表格或与合并单元格冲突。");
        replace(target, item);
      }
    }
  }
  return edits;
}
