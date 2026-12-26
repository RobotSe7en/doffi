import type { WorkbookViewport as WorkbookWindow } from "@doffi/core";
import { DocumentError } from "@doffi/core";
import type { WorkbookDisplayCell, WorkbookReadView, WorkbookDisplayMetadata } from "@doffi/core/internal";

export interface WorkbookWindowLimits { readonly maxCells: number; readonly maxCodeUnits: number }
export interface WorkbookWindowSource {
  readonly view: WorkbookReadView;
  readonly snapshot: WorkbookDisplayMetadata;
  read(windows: readonly WorkbookWindow[], limits: WorkbookWindowLimits, signal: AbortSignal): Promise<readonly WorkbookDisplayCell[]>;
}
type WorkbookIdentity = Pick<WorkbookDisplayMetadata, "documentId" | "revision">;
export function checkWindowIdentity(source: WorkbookIdentity, expected: WorkbookIdentity): void {
  if (source.documentId !== expected.documentId || source.revision !== expected.revision) throw new DocumentError("RevisionConflict", "Workbook window data belongs to another document or revision.");
}
export function checkWindowCancellation(signal: AbortSignal): void {
  if (signal.aborted) throw new DocumentError("OperationCancelled", "The workbook window read was cancelled.");
}
export function cellSourceUnits(cell: WorkbookDisplayCell): number {
  return (cell.runs?.reduce((units, run) => units + run.text.length + (run.cssClass?.length ?? 0) + 1, 0) ?? 0)
    + cell.text.length + (cell.value.type === "text" || cell.value.type === "error" ? cell.value.value.length : 0)
    + (cell.formula?.expression.length ?? 0) + (cell.cssClass?.length ?? 0) + (cell.formatId?.length ?? 0) + cell.sheetId.length;
}
export function workbookWindowSource(view: WorkbookReadView, snapshot: WorkbookDisplayMetadata): WorkbookWindowSource {
  return { view, snapshot, async read(windows, limits, signal) {
    checkWindowCancellation(signal);
    const cells: WorkbookDisplayCell[] = []; let units = 0, visited = 0, checkpoint = performance.now(), firstYield = true;
    const total = windows.reduce((sum, window) => sum + window.rows * window.columns, 0);
    if (total > limits.maxCells) throw new DocumentError("ResourceLimitExceeded", "Workbook window exceeds its coordinate budget.");
    for (const window of windows) {
      const columns = Math.min(256, window.columns), rows = Math.floor(256 / columns);
      for (let row = window.row; row < window.row + window.rows; row += rows) for (let column = window.column; column < window.column + window.columns; column += columns) {
        checkWindowCancellation(signal);
        const query = { sheetId: window.sheetId, row, column, rows: Math.min(rows, window.row + window.rows - row), columns: Math.min(columns, window.column + window.columns - column) };
        for (const cell of view.readWindow(query)) {
          units += cellSourceUnits(cell);
          if (units > limits.maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Workbook window content exceeds its source-text budget.");
          cells.push(cell);
        }
        visited += query.rows * query.columns;
        // Yield a task, not only a microtask, so a host/Worker cancellation
        // message can interrupt a large or highly fragmented viewport read.
        if (visited < total && (firstYield || performance.now() - checkpoint >= 8)) { firstYield = false; await new Promise<void>(resolve => setTimeout(resolve, 0)); checkpoint = performance.now(); }
      }
    }
    checkWindowCancellation(signal);
    return cells;
  } };
}
