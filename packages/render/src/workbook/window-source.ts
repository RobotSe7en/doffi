import type { WorkbookViewport as WorkbookWindow } from "@doffi/core";
import { DocumentError } from "@doffi/core";
import type { WorkbookDisplayCell, WorkbookReadView, WorkbookDisplayMetadata } from "@doffi/core/internal";

export interface WorkbookWindowLimits { readonly maxCells: number; readonly maxCodeUnits: number }
export interface WorkbookWindowRequest extends WorkbookWindowLimits {
  readonly documentId: string; readonly revision: number; readonly windows: readonly WorkbookWindow[];
}
export interface WorkbookWindowResponse {
  readonly documentId: string; readonly revision: number; readonly cells: readonly WorkbookDisplayCell[];
}
/** The provider owns an already validated immutable model. A Worker adapter may
 * transport these queries, but IDs/revisions never confer access to a model. */
export interface WorkbookWindowSource {
  readonly view: WorkbookReadView;
  readonly snapshot: WorkbookDisplayMetadata;
  /** Opt in to bounded neighboring queries while idle. This is a traffic
   * preference; the provider must still authorize and validate every read. */
  readonly allowReadAhead?: boolean;
  read(request: WorkbookWindowRequest, signal: AbortSignal): Promise<WorkbookWindowResponse>;
}
export const DEFAULT_WINDOW_LIMITS: WorkbookWindowLimits = Object.freeze({ maxCells: 5000, maxCodeUnits: 8 * 1024 * 1024 });
export function windowLimits(input: Partial<WorkbookWindowLimits> = {}): WorkbookWindowLimits {
  const result = { ...DEFAULT_WINDOW_LIMITS, ...input };
  if (Object.keys(input).some(key => !Object.hasOwn(DEFAULT_WINDOW_LIMITS, key)) || !Object.values(result).every(value => Number.isSafeInteger(value) && value > 0)) throw new DocumentError("InvalidOperation", "Workbook window limits must be supported positive safe integers.");
  return Object.freeze(result);
}
type WorkbookIdentity = Pick<WorkbookWindowRequest, "documentId" | "revision">;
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
  return { view, snapshot, async read(request, signal) {
    checkWindowCancellation(signal);
    checkWindowIdentity(request, view);
    const cells: WorkbookDisplayCell[] = []; let units = 0, visited = 0, checkpoint = performance.now(), firstYield = true;
    const total = request.windows.reduce((sum, window) => sum + window.rows * window.columns, 0);
    if (total > request.maxCells) throw new DocumentError("ResourceLimitExceeded", "Workbook window exceeds its coordinate budget.");
    for (const window of request.windows) {
      const columns = Math.min(256, window.columns), rows = Math.floor(256 / columns);
      for (let row = window.row; row < window.row + window.rows; row += rows) for (let column = window.column; column < window.column + window.columns; column += columns) {
        checkWindowCancellation(signal);
        const query = { sheetId: window.sheetId, row, column, rows: Math.min(rows, window.row + window.rows - row), columns: Math.min(columns, window.column + window.columns - column) };
        for (const cell of view.readWindow(query)) {
          units += cellSourceUnits(cell);
          if (units > request.maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Workbook window content exceeds its source-text budget.");
          cells.push(cell);
        }
        visited += query.rows * query.columns;
        // Yield a task, not only a microtask, so a host/Worker cancellation
        // message can interrupt a large or highly fragmented viewport read.
        if (visited < total && (firstYield || performance.now() - checkpoint >= 8)) { firstYield = false; await new Promise<void>(resolve => setTimeout(resolve, 0)); checkpoint = performance.now(); }
      }
    }
    checkWindowCancellation(signal);
    return Object.freeze({ documentId: snapshot.documentId, revision: snapshot.revision, cells: Object.freeze(cells) });
  } };
}
