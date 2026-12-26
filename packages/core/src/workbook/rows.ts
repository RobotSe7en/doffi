import type { WorkbookReadView, WorkbookDisplayCell } from "./read-view.js";
import { MAX_SHEET_ROWS, MAX_SHEET_COLUMNS } from "./limits.js";
import { DocumentError } from "../errors.js";

/** Row-major display cells, including styled blanks, with one row of buffering. */
export function* iterateWorkbookRows(view: WorkbookReadView, sheetId: string): Generator<readonly WorkbookDisplayCell[]> {
  if (!view.workbook.sheets.some(sheet => sheet.sheetId === sheetId))
    throw new DocumentError("InvalidOperation", "Reading worksheet rows requires an existing worksheet.");
  const area = { sheetId, from: { row: 0, column: 0 }, to: { row: MAX_SHEET_ROWS - 1, column: MAX_SHEET_COLUMNS - 1 } };
  let cells: WorkbookDisplayCell[] = [];
  for (const cell of view.displayCells(area)) {
    if (cells.length && cells[0]!.row !== cell.row) {
      yield cells;
      view.assertCurrent();
      cells = [];
    }
    cells.push(cell);
  }
  if (cells.length) yield cells;
  view.assertCurrent();
}
