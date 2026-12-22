import type { WorkbookCellValue, WorkbookCell, WorkbookSheetDescriptor } from "@doffi/core";
import type { WorkbookCanvasSelection } from "@doffi/render";

export interface WorkbookV3ChromeOptions { readonly footer?: boolean; readonly review?: boolean }
export interface WorkbookV3SelectionSummary {
  readonly totalCells: number;
  readonly truncated: boolean;
  readonly count?: number;
  readonly numericCount?: number;
  readonly sum?: number;
  readonly average?: number;
  readonly min?: number;
  readonly max?: number;
}
export interface WorkbookV3ActiveCellSnapshot extends WorkbookCell {
  readonly sheetId: string;
  readonly row: number;
  readonly column: number;
  readonly address: string;
}
export interface WorkbookV3FindMatch {
  readonly sheetId: string;
  readonly row: number;
  readonly column: number;
  readonly address: string;
  readonly value: WorkbookCellValue;
  readonly text: string;
}
export interface WorkbookV3FindOptions {
  readonly caseSensitive?: boolean;
  readonly wholeCell?: boolean;
  readonly in?: "values" | "formulas";
  readonly scope?: "sheet" | "workbook";
  readonly maxMatches?: number;
  readonly signal?: AbortSignal;
}
export interface WorkbookV3EditorState {
  readonly mode: "readonly" | "edit";
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly activeSheetId: string;
  readonly sheets: readonly WorkbookSheetDescriptor[];
  readonly selection: WorkbookCanvasSelection;
  readonly address: string;
  readonly summary: WorkbookV3SelectionSummary;
  readonly format?: import("./format-state.js").WorkbookV3SelectionFormat;
  readonly editing: boolean;
  readonly composing: boolean;
  readonly formulaInput?: string;
}

export function WorkbookV3CellAddress(row: number, column: number): string {
  if (!Number.isSafeInteger(row) || row < 0 || row >= 1048576 || !Number.isSafeInteger(column) || column < 0 || column >= 16384) throw new RangeError("Invalid workbook address.");
  let name = "";
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name;
  return name + (row + 1);
}
