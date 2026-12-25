import type { WorkbookReferenceLocation } from "./reference.js";

export function calculationCellKey(location: WorkbookReferenceLocation): string {
  return location.sheetId + "\0" + location.row + "\0" + location.column;
}
export function parseCalculationCellKey(key: string): WorkbookReferenceLocation {
  const second = key.lastIndexOf("\0");
  const first = key.lastIndexOf("\0", second - 1);
  return {
    sheetId: key.slice(0, first),
    row: Number(key.slice(first + 1, second)),
    column: Number(key.slice(second + 1)),
  };
}
