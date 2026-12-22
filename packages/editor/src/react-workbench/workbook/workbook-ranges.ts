import { DocumentError } from "@doffi/core";
import type { WorkbookRange } from "@doffi/core";
import { WorkbookV3CellAddress } from "../../editors/workbook/state.js";

export function rangeText(range: WorkbookRange): string {
  const a = WorkbookV3CellAddress(range.from.row, range.from.column);
  const b = WorkbookV3CellAddress(range.to.row, range.to.column);
  return a === b ? a : a + ":" + b;
}

export function parseRange(text: string): WorkbookRange {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d*)(?::\$?([A-Z]{1,3})\$?([1-9]\d*))?$/i.exec(text.trim());
  const point = (letters: string, digits: string) => {
    let column = 0;
    for (const letter of letters.toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
    return { row: Number(digits) - 1, column: column - 1 };
  };
  if (!match) throw new DocumentError("InvalidOperation", "请输入 A1 或 A1:B3 形式的地址。");
  const from = point(match[1]!, match[2]!);
  const to = match[3] ? point(match[3], match[4]!) : from;
  if (Math.max(from.row, to.row) >= 1048576 || Math.max(from.column, to.column) >= 16384)
    throw new DocumentError("InvalidOperation", "地址超出工作表范围。");
  return { from, to };
}
