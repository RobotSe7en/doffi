import { DocumentError } from "@doffi/core";
export function encodeWorkbookTSVCell(value: string): string { return /[\t\r\n"]/.test(value) ? '"' + value.replace(/"/g, '""') + '"' : value; }
/** Spreadsheet TSV quoting preserves embedded tabs, newlines and quote pairs.
 * Parse the complete bounded payload before constructing any session edits. */
export function parseWorkbookTSV(text: string, maxCells = 100000): readonly (readonly string[])[] {
  if (typeof text !== "string" || text.length > 8 * 1024 * 1024 || !Number.isSafeInteger(maxCells) || maxCells < 1) throw new DocumentError("ResourceLimitExceeded", "Clipboard text exceeds its explicit budget.");
  const rows: string[][] = [], row: string[] = []; let field = "", quoted = false, closed = false, cells = 0;
  const cell = (): void => { if (++cells > maxCells || field.length > 32767) throw new DocumentError("ResourceLimitExceeded", "Clipboard exceeds its cell/string budget."); row.push(field); field = ""; closed = false; };
  const line = (): void => { cell(); rows.push(row.splice(0)); };
  for (let i = 0; i < text.length; i++) {
    const char = text[i]!;
    if (quoted) { if (char === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else { quoted = false; closed = true; } } else field += char; }
    else if (char === '"' && !field && !closed) quoted = true;
    else if (char === "\t") cell();
    else if (char === "\r" || char === "\n") { if (char === "\r" && text[i + 1] === "\n") i++; line(); }
    else { if (closed) throw new DocumentError("InvalidOperation", "Unexpected data after a quoted TSV field."); field += char; }
  }
  if (quoted) throw new DocumentError("InvalidOperation", "Unclosed TSV field.");
  if (field || row.length || !rows.length || !/[\r\n]$/.test(text)) line();
  return rows;
}

/** Bounded same-session source snapshot. The Promise is created only by copy/cut. */
export interface WorkbookV3ClipboardSnapshot {
  readonly sheetId: string;
  readonly from: { readonly row: number; readonly column: number };
  readonly to: { readonly row: number; readonly column: number };
  readonly text: string;
  readonly cells: Promise<readonly { readonly row: number; readonly column: number; readonly cell: import("@doffi/core").WorkbookV3Cell }[]>;
}
