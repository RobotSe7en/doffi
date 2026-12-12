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

type GridPaste = import("@doffi/core").WorkbookGridPaste;
type GridRange = import("@doffi/core").WorkbookRange;
type Properties = Readonly<Record<string, string>>;

function normalizedColor(value: string): string | undefined {
  if (/^#[0-9a-f]{6}$/i.test(value)) return value;
  const match = /^rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)$/i.exec(value);
  return match && match.slice(1).every(token => +token <= 255)
    ? "#" + match.slice(1).map(token => Number(token).toString(16).padStart(2, "0")).join("") : undefined;
}
function htmlStyle(cell: HTMLTableCellElement): Properties {
  const style = cell.style, weight = style.fontWeight, size = /^(\d+(?:\.\d+)?)(pt|px)$/.exec(style.fontSize);
  const props: Record<string, string> = {};
  const color = normalizedColor(style.color), background = normalizedColor(style.backgroundColor);
  if (color) props.color = color;
  if (background) props["background-color"] = background;
  if (weight === "bold" || Number(weight) >= 600 || cell.localName === "th" || cell.querySelector("b,strong")) props["font-weight"] = "bold";
  if (style.fontStyle === "italic" || cell.querySelector("i,em")) props["font-style"] = "italic";
  if (size) {
    const pt = Math.round(Number(size[1]) * (size[2] === "px" ? .75 : 1) * 2) / 2;
    if (pt >= 1 && pt <= 409) props["font-size"] = pt + "pt";
  }
  const lines = [];
  if (style.textDecorationLine.includes("underline") || cell.querySelector("u")) lines.push("underline");
  if (style.textDecorationLine.includes("line-through") || cell.querySelector("s,strike,del")) lines.push("line-through");
  if (lines.length) props["text-decoration-line"] = lines.join(" ");
  const align = style.textAlign || cell.getAttribute("align") || "";
  if (/^(left|center|right|justify)$/.test(align)) props["--office-cell-horizontal"] = props["text-align"] = align;
  return props;
}

/** Keep untrusted HTML in inert template content. No node, URL, event or
 * arbitrary CSS is copied to the document, only text and supported scalars. */
export function parseWorkbookHTML(doc: Document, html: string, maxCells = 100000): GridPaste | undefined {
  if (html.length > 8 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "HTML 表格超过 8 MiB。");
  const template = doc.createElement("template");
  template.innerHTML = html;
  const table = template.content.querySelector("table");
  if (!table?.rows.length) return;
  for (const node of table.querySelectorAll("script,style,iframe,form,svg,object,embed,link,template,table")) node.remove();
  for (const br of table.querySelectorAll("br")) br.replaceWith("\n");
  const cells: GridPaste["cells"][number][] = [], merges: GridRange[] = [];
  const styles: Properties[] = [], ids = new Map<string, number>(), until: number[] = [];
  let columns = 0, rows = table.rows.length;
  for (let row = 0; row < table.rows.length; row++) {
    let column = 0;
    for (const cell of table.rows[row]!.cells) {
      while ((until[column] ?? 0) > row) ++column;
      const bottom = row + (cell.rowSpan || table.rows.length - row), right = column + cell.colSpan;
      rows = Math.max(rows, bottom); columns = Math.max(columns, right);
      const text = cell.textContent ?? "";
      if (rows * columns > maxCells || text.length > 32767) throw new DocumentError("ResourceLimitExceeded", "HTML 表格超出选区或单元格长度上限。");
      for (let i = column; i < right; i++) {
        if ((until[i] ?? 0) > row) throw new DocumentError("InvalidOperation", "HTML 表格合并区域重叠。");
        until[i] = bottom;
      }
      if (bottom > row + 1 || right > column + 1) merges.push({ from: { row, column }, to: { row: bottom - 1, column: right - 1 } });
      const props = htmlStyle(cell);
      let style: number | undefined;
      if (Object.keys(props).length) {
        const key = Object.values(props).join("|") + Object.keys(props).join("|");
        style = ids.get(key);
        if (style === undefined) {
          if (styles.length >= 4096) throw new DocumentError("ResourceLimitExceeded", "HTML 表格样式过多。");
          style = styles.length; ids.set(key, style); styles.push(props);
        }
      }
      // Treat formula-looking external strings as literal cells.
      const value = text === "" ? null : /^[+-]?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text) && text.length <= 15 ? Number(text) : text;
      cells.push({ row, column, value, ...(style === undefined ? {} : { style }) });
      column = right;
    }
  }
  return columns ? { rows, columns, cells, styles, merges } : undefined;
}

const escapeHTML = (text: string) => text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
export function encodeWorkbookHTML(area: GridRange, merges: readonly GridRange[],
  read: (row: number, column: number) => { readonly value: unknown; readonly style: Properties }): string {
  const width = area.to.column - area.from.column + 1;
  const at = (row: number, column: number) => (row - area.from.row) * width + column - area.from.column;
  const spans = new Map<number, string>();
  for (const { from, to } of merges) {
    if (from.row < area.from.row || from.column < area.from.column || to.row > area.to.row || to.column > area.to.column) continue;
    for (let r = from.row; r <= to.row; r++) for (let c = from.column; c <= to.column; c++) spans.set(at(r, c), "");
    spans.set(at(from.row, from.column), ' rowspan="' + (to.row - from.row + 1) + '" colspan="' + (to.column - from.column + 1) + '"');
  }
  let html = "<table>";
  for (let row = area.from.row; row <= area.to.row; ++row) {
    html += "<tr>";
    for (let column = area.from.column; column <= area.to.column; ++column) {
      const span = spans.get(at(row, column));
      if (span === "") continue;
      const { value, style } = read(row, column), css = [];
      for (const property of ["color", "background-color", "font-size", "font-style", "font-weight", "text-decoration-line", "text-align"]) {
        const token = style[property];
        if (token && (/^[#a-zA-Z0-9 .-]+$/.test(token) || normalizedColor(token))) css.push(property + ":" + token);
      }
      html += "<td" + (span ?? "") + (css.length ? ' style="' + css.join(";") + '"' : "") + ">" + escapeHTML(String(value ?? "")).replace(/\r?\n/g, "<br>") + "</td>";
      if (html.length > 8 * 1024 * 1024) return "";
    }
    html += "</tr>";
  }
  return html + "</table>";
}
