import { DocumentError } from "../errors.js";
import type { WordNodeView } from "./types.js";
export interface WordTableCell {
  readonly node: WordNodeView;
  readonly row: number;
  readonly col: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}
/** Source rows include explicit Word grid gaps; vertical coverage skips later cells. */
export function wordTableLayout(table: WordNodeView): {
  rows: readonly WordNodeView[];
  cells: readonly WordTableCell[];
  columns: number;
} {
  if (table.kind !== "table")
    throw new DocumentError("InvalidOperation", "The selected node is not a table.");
  const rows = table.children.flatMap(child => child.kind === "row" ? [child] : child.children.filter(node => node.kind === "row")), occupied = new Map<number, Set<number>>(), cells: WordTableCell[] = [];
  let columns = 0;
  for (const [row, source] of rows.entries()) {
    let col = 0;
    for (const node of source.children) {
      while (occupied.get(row)?.has(col))
        col++;
      const rowSpan = Number(node.attributes.rowspan ?? 1), colSpan = Number(node.attributes.colspan ?? 1);
      cells.push({ node, row, col, rowSpan, colSpan });
      for (let r = row; r < row + rowSpan; r++) {
        const used = occupied.get(r) ?? new Set<number>();
        for (let c = col; c < col + colSpan; c++)
          used.add(c);
        occupied.set(r, used);
      }
      col += colSpan;
      columns = Math.max(columns, col);
    }
  }
  return { rows, cells, columns };
}
