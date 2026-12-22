import type { SlideNodeView } from "@doffi/core";
import type { DrawingPaintStyle } from "../../drawing/appearance.js";
import { property, resolvedColor } from "../../drawing/appearance.js";

/** DrawingML measures the frame and cell insets from the grid lines. HTML
 * reserves half of each collapsed border on either side of that line. Read
 * the device-rounded widths together, before changing the text positions. */
export function alignPresentationTableGrid(table: HTMLTableElement,
  positions: readonly { cell: HTMLTableCellElement; row: number; start: number }[]): void {
  const view = table.ownerDocument.defaultView!;
  const boxes = positions.map(({ cell, row, start }) => {
    const css = view.getComputedStyle(cell);
    const own = { top: parseFloat(css.borderTopWidth) || 0, right: parseFloat(css.borderRightWidth) || 0,
      bottom: parseFloat(css.borderBottomWidth) || 0, left: parseFloat(css.borderLeftWidth) || 0 };
    return { cell, row, start, own, ...own };
  });
  // A stronger adjacent border, e.g. a header separator, occupies space
  // in both cells. Spanning cells can have several neighbours on one edge.
  const above: typeof boxes = [];
  let outerTop = 0, outerLeft = 0;
  const join = (left: typeof boxes[number], right: typeof boxes[number]) => {
    left.right = Math.max(left.right, right.own.left);
    right.left = Math.max(right.left, left.own.right);
  };
  for (const box of boxes) {
    const { row, start } = box, end = start + box.cell.colSpan;
    if (!row) outerTop = Math.max(outerTop, box.top);
    if (!start) outerLeft = Math.max(outerLeft, box.left);
    const left = above[start - 1], right = above[end];
    if (left) join(left, box);
    if (right && right.row + right.cell.rowSpan > row) join(box, right);
    for (let i = start; i < end; i++) {
      const other = above[i];
      if (other) {
        box.top = Math.max(box.top, other.own.bottom);
        other.bottom = Math.max(other.bottom, box.own.top);
      }
      above[i] = box;
    }
  }
  table.style.marginTop = -outerTop / 2 + "px";
  table.style.marginLeft = -outerLeft / 2 + "px";
  for (const { cell, top, right, bottom, left } of boxes) {
    const body = cell.firstElementChild;
    if (body?.localName === "div") (body as HTMLElement).style.margin =
      [top, right, bottom, left].map(width => -width / 2 + "px").join(" ");
  }
}

/** Visit visible cells in row order. Neither HTML cellIndex nor the source
 * child index counts grid slots occupied by earlier merged cells. */
export function presentationTablePaint(document: Document, node: SlideNodeView, rows: number, columns: number):
  (row: number, colSpan: number, rowSpan: number, style: DrawingPaintStyle) =>
    { start: number; end: number; emphasis: boolean; background: string } {
  const flag = (key: string) => node.attributes["data-office-table-" + key] === "true";
  const occupied = new Array<number>(columns).fill(0);
  let previous = -1, column = 0;
  return (row: number, colSpan: number, rowSpan: number, style: DrawingPaintStyle) => {
    if (row !== previous) { previous = row; column = 0; }
    while (occupied[column]! > row) column++;
    const start = column;
    column += colSpan;
    if (rowSpan > 1) occupied.fill(row + rowSpan, start, column);
    const emphasis = flag("firstrow") && row === 0 || flag("lastrow") && row + rowSpan === rows ||
      flag("firstcol") && start === 0 || flag("lastcol") && column === columns;
    const kind = property(style, "--office-cell-fill-kind");
    let background = property(style, "background-color", "transparent");
    if (kind === "solid") background = resolvedColor(document, style, "--office-cell-fill");
    else if (kind === "none") background = "transparent";
    else if (!kind && background === "transparent" &&
        (flag("bandrow") && row % 2 || flag("bandcol") && start % 2)) background = "#e7effa";
    return { start, end: column, emphasis, background };
  };
}
