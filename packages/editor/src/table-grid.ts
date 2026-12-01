import { DocumentError } from "@doffi/core";
import type { ContentDocumentModel } from "@doffi/core";

export interface TableCellSlot {
  readonly row: number;
  readonly column: number;
  readonly rows: number;
  readonly columns: number;
}

export interface WordTableGrid {
  readonly rowIds: readonly string[];
  readonly cells: ReadonlyMap<string, TableCellSlot>;
}

/** Build the resolved row/column occupancy map for a Word table from the core node model. */
export function buildWordTableGrid(
  model: Pick<ContentDocumentModel, "getNode">,
  tableId: string,
): WordTableGrid | undefined {
  const table = model.getNode(tableId);
  if (!table) return undefined;
  const rowIds = table.childNodeIds.flatMap((id) => {
    const node = model.getNode(id);
    if (!node) return [];
    return node.tagName === "tr"
      ? [id]
      : node.childNodeIds.filter((childId) => model.getNode(childId)?.tagName === "tr");
  });
  const occupied: string[][] = Array.from({ length: rowIds.length }, () => []);
  const cells = new Map<string, TableCellSlot>();
  for (let row = 0; row < rowIds.length; row++) {
    const tr = model.getNode(rowIds[row]!);
    if (!tr) continue;
    for (const id of tr.childNodeIds) {
      const node = model.getNode(id);
      if (!node || (node.tagName !== "td" && node.tagName !== "th")) continue;
      let column = 0;
      while (occupied[row]![column]) column++;
      const rows = Number(node.attributes.rowspan ?? 1) || rowIds.length - row;
      const columns = Number(node.attributes.colspan ?? 1) || 1;
      cells.set(id, { row, column, rows, columns });
      for (let y = row; y < row + rows && y < rowIds.length; y++) {
        for (let x = column; x < column + columns; x++) occupied[y]![x] = id;
      }
    }
  }
  return { rowIds, cells };
}

/** Resolve one cell's grid coordinates within a Word table. */
export function locateWordCellGrid(
  model: Pick<ContentDocumentModel, "getNode">,
  tableId: string,
  cellId: string,
): TableCellSlot | undefined {
  return buildWordTableGrid(model, tableId)?.cells.get(cellId);
}

/** Locate a DOM table cell's row/column coordinate accounting for rowSpan and colSpan. */
export function locateDomTableCell(
  table: HTMLTableElement,
  target: HTMLTableCellElement,
): { readonly row: number; readonly column: number } {
  const occupied: HTMLTableCellElement[][] = Array.from(table.rows, () => []);
  let row = -1;
  let column = -1;
  for (let r = 0; r < table.rows.length; r++) {
    const tr = table.rows[r]!;
    for (let cellIndex = 0; cellIndex < tr.cells.length; cellIndex++) {
      const td = tr.cells[cellIndex]!;
      let c = 0;
      while (occupied[r]![c]) c++;
      const spanRows = td.rowSpan || table.rows.length - r;
      for (let y = r; y < r + spanRows; y++) {
        for (let x = c; x < c + td.colSpan; x++) {
          if (!occupied[y]) throw new DocumentError("InvalidOperation", "表格网格已失效。");
          occupied[y]![x] = td;
        }
      }
      if (td === target) {
        row = r;
        column = c;
      }
    }
  }
  return { row, column };
}
