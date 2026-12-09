import type { PresentationGeometry, PresentationObject, SlideAnnotation, SlideChunkView, SlideNodeView } from "@doffi/core";

export interface PresentationV3ChromeOptions {
  readonly toolbar?: boolean;
  readonly notes?: boolean;
  readonly collaboration?: boolean;
}
export interface PresentationV3ObjectStylePatch {
  readonly fillColor?: string | null;
  readonly fillOpacity?: number;
  readonly strokeColor?: string | null;
  /** Native CSS pixels, as consumed by the renderer and native PPTX writer. */
  readonly strokeWidth?: number;
}
export interface PresentationV3ObjectSummary extends PresentationGeometry {
  readonly nodeId: string;
  readonly type: PresentationObject["kind"];
  readonly name?: string;
  readonly fillColor: string | null;
  readonly fillOpacity: number;
  readonly strokeColor: string | null;
  readonly strokeWidth: number;
}
export interface PresentationV3TableCellRef {
  readonly tableNodeId: string;
  readonly cellNodeId: string;
  readonly row: number;
  readonly column: number;
  readonly rowSpan: number;
  readonly colSpan: number;
}
export interface PresentationV3TextFormatState {
  readonly mixed?: { readonly bold?: boolean; readonly italic?: boolean; readonly underline?: boolean };
  readonly bold: boolean;
  readonly italic: boolean;
  readonly underline: boolean;
}
export interface PresentationV3EditorState {
  readonly mode: "readonly" | "edit";
  readonly presenting: boolean;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly canPaste: boolean;
  readonly activeSlideIndex: number;
  readonly slideCount: number;
  readonly slides: readonly {
    readonly chunkId: string;
    readonly title: string;
    /** Null means this slide has not been loaded and has no persisted count. */
    readonly commentCount: number | null;
  }[];
  readonly selectedObjects: readonly PresentationV3ObjectSummary[];
  readonly activeTableCell: PresentationV3TableCellRef | null;
  readonly textEditing: (PresentationV3TextFormatState & {
    readonly nodeId: string;
    readonly from: number;
    readonly to: number;
    readonly composing: boolean;
  }) | null;
  readonly notesComposing: boolean;
  readonly selectionTextFormat: PresentationV3TextFormatState | null;
  readonly notes: string;
  readonly comments: readonly SlideAnnotation[];
  readonly zoom: number;
}

/** Resolves marks in logical object coordinates, without confusing slide sentinels
 * with text offsets. The fallback carries imported/inherited source formatting. */
export function presentationV3ReadTextFormat(view: SlideChunkView, nodeId: string, from: number, to: number, fallback: (node: SlideNodeView) => PresentationV3TextFormatState = () => ({ bold: false, italic: false, underline: false })): PresentationV3TextFormatState {
  const root = view.nodes.get(nodeId), length = root?.text?.length ?? 0;
  if (!root) return { bold: false, italic: false, underline: false };
  if (from === to) { from = Math.max(0, from - 1); to = Math.min(length, from + 1); }
  const result = { bold: true, italic: true, underline: true }, any = { bold: false, italic: false, underline: false }; let seen = false;
  const visit = (node: SlideNodeView, offset: number): void => {
    if (node.from !== undefined && node.to !== undefined) {
      const start = Math.max(from - offset, 0), end = Math.min(to - offset, node.to - node.from);
      if (end <= start) return;
      seen = true; const source = fallback(node), a = node.from + start, b = node.from + end;
      for (const field of ["bold", "italic", "underline"] as const) {
        const marks = view.projection.marks.filter(mark => mark.key === field && mark.from < b && mark.to > a);
        const boundaries = [...new Set([a, b, ...marks.flatMap(mark => [Math.max(a, mark.from), Math.min(b, mark.to)])])].sort((one, two) => one - two);
        for (let index = 0; index + 1 < boundaries.length; index++) {
          const point = boundaries[index]!, end = boundaries[index + 1]!;
          const mark = marks.find(mark => mark.from <= point && mark.to >= end);
          const value = mark ? mark.value === true : source[field]; result[field] = result[field] && value; any[field] = any[field] || value;
        }
      }
      return;
    }
    let at = offset;
    for (const child of node.children) { visit(child, at); at += child.text?.length ?? 0; }
  };
  visit(root, 0);
  return seen ? { ...result, mixed: { bold: any.bold && !result.bold, italic: any.italic && !result.italic, underline: any.underline && !result.underline } } : fallback(root);
}

export function presentationV3TableCells(view: SlideChunkView, tableNodeId: string): readonly PresentationV3TableCellRef[] {
  const table = view.nodes.get(tableNodeId);
  if (!table || (table.properties.object as unknown as PresentationObject | undefined)?.kind !== "table") return [];
  const rows: SlideNodeView[] = [];
  const visit = (node: SlideNodeView): void => { if (node.tagName === "tr") rows.push(node); else node.children.forEach(visit); };
  table.children.forEach(visit);
  const occupied: boolean[][] = rows.map(() => []), result: PresentationV3TableCellRef[] = [];
  rows.forEach((row, y) => {
    let column = 0;
    for (const cell of row.children.filter(node => node.tagName === "td" || node.tagName === "th")) {
      while (occupied[y]![column]) column++;
      const colSpan = Number(cell.attributes.colspan ?? 1), rowSpan = Number(cell.attributes.rowspan ?? 1) || rows.length - y;
      result.push({ tableNodeId, cellNodeId: cell.nodeId, row: y, column, rowSpan, colSpan });
      for (let a = y; a < Math.min(rows.length, y + rowSpan); a++) for (let b = column; b < column + colSpan; b++) occupied[a]![b] = true;
      column += colSpan;
    }
  });
  return result;
}
