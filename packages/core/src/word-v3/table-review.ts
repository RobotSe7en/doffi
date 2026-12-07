import { DocumentError } from "../errors.js";
import { resolveWordGridInsertion } from "../word-grid-insertion.js";
import type { WordGridHistoryCell } from "../word-grid-insertion.js";
import type { WordMetadata } from "../contracts/word.js";
import type { WordRevision } from "../contracts/word-revision.js";
import type { WordChunkView, WordNodeView } from "./types.js";
export interface WordTableReviewResult {
  readonly tableId: string;
  readonly removed: readonly string[];
  readonly nodes: readonly { nodeId: string; parentId: string | null; position: string; tagName: string; attributes: Readonly<Record<string, string>> }[];
  readonly table: WordMetadata["tables"][number];
}
interface Node { nodeId: string; tagName: string; attributes: Record<string, string>; children: Node[]; parent: Node | null }
interface Cell { node: Node; row: number; column: number; rows: number; columns: number; gap: boolean }
const descendants = (node: WordNodeView): WordNodeView[] => [node, ...node.children.flatMap(descendants)];
const detach = (node: Node): void => { if (node.parent) node.parent.children = node.parent.children.filter(child => child !== node); node.parent = null; };
const rowsOf = (table: Node): Node[] => table.children.flatMap(node => node.tagName === "tr" ? [node] : node.children.filter(child => child.tagName === "tr"));
const span = (node: Node, key: string, value: number): void => { if (value === 1) delete node.attributes[key]; else node.attributes[key] = String(value); };
function width(node: Node, points: number): void {
  const base = (node.attributes.style ?? "").replace(/(?:^|;)\s*width\s*:[^;]*/gi, "").replace(/^[\s;]+|[\s;]+$/g, "");
  node.attributes.style = base ? `${base};width:${points}pt` : `width:${points}pt`;
}
function cellsOf(table: Node, columns: number): { rows: Node[]; cells: Cell[]; occupied: Cell[][] } {
  const rows = rowsOf(table), cells: Cell[] = [], occupied: Cell[][] = rows.map(() => []);
  for (const [row, source] of rows.entries()) for (const node of source.children) {
    let column = 0; while (occupied[row]![column]) column++;
    const cell: Cell = { node, row, column, rows: Number(node.attributes.rowspan ?? 1) || rows.length - row, columns: Number(node.attributes.colspan ?? 1), gap: !!node.attributes["data-word-grid-gap"] };
    if (row + cell.rows > rows.length || column + cell.columns > columns) throw new DocumentError("InvalidOperation", "A revision cell exceeds its table grid.");
    for (let r = row; r < row + cell.rows; r++) for (let c = column; c < column + cell.columns; c++) {
      if (occupied[r]![c]) throw new DocumentError("InvalidOperation", "Revision cells overlap.");
      occupied[r]![c] = cell;
    }
    cells.push(cell);
  }
  return { rows, cells, occupied };
}
/** Native history covers omissions and expanded cells as well as inserted cells. */
function wordGridHistoryRows(grid: ReturnType<typeof cellsOf>, revisions: readonly WordRevision[]): WordGridHistoryCell[][] {
  const histories = new Map(revisions.map(item => [item.nodeId + "\n" + (item.property ?? item.kind), item]));
  return grid.occupied.map((row, index) => {
    const cells: WordGridHistoryCell[] = [];
    for (let column = 0; column < row.length;) {
      const cell = row[column]; if (!cell) return [];
      const gap = cell.node.attributes["data-word-grid-gap"], format = histories.get(cell.node.nodeId + "\ncell"), history = histories.get(grid.rows[index]!.nodeId + "\nrow");
      const beforeColumns = gap === "before" || gap === "after" ? history?.before?.rowOmissions?.[gap] ?? cell.columns : histories.has(cell.node.nodeId + "\ncellInsert") ? 0 : format?.before?.attributes && "colspan" in format.before.attributes ? Number(format.before.attributes.colspan ?? 1) : cell.columns;
      cells.push({ column, columns: cell.columns, beforeColumns }); column += cell.columns;
    }
    return cells;
  });
}
/** Review affected lightweight structural trees without HTML parsing or asset IO. */
export function reviewWordTableStructures(view: WordChunkView, revisions: readonly WordRevision[], selected: readonly WordRevision[], decision: "accept" | "reject", allocate: () => string): readonly WordTableReviewResult[] {
  const remove = (revision: WordRevision): boolean => decision === "accept" ? ["rowDelete", "cellDelete"].includes(revision.kind) : ["rowInsert", "cellInsert"].includes(revision.kind);
  const rowIds = new Set(selected.filter(r => r.kind.startsWith("row") && remove(r)).map(r => r.nodeId)), cellIds = new Set(selected.filter(r => r.kind.startsWith("cell") && remove(r)).map(r => r.nodeId)), grids = selected.filter(r => decision === "reject" && r.kind === "format" && r.property === "tableGrid"), results: WordTableReviewResult[] = [];
  if (!rowIds.size && !cellIds.size && !grids.length) return results;
  const affectedIds = [...rowIds, ...cellIds, ...grids.map(r => r.nodeId)];
  const tables = [...view.nodes.values()].filter(node => node.kind === "table").reverse(), removedIds = new Set<string>();
  for (const source of tables) {
    if (removedIds.has(source.nodeId)) continue;
    const owned = (node: WordNodeView): string[] => [node.nodeId, ...node.children.filter(child => child.kind !== "table").flatMap(owned)];
    const ownedIds = new Set(owned(source));
    if (!affectedIds.some(id => ownedIds.has(id))) continue;
    const before = descendants(source);
    const clone = (source: WordNodeView, parent: Node | null): Node => { const node: Node = { nodeId: source.nodeId, tagName: source.tagName, attributes: { ...source.attributes }, children: [], parent }; node.children = source.children.map(child => clone(child, node)); return node; };
    const table = clone(source, null), record = view.records.find(r => r.field === "tables" && (r.value as { nodeId?: string }).nodeId === source.nodeId), original = (record?.value ?? { nodeId: source.nodeId, grid: source.properties.grid }) as unknown as WordMetadata["tables"][number];
    const info = { ...original, grid: [...(source.properties.grid as number[] ?? original.grid)], ...(original.continuationFormats ? { continuationFormats: original.continuationFormats.map(entry => ({ ...entry })) } : {}) };
    let deleted = false;
    const deleteAxis = (axis: "row" | "column", remove: ReadonlySet<number>, scaleWidths = false): void => {
      if (!remove.size || deleted) return;
      const old = cellsOf(table, info.grid.length), size = axis === "row" ? old.rows.length : info.grid.length;
      if (remove.size === size) { deleted = true; return; }
      const beforeAt = (at: number): number => { let count = 0; for (const index of remove) if (index < at) count++; return at - count; };
      if (info.continuationFormats) info.continuationFormats = info.continuationFormats.filter(entry => !remove.has(axis === "row" ? entry.row : entry.column)).map(entry => ({ ...entry, [axis]: beforeAt(axis === "row" ? entry.row : entry.column) }));
      const survivingRows = old.rows.filter((_, index) => axis !== "row" || !remove.has(index));
      if (axis === "column") {
        const oldWidth = info.grid.reduce((a, b) => a + b, 0); info.grid = info.grid.filter((_, index) => !remove.has(index));
        const nextWidth = info.grid.reduce((a, b) => a + b, 0);
        if (scaleWidths && nextWidth > 0) { const ratio = oldWidth / nextWidth; info.grid = info.grid.map(value => value * ratio); }
      }
      for (const cell of old.cells) {
        const start = axis === "row" ? cell.row : cell.column, extent = axis === "row" ? cell.rows : cell.columns;
        const surviving = Array.from({ length: extent }, (_, index) => start + index).filter(index => !remove.has(index));
        if (!surviving.length) { detach(cell.node); continue; }
        if (axis === "row") { cell.row = beforeAt(surviving[0]!); cell.rows = surviving.length; } else { cell.column = beforeAt(surviving[0]!); cell.columns = surviving.length; }
        span(cell.node, "rowspan", cell.rows); span(cell.node, "colspan", cell.columns);
        detach(cell.node); const parent = survivingRows[cell.row]!; cell.node.parent = parent; parent.children.push(cell.node);
        if (axis === "column") {
          const points = info.grid.slice(cell.column, cell.column + cell.columns).reduce((a, b) => a + b, 0); width(cell.node, points);
          const side = cell.node.attributes["data-word-grid-gap"];
          if (side === "before" || side === "after") for (let r = cell.row; r < cell.row + cell.rows; r++) Object.assign(survivingRows[r]!.attributes, { [`data-word-${side}-width-present`]: "true", [`data-word-${side}-width-type`]: "dxa", [`data-word-${side}-width-value`]: String(Math.round(points * 20)) });
        }
      }
      const columns = new Map(old.cells.map(cell => [cell.node, cell.column]));
      for (const row of survivingRows) row.children.sort((a, b) => columns.get(a)! - columns.get(b)!);
      if (axis === "row") for (const [index, row] of old.rows.entries()) if (remove.has(index)) detach(row);
    };
    deleteAxis("row", new Set(rowsOf(table).flatMap((row, index) => rowIds.has(row.nodeId) ? [index] : [])));
    for (const revision of grids) if (!deleted && revision.nodeId === table.nodeId && revision.before?.grid && revision.before.grid.length < info.grid.length) {
      const grid = cellsOf(table, info.grid.length), inserted = resolveWordGridInsertion(info.grid.length, revision.before.grid.length, wordGridHistoryRows(grid, revisions), 50_000);
      if (!inserted) throw new DocumentError("InvalidOperation", "The table insertion has no complete original-grid inverse.");
      deleteAxis("column", new Set(inserted));
    }
    if (!deleted && cellIds.size) {
      const old = cellsOf(table, info.grid.length), candidates = new Set<number>();
      for (const cell of old.cells) if (cellIds.has(cell.node.nodeId)) for (let c = cell.column; c < cell.column + cell.columns; c++) candidates.add(c);
      const histories = new Map(revisions.filter(r => r.kind === "format" && r.property === "cell" && r.before?.attributes && "colspan" in r.before.attributes).map(r => [r.nodeId, Number(r.before!.attributes!.colspan ?? 1)]));
      const expanded = new Set(old.cells.filter(cell => { const span = histories.get(cell.node.nodeId); return span !== undefined && cell.columns > span && cell.columns - span === Array.from(candidates).filter(c => c >= cell.column && c < cell.column + cell.columns).length; }).map(cell => cell.node.nodeId));
      const columns = new Set([...candidates].filter(c => old.occupied.every(row => row[c] && (row[c]!.gap || cellIds.has(row[c]!.node.nodeId) || expanded.has(row[c]!.node.nodeId)))));
      deleteAxis("column", columns, true);
      if (!deleted) {
        const grid = cellsOf(table, info.grid.length);
        for (const [index, row] of grid.rows.entries()) {
          const removed = grid.cells.filter(cell => cell.row === index && cellIds.has(cell.node.nodeId)); if (!removed.length) continue;
          if (removed.some(cell => cell.rows !== 1) || grid.occupied[index]!.some(cell => cell.rows !== 1)) throw new DocumentError("UnsupportedFeature", "Review the complete column when a cell deletion intersects a vertical merge.");
          const after = grid.cells.find(cell => cell.row === index && cell.node.attributes["data-word-grid-gap"] === "after"), count = removed.reduce((sum, cell) => sum + cell.columns, 0) + (after?.columns ?? 0), points = info.grid.slice(-count).reduce((a, b) => a + b, 0);
          removed.forEach(cell => detach(cell.node));
          const gap: Node = after?.node ?? { nodeId: allocate(), tagName: "td", attributes: { "data-word-grid-gap": "after" }, children: [], parent: row };
          if (!after) row.children.push(gap); span(gap, "colspan", count); width(gap, points);
          Object.assign(row.attributes, { "data-word-after-width-present": "true", "data-word-after-width-type": "dxa", "data-word-after-width-value": String(Math.round(points * 20)) });
        }
      }
    }
    const nodes: WordTableReviewResult["nodes"][number][] = [], live = new Set<string>();
    const markLive = (node: Node): void => { live.add(node.nodeId); node.children.forEach(markLive); };
    const collect = (node: Node, position: number): void => {
      live.add(node.nodeId); nodes.push({ nodeId: node.nodeId, parentId: node.parent?.nodeId ?? null, position: String(position).padStart(8, "0"), tagName: node.tagName, attributes: node.attributes });
      if (node.tagName === "td" || node.tagName === "th") { node.children.forEach(markLive); return; }
      node.children.forEach(collect);
    };
    if (!deleted) collect(table, 0);
    const removed = before.filter(node => !live.has(node.nodeId)).map(node => node.nodeId);
    removed.forEach(id => removedIds.add(id));
    results.push({ tableId: table.nodeId, removed, nodes, table: info });
  }
  return results;
}
