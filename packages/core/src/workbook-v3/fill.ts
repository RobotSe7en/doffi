import { DocumentError } from "../errors.js";
import { WorkbookRangeSchema } from "../contracts/workbook.js";
import type { WorkbookRange } from "../contracts/workbook.js";
import type { WorkbookV3Cell } from "./types.js";
import type { KernelAbortSignal } from "../worker/protocol.js";
import { copyFormula } from "../workbook/formula-rewrite.js";
export interface WorkbookV3FillOptions { readonly mode: "copy" | "series"; readonly axis: "row" | "column"; readonly format: "source" | "preserve" | "formatsOnly" }
const invalid = (message: string): never => { throw new DocumentError("InvalidOperation", message); };
const overlap = (a: WorkbookRange, b: WorkbookRange): boolean => a.from.row <= b.to.row && b.from.row <= a.to.row && a.from.column <= b.to.column && b.from.column <= a.to.column;
const contains = (a: WorkbookRange, b: WorkbookRange): boolean => a.from.row <= b.from.row && a.from.column <= b.from.column && a.to.row >= b.to.row && a.to.column >= b.to.column;
export function workbookSeriesUnit(range: WorkbookRange, merges: readonly WorkbookRange[], axis: "row" | "column"): number {
  const other = axis === "row" ? "column" : "row", first = merges.find(merge => merge.from.row <= range.from.row && merge.to.row >= range.from.row && merge.from.column <= range.from.column && merge.to.column >= range.from.column);
  if (!first) { if (range.from[other] !== range.to[other]) invalid("数列填充请选择一列或一行逻辑单元格。"); return 1; }
  if (first.from.row !== range.from.row || first.from.column !== range.from.column || first.to[other] !== range.to[other] || first.to[axis] > range.to[axis]) invalid("数列种子必须是完整且对齐的逻辑单元格。");
  return first.to[axis] - first.from[axis] + 1;
}
export function workbookFillSeedCount(range: WorkbookRange, merges: readonly WorkbookRange[], axis: "row" | "column"): number {
  const other = axis === "row" ? "column" : "row", intersected = merges.filter(merge => merge.to[axis] >= range.from[axis] && merge.from[axis] <= range.to[axis] && merge.to[other] >= range.from[other] && merge.from[other] <= range.to[other]).sort((a, b) => a.from[axis] - b.from[axis]);
  let end = range.from[axis];
  for (const merge of intersected) { if (merge.from[axis] > end) break; if (!contains(range, merge)) invalid("填充选区不能截断合并单元格。"); end = Math.max(end, merge.to[axis]); }
  return end - range.from[axis] + 1;
}
export async function prepareWorkbookV3Fill(source: WorkbookRange, target: WorkbookRange, merges: readonly WorkbookRange[], options: WorkbookV3FillOptions, read: (row: number, column: number) => Promise<WorkbookV3Cell>, signal?: KernelAbortSignal) {
  const seeds = WorkbookRangeSchema.parse(source), destination = WorkbookRangeSchema.parse(target);
  if (seeds.from.row > seeds.to.row || seeds.from.column > seeds.to.column || destination.from.row > destination.to.row || destination.from.column > destination.to.column || !["copy", "series"].includes(options.mode) || !["source", "preserve", "formatsOnly"].includes(options.format) || !["row", "column"].includes(options.axis)) invalid("Invalid fill range or mode.");
  const rows = seeds.to.row - seeds.from.row + 1, columns = seeds.to.column - seeds.from.column + 1, total = (destination.to.row - destination.from.row + 1) * (destination.to.column - destination.from.column + 1);
  if (total > 250000 || rows * columns > 250000) throw new DocumentError("ResourceLimitExceeded", "填充超过单步 250000 格预算。");
  const sourceMerges = merges.filter(merge => overlap(merge, seeds)), targetMerges = merges.filter(merge => overlap(merge, destination));
  if (sourceMerges.some(merge => !contains(seeds, merge)) || targetMerges.some(merge => !contains(destination, merge))) invalid("填充不能截断合并区域。");
  const guard = (): void => { if (signal?.aborted) throw new DocumentError("OperationCancelled", "Workbook fill was cancelled."); };
  const yieldTask = async (): Promise<void> => { await new Promise<void>(resolve => (globalThis as unknown as { setTimeout(callback: () => void, ms: number): unknown }).setTimeout(resolve, 0)); guard(); };
  guard(); const copiedMerges: WorkbookRange[] = [];
  for (const merge of sourceMerges) for (let r = Math.ceil((destination.from.row - merge.to.row) / rows); r <= Math.floor((destination.to.row - merge.from.row) / rows); r++) for (let c = Math.ceil((destination.from.column - merge.to.column) / columns); c <= Math.floor((destination.to.column - merge.from.column) / columns); c++) {
    const next = { from: { row: merge.from.row + r * rows, column: merge.from.column + c * columns }, to: { row: merge.to.row + r * rows, column: merge.to.column + c * columns } };
    if (!contains(destination, next)) { if (options.format !== "preserve") invalid("填充将产生不完整合并区域。"); } else copiedMerges.push(next);
    if (copiedMerges.length > 100000) throw new DocumentError("ResourceLimitExceeded", "Fill merge topology exceeds its budget.");
  }
  const mergeKey = (merge: WorkbookRange): string => [merge.from.row, merge.from.column, merge.to.row, merge.to.column].join(":"), copiedKeys = new Set(copiedMerges.map(mergeKey));
  if (targetMerges.some(merge => !copiedKeys.has(mergeKey(merge)))) invalid("目标合并单元格必须与填充种子大小及位置对应。");
  let units = 0; const cache = new Map<string, WorkbookV3Cell>();
  const seed = async (row: number, column: number): Promise<WorkbookV3Cell> => { guard(); const key = row + "." + column; let cell = cache.get(key); if (!cell) { cell = { ...await read(row, column) }; cache.set(key, cell); units += typeof cell.value === "string" ? cell.value.length : 8; units += cell.formula?.length ?? 0; if (units > 32 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "Fill source exceeds its text budget."); } return cell; };
  const axis = options.axis, other = axis === "row" ? "column" : "row", span = axis === "row" ? rows : columns, unit = options.mode === "series" ? workbookSeriesUnit(seeds, sourceMerges, axis) : 1;
  let base = 0, increment = 1;
  if (options.mode === "series") {
    if (destination.from[other] !== seeds.from[other] || destination.to[other] !== seeds.to[other] || span % unit || sourceMerges.some(merge => merge.from[other] !== seeds.from[other] || merge.to[other] !== seeds.to[other] || merge.to[axis] - merge.from[axis] + 1 !== unit || (merge.from[axis] - seeds.from[axis]) % unit) || sourceMerges.length && sourceMerges.length !== span / unit) invalid("数列需要均匀对齐的逻辑种子。");
    const values: number[] = [];
    for (let index = 0; index < span / unit; index++) { const cell = await seed(seeds.from.row + (axis === "row" ? index * unit : 0), seeds.from.column + (axis === "column" ? index * unit : 0)); if (typeof cell.value !== "number" || cell.formula) invalid("数列种子必须是数值常量。"); values.push(cell.value as number); if (index % 256 === 255) await yieldTask(); }
    base = values[0]!; increment = values.length > 1 ? values[1]! - base : 1;
    if (!Number.isFinite(increment) || values.some((value, index) => Math.abs(value - (base + index * increment)) > Number.EPSILON * 16 * Math.max(1, Math.abs(value), Math.abs(base), Math.abs(index * increment)))) invalid("填充种子不构成等差数列。");
  }
  const modulo = (value: number, size: number): number => (value % size + size) % size, cells: { row: number; column: number; cell: WorkbookV3Cell }[] = []; let completed = 0;
  for (let row = destination.from.row; row <= destination.to.row; row++) for (let column = destination.from.column; column <= destination.to.column; column++) {
    guard(); const rr = seeds.from.row + modulo(row - seeds.from.row, rows), cc = seeds.from.column + modulo(column - seeds.from.column, columns), original = await seed(rr, cc);
    if (row < seeds.from.row || row > seeds.to.row || column < seeds.from.column || column > seeds.to.column) {
      const previous = options.format !== "source" ? await read(row, column) : undefined;
      let cell: WorkbookV3Cell = { ...original };
      if (options.mode === "series") { const value = base + (axis === "row" ? row - seeds.from.row : column - seeds.from.column) / unit * increment; if (!Number.isFinite(value)) invalid("数列值超过有限数字范围。"); cell = { value: (axis === "row" ? column === seeds.from.column : row === seeds.from.row) && modulo((axis === "row" ? row - seeds.from.row : column - seeds.from.column), unit) === 0 ? value : null, styleId: original.styleId ?? 0 }; }
      else if (original.formula) {
        // Both value and error belong to the seed's old calculation.
        cell = { value: null, formula: copyFormula(original.formula, { row: rr, column: cc }, { row, column }),
          ...(original.styleId !== undefined && { styleId: original.styleId }) };
      }
      if (options.format === "preserve") cell = { ...cell, styleId: previous?.styleId ?? 0 };
      else if (options.format === "formatsOnly") cell = { ...previous!, styleId: original.styleId ?? 0 };
      units += typeof cell.value === "string" ? cell.value.length : 8; units += cell.formula?.length ?? 0;
      if (units > 32 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "Fill source exceeds its text budget."); cells.push({ row, column, cell });
    }
    if (++completed % 256 === 0 && completed < total) await yieldTask();
  }
  guard(); return { cells, merges: options.format === "preserve" ? [] : copiedMerges.filter(merge => !merges.some(prior => mergeKey(prior) === mergeKey(merge))) };
}
