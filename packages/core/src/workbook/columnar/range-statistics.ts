import { DocumentError } from "../../errors.js";
import type { WorkbookResolvedValues } from "../calculated-evaluator.js";
import type { WorkbookRange } from "../../contracts/workbook.js";
import type { WorkbookScaleStatistics } from "../rule-reader.js";
import type { TileScanner, TileSlice, RangeTask } from "./range-task.js";
import { tileOffset } from "./tile.js";
import { CellValueType } from "./types.js";

// Select only requested order statistics, with three-way partitions for
// repeated values. The typed buffer is local and discarded after sampling.
export async function select(values: Float64Array, length: number, rank: number, task: RangeTask): Promise<number> {
    let left = 0, right = length - 1;
    while (left < right) {
        const a = values[left]!, b = values[(left + right) >>> 1]!, c = values[right]!;
        const pivot = Math.max(Math.min(a, b), Math.min(Math.max(a, b), c));
        let low = left, high = right, steps = 0;
        for (let i = left; i <= high;) {
            if (++steps % 16384 === 0) await task.checkpoint();
            const v = values[i]!;
            if (v < pivot) { values[i++] = values[low]!; values[low++] = v; }
            else if (v > pivot) { values[i] = values[high]!; values[high--] = v; }
            else i++;
        }
        if (rank < low) right = low - 1;
        else if (rank > high) left = high + 1;
        else return pivot;
    }
    return values[rank]!;
}

export const rangeSize = (ranges: readonly WorkbookRange[]): number => ranges.reduce((total, range) =>
    total + (range.to.row - range.from.row + 1) * (range.to.column - range.from.column + 1), 0);

export async function rangeStatistics(sheetId: string, ranges: readonly WorkbookRange[], percentiles: readonly number[],
    task: RangeTask, scan: TileScanner,
    source: WorkbookResolvedValues | ((part: TileSlice) => Promise<WorkbookResolvedValues | undefined>)): Promise<WorkbookScaleStatistics> {
    if (typeof source !== "function") source.view.assertCurrent();
    const size = rangeSize(ranges);
    if (size > 16_777_216 && percentiles.length)
        throw new DocumentError("ResourceLimitExceeded", "Percentile sample exceeds the numeric buffer budget.");
    const sample = percentiles.length ? new Float64Array(size) : undefined;
    const visited = ranges.length > 1 ? new Map<string, Uint32Array>() : undefined;
    let count = 0, minimum = Infinity, maximum = -Infinity;
    for (const range of ranges) for await (const part of scan({ ...range, sheetId }, task)) {
        const tile = part.tile;
        if (!tile) continue;
        const seen = visited && (visited.get(part.id) ?? new Uint32Array(256));
        if (seen) visited!.set(part.id, seen);
        // A live scan can evict its preceding batch. Bind a fresh reader
        // only on slices containing formulas, after admitting their inputs.
        const resolved = !tile.formulaAstIds ? undefined : typeof source === "function" ? await source(part) : source;
        for (let column = part.column; column < part.endColumn; column++) for (let row = part.row; row < part.endRow; row++) {
            const at = tileOffset(row, column), type = tile.types[at];
            let value = type === CellValueType.Number ? tile.numbers[at] : undefined;
            if (type === CellValueType.Formula) {
                const result = resolved!.read(sheetId, row, column);
                // A pinned capture must match the scalar sampler. A missing
                // formula result invalidates the domain, unlike nonnumeric text.
                if ("kind" in result) {
                    if (typeof source !== "function") throw new DocumentError("UnsupportedFeature", result.reason);
                } else if (result.type === "number") value = result.value;
            }
            if (typeof value !== "number") continue;
            if (seen) {
                const bit = 1 << (at & 31);
                if (seen[at >>> 5]! & bit) continue;
                seen[at >>> 5]! |= bit;
            }
            minimum = Math.min(minimum, value);
            maximum = Math.max(maximum, value);
            if (sample) sample[count] = value;
            count++;
        }
    }
    const values = new Map<number, number>();
    if (count && sample) for (const percent of new Set(percentiles)) {
        const rank = (count - 1) * percent / 100, lower = Math.floor(rank), higher = Math.ceil(rank);
        const a = await select(sample, count, lower, task), b = lower === higher ? a : await select(sample, count, higher, task);
        const ratio = rank - lower, scale = Math.max(1, Math.abs(a), Math.abs(b));
        values.set(percent, Math.max(-1, Math.min(1, a / scale * (1 - ratio) + b / scale * ratio)) * scale);
    }
    task.guard();
    if (typeof source !== "function") source.view.assertCurrent();
    return { count, minimum, maximum, percentiles: values };
}
