import { DocumentError } from "../../errors.js";
import type { KernelAbortSignal } from "../../worker/protocol.js";
import { createColumnarSortComparison } from "./sort-order.js";
import { tileOffset } from "./tile.js";
import { CellValueType, checkWorkbookCoordinate, workbookTileId } from "./types.js";
import type { WorkbookSheetRange, ColumnarTile } from "./types.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";

const host = globalThis as unknown as {
    scheduler?: { yield(): Promise<void> };
    setTimeout(callback: () => void, ms: number): unknown;
    setImmediate?(callback: () => void): unknown;
    performance?: { now(): number };
};
const now = () => host.performance?.now() ?? Date.now();

export function intersects(a: WorkbookSheetRange, b: WorkbookSheetRange): boolean {
    return a.sheetId === b.sheetId && a.from.row <= b.to.row && b.from.row <= a.to.row &&
        a.from.column <= b.to.column && b.from.column <= a.to.column;
}

export function checkRange(store: ColumnarWorkbookStore, input: WorkbookSheetRange, allowExtended = false, bounds?: { rowCount: number; columnCount: number }): WorkbookSheetRange {
    const sheet = bounds ?? store.sheet(input.sheetId);
    checkWorkbookCoordinate(input.from.row, input.from.column);
    checkWorkbookCoordinate(input.to.row, input.to.column);
    if (input.from.row > input.to.row || input.from.column > input.to.column ||
        !allowExtended && (input.to.row >= sheet.rowCount || input.to.column >= sheet.columnCount))
        throw new DocumentError("InvalidOperation", "Invalid workbook range.");
    return { sheetId: input.sheetId, from: { ...input.from }, to: { ...input.to } };
}

/** Only live computations subscribe to write conflicts. Finishing a task
 * releases all of its read tracking independently of the sync history. */
export class RangeTask {
    private deadline = now() + 5;
    private invalidated = false;
    private watched: readonly WorkbookSheetRange[] = [];
    watch(areas: readonly WorkbookSheetRange[]): void { this.watched = areas; }
    constructor(readonly areas: readonly WorkbookSheetRange[], private readonly signal: KernelAbortSignal | undefined,
        private readonly check: () => void) {}
    invalidate(area?: WorkbookSheetRange): void {
        if (!area || this.areas.some(input => intersects(input, area)) || this.watched.some(input => intersects(input, area))) this.invalidated = true;
    }
    guard(): void {
        this.check();
        if (this.signal?.aborted) throw new DocumentError("OperationCancelled", "Workbook operation cancelled.");
        if (this.invalidated) throw new DocumentError("RevisionConflict", "The workbook range changed during computation.");
    }
    async checkpoint(): Promise<void> {
        this.guard();
        if (now() < this.deadline) return;
        if (host.scheduler?.yield) await host.scheduler.yield();
        else if (host.setImmediate) await new Promise<void>(resolve => host.setImmediate!(resolve));
        else await new Promise<void>(resolve => host.setTimeout(resolve, 0));
        this.guard();
        this.deadline = now() + 5;
    }
}

export interface TileSlice {
    readonly id: string;
    readonly tile?: ColumnarTile;
    readonly row: number;
    readonly endRow: number;
    readonly column: number;
    readonly endColumn: number;
}
export type TileScanner = (area: WorkbookSheetRange, task: RangeTask, start?: number) => AsyncIterable<TileSlice>;

/** Request disjoint batches. Hold references to the current batch only, so a
 * foreground viewport can retire those same cache entries during a yield. */
export async function* scanTiles(store: ColumnarWorkbookStore, area: WorkbookSheetRange, task: RangeTask,
    available: (id: string) => boolean, load: (ids: readonly string[]) => Promise<void>, start = 0): AsyncGenerator<TileSlice> {
    const r0 = area.from.row >>> 8, c0 = area.from.column >>> 5;
    const width = (area.to.column >>> 5) - c0 + 1, total = ((area.to.row >>> 8) - r0 + 1) * width;
    for (let n = start; n < total; n += 8) {
        await task.checkpoint();
        const batch: TileSlice[] = [];
        for (let i = n; i < Math.min(total, n + 8); i++) {
            const r = r0 + Math.floor(i / width), c = c0 + i % width;
            batch.push({ id: workbookTileId(area.sheetId, r, c),
                row: Math.max(area.from.row, r * 256), column: Math.max(area.from.column, c * 32),
                endRow: Math.min(area.to.row + 1, (r + 1) * 256), endColumn: Math.min(area.to.column + 1, (c + 1) * 32) });
        }
        await load(batch.map(at => at.id).filter(available));
        task.guard();
        const slices = batch.map(at => {
            const tile = store.tiles.get(at.id);
            return tile ? { ...at, tile } : at;
        });
        for (const slice of slices) { await task.checkpoint(); yield slice; }
    }
}

/** Stable merge of small native sorted runs. Unlike a single V8 sort of
 * half a million strings, each run and merge is interruptible. */
async function sortPermutation(order: Uint32Array, compare: (a: number, b: number) => number, task: RangeTask): Promise<Uint32Array> {
    const step = 4096;
    // Imported sheets often consist of long ordered runs interrupted by
    // isolated edits. Reuse those runs, including strictly descending ones.
    for (let from = 0; from < order.length; from += step) {
        const end = Math.min(from + step, order.length);
        const descending = from + 1 < end && compare(order[from]!, order[from + 1]!) > 0;
        let i = from + 1;
        while (i < end && (compare(order[i - 1]!, order[i]!) > 0) === descending) i++;
        if (i < end) order.subarray(from, end).sort(compare);
        else if (descending) order.subarray(from, end).reverse();
        await task.checkpoint();
    }
    if (order.length <= step) return order;
    let output: Uint32Array = new Uint32Array(order.length);
    for (let width = step; width < order.length; width *= 2) {
        for (let from = 0; from < order.length; from += width * 2) {
            const mid = Math.min(from + width, order.length), end = Math.min(mid + width, order.length);
            const forward = mid === end || compare(order[mid - 1]!, order[mid]!) <= 0;
            if (forward || compare(order[end - 1]!, order[from]!) < 0) {
                if (forward) output.set(order.subarray(from, end), from);
                else {
                    output.set(order.subarray(mid, end), from);
                    output.set(order.subarray(from, mid), from + end - mid);
                }
                await task.checkpoint();
                continue;
            }
            let a = from, b = mid;
            for (let i = from; i < end; i++) {
                if (i % step === 0) await task.checkpoint();
                output[i] = b === end || a < mid && compare(order[a]!, order[b]!) <= 0 ? order[a++]! : order[b++]!;
            }
        }
        [order, output] = [output, order];
    }
    return order;
}

// Integer keys can use stable LSD passes. Process the least significant
// column first. Equal keys retain the original order, including in reverse
// directions. Any blank, text, fraction or wider value uses the full comparer.
async function integerOrder(order: Uint32Array, keys: readonly { types: Uint8Array; numbers: Float64Array; descending?: boolean }[],
    task: RangeTask): Promise<Uint32Array | undefined> {
    const masks: number[] = [];
    for (const { types, numbers } of keys) {
        let mask = 0;
        for (let i = 0; i < order.length; i++) {
            if ((i & 16383) === 0) await task.checkpoint();
            if (types[i] !== CellValueType.Number || numbers[i] !== (numbers[i]! | 0)) return;
            mask |= numbers[i]! ^ numbers[0]!;
        }
        masks.push(mask);
    }
    let output: Uint32Array = new Uint32Array(order.length);
    const counts = new Uint32Array(2048);
    for (let k = keys.length - 1; k >= 0; k--) {
        const { numbers, descending } = keys[k]!, sign = descending ? 0x7fffffff : 0x80000000;
        for (let shift = 0; shift < 32; shift += 11) {
            if (!(masks[k]! >>> shift & 2047)) continue;
            counts.fill(0);
            for (let i = 0; i < order.length; i++) {
                if ((i & 16383) === 0) await task.checkpoint();
                counts[(numbers[i]! ^ sign) >>> shift & 2047]!++;
            }
            let pos = 0;
            for (let i = 0; i < counts.length; i++) {
                const n = counts[i]!;
                counts[i] = pos;
                pos += n;
            }
            for (let i = 0; i < order.length; i++) {
                if ((i & 16383) === 0) await task.checkpoint();
                const index = order[i]!;
                output[counts[(numbers[index]! ^ sign) >>> shift & 2047]!++] = index;
            }
            [order, output] = [output, order];
        }
    }
    return order;
}

export interface SortColumn { readonly column: number; readonly descending?: boolean }
export async function rowPermutation(store: ColumnarWorkbookStore, range: WorkbookSheetRange, keys: readonly SortColumn[],
    stride: number, scan: TileScanner, task: RangeTask, locale: string): Promise<Uint32Array> {
    const first = range.from.row, count = range.to.row - first + 1, records = count / stride;
    if (!Number.isInteger(records) || !keys.length || keys.length > 64 ||
        keys.some(key => !Number.isInteger(key.column) || key.column < range.from.column || key.column > range.to.column ||
            key.descending !== undefined && typeof key.descending !== "boolean")) throw new DocumentError("InvalidOperation", "Invalid sort key.");
    let sorted: Uint32Array = new Uint32Array(records);
    for (let i = 0; i < records; i++) sorted[i] = i;
    const unique = keys.filter((key, i) => keys.findIndex(other => key.column === other.column) === i);
    // Bound temporary values independently of the number of keys. Once a
    // prefix has been sorted, only its equal-value groups need refinement.
    let ranks: Uint32Array | undefined;
    for (let cursor = 0; cursor < unique.length;) {
        const firstKey = unique[cursor]!;
        let left = firstKey.column, right = left;
        const group = [];
        while (cursor < unique.length && group.length < 4) {
            const key = unique[cursor]!;
            if ((key.column >>> 5) !== (left >>> 5)) break;
            left = Math.min(left, key.column);
            right = Math.max(right, key.column);
            group.push({ ...key, types: new Uint8Array(records), numbers: new Float64Array(records), strings: new Uint32Array(records) });
            cursor++;
        }
        const input = { ...range, from: { ...range.from, column: left }, to: { ...range.to, column: right } };
        for await (const { tile, row, endRow } of scan(input, task)) {
            if (!tile) continue;
            for (const {column, types, numbers, strings} of group) {
                const start = Math.ceil((row - first) / stride);
                if (stride === 1 && !tile.formulaAstIds) {
                    const at = tileOffset(row, column), until = at + endRow - row;
                    types.set(tile.types.subarray(at, until), start);
                    numbers.set(tile.numbers.subarray(at, until), start);
                    strings.set(tile.stringIds.subarray(at, until), start);
                    continue;
                }
                for (let i = start; first + i * stride < endRow; i++) {
                    const at = tileOffset(first + i * stride, column), type = tile.types[at]!;
                    if (type === CellValueType.Formula) {
                        const value = tile.cachedValues?.get(at);
                        types[i] = typeof value === "number" ? CellValueType.Number : typeof value === "boolean" ? CellValueType.Boolean :
                            typeof value === "string" ? tile.cachedErrors?.has(at) ? CellValueType.Error : CellValueType.String : CellValueType.Blank;
                        numbers[i] = typeof value === "number" ? value : value === true ? 1 : 0;
                        if (typeof value === "string") strings[i] = store.strings.intern(value);
                    } else {
                        types[i] = type;
                        numbers[i] = tile.numbers[at]!;
                        strings[i] = tile.stringIds[at]!;
                    }
                }
            }
        }
        if (!ranks && cursor === unique.length && records >= 4096) {
            const integers = await integerOrder(sorted, group, task);
            if (integers) { sorted = integers; break; }
        }
        const comparisons = group.map(key => {
            const compare = createColumnarSortComparison(key.types, key.numbers, key.strings, store.strings, locale);
            return (a: number, b: number) => compare(a, b, !!key.descending);
        });
        const prefix = ranks;
        const compareKeys = (a: number, b: number) => {
            if (prefix && prefix[a] !== prefix[b]) return prefix[a]! - prefix[b]!;
            for (const compare of comparisons) {
                const result = compare(a, b);
                if (result) return result;
            }
            return 0;
        };
        sorted = await sortPermutation(sorted, (a, b) => compareKeys(a, b) || a - b, task);
        if (cursor < unique.length) {
            ranks = new Uint32Array(records);
            let rank = 0;
            for (let i = 1; i < records; i++) {
                if ((i & 4095) === 0) await task.checkpoint();
                if (compareKeys(sorted[i - 1]!, sorted[i]!)) rank++;
                ranks[sorted[i]!] = rank;
            }
            if (rank === records - 1) break;
        }
    }
    if (stride === 1 && first === 0) return sorted;
    const expanded = new Uint32Array(count);
    for (let i = 0; i < count; i++) expanded[i] = first + sorted[Math.floor(i / stride)]! * stride + i % stride;
    return expanded;
}
