import { DocumentError } from "../errors.js";
import type { KernelAbortSignal } from "../worker/protocol.js";
import { createColumnarSortComparison } from "./sort-order.js";
import { tileOffset } from "./tile.js";
import { CellValueType, checkWorkbookCoordinate, workbookTileId } from "./types.js";
import type { WorkbookV3Range, ColumnarTile } from "./types.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";

const host = globalThis as unknown as {
    scheduler?: { yield(): Promise<void> };
    setTimeout(callback: () => void, ms: number): unknown;
    performance?: { now(): number };
};
const now = () => host.performance?.now() ?? Date.now();

export function intersects(a: WorkbookV3Range, b: WorkbookV3Range): boolean {
    return a.sheetId === b.sheetId && a.from.row <= b.to.row && b.from.row <= a.to.row &&
        a.from.column <= b.to.column && b.from.column <= a.to.column;
}

export function checkRange(store: ColumnarWorkbookStore, input: WorkbookV3Range, allowExtended = false): WorkbookV3Range {
    const sheet = store.sheet(input.sheetId);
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
    private watched: readonly WorkbookV3Range[] = [];
    watch(areas: readonly WorkbookV3Range[]): void { this.watched = areas; }
    constructor(readonly areas: readonly WorkbookV3Range[], private readonly signal: KernelAbortSignal | undefined,
        private readonly check: () => void) {}
    invalidate(area?: WorkbookV3Range): void {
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
export type TileScanner = (area: WorkbookV3Range, task: RangeTask, start?: number) => AsyncIterable<TileSlice>;

/** Request disjoint batches. Hold references to the current batch only, so a
 * foreground viewport can retire those same cache entries during a yield. */
export async function* scanTiles(store: ColumnarWorkbookStore, area: WorkbookV3Range, task: RangeTask,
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
    for (let from = 0; from < order.length; from += step) {
        order.subarray(from, from + step).sort(compare);
        await task.checkpoint();
    }
    if (order.length <= step) return order;
    let output: Uint32Array = new Uint32Array(order.length);
    for (let width = step; width < order.length; width *= 2) {
        for (let from = 0; from < order.length; from += width * 2) {
            const mid = Math.min(from + width, order.length), end = Math.min(mid + width, order.length);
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

export interface SortColumn { readonly column: number; readonly descending?: boolean }
export async function rowPermutation(store: ColumnarWorkbookStore, range: WorkbookV3Range, keys: readonly SortColumn[],
    stride: number, scan: TileScanner, task: RangeTask, locale: string): Promise<Uint32Array> {
    const first = range.from.row, count = range.to.row - first + 1, records = count / stride;
    if (!Number.isInteger(records) || !keys.length || keys.length > 64 ||
        keys.some(key => !Number.isInteger(key.column) || key.column < range.from.column || key.column > range.to.column ||
            key.descending !== undefined && typeof key.descending !== "boolean")) throw new DocumentError("InvalidOperation", "Invalid sort key.");
    const comparisons: ((a: number, b: number) => number)[] = [];
    for (const key of keys) {
        const types = new Uint8Array(records), numbers = new Float64Array(records), strings = new Uint32Array(records);
        const column = key.column, input = { ...range, from: { ...range.from, column }, to: { ...range.to, column } };
        for await (const { tile, row, endRow } of scan(input, task)) {
            if (!tile) continue;
            for (let i = Math.ceil((row - first) / stride); first + i * stride < endRow; i++) {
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
        const compare = createColumnarSortComparison(types, numbers, strings, store.strings, locale);
        comparisons.push((a, b) => compare(a, b, !!key.descending));
    }
    const order = new Uint32Array(records);
    for (let i = 0; i < records; i++) order[i] = i;
    const sorted = await sortPermutation(order, (a, b) => {
        for (const compare of comparisons) {
            const result = compare(a, b);
            if (result) return result;
        }
        return a - b;
    }, task);
    if (stride === 1 && first === 0) return sorted;
    const expanded = new Uint32Array(count);
    for (let i = 0; i < count; i++) expanded[i] = first + sorted[Math.floor(i / stride)]! * stride + i % stride;
    return expanded;
}
