import type { OpEnvelope } from "../kernel/types.js";
import { copyFormula, rewriteFormula } from "../workbook/formula-rewrite.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { covers, decodePlan, indexOf, matcher, widthOf } from "./range-plan.js";
import type { DecodedPlan } from "./range-plan.js";
import { readTileCell, tileOffset, writeTileCell } from "./tile.js";
import { winsCell } from "./tile-replay.js";
import type { ColumnarTile, WorkbookV3Range } from "./types.js";
import { CellValueType, workbookTileId } from "./types.js";

export interface Entry extends DecodedPlan {
    op: OpEnvelope;
    readonly replace?: ReturnType<typeof matcher>["replace"];
}
const compare = (a: OpEnvelope, b: OpEnvelope) => a.clock - b.clock ||
    (a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq);
export const isRange = (op: OpEnvelope): boolean => op.payload.kind === "map-set" && op.payload.key === "range";
const key = (actor: string, seq: number) => actor + ":" + seq;
const sameRange = (a: WorkbookV3Range, b: WorkbookV3Range) => a.sheetId === b.sheetId && a.from.column === b.from.column &&
    a.to.column === b.to.column && a.from.row === b.from.row && a.to.row === b.to.row;
const within = (item: Entry, row: number, column: number): boolean => {
    const { data, order, matches } = item;
    if (!covers(data.range, row, column)) return false;
    if (order) return order[row - data.range.from.row] !== row;
    if (matches) {
        const index = indexOf(data.range, row, column);
        return !!(matches[Math.floor(index / 24)]! & (1 << (index % 24)));
    }
    return data.kind === "fill" && !covers(data.source, row, column);
};

// Test a half-open bit interval without visiting every candidate cell.
function hasMatch(words: Uint32Array, from: number, to: number): boolean {
    let i = Math.floor(from / 24);
    const last = Math.floor((to - 1) / 24);
    const head = words[i]! & (0xffffff << (from % 24));
    const tail = (1 << ((to - 1) % 24 + 1)) - 1;
    if (i === last) return !!(head & tail);
    if (head || words[last]! & tail) return true;
    while (++i < last) if (words[i]) return true;
    return false;
}

function* affected(entry: Entry): Generator<string> {
    const { data, matches, order } = entry, { range } = data;
    for (let r = range.from.row >>> 8; r <= range.to.row >>> 8; r++) {
        const row0 = Math.max(range.from.row, r * 256), endRow = Math.min(range.to.row + 1, r * 256 + 256);
        if (order && !order.subarray(row0 - range.from.row, endRow - range.from.row).some((from, i) => from !== row0 + i)) continue;
        for (let c = range.from.column >>> 5; c <= range.to.column >>> 5; c++) {
            const column0 = Math.max(range.from.column, c * 32), endColumn = Math.min(range.to.column + 1, c * 32 + 32);
            if (matches) {
                const width = endColumn - column0;
                let changed = false;
                if (width === widthOf(range)) {
                    changed = hasMatch(matches, indexOf(range, row0, column0), indexOf(range, endRow, column0));
                } else for (let row = row0; !changed && row < endRow; row++) {
                    const from = indexOf(range, row, column0);
                    changed = hasMatch(matches, from, from + width);
                }
                if (!changed) continue;
            }
            if (data.kind === "fill" && covers(data.source, row0, column0) && covers(data.source, endRow - 1, endColumn - 1)) continue;
            yield workbookTileId(range.sheetId, r, c);
        }
    }
}

type SourceReader = (id: string, before: OpEnvelope) => Promise<ColumnarTile>;
interface PackedColumn {
    readonly type: number;
    readonly style: number;
    readonly first: number;
    readonly step: number;
    readonly numbers?: Float64Array;
    readonly strings?: Uint32Array;
    readonly types?: Uint8Array;
    readonly styles?: Uint32Array;
}
interface RowBlock {
    readonly columns: PackedColumn[];
    readonly formulas?: ColumnarTile;
    readonly bytes: number;
}

/** Store each uniform column's type/style once, with only its active value
 * plane. Arithmetic runs (including constants) are useful for row numbers,
 * dates and other series. Never approximate a double or lose negative zero.
 * Mixed columns retain the original planes, and only sorted formulas keep
 * their source tile for reference rewriting. */
function packRows(tile: ColumnarTile, columnCount: number): RowBlock {
    const end = Math.min(32, columnCount - tile.tileCol * 32) * 256;
    const columns: PackedColumn[] = [];
    let bytes = 0;
    for (let start = 0; start < end; start += 256) {
        const type = tile.types[start]!, style = tile.styleIds[start]!, first = tile.numbers[start]!;
        const step = tile.numbers[start + 1]! - first;
        let uniform = true, series = type === CellValueType.Number;
        for (let i = start; i < start + 256; i++) {
            if (tile.types[i] !== type || tile.styleIds[i] !== style) { uniform = false; break; }
            if (series && !Object.is(tile.numbers[i], first + (i - start) * step)) series = false;
        }
        const base = { type, style, first, step };
        bytes += 128;
        if (!uniform) {
            columns.push({ ...base, types: tile.types.slice(start, start + 256), styles: tile.styleIds.slice(start, start + 256),
                numbers: tile.numbers.slice(start, start + 256), strings: tile.stringIds.slice(start, start + 256) });
            bytes += 256 * 17;
        } else if (type === CellValueType.String || type === CellValueType.Error) {
            columns.push({ ...base, strings: tile.stringIds.slice(start, start + 256) });
            bytes += 256 * 4;
        } else if (series || type === CellValueType.Blank) {
            columns.push(base);
        } else {
            columns.push({ ...base, numbers: tile.numbers.slice(start, start + 256) });
            bytes += 256 * 8;
        }
    }
    const formulas = tile.formulaAstIds && tile.types.subarray(0, end).includes(CellValueType.Formula) ? tile : undefined;
    return { columns, ...(formulas ? { formulas } : {}),
        bytes: bytes + (formulas ? 180224 + (tile.cachedValues?.size ?? 0) * 64 : 0) };
}

const cacheBudget = 112 * 1024 * 1024;

/** A sort already reads its key-bearing tiles in source order. Save their
 * immutable cell planes for the publication and subsequent viewports. */
export class SortSources {
    readonly blocks: Map<string, RowBlock> = new Map();
    private bytes = 0;
    capture(id: string, tile: ColumnarTile, endColumn: number): void {
        if (this.bytes >= cacheBudget || this.blocks.has(id)) return;
        const block = packRows(tile, endColumn);
        // A live formula tile may change during a yield. Replay it at the
        // sort's logical clock instead of retaining a mutable reference.
        if (block.formulas) return;
        this.bytes += block.bytes;
        if (this.bytes <= cacheBudget) this.blocks.set(id, block);
    }
}

export class WorkbookRangeJournal {
    private readonly entries = new Map<string, Entry>();
    private readonly index = new Map<string, Entry[]>();
    private readonly toggles = new Map<string, Entry[]>();
    private readonly cache = new Map<string, RowBlock>();
    private readonly loading = new Map<string, Promise<RowBlock>>();
    private bytes = 0;
    private version = 0;
    get generation(): number { return this.version; }
    constructor(private readonly source: SourceReader) {}
    get chunks(): readonly string[] { return [...new Set([...this.entries.values()].map(entry => entry.op.chunkId))]; }
    has(id: string): boolean { return this.index.has(id); }
    *tileIds(): Iterable<string> {
        for (const [id, entries] of this.index) if (entries.some(entry => this.active(entry))) yield id;
    }
    private active(item: Entry, before?: OpEnvelope): boolean {
        if (before && compare(item.op, before) >= 0) return false;
        const decisions = this.toggles.get(key(item.op.opId.actor, item.op.opId.seq));
        if (decisions) for (let i = decisions.length - 1; i >= 0; i--) {
            const decision = decisions[i]!;
            if (!before || compare(decision.op, before) < 0) return decision.data.kind === "toggle" && decision.data.active;
        }
        return true;
    }
    prepare(store: ColumnarWorkbookStore, op: OpEnvelope): Entry {
        if (!isRange(op) || op.payload.kind !== "map-set" || op.branchId !== "main" || op.actorKind === "agent")
            throw new Error("Invalid workbook range operation.");
        const plan = decodePlan(store, op.payload.value), { data } = plan, { range } = data;
        if (op.chunkId !== workbookTileId(range.sheetId, range.from.row >>> 8, range.from.column >>> 5) ||
            op.payload.nodeId !== range.sheetId || data.kind === "toggle" && data.target >= op.opId.seq)
            throw new Error("Invalid workbook range owner.");
        const original = data.kind === "toggle" ? this.entries.get(key(op.opId.actor, data.target)) : undefined;
        if (original && (original.data.kind === "toggle" || !sameRange(range, original.data.range))) throw new Error("Invalid range compensation.");
        return { ...plan, op, ...(data.kind === "replace" ? { replace: matcher(data.query).replace } : {}) };
    }
    /** The journal records destination -> source. Undo traverses that
     * mapping directly, while sort and redo need its inverse. */
    sortDestinations({ data, op, order }: Entry): Uint32Array | undefined {
        if (data.kind === "toggle") {
            order = this.entries.get(key(op.opId.actor, data.target))?.order;
            if (!data.active) return order;
        }
        if (!order) return;
        const first = data.range.from.row, destinations = new Uint32Array(order.length);
        for (let i = 0; i < order.length; i++) destinations[order[i]! - first] = first + i;
        return destinations;
    }
    stage(entries: readonly Entry[], sources?: SortSources, localToggle = false): { journal: WorkbookRangeJournal; ids: Set<string> } {
        const journal = new WorkbookRangeJournal(this.source);
        for (const [id, entry] of this.entries) journal.entries.set(id, entry);
        for (const [id, layers] of this.index) journal.index.set(id, layers.slice());
        for (const [id, decisions] of this.toggles) journal.toggles.set(id, decisions.slice());
        const ids = new Set<string>();
        for (const entry of entries) for (const id of journal.append(entry)) ids.add(id);
        if (sources && entries.length === 1 && entries[0]!.order) {
            const { actor, seq } = entries[0]!.op.opId;
            for (const [id, block] of sources.blocks) {
                journal.cache.set(key(actor, seq) + "/" + id, block);
                journal.bytes += block.bytes;
            }
        } else if (localToggle) {
            // A later toggle affects visibility, never the source at the
            // original sort clock. Out-of-order remote batches still replay.
            for (const [id, block] of this.cache) journal.cache.set(id, block);
            journal.bytes = this.bytes;
        }
        return { journal, ids };
    }
    /** Finalize the provisional identity after intervening foreground writes.
     * This entry belongs only to the isolated draft, never to a live journal. */
    finalize(entry: Entry, op: OpEnvelope): void {
        const old = key(entry.op.opId.actor, entry.op.opId.seq);
        if (this.entries.get(old) !== entry) throw new Error("Stale workbook range plan.");
        this.entries.delete(old);
        entry.op = op;
        this.entries.set(key(op.opId.actor, op.opId.seq), entry);
        if (old !== key(op.opId.actor, op.opId.seq)) {
            this.cache.clear();
            this.bytes = 0;
        }
    }
    append(entry: Entry): readonly string[] {
        const { op, data } = entry, identity = key(op.opId.actor, op.opId.seq);
        if (this.entries.has(identity)) return [];
        this.entries.set(identity, entry);
        this.version++;
        this.cache.clear();
        this.bytes = 0;
        if (data.kind === "toggle") {
            const target = key(op.opId.actor, data.target), timeline = this.toggles.get(target) ?? [];
            timeline.push(entry);
            timeline.sort((a, b) => compare(a.op, b.op));
            this.toggles.set(target, timeline);
            const original = this.entries.get(target);
            return original ? [...affected(original)] : [];
        }
        const ids = [...affected(entry)];
        for (const id of ids) {
            const list = this.index.get(id) ?? [];
            list.push(entry);
            list.sort((a, b) => compare(a.op, b.op));
            this.index.set(id, list);
        }
        return ids;
    }
    *changed(id: string, tile: ColumnarTile): Iterable<number> {
        const entries = this.index.get(id);
        if (!entries) return;
        const active = entries.filter(item => this.active(item));
        for (let at = 0; at < tile.types.length; at++) {
            const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + (at >>> 8);
            if (active.some(item => within(item, row, column))) yield at;
        }
    }
    winner(id: string, row: number, column: number): OpEnvelope | undefined {
        const list = this.index.get(id);
        if (list) for (let i = list.length - 1; i >= 0; i--) {
            const entry = list[i]!;
            if (this.active(entry) && within(entry, row, column)) return entry.op;
        }
        return undefined;
    }
    private async rows(store: ColumnarWorkbookStore, item: Entry, id: string): Promise<RowBlock> {
        const cacheKey = key(item.op.opId.actor, item.op.opId.seq) + "/" + id, cached = this.cache.get(cacheKey);
        if (cached) { this.cache.delete(cacheKey); this.cache.set(cacheKey, cached); return cached; }
        const pending = this.loading.get(cacheKey);
        if (pending) return pending;
        const work = this.loadRows(store, item, id, cacheKey);
        this.loading.set(cacheKey, work);
        try { return await work; }
        finally { this.loading.delete(cacheKey); }
    }
    private async loadRows(store: ColumnarWorkbookStore, item: Entry, id: string, cacheKey: string): Promise<RowBlock> {
        const version = this.version, source = await this.source(id, item.op);
        await this.project(store, id, source, item.op);
        const block = packRows(source, item.data.range.to.column + 1);
        if (this.version === version && !this.cache.has(cacheKey)) {
            this.cache.set(cacheKey, block);
            this.bytes += block.bytes;
            while (this.bytes > cacheBudget) {
                const oldest = this.cache.keys().next().value!;
                this.bytes -= this.cache.get(oldest)!.bytes;
                this.cache.delete(oldest);
            }
        }
        return block;
    }
    /** Project into an unpublished snapshot. No mutation of the source log,
     * per-cell clocks, or expansion of a whole-sheet edit into objects. */
    async project(store: ColumnarWorkbookStore, id: string, tile: ColumnarTile, before?: OpEnvelope,
        visible?: { readonly row: number; readonly rows: number }): Promise<void> {
        const entries = this.index.get(id);
        if (!entries) return;
        for (const item of entries) {
            if (!this.active(item, before)) continue;
            const { data, op, order } = item, { range } = data, sheet = data.context ?? store.sheet(range.sheetId);
            const row0 = Math.max(range.from.row, tile.tileRow * 256, visible?.row ?? 0);
            const row1 = Math.min(range.to.row, tile.tileRow * 256 + 255, visible ? visible.row + visible.rows - 1 : Infinity);
            const column0 = Math.max(range.from.column, tile.tileCol * 32), column1 = Math.min(range.to.column, tile.tileCol * 32 + 31);
            const blocks = new Map<number, RowBlock>();
            if (order) {
                const sources = new Set<number>();
                for (let row = row0; row <= row1; row++) {
                    const from = order[row - range.from.row]!;
                    if (from !== row) sources.add(from >>> 8);
                }
                const list = [...sources];
                for (let i = 0; i < list.length; i += 8)
                    await Promise.all(list.slice(i, i + 8).map(async r => blocks.set(r, await this.rows(store, item, workbookTileId(sheet.sheetId, r, tile.tileCol)))));
            }
            for (let row = row0; row <= row1; row++) for (let column = column0; column <= column1; column++) {
                if (!within(item, row, column)) continue;
                const at = tileOffset(row, column), stamp = tile.clocks.get(at);
                const prior = stamp?.source === undefined ? stamp : stamp.source &&
                    { clock: stamp.source[0], actor: stamp.source[1], seq: stamp.source[2] };
                if (prior && !winsCell(op, prior)) continue;
                if (order) {
                    const from = order[row - range.from.row]!, src = tileOffset(from, column), block = blocks.get(from >>> 8)!;
                    const packed = block.columns[src >>> 8]!, offset = src & 255, type = packed.types?.[offset] ?? packed.type;
                    if (type === CellValueType.Formula) {
                        const cell = readTileCell(block.formulas!, src, store.strings);
                        const formula = rewriteFormula(cell.formula!, { sheet: sheet.name, row: from, column },
                            { sheet: sheet.name, row, column }, { kind: "sort", sheet: sheet.name, range });
                        writeTileCell(tile, at, { ...cell, formula }, store.strings);
                        continue;
                    }
                    tile.types[at] = type;
                    tile.numbers[at] = packed.numbers?.[offset] ?? (type === CellValueType.Number ? packed.first + offset * packed.step : 0);
                    tile.stringIds[at] = packed.strings?.[offset] ?? 0;
                    tile.styleIds[at] = packed.styles?.[offset] ?? packed.style;
                    if (tile.formulaAstIds) tile.formulaAstIds[at] = 0;
                    tile.cachedValues?.delete(at);
                    tile.cachedErrors?.delete(at);
                } else if (data.kind === "replace") {
                    const cell = item.replace!(readTileCell(tile, at, store.strings), data.replacement);
                    writeTileCell(tile, at, cell, store.strings);
                } else if (data.kind === "fill") {
                    const { source, seeds, options } = data;
                    const rows = source.to.row - source.from.row + 1, cols = widthOf(source);
                    const dr = ((row - source.from.row) % rows + rows) % rows, dc = ((column - source.from.column) % cols + cols) % cols;
                    const original = seeds[dr * cols + dc]!;
                    if (options.format === "formatsOnly") { tile.styleIds[at] = original.styleId ?? 0; continue; }
                    const style = options.format === "preserve" ? tile.styleIds[at]! : original.styleId ?? 0;
                    if (options.mode === "series") {
                        const base = seeds[0]!.value as number, step = seeds.length > 1 ? (seeds[1]!.value as number) - base : 1;
                        writeTileCell(tile, at, { value: base + ((options.axis === "row" ? row : column) - source.from[options.axis]) * step, styleId: style }, store.strings);
                    } else if (original.formula) {
                        const formula = copyFormula(original.formula, { row: source.from.row + dr, column: source.from.column + dc }, { row, column });
                        writeTileCell(tile, at, { formula, value: null, styleId: style }, store.strings);
                    } else {
                        writeTileCell(tile, at, original, store.strings);
                        tile.styleIds[at] = style;
                    }
                }
            }
        }
    }
    dispose(): void { this.cache.clear(); this.entries.clear(); this.toggles.clear(); this.index.clear(); }
}
