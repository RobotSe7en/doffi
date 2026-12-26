import { containsPoint } from "./range-content.js";
import { sourceAxis, type AxisStep } from "./axis-shift.js";
import { workbookSheetMetadata, workbookShiftIndex, type CatalogChange, type CatalogVersion } from "./structure.js";
import type { WorkbookDefinedName, WorkbookSheet, WorkbookTable } from "../../contracts/workbook.js";
import { nameBindings } from "./names.js";
import type { OpEnvelope } from "../../kernel/types.js";
import { copyFormula, rewriteBoundFormula, rewriteFormula } from "../formula-rewrite.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { covers, decodePlan, indexOf, matcher, widthOf } from "./range-plan.js";
import type { DecodedPlan } from "./range-plan.js";
import { readTileCell, tileOffset, writeTileCell } from "./tile.js";
import { winsCell } from "./tile-replay.js";
import type { ColumnarTile, WorkbookSheetRange, WorkbookSharedData } from "./types.js";
import { CellValueType, workbookTileId } from "./types.js";

export interface Entry extends DecodedPlan {
    op: OpEnvelope;
    calculated?: { chunkId: string; table: WorkbookTable; columnId: string };
    readonly replace?: ReturnType<typeof matcher>["replace"];
}
// Table fills travel in the catalog's operation group. Recover their
// identities from that group on reopen as well, without reclassifying a
// user's ordinary fill over the same cells or changing the range wire format.
export function bindTableFills(entries: readonly Entry[], ops: readonly OpEnvelope[]): void {
    const fills = entries.filter(({ data }) => data.kind === "fill" && data.seeds.length === 1 && data.seeds[0]!.formula);
    if (!fills.length) return;
    for (const { payload, opId, chunkId } of ops) {
        if (payload.kind !== "map-set" || payload.key !== "catalog") continue;
        const catalog = payload.value as unknown as CatalogChange;
        if (!catalog.writeCount) continue;
        for (const entry of fills) {
            const { actor, seq } = entry.op.opId;
            if (actor !== opId.actor || seq <= opId.seq || seq > opId.seq + catalog.writeCount) continue;
            const { sheetId, from } = entry.data.range;
            const sheet = catalog.sheets.find(s => s.sheetId === sheetId);
            const tables = (sheet?.metadata as unknown as WorkbookSheet | undefined)?.tables;
            const table = tables?.find(t => containsPoint(t.range, from));
            const column = table?.columns[from.column - table.range.from.column];
            if (table && column?.calculatedFormula)
                entry.calculated = { chunkId, table, columnId: column.columnId };
        }
    }
}

function columnTemplate(item: Entry, sheets: WorkbookSharedData["sheets"]) {
    if (!item.calculated) return;
    const { table: { tableId }, columnId } = item.calculated, { sheetId, from } = item.data.range;
    const sheet = sheets.find(s => s.sheetId === sheetId);
    const table = (sheet?.metadata as unknown as WorkbookSheet | undefined)?.tables?.find(t => t.tableId === tableId);
    const column = table?.columns[from.column - table.range.from.column];
    if (!table || column?.columnId !== columnId || !column.calculatedFormula) return;
    return { table, formula: column.calculatedFormula, last: table.range.to.row - Number(table.totals),
        origin: { row: table.range.from.row + Number(table.header), column: from.column } };
}
function retainedTemplate(template: ReturnType<typeof columnTemplate>, row: number) {
    return template && row >= template.origin.row && row <= template.last ? template : undefined;
}
// Released rows belong to the original fill, even after a smaller replacement.
// Rebind its structured references by column identity against the winning table.
function releasedSeed(item: Entry, table: WorkbookTable, sheet: string, shared: WorkbookSharedData) {
    const { calculated, data } = item;
    if (!calculated || data.kind !== "fill") return;
    const original = calculated.table, names = new Map<string, string>();
    const current = new Map(table.columns.map(column => [column.columnId, column.name]));
    for (const column of original.columns) {
        const name = current.get(column.columnId);
        if (name && name !== column.name) names.set(column.name.toLowerCase(), name);
    }
    const renamedTable = table.name !== original.name;
    if (!names.size && !renamedTable) return;
    const at = { sheet, ...data.source.from };
    let formula = data.seeds[0]!.formula!;
    if (names.size) formula = rewriteBoundFormula(formula, at, at,
        { kind: "renameColumns", table: original.name, names }, { table: original.name });
    if (renamedTable) {
        const bindings = nameBindings(shared.sheets.map(workbookSheetMetadata),
            (shared.definedNames ?? []) as unknown as WorkbookDefinedName[]);
        formula = rewriteBoundFormula(formula, at, at, { kind: "renameTable", from: original.name, to: table.name }, {
            ...bindings, table: original.name,
            isTableName: (token, owner, book) => token.toUpperCase() === original.name.toUpperCase() &&
                bindings.resolveName!(token, owner, false, book) === undefined,
        });
    }
    return formula;
}
const compare = (a: CatalogVersion, b: CatalogVersion) => a.clock - b.clock ||
    (a.opId.actor < b.opId.actor ? -1 : a.opId.actor > b.opId.actor ? 1 : a.opId.seq - b.opId.seq) || (a.ordinal ?? 0) - (b.ordinal ?? 0);
export const isRange = (op: OpEnvelope): boolean => op.payload.kind === "map-set" && op.payload.key === "range";
const key = (actor: string, seq: number) => actor + ":" + seq;
const sameRange = (a: WorkbookSheetRange, b: WorkbookSheetRange) => a.sheetId === b.sheetId && a.from.column === b.from.column &&
    a.to.column === b.to.column && a.from.row === b.from.row && a.to.row === b.to.row;
export const rangeWritesCell = (item: Entry, row: number, column: number): boolean => {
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

type ProjectionStore = Pick<ColumnarWorkbookStore, "strings" | "sheet" | "shared">;
type SourceReader = (id: string, before: CatalogVersion) => Promise<ColumnarTile>;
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
    readonly clears?: Uint8Array;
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

function newerPhysical(tile: ColumnarTile, at: number, op: CatalogVersion): boolean {
    const stamp = tile.clocks.get(at);
    if (!stamp) return false;
    const prior = stamp.source === undefined ? stamp : stamp.source &&
        { clock: stamp.source[0], actor: stamp.source[1], seq: stamp.source[2] };
    return !!prior && !winsCell(op, prior);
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
    get chunks(): readonly string[] {
        const ids = new Set<string>();
        for (const { op, calculated } of this.entries.values()) {
            ids.add(op.chunkId);
            if (calculated) ids.add(calculated.chunkId);
        }
        return [...ids];
    }
    // A loaded formula belonging to a compact column remains a projection.
    // Materializing it as an individual write would mask later undo/redo.
    calculatedFormula(id: string, tile: ColumnarTile, row: number, column: number, sheets: WorkbookSharedData["sheets"]) {
        if (!this.index.has(id)) return;
        const op = this.winner(id, row, column);
        if (!op || newerPhysical(tile, tileOffset(row, column), op)) return;
        const item = this.entries.get(key(op.opId.actor, op.opId.seq));
        const template = item && retainedTemplate(columnTemplate(item, sheets), row);
        return template && copyFormula(template.formula, template.origin, { row, column });
    }
    rebindColumns(store: ColumnarWorkbookStore, previous: WorkbookSharedData): void {
        if (!this.index.size) return;
        for (const [id, tile] of store.tiles) {
            if (!tile.formulaAstIds || !this.index.get(id)?.some(item => item.calculated &&
                columnTemplate(item, previous.sheets)?.formula !== columnTemplate(item, store.shared.sheets)?.formula)) continue;
            for (const at of tile.cachedValues!.keys()) {
                const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + (at >>> 8);
                const formula = this.calculatedFormula(id, tile, row, column, store.shared.sheets);
                if (formula) tile.formulaAstIds[at] = store.strings.intern(formula);
            }
        }
    }
    private axes = new Map<string, AxisStep[]>();
    private formulas = new Map<string, Map<number, string>>();
    private removed = new WeakMap<ColumnarTile, Uint8Array>();
    private compose = true;
    private readonly bases = new Set<string>();
    shiftTiles(): Iterable<string> { return this.axes.keys(); }
    has(id: string): boolean { return this.index.has(id) || this.axes.has(id) || this.bases.has(id); }
    hasShift(id: string): boolean { return this.axes.has(id); }
    /** Axis layers are a projection of the winning directory, never independent
     * entries in the range log. Replacing it also removes every losing layer. */
    bind(shared: WorkbookSharedData, compose: boolean): void {
        this.compose = compose;
        for (const id of this.axes.keys()) this.bases.add(id);
        this.axes = new Map();
        this.formulas = new Map();
        this.version++;
        this.cache.clear();
        this.bytes = 0;
        for (const [ordinal, step] of (shared.axisEdits ?? []).entries()) if (step.shift) {
            const layer = { ...step, shift: { ...step.shift, ordinal } };
            const ids = new Set(shared.sheets.find(s => s.sheetId === step.sheetId)?.tileIds);
            for (const at of step.shift.seeds) ids.add(workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5));
            for (const id of ids) {
                let list = this.axes.get(id);
                if (!list) this.axes.set(id, list = []);
                list.push(layer);
            }
        }
        if (!this.axes.size) return;
        for (const at of shared.formulaIndex ?? []) {
            const id = workbookTileId(at.sheetId, at.row >>> 8, at.column >>> 5);
            if (!this.axes.has(id)) continue;
            let formulas = this.formulas.get(id);
            if (!formulas) this.formulas.set(id, formulas = new Map());
            formulas.set(tileOffset(at.row, at.column), at.expression);
        }
    }
    *tileIds(): Iterable<string> {
        yield* this.axes.keys();
        for (const [id, entries] of this.index) if (!this.axes.has(id) && entries.some(entry => this.active(entry))) yield id;
    }
    private active(item: Entry, before?: CatalogVersion): boolean {
        if (before && compare(item.op, before) >= 0) return false;
        const decisions = this.toggles.get(key(item.op.opId.actor, item.op.opId.seq));
        if (decisions) for (let i = decisions.length - 1; i >= 0; i--) {
            const decision = decisions[i]!;
            if (!before || compare(decision.op, before) < 0) return decision.data.kind === "toggle" && decision.data.active;
        }
        return true;
    }
    prepare(store: ColumnarWorkbookStore, op: OpEnvelope, persisted = false): Entry {
        if (!isRange(op) || op.payload.kind !== "map-set" || op.branchId !== "main" || op.actorKind === "agent")
            throw new Error("Invalid workbook range operation.");
        const plan = decodePlan(store, op.payload.value, persisted), { data } = plan, { range } = data;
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
    fork(source = this.source): WorkbookRangeJournal {
        const journal = new WorkbookRangeJournal(source);
        for (const id of this.bases) journal.bases.add(id);
        journal.removed = this.removed;
        journal.axes = this.axes;
        journal.formulas = this.formulas;
        journal.compose = this.compose;
        for (const [id, entry] of this.entries) journal.entries.set(id, entry);
        for (const [id, layers] of this.index) journal.index.set(id, layers.slice());
        for (const [id, decisions] of this.toggles) journal.toggles.set(id, decisions.slice());
        return journal;
    }
    stage(entries: readonly Entry[], sources?: SortSources, localToggle = false): { journal: WorkbookRangeJournal; ids: Set<string> } {
        const journal = this.fork();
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
        const removed = this.axes.has(id) && this.removed.get(tile);
        const active = this.index.get(id)?.filter(item => this.active(item));
        if (!removed && !active?.length) return;
        for (let at = 0; at < tile.types.length; at++) {
            if (removed && (removed[at] || tile.types[at] || tile.styleIds[at])) { yield at; continue; }
            const row = tile.tileRow * 256 + at % 256, column = tile.tileCol * 32 + (at >>> 8);
            if (active?.some(item => rangeWritesCell(item, row, column))) yield at;
        }
    }
    winner(id: string, row: number, column: number): CatalogVersion | undefined {
        const steps = this.axes.get(id);
        let axis: CatalogVersion | undefined;
        if (steps) for (let i = steps.length - 1; i >= 0; i--) {
            const step = steps[i]!;
            if (id.startsWith(step.sheetId + ".t") && (step.axis === "row" ? row : column) >= step.index ||
                step.shift.seeds.some(at => at.row === row && at.column === column && id.startsWith(at.sheetId + ".t")) ||
                this.formulas.get(id)?.has(tileOffset(row, column))) {
                axis = step.shift;
                break;
            }
        }
        const list = this.index.get(id);
        if (list) for (let i = list.length - 1; i >= 0; i--) {
            const entry = list[i]!;
            if (this.active(entry) && rangeWritesCell(entry, row, column)) return axis && compare(axis, entry.op) > 0 ? axis : entry.op;
        }
        return axis;
    }
    private async rows(store: ProjectionStore, op: CatalogVersion, id: string, columns: number): Promise<RowBlock> {
        const cacheKey = key(op.opId.actor, op.opId.seq) + (op.ordinal === undefined ? "" : "." + op.ordinal) + "/" + id, cached = this.cache.get(cacheKey);
        if (cached) { this.cache.delete(cacheKey); this.cache.set(cacheKey, cached); return cached; }
        const pending = this.loading.get(cacheKey);
        if (pending) return pending;
        const work = this.loadRows(store, op, id, columns, cacheKey);
        this.loading.set(cacheKey, work);
        try { return await work; }
        finally { this.loading.delete(cacheKey); }
    }
    private async loadRows(store: ProjectionStore, op: CatalogVersion, id: string, columns: number, cacheKey: string): Promise<RowBlock> {
        const version = this.version, source = await this.source(id, op);
        await this.project(store, id, source, op);
        let block = packRows(source, columns);
        // A blank from an explicit clear must still delete the moved XML cell.
        // Pass its offset through subsequent axis mappings, including cold bands.
        if (this.axes.has(id)) {
            let clears = this.removed.get(source);
            const mark = (at: number) => {
                if (!source.types[at] && !source.styleIds[at]) (clears ??= new Uint8Array(source.types.length))[at] = 1;
            };
            for (const at of source.clocks.keys()) mark(at);
            if (this.index.has(id)) for (const at of this.changed(id, source)) mark(at);
            if (clears) block = { ...block, clears, bytes: block.bytes + clears.byteLength };
        }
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
    private async projectAxis(store: ProjectionStore, id: string, tile: ColumnarTile, all: AxisStep[], before?: CatalogVersion) {
        let end = all.length;
        while (end && before && compare(all[end - 1]!.shift, before) >= 0) end--;
        if (!end) return;
        const last = all[end - 1]!, local = id.startsWith(last.sheetId + ".t");
        let start = end - 1;
        // Consecutive clocks from a single writer prove there is no cell,
        // range or other directory transaction between these pure steps.
        while (this.compose && local && start && !last.shift.seeds.length) {
            const prior = all[start - 1]!, next = all[start]!;
            if (prior.sheetId !== last.sheetId || prior.shift.seeds.length ||
                prior.shift.opId.actor !== next.shift.opId.actor || prior.shift.clock + 1 !== next.shift.clock) break;
            start--;
        }
        const steps = local ? all.slice(start, end) : [], first = all[start]!.shift;
        const rows = sourceAxis(steps, "row", tile.tileRow * 256, 256);
        const cols = sourceAxis(steps, "column", tile.tileCol * 32, 32);
        const owner = id.slice(0, id.lastIndexOf(".t"));
        const bands = (positions: Int32Array, bits: number) => new Set(positions.filter(at => at >= 0).map(at => at >>> bits));
        const rowBands = bands(rows.positions, 8), blocks = new Map<number, RowBlock>();
        for (const c of bands(cols.positions, 5)) for (const r of rowBands)
            blocks.set(r * 512 + c, await this.rows(store, first, workbookTileId(owner, r, c), (c + 1) * 32));
        const removed = new Uint8Array(tile.types.length);
        this.removed.set(tile, removed);
        const formulas = !before && !this.index.has(id) ? this.formulas.get(id) : undefined;
        for (let c = 0; c < 32; c++) for (let r = 0; r < 256; r++) {
            const at = c * 256 + r;
            if (tile.types[at] || tile.styleIds[at]) removed[at] = 1;
            if (newerPhysical(tile, at, last.shift)) continue;
            const row = rows.positions[r]!, column = cols.positions[c]!;
            const block = row < 0 || column < 0 ? undefined : blocks.get((row >>> 8) * 512 + (column >>> 5));
            if (block?.clears?.[tileOffset(row, column)]) removed[at] = 1;
            const packed = block?.columns[column & 31], offset = row & 255;
            const type = !packed || rows.formats[r] || cols.formats[c] ? CellValueType.Blank : packed.types?.[offset] ?? packed.type;
            if (type === CellValueType.Formula) {
                const cell = readTileCell(block!.formulas!, tileOffset(row, column), store.strings);
                let formula = formulas?.get(at);
                if (!formula) {
                    formula = cell.formula!;
                    let from = { row, column };
                    for (const edit of steps) {
                        const name = edit.shift.name;
                        const to = { ...from, [edit.axis]: workbookShiftIndex(from[edit.axis], edit)! };
                        formula = rewriteFormula(formula, { sheet: name, ...from }, { sheet: name, ...to },
                            { kind: "axis", sheet: name, axis: edit.axis, action: edit.action, index: edit.index, count: edit.count });
                        from = to;
                    }
                }
                writeTileCell(tile, at, { ...cell, formula }, store.strings);
            } else {
                tile.types[at] = type;
                tile.numbers[at] = packed?.numbers?.[offset] ?? (type === CellValueType.Number ? packed!.first + offset * packed!.step : 0);
                tile.stringIds[at] = packed?.strings?.[offset] ?? 0;
                tile.styleIds[at] = packed?.styles?.[offset] ?? packed?.style ?? 0;
                if (tile.formulaAstIds) tile.formulaAstIds[at] = 0;
                tile.cachedValues?.delete(at);
                tile.cachedErrors?.delete(at);
            }
        }
        for (const seed of last.shift.seeds) {
            if (workbookTileId(seed.sheetId, seed.row >>> 8, seed.column >>> 5) !== id) continue;
            const at = tileOffset(seed.row, seed.column);
            if (!newerPhysical(tile, at, last.shift))
                writeTileCell(tile, at, { styleId: tile.styleIds[at]!, ...seed.cell }, store.strings);
        }
        return last.shift;
    }
    /** Project into an unpublished snapshot. No mutation of the source log,
     * per-cell clocks, or expansion of a whole-sheet edit into objects. */
    async project(store: ProjectionStore, id: string, tile: ColumnarTile, before?: CatalogVersion,
        visible?: { readonly row: number; readonly rows: number }): Promise<void> {
        const steps = this.axes.get(id);
        const axis = steps && await this.projectAxis(store, id, tile, steps, before);
        const entries = this.index.get(id);
        if (!entries) return;
        for (const item of entries) {
            if (axis && compare(item.op, axis) < 0 || !this.active(item, before)) continue;
            const { data, op, order } = item, { range } = data, sheet = data.context ?? store.sheet(range.sheetId);
            const row0 = Math.max(range.from.row, tile.tileRow * 256, visible?.row ?? 0);
            const row1 = Math.min(range.to.row, tile.tileRow * 256 + 255, visible ? visible.row + visible.rows - 1 : Infinity);
            const column0 = Math.max(range.from.column, tile.tileCol * 32), column1 = Math.min(range.to.column, tile.tileCol * 32 + 31);
            const blocks = new Map<number, RowBlock>();
            const template = columnTemplate(item, store.shared.sheets);
            const released = template && (row0 < template.origin.row || row1 > template.last)
                ? releasedSeed(item, template.table, sheet.name, store.shared) : undefined;
            if (order) {
                const sources = new Set<number>();
                for (let row = row0; row <= row1; row++) {
                    const from = order[row - range.from.row]!;
                    if (from !== row) sources.add(from >>> 8);
                }
                const list = [...sources];
                for (let i = 0; i < list.length; i += 8)
                    await Promise.all(list.slice(i, i + 8).map(async r => blocks.set(r, await this.rows(store, op, workbookTileId(sheet.sheetId, r, tile.tileCol), range.to.column + 1))));
            }
            for (let row = row0; row <= row1; row++) for (let column = column0; column <= column1; column++) {
                if (!rangeWritesCell(item, row, column)) continue;
                const at = tileOffset(row, column);
                if (newerPhysical(tile, at, op)) continue;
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
                        const retained = retainedTemplate(template, row);
                        const formula = copyFormula(retained?.formula ?? released ?? original.formula,
                            retained?.origin ?? { row: source.from.row + dr, column: source.from.column + dc }, { row, column });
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
