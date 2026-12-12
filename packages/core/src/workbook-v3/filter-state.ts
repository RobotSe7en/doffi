import type { TileScanner, RangeTask } from "./range-task.js";
import { BitSet } from "./bitset.js";
import { tileOffset } from "./tile.js";
import { CellValueType } from "./types.js";
import { WorkbookAutoFilterSchema } from "../contracts/workbook-tables.js";
import type { WorkbookAutoFilter, WorkbookFilterCriterion, WorkbookSheet, WorkbookValue } from "../contracts/workbook.js";
import { createWorkbookRowFilter } from "../workbook/filters.js";
import { matchesWorkbookCriterion } from "../workbook/scalar-criteria.js";
import { scalarToNumber } from "../workbook/scalar-values.js";
import type { OpEnvelope, ItemId } from "../kernel/types.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookV3Filter, WorkbookCellValue } from "./types.js";
import type { WorkbookFormulaBridge } from "./formula-bridge.js";
export interface WorkbookV3FilterState {
    readonly autoFilter: WorkbookAutoFilter | null;
    readonly fast?: {
        readonly column: number;
        readonly filter: WorkbookV3Filter;
    };
}
export interface WorkbookV3FilterRecord {
    readonly state: WorkbookV3FilterState;
    readonly opId?: ItemId;
    readonly clock?: number;
}
const operators = { eq: "equal", ne: "notEqual", gt: "greaterThan", gte: "greaterThanOrEqual", lt: "lessThan", lte: "lessThanOrEqual", contains: "equal" } as const;
function valueText(filter: WorkbookV3Filter): string { return filter.operator === "contains" ? "*" + String(filter.value ?? "").replace(/[~*?]/g, value => "~" + value) + "*" : filter.value === null ? "" : typeof filter.value === "boolean" ? filter.value ? "TRUE" : "FALSE" : String(filter.value); }
export function validateV3FilterState(state: unknown): asserts state is WorkbookV3FilterState {
    if (!state || typeof state !== "object" || Array.isArray(state) || Object.keys(state).some(key => !["autoFilter", "fast"].includes(key)) || !("autoFilter" in state))
        throw new Error("Invalid filter state.");
    const value = state as WorkbookV3FilterState;
    if (value.autoFilter !== null)
        WorkbookAutoFilterSchema.parse(value.autoFilter);
    if (value.fast) {
        const f = value.fast.filter;
        if (!Number.isInteger(value.fast.column) || value.fast.column < 0 || value.fast.column >= 16384 || !f || !Object.prototype.hasOwnProperty.call(operators, f.operator) || f.value === undefined || !(f.value === null || typeof f.value === "string" && f.value.length <= 32767 || typeof f.value === "number" && Number.isFinite(f.value) || typeof f.value === "boolean"))
            throw new Error("Invalid typed filter.");
        const criterion: WorkbookFilterCriterion = f.value === null && f.operator === "eq" ? { kind: "values", blank: true, values: [], dates: [] } : { kind: "custom", and: false, tests: [{ operator: operators[f.operator], value: valueText(f) }] };
        if (!value.autoFilter || value.autoFilter.columns.length !== 1 || value.autoFilter.columns[0]!.column !== value.fast.column || JSON.stringify(WorkbookAutoFilterSchema.parse(value.autoFilter).columns[0]!.criterion) !== JSON.stringify(criterion))
            throw new Error("Fast filter and native criterion disagree.");
    }
    if (value.autoFilter) {
        const range = value.autoFilter.range;
        if (range.from.row > range.to.row || range.from.column > range.to.column || value.autoFilter.columns.some((column, index, columns) => column.column < range.from.column || column.column > range.to.column || columns.slice(0, index).some(previous => previous.column === column.column)))
            throw new Error("Invalid native filter range.");
    }
}
export function createV3FilterState(store: ColumnarWorkbookStore, sheetId: string, column: number, filter: WorkbookV3Filter, previous: WorkbookAutoFilter | null): WorkbookV3FilterState {
    const sheet = store.sheet(sheetId), range = previous?.range ?? { from: { row: 0, column: 0 }, to: { row: Math.max(0, sheet.rowCount - 1), column: Math.max(0, sheet.columnCount - 1, column) } };
    if (column < range.from.column || column > range.to.column)
        throw new Error("Filter column lies outside its worksheet filter range.");
    const criterion: WorkbookFilterCriterion = filter.value === null && filter.operator === "eq" ? { kind: "values", blank: true, values: [], dates: [] } : { kind: "custom", and: false, tests: [{ operator: operators[filter.operator], value: valueText(filter) }] };
    const columns = [...previous?.columns ?? []].filter(value => value.column !== column);
    columns.push({ column, hiddenButton: false, showButton: true, criterion });
    columns.sort((a, b) => a.column - b.column);
    const autoFilter: WorkbookAutoFilter = { range, columns };
    const state = { autoFilter, ...columns.length === 1 ? { fast: { column, filter: { ...filter } } } : {} };
    validateV3FilterState(state);
    return state;
}
const scalar = (value: WorkbookCellValue, error = false): WorkbookValue => value === null ? { type: "blank" } : error ? { type: "error", value: value as "#REF!" } : typeof value === "number" ? { type: "number", value } : typeof value === "boolean" ? { type: "boolean", value } : { type: "text", value };
/** One LWW worksheet filter value; the bitmap is derived and never serialized as cell nodes. */
export class WorkbookFilterState {
    private readonly records = new Map<string, WorkbookV3FilterRecord>();
    constructor(private readonly store: ColumnarWorkbookStore, private readonly formulas: WorkbookFormulaBridge) {
        for (const [sheetId, record] of Object.entries(store.shared.filterOverrides ?? {})) {
            store.sheet(sheetId);
            validateV3FilterState(record.state);
            this.records.set(sheetId, JSON.parse(JSON.stringify(record)) as WorkbookV3FilterRecord);
            this.formulas.updateAutoFilter(sheetId, record.state.autoFilter);
        }
    }
    effective(sheetId: string): WorkbookV3FilterState { const source = this.store.sheet(sheetId).metadata as unknown as WorkbookSheet | undefined; return this.records.get(sheetId)?.state ?? { autoFilter: source?.autoFilter ?? null }; }
    record(sheetId: string): WorkbookV3FilterRecord | undefined { const value = this.records.get(sheetId); return value ? JSON.parse(JSON.stringify(value)) as WorkbookV3FilterRecord : undefined; }
    snapshot(): Readonly<Record<string, WorkbookV3FilterRecord>> { return Object.fromEntries([...this.records].map(([id, value]) => [id, JSON.parse(JSON.stringify(value)) as WorkbookV3FilterRecord])); }
    apply(sheetId: string, state: WorkbookV3FilterState, op: OpEnvelope): void {
        const old = this.records.get(sheetId);
        if (old?.opId && old.clock !== undefined && (old.clock > op.clock || old.clock === op.clock && (old.opId.actor > op.opId.actor || old.opId.actor === op.opId.actor && old.opId.seq >= op.opId.seq)))
            return;
        this.records.set(sheetId, { state: JSON.parse(JSON.stringify(state)) as WorkbookV3FilterState, opId: { ...op.opId }, clock: op.clock });
        this.formulas.updateAutoFilter(sheetId, state.autoFilter);
        this.store.revision++;
    }
    private predicate(sheetId: string, state = this.effective(sheetId)): (row: number, value?: WorkbookCellValue) => boolean {
        const sheet = this.store.sheet(sheetId), source = sheet.metadata as unknown as WorkbookSheet | undefined, filter = state.autoFilter, fast = state.fast, hasTables = source?.tables?.some(table => table.autoFilter?.columns.some(column => column.criterion));
        if (fast && !hasTables && filter) {
            const descriptor = fast.filter, target = scalarToNumber({ type: "text", value: valueText(descriptor) }), operator = descriptor.operator, criterion = { type: "text" as const, value: ({ eq: "=", ne: "<>", gt: ">", gte: ">=", lt: "<", lte: "<=", contains: "=" }[operator]) + valueText(descriptor) };
            return (row, value) => {
                if (row <= filter.range.from.row || row > filter.range.to.row)
                    return true;
                const v = value === undefined ? this.store.getCell(sheetId, row, fast.column).value : value;
                if (typeof v === "number" && typeof target === "number") {
                    return operator === "eq" ? v === target : operator === "ne" ? v !== target : operator === "gt" ? v > target : operator === "gte" ? v >= target : operator === "lt" ? v < target : operator === "lte" ? v <= target : false;
                }
                return matchesWorkbookCriterion(scalar(v), criterion, () => { });
            };
        }
        const metadata = { sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: 15, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...source, ...filter ? { autoFilter: filter } : { autoFilter: undefined } } as WorkbookSheet;
        delete (metadata as {
            autoFilter?: WorkbookAutoFilter;
        }).autoFilter;
        if (filter)
            metadata.autoFilter = filter;
        const rowFilter = createWorkbookRowFilter(metadata, { dateSystem: this.store.shared.dateSystem, read: at => { const value = this.store.getCell(at.sheetId, at.row, at.column); return scalar(value.value, value.error); }, display: (_at, value) => {
                if (value.type === "blank")
                    return "";
                if (value.type === "boolean" || value.type === "error")
                    return String(value.value);
                const display = this.formulas.formatter.format(value.value);
                return display.kind === "parts" ? display.parts.map(part => "text" in part ? part.text : "").join("") : undefined;
            }, stored: function* (area) {
                for (let row = area.from.row; row <= area.to.row; row++)
                    for (let column = area.from.column; column <= area.to.column; column++)
                        yield { sheetId: area.sheetId, row, column };
            }, step() { } });
        return row => {
            const hidden = rowFilter(row);
            if (typeof hidden !== "boolean")
                return !this.store.filteredRows.get(sheetId)!.get(row);
            return !hidden;
        };
    }
    async prepare(sheetId: string, state: WorkbookV3FilterState, scan: TileScanner, task: RangeTask): Promise<BitSet | undefined> {
        const sheet = this.store.sheet(sheetId), source = sheet.metadata as unknown as WorkbookSheet | undefined;
        if (source?.tables?.some(table => table.autoFilter?.columns.some(column => column.criterion))) return undefined;
        const bitmap = new BitSet(sheet.rowCount);
        if (!state.autoFilter?.columns.length) return bitmap;
        if (!state.fast) return undefined;
        const column = state.fast.column, matches = this.predicate(sheetId, state);
        const area = { sheetId, from: { row: 0, column }, to: { row: sheet.rowCount - 1, column } };
        for await (const { tile, row, endRow } of scan(area, task)) {
            for (let r = row; r < endRow; r++) {
                const at = tileOffset(r, column), type = tile?.types[at];
                const value = !tile || !type ? null : type === CellValueType.Number ? tile.numbers[at]! :
                    type === CellValueType.Boolean ? !!tile.numbers[at] : type === CellValueType.Formula ?
                    tile.cachedValues?.get(at) ?? null : this.store.strings.get(tile.stringIds[at]!);
                if (!matches(r, value)) bitmap.set(r);
            }
        }
        return bitmap;
    }
    publish(sheetId: string, bitmap: BitSet): void {
        const old = this.store.filteredRows.get(sheetId)!;
        for (let i = 0; i < bitmap.words.length; i++) {
            let changed = old.words[i]! ^ bitmap.words[i]!;
            while (changed) {
                const bit = changed & -changed, row = i * 32 + 31 - Math.clz32(bit);
                this.store.setRowFiltered(sheetId, row, bitmap.get(row));
                changed &= changed - 1;
            }
        }
    }
    updateAll(sheetId: string): Uint32Array { const state = this.effective(sheetId), column = state.fast?.column ?? state.autoFilter?.columns[0]?.column ?? 0, predicate = this.predicate(sheetId); this.store.filterRows(sheetId, column, (value, row) => predicate(row, value)); return this.store.filteredRows.get(sheetId)!.words.slice(); }
    updateTile(sheetId: string, tileRow: number): void {
        if (!this.records.has(sheetId))
            return;
        const predicate = this.predicate(sheetId);
        for (let row = tileRow * 256; row < Math.min((tileRow + 1) * 256, this.store.sheet(sheetId).rowCount); row++)
            this.store.setRowFiltered(sheetId, row, !predicate(row));
    }
    updateRows(sheetId: string, rows: readonly number[]): void {
        if (!this.records.has(sheetId))
            return;
        const predicate = this.predicate(sheetId);
        for (const row of rows)
            if (row < this.store.sheet(sheetId).rowCount)
                this.store.setRowFiltered(sheetId, row, !predicate(row));
    }
}
