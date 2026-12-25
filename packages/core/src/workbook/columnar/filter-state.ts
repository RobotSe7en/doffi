import { workbookScalarValue } from "./read-view.js";
import { resolveWorkbookCellFormat } from "../cell-format.js";
import { ownWorkbookRecord } from "./owned-record.js";
import type { WorkbookResolvedValues } from "../calculated-evaluator.js";
import type { ScalarResolved } from "../scalar.js";
import type { TileScanner, TileSlice, RangeTask } from "./range-task.js";
import { BitSet } from "./bitset.js";
import { select } from "./range-statistics.js";
import { encodeWords, decodeWords } from "./range-plan.js";
import { workbookTileId } from "./types.js";
import type { WorkbookTable, WorkbookNumberFormat } from "../../contracts/workbook.js";
import type { WorkbookSheetDescriptor } from "./types.js";
import { winsCell } from "./tile-replay.js";
import { tileOffset } from "./tile.js";
import { CellValueType } from "./types.js";
import { WorkbookAutoFilterSchema } from "../../contracts/workbook-tables.js";
import type { WorkbookAutoFilter, WorkbookFilterCriterion, WorkbookSheet } from "../../contracts/workbook.js";
import { createWorkbookRowFilter } from "../filters.js";
import { matchesWorkbookCriterion } from "../scalar-criteria.js";
import { scalarBlank, scalarToNumber } from "../scalar-values.js";
import type { OpEnvelope, ItemId } from "../../kernel/types.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import type { WorkbookFilter } from "./types.js";
import type { WorkbookFormulaEngine } from "./formula-engine.js";
export function encodeFilterRows(rows: BitSet): string {
    const data = new Uint32Array(Math.ceil(rows.length / 24));
    for (const row of rows.indices()) data[Math.floor(row / 24)]! |= 1 << (row % 24);
    return encodeWords(data);
}
export function decodeFilterRows(text: string, rows: number): BitSet {
    const data = decodeWords(text, Math.ceil(rows / 24)), result = new BitSet(rows);
    for (let i = 0; i < data.length; i++) {
        let word = data[i]!;
        while (word) {
            const bit = word & -word;
            result.set(24 * i + 31 - Math.clz32(bit));
            word ^= bit;
        }
    }
    return result;
}
export interface WorkbookFilterState {
    readonly autoFilter: WorkbookAutoFilter | null;
    readonly fast?: {
        readonly column: number;
        readonly filter: WorkbookFilter;
    };
}
export interface WorkbookFilterRecord {
    readonly state: WorkbookFilterState;
    readonly opId?: ItemId;
    readonly clock?: number;
}
// Number planes stay unboxed on the fast path and in aggregate scans.
type FilterInput = number | ScalarResolved;
function scalar(value: FilterInput): ScalarResolved {
    return typeof value === "number" ? { type: "number", value } : value;
}
function numeric(value: FilterInput): number | undefined {
    if (typeof value === "number") return value;
    return "type" in value && value.type === "number" ? value.value : undefined;
}

const operators = { eq: "equal", ne: "notEqual", gt: "greaterThan", gte: "greaterThanOrEqual", lt: "lessThan", lte: "lessThanOrEqual", contains: "equal" } as const;
function valueText(filter: WorkbookFilter): string { return filter.operator === "contains" ? "*" + String(filter.value ?? "").replace(/[~*?]/g, value => "~" + value) + "*" : filter.value === null ? "" : typeof filter.value === "boolean" ? filter.value ? "TRUE" : "FALSE" : String(filter.value); }
export function validateWorkbookFilterState(state: unknown): asserts state is WorkbookFilterState {
    if (!state || typeof state !== "object" || Array.isArray(state) || Object.keys(state).some(key => !["autoFilter", "fast"].includes(key)) || !("autoFilter" in state))
        throw new Error("Invalid filter state.");
    const value = state as WorkbookFilterState;
    if (value.autoFilter !== null)
        WorkbookAutoFilterSchema.parse(value.autoFilter);
    if (value.fast) {
        const f = value.fast.filter;
        if (!Number.isInteger(value.fast.column) || value.fast.column < 0 || value.fast.column >= 16384 || !f || !Object.prototype.hasOwnProperty.call(operators, f.operator) || f.value === undefined || !(f.value === null || typeof f.value === "string" && f.value.length <= 32767 || typeof f.value === "number" && Number.isFinite(f.value) || typeof f.value === "boolean"))
            throw new Error("Invalid typed filter.");
        const column = value.autoFilter?.columns[0], criterion = column?.criterion;
        const matches = f.value === null && f.operator === "eq"
            ? criterion?.kind === "values" && criterion.blank && !criterion.values.length && !criterion.dates.length
            : criterion?.kind === "custom" && !criterion.and && criterion.tests.length === 1 &&
                criterion.tests[0]!.operator === operators[f.operator] && criterion.tests[0]!.value === valueText(f);
        if (value.autoFilter?.columns.length !== 1 || column?.column !== value.fast.column || !matches)
            throw new Error("Fast filter and native criterion disagree.");
    }
    if (value.autoFilter) {
        const range = value.autoFilter.range;
        if (range.from.row > range.to.row || range.from.column > range.to.column || value.autoFilter.columns.some((column, index, columns) => column.column < range.from.column || column.column > range.to.column || columns.slice(0, index).some(previous => previous.column === column.column)))
            throw new Error("Invalid native filter range.");
    }
}
export function createWorkbookFilterState(store: ColumnarWorkbookStore, sheetId: string, column: number, filter: WorkbookFilter, previous: WorkbookAutoFilter | null): WorkbookFilterState {
    const sheet = store.sheet(sheetId), range = previous?.range ?? { from: { row: 0, column: 0 }, to: { row: Math.max(0, sheet.rowCount - 1), column: Math.max(0, sheet.columnCount - 1, column) } };
    if (column < range.from.column || column > range.to.column)
        throw new Error("Filter column lies outside its worksheet filter range.");
    const criterion: WorkbookFilterCriterion = filter.value === null && filter.operator === "eq" ? { kind: "values", blank: true, values: [], dates: [] } : { kind: "custom", and: false, tests: [{ operator: operators[filter.operator], value: valueText(filter) }] };
    const columns = [...previous?.columns ?? []].filter(value => value.column !== column);
    columns.push({ column, hiddenButton: false, showButton: true, criterion });
    columns.sort((a, b) => a.column - b.column);
    const autoFilter: WorkbookAutoFilter = { range, columns };
    const state = { autoFilter, ...columns.length === 1 ? { fast: { column, filter: { ...filter } } } : {} };
    validateWorkbookFilterState(state);
    return state;
}
/** One LWW worksheet filter value; the bitmap is derived and never serialized as cell nodes. */
export class WorkbookFilterEngine {
    private readonly records = new Map<string, WorkbookFilterRecord>();
    constructor(private readonly store: ColumnarWorkbookStore, private readonly formulas: WorkbookFormulaEngine,
        private readonly readSlice: (sheetId: string, slice: TileSlice, task: RangeTask) => Promise<WorkbookResolvedValues>) {
        for (const [sheetId, record] of Object.entries(store.shared.filterOverrides ?? {})) {
            const sheet = store.sheet(sheetId);
            validateWorkbookFilterState(record.state);
            if (sheet.filteredRowMask !== undefined) this.publish(sheetId, decodeFilterRows(sheet.filteredRowMask, sheet.rowCount));
            this.records.set(sheetId, ownWorkbookRecord(record));
            this.formulas.updateAutoFilter(sheetId, record.state.autoFilter);
        }
    }
    snapshotSheet(sheet: WorkbookSheetDescriptor): WorkbookSheetDescriptor {
        return this.records.has(sheet.sheetId) ? { ...sheet, filteredRowMask: encodeFilterRows(this.store.filteredRows.get(sheet.sheetId)!) } : sheet;
    }
    effective(sheetId: string): WorkbookFilterState { const source = this.store.sheet(sheetId).metadata as unknown as WorkbookSheet | undefined; return this.records.get(sheetId)?.state ?? { autoFilter: source?.autoFilter ?? null }; }
    record(sheetId: string): WorkbookFilterRecord | undefined { const value = this.records.get(sheetId); return value ? ownWorkbookRecord(value) : undefined; }
    snapshot(): Readonly<Record<string, WorkbookFilterRecord>> { return Object.fromEntries([...this.records].map(([id, value]) => [id, ownWorkbookRecord(value)])); }
    wins(sheetId: string, op: OpEnvelope, previous = this.records.get(sheetId)): boolean {
        return !previous?.opId || previous.clock === undefined || winsCell(op, { clock: previous.clock, ...previous.opId });
    }
    apply(sheetId: string, state: WorkbookFilterState, op: OpEnvelope): void {
        if (!this.wins(sheetId, op)) return;
        this.records.set(sheetId, { state: ownWorkbookRecord(state), opId: { ...op.opId }, clock: op.clock });
        this.formulas.updateAutoFilter(sheetId, state.autoFilter);
        this.store.revision++;
    }
    private predicate(sheetId: string, state = this.effective(sheetId), source?: "single" | WorkbookResolvedValues): (row: number, value?: FilterInput) => boolean {
        // A later tile load must not overwrite a prepared bitmap with an
        // imported cache. Incremental refresh uses only published formulas.
        const read = (row: number, column: number): ScalarResolved => {
            if (source && source !== "single") return source.read(sheetId, row, column);
            const cell = this.store.getCell(sheetId, row, column);
            if (cell.formula && this.formulas.cacheState({ sheetId, row, column }, cell) !== "valid")
                return { kind: "unavailable", reason: "calculation-required" };
            return workbookScalarValue(cell);
        };
        const metadataSource = this.store.sheet(sheetId).metadata as unknown as WorkbookSheet | undefined, filter = state.autoFilter, fast = state.fast, hasTables = metadataSource?.tables?.some(table => table.autoFilter?.columns.some(column => column.criterion));
        if (fast && !hasTables && filter) {
            const descriptor = fast.filter, target = scalarToNumber({ type: "text", value: valueText(descriptor) }), operator = descriptor.operator, criterion = { type: "text" as const, value: ({ eq: "=", ne: "<>", gt: ">", gte: ">=", lt: "<", lte: "<=", contains: "=" }[operator]) + valueText(descriptor) };
            return (row, value) => {
                if (row <= filter.range.from.row || row > filter.range.to.row)
                    return true;
                const current = value === undefined ? read(row, fast.column) : value;
                const v = numeric(current);
                if (typeof v === "number" && typeof target === "number") {
                    return operator === "eq" ? v === target : operator === "ne" ? v !== target : operator === "gt" ? v > target : operator === "gte" ? v >= target : operator === "lt" ? v < target : operator === "lte" ? v <= target : false;
                }
                const input = scalar(current);
                return "type" in input ? matchesWorkbookCriterion(input, criterion, () => { }) : !this.store.filteredRows.get(sheetId)!.get(row);
            };
        }
        const current = this.formulas.workbook.sheets.find(s => s.sheetId === sheetId)!;
        const { autoFilter: _filter, tables, ...base } = current;
        const metadata = { ...base, ...(filter ? { autoFilter: filter } : {}), ...(source !== "single" && tables ? { tables } : {}) };
        const formats = new Map(((this.store.shared.numberFormats ?? []) as unknown as WorkbookNumberFormat[]).map(format => [format.formatId, format]));
        let sample: ScalarResolved | undefined;
        const rowFilter = createWorkbookRowFilter(metadata, { dateSystem: this.store.shared.dateSystem,
            read: at => sample ?? read(at.row, at.column), display: (_at, value) => {
                if (value.type === "blank")
                    return "";
                if (value.type === "boolean" || value.type === "error")
                    return String(value.value);
                const style = this.store.styles.get(this.store.getCell(_at.sheetId, _at.row, _at.column).styleId ?? 0) as { numberFormatId?: string } | null;
                const formatId = style?.numberFormatId ?? resolveWorkbookCellFormat(current, _at).numberFormatId;
                const display = this.formulas.formatter.format(value.value, formats.get(formatId ?? ""));
                return display.kind === "parts" ? display.parts.map(part => "text" in part ? part.text : "").join("") : undefined;
            }, stored: function* (area) {
                for (let row = area.from.row; row <= area.to.row; row++)
                    for (let column = area.from.column; column <= area.to.column; column++)
                        yield { sheetId: area.sheetId, row, column };
            }, step() { } });
        return (row, value) => {
            sample = value === undefined ? undefined : scalar(value);
            const hidden = rowFilter(row);
            if (typeof hidden !== "boolean")
                return !this.store.filteredRows.get(sheetId)!.get(row);
            return !hidden;
        };
    }
    private async threshold(sheetId: string, filter: WorkbookAutoFilter, column: number, rule: WorkbookFilterCriterion,
        scan: TileScanner, task: RangeTask): Promise<((value: number | undefined) => boolean) | undefined> {
        if (rule.kind !== "top" && !(rule.kind === "dynamic" && (rule.type === "aboveAverage" || rule.type === "belowAverage"))) return undefined;
        const area = { sheetId, from: { row: filter.range.from.row + 1, column }, to: { row: filter.range.to.row, column } };
        if (area.from.row > area.to.row) return () => false;
        const values = new Float64Array(area.to.row - area.from.row + 1);
        let count = 0, maximum = 0;
        for await (const part of scan(area, task)) {
            const { tile, row, endRow } = part;
            if (!tile) continue;
            const resolved = tile.formulaAstIds ? await this.readSlice(sheetId, part, task) : undefined;
            for (let i = row; i < endRow; i++) {
                const at = tileOffset(i, column), type = tile.types[at];
                const value = type === CellValueType.Number ? tile.numbers[at] : type === CellValueType.Formula ? resolved!.number(sheetId, i, column) : undefined;
                if (typeof value === "number") { values[count++] = value; maximum = Math.max(maximum, Math.abs(value)); }
            }
        }
        if (!count) return () => false;
        if (rule.kind === "top") {
            const n = Math.min(count, Math.max(1, rule.percent ? Math.ceil(count * rule.count / 100) : Math.floor(rule.count)));
            const bound = await select(values, count, rule.top ? count - n : n - 1, task);
            return value => typeof value === "number" && (rule.top ? value >= bound : value <= bound);
        }
        let total = 0;
        for (let i = 0; maximum && i < count; i++) {
            total += values[i]! / maximum / count;
            if (i % 16384 === 0) await task.checkpoint();
        }
        const mean = maximum * total;
        return value => typeof value === "number" && (rule.type === "aboveAverage" ? value > mean : value < mean);
    }
    async prepare(sheetId: string, state: WorkbookFilterState, scan: TileScanner, task: RangeTask, tables?: readonly WorkbookTable[]): Promise<BitSet> {
        const sheet = this.store.sheet(sheetId), source = sheet.metadata as unknown as WorkbookSheet | undefined;
        const bitmap = new BitSet(sheet.rowCount);
        const filters = [state.autoFilter, ...(tables ?? source?.tables ?? []).map(table => table.autoFilter)].filter((item): item is WorkbookAutoFilter => !!item);
        for (const filter of filters) for (const entry of filter.columns) {
            const { column, criterion } = entry;
            if (!criterion || filter.range.to.row <= filter.range.from.row) continue;
            const area = { sheetId, from: { row: filter.range.from.row + 1, column }, to: { row: Math.min(sheet.rowCount - 1, filter.range.to.row), column } };
            if (area.from.row > area.to.row) continue;
            const fast = state.fast && filters.length === 1;
            const bound = fast ? undefined : await this.threshold(sheetId, filter, column, criterion, scan, task);
            const matches = fast ? this.predicate(sheetId, state) : this.predicate(sheetId, { autoFilter: { ...filter, columns: [entry] } }, "single");
            for await (const part of scan(area, task)) {
                const { tile, row, endRow } = part;
                const resolved = tile?.formulaAstIds ? await this.readSlice(sheetId, part, task) : undefined;
                for (let r = row; r < endRow; r++) {
                    const at = tileOffset(r, column), type = tile?.types[at];
                    let value: FilterInput;
                    if (!tile || !type) value = scalarBlank;
                    else if (type === CellValueType.Number) value = tile.numbers[at]!;
                    else if (type === CellValueType.Formula) value = resolved!.read(sheetId, r, column);
                    else if (type === CellValueType.Boolean) value = { type: "boolean", value: !!tile.numbers[at] };
                    else value = workbookScalarValue({ value: this.store.strings.get(tile.stringIds[at]!), error: type === CellValueType.Error });
                    if (!(bound ? bound(numeric(value)) : matches(r, value))) bitmap.set(r);
                }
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
    updateAll(sheetId: string): void {
        const matches = this.predicate(sheetId, this.effective(sheetId), this.formulas.currentValues()), rows = this.store.sheet(sheetId).rowCount;
        for (let row = 0; row < rows; row++) this.store.setRowFiltered(sheetId, row, !matches(row));
    }
    private canRefresh(sheetId: string, tileRow: number): boolean {
        if (!this.records.has(sheetId)) return false;
        const metadata = this.store.sheet(sheetId).metadata as unknown as WorkbookSheet | undefined;
        const filters = [this.effective(sheetId).autoFilter, ...(metadata?.tables ?? []).map(table => table.autoFilter)];
        // Never treat an evicted filter key as an empty cell. Aggregate
        // criteria require an explicit reapply across their complete scope.
        return filters.every(filter => !filter || filter.columns.every(({ column, criterion }) =>
            !criterion || ((criterion.kind !== "top" && criterion.kind !== "dynamic") &&
                this.store.tiles.has(workbookTileId(sheetId, tileRow, column >>> 5)))));
    }
    updateTile(sheetId: string, tileRow: number): void {
        if (!this.canRefresh(sheetId, tileRow)) return;
        const predicate = this.predicate(sheetId);
        for (let row = tileRow * 256; row < Math.min((tileRow + 1) * 256, this.store.sheet(sheetId).rowCount); row++)
            this.store.setRowFiltered(sheetId, row, !predicate(row));
    }
    updateRows(sheetId: string, rows: readonly number[]): void {
        if (!this.records.has(sheetId)) return;
        const predicate = this.predicate(sheetId);
        for (const row of rows)
            if (row < this.store.sheet(sheetId).rowCount && this.canRefresh(sheetId, row >>> 8))
                this.store.setRowFiltered(sheetId, row, !predicate(row));
    }
}
