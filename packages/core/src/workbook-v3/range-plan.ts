import { decodeText } from "../document/package.js";
import { z } from "zod";
import { DocumentError } from "../errors.js";
import { parseFormula } from "../workbook/formula.js";
import type { WorkbookCell, WorkbookSheetRange, ColumnarTile } from "./types.js";
import { checkWorkbookCell, CellValueType } from "./types.js";
import type { WorkbookV3FillOptions } from "./fill.js";
import { checkRange } from "./range-task.js";
import type { RangeTask, TileScanner } from "./range-task.js";
import type { ColumnarWorkbookStore } from "./columnar-store.js";
import { readTileCell, tileOffset } from "./tile.js";

// A row index needs at most 20 bits. Four ASCII symbols encode one index
// or 24 match bits without building a JSON array of 500,000 numbers.
const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
const reverse = new Int16Array(128).fill(-1);
for (let i = 0; i < alphabet.length; i++) reverse[alphabet.charCodeAt(i)] = i;
export function encodeWords(values: Uint32Array): string {
    // The alphabet is ASCII. Decode once instead of spreading thousands
    // of typed arrays into temporary argument lists on the input thread.
    const codes = new Uint8Array(values.length * 4);
    for (let i = 0; i < values.length; i++) {
        const v = values[i]!;
        for (let k = 0; k < 4; k++) codes[4 * i + k] = alphabet.charCodeAt(v >>> (k * 6) & 63);
    }
    return decodeText(codes);
}
export function decodeWords(value: string, n: number): Uint32Array {
    if (value.length !== n * 4) throw new Error("Invalid workbook batch length.");
    const words = new Uint32Array(n);
    for (let i = 0; i < n; i++) {
        let v = 0;
        for (let k = 0; k < 4; k++) {
            const code = reverse[value.charCodeAt(i * 4 + k)] ?? -1;
            if (code < 0) throw new Error("Invalid workbook batch encoding.");
            v |= code << (k * 6);
        }
        words[i] = v;
    }
    return words;
}

const point = z.strictObject({ row: z.number().int().nonnegative(), column: z.number().int().nonnegative() });
const range = z.strictObject({ sheetId: z.string(), from: point, to: point });
const query = z.strictObject({
    text: z.string().min(1).max(32767), in: z.enum(["values", "formulas"]).optional(),
    matchCase: z.boolean().optional(), wholeCell: z.boolean().optional(),
});
export type WorkbookFindQuery = z.infer<typeof query>;
export interface WorkbookFindPage {
    /** Pairs of zero-based row and column numbers in tile order. */
    readonly coordinates: Uint32Array;
    readonly next?: number;
    readonly values?: readonly WorkbookCell["value"][];
}
export interface WorkbookFindOptions { readonly start?: number; readonly limit?: number; readonly includeValues?: boolean }
const fillOptions = z.strictObject({ axis: z.enum(["row", "column"]), format: z.enum(["source", "preserve", "formatsOnly"]), mode: z.enum(["copy", "series"]) });
const context = z.strictObject({
    sheetId: z.string(), name: z.string(), rowCount: z.number().int().min(0).max(1048576),
    columnCount: z.number().int().min(0).max(16384), styles: z.number().int().positive(),
}).optional();
const plan = z.discriminatedUnion("kind", [
    z.strictObject({ context, kind: z.literal("sort"), range, rows: z.string() }),
    z.strictObject({ context, kind: z.literal("replace"), range, query, replacement: z.string().max(32767), matches: z.string() }),
    z.strictObject({ context, kind: z.literal("fill"), range, source: range, options: fillOptions,
        seeds: z.array(z.custom<WorkbookCell>()).max(65536) }),
    z.strictObject({ context, kind: z.literal("toggle"), range, target: z.number().int().positive(), active: z.boolean() }),
]);
export type RangePlan = z.infer<typeof plan>;
export const widthOf = (area: WorkbookSheetRange): number => area.to.column - area.from.column + 1;
export const sizeOf = (area: WorkbookSheetRange): number => widthOf(area) * (area.to.row - area.from.row + 1);
export const indexOf = (area: WorkbookSheetRange, row: number, column: number): number =>
    (row - area.from.row) * widthOf(area) + column - area.from.column;
export const covers = (area: WorkbookSheetRange, row: number, column: number): boolean =>
    row >= area.from.row && row <= area.to.row && column >= area.from.column && column <= area.to.column;

export function decodePlan(store: ColumnarWorkbookStore, value: unknown, persisted = false) {
    const data = plan.parse(value);
    let bounds = data.context;
    const edits = store.shared.axisEdits;
    if (!bounds && persisted && edits?.length) {
        // Pre-context journals did not stamp their axis edits. Bound these
        // saved ranges by the largest extent in the sheet's recorded history.
        const sheet = store.sheet(data.range.sheetId);
        const size = { rowCount: sheet.rowCount, columnCount: sheet.columnCount };
        bounds = { ...size, sheetId: sheet.sheetId, name: sheet.name, styles: store.styles.size };
        for (let i = edits.length - 1; i >= 0; i--) {
            const edit = edits[i]!;
            if (edit.sheetId !== sheet.sheetId) continue;
            const field = edit.axis === "row" ? "rowCount" : "columnCount";
            size[field] += edit.action === "delete" ? edit.count : -edit.count;
            bounds[field] = Math.max(bounds[field], size[field]);
        }
    }
    if (bounds && bounds.sheetId !== data.range.sheetId) throw new Error("Invalid range context.");
    const area = checkRange(store, data.range, data.kind === "sort" || data.kind === "toggle", bounds);
    let order: Uint32Array | undefined, matches: Uint32Array | undefined;
    if (data.kind === "sort") {
        const n = area.to.row - area.from.row + 1, seen = new Uint8Array(n);
        order = decodeWords(data.rows, n);
        for (const row of order) {
            const at = row - area.from.row;
            if (at < 0 || at >= n || seen[at]) throw new Error("Invalid workbook row permutation.");
            seen[at] = 1;
        }
    } else if (data.kind === "replace") {
        matches = decodeWords(data.matches, Math.ceil(sizeOf(area) / 24));
        const tail = sizeOf(area) % 24;
        if (tail && matches[matches.length - 1]! >>> tail) throw new Error("Replacement mask exceeds its range.");
    } else if (data.kind === "fill") {
        const from = checkRange(store, data.source, false, bounds);
        if (from.sheetId !== area.sheetId || sizeOf(from) !== data.seeds.length) throw new Error("Invalid fill template.");
        for (const [i, cell] of data.seeds.entries()) {
            checkWorkbookCell(cell);
            if ((cell.styleId ?? 0) >= (bounds?.styles ?? store.styles.size)) throw new Error("Unknown style ID.");
            if (cell.formula) parseFormula(cell.formula, { row: from.from.row + Math.floor(i / widthOf(from)), column: from.from.column + i % widthOf(from) });
        }
        if (data.options.mode === "series") {
            const axis = data.options.axis, other = axis === "row" ? "column" : "row";
            if (from.from[other] !== from.to[other] || from.from[other] !== area.from[other] || from.to[other] !== area.to[other])
                throw new Error("Invalid workbook series scope.");
            const base = Number(data.seeds[0]!.value), step = data.seeds.length > 1 ? Number(data.seeds[1]!.value) - base : 1;
            if (!Number.isFinite(step) || data.seeds.some(({ value, formula }, i) => typeof value !== "number" || formula !== undefined ||
                Math.abs(value - (base + step * i)) > Number.EPSILON * 16 * Math.max(1, Math.abs(value), Math.abs(base), Math.abs(step * i))) ||
                [area.from, area.to].some(at => !Number.isFinite(base + (at[axis] - from.from[axis]) * step)))
                throw new DocumentError("InvalidOperation", "填充种子不构成有限等差数列。");
        }
    }
    return { data, order, matches };
}
export type DecodedPlan = ReturnType<typeof decodePlan>;

export async function prepareFill(store: ColumnarWorkbookStore, source: WorkbookSheetRange, target: WorkbookSheetRange, options: WorkbookV3FillOptions,
    scan: TileScanner, task: RangeTask): Promise<RangePlan> {
    if (sizeOf(source) > 65536) throw new DocumentError("ResourceLimitExceeded", "Fill template exceeds its compact seed budget.");
    const seeds = new Array<WorkbookCell>(sizeOf(source));
    for await (const part of scan(source, task)) {
        for (let row = part.row; row < part.endRow; row++)
            for (let column = part.column; column < part.endColumn; column++)
                seeds[indexOf(source, row, column)] = part.tile ? readTileCell(part.tile, tileOffset(row, column), store.strings) : { value: null };
    }
    return { kind: "fill", range: target, source, options, seeds };
}

/** Literal replacement. Never interpret user input as a regular expression
 * or replacement pattern. */
export function matcher(input: WorkbookFindQuery) {
    const search = query.parse(input);
    const target = search.matchCase ? search.text : search.text.toLowerCase();
    const cached = new Map<number, boolean>();
    function matches(text: string): boolean {
        const value = search.matchCase ? text : text.toLowerCase();
        return search.wholeCell ? value === target : value.includes(target);
    }
    function test(store: ColumnarWorkbookStore, tile: ColumnarTile, at: number): boolean {
        const type = tile.types[at]!;
        if (type === CellValueType.Blank || search.in === "formulas" && type !== CellValueType.Formula) return false;
        if (type === CellValueType.Number) return matches(String(tile.numbers[at]));
        if (type === CellValueType.Boolean) return matches(tile.numbers[at] ? "TRUE" : "FALSE");
        if (type === CellValueType.Formula && search.in !== "formulas") {
            const value = tile.cachedValues?.get(at);
            return value != null && matches(typeof value === "boolean" ? value ? "TRUE" : "FALSE" : String(value));
        }
        const id = type === CellValueType.Formula ? tile.formulaAstIds![at]! : tile.stringIds[at]!;
        let result = cached.get(id);
        if (result === undefined) {
            result = matches(store.strings.get(id));
            if (cached.size < 4096) cached.set(id, result);
        }
        return result;
    }
    function replace(cell: WorkbookCell, replacement: string): WorkbookCell {
        const formula = search.in === "formulas";
        const original = formula ? cell.formula : typeof cell.value === "boolean" ? cell.value ? "TRUE" : "FALSE" : String(cell.value ?? "");
        if (!original || !matches(original)) return cell;
        const key = search.matchCase ? original : original.toLowerCase();
        let value = "", start = 0;
        for (let next = key.indexOf(target); next !== -1; next = key.indexOf(target, start)) {
            value += original.slice(start, next) + replacement;
            if (value.length > 32767) throw new Error("Replacement exceeds Excel cell length.");
            start = next + target.length;
        }
        value += original.slice(start);
        const styleId = cell.styleId ?? 0;
        return formula ? { formula: value, value: null, styleId } :
            { value: !value.length ? null : typeof cell.value === "number" && value.trim() && Number.isFinite(Number(value)) ? Number(value) : value, styleId };
    }
    return { test, replace };
}

export async function scanMatches(store: ColumnarWorkbookStore, area: WorkbookSheetRange, input: WorkbookFindQuery, options: WorkbookFindOptions,
    task: RangeTask, scan: TileScanner, replacement?: string): Promise<{ page: WorkbookFindPage; count: number; plan?: RangePlan }> {
    const match = matcher(input), start = options.start ?? 0, limit = options.limit ?? 1024;
    if (!Number.isSafeInteger(start) || start < 0 || !Number.isInteger(limit) || limit < 1 || limit > 65536) throw new Error("Invalid find cursor.");
    const replacing = replacement !== undefined;
    if (replacing && sizeOf(area) > 100_000_000) throw new DocumentError("ResourceLimitExceeded", "Replacement mask exceeds its frame budget.");
    const words = replacing ? new Uint32Array(Math.ceil(sizeOf(area) / 24)) : undefined;
    const coordinates = new Uint32Array(replacing ? 0 : limit * 2);
    const values = options.includeValues && !replacing ? new Array<WorkbookCell["value"]>() : undefined;
    let characters = 0;
    let count = 0, tileIndex = Math.floor(start / 8192);
    for await (const part of scan(area, task, tileIndex)) {
        const base = tileIndex++ * 8192, tile = part.tile;
        if (!tile) continue;
        for (let column = part.column; column < part.endColumn; column++) {
            for (let row = part.row; row < part.endRow; row++) {
                const at = tileOffset(row, column);
                if (base + at < start || !match.test(store, tile, at)) continue;
                if (words && replacement !== undefined) {
                    // A shortening value replacement cannot exceed the cell
                    // budget. Only expanding text and formulas need a preview.
                    if (input.in === "formulas" || replacement.length > input.text.length) {
                        const cell = match.replace(readTileCell(tile, at, store.strings), replacement);
                        checkWorkbookCell(cell);
                        if (cell.formula) parseFormula(cell.formula, { row, column });
                    }
                    const index = indexOf(area, row, column);
                    words[Math.floor(index / 24)]! |= 1 << (index % 24);
                } else {
                    coordinates[count * 2] = row;
                    coordinates[count * 2 + 1] = column;
                    if (values) {
                        const cell = readTileCell(tile, at, store.strings);
                        const value = input.in === "formulas" ? cell.formula ?? null : cell.value;
                        values.push(value);
                        characters += typeof value === "string" ? value.length : 0;
                    }
                }
                count++;
                if (!replacing && (count === limit || characters >= 524288)) return { page: {
                    coordinates: count === limit ? coordinates : coordinates.slice(0, count * 2),
                    ...(values ? { values } : {}), next: base + at + 1 }, count };
            }
            await task.checkpoint();
        }
    }
    const page = { coordinates: coordinates.slice(0, count * 2), ...(values ? { values } : {}) };
    if (!words || replacement === undefined || count === 0) return { page, count };
    return { page, count, plan: { kind: "replace", range: area, matches: encodeWords(words), query: input, replacement } };
}
