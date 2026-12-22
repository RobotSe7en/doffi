import { workbookV3ShiftIndex } from "./structure.js";
import type { WorkbookV3AxisEdit, WorkbookV3Catalog } from "./structure.js";
import { workbookTileId } from "./types.js";

export type AxisStep = WorkbookV3AxisEdit & { readonly shift: NonNullable<WorkbookV3AxisEdit["shift"]> };
type Point = { sheetId: string; row: number; column: number };

/** Retain source bands (including a vacated tail) as well as every possible
 * destination. A sparse sheet only expands where a source band exists. */
function shiftedTiles(sources: Set<string>, step: AxisStep): string[] {
    const { axis, action, count, sheetId, shift, index } = step;
    const rows = axis === "row", stride = rows ? 256 : 32, size = rows ? shift.rows : shift.columns;
    const ids = new Set(sources);
    for (const id of sources) {
        const [r, c] = id.slice(sheetId.length + 2).split(".").map(Number) as [number, number];
        const first = (rows ? r : c) * stride, last = Math.min(first + stride, size) - 1;
        if (last < first) continue;
        const add = (at: number) => ids.add(workbookTileId(sheetId, rows ? Math.floor(at / stride) : r, rows ? c : Math.floor(at / stride)));
        const start = Math.max(first, index + (action === "delete" ? count : 0));
        if (start <= last) {
            add(workbookV3ShiftIndex(start, step)!);
            add(workbookV3ShiftIndex(last, step)!);
        }
        if (shift.template !== undefined && shift.template >= first && shift.template <= last) {
            for (let at = index; at < index + count; at += stride) add(at);
            add(index + count - 1);
        }
    }
    return [...ids];
}

/** Formula references follow each individual edit, even when the coordinate
 * mapping of several edits cancels out. Seeds take precedence over moved cells. */
export function shiftCatalog(catalog: WorkbookV3Catalog, step: AxisStep, sources: Set<string>,
    rewrite: (expression: string, from: Point, to: Point) => string, dropped: boolean): WorkbookV3Catalog {
    const { axis, sheetId, shift } = step;
    const seeds = [...shift.seeds], replaced = new Set(seeds.map(at => at.sheetId + "." + (at.row * 16384 + at.column)));
    const formulaIndex = [];
    for (const from of catalog.formulaIndex) {
        const next = from.sheetId === sheetId ? workbookV3ShiftIndex(from[axis], step) : from[axis];
        if (next === undefined) continue;
        const to = { sheetId: from.sheetId, row: from.row, column: from.column, [axis]: next };
        if (replaced.has(to.sheetId + "." + (to.row * 16384 + to.column))) continue;
        const expression = rewrite(from.expression, from, to);
        formulaIndex.push({ ...to, expression });
        // Cross-sheet bindings and deleted structured references need their
        // transaction-time resolution even inside a later sort's preimage.
        if ((to.sheetId !== sheetId || dropped && from.expression.includes("[")) && expression !== from.expression)
            seeds.push({ ...to, cell: { value: null, formula: expression } });
    }
    for (const { sheetId, row, column, cell } of shift.seeds)
        if (cell.formula) formulaIndex.push({ sheetId, row, column, expression: cell.formula });
    const sheets = catalog.sheets.map(sheet => {
        const ids = new Set(sheet.sheetId === sheetId ? shiftedTiles(sources, step) : sheet.tileIds);
        for (const seed of seeds) if (seed.sheetId === sheet.sheetId) ids.add(workbookTileId(seed.sheetId, seed.row >>> 8, seed.column >>> 5));
        return { ...sheet, tileIds: [...ids] };
    });
    return { ...catalog, sheets, formulaIndex, axisEdits: [...catalog.axisEdits, { ...step, shift: { ...shift, seeds } }] };
}

/** Inverse coordinates are separable. Compose a pure run once per row and
 * column, never once per cell per edit. Insertions only inherit the style. */
export function sourceAxis(steps: readonly AxisStep[], axis: "row" | "column", start: number, length: number) {
    const positions = new Int32Array(length), formats = new Uint8Array(length);
    for (let i = 0; i < length; i++) {
        let at = start + i;
        for (let j = steps.length - 1; j >= 0; j--) {
            const step = steps[j]!;
            if (step.axis !== axis || at < step.index) continue;
            if (step.action === "delete") at += step.count;
            else if (at >= step.index + step.count) at -= step.count;
            else {
                formats[i] = 1;
                at = step.shift.template ?? -1;
            }
            if (at >= (axis === "row" ? step.shift.rows : step.shift.columns)) at = -1;
        }
        positions[i] = at;
    }
    return { positions, formats };
}
