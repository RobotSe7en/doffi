import { z } from "zod";
import { WorkbookRangeSchema, WorkbookTableColumnSchema, WorkbookTableStyleReferenceSchema } from "../../contracts/workbook.js";
import type { WorkbookCoordinate, WorkbookDefinedName, WorkbookSheet, WorkbookTable, WorkbookTableColumn } from "../../contracts/workbook.js";
import { DocumentError } from "../../errors.js";
import type { KernelValue } from "../../kernel/types.js";
import { parseFormula } from "../formula.js";
import { rewriteBoundFormula, copyFormula, type BoundReferenceChange } from "../formula-rewrite.js";
import { printStructuredReference } from "../structured-reference.js";
import { assertName, nameBindings } from "./names.js";
import { containsPoint, overlap } from "./range-content.js";
import { workbookSheetMetadata, workbookShiftMetadata, type WorkbookCatalog } from "./structure.js";
import type { WorkbookCell } from "./types.js";
import type { WorkbookCellOperationValue } from "./cell-operations.js";
import type { RangePlan } from "./range-plan.js";

const formula = z.string().max(8192).startsWith("=").nullable().optional();
const columnEdit = z.strictObject({
    index: z.number().int().min(0).max(16383), name: z.string().min(1).max(255).optional(),
    calculatedFormula: formula, totalFormula: formula, totalLabel: z.string().max(32767).nullable().optional(),
    totalFunction: WorkbookTableColumnSchema.shape.totalFunction.optional(),
});
const options = {
    name: z.string().min(1).max(255).optional(), header: z.boolean().optional(), totals: z.boolean().optional(),
    filter: z.boolean().optional(), style: WorkbookTableStyleReferenceSchema.optional(),
    showFirstColumn: z.boolean().optional(), showLastColumn: z.boolean().optional(), rowStripes: z.boolean().optional(),
    columnStripes: z.boolean().optional(), columns: z.array(columnEdit).max(16384).optional(),
};
const id = z.string().min(1), version = z.string().nullable().optional();
export const tableEditSchema = z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.literal("create"), range: WorkbookRangeSchema, ...options }),
    z.strictObject({ kind: z.literal("update"), tableId: id, version, range: WorkbookRangeSchema.optional(), ...options }),
    z.strictObject({ kind: z.literal("convert"), tableId: id, version }),
]);
export type WorkbookTableEdit = z.infer<typeof tableEditSchema>;
const fail = (message: string): never => { throw new DocumentError("InvalidOperation", message); };
type Cell = WorkbookCellOperationValue;
type Read = (sheetId: string, row: number, column: number) => Promise<WorkbookCell>;

function tableTotal(table: WorkbookTable, column: WorkbookTableColumn): WorkbookCell {
    const codes = { sum: 109, max: 104, min: 105, count: 103, countNums: 102, average: 101, stdDev: 107, var: 110 };
    const kind = column.totalFunction;
    if (kind === "none") return { value: column.totalLabel ?? null };
    if (kind === "custom") return { value: null, formula: column.totalFormula! };
    const reference = printStructuredReference({ kind: "structured", table: table.name, columns: [column.name], selectors: [] });
    return { value: null, formula: "=SUBTOTAL(" + codes[kind] + "," + reference + ")" };
}

/** Resolve structured names once against the unmodified directory. Retarget
 * incoming cell, name and rule formulas before installing the new definition. */
export function tableReferences(before: WorkbookCatalog, changes: readonly BoundReferenceChange[]) {
    const sheets = before.sheets.map(workbookSheetMetadata), names = before.definedNames as unknown as WorkbookDefinedName[];
    const normal = nameBindings(sheets, names), nested = nameBindings(sheets, names, true);
    const tables = sheets.flatMap(sheet => (sheet.tables ?? []).map(table => ({ sheet: sheet.name, name: table.name, range: table.range,
        header: table.header, totals: table.totals, columns: table.columns.map(column => column.name) })));
    function rewrite(expression: string, sheetId: string, at: WorkbookCoordinate, defined = false, owner?: string): string {
        const sheet = sheets.find(item => item.sheetId === sheetId)!;
        const from = { sheet: sheet.name, row: at.row, column: at.column };
        const table = owner ?? sheet.tables?.find(table => containsPoint(table.range, at))?.name;
        for (const change of changes) expression = rewriteBoundFormula(expression, from, from, change,
            { ...(defined ? nested : normal), tables, ...(table ? { table } : {}) });
        return expression;
    }
    const transform = (entry: Cell) => {
        const { cell } = entry;
        if (!cell.formula || !changes.length) return entry;
        return { ...entry, cell: { ...cell, formula: rewrite(cell.formula, entry.sheetId, entry) } };
    };
    const apply = (catalog: WorkbookCatalog, plannedTableId?: string) => {
        if (!changes.length) return catalog;
        const metadata = (value: KernelValue, sheet: string) => workbookShiftMetadata(value, undefined, (expression, origin) => rewrite(expression, sheet, origin));
        return { ...catalog, sheets: catalog.sheets.map(sheet => {
            if (!sheet.metadata) return sheet;
            // Table formulas have their own origins. The edited table is replaced
            // by the plan below, which already rewrites its retained formulas.
            const { tables, ...rest } = sheet.metadata as unknown as WorkbookSheet;
            const next = metadata(rest as unknown as KernelValue, sheet.sheetId) as unknown as WorkbookSheet;
            if (tables) next.tables = tables.map(table => {
                if (table.tableId === plannedTableId) return table;
                const { from, to } = table.range;
                return { ...table, columns: table.columns.map((column, i) => {
                    if (!column.calculatedFormula && !column.totalFormula) return column;
                    const at = (expression: string, row: number) =>
                        rewrite(expression, sheet.sheetId, { row, column: from.column + i }, false, table.name);
                    return { ...column,
                        ...(column.calculatedFormula ? { calculatedFormula: at(column.calculatedFormula, from.row + Number(table.header)) } : {}),
                        ...(column.totalFormula ? { totalFormula: at(column.totalFormula, to.row) } : {}) };
                }) };
            });
            return { ...sheet, metadata: next as unknown as KernelValue, rulesChanged: true };
        }),
            visualRules: catalog.visualRules.map(rule => metadata(rule as unknown as KernelValue, rule.sheetId) as unknown as typeof rule),
            definedNames: (catalog.definedNames as unknown as WorkbookDefinedName[]).map(name => ({
                ...name, expression: rewrite(name.expression, name.sheetId ?? sheets[0]!.sheetId, name.origin, true),
            })) as unknown as KernelValue };
    };
    return { transform, rewrite, apply };
}

function columnName(input: unknown, used: Set<string>, index: number): string {
    const base = String(input ?? "").trim().slice(0, 255) || "Column" + (index + 1);
    let candidate = base, suffix = 2;
    while (used.has(candidate.toUpperCase())) {
        const token = String(suffix++);
        candidate = base.slice(0, 255 - token.length) + token;
    }
    used.add(candidate.toUpperCase());
    return candidate;
}
function checkRegion(sheet: WorkbookSheet, current: WorkbookTable | undefined, area: WorkbookTable["range"]): void {
    if (sheet.merges.some(merge => overlap(merge, area)) || sheet.tables?.some(table => table !== current && overlap(table.range, area)) ||
        sheet.autoFilter && overlap(sheet.autoFilter.range, area)) fail("智能表不能和合并单元格、其他智能表或筛选区域重叠。");
}

export async function planTable(catalog: WorkbookCatalog, sheetId: string, edit: WorkbookTableEdit,
    read: Read, allocate: () => string, supplied: readonly Cell[] = []) {
    const sheet = catalog.sheets.find(item => item.sheetId === sheetId)!;
    const metadata = workbookSheetMetadata(sheet);
    const old = edit.kind === "create" ? undefined : metadata.tables?.find(table => table.tableId === edit.tableId);
    const versions = sheet.tableVersions ?? {};
    if (edit.kind !== "create" && (!old || edit.version !== undefined && edit.version !== (versions[edit.tableId] ?? null)))
        throw new DocumentError("RevisionConflict", "智能表已修改或删除，请重新选择。");
    const tableId = old?.tableId ?? allocate();
    const changes: BoundReferenceChange[] = [], writes = new Map<number, Cell>(), plans: RangePlan[] = [];
    const key = (at: WorkbookCoordinate) => at.row * 16384 + at.column;
    for (const item of supplied) writes.set(key(item), item);
    const previous = (row: number, column: number) => writes.get(key({ row, column }))?.cell ?? read(sheetId, row, column);
    const write = (row: number, column: number, prior: WorkbookCell, cell: WorkbookCell) =>
        writes.set(key({ row, column }), { sheetId, row, column, cell: { ...cell, ...(prior.styleId ? { styleId: prior.styleId } : {}) } });
    let table: WorkbookTable | undefined, binding: ReturnType<typeof tableReferences> | undefined;
    if (edit.kind === "convert") changes.push({ kind: "convertTable", table: old!.name });
    else {
        const header = edit.header ?? old?.header ?? true, totals = edit.totals ?? old?.totals ?? false;
        const area = edit.range ?? { from: old!.range.from, to: { ...old!.range.to, row: old!.range.to.row + Number(totals) - Number(old!.totals) } };
        const { from, to } = area;
        if (from.row + Number(header) + Number(totals) > to.row || from.column > to.column ||
            to.row >= sheet.rowCount || to.column >= sheet.columnCount) fail("请在当前工作表内选择至少一行数据，并为标题和汇总行留出空间。");
        checkRegion(metadata, old, area);
        const used = new Set((catalog.definedNames as unknown as WorkbookDefinedName[]).filter(entry => entry.sheetId === undefined).map(entry => entry.name.toUpperCase()));
        for (const item of catalog.sheets) for (const table of workbookSheetMetadata(item).tables ?? [])
            if (table.tableId !== tableId) used.add(table.name.toUpperCase());
        let number = 1;
        while (used.has("TABLE" + number)) number++;
        const name = edit.name ?? old?.name ?? "Table" + number;
        assertName(name);
        if (used.has(name.toUpperCase())) fail("智能表名称已被占用。");
        const width = to.column - from.column + 1, first = from.row + Number(header), last = to.row - Number(totals);
        const patches = new Map(edit.columns?.map(column => [column.index, column]));
        if ((edit.columns?.length ?? 0) !== patches.size || [...patches.keys()].some(i => i >= width)) fail("智能表列编号无效。");
        const columns: WorkbookTableColumn[] = [], usedHeaders = new Set<string>(), renamed = new Map<string, string>();
        for (let i = 0; i < width; i++) {
            const col = from.column + i, prior = old?.columns[i], patch = patches.get(i);
            const cell = header ? await previous(from.row, col) : { value: null };
            const title = columnName(patch?.name ?? prior?.name ?? cell.value, usedHeaders, i);
            if (prior && title !== prior.name) {
                if (/[ -]/.test(title)) fail("Invalid renamed table column.");
                renamed.set(prior.name.toLowerCase(), title);
            }
            const column: WorkbookTableColumn = { ...(prior ?? { columnId: allocate(), totalFunction: "none" }), name: title };
            if (patch?.calculatedFormula !== undefined) {
                if (patch.calculatedFormula) column.calculatedFormula = patch.calculatedFormula;
                else delete column.calculatedFormula;
            }
            if (patch?.totalFunction) column.totalFunction = patch.totalFunction;
            if (column.totalFunction === "custom") {
                if (patch?.totalFormula) column.totalFormula = patch.totalFormula;
                if (!column.totalFormula) fail("自定义汇总需要公式。");
            } else delete column.totalFormula;
            if (column.totalFunction === "none" && patch?.totalLabel) column.totalLabel = patch.totalLabel;
            else if (patch?.totalLabel === null || column.totalFunction !== "none") delete column.totalLabel;
            if (header && (cell.formula || cell.error || cell.value !== title)) write(from.row, col, cell, { value: title });
            columns.push(column);
        }
        for (const col of old?.columns.slice(width) ?? []) changes.push({ kind: "deleteColumn", table: old!.name, column: col.name });
        if (old && renamed.size) changes.push({ kind: "renameColumns", table: old.name, names: renamed });
        if (old && name !== old.name) changes.push({ kind: "renameTable", from: old.name, to: name });
        table = { ...old, tableId, name, objectName: name, columns, header, totals, totalsPreviouslyShown: totals || old?.totalsPreviouslyShown || false,
            range: area, showFirstColumn: edit.showFirstColumn ?? old?.showFirstColumn ?? false, showLastColumn: edit.showLastColumn ?? old?.showLastColumn ?? false,
            rowStripes: edit.rowStripes ?? old?.rowStripes ?? true, columnStripes: edit.columnStripes ?? old?.columnStripes ?? false,
            style: edit.style ?? old?.style ?? { kind: "builtin", name: "TableStyleMedium2" } };
        if (header && (edit.filter ?? (old ? !!old.autoFilter : true))) table.autoFilter = {
            range: { from: { ...from }, to: { column: to.column, row: last } },
            columns: (old?.autoFilter?.columns ?? []).filter(item => item.column >= from.column && item.column <= to.column),
        }; else delete table.autoFilter;
        if (old && (area.from.column !== old.range.from.column || area.to.column !== old.range.to.column || area.to.row !== old.range.to.row)) delete table.sort;
        binding = tableReferences(catalog, changes);
        if (old?.totals && (!totals || old.range.to.row !== to.row)) for (let column = old.range.from.column; column <= old.range.to.column; column++)
            write(old.range.to.row, column, await previous(old.range.to.row, column), { value: null });
        for (const [i, column] of columns.entries()) {
            const col = from.column + i, prior = old?.columns[i], patch = patches.get(i);
            if (column.calculatedFormula) {
                const origin = { column: col, row: first };
                const replaced = prior?.calculatedFormula !== column.calculatedFormula;
                if (!replaced && old && changes.length)
                    column.calculatedFormula = binding.rewrite(column.calculatedFormula, sheetId, origin, false, old.name);
                parseFormula(column.calculatedFormula, origin);
                const start = !old || replaced || from.row !== old.range.from.row ||
                    from.column !== old.range.from.column || header !== old.header ? first : old.range.to.row - Number(old.totals) + 1;
                if (start <= last) {
                    const seed = { row: start, column: col };
                    const expression = start === first ? column.calculatedFormula : copyFormula(column.calculatedFormula, origin, seed);
                    const range = { sheetId, from: seed, to: { row: last, column: col } };
                    if (!writes.has(key(seed))) write(start, col, await previous(start, col), { value: null, formula: expression });
                    if (last - start > 2048) {
                        const source = { sheetId, from: seed, to: seed };
                        plans.push({ kind: "fill", range, source, options: { axis: "row", format: "preserve", mode: "copy" },
                            seeds: [{ value: null, formula: expression }] });
                    } else {
                        for (let row = start + 1; row <= last; row++) {
                            const target = { row, column: col };
                            if (!writes.has(key(target))) write(row, col, await previous(row, col), { value: null, formula: copyFormula(expression, seed, target) });
                        }
                    }
                }
            }
            if (column.totalFormula && old && !patch?.totalFormula && changes.length)
                column.totalFormula = binding.rewrite(column.totalFormula, sheetId, { row: last + 1, column: col }, false, old.name);
            if (totals) {
                const prior = await previous(to.row, col);
                if (!old?.totals && prior.value !== null && !edit.range) fail("汇总行会覆盖已有数据。");
                write(to.row, col, prior, tableTotal(table, column));
            }
        }
    }
    const refs = binding ?? tableReferences(catalog, changes), versionId = allocate();
    const change = (input: WorkbookCatalog): WorkbookCatalog => {
        const next = refs.apply(input, tableId);
        return { ...next, sheets: next.sheets.map(item => {
            if (item.sheetId !== sheetId) return item;
            const current = workbookSheetMetadata(item);
            current.tables = (current.tables ?? []).flatMap(t => t.tableId !== tableId ? [t] : table ? [table] : []);
            if (!old && table) current.tables.push(table);
            const tableVersions = { ...item.tableVersions };
            if (table) tableVersions[tableId] = versionId; else delete tableVersions[tableId];
            return { ...item, tableVersions, metadata: current as unknown as KernelValue };
        }) };
    };
    return { tableId, change, transform: changes.length ? refs.transform : undefined, plans, cells: [...writes.values()] };
}
