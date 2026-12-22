import { DocumentError } from "../errors.js";
import type { KernelValue } from "../kernel/types.js";
import type { WorkbookRange, WorkbookMetadata, WorkbookTable, WorkbookDefinedName, WorkbookCoordinate } from "../contracts/workbook.js";
import { WorkbookReferences } from "../workbook/reference.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";
import type { FormulaRewriteBindings, FormulaReferenceChange } from "../workbook/formula-rewrite.js";
import { editWorkbookComments, workbookCommentThreads } from "./comments.js";
import { nameBindings } from "./names.js";
import { workbookV3SheetMetadata, workbookV3ShiftMetadata } from "./structure.js";
import type { WorkbookV3Catalog } from "./structure.js";
import type { WorkbookSheetRange, WorkbookSheetDescriptor } from "./types.js";

export type WorkbookClearOptions = {
    readonly contents?: boolean; readonly formats?: boolean; readonly comments?: boolean;
    readonly conditional?: boolean; readonly validations?: boolean; readonly tables?: boolean;
    readonly hyperlinks?: boolean;
};
export type WorkbookPasteOptions = {
    readonly mode?: "all" | "values" | "formulas" | "formats" | "comments" | "validations" | "rules";
    readonly skipBlanks?: boolean;
    readonly names?: boolean;
    readonly tables?: boolean;
    readonly comments?: boolean;
    readonly drawings?: boolean;
};
/** Bounded, normalized values and a shared style palette for external tables. */
export type WorkbookGridPaste = {
    readonly rows: number;
    readonly columns: number;
    readonly cells: readonly (WorkbookCoordinate & { readonly value: string | number | boolean | null; readonly style?: number })[];
    readonly styles: readonly Readonly<Record<string, string>>[];
    readonly merges: readonly WorkbookRange[];
};
export type WorkbookPasteTarget = WorkbookCoordinate & { readonly sheetId: string };
export const containsPoint = (outer: WorkbookRange, point: WorkbookCoordinate) =>
    point.row >= outer.from.row && point.row <= outer.to.row && point.column >= outer.from.column && point.column <= outer.to.column;
export const encloses = (outer: WorkbookRange, inner: WorkbookRange) => containsPoint(outer, inner.from) && containsPoint(outer, inner.to);
export function overlap(left: WorkbookRange, right: WorkbookRange): WorkbookRange | undefined {
    const from = { row: Math.max(left.from.row, right.from.row), column: Math.max(left.from.column, right.from.column) };
    const to = { row: Math.min(left.to.row, right.to.row), column: Math.min(left.to.column, right.to.column) };
    return from.row <= to.row && from.column <= to.column ? { from, to } : undefined;
}
export function subtract(range: WorkbookRange, remove: WorkbookRange): WorkbookRange[] {
    const hit = overlap(range, remove);
    if (!hit) return [range];
    const result: WorkbookRange[] = [];
    if (range.from.row < hit.from.row) result.push({ from: range.from, to: { ...range.to, row: hit.from.row - 1 } });
    if (range.to.row > hit.to.row) result.push({ from: { ...range.from, row: hit.to.row + 1 }, to: range.to });
    if (range.from.column < hit.from.column) result.push({ from: { ...hit.from, column: range.from.column }, to: { ...hit.to, column: hit.from.column - 1 } });
    if (range.to.column > hit.to.column) result.push({ from: { ...hit.from, column: hit.to.column + 1 }, to: { ...hit.to, column: range.to.column } });
    return result;
}
function subtractRules<T extends { readonly ranges: readonly WorkbookRange[] }>(entries: readonly T[], remove: WorkbookRange): T[] {
    return entries.flatMap(rule => {
        const ranges = rule.ranges.flatMap(range => subtract(range, remove));
        return ranges.length ? [{ ...rule, ranges }] : [];
    });
}

export function clearContent(input: WorkbookV3Catalog, ranges: readonly WorkbookSheetRange[], options: WorkbookClearOptions): WorkbookV3Catalog {
    let catalog = input;
    for (const area of ranges) {
        const sheet = catalog.sheets.find(s => s.sheetId === area.sheetId)!;
        const metadata = workbookV3SheetMetadata(sheet);
        const rules = options.conditional && !!(metadata.conditionalRules?.some(rule => rule.ranges.some(range => overlap(range, area))) ||
            catalog.visualRules.some(rule => rule.sheetId === area.sheetId && rule.ranges.some(range => overlap(range, area))));
        const validation = options.validations && metadata.dataValidations?.some(rule => rule.ranges.some(range => overlap(range, area)));
        const links = options.hyperlinks && metadata.hyperlinks?.some(link => overlap(link.range, area));
        const tables = options.tables && metadata.tables?.some(table => encloses(area, table.range));
        if (rules || validation || links || tables) {
            if (rules && metadata.conditionalRules) metadata.conditionalRules = subtractRules(metadata.conditionalRules, area);
            if (validation && metadata.dataValidations) metadata.dataValidations = subtractRules(metadata.dataValidations, area);
            if (links) metadata.hyperlinks = metadata.hyperlinks!.flatMap(link => subtract(link.range, area).map(range => ({ ...link, range })));
            if (tables) metadata.tables = metadata.tables!.filter(table => !encloses(area, table.range));
            catalog = {
                ...catalog,
                sheets: catalog.sheets.map(item => item !== sheet ? item : { ...sheet,
                    ...(rules || validation ? { rulesChanged: true } : {}),
                    ...(links ? { hyperlinksChanged: true } : {}),
                    metadata: metadata as unknown as KernelValue }),
                ...(rules ? { visualRules: catalog.visualRules.flatMap(rule => rule.sheetId !== area.sheetId ? [rule] : subtractRules([rule], area)) } : {}),
            };
        }
        if ((options.contents || options.formats) && catalog.richTextCells.some(cell => cell.sheetId === area.sheetId && containsPoint(area, cell)))
            catalog = { ...catalog, richTextCells: catalog.richTextCells.filter(cell => cell.sheetId !== area.sheetId || !containsPoint(area, cell)) };
        if (options.comments && workbookCommentThreads(sheet, catalog.axisEdits).some(thread => thread.range && containsPoint(area, thread.range.from)))
            catalog = editWorkbookComments(catalog, { kind: "clear", ranges: [area] });
    }
    return catalog;
}

function uniqueName(base: string, taken: Set<string>): string {
    let result = base, n = 2;
    while (taken.has(result.toUpperCase())) {
        const suffix = "_" + n++;
        result = base.slice(0, 255 - suffix.length) + suffix;
    }
    taken.add(result.toUpperCase());
    return result;
}
export function destinationArea(source: WorkbookSheetRange, target: WorkbookPasteTarget): WorkbookSheetRange {
    return { sheetId: target.sheetId, from: { row: target.row, column: target.column },
        to: { row: target.row + source.to.row - source.from.row, column: target.column + source.to.column - source.from.column } };
}

export function planContentTransfer(input: WorkbookV3Catalog, source: WorkbookSheetRange, target: WorkbookPasteTarget, cut: boolean,
    options: WorkbookPasteOptions, allocate: () => string) {
    const all = !options.mode || options.mode === "all", destination = destinationArea(source, target);
    const sheets = input.sheets.map(workbookV3SheetMetadata);
    const origin = sheets.find(sheet => sheet.sheetId === source.sheetId)!;
    const end = sheets.find(sheet => sheet.sheetId === target.sheetId)!;
    const offset = (at: WorkbookCoordinate) => ({ row: at.row + target.row - source.from.row, column: at.column + target.column - source.from.column });
    const relocate = (range: WorkbookRange) => ({ from: offset(range.from), to: offset(range.to) });
    const fragment = (range: WorkbookRange) => overlap(source, range);
    const definitions = input.definedNames as unknown as WorkbookDefinedName[];
    const tableMap = new Map<string, string>(), moved = new Set<string>();
    const tableNames = new Set(sheets.flatMap(sheet => (sheet.tables ?? []).map(table => table.name.toUpperCase())));
    const used = new Set([...tableNames, ...definitions.map(item => item.name.toUpperCase())]);
    const tables = all && options.tables !== false ? (origin.tables ?? []).filter(table => encloses(source, table.range)) : [];
    for (const table of tables) {
        if (cut) moved.add(table.name.toUpperCase());
        else tableMap.set(table.name.toUpperCase(), uniqueName(table.name, used));
    }
    const move: FormulaReferenceChange = { kind: "move", sheet: origin.name, range: source,
        target: { sheet: end.name, row: target.row, column: target.column } };
    const change: FormulaReferenceChange = cut ? move : { kind: "copy" };
    const copiedNames = new Map<string, string>();
    if (!cut && all && options.names && definitions.length) {
        const refs = new WorkbookReferences({ sheets, names: definitions } as WorkbookMetadata);
        for (const definition of definitions) {
            if (definition.sheetId && definition.sheetId !== source.sheetId) continue;
            const resolved = refs.resolve(definition.expression, { sheetId: source.sheetId, ...definition.origin });
            if (resolved.kind === "ranges" && resolved.areas.length && resolved.areas.every(area => area.sheetId === source.sheetId && encloses(source, area)))
                copiedNames.set(definition.nameId, uniqueName(definition.name, used));
        }
    }
    const bindings: FormulaRewriteBindings = { ...nameBindings(sheets, definitions), copiedNames, copiedTables: tableMap, movedTables: moved,
        tables: sheets.flatMap(sheet => (sheet.tables ?? []).map(table => ({ sheet: sheet.name, name: table.name, range: table.range,
            header: table.header, totals: table.totals, columns: table.columns.map(column => column.name) }))) };
    const rewrite = (expression: string, at: WorkbookCoordinate, sourceSheet = origin, to = offset(at), targetSheet = end, definedName = false) => {
        const table = sourceSheet.tables?.find(item => containsPoint(item.range, at));
        return rewriteFormula(expression, { sheet: sourceSheet.name, row: at.row, column: at.column },
            { sheet: targetSheet.name, row: to.row, column: to.column }, change,
            { ...bindings, ...(table ? { table: table.name } : {}), definedName });
    };
    const conditional = all || options.mode === "rules" || options.mode === "formats";
    const validation = all || options.mode === "validations";
    const comments = options.mode === "comments" || all && options.comments !== false;
    const sourceRecord = input.sheets.find(sheet => sheet.sheetId === source.sheetId)!;
    const hasComments = comments && workbookCommentThreads(sourceRecord, input.axisEdits).some(item => item.range && containsPoint(source, item.range.from));
    let catalog = input;
    if (hasComments) catalog = editWorkbookComments(catalog, { kind: cut ? "cut" : "copy", range: source, target, id: allocate() });
    const changedRules = conditional && !!(origin.conditionalRules?.some(rule => rule.ranges.some(fragment)) ||
        input.visualRules.some(rule => rule.sheetId === origin.sheetId && rule.ranges.some(fragment))) ||
        validation && !!origin.dataValidations?.some(rule => rule.ranges.some(fragment));
    const changedLinks = all && !!origin.hyperlinks?.some(link => fragment(link.range));
    const merges = all ? origin.merges.filter(range => encloses(source, range)) : [];
    const changeMerges = merges.length || all && end.merges.some(range => overlap(destination, range));
    if (cut && origin.merges.some(range => fragment(range) && !encloses(source, range)))
        throw new DocumentError("InvalidOperation", "剪切范围不能只包含合并单元格的一部分。");
    const additions: WorkbookTable[] = tables.map(table => {
        const name = tableMap.get(table.name.toUpperCase()) ?? table.name;
        return {
            ...table, name, range: relocate(table.range),
            ...(!cut ? { tableId: allocate(), objectName: name } : {}),
            ...(table.autoFilter ? { autoFilter: { ...table.autoFilter, range: relocate(table.autoFilter.range),
                columns: table.autoFilter.columns.map(column => ({ ...column, column: column.column + target.column - source.from.column })) } } : {}),
            columns: table.columns.map((column, index) => {
                const col = table.range.from.column + index;
                return { ...column, ...(!cut ? { columnId: allocate() } : {}),
                    ...(column.calculatedFormula ? { calculatedFormula: rewrite(column.calculatedFormula, { column: col, row: table.range.from.row + Number(table.header) }) } : {}),
                    ...(column.totalFormula ? { totalFormula: rewrite(column.totalFormula, { column: col, row: table.range.to.row }) } : {}) };
            }),
        };
    });
    if (additions.some(table => (end.tables ?? []).some(current => !(cut && tables.includes(current)) && overlap(current.range, table.range))))
        throw new DocumentError("InvalidOperation", "粘贴区域与已有智能表重叠。");
    let priority = Math.max(0, ...(end.conditionalRules ?? []).map(rule => rule.priority), ...input.visualRules.filter(item => item.sheetId === end.sheetId).map(rule => rule.priority));
    const copyRules = <T extends { readonly ruleId: string; readonly ranges: readonly WorkbookRange[]; readonly origin: WorkbookCoordinate }>(rules: readonly T[]): T[] =>
        rules.flatMap(rule => {
            const ranges = rule.ranges.flatMap(range => { const hit = fragment(range); return hit ? [relocate(hit)] : []; });
            if (!ranges.length) return [];
            const first = ranges[0]!.from;
            const relocated = workbookV3ShiftMetadata(rule as unknown as KernelValue, undefined, expression =>
                rewrite(expression, rule.origin, origin, first)) as unknown as T;
            return [{ ...relocated, ruleId: allocate(), ranges, origin: first, ...("priority" in rule ? { priority: ++priority } : {}) }];
        });
    if (changedRules || changedLinks || changeMerges || tables.length) {
        const update = (sheet: WorkbookSheetDescriptor): WorkbookSheetDescriptor => {
            const remove = cut && sheet.sheetId === origin.sheetId, add = sheet.sheetId === end.sheetId;
            if (!remove && !add) return sheet;
            const metadata = workbookV3SheetMetadata(sheet);
            if (changedLinks) metadata.hyperlinks = [
                ...(metadata.hyperlinks ?? []).flatMap(link => (remove ? subtract(link.range, source) : [link.range])
                    .flatMap(range => add ? subtract(range, destination) : [range]).map(range => ({ ...link, range }))),
                ...(add ? (origin.hyperlinks ?? []).flatMap(link => {
                    const hit = fragment(link.range); return hit ? [{ ...link, range: relocate(hit) }] : [];
                }) : []),
            ];
            if (changeMerges) {
                const retained = metadata.merges.filter(item => !(remove && encloses(source, item)) && !(add && encloses(destination, item)));
                if (add && retained.some(item => overlap(destination, item))) throw new DocumentError("InvalidOperation", "目标包含不完整的合并单元格。");
                metadata.merges = retained.concat(add ? merges.map(relocate) : []);
            }
            if (tables.length) metadata.tables = [...(metadata.tables ?? []).filter(table => !(remove && tables.includes(table))), ...(add ? additions : [])];
            if (changedRules) {
                if (conditional) metadata.conditionalRules = [...(remove ? subtractRules(metadata.conditionalRules ?? [], source) : metadata.conditionalRules ?? []),
                    ...(add ? copyRules(origin.conditionalRules ?? []) : [])];
                if (validation) metadata.dataValidations = [
                    ...(metadata.dataValidations ?? []).flatMap(item => (remove ? subtractRules([item], source) : [item])
                        .flatMap(rule => add ? subtractRules([rule], destination) : [rule])),
                    ...(add ? copyRules(origin.dataValidations ?? []) : []),
                ];
            }
            return { ...sheet, ...(changedRules ? { rulesChanged: true } : {}), ...(changedLinks ? { hyperlinksChanged: true } : {}),
                metadata: metadata as unknown as KernelValue };
        };
        catalog = { ...catalog, sheets: catalog.sheets.map(update) };
        if (conditional && changedRules) catalog = { ...catalog, visualRules: [
            ...catalog.visualRules.flatMap(rule => cut && rule.sheetId === origin.sheetId ? subtractRules([rule], source) : [rule]),
            ...copyRules(input.visualRules.filter(rule => rule.sheetId === origin.sheetId)).map(rule => ({ ...rule, sheetId: end.sheetId })),
        ] };
    }
    if (all) {
        const original = input.richTextCells.filter(item => item.sheetId === source.sheetId && containsPoint(source, item));
        if (original.length || input.richTextCells.some(item => item.sheetId === target.sheetId && containsPoint(destination, item))) catalog = { ...catalog, richTextCells: [
            ...catalog.richTextCells.filter(item => !(cut && item.sheetId === source.sheetId && containsPoint(source, item)) &&
                !(item.sheetId === target.sheetId && containsPoint(destination, item))),
            ...original.map(item => ({ ...item, sheetId: target.sheetId, ...offset(item) })),
        ] };
    }
    if (copiedNames.size) {
        const additions = definitions.flatMap(definition => {
            const name = copiedNames.get(definition.nameId);
            if (!name) return [];
            const expression = rewriteFormula(definition.expression, { sheet: origin.name, ...definition.origin },
                { sheet: end.name, ...definition.origin }, move, { ...bindings, ...nameBindings(sheets, definitions, true) });
            return [{ ...definition, nameId: allocate(), name, expression, ...(definition.sheetId ? { sheetId: end.sheetId } : {}) }];
        });
        catalog = { ...catalog, definedNames: [...definitions, ...additions] as unknown as KernelValue };
    }
    if (cut && definitions.length) {
        const names = definitions.map(definition => {
            const owner = sheets.find(sheet => sheet.sheetId === definition.sheetId) ?? sheets[0]!;
            return { ...definition, expression: rewrite(definition.expression, definition.origin, owner, definition.origin, owner, true) };
        });
        catalog = { ...catalog, definedNames: names as unknown as KernelValue };
    }
    return { catalog, rewrite, sheets };
}
