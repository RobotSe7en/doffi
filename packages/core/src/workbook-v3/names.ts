import { WorkbookDefinedNameSchema } from "../contracts/workbook.js";
import type { WorkbookDefinedName, WorkbookSheet } from "../contracts/workbook.js";
import { DocumentError } from "../errors.js";
import type { KernelValue } from "../kernel/types.js";
import { parseFormula } from "../workbook/formula.js";
import type { FormulaRewriteBindings } from "../workbook/formula-rewrite.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";
import { workbookV3SheetMetadata, workbookV3ShiftMetadata } from "./structure.js";
import type { WorkbookV3Catalog } from "./structure.js";

export type WorkbookNameEdit =
    | { readonly kind: "delete"; readonly nameId: string }
    | { readonly kind: "define"; readonly definition: Omit<WorkbookDefinedName, "nameId"> & { readonly nameId?: string } };

const upper = (value: string) => value.toUpperCase();
export function assertName(value: string): void {
    const token = parseFormula("=" + value, { row: 0, column: 0 });
    if (token.kind !== "name" || token.sheet !== undefined || token.workbook !== undefined || token.name !== value ||
        /^(?:[RC]|R\d+C\d+|_xlnm\..*)$/i.test(value)) throw new DocumentError("InvalidOperation", "名称必须是有效的标识符，且不能与单元格引用冲突。");
}
export function nameBindings(sheets: readonly WorkbookSheet[], definitions: readonly WorkbookDefinedName[], definedName = false): FormulaRewriteBindings {
    const ids = new Map(sheets.map(sheet => [upper(sheet.name), sheet.sheetId]));
    const tables = new Set(sheets.flatMap(sheet => (sheet.tables ?? []).map(table => upper(table.name))));
    const scopes = new Map<string | undefined, Map<string, string>>();
    for (const name of definitions) {
        const names = scopes.get(name.sheetId) ?? new Map<string, string>();
        names.set(upper(name.name), name.nameId);
        scopes.set(name.sheetId, names);
    }
    const global = scopes.get(undefined);
    return {
        definedName,
        resolveName: (token, owner, explicit, book, localOnly) => {
            if (book === 0 || definedName && !explicit) return global?.get(upper(token));
            return scopes.get(ids.get(upper(owner)))?.get(upper(token)) ?? (localOnly ? undefined : global?.get(upper(token)));
        },
        isTableName: (token, owner, book) => tables.has(upper(token)) && !global?.has(upper(token)) &&
            (book === 0 || definedName || !scopes.get(ids.get(upper(owner)))?.has(upper(token))),
    };
}

export function editName(catalog: WorkbookV3Catalog, action: WorkbookNameEdit, allocate: () => string) {
    const definitions = (catalog.definedNames ?? []) as unknown as WorkbookDefinedName[];
    const id = action.kind === "delete" ? action.nameId : action.definition.nameId;
    const old = definitions.find(name => name.nameId === id);
    if (id !== undefined && !old) throw new DocumentError("RevisionConflict", "要修改的名称已被删除。");
    const sheets = catalog.sheets.map(workbookV3SheetMetadata);
    const next = action.kind === "define" ? WorkbookDefinedNameSchema.parse({ ...action.definition, nameId: id ?? allocate() }) : undefined;
    if (next) {
        assertName(next.name);
        parseFormula(next.expression, next.origin);
        if (next.sheetId !== undefined && !sheets.some(sheet => sheet.sheetId === next.sheetId)) throw new Error("Unknown definition scope.");
        if (definitions.some(name => name.nameId !== id && name.sheetId === next.sheetId && upper(name.name) === upper(next.name)) ||
            !next.sheetId && sheets.some(sheet => sheet.tables?.some(table => upper(table.name) === upper(next.name))))
            throw new DocumentError("InvalidOperation", "该作用域已有同名的名称或表格。");
    }
    const rename = old && next && old.name !== next.name ? { kind: "renameName" as const, nameId: old.nameId, to: next.name } : undefined;
    const normal = nameBindings(sheets, definitions), named = nameBindings(sheets, definitions, true);
    const rewrite = (expression: string, sheetId: string | undefined, at: { row: number; column: number }, isDefinition = false) => {
        if (!rename || !upper(expression).includes(upper(old!.name))) return expression;
        const point = { ...at, sheet: (sheets.find(sheet => sheet.sheetId === sheetId) ?? sheets[0]!).name };
        return rewriteFormula(expression, point, point, rename, isDefinition ? named : normal);
    };
    const names = definitions.filter(entry => entry !== old).map(entry => ({
        ...entry, expression: rewrite(entry.expression, entry.sheetId, entry.origin, true),
    }));
    if (next) names.push(next);
    const metadata = (value: KernelValue, sheetId: string) =>
        workbookV3ShiftMetadata(value, undefined, (expr, origin) => rewrite(expr, sheetId, origin));
    return {
        rewrite,
        catalog: { ...catalog, definedNames: names as unknown as KernelValue,
            ...(rename ? {
                sheets: catalog.sheets.map(item => item.metadata ? { ...item, metadata: metadata(item.metadata, item.sheetId) } : item),
                visualRules: catalog.visualRules.map(rule => metadata(rule as unknown as KernelValue, rule.sheetId) as unknown as typeof rule),
            } : {}),
        },
        nameId: next?.nameId,
    };
}
