import { drawingEditSchema, rewriteChartEdit } from "./drawings.js";
import { tableEditSchema } from "./tables.js";
import { hyperlinkEditSchema } from "./hyperlinks.js";
import { ruleEditSchema } from "./rules.js";
import { shiftWorkbookPrint } from "./print.js";
import { WorkbookPrintSchema, WorkbookDefinedNameSchema } from "../contracts/workbook.js";
import { commentEditSchema } from "./comments.js";
import { z } from "zod";
import { DocumentError } from "../errors.js";
import { WorkbookRangeSchema, WorkbookSheetSchema } from "../contracts/workbook.js";
import type { KernelValue, OpEnvelope } from "../kernel/types.js";
import { rewriteFormula } from "../workbook/formula-rewrite.js";
import { workbookV3ShiftMetadata, workbookV3ShiftIndex, workbookV3ShiftRange, workbookV3SheetMetadata } from "./structure.js";
import type { WorkbookV3AxisEdit } from "./structure.js";
import type { WorkbookV3SharedData } from "./types.js";
import type { WorkbookV3CellOperationValue } from "./cell-operations.js";
import { workbookTileId } from "./types.js";

const sheetId = z.string().min(1), index = z.number().int().min(0).max(1048576);
const newSheetId = z.string().regex(/^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,239}$/);
const schema = z.discriminatedUnion("kind", [
    z.strictObject({kind:z.literal("transferDrawing"), sheetId, nodeId: z.string().min(1), cut: z.boolean(),
        target: z.strictObject({ sheetId, row: index, column: z.number().int().min(0).lt(16384) })}),
    z.strictObject({kind:z.literal("drawing"), sheetId, edit:drawingEditSchema}),
    z.strictObject({kind:z.literal("table"), sheetId, edit:tableEditSchema}),
    z.strictObject({kind:z.literal("definedName"), sheetId, edit:z.discriminatedUnion("kind", [
        z.strictObject({kind:z.literal("define"), definition:WorkbookDefinedNameSchema.partial({nameId:true})}),
        z.strictObject({kind:z.literal("delete"), nameId:z.string().min(1)}),
    ])}),
    z.strictObject({kind:z.literal("hyperlink"), sheetId, edit:hyperlinkEditSchema}),
    z.strictObject({kind:z.literal("rules"),sheetId,edit:ruleEditSchema}),
    z.strictObject({kind:z.literal("print"), sheetId, print:WorkbookPrintSchema, version:z.string().nullable()}),
    z.strictObject({kind: z.literal("comment"), sheetId, edit:commentEditSchema}),
    z.strictObject({ kind: z.literal("axis"), sheetId, axis: z.enum(["row", "column"]), action: z.enum(["insert", "delete"]),
        index, count: z.number().int().min(1).max(1048576), formatSource: z.enum(["before", "after", "none"]).optional() }),
    z.strictObject({ kind: z.literal("merge"), sheetId, range: WorkbookRangeSchema, merge: z.boolean(),
        coveredContent: z.enum(["reject", "clear"]).optional(), center: z.boolean().optional() }),
    z.strictObject({ kind: z.literal("freeze"), sheetId, rows: index, columns: index }),
    z.strictObject({ kind: z.literal("rename"), sheetId, name: WorkbookSheetSchema.shape.name,
        visibility: z.enum(["visible", "hidden", "veryHidden"]).optional() }),
    z.strictObject({ kind: z.literal("deleteSheet"), sheetId }),
    z.strictObject({ kind: z.literal("addSheet"), sheetId, newSheetId, beforeSheetId: sheetId.optional(), name: WorkbookSheetSchema.shape.name.optional() }),
    z.strictObject({ kind: z.literal("copySheet"), sheetId, newSheetId, beforeSheetId: sheetId.optional(), name: WorkbookSheetSchema.shape.name,
        nameConflicts: z.array(z.strictObject({ nameId: z.string(), name: z.string() })).optional() }),
    z.strictObject({ kind: z.literal("axisHidden"), sheetId, axis: z.enum(["row", "column"]),
        indices: z.array(index).min(1).max(250000), hidden: z.boolean() }),
    z.strictObject({ kind: z.literal("moveSheet"), sheetId, beforeSheetId: sheetId.optional() }),
    z.strictObject({ kind: z.literal("visibility"), sheetId, visibility: z.enum(["visible", "hidden", "veryHidden"]) }),
]);
export type WorkbookStructureCommand = z.infer<typeof schema>;
export interface WorkbookStructureProposalOptions {
    readonly branchId?: `sug:${string}`;
    readonly agentRunId?: string;
}
export interface WorkbookProposalOrigin {
    readonly axes: readonly WorkbookV3AxisEdit[];
    readonly sheets: readonly { readonly sheetId: string; readonly name: string }[];
}
export interface WorkbookProposalRecord {
    readonly chunkId: string;
    readonly hunkId: string;
    readonly origin: number;
}
export type WorkbookSuggestionAnchor = { readonly state: "ready"; readonly operation: OpEnvelope } |
    { readonly state: "needs_reanchor"; readonly operation: OpEnvelope };

export function structureCommand(value: unknown): WorkbookStructureCommand {
    const parsed = schema.safeParse(value);
    if (!parsed.success) throw new DocumentError("InvalidOperation", "Invalid workbook structure request.");
    return parsed.data;
}
export function structureProposal(op: OpEnvelope): WorkbookStructureCommand {
    if (op.branchId === "main" || op.payload.kind !== "map-set" || op.payload.key !== "structure") throw new Error("Invalid structural proposal scope.");
    const command = structureCommand(op.payload.value);
    if (op.payload.nodeId !== command.sheetId || op.chunkId !== workbookTileId(command.sheetId, 0, 0)) throw new Error("Invalid structural proposal owner.");
    return command;
}

/** Trace the common prefix, then undo any diverging local suffix before
 * applying the winning axes. A deleted target never silently moves to a
 * neighbouring cell. Also used when reviewing a proposal after undo. */
export function workbookAxisTransition(from: readonly WorkbookV3AxisEdit[], to: readonly WorkbookV3AxisEdit[]): readonly WorkbookV3AxisEdit[] {
    if (from === to) return [];
    let shared = 0;
    while (shared < from.length && shared < to.length) {
        const a = from[shared]!, b = to[shared]!;
        if (a.action !== b.action || a.sheetId !== b.sheetId || a.index !== b.index || a.count !== b.count || a.axis !== b.axis) break;
        shared++;
    }
    const result: WorkbookV3AxisEdit[] = [];
    for (let i = from.length - 1; i >= shared; i--) {
        const prior = from[i]!;
        result.push({ ...prior, action: prior.action === "insert" ? "delete" : "insert" });
    }
    return result.concat(to.slice(shared));
}

export function rebaseSuggestion(op: OpEnvelope, origin: WorkbookProposalOrigin, current: WorkbookV3SharedData): WorkbookSuggestionAnchor {
    const lost: WorkbookSuggestionAnchor = { state: "needs_reanchor", operation: op };
    if (op.payload.kind !== "map-set") return lost;
    const payload = op.payload, transition = workbookAxisTransition(origin.axes, current.axisEdits ?? []);
    if (payload.key === "structure") {
        let command = structureProposal(op);
        if (command.kind === "drawing" || command.kind === "transferDrawing" ||
            command.kind === "hyperlink" && command.edit.kind === "object") {
            const nodeId = command.kind === "transferDrawing" ? command.nodeId : "nodeId" in command.edit ? command.edit.nodeId : "";
            const moved = current.sheets.find(s => s.drawingCopies?.some(copy => copy.nodeId === nodeId));
            if (moved) command = { ...command, sheetId: moved.sheetId };
        }
        if (!current.sheets.some(sheet => sheet.sheetId === command.sheetId)) return lost;
        if (command.kind === "transferDrawing") {
            const target = command.target;
            if (!current.sheets.some(s => s.sheetId === target.sheetId)) return lost;
            for (const edit of transition) if (edit.sheetId === target.sheetId) {
                const at = workbookV3ShiftIndex(command.target[edit.axis], edit);
                if (at === undefined) return lost;
                command = { ...command, target: { ...command.target, [edit.axis]: at } };
            }
        }
        const beforeSheetId = "beforeSheetId" in command ? command.beforeSheetId : undefined;
        if (beforeSheetId !== undefined && !current.sheets.some(sheet => sheet.sheetId === beforeSheetId)) return lost;
        for (const edit of transition) {
            if (command.kind === "drawing" && command.edit.chart) {
                const sheet = current.sheets.find(s => s.sheetId === edit.sheetId)?.name;
                const owner = current.sheets.find(s => s.sheetId === command.sheetId)?.name;
                if (!sheet || !owner) return lost;
                const origin = { sheet: owner, row: 0, column: 0 };
                command = { ...command, edit: { ...command.edit, chart: rewriteChartEdit(command.edit.chart,
                    expression => rewriteFormula(expression, origin, origin, { kind: "axis", sheet, ...edit })) } };
            }
            if (edit.sheetId !== command.sheetId) continue;
            if (command.kind === "axis" && command.axis === edit.axis) {
                const index = workbookV3ShiftIndex(command.index, edit);
                if (index === undefined || command.action === "delete" &&
                    workbookV3ShiftIndex(command.index + command.count - 1, edit) !== index + command.count - 1) return lost;
                command = { ...command, index };
            } else if (command.kind === "axisHidden" && command.axis === edit.axis) {
                const indices = command.indices.flatMap(index => workbookV3ShiftIndex(index, edit) ?? []);
                if (indices.length !== command.indices.length) return lost;
                command = { ...command, indices };
            } else if (command.kind === "rules") {
                const name=current.sheets.find(s=>s.sheetId===edit.sheetId)!.name;
                const next=workbookV3ShiftMetadata(command.edit as unknown as KernelValue,edit,
                    (formula,from,to)=>rewriteFormula(formula,{sheet:name,...from},{sheet:name,...to},{kind:"axis",sheet:name,...edit}));
                const parsed=ruleEditSchema.safeParse(next);
                if (!parsed.success) return lost;
                command={...command,edit:parsed.data};
            } else if (command.kind === "print") {
                command={...command,print:shiftWorkbookPrint(command.print,edit)};
            } else if (command.kind === "table" && command.edit.kind !== "convert" && command.edit.range) {
                const range = workbookV3ShiftRange(command.edit.range, edit);
                if (!range) return lost;
                command = { ...command, edit: { ...command.edit, range } };
            } else if (command.kind === "hyperlink" && command.edit.kind === "cell") {
                const range = workbookV3ShiftRange(command.edit.range,edit);
                if (!range) return lost;
                command = {...command,edit:{...command.edit,range}};
            } else if (command.kind === "comment" && "range" in command.edit) {
                const range = workbookV3ShiftRange(command.edit.range,edit);
                if (!range) return lost;
                command = {...command,edit:{...command.edit,range}};
            } else if (command.kind === "merge") {
                const range = workbookV3ShiftRange(command.range, edit);
                if (!range) return lost;
                command = { ...command, range };
            } else if (command.kind === "freeze") {
                const field = edit.axis === "row" ? "rows" : "columns";
                if (command[field]) command = { ...command, [field]: workbookV3ShiftIndex(command[field], edit) ?? edit.index };
            }
        }
        return { state: "ready", operation: { ...op, payload: { ...payload, value: command as unknown as KernelValue } } };
    }
    if (payload.key !== "cell") return { state: "ready", operation: op };
    const value = payload.value as unknown as WorkbookV3CellOperationValue;
    const sheet = current.sheets.find(candidate => candidate.sheetId === value.sheetId);
    if (!sheet) return lost;
    let row = value.row, column = value.column, formula = value.cell.formula;
    for (const edit of transition) {
        const edited = current.sheets.find(s => s.sheetId === edit.sheetId);
        if (!edited) continue;
        const next = edit.sheetId === value.sheetId ? workbookV3ShiftIndex(edit.axis === "row" ? row : column, edit) : edit.axis === "row" ? row : column;
        if (next === undefined) return lost;
        const before = { row, column, sheet: sheet.name };
        if (edit.axis === "row") row = next; else column = next;
        if (formula) formula = rewriteFormula(formula, before, { row, column, sheet: sheet.name },
            { kind: "axis", sheet: edited.name, axis: edit.axis, action: edit.action, index: edit.index, count: edit.count });
    }
    if (formula) for (const original of origin.sheets) {
        const name = current.sheets.find(s => s.sheetId === original.sheetId)?.name;
        if (name === original.name) continue;
        formula = rewriteFormula(formula, { sheet: sheet.sheetId === original.sheetId ? original.name : sheet.name, row, column },
            { sheet: sheet.name, row, column }, name === undefined ? { kind: "deleteSheet", sheet: original.name } :
                { kind: "renameSheet", from: original.name, to: name });
    }
    if (workbookV3SheetMetadata(sheet).merges.some(range => row >= range.from.row && row <= range.to.row &&
        column >= range.from.column && column <= range.to.column && (row !== range.from.row || column !== range.from.column))) return lost;
    const cell = formula ? { ...value.cell, formula } : value.cell;
    return { state: "ready", operation: { ...op, chunkId: workbookTileId(value.sheetId, row >>> 8, column >>> 5),
        payload: { ...payload, nodeId: row + "." + column, value: { ...value, row, column, cell } as unknown as KernelValue } } };
}
