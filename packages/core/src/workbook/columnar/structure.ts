import { drawingCopySchema } from "./drawing-transfer.js";
import { drawingChangeSchema } from "./drawings.js";
import { WorkbookObjectHyperlinkSchema } from "../../contracts/workbook.js";
import { validateWorkbookHyperlink } from "../hyperlinks.js";
import { shiftWorkbookPrint } from "./print.js";
import { threadSchema } from "./comments.js";
import { WorkbookCellStylesSchema } from "../../contracts/workbook-cell-styles.js";
import { encodeThemeCss } from "../../chunk-package/codec.js";
import { StyleTable } from "./string-pool.js";
import { WorkbookDefinedNameSchema, WorkbookSheetSchema, WorkbookCoordinateSchema, WorkbookNumberFormatSchema } from "../../contracts/workbook.js";
import type { WorkbookSheet, WorkbookRange } from "../../contracts/workbook.js";
import { ItemIdSchema } from "../../chunk-package/schema.js";
import { parseFormula } from "../formula.js";
import { validateV3FilterState } from "./filter-state.js";
import { validateWorkbookV3VisualRule } from "./visual-rules.js";
import type { ItemId, KernelValue } from "../../kernel/types.js";
import { checkWorkbookCell, checkWorkbookCoordinate } from "./types.js";
import type { WorkbookSharedData, WorkbookSheetDescriptor } from "./types.js";

export interface WorkbookV3AxisEdit {
  readonly sheetId: string; readonly axis: "row" | "column"; readonly action: "insert" | "delete"; readonly index: number; readonly count: number;
  /** Present only for compact catalog versions. Legacy shifts already have cell deltas. */
  readonly shift?: CatalogVersion & {
    readonly name: string;
    readonly rows: number;
    readonly columns: number;
    readonly template?: number;
    readonly seeds: readonly import("./cell-operations.js").WorkbookV3CellOperationValue[];
  };
  /** Transaction-time offsets preserve fixed position/size across unequal
   * dimensions. Keys identify an object or a native note box, never authority. */
  readonly drawingOffsets?: Readonly<Record<string, { readonly fromPt: number; readonly toPt: number }>>;
}
export interface WorkbookV3Catalog {
  readonly sheets: readonly WorkbookSheetDescriptor[];
  readonly styles?: readonly KernelValue[];
  readonly numberFormats?: KernelValue;
  readonly cellStyles?: import("../../contracts/workbook-cell-styles.js").WorkbookCellStyles;
  readonly themeCss?: string;
  readonly axisSizes: NonNullable<WorkbookSharedData["axisSizes"]>;
  readonly filterOverrides: NonNullable<WorkbookSharedData["filterOverrides"]>;
  readonly formulaIndex: NonNullable<WorkbookSharedData["formulaIndex"]>;
  readonly definedNames: KernelValue;
  readonly richTextCells: NonNullable<WorkbookSharedData["richTextCells"]>;
  readonly visualRules: NonNullable<WorkbookSharedData["visualRules"]>;
  readonly axisEdits: readonly WorkbookV3AxisEdit[];
}
export type CatalogPart = "appearance" | "structure";
export interface CatalogVersion { readonly opId: ItemId; readonly clock: number; readonly ordinal?: number }
export interface WorkbookV3CatalogStamp extends CatalogVersion {
  readonly parts?: Partial<Record<CatalogPart, CatalogVersion>>;
}
export interface CatalogChange extends WorkbookV3Catalog {
  readonly part?: CatalogPart;
  /** A visibility-only transaction can retain the current axes and formula
   * bridge when its structural predecessor is also the local winner. */
  readonly axisBase?: ItemId | null;
  /** Count of cell envelopes committed with this directory, after packing. */
  readonly writeCount?: number;
}
export function workbookV3SheetMetadata(sheet: WorkbookSheetDescriptor): WorkbookSheet {
  const metadata: WorkbookSheet = { sheetId: sheet.sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: (sheet.defaultRowHeight ?? 20) * .75, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...(sheet.metadata ?? {}) as Partial<WorkbookSheet> };
  return { ...metadata, columnDimensions: metadata.columnDimensions.map(run => ({ ...run, unit: run.unit ?? "characters" })) };
}
export function validateWorkbookV3Catalog(value: CatalogChange, shared: WorkbookSharedData, sharedThemeCss?: string): void {
  const keys = ["axisEdits", "axisSizes", "definedNames", "filterOverrides", "formulaIndex", "richTextCells", "sheets", "visualRules"], optional = ["styles", "numberFormats", "cellStyles", "themeCss", "part", "writeCount", "axisBase"];
  if (!value || keys.some(key => !Object.prototype.hasOwnProperty.call(value, key)) || Object.keys(value).some(key => !keys.includes(key) && !optional.includes(key))) throw new Error("Invalid workbook catalog.");
  if (value.part !== undefined && value.part !== "appearance" && value.part !== "structure") throw new Error("Invalid workbook catalog part.");
  if (value.part && ["styles", "numberFormats", "cellStyles", "themeCss"].some(key => Object.prototype.hasOwnProperty.call(value, key) !== (value.part === "appearance"))) throw new Error("Incomplete workbook catalog part.");
  if (value.axisBase !== undefined) {
    if (value.part !== "structure") throw new Error("Invalid axis catalog scope.");
    if (value.axisBase !== null) ItemIdSchema.parse(value.axisBase);
  }
  if (value.writeCount !== undefined && (!Number.isSafeInteger(value.writeCount) || value.writeCount < 0 || value.writeCount >= 100000)) throw new Error("Invalid workbook catalog write count.");
  if (value.styles !== undefined) { if (!Array.isArray(value.styles) || !value.styles.length) throw new Error("Invalid catalog styles."); new StyleTable(value.styles); for (const [index, style] of value.styles.entries()) if (style && typeof style === "object" && !Array.isArray(style)) { const entry = style as { css?: unknown; cssClass?: unknown }, previous = shared.styles[index] as { css?: unknown; cssClass?: unknown } | undefined; if (entry.css !== undefined) { if (typeof entry.css !== "string") throw new Error("Invalid inline cell style."); if (entry.css !== previous?.css || entry.cssClass !== previous?.cssClass) encodeThemeCss(".cell{" + entry.css + "}"); } if (entry.cssClass !== undefined && (typeof entry.cssClass !== "string" || entry.cssClass.split(/\s+/).filter(Boolean).some(token => !/^[A-Za-z_][A-Za-z0-9_-]*$/.test(token)))) throw new Error("Invalid cell style class."); } }
  if (value.numberFormats !== undefined) { if (!Array.isArray(value.numberFormats)) throw new Error("Invalid catalog number formats."); const ids = new Set<string>(); for (const format of value.numberFormats) { const parsed = WorkbookNumberFormatSchema.parse(format); if (ids.has(parsed.formatId)) throw new Error("Duplicate number format."); ids.add(parsed.formatId); } }
  if (value.cellStyles !== undefined) WorkbookCellStylesSchema.parse(value.cellStyles);
  if (value.themeCss !== undefined && value.themeCss !== sharedThemeCss) encodeThemeCss(value.themeCss);
  if (!Array.isArray(value.sheets) || !value.sheets.length || !Array.isArray(value.axisSizes) || !Array.isArray(value.formulaIndex) || !Array.isArray(value.richTextCells) || !Array.isArray(value.visualRules)) throw new Error("Invalid workbook catalog lists.");
  const ids = new Set<string>(), names = new Set<string>();
  for (const sheet of value.sheets) {
    const metadata = WorkbookSheetSchema.parse(workbookV3SheetMetadata(sheet));
    for (const link of metadata.hyperlinks ?? []) validateWorkbookHyperlink(link);
    for (const link of sheet.objectHyperlinks ?? []) validateWorkbookHyperlink(WorkbookObjectHyperlinkSchema.parse(link));
    if (sheet.drawingCopies) {
      const copies = new Set<string>();
      for (const item of sheet.drawingCopies) {
        const copy = drawingCopySchema.parse(item);
        if (copies.has(copy.nodeId)) throw new Error("Duplicate drawing.");
        copies.add(copy.nodeId);
      }
    }
    if (sheet.drawingRemovals && (!Array.isArray(sheet.drawingRemovals) || sheet.drawingRemovals.some((id: unknown) => typeof id !== "string" || !id)))
      throw new Error("Invalid removed drawing identity.");
    if (sheet.drawingChanges || sheet.drawingOrder) {
      const changes = new Set<string>();
      for (const item of sheet.drawingChanges ?? []) {
        const entry = drawingChangeSchema.parse(item);
        if (entry.axis > value.axisEdits.length || changes.has(entry.nodeId)) throw new Error("Invalid drawing change.");
        changes.add(entry.nodeId);
      }
      if (sheet.drawingOrder && (!Array.isArray(sheet.drawingOrder) || sheet.drawingOrder.some((id: unknown) => !id || typeof id !== "string") ||
          new Set(sheet.drawingOrder).size !== sheet.drawingOrder.length)) throw new Error("Invalid drawing order.");
    }
    if (sheet.commentThreads !== undefined) {
      const existing = shared.sheets.find(s=>s.sheetId===sheet.sheetId);
      if (sheet.commentThreads !== existing?.commentThreads) {
        if (!Array.isArray(sheet.commentThreads)) throw new Error("Invalid comment directory.");
        const ids=new Set<string>();
        for (const item of sheet.commentThreads) {
          const t=threadSchema.parse(item);
          if (ids.has(t.id) || !t.range && t.status!=="needs_reanchor" || t.format==="classic" && t.replies.length)
              throw new Error("Invalid comment thread.");
          ids.add(t.id);
        }
      }
    }
    for (const table of metadata.tables ?? []) if (table.columns.length !== table.range.to.column - table.range.from.column + 1 || new Set(table.columns.map(column => column.name.toLowerCase())).size !== table.columns.length) throw new Error("Invalid table columns after structural edit.");
    if (ids.has(sheet.sheetId) || names.has(sheet.name.toLowerCase())) throw new Error("Duplicate workbook sheet.");
    ids.add(sheet.sheetId); names.add(sheet.name.toLowerCase());
    if (!/^[A-Za-z0-9_-]+$/.test(sheet.sheetId) || !Number.isSafeInteger(sheet.rowCount) || sheet.rowCount < 1 || sheet.rowCount > 1048576 || !Number.isSafeInteger(sheet.columnCount) || sheet.columnCount < 1 || sheet.columnCount > 16384 || !Array.isArray(sheet.tileIds) || sheet.tileIds.some((id: string) => !id.startsWith(sheet.sheetId + ".t"))) throw new Error("Invalid workbook catalog scope.");
    if (sheet.copiedTableSources !== undefined) {
      if (!Array.isArray(sheet.copiedTableSources)) throw new Error("Invalid copied table sources.");
      const tables = new Set<string>();
      for (const mapping of sheet.copiedTableSources) {
        if (!mapping || Object.keys(mapping).sort().join() !== "columns,sourceTableId,tableId" || typeof mapping.tableId !== "string" || !mapping.tableId || typeof mapping.sourceTableId !== "string" || !mapping.sourceTableId || tables.has(mapping.tableId) || !Array.isArray(mapping.columns)) throw new Error("Invalid copied table mapping.");
        tables.add(mapping.tableId); const columns = new Set<string>();
        for (const column of mapping.columns) { if (!column || Object.keys(column).sort().join() !== "columnId,sourceColumnId" || typeof column.columnId !== "string" || !column.columnId || typeof column.sourceColumnId !== "string" || !column.sourceColumnId || columns.has(column.columnId)) throw new Error("Invalid copied column mapping."); columns.add(column.columnId); }
      }
    }
  }
  if (!value.sheets.some(sheet => workbookV3SheetMetadata(sheet).visibility === "visible")) throw new Error("At least one worksheet must remain visible.");
  const existingFormulas = new Map((shared.formulaIndex ?? []).map(formula => [formula.sheetId + "\0" + formula.row + "\0" + formula.column, formula.expression]));
  for (const formula of value.formulaIndex) {
    if (!formula || Object.keys(formula).sort().join() !== "column,expression,row,sheetId" || !ids.has(formula.sheetId) || typeof formula.expression !== "string") throw new Error("Invalid catalog formula.");
    WorkbookCoordinateSchema.parse({ row: formula.row, column: formula.column }); if (existingFormulas.get(formula.sheetId + "\0" + formula.row + "\0" + formula.column) !== formula.expression) parseFormula(formula.expression, formula);
  }
  if (!Array.isArray(value.definedNames)) throw new Error("Invalid named definitions.");
  for (const name of value.definedNames) { const definition = WorkbookDefinedNameSchema.parse(name); if (definition.sheetId && !ids.has(definition.sheetId)) throw new Error("Unknown name scope."); parseFormula(definition.expression, definition.origin); }
  if (!value.filterOverrides || typeof value.filterOverrides !== "object" || Array.isArray(value.filterOverrides)) throw new Error("Invalid filter catalog.");
  for (const [id, record] of Object.entries(value.filterOverrides)) { if (!ids.has(id) || !record) throw new Error("Unknown filter scope."); validateV3FilterState(record.state); }
  for (const size of value.axisSizes) {
    const sheet = value.sheets.find(sheet => sheet.sheetId === size?.sheetId);
    if (!size || !sheet || !["row", "column"].includes(size.axis) || !Number.isSafeInteger(size.index) || size.index < 0 || size.index >= (size.axis === "row" ? sheet.rowCount : sheet.columnCount) || size.pixels !== null && (!Number.isFinite(size.pixels) || size.pixels < 0 || size.pixels > (size.axis === "row" ? 409 / .75 : 1785)) || !Number.isSafeInteger(size.clock) || size.clock < 0) throw new Error("Invalid catalog axis size.");
    if (size.hidden !== undefined && typeof size.hidden !== "boolean") throw new Error("Invalid axis visibility.");
    ItemIdSchema.parse(size.opId);
  }
  for (const cell of value.richTextCells) { if (!cell || !ids.has(cell.sheetId) || typeof cell.text !== "string" || !Array.isArray(cell.runs) || cell.runs.some((run: { text?: unknown }) => !run || typeof run.text !== "string")) throw new Error("Invalid rich cell catalog."); WorkbookCoordinateSchema.parse({ row: cell.row, column: cell.column }); }
  const ruleIds = new Set<string>();
  for (const rule of value.visualRules) {
    validateWorkbookV3VisualRule(rule);
    if (!ids.has(rule.sheetId)) throw new Error("Unknown visual rule scope.");
    if (ruleIds.has(rule.ruleId)) throw new Error("Duplicate visual rule identity.");
    ruleIds.add(rule.ruleId);
  }
  if (!Array.isArray(value.axisEdits) || value.axisEdits.length > 10000) throw new Error("Structural edit budget exceeded.");
  for (const edit of value.axisEdits) if (!edit || !["row", "column"].includes(edit.axis) || !["insert", "delete"].includes(edit.action) || !Number.isSafeInteger(edit.index) || edit.index < 0 || !Number.isSafeInteger(edit.count) || edit.count < 1 || edit.index + edit.count > (edit.axis === "row" ? 1048576 : 16384)) throw new Error("Invalid structural edit.");
  validateAxisShifts(value.axisEdits);
  for (const edit of value.axisEdits) if (edit.drawingOffsets !== undefined) {
    if (!edit.drawingOffsets || typeof edit.drawingOffsets !== "object" || Array.isArray(edit.drawingOffsets)) throw new Error("Invalid drawing offsets after structural edit.");
    for (const offsets of Object.values(edit.drawingOffsets as NonNullable<WorkbookV3AxisEdit["drawingOffsets"]>)) if (!offsets || ![offsets.fromPt, offsets.toPt].every(value => Number.isFinite(value) && Math.abs(value) <= 27273042316900 / 12700)) throw new Error("Invalid drawing offsets after structural edit.");
  }
}
export function validateAxisShifts(edits: readonly WorkbookV3AxisEdit[]): void {
  let prior: CatalogVersion | undefined;
  for (const { shift, action, axis, count, index } of edits) if (shift) {
    ItemIdSchema.parse(shift.opId);
    const { rows, columns, template, clock } = shift, size = axis === "row" ? rows : columns;
    if (!Number.isSafeInteger(clock) || clock < 1 || prior && (clock < prior.clock ||
        clock === prior.clock && (prior.opId.actor !== shift.opId.actor || prior.opId.seq !== shift.opId.seq)) || typeof shift.name !== "string" ||
        !Number.isSafeInteger(rows) || rows < 0 || rows > 1048576 || !Number.isSafeInteger(columns) || columns < 0 || columns > 16384 ||
        index > size || (action === "delete" ? index + count > size : size + count > (axis === "row" ? 1048576 : 16384)) ||
        template !== undefined && (action !== "insert" || !Number.isSafeInteger(template) || template < 0 || template >= size) ||
        !Array.isArray(shift.seeds)) throw new Error("Invalid workbook axis shift.");
    prior = shift;
    for (const seed of shift.seeds) {
      checkWorkbookCoordinate(seed.row, seed.column);
      checkWorkbookCell(seed.cell);
      if (seed.cell.formula) parseFormula(seed.cell.formula, seed);
    }
  }
}
export function workbookV3ShiftIndex(value: number, edit: WorkbookV3AxisEdit): number | undefined {
  if (edit.action === "delete" && value >= edit.index && value < edit.index + edit.count) return undefined;
  return value < edit.index ? value : value + (edit.action === "insert" ? edit.count : -edit.count);
}
export function workbookV3ShiftRange(range: WorkbookRange, edit: WorkbookV3AxisEdit): WorkbookRange | undefined {
  const first = range.from[edit.axis], last = range.to[edit.axis];
  let from = workbookV3ShiftIndex(first, edit), to = workbookV3ShiftIndex(last, edit);
  if (edit.action === "delete") {
    if (first >= edit.index && last < edit.index + edit.count) return undefined;
    from ??= edit.index; to ??= edit.index - 1;
  }
  if (from === undefined || to === undefined || from > to) return undefined;
  return { from: { ...range.from, [edit.axis]: from }, to: { ...range.to, [edit.axis]: to } };
}
/** Shift typed ranges, rule origins, absolute filter columns and their formula sources together. */
export function workbookV3ShiftMetadata(value: KernelValue, edit: WorkbookV3AxisEdit | undefined, rewrite?: (expression: string, from: { row: number; column: number }, to: { row: number; column: number }) => string, origin = { row: 0, column: 0 }, formulaContext = false): KernelValue {
  if (value === null || typeof value !== "object") return typeof value === "string" && value.startsWith("=") && formulaContext && rewrite ? rewrite(value, origin, edit ? { ...origin, [edit.axis]: workbookV3ShiftIndex(origin[edit.axis], edit) ?? edit.index } : origin) : value;
  if (Array.isArray(value)) return value.map(item => workbookV3ShiftMetadata(item, edit, rewrite, origin, formulaContext)).filter(item => item !== null);
  const object = value as Readonly<Record<string, KernelValue>>, range = value as unknown as WorkbookRange;
  if (range.from && range.to && typeof range.from.row === "number" && typeof range.from.column === "number" && typeof range.to.row === "number" && typeof range.to.column === "number") return (edit ? workbookV3ShiftRange(range, edit) ?? null : range) as unknown as KernelValue;
  if (edit && typeof object.row === "number" && typeof object.column === "number") return { ...object, [edit.axis]: workbookV3ShiftIndex(object[edit.axis] as number, edit) ?? edit.index };
  if (typeof object.column === "number" && edit?.axis === "column" && workbookV3ShiftIndex(object.column, edit) === undefined) return null;
  const ownOrigin = object.origin as unknown as { row: number; column: number } | undefined;
  if (ownOrigin && typeof ownOrigin.row === "number" && typeof ownOrigin.column === "number") origin = ownOrigin;
  const result: Record<string, KernelValue> = {};
  for (const [key, item] of Object.entries(object)) {
    if (key === "location" && typeof item === "string" && !object.url && rewrite) {
      result.location = rewrite("=" + item, origin, origin).slice(1);
      continue;
    }
    if (edit && key === "print" && item) {
      result.print = shiftWorkbookPrint(item as unknown as import("../../contracts/workbook.js").WorkbookPrint,edit) as unknown as KernelValue;
      continue;
    }
    if (edit && key === "frozen" && item && typeof item === "object" && !Array.isArray(item)) {
      const frozen = item as { rows: number; columns: number }, key = edit.axis === "row" ? "rows" : "columns", boundary = frozen[key];
      const shift = edit.index < boundary ? edit.action === "insert" ? edit.count : -Math.min(edit.count, boundary - edit.index) : 0;
      result.frozen = { ...frozen, [key]: boundary + shift }; continue;
    }
    const shifted = key === "column" && edit?.axis === "column" && typeof item === "number" ? workbookV3ShiftIndex(item, edit) ?? null : workbookV3ShiftMetadata(item, edit, rewrite, origin, /^(?:expression|formulas|activeFormula|calculatedFormula|totalFormula)$/.test(key));
    if (shifted !== null || item === null) result[key] = shifted;
  }
  if (Object.prototype.hasOwnProperty.call(object, "range") && !Object.prototype.hasOwnProperty.call(result, "range")) return null;
  if (Array.isArray(result.ranges) && !result.ranges.length) return null;
  if (Array.isArray(result.keys) && !result.keys.length) return null;
  return result;
}
