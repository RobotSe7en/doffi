import type { ChunkManifest } from "../../chunk-package/schema.js";
import { PackagePathSchema } from "../../contracts/primitives.js";
import type { WorkbookMetadata, WorkbookSheet, WorkbookRange, WorkbookCellStyles, WorkbookAutoFilter, WorkbookFilterDate, WorkbookSort, WorkbookTable, WorkbookTableStyleReference } from "../../contracts/workbook.js";
import { WorkbookMetadataSchema, WorkbookCoordinateSchema } from "../../contracts/workbook.js";
import { checkLimit, DEFAULT_DOCUMENT_READ_LIMITS, invalid } from "../../document/validation.js";
import { validateSourceCss } from "../../document/css.js";
import { checkRange, checkNonOverlappingRanges } from "./range-admission.js";
import { parseFormula } from "../formula.js";
import { validateWorkbookHyperlink } from "../hyperlinks.js";
import { validatePrint } from "./print.js";
import { validateSheetBindings, validateAxisSizes, workbookSheetMetadata } from "./structure.js";
import { admitNativeBindings } from "./native-bindings.js";
import { workbookStyleRecord } from "./styles.js";
import type { WorkbookSharedData } from "./types.js";

/** Stored metadata is admitted on session open, before axis allocation or
 * formula work. Columnar packages can omit the default theme and format. */
export function admitWorkbookData(shared: WorkbookSharedData, manifest: ChunkManifest, themeCss: string): WorkbookSheet[] {
  const limits = DEFAULT_DOCUMENT_READ_LIMITS, budget = { nodes: 0 };
  const classes = new Set<string>(["cell-default"]);
  if (themeCss) validateSourceCss(themeCss, "stylesheet", limits, budget, classes);
  for (const [path, ref] of Object.entries(shared.assets ?? {})) {
    const declared = manifest.assetIndex[ref?.sha256];
    if (!PackagePathSchema.safeParse(path).success || !declared || declared.mimeType !== ref.mimeType || declared.byteLength !== ref.byteLength)
      invalid("Workbook asset declarations disagree with the manifest.");
  }
  const { annotations = [], ...native } = (shared.nativeMetadata ?? {}) as Record<string, unknown>;
  const sheets = shared.sheets.map(source => {
    validateSheetBindings(source, shared.axisEdits?.length ?? 0);
    const sheet = workbookSheetMetadata(source);
    if (sheet.sheetId !== source.sheetId || sheet.name !== source.name) invalid("Worksheet metadata disagrees with its descriptor.");
    return sheet;
  });
  if (shared.axisSizes) validateAxisSizes(shared.sheets, shared.axisSizes);
  const parsed = WorkbookMetadataSchema.safeParse({
    calculationMode: "auto", activeSheetId: sheets[0]!.sheetId, ...native, sheets, dateSystem: shared.dateSystem,
    names: shared.definedNames, numberFormats: shared.numberFormats ?? [{ formatId: "general", code: "General" }],
    ...(shared.cellStyles ? { cellStyles: shared.cellStyles } : {}),
  });
  if (!parsed.success) invalid("Invalid stored workbook metadata.");
  const workbook = parsed.data;
  const { ids, items, classExists, formatExists, cellStyleClasses } = validateWorkbookMetadata(workbook, classes, limits.maxNodes);
  for (const formula of shared.formulaIndex ?? []) {
    // Formula parsing already checks the cell coordinates and expression.
    if (!ids.has(formula.sheetId)) invalid("A stored formula belongs to an unknown worksheet.");
  }
  const original = shared.sourceSheets ? new Set(shared.sourceSheets.map(sheet => sheet.sheetId)) : ids;
  if (!ids.has(workbook.activeSheetId) && !original.has(workbook.activeSheetId) ||
    !shared.catalogStamp && native.activeSheetId !== undefined && !sheets.some(sheet => sheet.sheetId === workbook.activeSheetId && sheet.visibility === "visible"))
    invalid("A workbook needs a visible active worksheet.");
  for (const value of shared.styles) {
    const { cssClass, css, numberFormatId } = workbookStyleRecord(value);
    if (css !== undefined) validateSourceCss(css, "declarationList", limits, budget);
    formatExists(numberFormatId);
    if (cssClass === undefined) continue;
    if (typeof cssClass !== "string") invalid("Invalid workbook cell style.");
    let binding: string | undefined;
    for (const name of cssClass.split(/\s+/).filter(Boolean)) {
      classExists(name);
      if (cellStyleClasses.has(name)) {
        if (binding && binding !== name) invalid("Competing named style bindings.");
        binding = name;
      }
    }
  }
  for (const cell of shared.richTextCells ?? []) {
    if (!cell || !ids.has(cell.sheetId) || !WorkbookCoordinateSchema.safeParse({ row: cell.row, column: cell.column }).success ||
      typeof cell.text !== "string" || !Array.isArray(cell.runs)) invalid("Invalid rich cell.");
    let offset = 0;
    for (const run of cell.runs) {
      if (typeof run?.text !== "string" || !cell.text.startsWith(run.text, offset)) invalid("A rich cell disagrees with its text.");
      offset += run.text.length;
      if (run.cssClass !== undefined) classExists(run.cssClass);
    }
    if (offset !== cell.text.length) invalid("A rich cell disagrees with its text.");
  }
  for (const rule of shared.visualRules ?? []) if (rule?.kind === "dataBar") {
    for (const name of [rule.fillClass, rule.borderClass, rule.negativeFillClass, rule.negativeBorderClass, rule.axisClass])
      if (name !== undefined) classExists(name);
  }
  admitNativeBindings(workbook, annotations, manifest.documentId, original, classes, limits.maxNodes, items);
  return sheets;
}

function validateWorkbookCellStyles(styles: WorkbookCellStyles | undefined, classExists: (name: string) => void, formatExists: (id: string) => void, maxItems: number): { classes: Set<string>; items: number } {
  const classes = new Set<string>();
  if (!styles) return { classes, items: 0 };
  const items = styles.definitions.length + styles.names.length + styles.bindings.length; checkLimit(items, maxItems);
  const definitions = new Set<string>(), names = new Set<string>(); let normal = false;
  const styleExists = (id: string): void => { if (!definitions.has(id)) invalid("A named cell style refers to an undefined definition."); };
  const bindClass = (name: string): void => {
    classExists(name); if (classes.has(name)) invalid("A cell style class must have one definition or binding."); classes.add(name);
  };
  for (const definition of styles.definitions) {
    if (definitions.has(definition.styleId)) invalid("Cell style definition identities must be unique."); definitions.add(definition.styleId);
    bindClass(definition.cssClass); formatExists(definition.numberFormatId);
  }
  for (const name of styles.names) {
    styleExists(name.styleId);
    if (names.has(name.name.toUpperCase())) invalid("Named cell styles must have unique names."); names.add(name.name.toUpperCase());
    if (name.builtinId === 0) { if (normal) invalid("A workbook must not declare competing built-in Normal styles."); normal = true; }
  }
  for (const binding of styles.bindings) { styleExists(binding.styleId); bindClass(binding.cssClass); }
  return { classes, items };
}

function validateWorkbookRules(sheet: WorkbookSheet, ids: Set<string>, classExists: (name: string) => void, formatExists: (name: string | undefined) => void, maxItems: number): number {
  let items = 0;
  const priorities = new Set<number>();
  for (const rule of [...sheet.conditionalRules ?? [], ...sheet.dataValidations ?? []]) {
    items += 1 + rule.ranges.length; checkLimit(items, maxItems);
    if (ids.has(rule.ruleId)) invalid("Workbook rule identities must be unique."); ids.add(rule.ruleId);
    if ("priority" in rule) for (const range of rule.ranges) checkRange(range);
    if ("priority" in rule) {
      if (priorities.has(rule.priority)) invalid("Conditional rule priorities must be unique within a worksheet."); priorities.add(rule.priority);
    }
    if ("cssClass" in rule && rule.cssClass !== undefined) classExists(rule.cssClass);
    if ("numberFormatId" in rule) formatExists(rule.numberFormatId);
    if ("expression" in rule) parseFormula(rule.expression, rule.origin);
    if ("formulas" in rule) {
      const count = ["between", "notBetween"].includes(rule.operator) ? 2 : 1;
      if (rule.formulas.length !== count) invalid("A comparison rule has an invalid number of formulas.");
      for (const formula of rule.formulas) parseFormula(formula, rule.origin);
    }
    if (rule.kind === "colorScale") {
      if (rule.stopIfTrue) invalid("A color scale cannot stop subsequent conditional rules.");
      items += rule.stops.length;
      for (const [index, stop] of rule.stops.entries()) {
        classExists(stop.cssClass);
        if (stop.kind === "min" && index !== 0 || stop.kind === "max" && index !== rule.stops.length - 1) invalid("A color scale minimum or maximum must be at its corresponding end.");
        if (stop.kind === "formula") parseFormula(stop.expression, rule.origin);
      }
    }
  }
  // Overlapping validation definitions would make enforcement ambiguous.
  checkNonOverlappingRanges((sheet.dataValidations ?? []).flatMap(rule => rule.ranges));
  checkLimit(items, maxItems); return items;
}

function contains(outer: WorkbookRange, inner: WorkbookRange): boolean {
  return inner.from.row >= outer.from.row && inner.to.row <= outer.to.row && inner.from.column >= outer.from.column && inner.to.column <= outer.to.column;
}
function sortDefinition(sort: WorkbookSort, outer: WorkbookRange): number {
  checkRange(sort.range); if (!contains(outer, sort.range)) invalid("A sort definition exceeds its owning range.");
  const columns = new Set<number>();
  for (const key of sort.keys) {
    if (key.column < sort.range.from.column || key.column > sort.range.to.column || columns.has(key.column)) invalid("Sort keys must have unique columns within their range.");
    columns.add(key.column);
  }
  return columns.size + 1;
}
function dateFilter(date: WorkbookFilterDate): void {
  const fields = ["year", "month", "day", "hour", "minute", "second"] as const, end = fields.indexOf(date.grouping);
  for (const [index, key] of fields.entries()) if ((date[key] !== undefined) !== (index <= end)) invalid("A date filter must specify exactly the components of its grouping.");
  if (date.day !== undefined) {
    const leap = date.year % 4 === 0 && (date.year % 100 !== 0 || date.year % 400 === 0), days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
    // Excel's historical 1900-02-29 is a supported serial-calendar value.
    if (date.day > days[date.month! - 1]! && !(date.year === 1900 && date.month === 2 && date.day === 29)) invalid("A date filter has an impossible calendar day.");
  }
}
function filterDefinition(filter: WorkbookAutoFilter, maxItems: number): number {
  checkRange(filter.range); let count = 1; const columns = new Set<number>();
  for (const column of filter.columns) {
    if (column.column < filter.range.from.column || column.column > filter.range.to.column || columns.has(column.column)) invalid("Filter columns must be unique and within their range.");
    columns.add(column.column); count++;
    const criterion = column.criterion;
    if (criterion?.kind === "values") { count += criterion.values.length + criterion.dates.length; checkLimit(count, maxItems); for (const date of criterion.dates) dateFilter(date); }
    if (criterion?.kind === "custom") count += criterion.tests.length;
    if (criterion?.kind === "top" && criterion.percent && criterion.count > 100) invalid("A percentage filter exceeds one hundred percent.");
    checkLimit(count, maxItems);
  }
  if (filter.sort) count += sortDefinition(filter.sort, filter.range);
  return count;
}
function validateWorkbookTables(workbook: WorkbookMetadata, classExists: (name: string) => void, formatExists: (name: string | undefined) => void, maxItems: number): number {
  let count = 0;
  const regionCellStyles = (region: Pick<WorkbookTable, "headerCellStyleName" | "dataCellStyleName" | "totalCellStyleName">): void => {
    for (const key of ["headerCellStyleName", "dataCellStyleName", "totalCellStyleName"] as const) if (region[key] !== undefined) {
      count++;
    }
  };
  const styles = new Set<string>(), styleNames = new Set<string>(), tableIds = new Set<string>(), names = new Set((workbook.names ?? []).map(name => name.name.toUpperCase())), objectNames = new Set<string>();
  const differential = (style: { cssClass: string; numberFormatId?: string | undefined } | undefined): void => {
    if (style) { classExists(style.cssClass); formatExists(style.numberFormatId); count++; }
  };
  for (const style of workbook.tableStyles ?? []) {
    count += 1 + style.elements.length; checkLimit(count, maxItems);
    if (styles.has(style.styleId) || styleNames.has(style.name.toUpperCase())) invalid("Custom table style identities and names must be unique.");
    styles.add(style.styleId); styleNames.add(style.name.toUpperCase()); const regions = new Set<string>();
    for (const element of style.elements) {
      if (regions.has(element.region)) invalid("Custom table style regions must be unique."); regions.add(element.region); differential(element.style);
      if (!element.region.endsWith("Stripe") && element.size !== 1) invalid("Only table stripes may have a size greater than one.");
    }
  }
  const styleReference = (style: WorkbookTableStyleReference | undefined): void => {
    if (style?.kind === "custom" && !styles.has(style.styleId)) invalid("A custom table style reference is undefined.");
  };
  styleReference(workbook.defaultTableStyle);
  for (const sheet of workbook.sheets) {
    const tables = sheet.tables ?? [];
    // A sheet filter may include merged cells in its data rows. Tables
    // cannot overlap either a merge or an independently filtered region.
    checkNonOverlappingRanges([...tables.map(table => table.range), ...sheet.merges]);
    const filter = sheet.autoFilter;
    if (filter) {
      count += filterDefinition(filter, maxItems);
      const { from, to } = filter.range;
      if (tables.some(({ range }) => range.from.row <= to.row && from.row <= range.to.row &&
        range.from.column <= to.column && from.column <= range.to.column)) invalid("A table overlaps a worksheet filter.");
    }
    for (const table of tables) {
      count += 1 + table.columns.length; checkLimit(count, maxItems);
      const objectName = (table.objectName ?? table.name).toUpperCase(), token = parseFormula("=" + table.name, { row: 0, column: 0 });
      if (tableIds.has(table.tableId) || names.has(table.name.toUpperCase()) || objectNames.has(objectName) || token.kind !== "name" || token.sheet !== undefined || token.name !== table.name || /^[RC]$/i.test(table.name) || /^R\d+C\d+$/i.test(table.name) || table.name.toLowerCase().startsWith("_xlnm.")) invalid("Table identities, formula names and object names must be valid and unique.");
      tableIds.add(table.tableId); names.add(table.name.toUpperCase()); objectNames.add(objectName);
      const width = table.range.to.column - table.range.from.column + 1, height = table.range.to.row - table.range.from.row + 1;
      if (width !== table.columns.length || height < Number(table.header) + Number(table.totals) || table.totals && !table.totalsPreviouslyShown) invalid("Table dimensions, columns or total-row state are inconsistent.");
      styleReference(table.style);
      regionCellStyles(table);
      for (const key of ["headerStyle", "dataStyle", "totalStyle", "borderStyle", "headerBorderStyle", "totalBorderStyle"] as const) differential(table[key]);
      if (table.autoFilter) {
        const range = table.autoFilter.range, first = table.range.from, last = table.range.to;
        if (range.from.row !== first.row || range.from.column !== first.column || range.to.column !== last.column || range.to.row < last.row - Number(table.totals) || range.to.row > last.row) invalid("A table auto-filter must cover its data columns and body.");
        count += filterDefinition(table.autoFilter, maxItems);
      }
      if (table.sort) count += sortDefinition(table.sort, table.range);
      const columnIds = new Set<string>(), columnNames = new Set<string>();
      for (const [index, column] of table.columns.entries()) {
        if (columnIds.has(column.columnId) || columnNames.has(column.name.toUpperCase())) invalid("Table column identities and names must be unique within their table.");
        columnIds.add(column.columnId); columnNames.add(column.name.toUpperCase());
        if (column.totalFunction === "custom" && !column.totalFormula || column.totalFormula && column.totalFunction !== "custom")
          invalid("A custom table total requires exactly one custom formula source.");
        if (column.totalFormula && column.totalLabel !== undefined) invalid("A table total cell cannot contain both a formula and a label.");
        if (column.calculatedFormula) parseFormula(column.calculatedFormula, { row: table.range.from.row + Number(table.header), column: table.range.from.column + index });
        if (column.totalFormula) parseFormula(column.totalFormula, { row: table.range.to.row, column: table.range.from.column + index });
        for (const key of ["headerStyle", "dataStyle", "totalStyle"] as const) differential(column[key]);
        regionCellStyles(column);
      }
      checkLimit(count, maxItems);
    }
  }
  checkLimit(count, maxItems); return count;
}

function validateWorkbookMetadata(workbook: WorkbookMetadata, classes: ReadonlySet<string>, maxItems: number) {
  const ids = new Set<string>(), names = new Set<string>(); let visible = 0, items = 0;
  const classExists = (name: string): void => { if (/[\t\n\f\r ]/.test(name) || !classes.has(name)) invalid("A workbook dimension style is not defined."); };
  if (workbook.themeCssClass !== undefined) classExists(workbook.themeCssClass);
  if (workbook.columnWidthFontCssClass !== undefined) classExists(workbook.columnWidthFontCssClass);
  const formats = new Set<string>(), ruleIds = new Set<string>();
  for (const format of workbook.numberFormats) { if (formats.has(format.formatId)) invalid("Number format identities must be unique."); formats.add(format.formatId); }
  const formatExists = (id: string | undefined): void => { if (id !== undefined && !formats.has(id)) invalid("A workbook number format is not defined."); };
  const cellStyles = validateWorkbookCellStyles(workbook.cellStyles, classExists, formatExists, maxItems); items += cellStyles.items;
  for (const sheet of workbook.sheets) {
    if (ids.has(sheet.sheetId) || names.has(sheet.name.toUpperCase()) || sheet.name.startsWith("'") || sheet.name.endsWith("'")) invalid("Worksheet identities and names must be unique and valid.");
    ids.add(sheet.sheetId); names.add(sheet.name.toUpperCase()); if (sheet.visibility === "visible") visible++;
    classExists(sheet.defaultCssClass);
    if (sheet.tabCssClass !== undefined) { classExists(sheet.tabCssClass); if (sheet.tabColor !== undefined) invalid("A worksheet tab color must have one source."); }
    formatExists(sheet.defaultNumberFormatId);
    for (const row of sheet.rowDimensions) if (row.autoHeight === true && row.heightPt !== undefined)
      invalid("An automatic workbook row cannot also have a fixed source height.");
    for (const dimensions of [sheet.rowDimensions, sheet.columnDimensions]) {
      let previous = -1;
      for (const dimension of dimensions) {
        if (dimension.from > dimension.to || dimension.from <= previous) invalid("Workbook dimension spans must be ordered and non-overlapping.");
        previous = dimension.to; if (dimension.cssClass !== undefined) classExists(dimension.cssClass);
        formatExists(dimension.numberFormatId);
      }
    }
    items += sheet.rowDimensions.length + sheet.columnDimensions.length + sheet.merges.length + 1; checkLimit(items, maxItems);
    // Overlapping links would make a cell's navigation target ambiguous.
    checkNonOverlappingRanges((sheet.hyperlinks ?? []).map(link => link.range));
    for (const link of sheet.hyperlinks ?? []) validateWorkbookHyperlink(link);
    items += sheet.hyperlinks?.length ?? 0;
    if (sheet.print) items += validatePrint(sheet.print, classExists);
    items += validateWorkbookRules(sheet, ruleIds, classExists, formatExists, maxItems);
    checkLimit(items, maxItems);
  }
  if (!visible) invalid("A workbook needs a visible active worksheet.");
  const nameIds = new Set<string>(), scopedNames = new Map<string | undefined, Set<string>>();
  for (const name of workbook.names ?? []) {
    if (nameIds.has(name.nameId) || name.sheetId !== undefined && !ids.has(name.sheetId)) invalid("Defined name identities and scopes must be valid.");
    nameIds.add(name.nameId);
    const scope = scopedNames.get(name.sheetId) ?? new Set<string>();
    scopedNames.set(name.sheetId, scope);
    const key = name.name.toUpperCase();
    if (scope.has(key) || /^[RC]$/i.test(name.name) || /^R\d+C\d+$/i.test(name.name) || name.name.toLowerCase().startsWith("_xlnm.")) invalid("Defined names must be unique in their scope and must not use reserved names.");
    scope.add(key);
    const token = parseFormula("=" + name.name, { row: 0, column: 0 });
    if (token.kind !== "name" || token.sheet !== undefined || token.name !== name.name) invalid("A defined name is not a valid formula identifier.");
    parseFormula(name.expression, name.origin);
  }
  items += nameIds.size;
  items += validateWorkbookTables(workbook, classExists, formatExists, maxItems);
  checkLimit(items + formats.size, maxItems);
  return { ids, cellStyleClasses: cellStyles.classes, items: items + formats.size, classExists, formatExists };
}
