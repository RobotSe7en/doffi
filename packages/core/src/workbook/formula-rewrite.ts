import { WorkbookSheetSchema } from "../contracts/workbook.js";
import { checkLimit, invalid } from "../document/validation.js";
import { MAX_SHEET_COLUMNS, MAX_SHEET_ROWS } from "./limits.js";
import { parseFormula, type FormulaCell, type FormulaExpression, type FormulaOrigin } from "./formula.js";
import { checkFormulaOrigin, printFormula } from "./formula-print.js";
import { bindStructuredReference, type FormulaTableDefinition } from "./formula-table-binding.js";

export interface FormulaLocation extends FormulaOrigin { readonly sheet: string }
export interface FormulaRectangle { readonly from: FormulaOrigin; readonly to: FormulaOrigin }
export type FormulaReferenceChange =
  | { readonly kind: "copy" }
  | { readonly kind: "copySheet"; readonly from: string; readonly to: string }
  | { readonly kind: "axis"; readonly sheet: string; readonly axis: "row" | "column"; readonly action: "insert" | "delete"; readonly index: number; readonly count: number }
  | { readonly kind: "move"; readonly sheet: string; readonly range: FormulaRectangle; readonly target: FormulaLocation }
  | { readonly kind: "sort"; readonly sheet: string; readonly range: FormulaRectangle }
  | { readonly kind: "renameSheet"; readonly from: string; readonly to: string }
  | { readonly kind: "deleteSheet"; readonly sheet: string }
  | { readonly kind: "renameName"; readonly nameId: string; readonly to: string }
  | { readonly kind: "convertTable"; readonly table: string }
  | { readonly kind: "renameTable"; readonly from: string; readonly to: string }
  | { readonly kind: "renameColumn"; readonly table: string; readonly from: string; readonly to: string }
  | { readonly kind: "deleteColumn"; readonly table: string; readonly column: string };
export interface FormulaRewriteBindings {
  /** The table containing this formula, for unqualified structured references. */
  readonly table?: string;
  /** Required only when a bare identifier might name the table being renamed. */
  readonly isTableName?: (name: string, sheet: string, workbook?: 0) => boolean;
  readonly tables?: readonly FormulaTableDefinition[];
  /** Complete tables relocating with the containing range keep their native
   * structured bindings, including current-row selectors. */
  readonly movedTables?: ReadonlySet<string>;
  /** Copies map explicitly cloned table identities and whole-sheet copies
   * also map local/global names; unrelated definitions retain their bindings. */
  readonly copiedNames?: ReadonlyMap<string, string>;
  readonly copiedTables?: ReadonlyMap<string, string>;
  readonly resolveName?: (name: string, sheet: string, explicit: boolean, workbook?: 0, localOnly?: boolean) => string | undefined;
  /** An empty calculated column retains relative row recipes for its future
   * data body. Absolute references still follow or invalidate source cells. */
  readonly preserveRelativeAxis?: boolean;
  /** Bare names inside a native defined-name expression bind globally. */
  readonly definedName?: boolean;
}
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
const refError = (): FormulaExpression => ({ kind: "error", value: "#REF!" });
const inside = (point: FormulaOrigin, range: FormulaRectangle): boolean => point.row >= range.from.row && point.row <= range.to.row && point.column >= range.from.column && point.column <= range.to.column;
function checkRectangle(range: FormulaRectangle): void {
  checkFormulaOrigin(range.from); checkFormulaOrigin(range.to);
  if (range.from.row > range.to.row || range.from.column > range.to.column) invalid("Invalid formula mapping rectangle.");
}
function intersect(a: FormulaRectangle, b: FormulaRectangle): FormulaRectangle | undefined {
  const from = { row: Math.max(a.from.row, b.from.row), column: Math.max(a.from.column, b.from.column) };
  const to = { row: Math.min(a.to.row, b.to.row), column: Math.min(a.to.column, b.to.column) };
  return from.row <= to.row && from.column <= to.column ? { from, to } : undefined;
}
/** At most four rectangles, independent of the number of covered cells. */
function subtract(a: FormulaRectangle, b: FormulaRectangle): FormulaRectangle[] {
  const overlap = intersect(a, b); if (!overlap) return [a];
  const pieces: FormulaRectangle[] = [];
  if (a.from.row < overlap.from.row) pieces.push({ from: a.from, to: { row: overlap.from.row - 1, column: a.to.column } });
  if (overlap.to.row < a.to.row) pieces.push({ from: { row: overlap.to.row + 1, column: a.from.column }, to: a.to });
  if (a.from.column < overlap.from.column) pieces.push({ from: { row: overlap.from.row, column: a.from.column }, to: { row: overlap.to.row, column: overlap.from.column - 1 } });
  if (overlap.to.column < a.to.column) pieces.push({ from: { row: overlap.from.row, column: overlap.to.column + 1 }, to: { row: overlap.to.row, column: a.to.column } });
  return pieces;
}

export function copyFormula(source: string, from: FormulaOrigin, to: FormulaOrigin): string {
  const ast = parseFormula(source, from); checkFormulaOrigin(to);
  if (from.row === to.row && from.column === to.column) return source;
  const output = printFormula(ast, to); parseFormula(output, to); return output;
}

/** Rewrite semantic references, never strings that happen to contain addresses. */
export function rewriteFormula(source: string, from: FormulaLocation, to: FormulaLocation, change: FormulaReferenceChange, bindings: FormulaRewriteBindings = {}): string {
  return rewriteBoundFormula(source, from, to, change, bindings);
}

// A table transaction can swap two headings. Resolve every reference against
// the original column names in one traversal, before installing the new ones.
export type BoundReferenceChange = FormulaReferenceChange |
  { readonly kind: "renameColumns"; readonly table: string; readonly names: ReadonlyMap<string, string> };
export function rewriteBoundFormula(source: string, from: FormulaLocation, to: FormulaLocation, change: BoundReferenceChange, bindings: FormulaRewriteBindings): string {
  const ast = parseFormula(source, from); checkFormulaOrigin(to);
  if (bindings.preserveRelativeAxis !== undefined && (typeof bindings.preserveRelativeAxis !== "boolean" || change.kind !== "axis")) invalid("Relative template preservation requires a typed axis change.");
  if (change.kind === "sort" || change.kind === "move") checkRectangle(change.range);
  if (change.kind === "sort") {
    if (!same(from.sheet, change.sheet) || !inside(from, change.range)) {
      if (!same(from.sheet, to.sheet) || from.row !== to.row || from.column !== to.column) invalid("A sort cannot move an outside formula.");
      return source;
    }
    if (!same(to.sheet, change.sheet) || !inside(to, change.range)) invalid("Sorted formula moved outside its range.");
    return copyFormula(source, from, to);
  }
  if (change.kind === "move") {
    checkFormulaOrigin(change.target);
    checkFormulaOrigin({ row: change.target.row + change.range.to.row - change.range.from.row, column: change.target.column + change.range.to.column - change.range.from.column });
  }
  if (change.kind === "axis") {
    const bound = change.axis === "row" ? MAX_SHEET_ROWS : MAX_SHEET_COLUMNS;
    if (!Number.isInteger(change.index) || !Number.isInteger(change.count) || change.index < 0 || change.count <= 0 || change.index + change.count > bound) invalid("Invalid formula axis change.");
  }
  if (change.kind === "renameSheet" && !WorkbookSheetSchema.shape.name.safeParse(change.to).success) invalid("Invalid renamed sheet.");
  if (change.kind === "copySheet" && (!WorkbookSheetSchema.shape.name.safeParse(change.to).success || !(same(from.sheet, change.from) ? same(to.sheet, change.to) : same(to.sheet, from.sheet))
    || from.row !== to.row || from.column !== to.column)) invalid("A worksheet copy requires its source/destination sheets and unchanged cell coordinates.");
  if (change.kind === "renameTable" || change.kind === "renameName") {
    const token = parseFormula("=" + change.to, from);
    if (change.to.length > 255 || token.kind !== "name" || token.sheet !== undefined || token.workbook !== undefined || token.name !== change.to) invalid("A renamed definition requires an unqualified identifier.");
  }
  if (change.kind === "renameColumn" && (!change.to || change.to.length > 255 || change.to.trim() !== change.to || /[\u0000-\u001f]/.test(change.to))) invalid("Invalid renamed table column.");
  const location = (cell: FormulaCell): FormulaLocation => ({ row: cell.row + (cell.absoluteRow ? 0 : from.row), column: cell.column + (cell.absoluteColumn ? 0 : from.column), sheet: cell.sheet || from.sheet });
  const cellAt = (point: FormulaLocation, template: FormulaCell): FormulaCell => ({ kind: "cell", row: point.row - (template.absoluteRow ? 0 : to.row), column: point.column - (template.absoluteColumn ? 0 : to.column),
    absoluteRow: template.absoluteRow, absoluteColumn: template.absoluteColumn, ...(template.sheet === undefined && same(point.sheet, to.sheet) ? {} : { sheet: template.sheet === "" && same(point.sheet, to.sheet) ? "" : point.sheet }) });
  function mapSheet(sheet: string): string | undefined {
    if (change.kind === "deleteSheet" && same(sheet, change.sheet)) return undefined;
    return (change.kind === "renameSheet" || change.kind === "copySheet") && same(sheet, change.from) ? change.to : sheet;
  }
  function mapPosition(point: FormulaLocation): FormulaLocation | undefined {
    const sheet = mapSheet(point.sheet); if (sheet === undefined) return undefined;
    if (change.kind === "axis" && same(point.sheet, change.sheet)) {
      const value = point[change.axis];
      if (change.action === "delete" && value >= change.index && value < change.index + change.count) return undefined;
      return { ...point, sheet, [change.axis]: value < change.index ? value : value + (change.action === "insert" ? change.count : -change.count) };
    }
    if (change.kind === "move" && same(point.sheet, change.sheet) && inside(point, change.range)) return { sheet: change.target.sheet, row: point.row + change.target.row - change.range.from.row, column: point.column + change.target.column - change.range.from.column };
    return { ...point, sheet };
  }
  function interval(start: number, end: number): [number, number] | undefined {
    if (change.kind !== "axis") return [start, end];
    const low = Math.min(start, end), high = Math.max(start, end);
    let first = low, last = high;
    if (change.action === "insert") {
      if (low >= change.index) first += change.count;
      if (high >= change.index) last += change.count;
    } else {
      if (high < change.index) return [start, end];
      if (low >= change.index + change.count) { first -= change.count; last -= change.count; }
      else {
        first = low < change.index ? low : change.index;
        last = high >= change.index + change.count ? high - change.count : change.index - 1;
        if (last < first) return undefined;
      }
    }
    return start <= end ? [first, last] : [last, first];
  }
  function rectangleExpression(range: FormulaRectangle, sheet: string, first: FormulaCell, last: FormulaCell): FormulaExpression {
    const a = cellAt({ ...range.from, sheet }, first), b = cellAt({ ...range.to, sheet }, last);
    return range.from.row === range.to.row && range.from.column === range.to.column ? a : { kind: "range", from: a, to: b };
  }
  function range(node: Extract<FormulaExpression, { kind: "range" }>): FormulaExpression {
    const first = location(node.from), last = location(node.to), sheet = mapSheet(first.sheet);
    if (sheet === undefined) return refError();
    if (change.kind === "axis" && bindings.preserveRelativeAxis
      && (change.axis === "row" ? !node.from.absoluteRow || !node.to.absoluteRow : !node.from.absoluteColumn || !node.to.absoluteColumn)) {
      const mapped = same(first.sheet, change.sheet) ? interval(first[change.axis], last[change.axis]) : [first[change.axis], last[change.axis]];
      const endpoint = (template: FormulaCell, point: FormulaLocation, index: number): FormulaExpression => {
        const absolute = change.axis === "row" ? template.absoluteRow : template.absoluteColumn;
        // A deleted absolute endpoint clips to the surviving rectangle. The
        // relative endpoint remains a recipe, including mixed-direction ranges.
        if (absolute && !mapped) return refError();
        return cellAt({ ...point, sheet, [change.axis]: absolute ? mapped![index]! : point[change.axis] + to[change.axis] - from[change.axis] }, template);
      };
      const a = endpoint(node.from, first, 0), b = endpoint(node.to, last, 1);
      return a.kind === "cell" && b.kind === "cell" ? { kind: "range", from: a, to: b } : refError();
    }
    if (change.kind === "axis" && same(first.sheet, change.sheet)) {
      const mapped = interval(first[change.axis], last[change.axis]); if (!mapped) return refError();
      return { kind: "range", from: cellAt({ ...first, sheet, [change.axis]: mapped[0] }, node.from), to: cellAt({ ...last, sheet, [change.axis]: mapped[1] }, node.to) };
    }
    if (change.kind === "move" && same(first.sheet, change.sheet)) {
      const rectangle = { from: { row: Math.min(first.row, last.row), column: Math.min(first.column, last.column) }, to: { row: Math.max(first.row, last.row), column: Math.max(first.column, last.column) } };
      const overlap = intersect(rectangle, change.range);
      if (overlap) {
        const fragments = subtract(rectangle, change.range).map(value => ({ range: value, sheet, origin: value.from }));
        const delta = { row: change.target.row - change.range.from.row, column: change.target.column - change.range.from.column };
        const moved = { from: { row: overlap.from.row + delta.row, column: overlap.from.column + delta.column }, to: { row: overlap.to.row + delta.row, column: overlap.to.column + delta.column } };
        // Overlapping destinations must not introduce a duplicated reference.
        let additions = [moved];
        for (const fragment of fragments) if (same(fragment.sheet, change.target.sheet)) additions = additions.flatMap(value => subtract(value, fragment.range));
        fragments.push(...additions.map(value => ({ range: value, sheet: change.target.sheet, origin: { row: value.from.row - delta.row, column: value.from.column - delta.column } })));
        // A chart/name vector observes union order. Keep a one-dimensional
        // source's leading, middle and trailing values in their original order
        // when only part of it is cut to another address or worksheet.
        if (rectangle.from.row === rectangle.to.row || rectangle.from.column === rectangle.to.column)
          fragments.sort((a, b) => a.origin.row - b.origin.row || a.origin.column - b.origin.column);
        checkLimit(fragments.length, 32);
        const expressions = fragments.map(value => rectangleExpression(value.range, value.sheet, node.from, node.to));
        return expressions.slice(1).reduce<FormulaExpression>((left, right) => ({ kind: "binary", operator: ",", left, right }), expressions[0]!);
      }
    }
    return { kind: "range", from: cellAt({ ...first, sheet }, node.from), to: cellAt({ ...last, sheet }, node.to) };
  }
  function visit(node: FormulaExpression): FormulaExpression {
    if (change.kind === "copy" && ["cell", "range", "axisRange"].includes(node.kind)) return node;
    if (node.kind === "cell") {
      const original = location(node), relative = change.kind === "axis" && bindings.preserveRelativeAxis && (change.axis === "row" ? !node.absoluteRow : !node.absoluteColumn);
      const point = relative && change.kind === "axis" ? { ...original, [change.axis]: original[change.axis] + to[change.axis] - from[change.axis] } : mapPosition(original);
      return point ? cellAt(point, node) : refError();
    }
    if (node.kind === "range") return range(node);
    if (node.kind === "axisRange") {
      const sourceSheet = node.sheet || from.sheet, sheet = mapSheet(sourceSheet); if (sheet === undefined) return refError();
      const start = node.from.index + (node.from.absolute ? 0 : from[node.axis]), end = node.to.index + (node.to.absolute ? 0 : from[node.axis]);
      if (change.kind === "move" && same(sourceSheet, change.sheet)) {
        const cell = (value: number, end: boolean): FormulaCell => {
          const endpoint = end ? node.to : node.from, absoluteRow = node.axis === "row" ? endpoint.absolute : true, absoluteColumn = node.axis === "column" ? endpoint.absolute : true;
          return { kind: "cell", row: (node.axis === "row" ? value : end ? MAX_SHEET_ROWS - 1 : 0) - (absoluteRow ? 0 : from.row),
            column: (node.axis === "column" ? value : end ? MAX_SHEET_COLUMNS - 1 : 0) - (absoluteColumn ? 0 : from.column), absoluteRow, absoluteColumn, sheet: sourceSheet };
        };
        const rectangle = { from: { row: node.axis === "row" ? Math.min(start, end) : 0, column: node.axis === "column" ? Math.min(start, end) : 0 }, to: { row: node.axis === "row" ? Math.max(start, end) : MAX_SHEET_ROWS - 1, column: node.axis === "column" ? Math.max(start, end) : MAX_SHEET_COLUMNS - 1 } };
        if (intersect(rectangle, change.range)) return range({ kind: "range", from: cell(Math.min(start, end), false), to: cell(Math.max(start, end), true) });
      }
      let positions = change.kind === "axis" && same(sourceSheet, change.sheet) && node.axis === change.axis ? interval(start, end) : [start, end];
      if (change.kind === "axis" && bindings.preserveRelativeAxis && node.axis === change.axis && (!node.from.absolute || !node.to.absolute)) {
        const mapped = positions;
        const single = (value: number, absolute: boolean, index: number): number | undefined => absolute ? mapped?.[index] : value + to[node.axis] - from[node.axis];
        const a = single(start, node.from.absolute, 0), b = single(end, node.to.absolute, 1); positions = a === undefined || b === undefined ? undefined : [a, b];
      }
      if (!positions) return refError();
      return { ...node, from: { ...node.from, index: positions[0]! - (node.from.absolute ? 0 : to[node.axis]) }, to: { ...node.to, index: positions[1]! - (node.to.absolute ? 0 : to[node.axis]) },
        ...(node.sheet === undefined && same(sheet, to.sheet) ? {} : { sheet: node.sheet === "" && same(sheet, to.sheet) ? "" : sheet }) };
    }
    if (node.kind === "name") {
      if (change.kind === "copySheet") {
        const binding = bindings.resolveName?.(node.name, node.sheet || from.sheet, node.sheet !== undefined, node.workbook, node.sheet === "");
        const copiedName = binding === undefined ? undefined : bindings.copiedNames?.get(binding);
        if (copiedName !== undefined) return { kind: "name", name: copiedName,
          ...(node.sheet === "" ? { sheet: "" } : bindings.definedName || node.sheet !== undefined || node.workbook === 0 || !same(from.sheet, change.from) ? { sheet: change.to } : {}) };
        const table = node.sheet === undefined && bindings.isTableName?.(node.name, from.sheet, node.workbook) ? bindings.copiedTables?.get(node.name.toUpperCase()) : undefined;
        if (table !== undefined) return { ...node, name: table };
      }
      if (change.kind === "copy") {
        if (bindings.copiedNames?.size) {
          const id = bindings.resolveName?.(node.name, node.sheet || from.sheet, node.sheet !== undefined, node.workbook, node.sheet === "");
          const name = id !== undefined && bindings.copiedNames.get(id);
          if (name) return { ...node, name, ...(node.sheet ? { sheet: to.sheet } : {}) };
        }
        const copiedTable = node.sheet === undefined && bindings.isTableName?.(node.name, from.sheet, node.workbook) ? bindings.copiedTables?.get(node.name.toUpperCase()) : undefined;
        if (copiedTable !== undefined) return { ...node, name: copiedTable };
        if (node.workbook === 0 || node.sheet !== undefined) return node;
        const binding = bindings.resolveName?.(node.name, from.sheet, false), local = bindings.resolveName?.(node.name, from.sheet, true, undefined, true);
        if (binding !== undefined && binding !== local && binding !== bindings.resolveName?.(node.name, to.sheet, false)
          || binding === undefined && bindings.isTableName?.(node.name, from.sheet) && !bindings.isTableName(node.name, to.sheet)) return { ...node, workbook: 0 };
        return node;
      }
      const sheet = node.workbook === 0 ? from.sheet : mapSheet(node.sheet || from.sheet); if (sheet === undefined) return refError();
      if (change.kind === "move" && node.workbook === undefined && node.sheet === undefined && bindings.resolveName) {
        if (bindings.isTableName?.(node.name, from.sheet)) return bindings.isTableName(node.name, to.sheet) ? node : { ...node, workbook: 0 };
        const binding = bindings.resolveName(node.name, from.sheet, false);
        if (binding !== undefined && binding === bindings.resolveName(node.name, to.sheet, false)) return node;
        if (binding !== undefined && binding !== bindings.resolveName(node.name, from.sheet, true, undefined, true)) return { ...node, workbook: 0 };
      }
      if (change.kind === "renameName" && bindings.resolveName?.(node.name, node.sheet || from.sheet, node.sheet !== undefined, node.workbook, node.sheet === "") === change.nameId) return { ...node, name: change.to };
      if (node.sheet !== "" && change.kind === "convertTable" && same(node.name, change.table) && bindings.isTableName?.(node.name, node.sheet || from.sheet, node.workbook))
        return visit({ kind: "structured", table: node.name, columns: [], selectors: [] });
      if (change.kind === "deleteSheet" && node.sheet === undefined && bindings.isTableName?.(node.name, from.sheet, node.workbook)
        && bindings.tables?.some(table => same(table.name, node.name) && same(table.sheet, change.sheet))) return refError();
      if (node.sheet !== "" && change.kind === "renameTable" && same(node.name, change.from)) {
        if (!bindings.isTableName) invalid("Bare table rename requires resolved name bindings.");
        if (bindings.isTableName(node.name, node.sheet || from.sheet, node.workbook)) {
          if (node.sheet === undefined && node.workbook === undefined && bindings.resolveName?.(change.to, to.sheet, false) !== undefined)
            return { kind: "name", name: change.to, workbook: 0 };
          return { ...node, name: change.to };
        }
      }
      if (node.workbook === 0) return node;
      return { ...node, ...(node.sheet === undefined && same(sheet, to.sheet) ? {} : { sheet: node.sheet === "" && same(sheet, to.sheet) ? "" : sheet }) };
    }
    if (node.kind === "structured") {
      const table = node.table ?? bindings.table;
      if (change.kind === "copy") {
        const copied = node.table === undefined ? undefined : bindings.copiedTables?.get(node.table.toUpperCase());
        return copied === undefined ? node : { ...node, table: copied };
      }
      if (change.kind === "copySheet" && node.table !== undefined) {
        const copied = bindings.copiedTables?.get(node.table.toUpperCase()); return copied === undefined ? node : { ...node, table: copied };
      }
      if (change.kind === "deleteColumn" && table !== undefined && same(table, change.table) && node.columns.some(column => same(column, change.column))) {
        if (node.columns.length === 1) return refError();
        const definition = bindings.tables?.find(definition => same(definition.name, table));
        if (!definition) invalid("Deleting a table column requires its source definition.");
        const first = definition.columns.findIndex(column => same(column, node.columns[0]!)), last = definition.columns.findIndex(column => same(column, node.columns[1]!));
        if (first < 0 || last < 0) return refError();
        const remaining = definition.columns.slice(Math.min(first, last), Math.max(first, last) + 1).filter(column => !same(column, change.column));
        if (!remaining.length) return refError();
        return { ...node, columns: first <= last ? [remaining[0]!, remaining.at(-1)!] : [remaining.at(-1)!, remaining[0]!] };
      }
      if (change.kind === "convertTable" && table !== undefined && same(table, change.table)) {
        const bound = bindStructuredReference(node, from, bindings.tables ?? [], bindings.table);
        if ("error" in bound) return { kind: "error", value: bound.error };
        if (!bound.range) return refError();
        const cell = (point: FormulaOrigin): FormulaCell => ({ kind: "cell", ...point, absoluteRow: true, absoluteColumn: true,
          ...(same(bound.sheet, to.sheet) ? {} : { sheet: bound.sheet }) });
        return { kind: "range", from: cell(bound.range.from), to: cell(bound.range.to) };
      }
      if (change.kind === "deleteSheet" && table !== undefined && bindings.tables?.some(definition => same(definition.name, table) && same(definition.sheet, change.sheet))) return refError();
      if (change.kind === "move" && (!same(from.sheet, to.sheet) || from.row !== to.row || from.column !== to.column)) {
        if (table !== undefined && bindings.movedTables?.has(table.toUpperCase())) return node;
        if (node.selectors.includes("thisRow")) {
          if (!bindings.tables) invalid("Moving a current-row table formula requires table geometry.");
          const bound = bindStructuredReference(node, from, bindings.tables, bindings.table);
          if ("error" in bound) return { kind: "error", value: bound.error };
          if (!bound.range) return refError();
          const cell = (point: FormulaOrigin): FormulaCell => ({ kind: "cell", row: point.row - from.row, column: point.column, absoluteRow: false, absoluteColumn: true,
            ...(same(bound.sheet, from.sheet) ? {} : { sheet: bound.sheet }) });
          return range({ kind: "range", from: cell(bound.range.from), to: cell(bound.range.to) });
        }
        if (node.table === undefined) {
          if (table === undefined) invalid("Moving an unqualified table formula requires its containing table.");
          return { ...node, table };
        }
      }
      if (change.kind === "renameTable" && node.table !== undefined && same(node.table, change.from)) return { ...node, table: change.to };
      if (change.kind === "renameColumn" || change.kind === "renameColumns") {
        if (table === undefined) invalid("Unqualified table column rename requires a containing table binding.");
        if (same(table, change.table)) return { ...node, columns: node.columns.map(column => change.kind === "renameColumns"
          ? change.names.get(column.toLowerCase()) ?? column : same(column, change.from) ? change.to : column) };
      }
      return node;
    }
    if (node.kind === "binary") return { ...node, left: visit(node.left), right: visit(node.right) };
    if (node.kind === "unary") return { ...node, operand: visit(node.operand) };
    if (node.kind === "call") return { ...node, arguments: node.arguments.map(argument => argument === null ? null : visit(argument)) };
    return node;
  }
  const rewritten = visit(ast);
  // Unaffected formulas retain their exact source bytes, so a small structural
  // edit does not rewrite every workbook chunk merely to canonicalize syntax.
  if (JSON.stringify(rewritten) === JSON.stringify(ast) && (from.row === to.row && from.column === to.column
    || JSON.stringify(parseFormula(source, to)) === JSON.stringify(rewritten))) return source;
  const output = printFormula(rewritten, to);
  // The parser rechecks generated identifiers, grammar, depth and token budgets.
  parseFormula(output, to); return output;
}
