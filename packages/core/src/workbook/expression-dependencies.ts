import type { DeepReadonly } from "../runtime.js";
import type { WorkbookReadView } from "./read-view.js";
import type { FormulaExpression } from "./formula.js";
import { parseFormula } from "./formula.js";
import { type WorkbookNameContext, type WorkbookReferenceArea, type WorkbookReferenceLocation, type WorkbookReferenceResult } from "./reference.js";
import type { WorkbookAutoFilter, WorkbookDefinedName } from "../contracts/workbook.js";

export function filterInputs(sheetId: string, filter: DeepReadonly<WorkbookAutoFilter>, add: (area: WorkbookReferenceArea) => void): void {
  if (filter.range.from.row >= filter.range.to.row) return;
  for (const { column, criterion } of filter.columns) if (criterion)
    add({ sheetId, from: { row: filter.range.from.row + 1, column }, to: { row: filter.range.to.row, column } });
}

/** Shared, bounded source-reference discovery for calculation and validation.
 * Reference rectangles stay compact; function evaluation remains separate. */
export function workbookExpressionDependencies(model: Pick<WorkbookReadView, "references" | "workbook">, expression: FormulaExpression, origin: WorkbookReferenceLocation,
  step: () => void, add: (area: DeepReadonly<WorkbookReferenceArea>) => void, call?: (name: string) => void,
  resolve: (expression: FormulaExpression, at: WorkbookReferenceLocation, context: WorkbookNameContext) => WorkbookReferenceResult = (expression, at, context) => model.references.resolveExpression(expression, at, context),
  options: { readonly onName?: (definition: DeepReadonly<WorkbookDefinedName>, location: WorkbookReferenceLocation, context: WorkbookNameContext) => void; readonly includeFilterRanges?: boolean; readonly context?: WorkbookNameContext } = {}): void {
  const workbook = model.workbook, sheets = workbook.sheets, references = model.references;
  const seen = new Set<string>();
  const emit = (area: DeepReadonly<WorkbookReferenceArea>): void => {
    const identity = [area.sheetId, area.from.row, area.from.column, area.to.row, area.to.column].join(".");
    if (!seen.has(identity)) { seen.add(identity); add(area); }
  };
  const pending: { ast: FormulaExpression; at: WorkbookReferenceLocation; names: readonly { nameId: string; sheetId: string; unbound: boolean }[]; context: WorkbookNameContext }[] = [{ ast: expression, at: origin, names: [], context: options.context ?? {} }];
  while (pending.length) {
    step(); const { ast, at, names, context } = pending.pop()!;
    if (ast.kind === "call") {
      const name = ast.name.toUpperCase().replace(/^_XLFN\./, ""); call?.(name);
      if ((name === "SUMIF" || name === "AVERAGEIF") && ast.arguments.length === 3 && ast.arguments[0] && ast.arguments[2]) {
        const criteria = resolve(ast.arguments[0], at, context), sum = resolve(ast.arguments[2], at, context);
        if (criteria.kind === "ranges" && criteria.areas.length === 1 && sum.kind === "ranges" && sum.areas.length === 1) {
          const a = criteria.areas[0]!, b = sum.areas[0]!, to = { row: b.from.row + a.to.row - a.from.row, column: b.from.column + a.to.column - a.from.column };
          if (to.row < 1_048_576 && to.column < 16_384) emit({ sheetId: b.sheetId, from: b.from, to });
        }
      }
      if (name === "SUBTOTAL" && options.includeFilterRanges !== false) for (const sheet of sheets) for (const filter of [...sheet.autoFilter ? [sheet.autoFilter] : [], ...sheet.tables?.flatMap(table => table.autoFilter ? [table.autoFilter] : []) ?? []]) {
        filterInputs(sheet.sheetId, filter, area => { step(); emit(area); });
      }
      for (const argument of ast.arguments) if (argument) pending.push({ ast: argument, at, names, context });
    } else if (ast.kind === "unary") pending.push({ ast: ast.operand, at, names, context });
    else if (ast.kind === "binary" && ![",", " ", ":"].includes(ast.operator)) pending.push({ ast: ast.left, at, names, context }, { ast: ast.right, at, names, context });
    else if (["cell", "range", "axisRange", "structured", "name", "binary"].includes(ast.kind)) {
      const bound = resolve(ast, at, context);
      if (bound.kind === "ranges") { for (const area of bound.areas) { step(); emit(area); } }
      // A reference-valued name can still contain calculation/visibility
      // dependencies in INDEX/IF parameters. Successful binding does not make
      // its defining expression irrelevant to dependency or volatility flags.
      if (ast.kind === "binary") pending.push({ ast: ast.left, at, names, context }, { ast: ast.right, at, names, context });
      if (ast.kind === "name") {
        const boundName = references.bindName(ast, at, context);
        if (boundName?.kind === "name") {
          const definition = boundName.definition;
          options.onName?.(definition, boundName.location, boundName.context);
          const identity = { nameId: definition.nameId, sheetId: boundName.location.sheetId, unbound: !!boundName.context.unboundSheet };
          if (!names.some(item => item.nameId === identity.nameId && item.sheetId === identity.sheetId && item.unbound === identity.unbound)) pending.push({ ast: parseFormula(definition.expression, definition.origin), at: boundName.location, names: [...names, identity], context: boundName.context });
        }
      }
    }
  }
}
