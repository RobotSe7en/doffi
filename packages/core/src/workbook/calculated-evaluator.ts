import type { WorkbookReadView, WorkbookScalarCell } from "./read-view.js";
import { workbookCalculationSource, type WorkbookCalculationResult } from "./calculation.js";
import { calculationCellKey } from "./calculation-source.js";
import { createWorkbookScalarKernel } from "./scalar.js";
import type { ScalarResolved, WorkbookScalarContext, WorkbookScalarEvaluator, WorkbookScalarLimits } from "./scalar.js";

/** Read rules, charts and expressions against one completed batch, including
 * long dependency chains and the exact time/locale used for that batch. */
export function createWorkbookCalculatedEvaluator(model: WorkbookReadView, calculation: WorkbookCalculationResult, limits: Partial<WorkbookScalarLimits> = {}): WorkbookScalarEvaluator {
  let source: ReturnType<typeof workbookCalculationSource> | undefined = workbookCalculationSource(model, calculation);
  const kernel = createWorkbookScalarKernel(source.model, limits, source.context, {
    cachedCell: location => source?.values.get(calculationCellKey(location)),
  });
  return Object.freeze({ evaluate: kernel.evaluate, cell: kernel.cell, dispose() { source = undefined; kernel.dispose(); } });
}

/** Evaluate expressions against the saved formula values of one revision.
 * Keep this explicit snapshot separate from the current calculation cache. */
export function createWorkbookCachedEvaluator(model: WorkbookReadView, limits: Partial<WorkbookScalarLimits> = {}, context: WorkbookScalarContext = {}): WorkbookScalarEvaluator {
  const kernel = createWorkbookScalarKernel(model, limits, context, {
    cachedCell: (_location, cell) => savedValue(cell),
  });
  return Object.freeze({ evaluate: kernel.evaluate, cell: kernel.cell, dispose: kernel.dispose });
}

function savedValue(cell: Pick<WorkbookScalarCell, "formula" | "value">): ScalarResolved {
  return cell.formula?.cacheState === "imported" || cell.formula?.cacheState === "valid"
    ? cell.value : { kind: "unavailable", reason: "calculation-required" };
}

/** Plane scans and visual point reads use the same authorized value table as
 * expressions. An unavailable result never falls through to an imported number. */
export function createWorkbookResolvedValues(view: WorkbookReadView, calculation?: WorkbookCalculationResult, cachedValues: WorkbookScalarContext = {}) {
  const source = calculation === undefined ? undefined : workbookCalculationSource(view, calculation);
  const read = (sheetId: string, row: number, column: number): ScalarResolved => {
    const cell = view.getCell(sheetId, row, column);
    if (!cell?.formula) return cell?.value ?? { type: "blank" };
    if (!source) return savedValue(cell);
    return source.values.get(calculationCellKey(cell)) ?? { kind: "unavailable", reason: "calculation-required" };
  };
  return Object.freeze({
    view, read,
    number(sheetId: string, row: number, column: number) {
      const value = read(sheetId, row, column);
      return "type" in value && value.type === "number" ? value.value : undefined;
    },
    evaluator: (limits?: Partial<WorkbookScalarLimits>) => calculation === undefined
      ? createWorkbookCachedEvaluator(view, limits, cachedValues)
      : createWorkbookCalculatedEvaluator(view, calculation, limits),
  });
}
export type WorkbookResolvedValues = ReturnType<typeof createWorkbookResolvedValues>;
