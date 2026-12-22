import { DocumentError } from "../errors.js";
import type { LegacyWorkbookModel } from "../runtime.js";
import type { WorkbookCalculationResult } from "./calculation.js";
import type { WorkbookReferenceLocation } from "./reference.js";
import type { ScalarResolved, WorkbookScalarContext } from "./scalar.js";
import { currentWorkbookModel } from "./source.js";

export function calculationCellKey(location: WorkbookReferenceLocation): string {
  return location.sheetId + "\0" + location.row + "\0" + location.column;
}
export function parseCalculationCellKey(key: string): WorkbookReferenceLocation {
  const second = key.lastIndexOf("\0");
  const first = key.lastIndexOf("\0", second - 1);
  return {
    sheetId: key.slice(0, first),
    row: Number(key.slice(first + 1, second)),
    column: Number(key.slice(second + 1)),
  };
}

interface CalculationSource {
  readonly model: LegacyWorkbookModel;
  readonly context: WorkbookScalarContext;
  readonly values: ReadonlyMap<string, ScalarResolved>;
}
const sources = new WeakMap<WorkbookCalculationResult, CalculationSource>();
export function registerWorkbookCalculation(result: WorkbookCalculationResult, source: CalculationSource): void { sources.set(result, source); }
/** An identity pair cannot substitute for an actual completed first-party
 * batch. Captured old revisions remain readable through their original model. */
export function workbookCalculationSource(model: LegacyWorkbookModel, result: WorkbookCalculationResult): CalculationSource {
  const source = sources.get(result);
  if (!source) throw new DocumentError("InvalidOperation", "Calculated reading requires a completed first-party calculation batch.");
  if (source.model !== currentWorkbookModel(model)) throw new DocumentError("RevisionConflict", "The calculation batch belongs to another workbook source.");
  return source;
}
