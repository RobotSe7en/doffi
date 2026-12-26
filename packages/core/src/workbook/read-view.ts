import type { WorkbookFormulaSource, WorkbookMetadata, WorkbookValue } from "../contracts/workbook.js";
import type { DeepReadonly } from "../runtime.js";
import type { WorkbookCell, WorkbookRichTextCell, WorkbookViewport } from "./columnar/types.js";
import type { WorkbookReferenceArea, WorkbookReferenceLocation, WorkbookReferences } from "./reference.js";

export interface WorkbookScalarCell extends WorkbookReferenceLocation {
  readonly value: DeepReadonly<WorkbookValue>;
  readonly formula?: DeepReadonly<WorkbookFormulaSource>;
}

export interface WorkbookDisplayCell extends WorkbookScalarCell {
  readonly text: string;
  readonly cssClass?: string;
  readonly formatId?: string;
  readonly runs?: WorkbookRichTextCell["runs"];
}

export interface WorkbookFormulaEntry extends WorkbookReferenceLocation {
  readonly expression: string;
}

export interface WorkbookRegion {
  readonly id: string;
  readonly tileRow: number;
  readonly tileCol: number;
}

/** A revision-bound read lease. The owner is unique even across two captures
 * with identical document ids and version numbers. A stale lease fails closed. */
export interface WorkbookReadView {
  readonly documentId: string;
  readonly revision: number;
  readonly topologyRevision: number;
  readonly residency: { readonly size: number; readonly evictionVersion: number };
  readonly owner: object;
  readonly workbook: DeepReadonly<WorkbookMetadata>;
  readonly locale?: string;
  readonly references: WorkbookReferences;
  assertCurrent(): void;
  regions(sheetId: string): readonly WorkbookRegion[];
  getCell(sheetId: string, row: number, column: number): WorkbookDisplayCell | undefined;
  readWindow(query: WorkbookViewport): readonly WorkbookDisplayCell[];
  /** Nonblank typed cells, including formulas with no result, in row-major order. */
  storedCells(area: WorkbookReferenceArea): IterableIterator<WorkbookDisplayCell>;
  /** Also includes formatted blanks for borders, fills and used extent. */
  displayCells(area: WorkbookReferenceArea): IterableIterator<WorkbookDisplayCell>;
  formulaCells(): IterableIterator<WorkbookFormulaEntry>;
  manuallyHidden(sheetId: string, row: number): boolean;
  filtered(sheetId: string, row: number): boolean;
  withCandidate(sheetId: string, row: number, column: number, cell: WorkbookCell): WorkbookReadView;
}
