import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WorkbookSheet } from "@doffi/core";
import type { WorkbookDisplayCell, WorkbookDisplayMetadata } from "@doffi/core/internal";
import { WorkbookCellSources } from "./cell-source.js";
import type { WorkbookSourceCell } from "./cell-source.js";
import { workbookCellFormat } from "./cell-format.js";
import { cellSourceUnits } from "./window-source.js";

/** One automatic-height pass owns these connected typography prototypes. Only
 * plain cells under class-only CSS with no table/rule layers may share them.
 */
export class WorkbookRowSourcePrototypes {
  private readonly values = new Map<string, Map<string | undefined, WorkbookSourceCell>>();
  private readonly leases: WorkbookCellSources[] = [];
  private units = 0;
  private retainedNodes = 0;
  private disposed = false;
  private readonly sheet: DeepReadonly<WorkbookSheet>;
  constructor(private readonly scope: HTMLElement, private readonly snapshot: WorkbookDisplayMetadata, private readonly sheetId: string) {
    const sheet = snapshot.workbook.sheets.find(sheet => sheet.sheetId === sheetId);
    if (!sheet) throw new DocumentError("InvalidOperation", "Workbook typography prototypes require a source worksheet.");
    this.sheet = sheet;
  }
  get nodes(): number { return this.retainedNodes; }
  get(cell: WorkbookDisplayCell): WorkbookSourceCell | undefined {
    if (this.disposed) throw new DocumentError("InvalidOperation", "Workbook typography prototypes have been disposed.");
    if (cell.runs) return undefined;
    const { cssClass, numberFormatId } = workbookCellFormat(this.sheet, cell, cell);
    let formats = this.values.get(cssClass);
    const known = formats?.get(numberFormatId);
    if (known) return known;
    const units = cellSourceUnits(cell) + cssClass.length + (numberFormatId?.length ?? 0);
    if (this.leases.length >= 128 || this.units + units > 8 * 1024 * 1024) return undefined;
    const sources = new WorkbookCellSources(this.scope, this.snapshot, { documentId: this.snapshot.documentId, revision: this.snapshot.revision,
      sheetId: this.sheetId, sourceCoordinates: [{ row: cell.row, column: cell.column }], getCell: (row, column) => row === cell.row && column === cell.column ? cell : undefined });
    const source = sources.get(cell.row, cell.column)!;
    if (!formats) this.values.set(cssClass, formats = new Map());
    formats.set(numberFormatId, source);
    this.leases.push(sources); this.units += units; this.retainedNodes += 5 + Number(cell.text.length > 0);
    return source;
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const lease of this.leases.splice(0)) lease.dispose(); this.values.clear(); this.units = 0; this.retainedNodes = 0; }
}
