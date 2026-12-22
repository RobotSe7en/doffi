import type { WorkbookCellFormat } from "@doffi/core";
export { resolveWorkbookCellFormat as workbookCellFormat } from "@doffi/core/internal";
export type { WorkbookCellFormat } from "@doffi/core";

export interface WorkbookSourceCell {
  readonly element: HTMLTableCellElement;
  readonly format: WorkbookCellFormat;
}
