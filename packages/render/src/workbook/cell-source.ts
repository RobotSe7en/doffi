import { DocumentError } from "@doffi/core";
import type { WorkbookRuleReadResponse } from "@doffi/core";
import type { WorkbookDisplayCell, WorkbookDisplayMetadata } from "@doffi/core/internal";
import { markViewNode } from "../view-nodes.js";
import { workbookCellFormat } from "./cell-format.js";
import type { WorkbookSourceCell } from "./cell-format.js";
export type { WorkbookSourceCell } from "./cell-format.js";
import type { WorkbookWindowFrame } from "./window-loader.js";
import { WorkbookTableAppearance } from "./table-appearance.js";
import { WorkbookConditionalAppearance } from "./conditional-appearance.js";

/** Keep the source table ancestry for coordinate-sensitive CSS. Only the
 * typed text and class fields cross into the temporary measurement tree. */
export class WorkbookCellSources {
  private readonly root: HTMLElement;
  private readonly cells = new Map<number, WorkbookSourceCell>();
  private disposed = false;
  constructor(scope: HTMLElement, snapshot: WorkbookDisplayMetadata, frame: Pick<WorkbookWindowFrame, "documentId" | "revision" | "sheetId" | "sourceCoordinates" | "getCell">, maxNodes = 50_000, rules?: WorkbookRuleReadResponse, scalarPrototypes = false) {
    const document = scope.ownerDocument, sheet = snapshot.workbook.sheets.find(sheet => sheet.sheetId === frame.sheetId);
    if (!sheet || snapshot.documentId !== frame.documentId || snapshot.revision !== frame.revision) throw new DocumentError("RevisionConflict", "Cell source styles require the same workbook revision as their window.");
    if (!scope.isConnected || !document.defaultView || !Number.isSafeInteger(maxNodes) || maxNodes < 1) throw new DocumentError("InvalidOperation", "Cell source measurement requires a connected surface and a positive node budget.");
    this.root = markViewNode(document.createElement("office-workbook-source"));
    this.root.dataset.officeView = "workbook-source-measurement"; this.root.setAttribute("aria-hidden", "true");
    // This tree supplies computed source styles and text identities only. Its
    // table geometry is never measured; display:none avoids solving hundreds
    // of irrelevant source-column widths when the real text probes lay out.
    this.root.style.cssText = "display:none!important;position:absolute;visibility:hidden;pointer-events:none;contain:layout;overflow:hidden;left:0;top:0;width:0;height:0";
    if (snapshot.workbook.themeCssClass) this.root.className = snapshot.workbook.themeCssClass;
    let count = 1;
    const account = (amount: number): void => { count += amount; if (count > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook source projection exceeds its node budget."); };
    const tables = new Map<number, { table: HTMLTableElement; body: HTMLTableSectionElement; rows: Map<number, HTMLTableRowElement> }>();
    const reusable = scalarPrototypes && !rules;
    const prototypes = new Map<string, HTMLTableCellElement>();
    const coordinates = frame.sourceCoordinates;
    for (const coordinate of coordinates) {
      const { row, column } = coordinate, blockRow = Math.floor(row / 256) * 256, blockColumn = Math.floor(column / 32) * 32, blockKey = blockRow / 256 * 512 + blockColumn / 32;
      let chunk = tables.get(blockKey);
      if (!chunk) {
        account(2); const table = document.createElement("table"), body = document.createElement("tbody");
        table.dataset.sheetId = sheet.sheetId; table.dataset.row = String(blockRow); table.dataset.column = String(blockColumn); table.append(body);
        chunk = { table, body, rows: new Map() }; tables.set(blockKey, chunk);
      }
      let rowElement = chunk.rows.get(row);
      if (!rowElement) { account(1); rowElement = document.createElement("tr"); rowElement.dataset.row = String(row); chunk.rows.set(row, rowElement); chunk.body.append(rowElement); }
      const source = frame.getCell(row, column), format = workbookCellFormat(sheet, coordinate, source);
      // Non-text displays are derived from typed values and have no source
      // character offsets. Class-only scalar typography can share a private
      // connected TD. Text and rich cells retain their actual source tree and UTF-16 mapping.
      const scalar = reusable && source && source.value.type !== "text";
      const prototype = scalar ? prototypes.get(format.cssClass) : undefined;
      if (prototype) { this.cells.set(row * 16_384 + column, Object.freeze({ element: prototype, format })); continue; }
      const element = source ? sourceCell(document, source, account) : document.createElement("td");
      if (!source) { account(1); element.dataset.column = String(column); element.dataset.valueType = "blank"; }
      element.className = format.cssClass; rowElement.append(element);
      if (scalar) prototypes.set(format.cssClass, element);
      this.cells.set(row * 16_384 + column, Object.freeze({ element, format }));
    }
    for (const [, chunk] of [...tables].sort((a, b) => a[0] - b[0])) this.root.append(chunk.table);
    // The caller disposes this temporary projection after measurement.
    scope.append(this.root);
    try {
      if (sheet.tables?.length) {
        const appearance = new WorkbookTableAppearance(snapshot, sheet, document, account);
        for (const [key, source] of this.cells) this.cells.set(key, appearance.apply({ row: Math.floor(key / 16_384), column: key % 16_384 }, source));
      }
      if (rules) {
        const appearance = new WorkbookConditionalAppearance(document, sheet, rules, account);
        for (const [key, source] of this.cells) this.cells.set(key, appearance.apply(key, source));
      }
    } catch (error) { this.root.remove(); this.root.replaceChildren(); this.cells.clear(); throw error; }
  }
  get(row: number, column: number): WorkbookSourceCell | undefined {
    if (this.disposed) throw new DocumentError("InvalidOperation", "This workbook source projection has been disposed.");
    if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || row < 0 || row >= 1_048_576 || column < 0 || column >= 16_384) return undefined;
    return this.cells.get(row * 16_384 + column);
  }
  dispose(): void { this.root.remove(); this.root.replaceChildren(); this.cells.clear(); this.disposed = true; }
}

function sourceCell(document: Document, source: WorkbookDisplayCell, account: (amount: number) => void): HTMLTableCellElement {
  account(1);
  const cell = document.createElement("td");
  cell.dataset.column = String(source.column);
  cell.dataset.valueType = source.value.type;
  if (source.value.type !== "text" && source.value.type !== "blank") cell.dataset.value = String(source.value.value);
  if (source.formatId !== undefined) cell.dataset.formatId = source.formatId;
  if (source.formula) {
    cell.dataset.formula = source.formula.expression;
    cell.dataset.cacheState = source.formula.cacheState;
  }
  // Text nodes keep literal newlines, CR and UTF-16 source offsets intact.
  if (source.runs) {
    for (const run of source.runs) {
      if (run.cssClass) {
        account(1 + Number(!!run.text));
        const span = document.createElement("span");
        span.className = run.cssClass;
        span.textContent = run.text;
        cell.append(span);
      } else if (run.text) {
        account(1);
        cell.append(document.createTextNode(run.text));
      }
    }
  } else if (source.text) {
    account(1);
    cell.append(document.createTextNode(source.text));
  }
  return cell;
}
