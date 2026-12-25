import type { WorkbookReadView } from "./read-view.js";
import type { WorkbookReferenceArea } from "./reference.js";
import { workbookReferences } from "./reference.js";
import type { LegacyWorkbookModel, DocumentReadLimits, WorkbookReadLimits, DocumentPackage } from "../runtime.js";
import type { ChunkIndex } from "./chunk-index.js";
import type { ParsedHtml } from "../document/html.js";

export interface WorkbookSource {
  printView?: WorkbookReadView;
  readonly files: DocumentPackage;
  readonly chunks: ReadonlyMap<string, ChunkIndex>;
  readonly classes: ReadonlySet<string>;
  readonly bindingKey: string;
  /** Defined only when the validated input already equals canonical CSS. */
  readonly stylesheetNodes?: number;
  readonly contentCssNodes?: number;
  readonly limits: DocumentReadLimits;
  readonly workbookLimits: WorkbookReadLimits;
  readonly content?: ParsedHtml;
  releaseReads(): void;
}
/** Private ownership registry; public serialization always copies bytes. */
const sources = new WeakMap<LegacyWorkbookModel, WorkbookSource>();
const serialized = new WeakMap<DocumentPackage, LegacyWorkbookModel>();
/** A serialized package owns a one-open provenance hint. Public buffers still
 * copy and hash before borrowing any private immutable chunk. */
export function registerSerializedWorkbook(files: DocumentPackage, model: LegacyWorkbookModel): void { serialized.set(files, model); }
export function takeSerializedWorkbook(files: DocumentPackage): LegacyWorkbookModel | undefined { const model = serialized.get(files); serialized.delete(files); return model; }
export function registerWorkbookSource(model: LegacyWorkbookModel, source: WorkbookSource): void { sources.set(model, source); }
export function workbookSource(model: LegacyWorkbookModel): WorkbookSource | undefined { return sources.get(model); }
export function currentWorkbookModel(model: LegacyWorkbookModel): LegacyWorkbookModel { return model; }
/** Capture a built-in editing session's immutable current revision without
 * serializing its package. Host-provided models must already be immutable. */
export function captureWorkbookModel(model: LegacyWorkbookModel): LegacyWorkbookModel { return currentWorkbookModel(model); }

/** Transitional v1 print input. Remove with the old assembly after differential checks. */
export function printReadView(model: LegacyWorkbookModel): WorkbookReadView {
  const source = workbookSource(model)!;
  if (source.printView) return source.printView;
  const { manifest, metadata } = model.snapshot();
  const chunks = [...manifest.chunks].sort((a, b) => a.row - b.row || a.column - b.column);
  function* scan({ sheetId, from, to }: WorkbookReferenceArea) {
    const bands = new Map<number, number[]>();
    for (const chunk of chunks) {
      if (sheetId !== chunk.sheetId || chunk.row > to.row || chunk.row + 255 < from.row || chunk.column > to.column || chunk.column + 31 < from.column) continue;
      if (!bands.has(chunk.row)) bands.set(chunk.row, []);
      bands.get(chunk.row)!.push(chunk.column);
    }
    for (const [top, columns] of bands) for (let row = Math.max(top, from.row); row <= Math.min(top + 255, to.row); row++)
      for (const start of columns) {
        const column = Math.max(start, from.column);
        yield* model.readWindow({ sheetId, row, column, rows: 1, columns: Math.min(to.column, start + 31) - column + 1 });
      }
  }
  const view: WorkbookReadView = {
    documentId: manifest.documentId, revision: manifest.revision, topologyRevision: 0, owner: model,
    residency: { size: chunks.length, evictionVersion: 0 }, workbook: metadata.workbook,
    ...(metadata.locale ? { locale: metadata.locale } : {}), references: workbookReferences(metadata.workbook),
    assertCurrent() {}, getCell: model.getCell, readWindow: model.readWindow, displayCells: scan,
    *storedCells(area) {
      for (const cell of scan(area)) if (cell.formula || cell.value.type !== "blank") yield cell;
    },
    *formulaCells() {
      for (const { sheetId, path } of chunks) for (const { row, column } of source.chunks.get(path)!.formulaLocations())
        yield { sheetId, row, column, expression: model.getCell(sheetId, row, column)!.formula!.expression };
    },
    manuallyHidden(id, row) {
      const sheet = metadata.workbook.sheets.find(s => s.sheetId === id)!;
      const span = sheet.rowDimensions.find(d => d.from <= row && row <= d.to);
      return (span?.hidden ?? sheet.defaultRowsHidden ?? false) || span?.heightPt === 0;
    },
    filtered: () => false,
    regions: () => [], withCandidate() { throw new Error("Read-only print input."); },
  };
  return source.printView = Object.freeze(view);
}
