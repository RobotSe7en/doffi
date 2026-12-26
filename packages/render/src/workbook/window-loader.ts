import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WorkbookCoordinate, WorkbookSheet } from "@doffi/core";
import type { WorkbookDisplayCell } from "@doffi/core/internal";
import type { AxisDimensions } from "./dimensions.js";
import { projectWorkbookCells, projectionWindows, WorkbookMergeIndex } from "./projection.js";
import type { WorkbookGridCell } from "./projection.js";
import type { WorkbookViewportLayout } from "./viewport.js";
import { cellSourceUnits, checkWindowCancellation } from "./window-source.js";
import type { WorkbookWindowSource } from "./window-source.js";
import { workbookAppearanceCoordinates } from "./appearance-coordinates.js";
import { workbookRowSourceCoordinates, workbookWindowBatches } from "./row-sources.js";
import { workbookSkewColumns } from "./skew-sources.js";
import type { WorkbookSkewColumns } from "./skew-sources.js";

export interface WorkbookWindowFrame {
  readonly sheetId: string;
  readonly documentId: string; readonly revision: number;
  readonly layout: WorkbookViewportLayout;
  readonly projections: readonly WorkbookGridCell[];
  readonly sourceCoordinates: readonly Readonly<WorkbookCoordinate>[];
  readonly storedCellCount: number;
  /** These displayed rows have been read across every actual source chunk. */
  readonly completeRows: readonly number[];
  readonly skewColumns: readonly WorkbookSkewColumns[];
  getCell(row: number, column: number): WorkbookDisplayCell | undefined;
}
/** Sheet merge indexes live for one print job. Each page retains only its
 * own bounded set of source cells, including off-page overflow anchors. */
export class WorkbookWindowLoader {
  private readonly maxSourceCells = 25_000;
  private readonly maxRowReadCells = 250_000;
  private readonly maxCodeUnits = 8 * 1024 * 1024;
  private readonly sheets: ReadonlyMap<string, { readonly sheet: DeepReadonly<WorkbookSheet>; readonly merges: WorkbookMergeIndex }>;
  constructor(private readonly source: WorkbookWindowSource, private readonly maxCells: number, private readonly skewCoefficient: number) {
    this.sheets = new Map(source.snapshot.workbook.sheets.map(sheet => [sheet.sheetId, { sheet, merges: new WorkbookMergeIndex(sheet.merges) }]));
  }
  async load(sheetId: string, dimensions: { readonly rows: AxisDimensions; readonly columns: AxisDimensions },
    layout: WorkbookViewportLayout, signal: AbortSignal): Promise<WorkbookWindowFrame> {
    const entry = this.sheets.get(sheetId)!;
    const projections = projectWorkbookCells(dimensions, layout, entry.merges, this.maxCells);
    const skewColumns = workbookSkewColumns(this.source.snapshot, sheetId, layout, dimensions, this.skewCoefficient, this.maxSourceCells);
    const appearance = workbookAppearanceCoordinates(dimensions, layout, projections, entry.merges, this.maxSourceCells, new Map(skewColumns.map(item => [item.pane, item.columns])));
    const rowSources = workbookRowSourceCoordinates(this.source.view, sheetId, layout, appearance, this.maxRowReadCells, this.maxSourceCells);
    const batches = workbookWindowBatches(projectionWindows(sheetId, rowSources.coordinates), this.maxSourceCells);
    const { documentId, revision } = this.source.snapshot;
    const cells = new Map<number, WorkbookDisplayCell>(); let units = 0;
    for (const [index, windows] of batches.entries()) {
      const response = await this.source.read(windows, { maxCells: this.maxSourceCells, maxCodeUnits: this.maxCodeUnits }, signal);
      checkWindowCancellation(signal);
      if (response.length + cells.size > this.maxSourceCells) throw new DocumentError("ResourceLimitExceeded", "Workbook window response exceeds its retained source-cell budget.");
      for (const cell of response) {
        const key = cell.row * 16_384 + cell.column;
        units += cellSourceUnits(cell);
        if (units > this.maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Workbook window response exceeds its cumulative source-text budget.");
        cells.set(key, cell);
      }
      if (index + 1 < batches.length) await new Promise<void>(resolve => setTimeout(resolve, 0));
    }
    const retained = new Map((rowSources.required).map(point => [point.row * 16_384 + point.column, point]));
    for (const [key, cell] of cells) if (!retained.has(key)) {
      if (retained.size >= this.maxSourceCells) throw new DocumentError("ResourceLimitExceeded", "Retained worksheet style sources exceed their cell budget.");
      retained.set(key, Object.freeze({ row: cell.row, column: cell.column }));
    }
    const sourceCoordinates = Object.freeze([...retained.values()].sort((a, b) => a.row - b.row || a.column - b.column));
    const completeRows = Object.freeze([...new Set(layout.panes.flatMap(pane => pane.rows.map(row => row.index)))].sort((a, b) => a - b));
    for (const pane of layout.panes) {
      for (const cell of [...pane.rows, ...pane.columns]) Object.freeze(cell);
      Object.freeze(pane.rows); Object.freeze(pane.columns); Object.freeze(pane);
    }
    Object.freeze(layout.panes); Object.freeze(layout);
    for (const cell of projections) { Object.freeze(cell.range.from); Object.freeze(cell.range.to); Object.freeze(cell.range); Object.freeze(cell.rect); Object.freeze(cell.clip); Object.freeze(cell); }
    return Object.freeze({ sheetId, documentId, revision, layout, projections: Object.freeze(projections), sourceCoordinates, completeRows, skewColumns, storedCellCount: cells.size,
      getCell: (row: number, column: number) => Number.isSafeInteger(row) && Number.isSafeInteger(column) && row >= 0 && row < 1_048_576 && column >= 0 && column < 16_384 ? cells.get(row * 16_384 + column) : undefined });
  }
}
