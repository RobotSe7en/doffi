import { ColumnarWorkbookStore, encodeWorkbookTile, type WorkbookSharedData } from "../../../packages/core/src/workbook/columnar/index.js";
import { createWorkbookReadView } from "../../../packages/core/src/internal.js";
import type { WorkbookDocumentMetadata, WorkbookValue } from "../../../packages/core/src/index.js";

type Cell = { row: number; column: number; value: WorkbookValue; formula?: string; cacheState?: 'imported' | 'valid' | 'stale' | 'unavailable' };
export function scalarWorkbook(cells: readonly Cell[], edit: (metadata: WorkbookDocumentMetadata) => void = () => {}) {
  const metadata: WorkbookDocumentMetadata = { title: 'Scalar fixture', locale: 'zh-CN', workbook: { dateSystem: '1900', calculationMode: 'auto', activeSheetId: 'sheet-1', sheets: [{ sheetId: 'sheet-1', name: 'Sheet1', visibility: 'visible', defaultRowHeightPt: 15, defaultColumnWidth: 8.43, defaultCssClass: 'cell-default', rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false }], numberFormats: [{ formatId: 'general', code: 'General' }] } };
  edit(metadata);
  const { workbook } = metadata;
  const rows = cells.reduce((maximum, cell) => Math.max(maximum, cell.row + 1), 1);
  const shared: WorkbookSharedData = {
    dateSystem: workbook.dateSystem, ...(metadata.locale ? { locale: metadata.locale } : {}),
    strings: [""], styles: [null],
    sheets: workbook.sheets.map(sheet => ({
      sheetId: sheet.sheetId, name: sheet.name, rowCount: rows, columnCount: 16_384, tileIds: [],
      metadata: sheet as unknown as NonNullable<WorkbookSharedData["sheets"][number]["metadata"]>,
    })),
  };
  const store = new ColumnarWorkbookStore(shared), states = new Map<number, NonNullable<Cell["cacheState"]>>();
  for (const { row, column, value, formula, cacheState } of cells) {
    store.setCell("sheet-1", row, column, {
      value: value.type === "blank" ? null : value.value, error: value.type === "error",
      ...(formula ? { formula } : {}),
    });
    if (cacheState) states.set(row * 16384 + column, cacheState);
  }
  store.revision = 0;
  const view = createWorkbookReadView(store, { documentId: "scalar-kernel", workbook,
    cacheState: ({ row, column }, cell) => states.get(row * 16384 + column) ?? (cell.value === null ? "unavailable" : "imported"),
  });
  return Object.freeze({ ...view,
    sourceBytes: () => ({
      metadata: structuredClone(metadata), strings: [...store.strings.snapshot()], styles: structuredClone(store.styles.snapshot()),
      tiles: [...store.tiles].map(([id, tile]) => [id, encodeWorkbookTile(tile)]),
    }),
    withMetadata: (update: (copy: WorkbookDocumentMetadata) => void) =>
      scalarWorkbook(cells, copy => { Object.assign(copy, structuredClone(metadata)); update(copy); }),
  });
}
