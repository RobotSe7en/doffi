import { createColumnarTile, encodeWorkbookTile, InMemoryWorkbookChunkStore, StringInternPool, tileOffset, workbookTileId, writeTileCell } from "../../../packages/core/src/workbook/columnar/index.js";
import type { WorkbookTable } from "../../../packages/core/src/contracts/workbook.js";

/** Both editing fixtures start with an existing two-column table in one tile. */
export async function storedHeader(sheetId: string, table: WorkbookTable) {
  const { row, column } = table.range.from;
  const tile = createColumnarTile(row >>> 8, column >>> 5), pool = new StringInternPool();
  const id = workbookTileId(sheetId, tile.tileRow, tile.tileCol);
  const store = new InMemoryWorkbookChunkStore({ formatVersion: 2, documentId: "workbook", kind: "workbook", outline: [],
    chunkIndex: { [id]: { snapshotPath: "chunks/" + id + ".snap.bin" } }, assetIndex: {}, versionVector: {} });
  for (const [index, field] of table.columns.entries())
    writeTileCell(tile, tileOffset(row, column + index), { value: field.name }, pool);
  await store.commitChunkSnapshot(id, encodeWorkbookTile(tile), 0);
  return { store, tileIds: [id], strings: [...pool.snapshot()] };
}
