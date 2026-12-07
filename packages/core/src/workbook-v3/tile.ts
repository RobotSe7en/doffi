import { CellValueType, TILE_CELLS, TILE_ROWS, checkWorkbookCell } from "./types.js";
import type { ColumnarTile, WorkbookV3Cell } from "./types.js";
import type { StringInternPool } from "./string-pool.js";
export const tileOffset = (row: number, column: number): number => (column % 32) * TILE_ROWS + row % TILE_ROWS;
export function createColumnarTile(tileRow: number, tileCol: number): ColumnarTile {
    if (!Number.isInteger(tileRow) || tileRow < 0 || tileRow > 4095 || !Number.isInteger(tileCol) || tileCol < 0 || tileCol > 511)
        throw new Error("Invalid tile coordinate.");
    return { tileRow, tileCol, types: new Uint8Array(TILE_CELLS), numbers: new Float64Array(TILE_CELLS), stringIds: new Uint32Array(TILE_CELLS), styleIds: new Uint32Array(TILE_CELLS), clocks: new Map() };
}
export function writeTileCell(tile: ColumnarTile, index: number, cell: WorkbookV3Cell, strings: StringInternPool): void {
    checkWorkbookCell(cell);
    if (!Number.isInteger(index) || index < 0 || index >= TILE_CELLS)
        throw new Error("Invalid tile offset.");
    const v = cell.value;
    tile.numbers[index] = typeof v === "number" ? v : v === true ? 1 : 0;
    tile.stringIds[index] = typeof v === "string" ? strings.intern(v) : 0;
    tile.styleIds[index] = cell.styleId ?? 0;
    tile.types[index] = v === null ? CellValueType.Blank : cell.error ? CellValueType.Error : typeof v === "number" ? CellValueType.Number : typeof v === "boolean" ? CellValueType.Boolean : CellValueType.String;
    if (cell.formula !== undefined) {
        tile.formulaAstIds ??= new Uint32Array(TILE_CELLS);
        tile.cachedValues ??= new Map();
        tile.formulaAstIds[index] = strings.intern(cell.formula);
        tile.cachedValues.set(index, v);
        if (cell.error) {
            tile.cachedErrors ??= new Set();
            tile.cachedErrors.add(index);
        }
        else
            tile.cachedErrors?.delete(index);
        tile.types[index] = CellValueType.Formula;
    }
    else {
        if (tile.formulaAstIds)
            tile.formulaAstIds[index] = 0;
        tile.cachedValues?.delete(index);
        tile.cachedErrors?.delete(index);
    }
}
export function readTileCell(tile: ColumnarTile, index: number, strings: StringInternPool): WorkbookV3Cell {
    const type = tile.types[index]!;
    const value = type === CellValueType.Formula ? tile.cachedValues?.get(index) ?? null : type === CellValueType.Number ? tile.numbers[index]! : type === CellValueType.Boolean ? !!tile.numbers[index] : type === CellValueType.String || type === CellValueType.Error ? strings.get(tile.stringIds[index]!) : null;
    return { value, ...(type === CellValueType.Formula ? { formula: strings.get(tile.formulaAstIds![index]!) } : {}), ...(type === CellValueType.Error || type === CellValueType.Formula && tile.cachedErrors?.has(index) ? { error: true } : {}), ...(tile.styleIds[index] ? { styleId: tile.styleIds[index]! } : {}) };
}
export function tileByteLength(tile: ColumnarTile): number { return tile.types.byteLength + tile.numbers.byteLength + tile.stringIds.byteLength + tile.styleIds.byteLength + (tile.formulaAstIds?.byteLength ?? 0); }
