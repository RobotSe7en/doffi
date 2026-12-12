import { takeTransferredWorkbookSnapshot } from "./snapshot-ownership.js";
import { CellValueType, TILE_CELLS } from "./types.js";
import type { ColumnarTile, WorkbookCellValue } from "./types.js";
import { encode, decodeText } from "../document/package.js";
const LITTLE_ENDIAN = new Uint8Array(new Uint16Array([1]).buffer)[0] === 1;
const MAGIC = [68, 87, 84, 50];
/** Little-endian fixed binary planes. The small metadata tail holds only changed-cell stamps/cache entries. */
export function encodeWorkbookTile(tile: ColumnarTile): Uint8Array {
    validateTile(tile);
    const metadata = encode(JSON.stringify({ caches: [...tile.cachedValues ?? []], clocks: [...tile.clocks], errors: [...tile.cachedErrors ?? []] }));
    const planes = [tile.types, new Uint8Array(tile.numbers.buffer, tile.numbers.byteOffset, tile.numbers.byteLength), new Uint8Array(tile.stringIds.buffer, tile.stringIds.byteOffset, tile.stringIds.byteLength), new Uint8Array(tile.styleIds.buffer, tile.styleIds.byteOffset, tile.styleIds.byteLength), ...(tile.formulaAstIds ? [new Uint8Array(tile.formulaAstIds.buffer, tile.formulaAstIds.byteOffset, tile.formulaAstIds.byteLength)] : [])];
    const size = 32 + planes.reduce((sum, plane) => sum + plane.length, 0), bytes = new Uint8Array(size + metadata.length), view = new DataView(bytes.buffer);
    bytes.set(MAGIC);
    view.setUint32(4, 2, true);
    view.setUint32(8, tile.tileRow, true);
    view.setUint32(12, tile.tileCol, true);
    view.setUint32(16, tile.formulaAstIds ? 1 : 0, true);
    view.setUint32(20, metadata.length, true);
    let cursor = 32;
    for (const plane of planes) {
        bytes.set(plane, cursor);
        cursor += plane.length;
    }
    if (!LITTLE_ENDIAN) {
        for (let i = 0; i < TILE_CELLS; i++) {
            view.setFloat64(32 + TILE_CELLS + i * 8, tile.numbers[i]!, true);
            view.setUint32(32 + TILE_CELLS * 9 + i * 4, tile.stringIds[i]!, true);
            view.setUint32(32 + TILE_CELLS * 13 + i * 4, tile.styleIds[i]!, true);
            if (tile.formulaAstIds)
                view.setUint32(32 + TILE_CELLS * 17 + i * 4, tile.formulaAstIds[i]!, true);
        }
    }
    bytes.set(metadata, cursor);
    return bytes;
}
/** One validation pass, then owned views into the raw snapshot; no recursive Zod/cell JSON. */
type TilePools = { readonly strings: number; readonly styles: number };
export function decodeWorkbookTile(input: Uint8Array, pools?: TilePools): ColumnarTile {
    return decodeTileFrame(input, pools);
}

/** Internal replay can defer a retired style check until its winning delta is known. */
export function decodeTileFrame(input: Uint8Array, pools?: TilePools, retired?: (offset: number, clock: number) => void): ColumnarTile {
    if (!(input instanceof Uint8Array) || input.length < 32 || MAGIC.some((v, i) => input[i] !== v))
        throw new Error("Invalid tile frame.");
    // Native storage RPC already transferred the complete frame into this
    // Worker. Consume that receipt once; ordinary caller bytes stay isolated.
    const bytes = takeTransferredWorkbookSnapshot(input) ? input : new Uint8Array(input), view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length), flags = view.getUint32(16, true), metadataSize = view.getUint32(20, true);
    const planesSize = TILE_CELLS * (17 + (flags ? 4 : 0)), end = 32 + planesSize;
    if (view.getUint32(4, true) !== 2 || flags > 1 || view.getUint32(24, true) || view.getUint32(28, true) || end + metadataSize !== bytes.length || metadataSize > 8 * 1024 * 1024)
        throw new Error("Invalid tile bounds.");
    const tileRow = view.getUint32(8, true), tileCol = view.getUint32(12, true), offset = bytes.byteOffset + 32;
    if (tileRow > 4095 || tileCol > 511)
        throw new Error("Invalid tile coordinates.");
    if (!LITTLE_ENDIAN) {
        for (let i = 0; i < TILE_CELLS; i++) {
            view.setFloat64(32 + TILE_CELLS + i * 8, view.getFloat64(32 + TILE_CELLS + i * 8, true), false);
            view.setUint32(32 + TILE_CELLS * 9 + i * 4, view.getUint32(32 + TILE_CELLS * 9 + i * 4, true), false);
            view.setUint32(32 + TILE_CELLS * 13 + i * 4, view.getUint32(32 + TILE_CELLS * 13 + i * 4, true), false);
            if (flags)
                view.setUint32(32 + TILE_CELLS * 17 + i * 4, view.getUint32(32 + TILE_CELLS * 17 + i * 4, true), false);
        }
    }
    const tile: ColumnarTile = { tileRow, tileCol, clocks: new Map(), types: new Uint8Array(bytes.buffer, offset, TILE_CELLS), numbers: new Float64Array(bytes.buffer, offset + TILE_CELLS, TILE_CELLS), stringIds: new Uint32Array(bytes.buffer, offset + TILE_CELLS * 9, TILE_CELLS), styleIds: new Uint32Array(bytes.buffer, offset + TILE_CELLS * 13, TILE_CELLS), ...(flags ? { formulaAstIds: new Uint32Array(bytes.buffer, offset + TILE_CELLS * 17, TILE_CELLS), cachedValues: new Map<number, WorkbookCellValue>() } : {}) };
    const tail: unknown = JSON.parse(decodeText(bytes.subarray(end)));
    if (!tail || typeof tail !== "object" || Array.isArray(tail) || Object.keys(tail).sort().join() !== "caches,clocks,errors")
        throw new Error("Invalid tile metadata.");
    const metadata = tail as {
        caches: unknown;
        clocks: unknown;
        errors: unknown;
    };
    if (!Array.isArray(metadata.caches) || metadata.caches.length > TILE_CELLS || !Array.isArray(metadata.clocks) || metadata.clocks.length > TILE_CELLS)
        throw new Error("Invalid tile metadata budget.");
    for (const pair of metadata.caches) {
        if (!Array.isArray(pair) || pair.length !== 2 || !Number.isInteger(pair[0]) || pair[0] < 0 || pair[0] >= TILE_CELLS || tile.types[pair[0]] !== CellValueType.Formula || pair[1] === undefined || !(pair[1] === null || typeof pair[1] === "number" && Number.isFinite(pair[1]) || typeof pair[1] === "string" && pair[1].length <= 32767 || typeof pair[1] === "boolean") || tile.cachedValues?.has(pair[0]))
            throw new Error("Invalid cached value.");
        tile.cachedValues!.set(pair[0], pair[1]);
    }
    if (!Array.isArray(metadata.errors) || metadata.errors.length > TILE_CELLS)
        throw new Error("Invalid error cache.");
    for (const index of metadata.errors) {
        if (!Number.isInteger(index) || index < 0 || index >= TILE_CELLS || tile.types[index] !== CellValueType.Formula || typeof tile.cachedValues?.get(index) !== "string")
            throw new Error("Invalid cached error.");
        tile.cachedErrors ??= new Set();
        tile.cachedErrors.add(index);
    }
    for (const pair of metadata.clocks) {
        if (!Array.isArray(pair) || pair.length !== 2 || !Number.isInteger(pair[0]) || pair[0] < 0 || pair[0] >= TILE_CELLS || !pair[1] || typeof pair[1] !== "object" || Object.keys(pair[1]).sort().join() !== "actor,clock,seq" || typeof pair[1].actor !== "string" || !pair[1].actor || !Number.isSafeInteger(pair[1].seq) || pair[1].seq < 1 || !Number.isSafeInteger(pair[1].clock) || pair[1].clock < 1 || tile.clocks.has(pair[0]))
            throw new Error("Invalid cell stamp.");
        tile.clocks.set(pair[0], pair[1]);
    }
    validateTile(tile, pools, retired);
    return tile;
}
function validateTile(tile: ColumnarTile, pools?: TilePools, retired?: (offset: number, clock: number) => void): void {
    if (!Number.isInteger(tile.tileRow) || tile.tileRow < 0 || tile.tileRow > 4095 || !Number.isInteger(tile.tileCol) || tile.tileCol < 0 || tile.tileCol > 511 || !(tile.types instanceof Uint8Array) || !(tile.numbers instanceof Float64Array) || !(tile.stringIds instanceof Uint32Array) || !(tile.styleIds instanceof Uint32Array))
        throw new Error("Invalid tile planes.");
    if (tile.types.length !== TILE_CELLS || tile.numbers.length !== TILE_CELLS || tile.stringIds.length !== TILE_CELLS || tile.styleIds.length !== TILE_CELLS || tile.formulaAstIds && tile.formulaAstIds.length !== TILE_CELLS)
        throw new Error("Invalid tile plane lengths.");
    for (let i = 0; i < TILE_CELLS; i++) {
        if (pools && tile.styleIds[i]! >= pools.styles) {
            const stamp = tile.clocks.get(i);
            if (!retired || !stamp) throw new Error("Invalid tile plane value.");
            retired(i, stamp.clock);
        }
        if (pools && (tile.stringIds[i]! >= pools.strings || tile.formulaAstIds && tile.formulaAstIds[i]! >= pools.strings) || tile.types[i]! > CellValueType.Formula || !Number.isFinite(tile.numbers[i]) || tile.types[i] === CellValueType.Formula && (!tile.formulaAstIds || !tile.formulaAstIds[i]))
            throw new Error("Invalid tile plane value.");
    }
}
export const encodeTileSnapshot = encodeWorkbookTile;
export const decodeTileSnapshot = decodeWorkbookTile;
