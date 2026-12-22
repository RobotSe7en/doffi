import type { ColumnarTile, WorkbookSheetRange } from "./types.js";
import type { TileScanner, TileSlice } from "./range-task.js";
import { sizeOf } from "./range-plan.js";

/** Include cold snapshots, new cells and virtual tiles introduced by a fill.
 * Missing rectangles contain no searchable values. */
export function effectiveTiles(area: WorkbookSheetRange, ...groups: Iterable<string>[]): TileSlice[] {
    const prefix = area.sheetId + ".t", tiles = new Map<string, TileSlice>();
    for (const ids of groups) for (const id of ids) {
        if (!id.startsWith(prefix) || tiles.has(id)) continue;
        const match = /^(\d+)\.(\d+)$/.exec(id.slice(prefix.length));
        if (!match) continue;
        const row = Number(match[1]) * 256, column = Number(match[2]) * 32;
        if (row > area.to.row || row + 255 < area.from.row || column > area.to.column || column + 31 < area.from.column) continue;
        tiles.set(id, { id, row: Math.max(area.from.row, row), column: Math.max(area.from.column, column),
            endRow: Math.min(area.to.row + 1, row + 256), endColumn: Math.min(area.to.column + 1, column + 32) });
    }
    return [...tiles.values()].sort((a, b) => a.row - b.row || a.column - b.column);
}

export function findScanner(tiles: readonly TileSlice[], read: (id: string) => Promise<ColumnarTile>): TileScanner {
    return async function* (_area, task, start = 0) {
        for (let i = start; i < tiles.length; i += 8) {
            await task.checkpoint();
            const batch = await Promise.all(tiles.slice(i, i + 8).map(async slice => ({ ...slice, tile: await read(slice.id) })));
            for (const part of batch) { await task.checkpoint(); yield part; }
        }
    };
}

/** Limit empty space in replacement masks. Columns or rows separated by
 * large gaps need no bits for their unoccupied cells. */
export function* replacementGroups(area: WorkbookSheetRange, tiles: readonly TileSlice[]) {
    if (sizeOf(area) <= Math.min(100_000_000, tiles.length * 16384)) {
        yield { range: area, tiles };
        return;
    }
    for (let i = 0; i < tiles.length;) {
        const first = tiles[i]!;
        let end = i + 1;
        while (end < tiles.length && tiles[end]!.row === first.row && tiles[end]!.column === tiles[end - 1]!.endColumn) end++;
        const range = { sheetId: area.sheetId, from: { row: first.row, column: first.column },
            to: { row: first.endRow - 1, column: tiles[end - 1]!.endColumn - 1 } };
        yield { range, tiles: tiles.slice(i, end) };
        i = end;
    }
}
