import { createColumnarSortComparison } from "./sort-order.js";
import { encode } from "../document/package.js";
import { CellValueType, TILE_ROWS, TILE_COLS, checkWorkbookCoordinate, checkWorkbookCell, workbookTileId } from "./types.js";
import type { ColumnarTile, WorkbookV3Cell, WorkbookV3SharedData, WorkbookViewport, WorkbookViewportFrame, WorkbookSheetAxisMetrics, WorkbookAxisWindow, WorkbookAxisPosition } from "./types.js";
import { createColumnarTile, readTileCell, tileOffset, writeTileCell, tileByteLength } from "./tile.js";
import { StringInternPool, StyleTable } from "./string-pool.js";
import { BitSet } from "./bitset.js";
import { FenwickTree, excelColumnWidthPixels } from "./fenwick.js";
import { AxisDimensions } from "../workbook/axis-dimensions.js";
import { workbookV3SheetMetadata } from "./structure.js";
export class ColumnarWorkbookStore {
    readonly tiles = new Map<string, ColumnarTile>();
    readonly strings: StringInternPool;
    styles: StyleTable;
    readonly hiddenRows = new Map<string, BitSet>();
    readonly filteredRows = new Map<string, BitSet>();
    readonly hiddenColumns = new Map<string, BitSet>();
    readonly measurementColumnWidths = new Map<string, FenwickTree>();
    readonly rowHeights = new Map<string, FenwickTree>();
    readonly columnWidths = new Map<string, FenwickTree>();
    private readonly baseRowHeights = new Map<string, Map<number, number>>();
    private readonly measuredRows = new Map<string, Map<number, number>>();
    private readonly columnSizes = new Map<string, Map<number, number>>();
    revision = 0;
    // Unlike cell revision, this changes even when an eviction and load cancel
    // each other out in the size of the resident set.
    evictionVersion = 0;
    constructor(public shared: WorkbookV3SharedData, public maximumDigitWidthPx = 7, public minimumRowHeightPx = 0, public useNormalRowHeight = false) {
        this.strings = new StringInternPool(shared.strings);
        this.styles = new StyleTable(shared.styles);
        for (const sheet of shared.sheets) {
            const baseHeights = new Map<number, number>();
            this.baseRowHeights.set(sheet.sheetId, baseHeights);
            this.measuredRows.set(sheet.sheetId, new Map());
            this.columnSizes.set(sheet.sheetId, new Map());
            this.hiddenRows.set(sheet.sheetId, new BitSet(sheet.rowCount));
            this.filteredRows.set(sheet.sheetId, new BitSet(sheet.rowCount));
            this.rowHeights.set(sheet.sheetId, new FenwickTree(sheet.rowCount, this.defaultRowHeight(sheet)));
            const metadata = sheet.metadata as unknown as import("../contracts/workbook.js").WorkbookSheet | undefined, hiddenColumns = new BitSet(sheet.columnCount), measured = new FenwickTree(sheet.columnCount, sheet.defaultColumnWidth ?? (metadata ? excelColumnWidthPixels(metadata.defaultColumnWidth, maximumDigitWidthPx, metadata.defaultColumnWidthUnit) : 64));
            this.columnWidths.set(sheet.sheetId, new FenwickTree(sheet.columnCount, measured.defaultSize));
            this.hiddenColumns.set(sheet.sheetId, hiddenColumns);
            this.measurementColumnWidths.set(sheet.sheetId, measured);
            if (metadata) {
                const rows = this.rowHeights.get(sheet.sheetId)!, columns = this.columnWidths.get(sheet.sheetId)!;
                if (metadata.defaultRowsHidden)
                    for (let row = 0; row < sheet.rowCount; row++) {
                        this.hiddenRows.get(sheet.sheetId)!.set(row);
                        rows.set(row, 0);
                    }
                for (const run of metadata.rowDimensions ?? [])
                    for (let row = run.from; row <= Math.min(run.to, sheet.rowCount - 1); row++) {
                        if (run.heightPt !== undefined) baseHeights.set(row, run.heightPt / .75);
                        const hidden = run.hidden ?? metadata.defaultRowsHidden ?? false;
                        this.hiddenRows.get(sheet.sheetId)!.set(row, hidden);
                        rows.set(row, hidden ? 0 : run.heightPt !== undefined ? run.heightPt / .75 : this.defaultRowHeight(sheet));
                    }
                for (const run of metadata.columnDimensions ?? [])
                    for (let column = run.from; column <= Math.min(run.to, sheet.columnCount - 1); column++) {
                        const width = run.width === undefined ? measured.get(column) : excelColumnWidthPixels(run.width, maximumDigitWidthPx);
                        measured.set(column, width);
                        hiddenColumns.set(column, !!run.hidden);
                        columns.set(column, run.hidden ? 0 : width);
                    }
            }
            for (const run of sheet.filteredRowRanges ?? [])
                for (let row = run.from; row <= Math.min(run.to, sheet.rowCount - 1); row++) {
                    this.filteredRows.get(sheet.sheetId)!.set(row);
                    this.rowHeights.get(sheet.sheetId)!.set(row, 0);
                }
        }
        for (const size of shared.axisSizes ?? []) { if (size.pixels === null) this.resetAxisSize(size.sheetId, size.axis, size.index); else this.setAxisSize(size.sheetId, size.axis, size.index, size.pixels); if (size.hidden !== undefined) this.setAxisHidden(size.sheetId, size.axis, size.index, size.hidden); }
    }
    private defaultRowHeight(
      sheet: WorkbookV3SharedData["sheets"][number],
    ): number {
      const metadata = sheet.metadata as unknown as
        | { defaultRowHeightCustom?: boolean }
        | undefined;
      // On Mac the current Normal face supplies the automatic grid height.
      // Explicit sheet defaults, individual heights and hidden rows still win.
      if (this.useNormalRowHeight && metadata && !metadata.defaultRowHeightCustom && this.minimumRowHeightPx > 0)
        return this.minimumRowHeightPx;
      return Math.max(
        sheet.defaultRowHeight ?? 20,
        metadata?.defaultRowHeightCustom ? 0 : this.minimumRowHeightPx,
      );
    }
    /** Transient font measurements change projection axes, never persisted cells or history. */
    setLayoutMetrics(maximumDigitWidthPx: number, minimumRowHeightPx: number, useNormalRowHeight = false): void {
        const columnMetricsChanged = this.maximumDigitWidthPx !== maximumDigitWidthPx;
        this.maximumDigitWidthPx = maximumDigitWidthPx;
        this.minimumRowHeightPx = minimumRowHeightPx;
        this.useNormalRowHeight = useNormalRowHeight;
        for (const sheet of this.shared.sheets) {
            const id = sheet.sheetId, rows = this.rowHeights.get(id)!, bases = this.baseRowHeights.get(id)!, measured = this.measuredRows.get(id)!;
            const rowHeight = this.defaultRowHeight(sheet);
            if (rows.defaultSize !== rowHeight) {
                const fixed = new Set([...bases.keys(), ...measured.keys(), ...this.hiddenRows.get(id)!.indices(), ...this.filteredRows.get(id)!.indices()]);
                rows.setDefaultSize(rowHeight, fixed);
                for (const [row, height] of measured)
                    this.setMeasuredRowHeight(id, row, height);
            }
            if (!columnMetricsChanged) continue;
            const metadata = sheet.metadata as unknown as import("../contracts/workbook.js").WorkbookSheet | undefined;
            const widths = this.measurementColumnWidths.get(id)!, columns = this.columnWidths.get(id)!, sizes = this.columnSizes.get(id)!, nativeWidths = new Map<number, number>();
            const defaultWidth = sheet.defaultColumnWidth ?? (metadata ? excelColumnWidthPixels(metadata.defaultColumnWidth, maximumDigitWidthPx, metadata.defaultColumnWidthUnit) : 64);
            for (const run of metadata?.columnDimensions ?? [])
                if (run.width !== undefined)
                    for (let column = run.from; column <= Math.min(run.to, sheet.columnCount - 1); column++)
                        nativeWidths.set(column, excelColumnWidthPixels(run.width, maximumDigitWidthPx));
            const fixed = new Set([...nativeWidths.keys(), ...sizes.keys(), ...this.hiddenColumns.get(id)!.indices()]);
            widths.setDefaultSize(defaultWidth, fixed);
            columns.setDefaultSize(defaultWidth, fixed);
            for (const column of fixed) {
                const width = sizes.get(column) ?? nativeWidths.get(column) ?? defaultWidth;
                widths.set(column, width);
                columns.set(column, this.hiddenColumns.get(id)!.get(column) ? 0 : width);
            }
        }
        this.revision++;
    }
    updateAppearance(shared: WorkbookV3SharedData): void {
        this.shared = shared;
        this.styles = new StyleTable(shared.styles);
        this.revision++;
    }
    resetAxisSize(sheetId: string, axis: "row" | "column", index: number): void {
        const sheet = this.sheet(sheetId), metadata = sheet.metadata as unknown as import("../contracts/workbook.js").WorkbookSheet | undefined;
        if (!["row", "column"].includes(axis) || !Number.isInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rowCount : sheet.columnCount)) throw new Error("Invalid workbook axis reset.");
        if (axis === "row") {
            const run = metadata?.rowDimensions.find(run => run.from <= index && run.to >= index), hidden = run?.hidden ?? metadata?.defaultRowsHidden ?? false;
            const bases = this.baseRowHeights.get(sheetId)!; if (run?.heightPt === undefined) bases.delete(index); else bases.set(index, run.heightPt / .75);
            this.hiddenRows.get(sheetId)!.set(index, hidden);
            this.rowHeights.get(sheetId)!.set(index, hidden || this.filteredRows.get(sheetId)!.get(index) ? 0 : run?.heightPt !== undefined ? run.heightPt / .75 : Math.max(this.defaultRowHeight(sheet), this.measuredRows.get(sheetId)!.get(index) ?? 0));
        } else {
            this.columnSizes.get(sheetId)!.delete(index);
            const run = metadata?.columnDimensions.find(run => run.from <= index && run.to >= index), widths = this.measurementColumnWidths.get(sheetId)!, width = run?.width === undefined ? widths.defaultSize : excelColumnWidthPixels(run.width, this.maximumDigitWidthPx);
            widths.set(index, width); this.hiddenColumns.get(sheetId)!.set(index, !!run?.hidden); this.columnWidths.get(sheetId)!.set(index, run?.hidden ? 0 : width);
        }
        this.revision++;
    }
    setAxisSize(sheetId: string, axis: "row" | "column", index: number, pixels: number): void {
        const sheet = this.sheet(sheetId), maximum = axis === "row" ? 409 / .75 : 1785;
        if (!["row", "column"].includes(axis) || !Number.isInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rowCount : sheet.columnCount) || !Number.isFinite(pixels) || pixels < 0 || pixels > maximum) throw new Error("Invalid workbook axis size.");
        if (axis === "row") {
            this.baseRowHeights.get(sheetId)!.set(index, pixels);
            this.hiddenRows.get(sheetId)!.set(index, pixels === 0);
            this.rowHeights.get(sheetId)!.set(index, this.filteredRows.get(sheetId)!.get(index) ? 0 : pixels);
        } else {
            this.hiddenColumns.get(sheetId)!.set(index, pixels === 0);
            if (pixels > 0) { this.columnSizes.get(sheetId)!.set(index, pixels); this.measurementColumnWidths.get(sheetId)!.set(index, pixels); }
            this.columnWidths.get(sheetId)!.set(index, pixels);
        }
        this.revision++;
    }
    setAxisHidden(sheetId: string, axis: "row" | "column", index: number, hidden: boolean): void {
        const sheet = this.sheet(sheetId);
        if (!["row", "column"].includes(axis) || !Number.isInteger(index) || index < 0 || index >= (axis === "row" ? sheet.rowCount : sheet.columnCount) || typeof hidden !== "boolean") throw new Error("Invalid workbook axis visibility.");
        if (axis === "row") {
            this.hiddenRows.get(sheetId)!.set(index, hidden);
            const tree = this.rowHeights.get(sheetId)!;
            tree.set(index, hidden || this.filteredRows.get(sheetId)!.get(index) ? 0 : this.baseRowHeights.get(sheetId)!.get(index) ?? Math.max(tree.defaultSize, this.measuredRows.get(sheetId)!.get(index) ?? 0));
        } else {
            this.hiddenColumns.get(sheetId)!.set(index, hidden);
            this.columnWidths.get(sheetId)!.set(index, hidden ? 0 : this.measurementColumnWidths.get(sheetId)!.get(index));
        }
        this.revision++;
    }
    setMeasuredRowHeight(sheetId: string, row: number, pixels: number): void {
        const sheet = this.sheet(sheetId), metadata = sheet.metadata as unknown as import("../contracts/workbook.js").WorkbookSheet | undefined, source = metadata?.rowDimensions.find(run => run.from <= row && run.to >= row);
        if (!Number.isFinite(pixels) || pixels < 0)
            throw new Error("Invalid measured row height.");
        if (this.baseRowHeights.get(sheetId)!.has(row) || this.hiddenRows.get(sheetId)!.get(row) || source?.heightPt !== undefined || source?.autoHeight === false || metadata?.defaultRowHeightCustom && source?.autoHeight !== true)
            return;
        this.measuredRows.get(sheetId)!.set(row, pixels);
        if (!this.filteredRows.get(sheetId)!.get(row))
            this.rowHeights.get(sheetId)!.set(row, Math.max(this.defaultRowHeight(sheet), pixels));
    }
    sheet(id: string) {
        const result = this.shared.sheets.find(sheet => sheet.sheetId === id);
        if (!result)
            throw new Error("Unknown sheet.");
        return result;
    }
    tileId(sheetId: string, row: number, column: number): string { this.sheet(sheetId); checkWorkbookCoordinate(row, column); return workbookTileId(sheetId, Math.floor(row / TILE_ROWS), Math.floor(column / TILE_COLS)); }
    setCell(sheetId: string, row: number, column: number, cell: WorkbookV3Cell): string {
        checkWorkbookCell(cell); this.styles.get(cell.styleId ?? 0);
        const id = this.tileId(sheetId, row, column);
        let tile = this.tiles.get(id);
        if (!tile && cell.value === null && cell.formula === undefined && !cell.styleId)
            return id;
        if (!tile) {
            tile = createColumnarTile(Math.floor(row / TILE_ROWS), Math.floor(column / TILE_COLS));
            this.tiles.set(id, tile);
        }
        writeTileCell(tile, tileOffset(row, column), cell, this.strings);
        this.revision++;
        return id;
    }
    getCell(sheetId: string, row: number, column: number): WorkbookV3Cell { const tile = this.tiles.get(this.tileId(sheetId, row, column)); return tile ? readTileCell(tile, tileOffset(row, column), this.strings) : { value: null }; }
    /** Extract a single column once. Typed-array sorting avoids per-comparison cells/maps. */
    sortRows(sheetId: string, column: number, first = 0, count = this.sheet(sheetId).rowCount - first, descending = false, locale = this.shared.locale ?? "zh-CN", caseSensitive = false): Uint32Array {
        const sheet = this.sheet(sheetId);
        if (!Number.isInteger(first) || !Number.isInteger(count) || count < 0 || first < 0 || first + count > sheet.rowCount)
            throw new Error("Invalid sort range.");
        checkWorkbookCoordinate(0, column);
        const types = new Uint8Array(count), values = new Float64Array(count), strings = new Uint32Array(count), order = new Uint32Array(count);
        for (let i = 0; i < count; i++) {
            const row = first + i, tile = this.tiles.get(workbookTileId(sheetId, row >>> 8, column >>> 5)), at = tileOffset(row, column);
            order[i] = row;
            if (tile) {
                types[i] = tile.types[at]!;
                values[i] = tile.numbers[at]!;
                strings[i] = tile.stringIds[at]!;
                if (types[i] === CellValueType.Formula) {
                    const value = tile.cachedValues?.get(at);
                    types[i] = typeof value === "number" ? CellValueType.Number : typeof value === "boolean" ? CellValueType.Boolean : typeof value === "string" ? tile.cachedErrors?.has(at) ? CellValueType.Error : CellValueType.String : CellValueType.Blank;
                    values[i] = typeof value === "number" ? value : value === true ? 1 : 0;
                    strings[i] = typeof value === "string" ? this.strings.intern(value) : 0;
                }
            }
        }
        const compare = createColumnarSortComparison(types, values, strings, this.strings, locale, caseSensitive);
        order.sort((a, b) => compare(a - first, b - first, descending) || a - b);
        return order;
    }
    filterRows(sheetId: string, column: number, predicate: (value: number | string | boolean | null, row: number) => boolean): BitSet {
        const sheet = this.sheet(sheetId), hidden = this.filteredRows.get(sheetId)!;
        for (let row = 0; row < sheet.rowCount; row++) {
            const tile = this.tiles.get(workbookTileId(sheetId, row >>> 8, column >>> 5)), at = tileOffset(row, column), type = tile?.types[at] ?? 0;
            const value = !tile || type === CellValueType.Blank ? null : type === CellValueType.Number ? tile.numbers[at]! : type === CellValueType.Boolean ? !!tile.numbers[at] : type === CellValueType.Formula ? tile.cachedValues?.get(at) ?? null : this.strings.get(tile.stringIds[at]!);
            this.setRowFiltered(sheetId, row, !predicate(value, row));
        }
        return hidden;
    }
    setRowFiltered(sheetId: string, row: number, filtered: boolean): void {
        const state = this.filteredRows.get(sheetId);
        if (!state) throw new Error("Unknown sheet.");
        if (state.get(row) === filtered) return;
        state.set(row, filtered);
        const heights = this.rowHeights.get(sheetId)!, height = filtered || this.hiddenRows.get(sheetId)!.get(row) ? 0 : this.baseRowHeights.get(sheetId)!.get(row) ?? Math.max(heights.defaultSize, this.measuredRows.get(sheetId)!.get(row) ?? 0);
        if (heights.get(row) !== height) heights.set(row, height);
    }
    querySheetAxisMetrics(sheetId: string): WorkbookSheetAxisMetrics {
        const sheet = this.sheet(sheetId), rows = this.rowHeights.get(sheetId)!, cols = this.columnWidths.get(sheetId)!;
        const frozen = (sheet.metadata as unknown as { frozen?: { rows: number; columns: number } } | undefined)?.frozen;
        const frozenRows = Math.min(sheet.rowCount, frozen?.rows ?? 0), frozenColumns = Math.min(sheet.columnCount, frozen?.columns ?? 0);
        return { sheetId, rowCount: sheet.rowCount, columnCount: sheet.columnCount, frozenRows, frozenColumns,
            defaultRowHeight: rows.defaultSize, defaultColumnWidth: cols.defaultSize,
            frozenHeight: rows.prefix(frozenRows), frozenWidth: cols.prefix(frozenColumns), totalHeight: rows.prefix(rows.length), totalWidth: cols.prefix(cols.length) };
    }
    queryAxisPosition(sheetId: string, row: number, column: number): WorkbookAxisPosition {
        const sheet = this.sheet(sheetId);
        checkWorkbookCoordinate(row, column);
        if (row >= sheet.rowCount || column >= sheet.columnCount) throw new Error("Axis coordinate is outside the sheet.");
        const rows = this.rowHeights.get(sheetId)!, cols = this.columnWidths.get(sheetId)!;
        return { top: rows.prefix(row), left: cols.prefix(column), height: rows.get(row), width: cols.get(column) };
    }
    /** Drawing markers can lie beyond the last stored cell. Sparse native runs
     * extend the current Worker axes without allocating full worksheet trees. */
    queryDrawingPositions(sheetId: string, coordinates: readonly { row: number; column: number }[]): readonly WorkbookAxisPosition[] {
        const sheet = this.sheet(sheetId);
        if (!Array.isArray(coordinates) || coordinates.length > 10000) throw new Error("Drawing markers exceed their coordinate budget.");
        for (const at of coordinates) checkWorkbookCoordinate(at.row, at.column);
        const rows = this.rowHeights.get(sheetId)!, cols = this.columnWidths.get(sheetId)!;
        let metadata: ReturnType<typeof workbookV3SheetMetadata> | undefined, tailRows: AxisDimensions | undefined, tailCols: AxisDimensions | undefined;
        const tail = (axis: "row" | "column"): AxisDimensions => {
            metadata ??= workbookV3SheetMetadata(sheet);
            if (axis === "row") return tailRows ??= new AxisDimensions(1048576, metadata.defaultRowsHidden ? 0 : this.defaultRowHeight(sheet), metadata.rowDimensions.map(run => ({ from: run.from, to: run.to, sizePt: (run.hidden ?? metadata!.defaultRowsHidden) ? 0 : run.heightPt === undefined ? this.defaultRowHeight(sheet) : run.heightPt / .75 })));
            const width = sheet.defaultColumnWidth ?? excelColumnWidthPixels(metadata.defaultColumnWidth, this.maximumDigitWidthPx, metadata.defaultColumnWidthUnit);
            return tailCols ??= new AxisDimensions(16384, width, metadata.columnDimensions.map(run => ({ from: run.from, to: run.to, sizePt: run.hidden ? 0 : run.width === undefined ? width : excelColumnWidthPixels(run.width, this.maximumDigitWidthPx) })));
        };
        const position = (tree: FenwickTree, axis: "row" | "column", index: number): number => index <= tree.length ? tree.prefix(index) : tree.prefix(tree.length) + tail(axis).position(index) - tail(axis).position(tree.length);
        return coordinates.map(at => ({ top: position(rows, "row", at.row), left: position(cols, "column", at.column), height: at.row < rows.length ? rows.get(at.row) : tail("row").size(at.row), width: at.column < cols.length ? cols.get(at.column) : tail("column").size(at.column) }));
    }
    resolveAxisWindow(sheetId: string, scrollTopPx: number, scrollLeftPx: number, viewportWidthPx: number, viewportHeightPx: number): WorkbookAxisWindow {
        for (const value of [scrollTopPx, scrollLeftPx, viewportWidthPx, viewportHeightPx])
            if (!Number.isFinite(value) || value < 0) throw new Error("Invalid axis viewport.");
        const metrics = this.querySheetAxisMetrics(sheetId);
        // Each next lower-bound skips an arbitrary run of zero-height rows in
        // O(log R), including hidden/filter runs spanning the entire worksheet.
        const axis = (tree: FenwickTree, frozen: number, scroll: number, extent: number): { ids: number[]; offsets: number[]; sizes: number[] } => {
            const ids: number[] = [], offsets: number[] = [], sizes: number[] = [];
            const total = tree.prefix(tree.length), fixed = tree.prefix(frozen);
            const collect = (from: number, to: number, minimum: number): void => {
                if (from >= Math.min(total, to)) return;
                // A fractional offset + size can round below the Fenwick
                // boundary and select the same cell twice. Walk visible
                // indices directly and use a lower bound only for hidden runs.
                let index = Math.max(minimum, tree.indexAt(from));
                while (index < tree.length) {
                    const offset = tree.prefix(index);
                    if (offset >= to) break;
                    const size = tree.get(index);
                    if (size <= 0) {
                        index = Math.max(index + 1, tree.indexAt(offset + Number.EPSILON * Math.max(1, total) * 8));
                        continue;
                    }
                    ids.push(index); offsets.push(offset); sizes.push(size);
                    if (ids.length > 100000) throw new Error("Axis viewport exceeds its visible-index budget.");
                    index++;
                }
            };
            if (extent > 0 && tree.length) {
                collect(0, Math.min(fixed, extent), 0);
                if (extent > fixed) collect(Math.min(total, fixed + scroll), Math.min(total, fixed + scroll + extent - fixed), frozen);
            }
            return { ids, offsets, sizes };
        };
        const rows = axis(this.rowHeights.get(sheetId)!, metrics.frozenRows, scrollTopPx, viewportHeightPx), cols = axis(this.columnWidths.get(sheetId)!, metrics.frozenColumns, scrollLeftPx, viewportWidthPx);
        return { rows: rows.ids, rowOffsets: rows.offsets, rowHeights: rows.sizes, cols: cols.ids, colOffsets: cols.offsets, colWidths: cols.sizes, totalHeight: metrics.totalHeight, totalWidth: metrics.totalWidth };
    }
    projectViewport(query: WorkbookViewport, missingFormula?: (row: number, column: number) =>
        { readonly value: import("./types.js").WorkbookCellValue; readonly error: boolean } | undefined): WorkbookViewportFrame {
        const sheet = this.sheet(query.sheetId), filtered = this.filteredRows.get(query.sheetId)!, hidden = this.hiddenRows.get(query.sheetId)!;
        checkWorkbookCoordinate(query.row, query.column);
        if (!Number.isInteger(query.rows) || !Number.isInteger(query.columns) || query.rows < 0 || query.columns < 0 || query.rows * query.columns > 100000 || query.row + query.rows > 1048576 || query.column + query.columns > 16384)
            throw new Error("Viewport exceeds budget.");
        const count = query.rows * query.columns, labels: string[] = [], labelIds = new Map<string, number>();
        const body = new Uint8Array(32 + count * 24), view = new DataView(body.buffer);
        body.set([68, 87, 86, 50]);
        view.setUint32(4, query.row, true);
        view.setUint32(8, query.column, true);
        view.setUint32(12, query.rows, true);
        view.setUint32(16, query.columns, true);
        view.setUint32(20, this.revision, true);
        for (let r = 0; r < query.rows; r++)
            for (let c = 0; c < query.columns; c++) {
                const row = query.row + r, column = query.column + c, tile = this.tiles.get(workbookTileId(query.sheetId, row >>> 8, column >>> 5)), at = tileOffset(row, column), pos = 32 + (r * query.columns + c) * 24;
                let type = tile?.types[at] ?? 0;
                let value: number | string | boolean | null = null;
                if (tile) {
                    value = type === CellValueType.Formula ? tile.cachedValues?.get(at) ?? null : type === CellValueType.Number ? tile.numbers[at]! : type === CellValueType.Boolean ? !!tile.numbers[at] : type === CellValueType.String || type === CellValueType.Error ? this.strings.get(tile.stringIds[at]!) : null;
                    if (type === CellValueType.Formula) {
                        const preview = value === null ? missingFormula?.(row, column) : undefined;
                        if (preview) value = preview.value;
                        type = value === null ? CellValueType.Blank : typeof value === "number" ? CellValueType.Number :
                            typeof value === "boolean" ? CellValueType.Boolean :
                            (preview?.error ?? tile.cachedErrors?.has(at)) ? CellValueType.Error : CellValueType.String;
                    }
                    view.setUint32(pos + 4, tile.styleIds[at]!, true);
                }
                body[pos] = type;
                body[pos + 1] = (row < sheet.rowCount && filtered.get(row) ? 1 : 0) | (row < sheet.rowCount && hidden.get(row) ? 2 : 0);
                view.setFloat64(pos + 8, typeof value === "number" ? value : value === true ? 1 : 0, true);
                if (typeof value === "string") {
                    let id = labelIds.get(value);
                    if (id === undefined) {
                        id = labels.length;
                        labels.push(value);
                        labelIds.set(value, id);
                    }
                    view.setUint32(pos + 16, id, true);
                }
            }
        const text = encode(JSON.stringify(labels)), result = new Uint8Array(body.length + text.length);
        result.set(body);
        result.set(text, body.length);
        new DataView(result.buffer).setUint32(24, text.length, true);
        return { frame: result, transferables: [result.buffer] };
    }
    get allocatedBytes(): number {
        let result = 0;
        for (const tile of this.tiles.values())
            result += tileByteLength(tile);
        return result;
    }
}
