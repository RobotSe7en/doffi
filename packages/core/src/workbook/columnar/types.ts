import { WorkbookErrorValueSchema, type WorkbookSheet } from "../../contracts/workbook.js";
import type { KernelValue } from "../../kernel/types.js";
import type { ChunkPackageStore } from "../../chunk-package/store.js";
export const TILE_ROWS = 256;
export const TILE_COLS = 32;
export const TILE_CELLS = TILE_ROWS * TILE_COLS;
export enum CellValueType {
    Blank = 0,
    Number = 1,
    String = 2,
    Boolean = 3,
    Error = 4,
    Formula = 5
}
export type WorkbookCellValue = number | string | boolean | null;
export interface WorkbookCell {
    readonly value: WorkbookCellValue;
    readonly formula?: string;
    readonly error?: boolean;
    readonly styleId?: number;
}
export interface RangeFormulaUpdate {
    readonly at: import("../reference.js").WorkbookReferenceLocation;
    readonly expression?: string;
    readonly result?: { readonly value: WorkbookCellValue; readonly error: boolean };
}
export interface ColumnarTile {
    readonly tileRow: number;
    readonly tileCol: number;
    readonly types: Uint8Array;
    readonly numbers: Float64Array;
    readonly stringIds: Uint32Array;
    readonly styleIds: Uint32Array;
    formulaAstIds?: Uint32Array;
    cachedValues?: Map<number, WorkbookCellValue>;
    cachedErrors?: Set<number>;
    readonly clocks: Map<number, {
        readonly source?: WorkbookCellSource;
        readonly actor: string;
        readonly seq: number;
        readonly clock: number;
    }>;
}
/** An undo has its own LWW receipt, but restores the earlier physical layer. */
export type WorkbookCellSource = readonly [clock: number, actor: string, seq: number] | null;
export interface WorkbookSheetDescriptor {
    readonly rulesChanged?: boolean;
    readonly ruleVersions?: Readonly<Record<string,string>>;
    readonly hyperlinksChanged?: boolean;
    readonly tableVersions?: Readonly<Record<string, string>>;
    readonly drawingCopies?: readonly import("./drawing-transfer.js").WorkbookDrawingCopy[];
    readonly drawingRemovals?: readonly string[];
    readonly drawingChanges?: readonly import("./drawings.js").WorkbookDrawingChange[];
    readonly drawingOrder?: readonly string[];
    readonly objectHyperlinks?: readonly import("../../contracts/workbook.js").WorkbookObjectHyperlink[];
    readonly commentThreads?: readonly import("./comments.js").WorkbookCommentThread[];
    readonly commentAxis?: number;
    readonly commentsChanged?: boolean;
    readonly printVersion?: string;
    readonly sheetId: string;
    readonly name: string;
    readonly rowCount: number;
    readonly columnCount: number;
    readonly tileIds: readonly string[];
    readonly nativePart?: string;
    /** Authorized source worksheet cloned to a distinct native part on export. */
    readonly sourceNativePart?: string;
    /** Stable native identities survive copied-sheet table/column edits and source deletion. */
    readonly copiedTableSources?: readonly { readonly tableId: string; readonly sourceTableId: string; readonly columns: readonly { readonly columnId: string; readonly sourceColumnId: string }[] }[];
    /** Derived row visibility, packed at 24 bits per word. */
    readonly filteredRowMask?: string;
    readonly filteredRowRanges?: readonly {
        readonly from: number;
        readonly to: number;
    }[];
    readonly defaultRowHeight?: number;
    readonly defaultColumnWidth?: number;
    readonly metadata?: KernelValue;
}
export function workbookSheetMetadata(sheet: WorkbookSheetDescriptor): WorkbookSheet {
  const metadata: WorkbookSheet = { sheetId: sheet.sheetId, name: sheet.name, visibility: "visible", defaultRowHeightPt: (sheet.defaultRowHeight ?? 20) * .75, defaultColumnWidth: 8.43, defaultCssClass: "cell-default", rowDimensions: [], columnDimensions: [], merges: [], frozen: { rows: 0, columns: 0 }, showGridLines: true, rightToLeft: false, ...(sheet.metadata ?? {}) as Partial<WorkbookSheet> };
  return { ...metadata, columnDimensions: metadata.columnDimensions.map(run => ({ ...run, unit: run.unit ?? "characters" })) };
}
export interface WorkbookAssetReference {
    readonly sha256: string;
    readonly byteLength: number;
    readonly mimeType: string;
}
export interface WorkbookSharedData {
    /** Only the operation-log owners, never the permutation or cell data. */
    readonly rangeChunks?: readonly string[];
    /** Original identities remain stable even when a proposal crosses a tile. */
    readonly pendingStructure?: {
        readonly origins: readonly import("./structure-proposals.js").WorkbookProposalOrigin[];
        readonly records: readonly import("./structure-proposals.js").WorkbookProposalRecord[];
    };
    /** Immutable native sheet names used to project references after catalog edits. */
    readonly sourceSheets?: readonly { readonly sheetId: string; readonly name: string }[];
    /** Still-active direct writes whose previous style has been retired. */
    readonly retiredAgentStyles?: readonly string[];
    readonly catalogStamp?: import("./structure.js").WorkbookCatalogStamp;
    readonly axisEdits?: readonly import("./structure.js").WorkbookAxisEdit[];
    readonly sheets: readonly WorkbookSheetDescriptor[];
    readonly strings: readonly string[];
    readonly styles: readonly KernelValue[];
    readonly cellStyles?: import("../../contracts/workbook-cell-styles.js").WorkbookCellStyles;
    readonly assets?: Readonly<Record<string, WorkbookAssetReference>>;
    readonly visualRules?: readonly import("./visual-rules.js").WorkbookNativeVisualRule[];
    readonly richTextCells?: readonly WorkbookRichTextCell[];
    readonly axisSizes?: readonly WorkbookAxisSize[];
    readonly filterOverrides?: Readonly<Record<string, import("./filter-state.js").WorkbookFilterRecord>>;
    readonly nativeWorkbookPart?: string;
    readonly nativeMetadata?: KernelValue;
    readonly auxiliaryContent?: string;
    readonly definedNames?: KernelValue;
    readonly numberFormats?: KernelValue;
    readonly calculatedResults?: readonly RangeFormulaUpdate[];
    readonly formulaIndex?: readonly {
        readonly sheetId: string;
        readonly row: number;
        readonly column: number;
        readonly expression: string;
    }[];
    readonly nativeParts?: Readonly<Record<string, WorkbookAssetReference>>;
    readonly locale?: string;
    readonly iterationEnabled?: true;
    readonly dateSystem: "1900" | "1904";
}
export interface WorkbookPackageStore extends ChunkPackageStore {
    /** Optional complete set of tiles changed since native import. Omit to replay all. */
    changedChunkIds?(): Promise<readonly string[] | undefined>;
}
export interface WorkbookViewport {
    readonly sheetId: string;
    readonly row: number;
    readonly column: number;
    readonly rows: number;
    readonly columns: number;
}
/** Small geometry projections; full Fenwick arrays stay Worker-owned. CSS pixels. */
export interface WorkbookSheetAxisMetrics {
    readonly sheetId: string;
    readonly rowCount: number;
    readonly columnCount: number;
    readonly frozenRows: number;
    readonly frozenColumns: number;
    readonly defaultRowHeight: number;
    readonly defaultColumnWidth: number;
    readonly frozenHeight: number;
    readonly frozenWidth: number;
    readonly totalHeight: number;
    readonly totalWidth: number;
}
export interface WorkbookAxisWindow {
    /** Visible indexes, including the visible part of frozen panes. */
    readonly rows: readonly number[];
    readonly rowOffsets: readonly number[];
    readonly rowHeights: readonly number[];
    readonly cols: readonly number[];
    readonly colOffsets: readonly number[];
    readonly colWidths: readonly number[];
    readonly totalHeight: number;
    readonly totalWidth: number;
}
export interface WorkbookAxisPosition {
    readonly top: number;
    readonly left: number;
    readonly height: number;
    readonly width: number;
}
export interface WorkbookViewportFrame {
    readonly frame: Uint8Array;
    readonly transferables: readonly ArrayBuffer[];
}
export const workbookTileId = (sheetId: string, tileRow: number, tileCol: number): string => `${sheetId}.t${tileRow}.${tileCol}`;
export function checkWorkbookCoordinate(row: number, column: number): void {
    if (!Number.isSafeInteger(row) || row < 0 || row >= 1048576 || !Number.isSafeInteger(column) || column < 0 || column >= 16384)
        throw new Error("Invalid workbook coordinate.");
}
const workbookErrors = new Set<string>(WorkbookErrorValueSchema.options);
export const isWorkbookErrorValue = (value: unknown): value is string => typeof value === "string" && workbookErrors.has(value);
export function checkWorkbookCell(cell: WorkbookCell): void {
    if (!cell || typeof cell !== "object" || Array.isArray(cell) || Object.keys(cell).some(key => !["value", "formula", "error", "styleId"].includes(key)) || cell.value === undefined || !(cell.value === null || typeof cell.value === "string" && cell.value.length <= 32767 || typeof cell.value === "number" && Number.isFinite(cell.value) || typeof cell.value === "boolean") || cell.formula !== undefined && (typeof cell.formula !== "string" || !cell.formula.startsWith("=") || cell.formula.length > 8192) || cell.styleId !== undefined && (!Number.isSafeInteger(cell.styleId) || cell.styleId < 0 || cell.styleId > 0xffffffff) || cell.error !== undefined && typeof cell.error !== "boolean" || cell.error === true && !isWorkbookErrorValue(cell.value))
        throw new Error("Invalid workbook cell value.");
}
export interface WorkbookFilter {
    readonly operator: "eq" | "ne" | "gt" | "gte" | "lt" | "lte" | "contains";
    readonly value: WorkbookCellValue;
}
export interface WorkbookSheetRange {
    readonly sheetId: string;
    readonly from: {
        readonly row: number;
        readonly column: number;
    };
    readonly to: {
        readonly row: number;
        readonly column: number;
    };
}

export interface WorkbookAxisSize {
    readonly sheetId: string;
    readonly axis: "row" | "column";
    readonly index: number;
    /** null is a stamped reset to the original native/automatic dimension. */
    readonly pixels: number | null;
    /** Visibility is independent of the retained unhidden dimension. */
    readonly hidden?: boolean;
    readonly opId: import("../../kernel/types.js").ItemId;
    readonly clock: number;
}

export interface WorkbookRichTextCell {
    readonly sheetId: string;
    readonly row: number;
    readonly column: number;
    readonly text: string;
    readonly runs: readonly { readonly text: string; readonly cssClass?: string }[];
}
