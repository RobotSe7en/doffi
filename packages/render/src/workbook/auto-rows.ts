import { WorkbookPrintFonts } from "./print-fonts.js";
import type { WorkbookViewport as WorkbookWindow } from "@doffi/core";
import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WorkbookCoordinate, WorkbookNumberFormatter, WorkbookRuleReadLimits, WorkbookSheet } from "@doffi/core";
import type { WorkbookDisplayCell } from "@doffi/core/internal";
import type { FontResolution } from "../contracts.js";
import { FontProbeCache } from "../font-probe-cache.js";
import { WorkbookCellSources } from "./cell-source.js";
import { layoutWorkbookRowTexts } from "./row-text-layout.js";
import type { WorkbookColumnFont } from "./column-font.js";
import { worksheetDimensions, worksheetColumnDimensions } from "./dimensions.js";
import type { WorkbookSurface } from "./surface.js";
import { WorkbookMergeIndex } from "./projection.js";
import type { WorkbookRuleSource } from "./rule-source.js";
import { cellSourceUnits, checkWindowCancellation } from "./window-source.js";
import type { WorkbookWindowSource } from "./window-source.js";
import { implicitWorkbookFontRegions, implicitWorkbookRowSources } from "./implicit-row-sources.js";
import { waitForWorkbookRead } from "./read-cancellation.js";
import { WorkbookRowSourcePrototypes } from "./row-source-prototypes.js";
import type { WorkbookSourceCell } from "./cell-source.js";
import { WorkbookRowMetrics } from "./row-metric-cache.js";
import type { WorkbookRowTypography } from "./row-metric-cache.js";

export interface WorkbookAutoRowLimits {
  readonly maxCells: number;
  /** Queried slots, implicit coordinates and per-row appearance-region checks. */
  readonly maxReadCells: number;
  readonly maxCodeUnits: number;
}
export const DEFAULT_AUTO_ROW_LIMITS: WorkbookAutoRowLimits = Object.freeze({ maxCells: 2_500_000, maxReadCells: 8_000_000, maxCodeUnits: 256 * 1024 * 1024 });
const rowsPerRead = 128;
const maxFontDiagnostics = 50_000;
const fontBand = (row: number): number => row - row % rowsPerRead;
export interface WorkbookAutoRows {
  readonly dimensions: ReturnType<typeof worksheetDimensions>;
  readonly fonts: readonly FontResolution[];
  readonly usedFallbackLineMetrics: boolean;
  readonly measuredCells: number;
}

/** Source height overrides remain sparse, and a hidden row is never expanded. */
function automatic(sheet: DeepReadonly<WorkbookSheet>, row: number): boolean {
  let low = 0, high = sheet.rowDimensions.length;
  while (low < high) { const mid = (low + high) >>> 1; if (sheet.rowDimensions[mid]!.to < row) low = mid + 1; else high = mid; }
  const run = sheet.rowDimensions[low], dimension = run && run.from <= row ? run : undefined;
  return !(dimension?.hidden ?? sheet.defaultRowsHidden) && dimension?.heightPt === undefined
    && (dimension?.autoHeight ?? !sheet.defaultRowHeightCustom);
}

/** Build one stable index before publishing any viewport for a worksheet. Read
 * only declared chunks, retain one bounded batch, and release every temporary
 * source/display node. Horizontal scrolling cannot change row prefix sums.
 * Imported formula caches remain imported; this pass does not mark them fresh. */
export async function measureWorkbookAutoRows(surface: Pick<WorkbookSurface, "source" | "view" | "fontProbes">, source: WorkbookWindowSource,
  sheetId: string, normal: WorkbookColumnFont, formatter: WorkbookNumberFormatter, signal: AbortSignal,
  options: Partial<WorkbookAutoRowLimits> = {}, rules?: { readonly source: WorkbookRuleSource; readonly limits: WorkbookRuleReadLimits }): Promise<WorkbookAutoRows> {
  const limits = { ...DEFAULT_AUTO_ROW_LIMITS, ...options }, snapshot = source.snapshot;
  if (Object.keys(limits).some(key => !Object.hasOwn(DEFAULT_AUTO_ROW_LIMITS, key)) || !Object.values(limits).every(value => Number.isSafeInteger(value) && value > 0))
    throw new DocumentError("InvalidOperation", "Automatic worksheet rows require supported positive budgets.");
  const selectedSheet = snapshot.workbook.sheets.find(sheet => sheet.sheetId === sheetId);
  if (!selectedSheet) throw new DocumentError("InvalidOperation", "Automatic rows require a source worksheet.");
  const sheet = selectedSheet;
  const measurementColumns = worksheetColumnDimensions(sheet, normal.maximumDigitWidthPx, true), merges = new WorkbookMergeIndex(sheet.merges);
  const formats = new Map(snapshot.workbook.numberFormats.map(format => [format.formatId, format]));
  // Native class-only styles have no coordinate/ancestor selectors. A custom
  // package with any other selector still resolves every cell independently.
  const simpleClasses = /^(?:\s*\.[a-zA-Z_][-\w]*\s*\{[^{}]*\}\s*)*$/.test(snapshot.themeCss);
  const typography = new WorkbookRowMetrics(simpleClasses);
  const metricCache = new Map<object, number>();
  const fontCache = new Map<WorkbookRowTypography, number>();
  const columnFonts = sheet.columnDimensions.some(run => run.cssClass);
  const fontRegions = implicitWorkbookFontRegions(snapshot, sheet, simpleClasses);
  const implicitFonts = columnFonts || sheet.rowDimensions.some(run => run.cssClass) || fontRegions.length > 0;
  const heights = new Map<number, number>(), fonts = new WorkbookPrintFonts();
  function collectFont(font: FontResolution): FontResolution {
    const known = fonts.find(font);
    if (known) return known;
    if (fonts.size >= maxFontDiagnostics)
      throw new DocumentError("ResourceLimitExceeded", "Automatic row font diagnostics exceed their budget.");
    fonts.add(font);
    return font;
  }
  const occupied = new Map<number, Set<number>>(); let lastUsedRow = -1;
  let visited = 0, units = 0, measuredCells = 0, usedFallbackLineMetrics = false, checkpoint = performance.now();
  const chunks = source.view.regions(sheetId);
  const identity = { documentId: snapshot.documentId, revision: snapshot.revision };
  // Preflight sparse query slots before the first provider request. Fixed or
  // hidden rows need no measurement; column fonts still need their used bounds.
  async function rowWindows(): Promise<WorkbookWindow[]> {
    const windows: WorkbookWindow[] = [];
    for (const [index, chunk] of chunks.entries()) {
      checkWindowCancellation(signal);
      if (index && index % 32 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); checkWindowCancellation(signal); }
      let start: number | undefined;
      for (let row = chunk.tileRow * 256; row <= chunk.tileRow * 256 + 256; row++) {
        const include = row < chunk.tileRow * 256 + 256 && (columnFonts || automatic(sheet, row));
        if (include && start === undefined) start = row;
        if (!include && start !== undefined) {
          visited += (row - start) * 32;
          if (visited > limits.maxReadCells) throw new DocumentError("ResourceLimitExceeded", "Automatic row discovery exceeds its cumulative query budget.");
          for (let from = start; from < row;) {
            const rows = Math.min(fontBand(from) + rowsPerRead - from, row - from);
            windows.push({ sheetId, row: from, column: chunk.tileCol * 32, rows, columns: 32 });
            from += rows;
          }
          start = undefined;
        }
      }
    }
    return windows;
  }
  const windows = await rowWindows();
  const prototypes = simpleClasses && !sheet.conditionalRules?.length && !sheet.tables?.length ? new WorkbookRowSourcePrototypes(surface.source, snapshot, sheetId) : undefined;
  const probes = surface.fontProbes ?? new FontProbeCache(), fontEpoch = probes.watch(surface.source.ownerDocument.fonts).epoch;
  async function measure(coordinates: readonly Readonly<WorkbookCoordinate>[], byCoordinate: ReadonlyMap<number, WorkbookDisplayCell>): Promise<void> {
    checkWindowCancellation(signal);
    const fontState = probes.watch(surface.source.ownerDocument.fonts);
    if (!fontState.ready || fontState.epoch !== fontEpoch) throw new DocumentError("InvalidOperation", "Worksheet fonts changed during automatic row measurement.");
    let current;
    if (sheet.conditionalRules?.length || sheet.dataValidations?.length || rules?.source.currentValues) {
      if (!rules) throw new DocumentError("InvalidOperation", "Automatic rule appearance requires an authorized current-value provider.");
      const request = Object.freeze({ ...identity, sheetId, ...rules.limits, coordinates: Object.freeze(coordinates), ...(rules.source.currentValues ? { includeCurrent: true } : {}) });
      current = await waitForWorkbookRead(rules.source.read(request, signal), signal); checkWindowCancellation(signal);
    }
    const shared = new Map<number, WorkbookSourceCell>(), ordinary: Readonly<WorkbookCoordinate>[] = [];
    for (const point of coordinates) {
      const key = point.row * 16_384 + point.column, cell = byCoordinate.get(key), source = cell && prototypes?.get(cell);
      if (source) shared.set(key, source); else ordinary.push(point);
    }
    const sources = ordinary.length ? new WorkbookCellSources(surface.source, snapshot, { ...identity, sheetId, sourceCoordinates: ordinary,
      getCell: (row, column) => byCoordinate.get(row * 16_384 + column) }, 50_000 - (prototypes?.nodes ?? 0), current) : undefined;
    try {
      const values = new Map(current?.cells.map(cell => [cell.row * 16_384 + cell.column, cell.current]));
      const inputs = coordinates.map(point => {
        const cell = byCoordinate.get(point.row * 16_384 + point.column), result = values.get(point.row * 16_384 + point.column);
        const key = point.row * 16_384 + point.column;
        return { source: shared.get(key) ?? sources!.get(point.row, point.column)!, value: result ? result.kind === "value" ? result.value : undefined : cell?.value, formula: Boolean(cell?.formula) || shared.has(key),
          widthPt: measurementColumns.size(point.column), heightPt: sheet.defaultRowHeightPt, bordered: false };
      });
      const selected: typeof inputs = [];
      const keys = inputs.map(input => typography.key(input, formatter, formats)), pending = new Map<object, number>();
      const indices = inputs.map((input, index) => {
        const key = keys[index]; if (key !== undefined && metricCache.has(key)) return -1;
        if (key !== undefined && pending.has(key)) return pending.get(key)!;
        const at = selected.length; selected.push(input); if (key !== undefined) pending.set(key, at); return at;
      });
      const measured = layoutWorkbookRowTexts(surface.view, snapshot, selected, formatter, normal.spaceWidthPx, fontCache, input => typography.font(input), probes);
      usedFallbackLineMetrics ||= measured.usedFallbackLineMetrics;
      for (const font of measured.fonts) collectFont(font);
      for (const [index, cell] of coordinates.entries()) {
        const key = keys[index], required = indices[index] === -1 ? metricCache.get(key!) : measured.heights[indices[index]!];
        if (required === undefined) continue;
        if (key !== undefined) metricCache.set(key, required);
        // Excel's native maximum is 409pt. Quantize upward to a CSS pixel so
        // the last line cannot be lost to fractional prefix-sum rounding.
        const height = Math.min(409, Math.max(sheet.defaultRowHeightPt, Math.ceil(required / .75) * .75));
        if (height > (heights.get(cell.row) ?? sheet.defaultRowHeightPt)) heights.set(cell.row, height);
      }
    } finally { sources?.dispose(); }
    if (performance.now() - checkpoint >= 8) { await new Promise<void>(resolve => setTimeout(resolve, 0)); checkpoint = performance.now(); }
  }
  try {
    for (const window of windows) {
      const response = await source.read([window], { maxCells: 4096, maxCodeUnits: Math.min(limits.maxCodeUnits, 8 * 1024 * 1024) }, signal);
      checkWindowCancellation(signal);
      const cells: WorkbookDisplayCell[] = [];
      for (const cell of response) {
        lastUsedRow = Math.max(lastUsedRow, cell.row);
        if (implicitFonts) { let columns = occupied.get(cell.row); if (!columns) { columns = new Set(); occupied.set(cell.row, columns); } columns.add(cell.column); }
        if (++measuredCells > limits.maxCells) throw new DocumentError("ResourceLimitExceeded", "Automatic rows exceed their cumulative source-cell budget.");
        units += cellSourceUnits(cell);
        if (units > limits.maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Automatic rows exceed their cumulative source-text budget.");
        // Merged cells do not drive native AutoFit; their complete source extent
        // is retained by ordinary merge layout rather than distributed over rows.
        if (automatic(sheet, cell.row) && measurementColumns.size(cell.column) > 0 && !merges.at(cell.row, cell.column)) cells.push(cell);
      }
      for (let offset = 0; offset < cells.length; offset += 128) {
        const batch = cells.slice(offset, offset + 128);
        await measure(batch.map(cell => Object.freeze({ row: cell.row, column: cell.column })), new Map(batch.map(cell => [cell.row * 16_384 + cell.column, cell])));
      }
    }
    let implicit: Readonly<WorkbookCoordinate>[] = [];
    const admit = (): void => {
      if (++visited > limits.maxReadCells) throw new DocumentError("ResourceLimitExceeded", "Automatic row discovery exceeds its cumulative query and implicit-discovery budget.");
    };
    for await (const point of implicitWorkbookRowSources(sheet, measurementColumns, occupied, lastUsedRow,
      simpleClasses && !sheet.conditionalRules?.length && !sheet.tables?.length, row => automatic(sheet, row), (row, column) => merges.at(row, column)?.to.column, admit, signal, fontRegions)) {
      implicit.push(point);
      if (implicit.length === 128) { await measure(implicit, new Map()); implicit = []; }
    }
    if (implicit.length) await measure(implicit, new Map());

    checkWindowCancellation(signal);
    const finalFonts = probes.watch(surface.source.ownerDocument.fonts);
    if (!finalFonts.ready || finalFonts.epoch !== fontEpoch) throw new DocumentError("InvalidOperation", "Worksheet fonts changed during automatic row measurement.");
    const finalDiagnostics = Object.freeze([...fonts.values()]);
    return { dimensions: worksheetDimensions(sheet, normal.maximumDigitWidthPx, heights), fonts: finalDiagnostics, usedFallbackLineMetrics, measuredCells };
  } finally { prototypes?.dispose(); if (!surface.fontProbes) probes.clear(); }
}
