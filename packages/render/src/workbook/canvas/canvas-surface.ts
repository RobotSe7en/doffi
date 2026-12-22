import { collectDocumentFontNames, loadWordWebFonts } from "../../fonts.js";
import type { WordWebFont } from "../../fonts.js";
import { WORKBOOK_GRID_PAINT } from "../grid-projection.js";
import { FontProbeCache } from "../../font-probe-cache.js";
import type { ActorPresence, OpEnvelope, SourceStyleMap, WorkbookRuleReadResponse, WorkbookAxisWindow, WorkbookKernelSession, WorkbookRange, WorkbookSheet, WorkbookSheetAxisMetrics, WorkbookSheetDescriptor } from "@doffi/core";
import { WorkbookCanvasCellPainter, inWorkbookRange } from "./cell-painter.js";
import type { WorkbookCanvasRect, WorkbookCanvasVisualRule } from "./cell-painter.js";
import { paintWorkbookNativeVisual } from "./native-visual-rules.js";
import type { WorkbookCanvasNativeVisualRule, WorkbookCanvasVisualRulesResponse } from "./native-visual-rules.js";
import { DecodedWorkbookViewport } from "./viewport-decoder.js";
import type { WorkbookViewportCell } from "./viewport-decoder.js";
import { parseStrictCssColor } from "../../drawing/color.js";
import { LogicalWorkbookScroller } from "./logical-scroller.js";
import { WorkbookV3DrawingLayer } from "./drawing-layer.js";
import type { FontResolution } from "../../contracts.js";
export interface WorkbookCanvasSelection { readonly from: { readonly row: number; readonly column: number }; readonly to: { readonly row: number; readonly column: number } }
export type WorkbookCanvasHitRegion = "cell" | "rowHeader" | "colHeader" | "fillHandle" | "filterButton" | "corner";
export interface WorkbookCanvasHit { readonly row: number; readonly column: number; readonly region: WorkbookCanvasHitRegion; readonly tableId?: string; readonly resize?: "row" | "column" }
export interface CanvasWorkbookSurfaceOptions {
  /** Display one worksheet point per CSS pixel, as on the Mac desktop. */
  readonly macPointScale?: boolean;
  readonly fonts?: readonly WordWebFont[];
  readonly sheetId?: string; readonly hostLocale?: string; readonly inertia?: boolean; readonly visualRules?: readonly WorkbookCanvasVisualRule[];
  readonly drawingInteraction?: import("./drawing-controls.js").WorkbookDrawingInteraction;
  readonly onFrame?: (info: { readonly durationMs: number; readonly cells: number; readonly dropped: number }) => void;
  readonly onDiagnostic?: (issue: { readonly ruleId: string; readonly reason: string; readonly row?: number; readonly column?: number }) => void;
  readonly onFontDiagnostics?: (fonts: readonly FontResolution[]) => void;
  readonly onSheetChange?: (sheetId: string) => void;
  readonly onError?: (error: unknown) => void;
}
type NativeFilter = NonNullable<WorkbookSheet["autoFilter"]>;
interface FilterButtons { range: WorkbookRange; columns: Map<number, NativeFilter["columns"][number]> }
function filterButtons(filter: NativeFilter): FilterButtons {
  return { range: filter.range, columns: new Map(filter.columns.map(entry => [entry.column, entry])) };
}
interface AxisItem { index: number; offset: number; size: number; screen: number }
interface Pane { readonly x: number; readonly y: number; readonly width: number; readonly height: number; readonly frozenRow: boolean; readonly frozenColumn: boolean }
interface DrawCell { readonly row: number; readonly column: number; readonly cell: WorkbookViewportCell; readonly box: WorkbookCanvasRect; readonly style: SourceStyleMap }
const SCROLLBAR = 14;
const columnName = (index: number): string => { let name = ""; for (let n = index + 1; n; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + (n - 1) % 26) + name; return name; };
const groups = (ids: readonly number[]): { first: number; count: number }[] => { const result: { first: number; count: number }[] = []; for (const id of ids) { const last = result[result.length - 1]; if (last && last.first + last.count === id) last.count++; else result.push({ first: id, count: 1 }); } return result; };
/** Exactly two persistent canvases; no row/cell DOM, even for hidden runs,
 * merged cells, selection, comments or presence. Geometry remains Worker-owned. */
export class CanvasWorkbookSurface {
  readonly element: HTMLDivElement; readonly gridCanvas: HTMLCanvasElement; readonly interactionCanvas: HTMLCanvasElement;
  readonly scroller: LogicalWorkbookScroller; readonly ready: Promise<void>;
  private readonly grid: CanvasRenderingContext2D; private readonly overlay: CanvasRenderingContext2D;
  private readonly cleanup: (() => void)[] = [];
  private painter!: WorkbookCanvasCellPainter;
  private painterThemeCss = "";
  private previewProperties: Readonly<Record<string, string>> | undefined;
  private metrics!: WorkbookSheetAxisMetrics; private sheet!: WorkbookSheetDescriptor; private metadata: Partial<WorkbookSheet> = {};
  private rows: AxisItem[] = []; private cols: AxisItem[] = []; private frames: DecodedWorkbookViewport[] = [];
  private readonly cellCache = new Map<string, WorkbookViewportCell>();
  private richText = new Map<string, { readonly text: string; readonly runs: readonly { readonly text: string; readonly cssClass?: string }[] }>();
  private nativeRules = new Map<string, WorkbookCanvasNativeVisualRule>();
  private nativeCells = new Map<string, readonly string[]>();
  private conditional = new Map<string, SourceStyleMap>();
  private mergeBoxes = new Map<WorkbookRange, { top: number; left: number; width: number; height: number }>();
  private sheetAnnotations: readonly { anchor?: { kind?: string; sheetId?: string; ranges?: readonly WorkbookRange[] } }[] = [];
  private selection: WorkbookCanvasSelection = { from: { row: 0, column: 0 }, to: { row: 0, column: 0 } };
  private presence: readonly ActorPresence[] = []; private suggestions: readonly OpEnvelope[] = []; private references: readonly WorkbookRange[] = [];
  private width = 1; private height = 1; private dpr = 1; private disposed = false; private scheduled = 0; private generation = 0; private dropped = 0;
  private fontMetricsDirty = true;
  private readonly fontProbes = new FontProbeCache();
  private layoutFontKey = "";
  private layoutMetrics: { maximumDigitWidthPx: number; minimumRowHeightPx: number } | undefined;
  private metricsVersion = 0; private fetchedMetricsVersion = -1;
  private sheetGeneration = 0;
  private presenceFrame = 0;
  private viewportRead: AbortController | undefined;
  private pending: Promise<void> = Promise.resolve(); private resizeObserver: ResizeObserver | undefined;
  private readonly drawings: WorkbookV3DrawingLayer | undefined;
  private drawingExtent = { width: 0, height: 0 };
  constructor(readonly container: HTMLElement, readonly session: WorkbookKernelSession, readonly options: CanvasWorkbookSurfaceOptions = {}) {
    this.headerWidth = options.macPointScale ? 22 * 96 / 72 : 48;
    this.headerHeight = 24;
    const doc = container.ownerDocument;
    this.element = doc.createElement("div"); this.element.dataset.workbookV3 = ""; this.element.tabIndex = 0; this.element.setAttribute("role", "grid"); this.element.setAttribute("aria-label", "工作表");
    this.element.style.cssText = "position:relative;width:100%;height:100%;min-height:100px;overflow:hidden;outline:none;touch-action:none;background:white";
    this.gridCanvas = doc.createElement("canvas"); this.interactionCanvas = doc.createElement("canvas");
    for (const [canvas, name] of [[this.gridCanvas, "grid"], [this.interactionCanvas, "interaction"]] as const) { canvas.dataset.workbookLayer = name; canvas.style.cssText = "position:absolute;left:0;top:0;width:100%;height:100%"; if (options.macPointScale) canvas.style.imageRendering = "pixelated"; canvas.setAttribute("aria-hidden", "true"); this.element.append(canvas); }
    const grid = this.gridCanvas.getContext("2d"), overlay = this.interactionCanvas.getContext("2d"); if (!grid || !overlay) throw new Error("Workbook v3 needs standard Canvas 2D."); this.grid = grid; this.overlay = overlay;
    container.append(this.element); this.scroller = new LogicalWorkbookScroller(this.element, { headerWidth: this.headerWidth, zoom: () => this.screenScale, onScroll: () => this.invalidate(), ...(options.inertia === undefined ? {} : { inertia: options.inertia }) });
    const native = session.getStyles().workbook.nativeMetadata as unknown as { objects?: readonly unknown[]; comments?: readonly { format: string; box?: { visible?: boolean } }[] } | undefined;
    if (native?.objects?.length || native?.comments?.some(comment => comment.format === "classic" && comment.box?.visible)) this.drawings = new WorkbookV3DrawingLayer(this.element, session, options.hostLocale, issue => options.onDiagnostic?.({ ruleId: "chartId" in issue ? issue.chartId : issue.nodeId, reason: issue.code }), fonts => options.onFontDiagnostics?.(fonts), options.drawingInteraction, this.headerWidth);
    const win = doc.defaultView!;
    if (options.macPointScale) this.applyScale();
    this.resize();
    const resize = (): void => { const width = this.width, height = this.height, dpr = this.dpr; this.resize(); if (this.width !== width || this.height !== height || this.dpr !== dpr) this.invalidate(); };
    if (typeof win.ResizeObserver === "function") { this.resizeObserver = new win.ResizeObserver(resize); this.resizeObserver.observe(this.element); }
    win.addEventListener("resize", resize); this.cleanup.push(() => win.removeEventListener("resize", resize));
    this.cleanup.push(session.onChange(() => { this.metricsVersion++; this.refreshSheetCatalog(); this.suggestions = session.suggestions(); this.invalidate(); }));
    const fontsChanged = (): void => { this.fontProbes.clear(); this.fontMetricsDirty = true; this.painter?.clearTextCache(); this.drawings?.invalidateFonts(); this.invalidate(); }; doc.fonts?.addEventListener("loadingdone", fontsChanged); this.cleanup.push(() => doc.fonts?.removeEventListener("loadingdone", fontsChanged));
    this.ready = this.setSheet(options.sheetId ?? session.getStyles().workbook.sheets[0]!.sheetId);
  }
  get sheetId(): string { return this.sheet.sheetId; }
  get axisMetrics(): WorkbookSheetAxisMetrics { return this.metrics; }
  get currentSelection(): WorkbookCanvasSelection { return this.selection; }
  get viewportSize(): { readonly width: number; readonly height: number } { return { width: Math.max(0, this.width - this.headerWidth - SCROLLBAR), height: Math.max(0, this.height - this.headerHeight - SCROLLBAR) }; }
  get isDisposed(): boolean { return this.disposed; }
  axisSize(axis: "row" | "column", index: number): number | undefined { return (axis === "row" ? this.rows : this.cols).find(item => item.index === index)?.size; }
  private filters: { filter: FilterButtons; tableId?: string }[] = [];
  private hasFilterButton(filter: FilterButtons, row: number, column: number): boolean {
    const { range } = filter;
    if (range.from.row !== row || column < range.from.column || column > range.to.column) return false;
    const entry = filter.columns.get(column);
    return !entry || entry.showButton && !entry.hiddenButton;
  }
  private refreshSheetCatalog(): void {
    const workbook = this.session.getStyles().workbook;
    const sheet = workbook.sheets.find(s => s.sheetId === this.sheet.sheetId);
    if (sheet) {
      this.sheet = sheet;
      this.metadata = sheet.metadata as unknown as Partial<WorkbookSheet> ?? {};
      this.filters = [];
      if (this.metadata.autoFilter) this.filters.push({ filter: filterButtons(this.metadata.autoFilter) });
      for (const table of this.metadata.tables ?? []) if (table.header && table.autoFilter)
        this.filters.push({ filter: filterButtons(table.autoFilter), tableId: table.tableId });
      this.scroller.setRightToLeft(this.rightToLeft);
    }
    const rich = (workbook as unknown as { richTextCells?: readonly { sheetId: string; row: number; column: number; text: string; runs: readonly { text: string; cssClass?: string }[] }[] }).richTextCells ?? [];
    this.richText = rich.length ? new Map(rich.filter(cell => cell.sheetId === this.sheet.sheetId).map(cell => [`${cell.row}.${cell.column}`, cell])) : new Map();
    const native = workbook.nativeMetadata as unknown as { annotations?: readonly { anchor?: { kind?: string; sheetId?: string; ranges?: readonly WorkbookRange[] } }[] } | undefined;
    this.sheetAnnotations = (native?.annotations ?? []).filter(item => item.anchor?.sheetId === this.sheet.sheetId);
  }
  async setSheet(sheetId: string): Promise<void> {
    const sheet = this.session.getStyles().workbook.sheets.find(s => s.sheetId === sheetId); if (!sheet) throw new Error("Unknown worksheet.");
    const generation = ++this.sheetGeneration;
    this.drawings?.clearView(); this.drawingExtent = { width: 0, height: 0 };
    this.generation++; this.metricsVersion++; this.sheet = sheet; this.refreshSheetCatalog(); this.mergeBoxes.clear();
    this.options.onSheetChange?.(sheetId);
    const styles = this.session.getStyles();
    if (!this.painter && this.options.fonts?.length) {
      const sheets = [{ css: styles.themeCss }];
      for (const entry of styles.workbook.styles)
        if (entry && typeof entry === "object" && "css" in entry && typeof entry.css === "string") sheets.push({ css: entry.css });
      const requested = collectDocumentFontNames({ html: "", styles: sheets });
      if (requested.size) await loadWordWebFonts(this.element.ownerDocument, this.options.fonts, requested);
      if (this.disposed || generation !== this.sheetGeneration) return;
    }
    this.painter?.dispose(); this.painter = new WorkbookCanvasCellPainter(this.element.ownerDocument, styles.workbook, styles.themeCss, this.options.hostLocale, this.fontProbes, this.options.macPointScale); this.painterThemeCss = styles.themeCss;
    this.layoutFontKey = this.painter.layoutFontKey(this.metadata.defaultCssClass ?? "");
    this.fontMetricsDirty = true;
    await this.updateLayoutMetrics();
    const targetMetricsVersion = this.metricsVersion;
    const metrics = await this.session.querySheetAxisMetrics(sheetId); if (this.disposed || generation !== this.sheetGeneration) return; this.metrics = metrics;
    this.fetchedMetricsVersion = targetMetricsVersion;
    this.element.setAttribute("aria-rowcount", String(this.metrics.rowCount)); this.element.setAttribute("aria-colcount", String(this.metrics.columnCount));
    this.resize(); this.scroller.scrollTo(0, 0, false); this.setSelection({ from: { row: 0, column: 0 }, to: { row: 0, column: 0 } }); await this.refresh();
    if (!this.disposed && generation === this.sheetGeneration) await this.finishPaint();
  }
  selectDrawing(nodeId: string | undefined): void { this.drawings?.select(nodeId); }
  /** Clip floating controls to the same frozen pane used by the Canvas. */
  editingRect(row: number, column: number): WorkbookCanvasRect | undefined {
    const rect = this.cellRect(row, column);
    if (!rect) return;
    const pane = this.panes().find(p => p.frozenRow === (row < this.metrics.frozenRows) && p.frozenColumn === (column < this.metrics.frozenColumns));
    if (!pane || rect.x + rect.width <= pane.x || rect.y + rect.height <= pane.y) return;
    const x = Math.max(pane.x, rect.x), y = Math.max(pane.y, rect.y);
    const width = Math.min(pane.x + pane.width, rect.x + Math.max(30, rect.width)) - x;
    const height = Math.min(pane.y + pane.height, rect.y + Math.max(22, rect.height)) - y;
    return width > 0 && height > 0 ? { x, y, width, height } : undefined;
  }
  private readonly headerWidth: number;
  private readonly headerHeight: number;
  private scale = 1;
  /** Includes the physical point conversion used for pointer coordinates. */
  get screenScale(): number { return this.scale * (this.options.macPointScale ? 72 / 96 : 1); }
  get zoom(): number { return this.scale; }
  /** Keep axis geometry and scroll offsets in worksheet pixels. The canvases,
   * drawings and floating input share a single transform and physical viewport. */
  setZoom(scale: number): void {
    if (!Number.isFinite(scale) || scale < 0.25 || scale > 4) throw new RangeError("Workbook zoom must be between 25% and 400%.");
    if (this.disposed || this.scale === scale) return;
    this.scale = scale;
    this.applyScale();
    this.resize();
    this.invalidate();
  }
  private applyScale(): void {
    const scale = this.screenScale, style = this.element.style;
    style.transformOrigin = "top left";
    style.transform = scale === 1 ? "" : "scale(" + scale + ")";
    style.width = style.height = 100 / scale + "%";
    style.minHeight = 100 / scale + "px";
  }
  resize(): void {
    if (this.disposed) return;
    const rect = this.element.getBoundingClientRect();
    this.width = Math.max(1, rect.width / this.screenScale);
    this.height = Math.max(1, rect.height / this.screenScale);
    const dpr = Math.max(1, this.element.ownerDocument.defaultView!.devicePixelRatio || 1) * this.screenScale;
    if (this.dpr !== dpr) this.drawings?.invalidateFonts();
    this.dpr = dpr;
    for (const canvas of [this.gridCanvas, this.interactionCanvas]) {
      const width = Math.round(this.width * this.dpr), height = Math.round(this.height * this.dpr);
      if (canvas.width !== width || canvas.height !== height) { canvas.width = width; canvas.height = height; }
    }
    if (this.metrics) { const size = this.viewportSize; this.scroller.configure(Math.max(this.metrics.totalWidth, this.drawingExtent.width), Math.max(this.metrics.totalHeight, this.drawingExtent.height), size.width, size.height); }
  }
  invalidate(): void {
    if (this.disposed) return; this.generation++; this.viewportRead?.abort(); this.drawings?.cancel();
    if (this.scheduled) return;
    this.scheduled = this.element.ownerDocument.defaultView!.requestAnimationFrame(() => { this.scheduled = 0; this.pending = this.refresh().catch(error => { if (!this.disposed) this.options.onError?.(error); }); });
  }
  async settled(): Promise<void> {
    await this.ready; await this.finishPaint();
  }
  private async finishPaint(): Promise<void> {
    let pending: Promise<void>;
    do {
      this.scroller.flush();
      if (this.scheduled) { this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled); this.scheduled = 0; this.pending = this.refresh(); }
      pending = this.pending; await pending;
    } while (!this.disposed && (this.scheduled || pending !== this.pending));
  }
  setFormatPreview(properties: Readonly<Record<string, string>> | undefined): void { if (!properties && !this.previewProperties) return; this.previewProperties = properties; this.invalidate(); }
  readCellStyle(styleId: number): SourceStyleMap { this.ensurePainter(); return this.painter.style(styleId, this.metadata.defaultCssClass); }
  private ensurePainter(): void {
    const styles = this.session.getStyles();
    if (this.painter && styles.workbook === this.painter.shared && styles.themeCss === this.painterThemeCss) return;
    this.painter?.dispose();
    this.painter = new WorkbookCanvasCellPainter(this.element.ownerDocument, styles.workbook, styles.themeCss, this.options.hostLocale, this.fontProbes, this.options.macPointScale);
    this.painterThemeCss = styles.themeCss;
    this.cellCache.clear();
    const key = this.painter.layoutFontKey(this.metadata.defaultCssClass ?? "");
    this.fontMetricsDirty ||= key !== this.layoutFontKey;
    this.layoutFontKey = key;
  }
  resolveCellFont(family: string): readonly FontResolution[] {
    this.ensurePainter();
    return this.painter.resolveFont(family);
  }
  private async updateLayoutMetrics(): Promise<void> {
    this.fontMetricsDirty = false;
    const next = this.painter.layoutMetrics(this.metadata.defaultCssClass ?? ""), prior = this.layoutMetrics;
    if (this.options.macPointScale) {
      // Mac Excel quantizes the Normal font's digit advance to screen points.
      // Quantize the font box plus cell padding before accumulating rows.
      next.minimumRowHeightPx = Math.max(1, Math.ceil(next.minimumRowHeightPx * .75)) / .75;
      next.maximumDigitWidthPx = Math.max(1, Math.round(next.maximumDigitWidthPx * .75)) / .75;
    }
    if (prior?.maximumDigitWidthPx === next.maximumDigitWidthPx && prior.minimumRowHeightPx === next.minimumRowHeightPx)
      return;
    await this.session.setLayoutMetrics(next.maximumDigitWidthPx, next.minimumRowHeightPx, !!this.options.macPointScale);
    this.layoutMetrics = next;
    this.metricsVersion++;
  }
  private async refresh(): Promise<void> {
    this.viewportRead?.abort();
    const read = new AbortController();
    this.viewportRead = read;
    try { await this.refreshViewport(read.signal); }
    catch (error) {
      if (!read.signal.aborted) throw error;
      this.dropped++;
    } finally {
      if (this.viewportRead === read) this.viewportRead = undefined;
    }
  }
  private async refreshViewport(signal: AbortSignal): Promise<void> {
    this.ensurePainter();
    if (this.disposed || !this.metrics) return;
    if (this.fontMetricsDirty) { await this.updateLayoutMetrics(); if (this.disposed) return; }
    const request = ++this.generation, sheetId = this.sheetId, size = this.viewportSize, targetVersion = this.metricsVersion, fetchMetrics = this.fetchedMetricsVersion !== targetVersion;
    let metrics = fetchMetrics ? await this.session.querySheetAxisMetrics(sheetId) : this.metrics;
    if (this.disposed || request !== this.generation) { this.dropped++; return; }
    if (fetchMetrics) this.fetchedMetricsVersion = targetVersion;
    const drawings = this.drawings?.hasContent(sheetId) ? this.drawings : undefined;
    const clearDrawings = !drawings && this.drawings && (this.drawings.hasView || this.drawingExtent.width !== 0 || this.drawingExtent.height !== 0);
    if (clearDrawings) { this.drawings!.clearView(); this.drawingExtent = { width: 0, height: 0 }; }
    if (drawings) {
      try { this.drawingExtent = await drawings.prepareGeometry(sheetId, targetVersion); }
      catch (error) { if (this.disposed || request !== this.generation) return; throw error; }
      if (this.disposed || request !== this.generation) { this.dropped++; return; }
    }
    if (drawings || clearDrawings || metrics.totalWidth !== this.metrics.totalWidth || metrics.totalHeight !== this.metrics.totalHeight) this.scroller.configure(Math.max(metrics.totalWidth, this.drawingExtent.width), Math.max(metrics.totalHeight, this.drawingExtent.height), size.width, size.height);
    const position = this.scroller.position;
    const axis = await this.session.resolveAxisWindow(sheetId, position.top, position.left, size.width, size.height);
    if (this.disposed || request !== this.generation) { this.dropped++; return; }
    if (axis.totalWidth !== metrics.totalWidth || axis.totalHeight !== metrics.totalHeight) {
      metrics = { ...metrics, totalWidth: axis.totalWidth, totalHeight: axis.totalHeight };
      this.scroller.configure(Math.max(metrics.totalWidth, this.drawingExtent.width), Math.max(metrics.totalHeight, this.drawingExtent.height), size.width, size.height);
    }
    const data: DecodedWorkbookViewport[] = [], queries = groups(axis.rows).flatMap(row => groups(axis.cols).map(col => ({ sheetId, row: row.first, rows: row.count, column: col.first, columns: col.count })));
    for (let start = 0; start < queries.length; start += 8) {
      const frames = await Promise.all(queries.slice(start, start + 8).map(query => this.session.projectViewport(query, signal)));
      if (this.disposed || request !== this.generation) { this.dropped++; return; }
      data.push(...frames.map(frame => new DecodedWorkbookViewport(frame.frame)));
    }
    const merges = (this.metadata.merges ?? []).filter(range => axis.rows.some(row => row >= range.from.row && row <= range.to.row) && axis.cols.some(column => column >= range.from.column && column <= range.to.column));
    const coordinates = axis.rows.flatMap(row => axis.cols.map(column => ({ row, column })));
    for (const range of merges) if (!coordinates.some(at => at.row === range.from.row && at.column === range.from.column)) coordinates.push(range.from);
    const nativeRules = new Map<string, WorkbookCanvasNativeVisualRule>(), nativeCells = new Map<string, readonly string[]>();
    const nativeSource = (this.session.getStyles().workbook as unknown as { visualRules?: readonly { sheetId?: string; dialect?: string }[] }).visualRules ?? [];
    if (nativeSource.some(rule => rule.sheetId === sheetId && (rule.dialect === "legacy" || rule.dialect === "x14"))) {
      const reader = this.session as WorkbookKernelSession & { readVisualRules(sheetId: string, coordinates: readonly { row: number; column: number }[]): Promise<WorkbookCanvasVisualRulesResponse> };
      const response = await reader.readVisualRules(sheetId, coordinates, signal);
      if (this.disposed || request !== this.generation) { this.dropped++; return; }
      for (const rule of response.rules) nativeRules.set(rule.ruleId, rule);
      for (const cell of response.cells) nativeCells.set(`${cell.row}.${cell.column}`, cell.ruleIds);
      for (const issue of response.issues) this.options.onDiagnostic?.({ ruleId: issue.ruleId, reason: issue.reason, ...(issue.row === undefined ? {} : { row: issue.row }), ...(issue.column === undefined ? {} : { column: issue.column }) });
    }
    const conditional = new Map<string, SourceStyleMap>();
    if (this.metadata.conditionalRules?.length) {
      const reader = this.session as WorkbookKernelSession & { readConditionalRules(sheetId: string, coordinates: readonly { row: number; column: number }[]): Promise<WorkbookRuleReadResponse> };
      const targets = coordinates.filter(at => this.metadata.conditionalRules!.some(rule => rule.ranges.some(range => inWorkbookRange(at.row, at.column, range))));
      const response = await reader.readConditionalRules(sheetId, targets, signal);
      if (this.disposed || request !== this.generation) { this.dropped++; return; }
      for (const cell of response.cells) {
        const patch: Record<string, string> = {}, claimed = new Set<string>();
        const group = (name: string): string => name.startsWith("--office-cell-fill") || name.startsWith("--office-cell-gradient") || name === "background-color" ? "fill" : name.startsWith("--office-cell-border") || name.startsWith("border-") ? "border" : name.startsWith("--office-font") || name.startsWith("font-") || name === "color" ? "font" : name;
        for (const evaluation of cell.conditional) {
          if (evaluation.state === "miss") continue;
          const rule = this.metadata.conditionalRules.find(rule => rule.ruleId === evaluation.ruleId)!;
          if (evaluation.state === "unavailable") this.options.onDiagnostic?.({ ruleId: rule.ruleId, reason: evaluation.issue?.reason ?? "unavailable", row: cell.row, column: cell.column });
          let properties: SourceStyleMap = "cssClass" in rule && rule.cssClass ? this.painter.classStyle(rule.cssClass) : {};
          if (rule.kind === "colorScale" && evaluation.scale) {
            const scale = evaluation.scale, colors = [rule.stops[scale.fromStop]!, rule.stops[scale.toStop]!].map(stop => { const css = this.painter.classStyle(stop.cssClass); return parseStrictCssColor(this.element.ownerDocument, this.painter.color(css, "--office-scale", "#fff")); });
            const ratio = scale.ratio, channels = ["r", "g", "b"].map(key => Math.round(colors[0]![key as "r"] * (1 - ratio) + colors[1]![key as "r"] * ratio));
            properties = { "--office-cell-fill-kind": "none", "background-color": `rgba(${channels.join(",")},${colors[0]!.a * (1 - ratio) + colors[1]!.a * ratio})` };
          }
          if ("numberFormatId" in rule && rule.numberFormatId) properties = { ...properties, "--doffi-number-format-id": rule.numberFormatId };
          const groups = new Set(Object.keys(properties).map(group));
          if (evaluation.state === "match") for (const [name, value] of Object.entries(properties)) if (!claimed.has(group(name))) { patch[name] = value; if (name === "text-align") patch["--doffi-explicit-text-align"] = "true"; }
          for (const value of groups) claimed.add(value);
        }
        conditional.set(`${cell.row}.${cell.column}`, patch);
      }
    }
    const mergeBoxes = new Map<WorkbookRange, { top: number; left: number; width: number; height: number }>();
    if (merges.length) {
      const results = await Promise.all(merges.map(async range => {
        const [first, last] = await Promise.all([
          this.session.queryAxisPosition(sheetId, range.from.row, range.from.column),
          this.session.queryAxisPosition(sheetId, range.to.row, range.to.column),
        ]);
        const missingOrigin = !data.some(frame => frame.at(range.from.row, range.from.column))
          ? await this.session.projectViewport({ sheetId, row: range.from.row, column: range.from.column, rows: 1, columns: 1 })
          : undefined;
        return { range, box: { ...first, width: last.left + last.width - first.left, height: last.top + last.height - first.top }, missingOrigin };
      }));
      for (const result of results) {
        mergeBoxes.set(result.range, result.box);
        if (result.missingOrigin) data.push(new DecodedWorkbookViewport(result.missingOrigin.frame));
      }
    }
    if (this.disposed || request !== this.generation) { this.dropped++; return; }
    this.metrics = metrics; this.frames = data; this.cellCache.clear(); this.conditional = conditional; this.nativeRules = nativeRules; this.nativeCells = nativeCells; this.mergeBoxes = mergeBoxes; this.assignAxis(axis); const before = performance.now(); this.paint();
    if (drawings) await drawings.render(sheetId, metrics, axis, position, size);
    if (this.disposed || request !== this.generation) return;
    if (drawings) { this.drawingExtent = drawings.contentExtent; this.scroller.configure(Math.max(metrics.totalWidth, this.drawingExtent.width), Math.max(metrics.totalHeight, this.drawingExtent.height), size.width, size.height); }
    this.options.onFrame?.({ durationMs: performance.now() - before, cells: axis.rows.length * axis.cols.length, dropped: this.dropped });
    this.element.dispatchEvent(new CustomEvent("workbook-v3-frame"));
  }
  private assignAxis(axis: WorkbookAxisWindow): void {
    const position = this.scroller.position;
    this.rows = axis.rows.map((index, i) => ({ index, offset: axis.rowOffsets[i]!, size: axis.rowHeights[i]!, screen: this.headerHeight + axis.rowOffsets[i]! - (index < this.metrics.frozenRows ? 0 : position.top) }));
    this.cols = axis.cols.map((index, i) => ({ index, offset: axis.colOffsets[i]!, size: axis.colWidths[i]!, screen: this.headerWidth + axis.colOffsets[i]! - (index < this.metrics.frozenColumns ? 0 : position.left) }));
  }
  // Axis offsets, worksheet addresses and scroll positions always increase
  // in source order. Only map the inline axis at the paint/input boundary.
  get rightToLeft():boolean { return !!this.metadata.rightToLeft; }
  private physicalX(x:number,width=0):number { return this.rightToLeft ? this.width-x-width:x; }
  private panes(): Pane[] {
    const size = this.viewportSize, fixedW = Math.min(size.width, this.metrics.frozenWidth), fixedH = Math.min(size.height, this.metrics.frozenHeight);
    const panes = [{ x: this.headerWidth, y: this.headerHeight, width: fixedW, height: fixedH, frozenRow: true, frozenColumn: true }, { x: this.headerWidth + fixedW, y: this.headerHeight, width: size.width - fixedW, height: fixedH, frozenRow: true, frozenColumn: false }, { x: this.headerWidth, y: this.headerHeight + fixedH, width: fixedW, height: size.height - fixedH, frozenRow: false, frozenColumn: true }, { x: this.headerWidth + fixedW, y: this.headerHeight + fixedH, width: size.width - fixedW, height: size.height - fixedH, frozenRow: false, frozenColumn: false }].filter(pane => pane.width > 0 && pane.height > 0);
    if (this.rightToLeft) for(const pane of panes) pane.x=this.physicalX(pane.x,pane.width);
    return panes;
  }
  private value(row: number, column: number): WorkbookViewportCell { const key = `${row}.${column}`, cached = this.cellCache.get(key); if (cached) return cached; for (const frame of this.frames) { const value = frame.at(row, column); if (value) { this.cellCache.set(key, value); return value; } } return { type: 0, flags: 0, styleId: 0, value: null }; }
  private styleFor(row: number, column: number, styleId: number): SourceStyleMap { const base = this.painter.style(styleId, this.metadata.defaultCssClass), patch = this.conditional.get(`${row}.${column}`); const style = patch ? { ...base, ...patch } : base; const selected = this.selection; return this.previewProperties && row >= Math.min(selected.from.row, selected.to.row) && row <= Math.max(selected.from.row, selected.to.row) && column >= Math.min(selected.from.column, selected.to.column) && column <= Math.max(selected.from.column, selected.to.column) ? { ...style, ...this.previewProperties } : style; }
  private paint(): void {
    const ctx = this.grid; ctx.setTransform(this.dpr, 0, 0, this.dpr, 0, 0); ctx.clearRect(0, 0, this.width, this.height); ctx.fillStyle = "#fff"; ctx.fillRect(0, 0, this.width, this.height);
    const stored = (this.session.getStyles().workbook as unknown as { visualRules?: readonly (WorkbookCanvasVisualRule & { dialect?: string })[] }).visualRules ?? [];
    const rules = (this.options.visualRules ?? stored.filter(rule => rule.dialect !== "legacy" && rule.dialect !== "x14")).filter(rule => rule.sheetId === this.sheetId).slice().sort((a, b) => b.priority - a.priority);
    const mergeRanges = [...this.mergeBoxes.keys()];
    for (const pane of this.panes()) {
      ctx.save(); ctx.beginPath(); ctx.rect(pane.x, pane.y, pane.width, pane.height); ctx.clip(); const cells: DrawCell[] = [];
      for (const row of this.rows.filter(item => (item.index < this.metrics.frozenRows) === pane.frozenRow)) for (const col of this.cols.filter(item => (item.index < this.metrics.frozenColumns) === pane.frozenColumn)) {
        if (mergeRanges.some(range => inWorkbookRange(row.index, col.index, range))) continue;
        const cell = this.value(row.index, col.index);
        cells.push({ row: row.index, column: col.index, cell, box: { x: this.physicalX(col.screen,col.size), y: row.screen, width: col.size, height: row.size }, style: this.styleFor(row.index, col.index, cell.styleId) });
      }
      for (const [range, geometry] of this.mergeBoxes) {
        const box = this.mergedRect(geometry, pane);
        if (box.x + box.width > pane.x && box.x < pane.x + pane.width && box.y + box.height > pane.y && box.y < pane.y + pane.height) {
          const cell = this.value(range.from.row, range.from.column);
          cells.push({ row: range.from.row, column: range.from.column, cell, box, style: this.styleFor(range.from.row, range.from.column, cell.styleId) });
        }
      }
      for (const item of cells) { this.painter.fill(ctx, item.box, item.style); if (this.metadata.showGridLines !== false) { ctx.strokeStyle = WORKBOOK_GRID_PAINT.color; ctx.lineWidth = WORKBOOK_GRID_PAINT.widthPt / .75; ctx.strokeRect(item.box.x, item.box.y, item.box.width, item.box.height); } }
      this.painter.paintTextBatch(ctx, () => {
      for (const item of cells) {
        const style = item.style; let showText = true, textBox = item.box;
        if (typeof item.cell.value === "number") {
          const claimed = new Set<string>();
          for (const id of this.nativeCells.get(`${item.row}.${item.column}`) ?? []) {
            const rule = this.nativeRules.get(id); if (!rule || claimed.has(rule.kind)) continue; claimed.add(rule.kind);
            const inset = paintWorkbookNativeVisual(ctx, item.box, item.cell.value, rule, cssClass => {
              const color = this.painter.classStyle(cssClass); if (!color["--office-scale-color"]) throw new Error("Missing native visual-rule color class.");
              return this.painter.color(color, "--office-scale", "#000000");
            }, !!this.metadata.rightToLeft, Number.parseFloat(style["font-size"] ?? "11") * ((style["font-size"] ?? "11pt").endsWith("pt") ? 4 / 3 : 1));
            if (!rule.showValue) showText = false;
            if (inset) textBox = { ...item.box, x: item.box.x + (this.metadata.rightToLeft ? 0 : inset), width: Math.max(0, item.box.width - inset) };
          }
        }
        if (typeof item.cell.value === "number") {
          for (const rule of rules) {
            if (!rule.ranges.some(range => inWorkbookRange(item.row, item.column, range))) continue;
            this.painter.visual(ctx, item.box, item.cell.value, rule);
            if (rule.showValue === false) showText = false;
          }
        }
        let clip = textBox;
        if (typeof item.cell.value === "string" && (style["--office-cell-wrap"] ?? style["--office-cell-wrap-text"]) !== "true" && !Number(style["--office-cell-text-rotation"] ?? 0)) {
          const logical=this.physicalX(item.box.x,item.box.width);
          let right = logical + item.box.width;
          for (const col of this.cols) { if (col.index <= item.column || (col.index < this.metrics.frozenColumns) !== pane.frozenColumn) continue; if (this.value(item.row, col.index).value !== null || mergeRanges.some(range => inWorkbookRange(item.row, col.index, range))) break; right = col.screen + col.size; }
          const width=Math.max(item.box.width,right-logical);
          clip = { ...item.box,x:this.physicalX(logical,width),width };
        }
        if (showText) { const rich = this.richText.get(`${item.row}.${item.column}`); if (rich && item.cell.value === rich.text) this.painter.richText(ctx, textBox, rich.runs, style, clip); else this.painter.text(ctx, textBox, item.cell, style, clip); }
      }
      });
      const edges = new Map<string, { item: DrawCell; side: string; coords: [number, number, number, number]; rank: number }>();
      for (const item of cells) {
        const style = item.style;
        if (!["top", "bottom", "left", "right", "diagonal"].some(side => style[`--office-cell-border-${side}-kind`] && style[`--office-cell-border-${side}-kind`] !== "none")) continue;
        const { x, y, width, height } = item.box;
        for (const [side, coords] of [["top", [x, y, x + width, y]], ["bottom", [x, y + height, x + width, y + height]], ["left", [x, y, x, y + height]], ["right", [x + width, y, x + width, y + height]]] as const) {
          const kind = style[`--office-cell-border-${side}-kind`]; if (!kind || kind === "none") continue;
          const rank = kind === "double" ? 5 : kind === "thick" ? 4 : kind.startsWith("medium") ? 3 : kind === "thin" ? 2 : 1, key = coords.join(","), old = edges.get(key);
          if (!old || rank >= old.rank) edges.set(key, { item, side, coords: [...coords], rank });
        }
        if (style["--office-cell-border-diagonal-up"] === "true") this.painter.border(ctx, style, "diagonal", x, y + height, x + width, y);
        if (style["--office-cell-border-diagonal-down"] === "true") this.painter.border(ctx, style, "diagonal", x, y, x + width, y + height);
      }
      for (const edge of edges.values()) this.painter.border(ctx, edge.item.style, edge.side, ...edge.coords);
      ctx.restore();
    }
    ctx.fillStyle = this.options.macPointScale ? "#fafafa" : "#f3f5f7"; ctx.fillRect(this.physicalX(0,this.width-SCROLLBAR), 0, this.width - SCROLLBAR, this.headerHeight); ctx.fillRect(this.physicalX(0,this.headerWidth), 0, this.headerWidth, this.height - SCROLLBAR); ctx.fillStyle = "#57616e"; ctx.font = "12px sans-serif"; ctx.textAlign = "center"; ctx.textBaseline = "middle";
    for (const row of this.rows) if (row.index < this.metrics.frozenRows || row.screen >= this.headerHeight + this.metrics.frozenHeight) ctx.fillText(String(row.index + 1), this.physicalX(this.headerWidth / 2), row.screen + row.size / 2);
    for (const col of this.cols) if (col.index < this.metrics.frozenColumns || col.screen >= this.headerWidth + this.metrics.frozenWidth) ctx.fillText(columnName(col.index), this.physicalX(col.screen + col.size / 2), this.headerHeight / 2);
    this.paintEmptyGrid(ctx);
    if (this.options.macPointScale) {
      ctx.beginPath(); ctx.lineWidth = 1 / this.dpr; ctx.strokeStyle = "#dedede";
      for (const col of this.cols) if (col.index < this.metrics.frozenColumns || col.screen >= this.headerWidth + this.metrics.frozenWidth) {
        const x = this.physicalX(col.screen);
        ctx.moveTo(x, 0); ctx.lineTo(x, this.headerHeight);
      }
      for (const row of this.rows) if (row.index < this.metrics.frozenRows || row.screen >= this.headerHeight + this.metrics.frozenHeight) {
        ctx.moveTo(this.physicalX(0), row.screen); ctx.lineTo(this.physicalX(this.headerWidth), row.screen);
      }
      ctx.stroke();
    }
    ctx.strokeStyle = "#9aa4b0"; ctx.lineWidth = 1.5; ctx.beginPath(); ctx.moveTo(this.physicalX(this.headerWidth + this.metrics.frozenWidth), this.headerHeight); ctx.lineTo(this.physicalX(this.headerWidth + this.metrics.frozenWidth), this.height - SCROLLBAR); ctx.moveTo(this.physicalX(this.headerWidth), this.headerHeight + this.metrics.frozenHeight); ctx.lineTo(this.physicalX(this.width - SCROLLBAR), this.headerHeight + this.metrics.frozenHeight); ctx.stroke(); this.paintOverlay();
  }
  /** Extend the visible grid beyond a bounded sheet without allocating
   * cells, changing its print area or exposing invalid selection targets. */
  private paintEmptyGrid(ctx: CanvasRenderingContext2D): void {
    const m = this.metrics, pos = this.scroller.position;
    const right = this.width - SCROLLBAR, bottom = this.height - SCROLLBAR;
    const endX = this.headerWidth + Math.max(m.frozenWidth, m.totalWidth - pos.left);
    const endY = this.headerHeight + Math.max(m.frozenHeight, m.totalHeight - pos.top);
    if (endX >= right && endY >= bottom) return;
    ctx.save();
    ctx.beginPath(); ctx.rect(this.physicalX(0,right), 0, right, bottom); ctx.clip();
    ctx.beginPath(); ctx.lineWidth = WORKBOOK_GRID_PAINT.widthPt / .75; ctx.strokeStyle = WORKBOOK_GRID_PAINT.color;
    const vertical = (x: number, y: number) => { ctx.moveTo(this.physicalX(x), y); ctx.lineTo(this.physicalX(x), bottom); };
    const horizontal = (y: number, x: number) => { ctx.moveTo(this.physicalX(x), y); ctx.lineTo(this.physicalX(right), y); };
    if (endY < bottom) for (const column of this.cols) {
      if (column.index < m.frozenColumns || column.screen >= this.headerWidth + m.frozenWidth) vertical(column.screen, endY);
    }
    if (endX < right) for (const row of this.rows) {
      if (row.index < m.frozenRows || row.screen >= this.headerHeight + m.frozenHeight) horizontal(row.screen, endX);
    }
    const width = Math.max(1, m.defaultColumnWidth), height = Math.max(1, m.defaultRowHeight);
    for (let x = endX, c = m.columnCount; x < right && c < 16384; x += width, c++) {
      vertical(x, this.headerHeight);
      if (width >= 12) ctx.fillText(columnName(c), this.physicalX(x + width / 2), this.headerHeight / 2);
    }
    for (let y = endY, r = m.rowCount; y < bottom && r < 1048576; y += height, r++) {
      horizontal(y, this.headerWidth);
      if (height >= 12) ctx.fillText(String(r + 1), this.physicalX(this.headerWidth / 2), y + height / 2);
    }
    if (this.metadata.showGridLines !== false) ctx.stroke();
    ctx.restore();
  }
  setSelection(selection: WorkbookCanvasSelection): void { this.selection = { from: { ...selection.from }, to: { ...selection.to } }; this.paintOverlay(); }
  setPresence(presence: readonly ActorPresence[]): void {
    this.presence = presence; this.paintOverlay();
    if (!this.presenceFrame && presence.some(peer => peer.status === "typing" || peer.status === "thinking")) {
      const pulse = (): void => { this.presenceFrame = 0; if (this.disposed) return; this.paintOverlay(); if (this.presence.some(peer => peer.status === "typing" || peer.status === "thinking")) this.presenceFrame = this.element.ownerDocument.defaultView!.requestAnimationFrame(pulse); };
      this.presenceFrame = this.element.ownerDocument.defaultView!.requestAnimationFrame(pulse);
    }
  }
  setSuggestions(ops: readonly OpEnvelope[]): void { this.suggestions = ops; this.paintOverlay(); }
  setFormulaReferences(ranges: readonly WorkbookRange[]): void { this.references = ranges; this.paintOverlay(); }
  private mergedRect(box: { top: number; left: number; width: number; height: number }, pane: Pick<Pane, "frozenRow" | "frozenColumn">): WorkbookCanvasRect {
    const position = this.scroller.position;
    return { x: this.physicalX(this.headerWidth + box.left - (pane.frozenColumn ? 0 : position.left), box.width),
      y: this.headerHeight + box.top - (pane.frozenRow ? 0 : position.top), width: box.width, height: box.height };
  }
  private paintOverlay(): void {
    if (this.disposed || !this.metrics) return; const ctx = this.overlay; ctx.setTransform(this.dpr, 0, 0, this.dpr, 0, 0); ctx.clearRect(0, 0, this.width, this.height);
    const mark = (selection: WorkbookCanvasSelection, color: string, fill = false): void => {
      const fromRow = Math.min(selection.from.row, selection.to.row), toRow = Math.max(selection.from.row, selection.to.row), fromCol = Math.min(selection.from.column, selection.to.column), toCol = Math.max(selection.from.column, selection.to.column);
      for (const pane of this.panes()) {
        const rows = this.rows.filter(row => row.index >= fromRow && row.index <= toRow && (row.index < this.metrics.frozenRows) === pane.frozenRow), cols = this.cols.filter(col => col.index >= fromCol && col.index <= toCol && (col.index < this.metrics.frozenColumns) === pane.frozenColumn);
        if (!rows.length || !cols.length) continue; const box = { x: cols[0]!.screen, y: rows[0]!.screen, width: cols[cols.length - 1]!.screen + cols[cols.length - 1]!.size - cols[0]!.screen, height: rows[rows.length - 1]!.screen + rows[rows.length - 1]!.size - rows[0]!.screen };
        box.x=this.physicalX(box.x,box.width);
        ctx.save(); ctx.beginPath(); ctx.rect(pane.x, pane.y, pane.width, pane.height); ctx.clip(); if (fill) { ctx.fillStyle = color; ctx.globalAlpha = .12; ctx.fillRect(box.x, box.y, box.width, box.height); ctx.globalAlpha = 1; } ctx.strokeStyle = color; ctx.lineWidth = 2; ctx.strokeRect(box.x + 1, box.y + 1, box.width - 2, box.height - 2); ctx.restore();
      }
    };
    const { from, to } = this.selection;
    const single = from.row === to.row && from.column === to.column;
    const activeMerge = single && [...this.mergeBoxes].find(([range]) => inWorkbookRange(from.row, from.column, range));
    if (activeMerge) {
      // Clip one continuous perimeter at each pane, just like the cell fill.
      // A stroke around each pane fragment would put seams through the title.
      for (const pane of this.panes()) {
        const box = this.mergedRect(activeMerge[1], pane);
        ctx.save(); ctx.beginPath(); ctx.rect(pane.x, pane.y, pane.width, pane.height); ctx.clip();
        ctx.strokeStyle = "#19764b"; ctx.lineWidth = 2;
        ctx.strokeRect(box.x + 1, box.y + 1, box.width - 2, box.height - 2);
        ctx.restore();
      }
    } else mark(this.selection, "#19764b", !single);
    const handle = this.selectionHandle();
    if (handle) { ctx.fillStyle = "#19764b"; ctx.fillRect(handle.x + (this.rightToLeft ? 0:handle.width) - 4, handle.y + handle.height - 4, 7, 7); }
    for (const range of this.references) mark(range, "#4880df");
    for (const presence of this.presence) if (presence.anchor?.kind === "cell-coord" && presence.anchor.sheetId === this.sheetId) { const coordinate = { row: presence.anchor.row, column: presence.anchor.col }; ctx.globalAlpha = presence.status === "typing" || presence.status === "thinking" ? .55 + .45 * Math.abs(Math.sin(performance.now() / 400)) : 1; mark({ from: coordinate, to: coordinate }, presence.actorKind === "agent" ? "#9e65dc" : "#3987d9"); ctx.globalAlpha = 1; }
    for (const op of this.suggestions) if (op.payload.kind === "map-set" && op.payload.key === "cell") { const value = op.payload.value as unknown as { sheetId: string; row: number; column: number }; if (value.sheetId === this.sheetId) mark({ from: value, to: value }, "#b67b13", true); }
    for (const { filter } of this.filters) {
      const { range } = filter;
      const row = this.rows.find(row => row.index === range.from.row);
      if (!row || row.index >= this.metrics.frozenRows && row.screen < this.headerHeight + this.metrics.frozenHeight) continue;
      for (const col of this.cols) {
        if (col.index >= this.metrics.frozenColumns && col.screen < this.headerWidth + this.metrics.frozenWidth) continue;
        if (!this.hasFilterButton(filter, row.index, col.index)) continue;
        const box = this.cellRect(range.from.row, col.index);
        if (!box || box.width < 12 || box.height < 10) continue;
        const size = Math.min(18, box.height, box.width), x = box.x + (this.rightToLeft ? 0 : box.width - size), y = box.y + box.height - size;
        ctx.fillStyle = "#f6f6f6"; ctx.fillRect(x, y, size, size);
        ctx.strokeStyle = "#969696"; ctx.lineWidth = 1; ctx.strokeRect(x + .5, y + .5, size - 1, size - 1);
        const active = filter.columns.get(col.index)?.criterion;
        ctx.fillStyle = active ? "#107c41" : "#787878";
        ctx.beginPath(); ctx.moveTo(x + size * .23, y + size * .35); ctx.lineTo(x + size * .77, y + size * .35);
        ctx.lineTo(x + size / 2, y + size * .71); ctx.fill();
        if (active) ctx.fillRect(x + size / 2 - 1, y + size * .55, 2, size * .28);
      }
    }
    for (const item of this.sheetAnnotations) for (const range of item.anchor?.ranges ?? []) { const box = this.cellRect(range.from.row, range.from.column); if (box) { ctx.fillStyle = "#d04a41"; ctx.beginPath(); const edge=box.x+(this.rightToLeft?0:box.width); ctx.moveTo(edge+(this.rightToLeft?7:-7),box.y); ctx.lineTo(edge,box.y); ctx.lineTo(edge,box.y+7); ctx.fill(); } }

  }
  private selectionHandle(): WorkbookCanvasRect | undefined {
    const { from, to } = this.selection;
    return this.positionedCell(Math.max(from.row, to.row), Math.max(from.column, to.column), true);
  }
  cellRect(row: number, column: number): WorkbookCanvasRect | undefined {
    return this.positionedCell(row, column, false);
  }
  private positionedCell(row: number, column: number, handle: boolean): WorkbookCanvasRect | undefined {
    const merge = [...this.mergeBoxes].find(([range]) => inWorkbookRange(row, column, range));
    if (merge) {
      const [range, box] = merge;
      // The anchor can remain frozen while the opposite corner scrolls.
      const corner = handle ? range.to : range.from;
      const frozenColumn = corner.column < this.metrics.frozenColumns, frozenRow = corner.row < this.metrics.frozenRows;
      const rect = this.mergedRect(box, { frozenColumn, frozenRow });
      if (handle && (!frozenColumn && this.physicalX(rect.x, rect.width) + rect.width <= this.headerWidth + this.metrics.frozenWidth ||
          !frozenRow && rect.y + rect.height <= this.headerHeight + this.metrics.frozenHeight)) return;
      return rect;
    }
    const rr = this.rows.find(item => item.index === row), cc = this.cols.find(item => item.index === column); return rr && cc ? { x: this.physicalX(cc.screen,cc.size), y: rr.screen, width: cc.size, height: rr.size } : undefined;
  }
  hitTest(x: number, y: number): WorkbookCanvasHit | undefined {
    x=this.physicalX(x);
    if (this.disposed || !this.metrics || x < 0 || y < 0 || x >= this.width - SCROLLBAR || y >= this.height - SCROLLBAR) return undefined;
    if (x < this.headerWidth && y < this.headerHeight) return { row: 0, column: 0, region: "corner" };
    const find = (items: AxisItem[], point: number, frozen: number, origin: number, size: number): AxisItem | undefined => items.find(item => item.screen <= point && item.screen + item.size > point && (point < origin + size ? item.index < frozen : item.index >= frozen));
    const row = find(this.rows, y, this.metrics.frozenRows, this.headerHeight, this.metrics.frozenHeight), col = find(this.cols, x, this.metrics.frozenColumns, this.headerWidth, this.metrics.frozenWidth);
    if (x < this.headerWidth && row) return { row: row.index, column: 0, region: "rowHeader", ...(Math.abs(y - row.screen - row.size) < 4 ? { resize: "row" as const } : {}) };
    if (y < this.headerHeight && col) return { row: 0, column: col.index, region: "colHeader", ...(Math.abs(x - col.screen - col.size) < 4 ? { resize: "column" as const } : {}) };
    if (!row || !col) return undefined;
    const handle = this.selectionHandle();
    if (handle && Math.abs(x - this.physicalX(handle.x,handle.width) - handle.width) <= 5 && Math.abs(y - handle.y - handle.height) <= 5) return { row: row.index, column: col.index, region: "fillHandle" };
    const button = Math.min(18, col.size, row.size);
    if (col.size >= 12 && row.size >= 10 && x >= col.screen + col.size - button && y >= row.screen + row.size - button) {
      const target = this.filters.find(({ filter }) => this.hasFilterButton(filter, row.index, col.index));
      if (target) return { row: row.index, column: col.index, region: "filterButton", ...(target.tableId ? { tableId: target.tableId } : {}) };
    }
    const merge = [...this.mergeBoxes.keys()].find(range => inWorkbookRange(row.index, col.index, range)); return { row: merge?.from.row ?? row.index, column: merge?.from.column ?? col.index, region: "cell" };
  }
  async hitTestAsync(x: number, y: number): Promise<WorkbookCanvasHit | undefined> { await this.settled(); return this.hitTest(x, y); }
  async scrollToCell(row: number, column: number, align: "start" | "nearest" = "nearest"): Promise<void> {
    const box = await this.session.queryAxisPosition(this.sheetId, row, column), position = this.scroller.position, size = this.viewportSize;
    let left = position.left, top = position.top;
    if (column >= this.metrics.frozenColumns) { if (align === "start" || box.left < left + this.metrics.frozenWidth) left = box.left - this.metrics.frozenWidth; else if (box.left + box.width > left + size.width) left = box.left + box.width - size.width; }
    if (row >= this.metrics.frozenRows) { if (align === "start" || box.top < top + this.metrics.frozenHeight) top = box.top - this.metrics.frozenHeight; else if (box.top + box.height > top + size.height) top = box.top + box.height - size.height; }
    this.scroller.scrollTo(left, top); await this.refresh();
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.viewportRead?.abort(); this.drawings?.dispose(); this.generation++; if (this.scheduled) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled); this.scheduled = 0; if (this.presenceFrame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.presenceFrame); this.presenceFrame = 0; this.resizeObserver?.disconnect(); this.cleanup.splice(0).forEach(fn => fn()); this.scroller.dispose(); this.painter?.dispose(); this.fontProbes.clear(); this.frames = []; this.richText.clear(); this.sheetAnnotations = []; this.nativeRules.clear(); this.nativeCells.clear(); this.cellCache.clear(); this.rows = []; this.cols = []; this.mergeBoxes.clear(); this.gridCanvas.width = this.gridCanvas.height = this.interactionCanvas.width = this.interactionCanvas.height = 0; this.element.replaceChildren(); this.element.remove(); }
}
export function mountCanvasWorkbookSurface(container: HTMLElement, session: WorkbookKernelSession, options?: CanvasWorkbookSurfaceOptions): CanvasWorkbookSurface { return new CanvasWorkbookSurface(container, session, options); }
