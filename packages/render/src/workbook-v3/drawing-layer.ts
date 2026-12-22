import { WorkbookDrawingControls, type WorkbookDrawingInteraction } from "./drawing-controls.js";
import { createWorkbookNumberFormatter, DocumentError } from "@doffi/core";
import { projectWorkbookV3Preview } from "@doffi/core/internal";
import type { WorkbookAxisPosition, WorkbookAxisWindow, WorkbookDrawingAnchor, WorkbookKernelSession, WorkbookSheetAxisMetrics } from "@doffi/core";
import type { LegacyWorkbookSnapshot } from "@doffi/core/internal";
import { WorkbookContentSources } from "../workbook/content-source.js";
import { workbookDrawingRect } from "../workbook/drawing.js";
import type { WorkbookDrawingDimensions } from "../workbook/drawing.js";
import { layoutWorkbookDrawings, WorkbookDrawingLayoutCache } from "../workbook/drawing-layout.js";
import type { WorkbookDrawingDiagnostic, WorkbookDrawingLayout } from "../workbook/drawing-layout.js";
import type { WorkbookViewportLayout, WorkbookPane } from "../workbook/viewport.js";
import type { WorkbookWindowFrame } from "../workbook/window-loader.js";
import { FontProbeCache } from "../font-probe-cache.js";
import { WorkbookV3DrawingAssets } from "./drawing-assets.js";
import type { FontResolution } from "../contracts.js";

/** A bounded object projection above the Canvas grid. It never creates cell
 * DOM, imports Office bytes or owns an alternate editable document model. */
export class WorkbookV3DrawingLayer {
  readonly element: HTMLDivElement;
  private readonly source: HTMLDivElement;
  private readonly view: HTMLDivElement;
  private readonly style: HTMLStyleElement;
  private readonly probes = new FontProbeCache();
  private readonly assets = new WorkbookV3DrawingAssets();
  private sources: WorkbookContentSources | undefined;
  private snapshot: LegacyWorkbookSnapshot | undefined;
  private dimensions: WorkbookDrawingDimensions | undefined;
  private active: WorkbookDrawingLayout | undefined;
  private controller: AbortController | undefined;
  private queue: Promise<void> = Promise.resolve();
  private geometryKey: { sheetId: string; version: number; revision: number } | undefined;
  private readonly cache = new WorkbookDrawingLayoutCache();
  private snapshotShared: ReturnType<WorkbookKernelSession["getStyles"]>["workbook"] | undefined;
  private contentShared: ReturnType<WorkbookKernelSession["getStyles"]>["workbook"] | undefined;
  private readonly contentSheets = new Set<string>();
  private sourceHtml: string | undefined;
  private themeCss: string | undefined;
  private themeClass: string | undefined;
  private formatter: ReturnType<typeof createWorkbookNumberFormatter> | undefined;
  private geometryGeneration = 0;
  private extent = { width: 0, height: 0 };
  private disposed = false;
  private readonly controls: WorkbookDrawingControls | undefined;
  select(nodeId: string | undefined): void { this.controls?.select(nodeId); }
  constructor(container: HTMLElement, private readonly session: WorkbookKernelSession, private readonly hostLocale?: string, private readonly diagnostic?: (issue: WorkbookDrawingDiagnostic) => void, private readonly fontDiagnostics?: (fonts: readonly FontResolution[]) => void, interaction?: WorkbookDrawingInteraction, private readonly headerWidth = 48) {
    const document = container.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.workbookV3Drawings = "";
    this.element.style.cssText = "position:absolute;left:" + headerWidth + "px;top:24px;overflow:hidden;pointer-events:none";
    const root = this.element.attachShadow({ mode: "open" }), measurement = document.createElement("div");
    measurement.style.cssText = "position:absolute;left:0;top:0;width:0;height:0;overflow:hidden;visibility:hidden;pointer-events:none;contain:layout";
    const measureRoot = measurement.attachShadow({ mode: "open" });
    this.style = document.createElement("style"); this.style.dataset.officeSourceStyles = ""; this.source = document.createElement("div"); this.view = document.createElement("div");
    if (interaction) this.controls = new WorkbookDrawingControls(this.view, interaction);
    // An unstyled chart must not pick up the surrounding toolbar font size.
    // Keep this UA-like default outside the serialized source stylesheet.
    const defaults = document.createElement("style");
    defaults.textContent = ':where([data-office-kind="chart"]){font-size:10pt;line-height:normal}';
    measureRoot.append(defaults, this.style, this.source); root.append(measurement, this.view); container.append(this.element);
  }
  cancel(): void { this.geometryGeneration++; this.controller?.abort(); }
  hasContent(sheetId: string): boolean {
    const shared = this.session.getStyles().workbook;
    if (shared !== this.contentShared) {
      this.contentSheets.clear(); this.contentShared = shared;
      const native = shared.nativeMetadata as unknown as Partial<LegacyWorkbookSnapshot["metadata"]["workbook"]> & { annotations?: LegacyWorkbookSnapshot["annotations"] } | undefined;
      for (const object of native?.objects ?? []) this.contentSheets.add(object.sheetId);
      for (const sheet of shared.sheets) if (sheet.drawingCopies?.length) this.contentSheets.add(sheet.sheetId);
      const notes = new Set((native?.comments ?? []).filter(comment => comment.format === "classic" && comment.box?.visible).map(comment => comment.annotationId));
      const annotations = notes.size && shared.axisEdits?.length ? projectWorkbookV3Preview(shared, this.session.getManifest().documentId, this.session.previewRevision, this.session.getStyles().themeCss).annotations : native?.annotations ?? [];
      for (const annotation of annotations) if (notes.has(annotation.annotationId) && annotation.status !== "needs_reanchor" && annotation.anchor.kind === "cells") this.contentSheets.add(annotation.anchor.sheetId);
    }
    return this.contentSheets.has(sheetId);
  }
  clearView(): void { this.cancel(); this.controls?.clear(); this.cache.clear(); this.active?.dispose(); this.active = undefined; this.view.replaceChildren(); this.extent = { width: 0, height: 0 }; this.geometryKey = undefined; }
  invalidateFonts(): void { this.cache.clear(); this.probes.clear(); }
  get hasView(): boolean { return this.view.hasChildNodes(); }
  get contentExtent(): { width: number; height: number } { return this.extent; }
  async prepareGeometry(sheetId: string, version: number): Promise<{ width: number; height: number }> {
    const generation = ++this.geometryGeneration;
    const revision = this.session.previewRevision;
    if (this.geometryKey?.sheetId === sheetId && this.geometryKey.version === version && this.geometryKey.revision === revision) return this.extent;
    const styles = this.session.getStyles();
    const snapshot = this.snapshot && this.snapshotShared === styles.workbook && this.themeCss === styles.themeCss
      ? { ...this.snapshot, manifest: { ...this.snapshot.manifest, revision } }
      : projectWorkbookV3Preview(styles.workbook, this.session.getManifest().documentId, revision, styles.themeCss);
    const objects = (snapshot.metadata.workbook.objects ?? []).filter(object => object.sheetId === sheetId);
    const ids = new Set(snapshot.annotations.filter(annotation => annotation.status !== "needs_reanchor" && annotation.anchor.kind === "cells" && annotation.anchor.sheetId === sheetId).map(annotation => annotation.annotationId));
    const anchors: WorkbookDrawingAnchor[] = [...objects.map(object => object.anchor), ...(snapshot.metadata.workbook.comments ?? []).flatMap(comment => ids.has(comment.annotationId) && comment.format === "classic" && comment.box?.visible ? [comment.box.anchor] : [])];
    if (anchors.length > 5000) throw new DocumentError("ResourceLimitExceeded", "Worksheet objects exceed their source budget.");
    const coordinates = new Map<string, { row: number; column: number }>();
    for (const anchor of anchors) if (anchor.kind !== "absolute") {
      for (const point of anchor.kind === "two-cell" ? [anchor.from, anchor.to] : [anchor.from]) coordinates.set(`${point.row}.${point.column}`, { row: point.row, column: point.column });
    }
    const markers = [...coordinates.values()], rows = new Map<number, number>(), columns = new Map<number, number>();
    const positions: WorkbookAxisPosition[] = [];
    for (let index = 0; index < markers.length; index += 10000) positions.push(...await this.session.queryDrawingPositions(sheetId, markers.slice(index, index + 10000)));
    if (this.disposed || generation !== this.geometryGeneration || revision !== this.session.previewRevision) throw new DocumentError("OperationCancelled", "Drawing geometry became stale.");
    for (let index = 0; index < markers.length; index++) { rows.set(markers[index]!.row, positions[index]!.top * .75); columns.set(markers[index]!.column, positions[index]!.left * .75); }
    const position = (values: ReadonlyMap<number, number>, index: number): number => { const value = values.get(index); if (value === undefined) throw new DocumentError("InvalidOperation", "A drawing marker has no current axis projection."); return value; };
    const dimensions: WorkbookDrawingDimensions = { rows: { position: index => position(rows, index) }, columns: { position: index => position(columns, index) } };
    let width = 0, height = 0;
    for (const anchor of anchors) { const rect = workbookDrawingRect(anchor, dimensions); width = Math.max(width, (rect.x + rect.width) / .75); height = Math.max(height, (rect.y + rect.height) / .75); }
    const prior = this.snapshotShared?.catalogStamp, next = styles.workbook.catalogStamp;
    const before = (prior?.parts?.structure ?? prior)?.opId, after = (next?.parts?.structure ?? next)?.opId;
    const sourceChanged = !this.sources || this.sourceHtml !== styles.workbook.auxiliaryContent ||
      before?.actor !== after?.actor || before?.seq !== after?.seq || this.themeClass !== snapshot.metadata.workbook.themeCssClass;
    if (sourceChanged) { this.sources?.dispose(); this.sources = new WorkbookContentSources(this.element.ownerDocument, snapshot); this.sourceHtml = styles.workbook.auxiliaryContent; this.themeClass = snapshot.metadata.workbook.themeCssClass; this.cache.clear(); }
    else this.sources!.setRevision(revision);
    if (this.themeCss !== styles.themeCss) { this.style.textContent = styles.themeCss; this.themeCss = styles.themeCss; this.cache.clear(); }
    if (this.snapshotShared?.nativeMetadata !== styles.workbook.nativeMetadata) this.cache.clear();
    if (this.snapshot?.manifest.revision !== revision || this.snapshotShared !== styles.workbook) this.cache.clearCharts();
    if (!this.formatter || this.snapshotShared !== styles.workbook) {
      this.formatter?.dispose(); this.formatter = createWorkbookNumberFormatter({ dateSystem: snapshot.metadata.workbook.dateSystem, ...(this.hostLocale ? { hostLocale: this.hostLocale } : {}), ...(snapshot.metadata.locale ? { documentLocale: snapshot.metadata.locale } : {}) });
    }
    this.snapshotShared = styles.workbook; this.snapshot = snapshot; this.dimensions = dimensions; this.extent = { width, height }; this.geometryKey = { sheetId, version, revision };
    return this.extent;
  }
  render(sheetId: string, metrics: WorkbookSheetAxisMetrics, axis: WorkbookAxisWindow, position: { left: number; top: number }, size: { width: number; height: number }): Promise<void> {
    this.cancel(); const controller = new AbortController(); this.controller = controller;
    const snapshot = this.snapshot, sources = this.sources, dimensions = this.dimensions;
    if (!snapshot || !sources || !dimensions || this.disposed) return Promise.resolve();
    const pending = this.queue.catch(() => {}).then(async () => {
      if (this.disposed || controller.signal.aborted) return;
      this.element.style.left = snapshot.metadata.workbook.sheets.find(s=>s.sheetId===sheetId)?.rightToLeft ? "14px" : this.headerWidth + "px";
      this.element.style.width = size.width + "px"; this.element.style.height = size.height + "px";
      const fixedWidth = Math.min(size.width, metrics.frozenWidth), fixedHeight = Math.min(size.height, metrics.frozenHeight), panes: WorkbookPane[] = [];
      const pane = (kind: WorkbookPane["kind"], left: number, top: number, width: number, height: number, frozenRow: boolean, frozenColumn: boolean): void => {
        if (width <= 0 || height <= 0) return;
        panes.push({ kind, inlineStartPt: left * .75, blockStartPt: top * .75, widthPt: width * .75, heightPt: height * .75, sourceLeftPt: (frozenColumn ? 0 : position.left + left) * .75, sourceTopPt: (frozenRow ? 0 : position.top + top) * .75,
          rows: axis.rows.flatMap((index, at) => (index < metrics.frozenRows) === frozenRow ? [{ index, startPt: axis.rowOffsets[at]! * .75, sizePt: axis.rowHeights[at]! * .75 }] : []),
          columns: axis.cols.flatMap((index, at) => (index < metrics.frozenColumns) === frozenColumn ? [{ index, startPt: axis.colOffsets[at]! * .75, sizePt: axis.colWidths[at]! * .75 }] : []),
        });
      };
      pane("corner", 0, 0, fixedWidth, fixedHeight, true, true); pane("frozenRows", fixedWidth, 0, size.width - fixedWidth, fixedHeight, true, false);
      pane("frozenColumns", 0, fixedHeight, fixedWidth, size.height - fixedHeight, false, true); pane("body", fixedWidth, fixedHeight, size.width - fixedWidth, size.height - fixedHeight, false, false);
      const layout: WorkbookViewportLayout = { widthPt: size.width * .75, heightPt: size.height * .75, panes, scrollLeftPt: position.left * .75, scrollTopPt: position.top * .75, maxScrollLeftPt: metrics.totalWidth * .75, maxScrollTopPt: metrics.totalHeight * .75, cellCount: 0 };
      const frame: WorkbookWindowFrame = { sheetId, documentId: snapshot.manifest.documentId, revision: snapshot.manifest.revision, layout, projections: [], sourceCoordinates: [], storedCellCount: 0, completeRows: [], skewColumns: [], getCell: () => undefined };
      const assetSource = { snapshot, readAsset: async (request: { documentId: string; revision: number; path: string; maxBytes: number }) => ({ documentId: request.documentId, revision: request.revision, path: request.path, bytes: await this.session.readPreviewAsset(request.path, request.maxBytes, controller.signal) }) };
      const chartSource = { snapshot, read: (request: Parameters<WorkbookKernelSession["readChartData"]>[0]) => this.session.readChartData(request, controller.signal) };
      const formatter = this.formatter!;
      let candidate: WorkbookDrawingLayout | undefined;
      try {
        candidate = await layoutWorkbookDrawings({ source: this.source, view: this.source, fontProbes: this.probes }, snapshot, frame, dimensions, sources, assetSource, chartSource, formatter, controller.signal, {}, false, paths => this.assets.prepare(assetSource, paths, controller.signal), this.cache);
        if (this.disposed || controller.signal.aborted || this.snapshot !== snapshot) { candidate.dispose(); return; }
        candidate.element.style.pointerEvents = "none";
        for (const fragment of candidate.element.querySelectorAll<HTMLElement>('[style*="pointer-events"]')) fragment.style.pointerEvents = "none";
        this.controls?.attach(candidate.element, snapshot.metadata.workbook, sheetId);
        const previous = this.active; this.view.replaceChildren(candidate.element); this.active = candidate; previous?.dispose();
        this.extent = { width: candidate.extent.widthPt / .75, height: candidate.extent.heightPt / .75 };
        for (const issue of candidate.diagnostics) this.diagnostic?.(issue);
        this.fontDiagnostics?.(candidate.fonts);
        this.element.dispatchEvent(new CustomEvent("workbook-v3-drawings", { bubbles: true, detail: { objects: candidate.objects.length, notes: candidate.notes.length } }));
      } catch (error) {
        candidate?.dispose(); if (!this.disposed && !controller.signal.aborted) { this.active?.dispose(); this.active = undefined; this.view.replaceChildren(); throw error; }
      }
    });
    this.queue = pending; return pending;
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.cancel(); this.controls?.clear(); this.active?.dispose(); this.sources?.dispose(); this.assets.dispose(); this.cache.clear(); this.formatter?.dispose(); this.probes.clear(); this.element.remove(); this.source.replaceChildren(); this.view.replaceChildren(); }
}
