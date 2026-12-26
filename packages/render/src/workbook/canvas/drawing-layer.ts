import { WorkbookDrawingControls, type WorkbookDrawingInteraction } from "./drawing-controls.js";
import { createWorkbookNumberFormatter, DocumentError } from "@doffi/core";
import { projectWorkbookDisplayMetadata, workbookDisplayAppearance, type WorkbookDisplayMetadata } from "@doffi/core/internal";
import type { WorkbookAxisPosition, WorkbookAxisWindow, WorkbookDrawingAnchor, WorkbookKernelSession, WorkbookSharedData, WorkbookSheetAxisMetrics } from "@doffi/core";
import { WorkbookContentSources } from "../content-source.js";
import { workbookDrawingRect } from "../drawing.js";
import type { WorkbookDrawingDimensions } from "../drawing.js";
import { layoutWorkbookDrawings, WorkbookDrawingLayoutCache } from "../drawing-layout.js";
import type { WorkbookDrawingDiagnostic, WorkbookDrawingLayout } from "../drawing-layout.js";
import type { WorkbookViewportLayout, WorkbookPane } from "../viewport.js";
import type { WorkbookWindowFrame } from "../window-loader.js";
import { FontProbeCache } from "../../font-probe-cache.js";
import { WorkbookDrawingAssets } from "./drawing-assets.js";
import type { FontResolution } from "../../contracts.js";

type CatalogStamp = WorkbookSharedData["catalogStamp"];

// A Worker flush can send a fresh copy of the same catalog. Structure and
// appearance can advance independently when remote edits arrive out of order.
function sameCatalogPart(before: CatalogStamp, after: CatalogStamp, part: "structure" | "appearance"): boolean {
  if (before === after) return true;
  const a = (before?.parts ? before.parts[part] : before)?.opId;
  const b = (after?.parts ? after.parts[part] : after)?.opId;
  return a?.actor === b?.actor && a?.seq === b?.seq;
}

/** A bounded object projection above the Canvas grid. It never creates cell
 * DOM, imports Office bytes or owns an alternate editable document model. */
export class WorkbookDrawingLayer {
  readonly element: HTMLDivElement;
  private readonly source: HTMLDivElement;
  private readonly view: HTMLDivElement;
  private readonly style: HTMLStyleElement;
  private readonly probes = new FontProbeCache();
  private readonly assets = new WorkbookDrawingAssets();
  private sources: WorkbookContentSources | undefined;
  private snapshot: WorkbookDisplayMetadata | undefined;
  private dimensions: WorkbookDrawingDimensions | undefined;
  private active: WorkbookDrawingLayout | undefined;
  private controller: AbortController | undefined;
  private queue: Promise<void> = Promise.resolve();
  private geometryKey: { sheetId: string; version: number; revision: number } | undefined;
  private readonly cache = new WorkbookDrawingLayoutCache();
  private projection: { stamp: CatalogStamp; display: WorkbookDisplayMetadata } | undefined;
  private contentIndex: { stamp: CatalogStamp; sheets: Set<string> } | undefined;
  private formatter: ReturnType<typeof createWorkbookNumberFormatter> | undefined;
  private geometryGeneration = 0;
  private extent = { width: 0, height: 0 };
  private disposed = false;
  private readonly controls: WorkbookDrawingControls | undefined;
  select(nodeId: string | undefined): void { this.controls?.select(nodeId); }
  constructor(container: HTMLElement, private readonly session: WorkbookKernelSession, private readonly hostLocale?: string, private readonly diagnostic?: (issue: WorkbookDrawingDiagnostic) => void, private readonly fontDiagnostics?: (fonts: readonly FontResolution[]) => void, interaction?: WorkbookDrawingInteraction, private readonly headerWidth = 48) {
    const document = container.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.doffiWorkbookDrawings = "";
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
  // Only cache drawing definitions. Axis positions and chart values are
  // read live for each geometry revision.
  private displayMetadata(): WorkbookDisplayMetadata {
    const { workbook, themeCss } = this.session.getStyles();
    const stamp = workbook.catalogStamp;
    if (!this.projection || !sameCatalogPart(this.projection.stamp, stamp, "structure")) {
      const display = projectWorkbookDisplayMetadata(workbook, this.session.getManifest().documentId, this.session.previewRevision, themeCss);
      this.projection = { stamp, display };
    } else if (!sameCatalogPart(this.projection.stamp, stamp, "appearance")) {
      const { display } = this.projection;
      this.projection = { stamp, display: { ...display, themeCss, revision: this.session.previewRevision,
        workbook: { ...display.workbook, ...workbookDisplayAppearance(workbook) } } };
    }
    return this.projection.display;
  }
  hasContent(sheetId: string): boolean {
    const shared = this.session.getStyles().workbook, stamp = shared.catalogStamp;
    if (!this.contentIndex || !sameCatalogPart(this.contentIndex.stamp, stamp, "structure")) {
      // An empty sheet needs no projection of other sheets' dimensions or HTML.
      const native = shared.nativeMetadata as unknown as Partial<WorkbookDisplayMetadata["workbook"]> & { annotations?: WorkbookDisplayMetadata["annotations"] } | undefined;
      const removed = new Set(shared.sheets.flatMap(sheet => sheet.drawingRemovals ?? []));
      const sheets = new Set<string>();
      for (const object of native?.objects ?? []) if (!removed.has(object.nodeId)) sheets.add(object.sheetId);
      for (const sheet of shared.sheets) if (sheet.drawingCopies?.length) sheets.add(sheet.sheetId);
      const notes = new Set((native?.comments ?? []).filter(comment => comment.format === "classic" && comment.box?.visible).map(comment => comment.annotationId));
      if (notes.size) {
        const annotations = shared.axisEdits?.length || shared.sheets.some(sheet => sheet.commentsChanged)
          ? this.displayMetadata().annotations : native?.annotations ?? [];
        for (const annotation of annotations) if (notes.has(annotation.annotationId) && annotation.status !== "needs_reanchor" && annotation.anchor.kind === "cells") sheets.add(annotation.anchor.sheetId);
      }
      this.contentIndex = { stamp, sheets };
    }
    return this.contentIndex.sheets.has(sheetId);
  }
  clearView(): void { this.cancel(); this.controls?.clear(); this.cache.clear(); this.active?.dispose(); this.active = undefined; this.view.replaceChildren(); this.extent = { width: 0, height: 0 }; this.geometryKey = undefined; }
  invalidateFonts(): void { this.cache.clear(); this.probes.clear(); }
  get hasView(): boolean { return this.view.hasChildNodes(); }
  get contentExtent(): { width: number; height: number } { return this.extent; }
  async prepareGeometry(sheetId: string, version: number): Promise<{ width: number; height: number }> {
    const generation = ++this.geometryGeneration;
    const revision = this.session.previewRevision;
    if (this.geometryKey?.sheetId === sheetId && this.geometryKey.version === version && this.geometryKey.revision === revision) return this.extent;
    const display = this.displayMetadata();
    const snapshot = display.revision === revision ? display : { ...display, revision };
    const objects = (snapshot.workbook.objects ?? []).filter(object => object.sheetId === sheetId);
    const ids = new Set(snapshot.annotations.filter(annotation => annotation.status !== "needs_reanchor" && annotation.anchor.kind === "cells" && annotation.anchor.sheetId === sheetId).map(annotation => annotation.annotationId));
    const anchors: WorkbookDrawingAnchor[] = [...objects.map(object => object.anchor), ...(snapshot.workbook.comments ?? []).flatMap(comment => ids.has(comment.annotationId) && comment.format === "classic" && comment.box?.visible ? [comment.box.anchor] : [])];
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
    const previous = this.snapshot;
    if (!this.sources || previous?.contentHtml !== snapshot.contentHtml || previous?.workbook.themeCssClass !== snapshot.workbook.themeCssClass) {
      const sources = new WorkbookContentSources(this.element.ownerDocument, snapshot);
      this.sources?.dispose(); this.sources = sources; this.cache.clear();
    } else this.sources.setRevision(revision);
    if (previous?.themeCss !== snapshot.themeCss) { this.style.textContent = snapshot.themeCss; this.cache.clear(); }
    if (previous?.revision !== revision || previous.workbook !== snapshot.workbook) this.cache.clearCharts();
    if (!this.formatter || previous?.workbook.dateSystem !== snapshot.workbook.dateSystem || previous.locale !== snapshot.locale) {
      this.formatter?.dispose(); this.formatter = createWorkbookNumberFormatter({ dateSystem: snapshot.workbook.dateSystem, ...(this.hostLocale ? { hostLocale: this.hostLocale } : {}), ...(snapshot.locale ? { documentLocale: snapshot.locale } : {}) });
    }
    this.snapshot = snapshot; this.dimensions = dimensions; this.extent = { width, height }; this.geometryKey = { sheetId, version, revision };
    return this.extent;
  }
  render(sheetId: string, metrics: WorkbookSheetAxisMetrics, axis: WorkbookAxisWindow, position: { left: number; top: number }, size: { width: number; height: number }): Promise<void> {
    this.cancel(); const controller = new AbortController(); this.controller = controller;
    const snapshot = this.snapshot, sources = this.sources, dimensions = this.dimensions;
    if (!snapshot || !sources || !dimensions || this.disposed) return Promise.resolve();
    const pending = this.queue.catch(() => {}).then(async () => {
      if (this.disposed || controller.signal.aborted) return;
      this.element.style.left = snapshot.workbook.sheets.find(s=>s.sheetId===sheetId)?.rightToLeft ? "14px" : this.headerWidth + "px";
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
      const frame: WorkbookWindowFrame = { sheetId, documentId: snapshot.documentId, revision: snapshot.revision, layout, projections: [], sourceCoordinates: [], storedCellCount: 0, completeRows: [], skewColumns: [], getCell: () => undefined };
      const assetSource = { snapshot, readAsset: async (request: { documentId: string; revision: number; path: string; maxBytes: number }) => ({ documentId: request.documentId, revision: request.revision, path: request.path, bytes: await this.session.readPreviewAsset(request.path, request.maxBytes, controller.signal) }) };
      const chartSource = { documentId: frame.documentId, revision: frame.revision, read: (request: Parameters<WorkbookKernelSession["readChartData"]>[0]) => this.session.readChartData(request, controller.signal) };
      const formatter = this.formatter!;
      let candidate: WorkbookDrawingLayout | undefined;
      try {
        candidate = await layoutWorkbookDrawings({ source: this.source, view: this.source, fontProbes: this.probes }, snapshot, frame, dimensions, sources, assetSource, chartSource, formatter, controller.signal, {}, false, paths => this.assets.prepare(assetSource, paths, controller.signal), this.cache);
        if (this.disposed || controller.signal.aborted || this.snapshot !== snapshot) { candidate.dispose(); return; }
        candidate.element.style.pointerEvents = "none";
        for (const fragment of candidate.element.querySelectorAll<HTMLElement>('[style*="pointer-events"]')) fragment.style.pointerEvents = "none";
        this.controls?.attach(candidate.element, snapshot.workbook, sheetId);
        const previous = this.active; this.view.replaceChildren(candidate.element); this.active = candidate; previous?.dispose();
        this.extent = { width: candidate.extent.widthPt / .75, height: candidate.extent.heightPt / .75 };
        for (const issue of candidate.diagnostics) this.diagnostic?.(issue);
        this.fontDiagnostics?.(candidate.fonts);
        this.element.dispatchEvent(new CustomEvent("doffi-workbook-drawings", { bubbles: true, detail: { objects: candidate.objects.length, notes: candidate.notes.length } }));
      } catch (error) {
        candidate?.dispose(); if (!this.disposed && !controller.signal.aborted) { this.active?.dispose(); this.active = undefined; this.view.replaceChildren(); throw error; }
      }
    });
    this.queue = pending; return pending;
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.cancel(); this.controls?.clear(); this.active?.dispose(); this.sources?.dispose(); this.assets.dispose(); this.cache.clear(); this.formatter?.dispose(); this.probes.clear(); this.element.remove(); this.source.replaceChildren(); this.view.replaceChildren(); }
}
