import { DocumentError, evaluatePresentationPreset } from "@doffi/core";
import type { DeepReadonly, WorkbookNumberFormatter, WorkbookObject } from "@doffi/core";
import type { LegacyWorkbookSnapshot } from "@doffi/core/internal";
import type { FontResolution } from "../contracts.js";
import { createDrawingGeometryView } from "../drawing-geometry.js";
import { strokeAttributes } from "../drawing/appearance.js";
import { markViewNode } from "../view-nodes.js";
import { prepareWorkbookAssets } from "./assets.js";
import type { WorkbookAssetLimits, WorkbookAssetSource, WorkbookPreparedAssets } from "./assets.js";
import { DEFAULT_CHART_READ_LIMITS } from "./chart-source.js";
import type { WorkbookChartSource } from "./chart-source.js";
import { bindWorkbookChartData } from "./chart-values.js";
import type { WorkbookChartBinding, WorkbookChartDataDiagnostic } from "./chart-values.js";
import { layoutWorkbookChart } from "./chart-layout.js";
import type { WorkbookChartLayout } from "./chart-layout.js";
import type { WorkbookChartViewDiagnostic } from "./chart-view.js";
import type { WorkbookContentSources } from "./content-source.js";
import type { WorkbookDrawingDimensions } from "./drawing.js";
import { projectWorkbookDrawing, workbookDrawingRect } from "./drawing.js";
import type { WorkbookDrawingProjection } from "./drawing.js";
import { workbookDrawingShadow } from "./drawing-shadow.js";
import type { WorkbookDrawingShadow } from "./drawing-shadow.js";
import { createWorkbookDrawingFragment } from "./drawing-view.js";
import type { WorkbookDrawingOrientation } from "./drawing-view.js";
import { createWorkbookDrawingText } from "./drawing-text.js";
import { layoutWorkbookDrawingTexts } from "./drawing-text-layout.js";
import type { WorkbookDrawingTextLayout } from "./drawing-text-layout.js";
import { createWorkbookImageContent, decodeWorkbookImages } from "./image-view.js";
import type { WorkbookRect } from "./projection.js";
import type { WorkbookSurface } from "./surface.js";
import type { WorkbookWindowFrame } from "./window-loader.js";
import { checkWindowCancellation, checkWindowIdentity } from "./window-source.js";
import { layoutWorkbookNoteBoxes } from "./note-boxes.js";
import type { WorkbookNoteProjection } from "./note-boxes.js";

export interface WorkbookDrawingLayoutLimits {
  readonly maxObjects?: number; readonly maxNodes?: number; readonly maxSourceNodes?: number;
  readonly maxCodeUnits?: number; readonly maxExtentPt?: number;
  readonly maxShadowPixels?: number; readonly maxObjectShadowPixels?: number;
  readonly assets?: Partial<WorkbookAssetLimits>;
}
export type WorkbookDrawingDiagnostic = WorkbookChartDataDiagnostic | WorkbookChartViewDiagnostic
  | { readonly code: "drawing-text-overflow" | "approximate-shadow" | "chart-title-overflow"; readonly nodeId: string };
export interface WorkbookDrawingLayout {
  readonly element: HTMLElement; readonly nodes: number; readonly shadowPixels: number;
  readonly extent: { readonly widthPt: number; readonly heightPt: number };
  readonly fonts: readonly FontResolution[]; readonly usedFallbackLineMetrics: boolean;
  readonly diagnostics: readonly WorkbookDrawingDiagnostic[];
  readonly objects: readonly { readonly nodeId: string; readonly projection: WorkbookDrawingProjection; readonly text?: WorkbookDrawingTextLayout }[];
  readonly notes: readonly WorkbookNoteProjection[];
  readonly assets: Readonly<{ count: number; byteLength: number; pixels: number }>;
  /** Release this candidate only. The caller owns replacement of an active window. */
  dispose(): void;
}
interface PreparedDrawing {
  readonly object: DeepReadonly<WorkbookObject>; readonly source: HTMLElement; readonly style: CSSStyleDeclaration;
  readonly rect: WorkbookRect; readonly orientation: WorkbookDrawingOrientation; readonly parts: readonly WorkbookDrawingProjection[];
  readonly shadow: WorkbookDrawingShadow; readonly text?: WorkbookDrawingTextLayout; readonly imagePath?: string;
}

interface DrawingMeasurement {
  readonly anchorWidth: number; readonly anchorHeight: number;
  readonly width: number; readonly height: number; readonly outset: number; readonly shadow: WorkbookDrawingShadow;
}
/** Per-view derived measurements. Bounds survive scrolling and cell edits;
 * detached text/chart templates share the compositor's existing node budget. */
export class WorkbookDrawingLayoutCache {
  readonly measurements: Map<string, DrawingMeasurement> = new Map();
  readonly texts: Map<string, WorkbookDrawingTextLayout> = new Map();
  bindingIds: readonly string[] = [];
  bindings: readonly WorkbookChartBinding[] = [];
  readonly charts: Map<string, { binding: WorkbookChartBinding; layout: WorkbookChartLayout }> = new Map();
  readonly fonts: Map<string, FontResolution> = new Map();
  usedFallbackLineMetrics: boolean = false;
  private textNodes = 0;
  private chartNodes = 0;
  forgetText(id: string): void { this.textNodes -= this.texts.get(id)?.nodes ?? 0; this.texts.delete(id); }
  rememberFonts(fonts: readonly FontResolution[]): void {
    for (const font of fonts) {
      const key = font.requestedFamily + "\0" + font.selectedFamily, previous = this.fonts.get(key);
      this.fonts.set(key, previous ? { ...font, missingCharacters: [...new Set([...previous.missingCharacters, ...font.missingCharacters])], glyphAuditComplete: previous.glyphAuditComplete && font.glyphAuditComplete } : font);
    }
  }
  rememberText(id: string, text: WorkbookDrawingTextLayout, maxNodes: number): void {
    const old = this.texts.get(id); if (old) this.textNodes -= old.nodes;
    this.texts.delete(id); this.texts.set(id, cloneDrawingText(text, maxNodes)); this.textNodes += text.nodes;
    while (this.textNodes > maxNodes || this.texts.size > 128) { const [key, value] = this.texts.entries().next().value!; this.texts.delete(key); this.textNodes -= value.nodes; }
  }
  rememberChart(id: string, binding: WorkbookChartBinding, layout: WorkbookChartLayout, maxNodes: number): void {
    this.chartNodes -= this.charts.get(id)?.layout.nodes ?? 0; this.charts.delete(id);
    this.charts.set(id, { binding, layout }); this.chartNodes += layout.nodes;
    while (this.chartNodes > maxNodes || this.charts.size > 128) { const [key, value] = this.charts.entries().next().value!; this.charts.delete(key); this.chartNodes -= value.layout.nodes; }
  }
  clearCharts(): void { this.bindingIds = []; this.bindings = []; this.charts.clear(); this.chartNodes = 0; }
  clear(): void { this.measurements.clear(); this.texts.clear(); this.fonts.clear(); this.usedFallbackLineMetrics = false; this.textNodes = 0; this.clearCharts(); }
}

/** Build one detached object layer against the same dimensions and pane frame
 * as the cells. Source order controls stacking. All panes share one candidate
 * resource lease, while each owns fresh view nodes, projections and SVG IDs. */
export async function layoutWorkbookDrawings(surface: Pick<WorkbookSurface, "source" | "view" | "fontProbes">, snapshot: LegacyWorkbookSnapshot,
  frame: WorkbookWindowFrame, dimensions: WorkbookDrawingDimensions,
  sources: WorkbookContentSources, assetSource: WorkbookAssetSource, chartSource: WorkbookChartSource,
  formatter: WorkbookNumberFormatter, signal: AbortSignal, input: WorkbookDrawingLayoutLimits = {}, forPrint = false,
  prepareAssets: (paths: readonly string[]) => Promise<WorkbookPreparedAssets> = paths => prepareWorkbookAssets(assetSource, paths, signal, input.assets), cache?: WorkbookDrawingLayoutCache): Promise<WorkbookDrawingLayout> {
  const document = surface.source.ownerDocument, view = document.defaultView;
  const limits = { maxObjects: 128, maxNodes: 50_000, maxSourceNodes: 50_000, maxCodeUnits: 8 * 1024 * 1024,
    maxExtentPt: 1_000_000, maxShadowPixels: 64 * 1024 * 1024, maxObjectShadowPixels: 16 * 1024 * 1024, ...input };
  if (!surface.source.isConnected || !surface.view.isConnected || surface.view.ownerDocument !== document || !view
    || Object.keys(input).some(key => !["maxObjects", "maxNodes", "maxSourceNodes", "maxCodeUnits", "maxExtentPt", "maxShadowPixels", "maxObjectShadowPixels", "assets"].includes(key))
    || ![limits.maxObjects, limits.maxNodes, limits.maxSourceNodes, limits.maxCodeUnits, limits.maxShadowPixels, limits.maxObjectShadowPixels].every(value => Number.isSafeInteger(value) && value > 0)
    || !Number.isFinite(limits.maxExtentPt) || limits.maxExtentPt <= 0 || limits.maxExtentPt > 1_000_000)
    throw new DocumentError("InvalidOperation", "Drawing composition requires one connected surface and supported finite budgets.");
  checkWindowCancellation(signal); checkWindowIdentity(frame, snapshot);
  checkWindowIdentity(sources.identity, snapshot);
  checkWindowIdentity(assetSource.snapshot.manifest, snapshot); checkWindowIdentity(chartSource.snapshot.manifest, snapshot);
  const sheet = snapshot.metadata.workbook.sheets.find(sheet => sheet.sheetId === frame.sheetId);
  if (!sheet) throw new DocumentError("InvalidOperation", "Drawing composition requires its owning worksheet.");
  const objects = (snapshot.metadata.workbook.objects ?? []).filter(object => object.sheetId === frame.sheetId && (!forPrint || object.printable !== false));
  const projection = sources.project(surface.source, objects.map(object => object.nodeId), limits.maxSourceNodes, true);
  const element = markViewNode(document.createElement("div")), images: HTMLImageElement[] = [], prepared: PreparedDrawing[] = [];
  element.dataset.officeView = "workbook-drawings"; element.style.cssText = `position:absolute;left:0;top:0;width:${frame.layout.widthPt}pt;height:${frame.layout.heightPt}pt;pointer-events:none`;
  let nodes = 1, retained = 0, units = 0, shadowPixels = 0, lease: WorkbookPreparedAssets | undefined, usedFallbackLineMetrics = false, disposed = false;
  let extentWidth = 0, extentHeight = 0;
  const fonts: FontResolution[] = [], diagnostics: WorkbookDrawingDiagnostic[] = [], displayed: { nodeId: string; projection: WorkbookDrawingProjection; text?: WorkbookDrawingTextLayout }[] = [];
  const remaining = (): number => { if (nodes + retained >= limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Drawing composition exceeds its cumulative display-node budget."); return limits.maxNodes - nodes - retained; };
  const account = (count: number): void => { nodes += count; if (nodes + retained > limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Drawing composition exceeds its cumulative display-node budget."); };
  const textUnits = (text: string): void => { units += text.length; if (units > limits.maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Drawing composition exceeds its cumulative text budget."); };
  const countNodes = (root: Node): number => { const walker = document.createTreeWalker(root, 0xffff_ffff); let count = 1; while (walker.nextNode()) count++; return count; };
  const dispose = (): void => { if (disposed) return; disposed = true; for (const image of images) image.removeAttribute("src"); element.remove(); element.replaceChildren(); lease?.dispose(); };
  let abort = (): void => {};
  const cancelled = new Promise<never>((_, reject) => { abort = () => reject(new DocumentError("OperationCancelled", "Workbook drawing composition was cancelled.")); });
  // Cancellation may arrive while yielding between CPU batches, outside a
  // provider race. Keep that rejection handled; checkpoints still throw it.
  void cancelled.catch(() => {});
  signal.addEventListener("abort", abort, { once: true });
  let checkpointTime = performance.now();
  const checkpoint = async (): Promise<void> => { if (performance.now() - checkpointTime >= 8) { await new Promise<void>(resolve => setTimeout(resolve, 0)); checkpointTime = performance.now(); } checkWindowCancellation(signal); };
  try {
    const ordered = [...objects].sort((a, b) => projection.order(a.nodeId) - projection.order(b.nodeId));
    const imagePaths = new Map(projection.assets.map(asset => [asset.nodeId, asset.path]));
    // Batch shape/text-box text layouts into bounded chunks, projecting each chunk
    // immediately so off-screen objects never consume retained node budgets.
    const extend = (rect: WorkbookRect, orientation: WorkbookDrawingOrientation, measurement: DrawingMeasurement): void => {
      const angle = orientation.rotationDegrees * Math.PI / 180, cosine = Math.abs(Math.cos(angle)), sine = Math.abs(Math.sin(angle)), expansion = measurement.outset + measurement.shadow.outsetPt;
      const width = (rect.width + expansion * 2) * cosine + (rect.height + expansion * 2) * sine, height = (rect.width + expansion * 2) * sine + (rect.height + expansion * 2) * cosine;
      extentWidth = Math.max(extentWidth, rect.x + (rect.width + width) / 2); extentHeight = Math.max(extentHeight, rect.y + (rect.height + height) / 2);
    };
    const visibleCandidates: { readonly index: number; readonly object: DeepReadonly<WorkbookObject>; readonly orientation: WorkbookDrawingOrientation; readonly rect: WorkbookRect; readonly measurement?: DrawingMeasurement }[] = [];
    for (const [index, object] of ordered.entries()) {
      await checkpoint();
      const orientation = sources.orientation(object.nodeId); if (orientation.hidden) continue;
      const rect = workbookDrawingRect(object.anchor, dimensions);
      if (Math.max(rect.width, rect.height) > limits.maxExtentPt) throw new DocumentError("ResourceLimitExceeded", "A worksheet object exceeds its measurable extent budget.");
      let measurement = cache?.measurements.get(object.nodeId);
      if (measurement && (measurement.anchorWidth !== rect.width || measurement.anchorHeight !== rect.height)) { cache!.measurements.delete(object.nodeId); cache!.forgetText(object.nodeId); measurement = undefined; }
      if (measurement) {
        const painted = { ...rect, width: measurement.width, height: measurement.height }; extend(painted, orientation, measurement);
        if (!projectWorkbookDrawing(painted, orientation.rotationDegrees, frame.layout, measurement.outset + measurement.shadow.outsetPt).length) continue;
      }
      visibleCandidates.push({ index, object, orientation, rect, ...(measurement ? { measurement } : {}) });
    }
    type Candidate = (typeof visibleCandidates)[number];
    type TextInput = { readonly source: HTMLElement; readonly object: DeepReadonly<WorkbookObject>; readonly text: ReturnType<typeof createWorkbookDrawingText>; readonly widthPt: number; readonly heightPt: number };
    let chunk: { readonly candidate: Candidate; readonly input?: TextInput }[] = [];
    let batchNodes = 1;
    let textCount = 0;
    const flushChunk = async (): Promise<void> => {
      if (!chunk.length) return;
      const textItems = chunk.filter((entry): entry is { readonly candidate: Candidate; readonly input: TextInput } => entry.input !== undefined);
      const textLayouts = new Map<number, WorkbookDrawingTextLayout>();
      if (textItems.length) {
        const measured = layoutWorkbookDrawingTexts(surface.view, textItems.map(item => item.input), { maxNodes: Math.max(1, remaining()), maxExtentPt: limits.maxExtentPt }, surface.fontProbes);
        fonts.push(...measured.fonts); usedFallbackLineMetrics ||= measured.usedFallbackLineMetrics;
        if (cache) { cache.rememberFonts(measured.fonts); cache.usedFallbackLineMetrics ||= measured.usedFallbackLineMetrics; }
        for (let i = 0; i < textItems.length; i++) textLayouts.set(textItems[i]!.candidate.index, measured.objects[i]!);
      }
      for (const { candidate } of chunk) {
        await checkpoint();
        const { object, orientation } = candidate, source = projection.get(object.nodeId)!;
        let rect = candidate.rect;
        const template = cache?.texts.get(object.nodeId);
        const text = textLayouts.get(candidate.index) ?? (template ? cloneDrawingText(template, remaining()) : undefined);
        if (text) rect = { ...rect, width: text.widthPt, height: text.heightPt };
        const style = view.getComputedStyle(source), stroke = strokeAttributes(document, style, "--office-line", object.kind === "geometry" && object.preset === "line" ? "#000000" : "none");
        const width = Number(stroke["stroke-width"]), miter = Number(stroke["stroke-miterlimit"]);
        if (![width, miter].every(value => Number.isFinite(value) && value >= 0)) throw new DocumentError("InvalidDocument", "A worksheet outline has invalid bounds.");
        const outline = stroke.stroke === "none" ? 0 : width * Math.max(6, miter);
        const painted = text?.paintBounds ?? { x: 0, y: 0, width: rect.width, height: rect.height };
        const outset = candidate.measurement?.outset ?? Math.max(-painted.x, -painted.y, painted.x + painted.width - rect.width, painted.y + painted.height - rect.height, outline);
        if (!Number.isFinite(outset) || outset > limits.maxExtentPt) throw new DocumentError("ResourceLimitExceeded", "Worksheet painted bounds exceed their extent budget.");
        const paintWidth = Math.max(rect.width + outline, painted.x + painted.width) - Math.min(-outline, painted.x);
        const paintHeight = Math.max(rect.height + outline, painted.y + painted.height) - Math.min(-outline, painted.y);
        const shadow = candidate.measurement?.shadow ?? workbookDrawingShadow(source, orientation, paintWidth, paintHeight, { maxRasterPixels: Number.MAX_SAFE_INTEGER });
        const measurement = { anchorWidth: candidate.rect.width, anchorHeight: candidate.rect.height, width: rect.width, height: rect.height, outset, shadow };
        cache?.measurements.set(object.nodeId, measurement); extend(rect, orientation, measurement);
        const parts = Object.freeze(projectWorkbookDrawing(rect, orientation.rotationDegrees, frame.layout, outset + shadow.outsetPt)
          .map(part => Object.freeze({ ...part, rect: Object.freeze(part.rect), clip: Object.freeze(part.clip) })));
        if (!parts.length) { projection.release(object.nodeId); continue; }
        if (text && !template) cache?.rememberText(object.nodeId, text, limits.maxNodes);
        if (prepared.length >= limits.maxObjects) throw new DocumentError("ResourceLimitExceeded", "The worksheet window exceeds its visible-object budget.");
        shadowPixels += shadow.rasterPixels * parts.length;
        if (shadow.rasterPixels > limits.maxObjectShadowPixels || !Number.isSafeInteger(shadowPixels) || shadowPixels > limits.maxShadowPixels) throw new DocumentError("ResourceLimitExceeded", "Worksheet object shadows exceed the window raster budget.");
        if (text) { retained += text.nodes; remaining(); if (text.overflow) diagnostics.push({ code: "drawing-text-overflow", nodeId: object.nodeId }); }
        if (shadow.approximateBlur) diagnostics.push({ code: "approximate-shadow", nodeId: object.nodeId });
        const imagePath = object.kind === "image" ? imagePaths.get((source.firstElementChild as HTMLElement).dataset.nodeId!) : undefined;
        if (object.kind === "image" && !imagePath) throw new DocumentError("InvalidDocument", "A worksheet image has no declared source resource.");
        prepared.push({ object, source, style, rect, orientation, parts, shadow, ...(text ? { text } : {}), ...(imagePath ? { imagePath } : {}) });
      }
      chunk = []; batchNodes = 1; textCount = 0;
    };
    for (const candidate of visibleCandidates) {
      await checkpoint();
      if (chunk.length >= 16) await flushChunk();
      const source = projection.get(candidate.object.nodeId)!; textUnits(source.textContent ?? "");
      if ((candidate.object.kind === "geometry" || candidate.object.kind === "text") && !cache?.texts.has(candidate.object.nodeId)) {
        const available = remaining();
        const text = createWorkbookDrawingText(source, candidate.object, available);
        if ((textCount > 0 && batchNodes + text.nodes + 1 > available) || chunk.length >= 16) await flushChunk();
        batchNodes += text.nodes + 1; textCount++;
        chunk.push({ candidate, input: { source, object: candidate.object, text, widthPt: candidate.rect.width, heightPt: candidate.rect.height } });
      } else {
        if (chunk.length >= 16) await flushChunk();
        chunk.push({ candidate });
      }
    }
    await flushChunk();
    const chartIds = prepared.flatMap(item => item.object.kind === "chart" ? [item.object.chartId] : []);
    let bindings: readonly WorkbookChartBinding[] = [];
    if (chartIds.length) {
      const request = { ...DEFAULT_CHART_READ_LIMITS, maxCharts: limits.maxObjects, maxCodeUnits: Math.max(1, limits.maxCodeUnits - units), documentId: frame.documentId, revision: frame.revision, chartIds };
      if (cache && cache.bindingIds.length === chartIds.length && chartIds.every((id, i) => cache.bindingIds[i] === id)) bindings = cache.bindings;
      else {
        const response = await Promise.race([chartSource.read(request, signal), cancelled]); checkWindowCancellation(signal);
        if (response.charts.length !== chartIds.length || response.charts.some(chart => !chartIds.includes(chart.chartId))) throw new DocumentError("InvalidDocument", "The visible chart response differs from its requested objects.");
        bindings = bindWorkbookChartData(snapshot, response, formatter, { maxCharts: limits.maxObjects, maxCodeUnits: request.maxCodeUnits });
        if (cache) { cache.bindingIds = chartIds; cache.bindings = bindings; }
      }
    }
    lease = await prepareAssets(prepared.flatMap(item => item.imagePath ? [item.imagePath] : []));
    const charts = new Map((snapshot.metadata.workbook.charts ?? []).map(chart => [chart.chartId, chart])), bound = new Map(bindings.map(binding => [binding.chartId, binding]));
    for (const item of prepared) {
      await checkpoint();
      const { object, source, style, rect, orientation, shadow } = item;
      const binding = object.kind === "chart" ? bound.get(object.chartId) : undefined;
      if (object.kind === "chart" && !binding) throw new DocumentError("InvalidDocument", "A visible chart has no current binding response.");
      if (binding) diagnostics.push(...binding.diagnostics);
      for (const [partIndex, part] of item.parts.entries()) {
        account(3); // Content group and the fragment's two wrappers.
        const content = markViewNode(document.createElement("div")); content.style.cssText = `position:absolute;left:0;top:0;width:${rect.width}pt;height:${rect.height}pt;filter:${shadow.filter}`;
        const preset = object.kind === "geometry" ? object.preset : "rect", geometry = item.text?.geometry ?? evaluatePresentationPreset(preset, rect.width, rect.height);
        const id = `workbook-object-${projection.order(object.nodeId)}-${part.pane}`;
        const framePaint = (paint: "fill" | "stroke"): void => {
          const background = style.backgroundColor, hasBackground = background !== "transparent" && !/rgba\([^)]*,\s*0\)$/.test(background);
          const svg = createDrawingGeometryView(document, style, { preset, geometry, widthPt: rect.width, heightPt: rect.height, id: id + "-" + paint, paint, maxNodes: remaining(), orientation: item.orientation,
            fillFallback: preset === "line" ? "none" : hasBackground ? background : object.kind === "geometry" ? "#4472c4" : "none", strokeFallback: preset === "line" ? "#000000" : "none" });
          account(countNodes(svg)); content.append(svg);
        };
        framePaint("fill");
        let text: WorkbookDrawingTextLayout | undefined;
        if (item.imagePath) {
          const image = createWorkbookImageContent(source, item.imagePath, lease, { widthPt: rect.width, heightPt: rect.height, orientation: item.orientation }); images.push(image.image); account(image.nodes);
          if (rect.width * image.scaleX > limits.maxExtentPt || rect.height * image.scaleY > limits.maxExtentPt)
            throw new DocumentError("ResourceLimitExceeded", "A cropped worksheet image exceeds its measurable extent budget.");
          content.append(image.element);
        }
        if (item.text) {
          if (!partIndex) { text = item.text; retained -= text.nodes; } else text = cloneDrawingText(item.text, remaining());
          account(text.nodes); textUnits(text.element.textContent ?? ""); content.append(text.element);
        }
        if (object.kind === "chart") {
          if (binding!.kind === "unavailable") {
            account(2); const message = markViewNode(document.createElement("div")); message.textContent = "Chart data unavailable"; textUnits(message.textContent);
            message.dataset.officeView = "workbook-chart-unavailable"; message.style.cssText = "position:absolute;inset:0;display:flex;align-items:center;justify-content:center"; content.append(message);
          } else {
            const key = `${id}:${rect.width}:${rect.height}`, cached = cache?.charts.get(key);
            const chart = cached && cached.binding === binding ? cached.layout : layoutWorkbookChart(surface.view, source, charts.get(object.chartId)!, binding as Extract<WorkbookChartBinding, { kind: "available" }>, rect.width, rect.height, id + "-chart", formatter,
              { maxNodes: remaining(), maxCodeUnits: Math.max(1, limits.maxCodeUnits - units) }, surface.fontProbes);
            if (cache && cached?.binding !== binding) cache.rememberChart(key, binding!, chart, limits.maxNodes);
            account(chart.nodes); textUnits(chart.element.textContent ?? ""); const chartElement = cache ? chart.element.cloneNode(true) as HTMLElement : chart.element; chartElement.style.overflow = "hidden"; content.append(chartElement);
            if (!partIndex) { fonts.push(...chart.fonts); usedFallbackLineMetrics ||= chart.usedFallbackLineMetrics;
              diagnostics.push(...chart.diagnostics.filter(diagnostic => diagnostic.code === "negative-pie-magnitude" || diagnostic.code === "chart-label-overflow"));
              if (chart.overflowingTitles.length) diagnostics.push({ code: "chart-title-overflow", nodeId: object.nodeId }); }
          }
        }
        framePaint("stroke");
        const fragment = createWorkbookDrawingFragment(document, object.nodeId, part, frame.layout.widthPt, orientation, sheet.rightToLeft, content);
        fragment.style.pointerEvents = "auto";
        if (partIndex) fragment.setAttribute("aria-hidden", "true");
        else { fragment.setAttribute("role", "group"); const label = source.getAttribute("data-office-alt") || object.name; if (label) { textUnits(label); fragment.setAttribute("aria-label", label); } }
        element.append(fragment); displayed.push(Object.freeze({ nodeId: object.nodeId, projection: part, ...(text ? { text } : {}) }));
      }
    }
    const nativeNotes = !forPrint && snapshot.metadata.workbook.comments?.some(comment => comment.format === "classic" && comment.box?.visible) ? await layoutWorkbookNoteBoxes(surface, snapshot, frame, dimensions, sources, signal, {
      maxNodes: remaining(), maxSourceNodes: limits.maxSourceNodes, maxCodeUnits: Math.max(1, limits.maxCodeUnits - units), maxExtentPt: limits.maxExtentPt, maxObjects: Math.max(0, limits.maxObjects - prepared.length),
    }) : undefined;
    if (nativeNotes) { account(nativeNotes.nodes); units += nativeNotes.codeUnits; fonts.push(...nativeNotes.fonts); element.append(nativeNotes.element); extentWidth = Math.max(extentWidth, nativeNotes.extent.widthPt); extentHeight = Math.max(extentHeight, nativeNotes.extent.heightPt); }
    await decodeWorkbookImages(images, signal); checkWindowCancellation(signal);
    if (cache) { cache.rememberFonts(fonts); cache.usedFallbackLineMetrics ||= usedFallbackLineMetrics; }
    return Object.freeze({ element, nodes, shadowPixels, extent: Object.freeze({ widthPt: extentWidth, heightPt: extentHeight }), fonts: Object.freeze(cache ? [...cache.fonts.values()] : fonts), usedFallbackLineMetrics: usedFallbackLineMetrics || !!cache?.usedFallbackLineMetrics,
      diagnostics: Object.freeze(diagnostics.map(diagnostic => Object.freeze(diagnostic))), objects: Object.freeze(displayed), notes: nativeNotes ? nativeNotes.notes : Object.freeze([]),
      assets: Object.freeze({ count: lease.count, byteLength: lease.byteLength, pixels: lease.pixels }), dispose });
  } catch (error) { dispose(); throw error; }
  finally { signal.removeEventListener("abort", abort); projection.dispose(); }
}

function cloneDrawingText(source: WorkbookDrawingTextLayout, maxNodes: number): WorkbookDrawingTextLayout {
  if (source.nodes > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Repeated drawing text exceeds its node budget.");
  const element = source.element.cloneNode(true) as HTMLElement, document = element.ownerDocument;
  const original = document.createTreeWalker(source.element, 0xffff_ffff), cloned = document.createTreeWalker(element, 0xffff_ffff), map = new Map<Node, Node>([[source.element, element]]);
  while (original.nextNode()) { if (!cloned.nextNode()) throw new DocumentError("InvalidOperation", "Drawing text clone does not match its source view."); map.set(original.currentNode, cloned.currentNode); }
  const text = Object.freeze({ ...source.text, element: map.get(source.text.element) as HTMLElement,
    projections: Object.freeze(source.text.projections.map(projection => Object.freeze({ ...projection, node: map.get(projection.node) as Text }))) });
  return Object.freeze({ ...source, element, text });
}
