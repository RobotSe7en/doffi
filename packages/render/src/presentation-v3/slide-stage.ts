import { DocumentError, evaluatePresentationCustomGeometry, evaluatePresentationPreset } from "@doffi/core";
import type { PresentationCasReference, PresentationKernelSession, SlideChunkView, SlideNodeView, SourceStyleNode } from "@doffi/core";
import { createDrawingGeometryView } from "../drawing-geometry.js";
import { formatChartNumber } from "../presentation/chart.js";
import { renderBasicChart } from "../chart.js";
import { resolveConnector } from "../presentation/connectors.js";
import { decorateLists, textTransform } from "../presentation/text.js";
import { PresentationTypography } from "../presentation/typography.js";
import { officeFontSegments } from "../font-scripts.js";
import { collectDocumentFontNames, loadWordWebFonts, resolvePreviewFontsInScope } from "../fonts.js";
import type { WordWebFont } from "../fonts.js";
import type { FontResolution } from "../contracts.js";
import { FontProbeCache } from "../font-probe-cache.js";
import { svgElement } from "../drawing/svg.js";
import { svgFill, resolvedColor } from "../drawing/appearance.js";
import { PresentationMediaScheduler } from "./media-scheduler.js";
import type { PresentationMediaSchedulerOptions } from "./media-scheduler.js";
import { fitPresentationV3Text } from "./text-layout.js";
import { PresentationV3SceneBuilder } from "./scene.js";
import type { PresentationV3Scene, PresentationV3SceneObject } from "./scene.js";

export interface PresentationV3StageOptions {
  readonly initialSlide?: number | string;
  readonly fonts?: readonly WordWebFont[];
  readonly media?: PresentationMediaScheduler;
  readonly mediaOptions?: PresentationMediaSchedulerOptions;
  readonly maxNodes?: number;
  readonly prewarm?: boolean;
  readonly onError?: (error: unknown) => void;
}
const BASE_CSS = `:host{display:block;position:relative;width:100%;height:100%;min-height:240px;background:#e6e8ed;overflow:hidden;color:#111}*{box-sizing:border-box}.presentation-v3-viewport{position:absolute;inset:0;overflow:hidden}.presentation-v3-slide{position:absolute;transform-origin:0 0;background:white;overflow:hidden;isolation:isolate}.presentation-v3-object{position:absolute;box-sizing:border-box;margin:0;padding:0;transform-origin:50% 50%}.presentation-v3-text{position:absolute;display:flex;flex-direction:column;white-space:pre-wrap;overflow-wrap:anywhere}.presentation-v3-text p{margin:0;flex-shrink:0}.presentation-v3-slide img{max-width:100%;max-height:100%}.presentation-v3-comments{position:absolute;inset:0;pointer-events:none}.presentation-v3-comment{position:absolute;width:18px;height:18px;border-radius:50%;background:#fbbf24;color:#111;text-align:center;font:12px sans-serif;pointer-events:auto}.presentation-v3-overlay{position:absolute;inset:0;pointer-events:none}.sdk-story-label{display:none}`;
/** Single mounted slide; adjacent prewarming loads data only and never media. */
export class PresentationV3Stage {
  readonly element: HTMLElement;
  readonly root: ShadowRoot;
  readonly viewport: HTMLElement;
  readonly interactionLayer: HTMLElement;
  readonly media: PresentationMediaScheduler;
  readonly ready: Promise<void>;
  private readonly builder: PresentationV3SceneBuilder;
  private readonly themeStyle: HTMLStyleElement;
  private readonly observers: (() => void)[] = [];
  private readonly listeners = new Set<(view: SlideChunkView) => void>();
  private readonly ownMedia: boolean;
  private readonly fontProbes = new FontProbeCache();
  private fontResults: readonly FontResolution[] = [];
  private currentScene: PresentationV3Scene | undefined;
  private activePage: HTMLElement | undefined;
  private requestedId: string | undefined;
  private generation = 0;
  private work: Promise<void> = Promise.resolve();
  private mediaWork: Promise<unknown>[] = [];
  private disposed = false;
  private refreshPending = false;
  private frame = 0;
  private svgSerial = 0;
  private held = false;
  private dirty = false;
  constructor(container: HTMLElement, readonly session: PresentationKernelSession, readonly options: PresentationV3StageOptions = {}) {
    const document = container.ownerDocument;
    this.element = document.createElement("div"); this.element.className = "presentation-v3-stage"; this.element.style.cssText = "position:relative;width:100%;height:100%;min-height:240px"; container.append(this.element);
    this.root = this.element.attachShadow({ mode: "open" }); const style = document.createElement("style"), theme = document.createElement("style"); style.textContent = BASE_CSS; theme.textContent = session.getStyles().themeCss; this.themeStyle = theme;
    this.viewport = document.createElement("div"); this.viewport.className = "presentation-v3-viewport";
    this.interactionLayer = document.createElement("div"); this.interactionLayer.className = "presentation-v3-overlay";
    this.root.append(style, theme, this.viewport); this.builder = new PresentationV3SceneBuilder(session.getStyles());
    this.ownMedia = !options.media; this.media = options.media ?? new PresentationMediaScheduler(session, options.mediaOptions);
    const view = document.defaultView!;
    const observer = new view.ResizeObserver(() => { if (!this.frame) this.frame = view.requestAnimationFrame(() => { this.frame = 0; this.resize(); }); }); observer.observe(this.element); this.observers.push(() => observer.disconnect());
    this.observers.push(session.onChange(ids => {
      if (this.requestedId && (ids.includes(this.requestedId) || !session.getSlides().some(s => s.chunkId === this.requestedId))) {
        if (this.held) { this.dirty = true; return; }
        if (!this.refreshPending) { this.refreshPending = true; void Promise.resolve().then(() => { this.refreshPending = false; if (!this.disposed) return this.showSlide(session.getSlides().some(s => s.chunkId === this.requestedId) ? this.requestedId! : 0); return undefined; }).catch(error => options.onError?.(error)); }
      }
    }));
    this.ready = this.showSlide(options.initialSlide ?? 0);
  }
  get fonts(): readonly FontResolution[] { return this.fontResults; }
  get slide(): HTMLElement | undefined { return this.activePage; }
  get scene(): PresentationV3Scene | undefined { return this.currentScene; }
  get activeChunkId(): string | undefined { return this.currentScene?.view.chunkId; }
  get scale(): number { return this.activePage ? Number(this.activePage.dataset.presentationScale ?? 1) : 1; }
  get mountedSlideCount(): number { return this.viewport.querySelectorAll(".presentation-v3-slide").length; }
  onSlide(listener: (view: SlideChunkView) => void): () => void { this.listeners.add(listener); return () => this.listeners.delete(listener); }
  /** Keep the active input DOM alive during IME and local reconciliation. */
  holdRendering(hold: boolean): void { this.held = hold; if (!hold && this.dirty) { this.dirty = false; void this.refresh().catch(error => this.options.onError?.(error)); } }
  async refresh(): Promise<void> { if (this.requestedId) await this.showSlide(this.requestedId); }
  async settled(): Promise<void> { await this.work; await Promise.all(this.mediaWork); }
  async showSlide(indexOrChunkId: number | string): Promise<void> {
    if (this.disposed) throw new DocumentError("InvalidOperation", "Presentation stage is disposed.");
    const slides = this.session.getSlides(), id = typeof indexOrChunkId === "number" ? slides[indexOrChunkId]?.chunkId : indexOrChunkId;
    if (!id || !slides.some(s => s.chunkId === id)) throw new DocumentError("InvalidOperation", "Slide index is outside the presentation.");
    if (this.held && id === this.requestedId) { this.dirty = true; return; }
    this.requestedId = id; const generation = ++this.generation, mediaGeneration = this.media.beginSlide();
    const operation = (async () => {
      const view = await this.session.loadSlide(id); if (this.disposed || generation !== this.generation) return;
      const styles = this.session.getStyles();
      if (this.themeStyle.textContent !== styles.themeCss) this.themeStyle.textContent = styles.themeCss;
      const scene = this.builder.build(view, styles);
      if (this.options.fonts?.length) {
        const declarations: string[] = [];
        for (const source of scene.sources.values()) for (const [key, value] of Object.entries(scene.resolver.get(source))) if (key === "font-family" || /^--office-font-(?:ascii|h-ansi|east-asia|complex-script)$/.test(key)) declarations.push(key + ":" + value);
        const requested = collectDocumentFontNames({ html: "", styles: [{ css: declarations.join(";") }] });
        await loadWordWebFonts(this.element.ownerDocument, this.options.fonts, requested);
      }
      if (this.disposed || generation !== this.generation) return;
      const page = this.element.ownerDocument.createElement("section"); page.dataset.officeKind = "slide"; page.dataset.slideChunkId = id; page.dataset.nodeId = view.descriptor.rootNodeId;
      page.className = "presentation-v3-slide"; this.applyStyle(page, scene.source, scene); page.style.width = scene.width + "pt"; page.style.height = scene.height + "pt";
      this.mediaWork = [];
      this.svgSerial = 0; this.currentScene = scene; this.activePage = page; this.viewport.replaceChildren(page); page.append(this.interactionLayer);
      this.paintBackground(page, scene, mediaGeneration);
      for (const object of scene.objects) this.paintObject(page, object, scene, mediaGeneration);
      this.paintComments(page, scene);
      const objects = new Map<string, PresentationV3SceneObject["definition"]>();
      const collect = (object: PresentationV3SceneObject): void => { objects.set(object.definition.nodeId, object.definition); object.children.forEach(collect); }; scene.objects.forEach(collect);
      for (const object of scene.objects) if (object.definition.kind === "connector") { const node = this.objectElement(object.node.nodeId); if (node) resolveConnector(node, object.definition, objects); }
      decorateLists(page, () => {}); this.resize();
      const count = page.querySelectorAll("*").length;
      if (count > (this.options.maxNodes ?? 50000)) { page.replaceChildren(); throw new DocumentError("ResourceLimitExceeded", "The active slide exceeds its DOM node budget."); }
      this.listeners.forEach(listener => listener(view));
      if (this.options.prewarm !== false) {
        const index = slides.findIndex(s => s.chunkId === id);
        void this.session.ensureChunksLoaded([slides[index - 1]?.chunkId, slides[index + 1]?.chunkId].filter((s): s is string => !!s)).catch(error => this.options.onError?.(error));
      }
    })();
    this.work = operation; await operation;
  }
  private applyStyle(element: HTMLElement, source: SourceStyleNode, scene: PresentationV3Scene): void { for (const [key, value] of Object.entries(scene.resolver.get(source))) element.style.setProperty(key, value); }
  private observeMedia(work: Promise<unknown>, element: HTMLElement): void {
    const safe = work.catch(error => { if (!this.disposed && element.isConnected) { element.dataset.mediaError = "true"; element.setAttribute("aria-label", "媒体不可用"); this.options.onError?.(error); } }); this.mediaWork.push(safe);
  }
  private paintBackground(page: HTMLElement, scene: PresentationV3Scene, generation: number): void {
    const computed = page.ownerDocument.defaultView!.getComputedStyle(page), kind = computed.getPropertyValue("--office-fill-kind").trim();
    if (kind === "solid") page.style.backgroundColor = resolvedColor(page.ownerDocument, computed, "--office-fill", "white");
    if (kind === "linear") { const svg = svgElement(page.ownerDocument, "svg", { width: "100%", height: "100%", viewBox: `0 0 ${scene.width} ${scene.height}` }); svg.style.cssText = "position:absolute;inset:0;pointer-events:none"; svg.append(svgElement(page.ownerDocument, "rect", { width: scene.width, height: scene.height, fill: svgFill(page.ownerDocument, computed, svg, "v3-background", { x: 0, y: 0, width: scene.width, height: scene.height }) })); page.prepend(svg); }
    if (kind === "image") {
      const background = scene.background;
      if (background) { const image = page.ownerDocument.createElement("img"); image.dataset.presentationBackground = "true"; image.style.cssText = "position:absolute;inset:0;width:100%;height:100%"; page.prepend(image); this.observeMedia(this.media.attachImage(image, background, generation), image); }
    }
  }
  private sourceNode(node: SlideNodeView, scene: PresentationV3Scene): Node {
    const document = this.element.ownerDocument;
    if (node.tagName === "#text") {
      const fragment = document.createDocumentFragment(), from = node.from, to = node.to;
      const marks = from === undefined || to === undefined ? [] : scene.view.projection.marks.filter(m => m.from < to && m.to > from);
      const cuts = from === undefined || to === undefined ? [0, node.text?.length ?? 0] : [...new Set([from, to, ...marks.flatMap(mark => [Math.max(from, mark.from), Math.min(to, mark.to)])])].sort((a, b) => a - b);
      for (let i = 0; i + 1 < cuts.length; i++) {
        const start = cuts[i]!, end = cuts[i + 1]!, text = from === undefined ? (node.text ?? "").slice(start, end) : scene.view.projection.text.slice(start, end);
        const span = document.createElement("span"); span.dataset.presentationTextLeaf = node.nodeId; span.dataset.textFrom = String(start - (from ?? 0)); span.textContent = text;
        for (const mark of marks.filter(mark => mark.from <= start && mark.to >= end)) {
          const key = mark.key, value = mark.value;
          if (key === "bold") span.style.fontWeight = value ? "bold" : "normal";
          else if (key === "italic") span.style.fontStyle = value ? "italic" : "normal";
          else if (key === "underline") span.style.textDecorationLine = value ? "underline" : "none";
          else if (key === "fontSize" && value !== null) span.style.fontSize = String(value) + (typeof value === "number" ? "pt" : "");
          else if (key === "color" && typeof value === "string") span.style.color = value;
          else if (["ascii", "hAnsi", "eastAsia", "cs"].includes(key) && typeof value === "string") span.style.setProperty("--office-font-" + (({ hAnsi: "h-ansi", eastAsia: "east-asia", cs: "complex-script" } as Record<string, string>)[key] ?? key), value);
        }
        fragment.append(span);
      }
      return fragment;
    }
    const tag = ["script", "iframe", "object", "embed", "style", "link", "meta"].includes(node.tagName) ? "div" : node.tagName;
    const element = document.createElement(tag);
    for (const [name, value] of Object.entries(node.attributes)) if (!/^on/i.test(name) && !["src", "srcset", "href", "style", "id"].includes(name)) element.setAttribute(name, value);
    const source = scene.sources.get(node.nodeId); if (source) this.applyStyle(element, source, scene);
    element.dataset.nodeId = node.nodeId;
    for (const child of node.children) element.append(this.sourceNode(child, scene));
    return element;
  }
  private paintObject(parent: HTMLElement, object: PresentationV3SceneObject, scene: PresentationV3Scene, generation: number): void {
    const document = parent.ownerDocument, node = document.createElement("div"), { geometry: g, definition } = object;
    this.applyStyle(node, object.source, scene);
    const insets = [node.style.paddingTop || "0", node.style.paddingRight || "0", node.style.paddingBottom || "0", node.style.paddingLeft || "0"];
    for (const [name, value] of Object.entries(object.node.attributes)) if (name.startsWith("data-office-")) node.setAttribute(name, value);
    node.dataset.nodeId = object.node.nodeId; node.dataset.presentationObject = definition.kind; if (object.inherited) node.dataset.presentationInherited = "true";
    node.classList.add("presentation-v3-object"); node.style.position = "absolute"; node.style.left = g.x + "pt"; node.style.top = g.y + "pt"; node.style.width = g.width + "pt"; node.style.height = g.height + "pt"; node.style.margin = "0"; node.style.padding = "0"; node.style.transform = `rotate(${g.rotation}deg) scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1})`; node.style.transformOrigin = "50% 50%";
    if (object.node.attributes["data-office-hidden"] === "true") node.style.visibility = "hidden";
    parent.insertBefore(node, parent === this.activePage ? this.interactionLayer : null);
    if (definition.kind === "group") {
      const x = Number(object.node.attributes["data-office-child-x"] ?? 0), y = Number(object.node.attributes["data-office-child-y"] ?? 0), width = Number(object.node.attributes["data-office-child-width"] ?? g.width), height = Number(object.node.attributes["data-office-child-height"] ?? g.height);
      if (width <= 0 || height <= 0) throw new DocumentError("InvalidDocument", "Group child geometry is singular.");
      const child = document.createElement("div"); child.style.cssText = `position:absolute;left:0;top:0;width:${width}pt;height:${height}pt;transform-origin:0 0;transform:scale(${g.width / width},${g.height / height}) translate(${-x}pt,${-y}pt)`; node.append(child);
      object.children.forEach(object => this.paintObject(child, object, scene, generation)); return;
    }
    const imageNode = (function findImage(node: SlideNodeView): SlideNodeView | undefined { return node.tagName === "img" ? node : node.children.map(findImage).find(Boolean); })(object.node);
    const mediaRef = object.node.properties.media as unknown as PresentationCasReference | undefined, asset = (object.node.properties.asset ?? imageNode?.properties.asset) as unknown as PresentationCasReference | undefined;
    if (definition.kind === "image") {
      const ref = mediaRef ?? asset ?? this.session.getStyles().presentation.assets[object.node.attributes.src ?? imageNode?.attributes.src ?? ""];
      if (!ref) { node.dataset.mediaError = "true"; return; }
      if (ref.mimeType.startsWith("video/") || ref.mimeType.startsWith("audio/")) { const media = document.createElement(ref.mimeType.startsWith("video/") ? "video" : "audio"); media.style.cssText = "width:100%;height:100%;object-fit:contain"; node.append(media); this.observeMedia(this.media.attachMedia(media, { ...ref, ...(asset?.posterSha256 ? { posterSha256: asset.posterSha256 } : {}) }, generation, imageNode?.properties.asset as unknown as PresentationCasReference | undefined), media); }
      else { const image = document.createElement("img"); image.style.cssText = "width:100%;height:100%;object-fit:fill"; image.alt = definition.name ?? ""; image.dataset.assetSha256 = ref.sha256; node.append(image); this.observeMedia(this.media.attachImage(image, ref, generation), image); }
      return;
    }
    if (definition.kind === "chart") {
      const chart = scene.charts.find(chart => chart.chartId === definition.chartId), data = scene.dataSets.find(data => data.dataSetId === chart?.dataSetId);
      if (!chart || !data) throw new DocumentError("InvalidDocument", "The slide chart data is missing.");
      const probes: HTMLElement[] = [];
      const style = (classes?: string | readonly string[]): CSSStyleDeclaration => {
        let parent: HTMLElement = node;
        for (const className of typeof classes === "string" ? [classes] : classes?.length ? classes : [""]) { const probe = document.createElement("span"); probe.className = className; probe.style.cssText = "position:absolute;visibility:hidden"; parent.append(probe); probes.push(probe); parent = probe; }
        return document.defaultView!.getComputedStyle(parent);
      };
      try { const chartScene = renderBasicChart(node, chart, data, g.width, g.height, "v3-chart-" + ++this.svgSerial, () => {}, { formatNumber: formatChartNumber, style, orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV } }); node.append(chartScene.svg); } finally { probes.forEach(probe => probe.remove()); } return;
    }
    if (definition.kind === "table") {
      const table = document.createElement("table"); table.style.cssText = "width:100%;height:100%;border-collapse:collapse;table-layout:fixed";
      const group = document.createElement("colgroup"); for (const width of definition.grid) { const col = document.createElement("col"); col.style.width = width + "pt"; group.append(col); } table.append(group);
      for (const child of object.node.children) table.append(this.sourceNode(child, scene));
      node.append(table); for (const cell of table.querySelectorAll<HTMLElement>("td,th")) { if (!cell.style.border) cell.style.border = "1px solid #888"; cell.dataset.presentationTableCell = "true"; } this.decorateText(table); return;
    }
    const preset = definition.kind === "geometry" ? definition.preset : definition.kind === "connector" ? object.node.attributes["data-office-connector-preset"] ?? (definition.routing === "straight" ? "straightConnector1" : "bentConnector3") : "rect";
    const adjustments = Object.fromEntries(Object.entries(object.node.attributes).filter(([key]) => key.startsWith("data-office-adjust-")).map(([key, value]) => [key.slice(19), Number(value)]));
    const geometry = definition.kind === "geometry" && definition.customGeometry ? evaluatePresentationCustomGeometry(definition.customGeometry, g.width, g.height) : evaluatePresentationPreset(preset, g.width, g.height, adjustments);
    const computed = document.defaultView!.getComputedStyle(node);
    node.append(createDrawingGeometryView(document, computed, { preset, geometry, widthPt: g.width, heightPt: g.height, id: "v3-shape-" + ++this.svgSerial, fillFallback: definition.kind === "geometry" ? "#4472c4" : "none", strokeFallback: definition.kind === "connector" ? "#111" : "none", orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV } }));
    if (definition.kind !== "connector") {
      const content = document.createElement("div"), rect = geometry.textRect ?? { x: 0, y: 0, width: g.width, height: g.height }; content.className = "presentation-v3-text sdk-ppt-text"; content.dataset.presentationTextObject = object.node.nodeId;
      const anchor = computed.getPropertyValue("--office-text-anchor").trim();
      content.style.cssText = "position:absolute;" + textTransform(node, rect) + `;padding:${insets.join(" ")};justify-content:${anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start"};white-space:${"text" in definition && definition.text?.wrap === false ? "pre" : "pre-wrap"}`;
      if (computed.getPropertyValue("--office-text-direction").trim() === "eaVert") { content.style.writingMode = "vertical-rl"; content.style.textOrientation = "mixed"; }
      for (const child of object.node.children) content.append(this.sourceNode(child, scene)); node.append(content); this.decorateText(content);
      const textProperties = "text" in definition ? definition.text ?? {} : {};
      fitPresentationV3Text(content, textProperties, { width: g.width, height: g.height, anchor, rotated: g.rotation !== 0 || g.flipH || g.flipV, resize: (width, height) => {
        const updated = definition.kind === "geometry" && definition.customGeometry ? evaluatePresentationCustomGeometry(definition.customGeometry, width, height) : evaluatePresentationPreset(preset, width, height, adjustments);
        const replacement = createDrawingGeometryView(document, computed, { preset, geometry: updated, widthPt: width, heightPt: height, id: "v3-shape-" + ++this.svgSerial, fillFallback: definition.kind === "geometry" ? "#4472c4" : "none", strokeFallback: "none", orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV } });
        node.querySelector(":scope > svg")?.replaceWith(replacement); node.style.width = width + "pt"; node.style.height = height + "pt";
        content.style.cssText = "position:absolute;" + textTransform(node, updated.textRect ?? { x: 0, y: 0, width, height }) + `;padding:${insets.join(" ")};justify-content:${anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start"};white-space:${textProperties.wrap === false ? "pre" : "pre-wrap"}`;
        if (computed.getPropertyValue("--office-text-direction").trim() === "eaVert") { content.style.writingMode = "vertical-rl"; content.style.textOrientation = "mixed"; }
      } });
    }
  }
  private decorateText(content: HTMLElement): void {
    const document = content.ownerDocument, view = document.defaultView!, walker = document.createTreeWalker(content, view.NodeFilter.SHOW_TEXT), texts: Text[] = [];
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent) texts.push(node as Text);
    for (const text of texts) {
      const parent = text.parentElement!, computed = view.getComputedStyle(parent), fragment = document.createDocumentFragment();
      for (const segment of officeFontSegments(text.data)) { const span = document.createElement("span"); span.dataset.officeFontRole = segment.role; span.textContent = segment.text; if (computed.getPropertyValue("--office-text-color").trim()) span.style.color = resolvedColor(document, computed, "--office-text"); const family = computed.getPropertyValue("--office-font-" + segment.role).trim(); if (family) span.style.fontFamily = family; fragment.append(span); } text.replaceWith(fragment);
    }
    const typography = new PresentationTypography(); for (const p of content.querySelectorAll<HTMLElement>("p")) typography.prepareParagraph(p);
  }
  private paintComments(page: HTMLElement, scene: PresentationV3Scene): void {
    const layer = page.ownerDocument.createElement("div"); layer.className = "presentation-v3-comments"; page.append(layer);
    for (const [index, annotation] of scene.view.annotations.filter(a => a.status !== "closed").entries()) {
      const marker = page.ownerDocument.createElement("button"); marker.className = "presentation-v3-comment"; marker.type = "button"; marker.dataset.annotationId = annotation.annotationId; marker.title = annotation.body; marker.textContent = String(index + 1);
      const id = annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : annotation.range?.nodeId, object = id ? scene.objects.find(o => o.node.nodeId === id || o.node.children.some(child => child.nodeId === id)) : undefined;
      marker.style.left = (object ? (object.geometry.x + object.geometry.width) * 4 / 3 - 18 : scene.width * 4 / 3 - 22) + "px"; marker.style.top = (object ? object.geometry.y * 4 / 3 : index * 22 + 4) + "px"; layer.append(marker);
    }
  }
  auditFonts(): readonly FontResolution[] { if (!this.activePage) return []; this.fontResults = resolvePreviewFontsInScope(this.element.ownerDocument, this.activePage, "[data-office-font-role]", this.fontProbes); return this.fontResults; }
  objectElement(nodeId: string): HTMLElement | undefined { return [...this.activePage?.querySelectorAll<HTMLElement>("[data-presentation-object]") ?? []].find(node => node.dataset.nodeId === nodeId); }
  resize(): void { if (!this.activePage || !this.currentScene) return; const width = this.element.clientWidth || this.currentScene.width * 4 / 3, height = this.element.clientHeight || this.currentScene.height * 4 / 3, scale = Math.max(.01, Math.min(width / (this.currentScene.width * 4 / 3), height / (this.currentScene.height * 4 / 3))); this.activePage.style.transform = `scale(${scale})`; this.activePage.style.left = (width - this.currentScene.width * 4 / 3 * scale) / 2 + "px"; this.activePage.style.top = (height - this.currentScene.height * 4 / 3 * scale) / 2 + "px"; this.activePage.dataset.presentationScale = String(scale); }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.generation++; for (const off of this.observers.splice(0)) off(); if (this.frame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.frame); this.frame = 0; if (this.ownMedia) this.media.dispose(); else this.media.beginSlide(); this.listeners.clear(); this.fontProbes.clear(); this.fontResults = []; this.viewport.replaceChildren(); this.root.replaceChildren(); this.element.remove(); this.activePage = undefined; this.currentScene = undefined; }
}
export function mountPresentationV3Stage(container: HTMLElement, session: PresentationKernelSession, options?: PresentationV3StageOptions): PresentationV3Stage { return new PresentationV3Stage(container, session, options); }
