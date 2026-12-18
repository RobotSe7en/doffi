import { alignPresentationTableGrid, presentationTablePaint } from "./table-paint.js";
import { FontProbeCache } from "../font-probe-cache.js";
import { detectUnitlessLineHeight } from "../typography-shared.js";
import { SourceStyleResolver, DocumentError, evaluatePresentationCustomGeometry, evaluatePresentationPreset, slideMarksStyle } from "@doffi/core";
import type { PresentationCasReference, PresentationGeometry, SlideNodeView, SlideChunkView, SourceStyleNode } from "@doffi/core";
import { createDrawingGeometryView } from "../drawing-geometry.js";
import { renderChart } from "../presentation/chart.js";
import { resolveConnector } from "../presentation/connectors.js";
import { decorateDrawingLists, decorateLists, textTransform } from "../presentation/text.js";
import { PresentationTypography } from "../presentation/typography.js";
import { officeFontSegments } from "../font-scripts.js";
import { collectDocumentFontNames, loadWordWebFonts, resolvePreviewFontsInScope } from "../fonts.js";
import type { WordWebFont } from "../fonts.js";
import { svgElement } from "../drawing/svg.js";
import { svgFill, resolvedColor } from "../drawing/appearance.js";
import type { PresentationMediaScheduler } from "./media-scheduler.js";
import { viewNodeRole } from "../view-nodes.js";
import { fitPresentationV3Text } from "./text-layout.js";
import type { PresentationV3Scene, PresentationV3SceneObject } from "./scene.js";

export const PRESENTATION_V3_BASE_CSS = `:host{display:block;position:relative;width:100%;height:100%;min-height:240px;background:#e6e8ed;overflow:hidden;color:#111}*{box-sizing:border-box}.presentation-v3-viewport{position:absolute;inset:0;overflow:hidden}.presentation-v3-slide{position:absolute;transform-origin:0 0;background:white;overflow:hidden;isolation:isolate}.presentation-v3-object{position:absolute;box-sizing:border-box;margin:0;padding:0;transform-origin:50% 50%}.presentation-v3-text{position:absolute;display:flex;flex-direction:column;white-space:pre-wrap;overflow-wrap:anywhere}.presentation-v3-text p,.presentation-v3-text li{margin:0;flex-shrink:0}.presentation-v3-text>p:first-child,td>p:first-child,th>p:first-child{margin-top:0!important}.presentation-v3-text>p:last-child,td>p:last-child,th>p:last-child{margin-bottom:0!important}.presentation-v3-text ul,.presentation-v3-text ol{list-style:none;margin:0;padding:0;flex-shrink:0}.presentation-v3-slide [data-office-script]{-webkit-font-smoothing:antialiased}.presentation-v3-slide img{max-width:100%;max-height:100%}.presentation-v3-comments{position:absolute;inset:0;pointer-events:none}.presentation-v3-comment{position:absolute;width:18px;height:18px;border-radius:50%;background:#fbbf24;color:#111;text-align:center;font:12px sans-serif;pointer-events:auto}.presentation-v3-overlay{position:absolute;inset:0;pointer-events:none}.sdk-story-label{display:none}`;

export async function loadPresentationV3Fonts(document: Document, scene: Pick<PresentationV3Scene, "view" | "sources" | "resolver">, fonts?: readonly WordWebFont[]): Promise<void> {
  if (!fonts?.length) return;
  const declarations: string[] = [];
  for (const source of scene.sources.values()) for (const [key, value] of Object.entries(scene.resolver.get(source)))
    if (key === "font-family" || /^--office-font-(?:ascii|h-ansi|east-asia|complex-script)$/.test(key)) declarations.push(key + ":" + value);
  for (const mark of scene.view.projection.marks) if (["ascii", "hAnsi", "eastAsia", "cs"].includes(mark.key) && typeof mark.value === "string") declarations.push("font-family:" + mark.value);
  await loadWordWebFonts(document, fonts, collectDocumentFontNames({ html: "", styles: [{ css: declarations.join(";") }] }));
}
export interface PresentationV3SlidePaintOptions {
  readonly assets: Readonly<Record<string, PresentationCasReference>>;
  readonly media: PresentationMediaScheduler;
  readonly generation: number;
  readonly observeMedia: (work: Promise<unknown>, element: HTMLElement) => void;
  readonly insertBefore?: Node;
  readonly includeComments?: boolean;
  readonly svgPrefix?: string;
}
/** The active stage and complete print output use this same inert slide painter. */
export function paintPresentationV3Slide(page: HTMLElement, scene: PresentationV3Scene, options: PresentationV3SlidePaintOptions): () => void {
  const painter = new SlidePainter(page, options);
  painter.paint(scene);
  // The stage and print paths resolve hosted font aliases in one pass. Fit
  // the boxes afterwards, just as the active text input does on reconciliation.
  return () => painter.finishTextLayout();
}
class SlidePainter {
  private svgSerial = 0;
  private readonly textLayouts: (() => void)[] = [];
  private readonly prefix: string;
  constructor(private readonly page: HTMLElement, private readonly options: PresentationV3SlidePaintOptions) { this.prefix = options.svgPrefix ?? "v3-"; }
  paint(scene: PresentationV3Scene): void {
    const page = this.page, generation = this.options.generation;
    if (scene.view.chartCss) {
      const rules=page.ownerDocument.createElement("style");
      rules.textContent=scene.view.chartCss;
      page.insertBefore(rules, this.options.insertBefore ?? null);
    }
    this.applyStyle(page, scene.source, scene);
    // Transparent source defaults reveal a white slide sheet, not the host desk.
    if (!page.style.backgroundColor || page.style.backgroundColor === "transparent" || /^rgba\([^)]*,\s*0(?:\.0+)?\)$/.test(page.style.backgroundColor)) page.style.backgroundColor = "white";
    page.style.width = scene.width + "pt"; page.style.height = scene.height + "pt";
    this.paintBackground(page, scene, generation);
    for (const object of scene.objects) this.paintObject(page, object, scene, generation);
    if (this.options.includeComments !== false) this.paintComments(page, scene);
    const objects = new Map<string, PresentationV3SceneObject["definition"]>();
    const collect = (object: PresentationV3SceneObject): void => { objects.set(object.definition.nodeId, object.definition); object.children.forEach(collect); }; scene.objects.forEach(collect);
    for (const object of scene.objects) if (object.definition.kind === "connector") {
      const node = [...page.querySelectorAll<HTMLElement>("[data-presentation-object]")].find(node => node.dataset.nodeId === object.node.nodeId);
      if (node) resolveConnector(node, object.definition, objects);
    }
  }
  finishTextLayout(): void {
    for (const layout of this.textLayouts) layout();
    decorateLists(this.page, () => {});
  }
  private applyStyle(element: HTMLElement, source: SourceStyleNode, scene: PresentationV3Scene): void { for (const [key, value] of Object.entries(scene.resolver.get(source))) element.style.setProperty(key, value); }
  private paintBackground(page: HTMLElement, scene: PresentationV3Scene, generation: number): void {
    const computed = page.ownerDocument.defaultView!.getComputedStyle(page), kind = computed.getPropertyValue("--office-fill-kind").trim();
    if (kind === "solid") page.style.backgroundColor = resolvedColor(page.ownerDocument, computed, "--office-fill", "white");
    if (kind === "linear") { const svg = svgElement(page.ownerDocument, "svg", { width: "100%", height: "100%", viewBox: `0 0 ${scene.width} ${scene.height}` }); svg.style.cssText = "position:absolute;inset:0;pointer-events:none"; svg.append(svgElement(page.ownerDocument, "rect", { width: scene.width, height: scene.height, fill: svgFill(page.ownerDocument, computed, svg, this.prefix + "background", { x: 0, y: 0, width: scene.width, height: scene.height }) })); page.prepend(svg); }
    if (kind === "image") {
      const background = scene.background;
      if (background) { const image = page.ownerDocument.createElement("img"); image.dataset.presentationBackground = "true"; image.style.cssText = "position:absolute;inset:0;width:100%;height:100%"; page.prepend(image); this.options.observeMedia(this.options.media.attachImage(image, background, generation), image); }
    }
  }
  private sourceNode(node: SlideNodeView, scene: PresentationV3Scene): Node { return presentationSourceNode(this.page.ownerDocument, node, scene); }
  private paintObject(parent: HTMLElement, object: PresentationV3SceneObject, scene: PresentationV3Scene, generation: number, coordinateScale = 1): void {
    if (coordinateScale !== 1) object = { ...object, geometry: { ...object.geometry, x: object.geometry.x * coordinateScale, y: object.geometry.y * coordinateScale, width: object.geometry.width * coordinateScale, height: object.geometry.height * coordinateScale } };
    const document = parent.ownerDocument, node = document.createElement("div"), { geometry: g, definition } = object;
    this.applyStyle(node, object.source, scene);
    const insets = textInsets(node);
    for (const [name, value] of Object.entries(object.node.attributes)) if (name.startsWith("data-office-")) node.setAttribute(name, value);
    node.dataset.nodeId = object.node.nodeId; node.dataset.presentationObject = definition.kind; if (object.inherited) node.dataset.presentationInherited = "true";
    node.dataset.presentationCoordinateScale = String(coordinateScale);
    node.classList.add("presentation-v3-object"); setObjectFrame(node, g);
    if (object.node.attributes["data-office-hidden"] === "true") node.style.visibility = "hidden";
    parent.insertBefore(node, parent === this.page ? this.options.insertBefore ?? null : null);
    if (definition.kind === "group") {
      const x = Number(object.node.attributes["data-office-child-x"] ?? 0), y = Number(object.node.attributes["data-office-child-y"] ?? 0), width = Number(object.node.attributes["data-office-child-width"] ?? g.width), height = Number(object.node.attributes["data-office-child-height"] ?? g.height);
      if (width <= 0 || height <= 0) throw new DocumentError("InvalidDocument", "Group child geometry is singular.");
      const scale = Math.max(g.width / width, g.height / height), units = scale > 16 ? scale : 1;
      const child = document.createElement("div"); child.style.cssText = `position:absolute;left:0;top:0;width:${width * units}pt;height:${height * units}pt;transform-origin:0 0;transform:scale(${g.width / (width * units)},${g.height / (height * units)}) translate(${-x * units}pt,${-y * units}pt)`; node.append(child);
      object.children.forEach(object => this.paintObject(child, object, scene, generation, units)); return;
    }
    const imageNode = (function findImage(node: SlideNodeView): SlideNodeView | undefined { return node.tagName === "img" ? node : node.children.map(findImage).find(Boolean); })(object.node);
    const mediaRef = object.node.properties.media as unknown as PresentationCasReference | undefined, asset = (object.node.properties.asset ?? imageNode?.properties.asset) as unknown as PresentationCasReference | undefined;
    if (definition.kind === "image") {
      const ref = mediaRef ?? asset ?? this.options.assets[object.node.attributes.src ?? imageNode?.attributes.src ?? ""];
      if (!ref) { node.dataset.mediaError = "true"; return; }
      if (ref.mimeType.startsWith("video/") || ref.mimeType.startsWith("audio/")) { const media = document.createElement(ref.mimeType.startsWith("video/") ? "video" : "audio"); media.style.cssText = "width:100%;height:100%;object-fit:contain"; node.append(media); this.options.observeMedia(this.options.media.attachMedia(media, { ...ref, ...(asset?.posterSha256 ? { posterSha256: asset.posterSha256 } : {}) }, generation, imageNode?.properties.asset as unknown as PresentationCasReference | undefined), media); }
      else { const image = document.createElement("img"); const crop = (side: string) => Number(object.node.attributes["data-office-crop-" + side] ?? 0);
        const left = crop("left"), top = crop("top"), width = 1 - left - crop("right"), height = 1 - top - crop("bottom");
        if (width <= 0 || height <= 0) throw new DocumentError("InvalidDocument", "Invalid image crop.");
        node.style.overflow = "hidden";
        Object.assign(image.style, { position: "absolute", left: -100 * left / width + "%", top: -100 * top / height + "%",
          width: 100 / width + "%", height: 100 / height + "%", maxWidth: "none", maxHeight: "none", objectFit: "fill" });
        image.alt = definition.name ?? ""; image.dataset.assetSha256 = ref.sha256; node.append(image); this.options.observeMedia(this.options.media.attachImage(image, ref, generation), image); }
      return;
    }
    if (definition.kind === "chart") {
      const chart = scene.charts.find(chart => chart.chartId === definition.chartId), data = scene.dataSets.find(data => data.dataSetId === chart?.dataSetId);
      if (!chart || !data) throw new DocumentError("InvalidDocument", "The slide chart data is missing.");
      // The slide's inherited 18pt text default does not apply to chart labels.
      if (!scene.resolver.specified(object.source)["font-size"]) node.style.fontSize = "10pt";
      // The native title is a real text subtree. Keep its source runs and
      // reserve the same plot and legend space as the shared PPT renderer.
      for (const child of object.node.children) node.append(this.sourceNode(child, scene));
      const chartStyle = chart.showMajorGridlines === undefined ? chart : {
        ...chart, gridCssClass: chart.showMajorGridlines ? chart.gridCssClass ?? "presentation-grid" : "",
      };
      const chartScene = renderChart(node, chartStyle, data, g.width, g.height, this.prefix + "chart-" + ++this.svgSerial,
        () => {}, { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV });
      if (chart.roundedCorners) node.style.borderRadius = chartScene.svg.style.borderRadius = "5pt";
      node.append(chartScene.svg);
      return;
    }
    if (definition.kind === "table") {
      const table = document.createElement("table"); table.style.cssText = "width:100%;height:100%;border-collapse:collapse;table-layout:fixed;white-space:pre-wrap";
      const group = document.createElement("colgroup"); for (const width of definition.grid) { const col = document.createElement("col"); col.style.width = width + "pt"; group.append(col); } table.append(group);
      const source = object.node.children.find(n => n.tagName === "table");
      if (source && scene.sources.has(source.nodeId)) this.applyStyle(table, scene.sources.get(source.nodeId)!, scene);
      if (table.style.whiteSpace === "normal") table.style.whiteSpace = "pre-wrap";
      for (const child of source?.children ?? object.node.children) table.append(this.sourceNode(child, scene));
      const place = presentationTablePaint(document, object.node, table.rows.length, definition.grid.length);
      const positions: { cell: HTMLTableCellElement; row: number; start: number }[] = [];
      for (const row of table.rows) {
        for (const cell of row.cells) {
          const paint = place(row.rowIndex, cell.colSpan, cell.rowSpan, cell.style);
          positions.push({ cell, row: row.rowIndex, start: paint.start });
          if (!["top", "right", "bottom", "left"].some(side => cell.style.getPropertyValue("border-" + side + "-style")))
            cell.style.border = "1px solid #888";
          cell.dataset.presentationTableCell = "true";
          if (paint.emphasis) cell.style.fontWeight = "bold";
          cell.style.backgroundColor = paint.background;
          // DrawingML cells use tcPr margins. The nested txBody also carries
          // bodyPr insets for round-trip, but does not add a second text box.
          const body = cell.firstElementChild;
          if (body?.localName === "div") (body as HTMLElement).style.padding = "0";
          const direction = cell.style.getPropertyValue("--office-text-direction").trim();
          if (["eaVert", "vert", "vert270"].includes(direction)) cell.style.writingMode = direction === "vert270" ? "sideways-lr" : "vertical-rl";
          const diagonals: string[] = [];
          for (const side of ["up", "down"]) {
            const prefix = "--office-cell-border-" + side;
            if (cell.style.getPropertyValue(prefix + "-kind").trim() !== "solid") continue;
            const width = cell.style.getPropertyValue(prefix + "-width") || "1pt", color = cell.style.getPropertyValue(prefix + "-color") || "#000000";
            const line = "calc(" + width + " / 2)";
            diagonals.push("linear-gradient(to " + (side === "up" ? "bottom" : "top") + " right,transparent calc(50% - " + line + ")," + color + " 50%,transparent calc(50% + " + line + "))");
          }
          if (diagonals.length) cell.style.backgroundImage = diagonals.join(",");
        }
      }
      node.append(table);
      alignPresentationTableGrid(table, positions);
      this.decorateText(table);
      new PresentationTypography().applySyntheticBold(table);
      return;
    }
    const { preset, adjustments, geometry } = textGeometry(object);
    const computed = document.defaultView!.getComputedStyle(node);
    node.append(createDrawingGeometryView(document, computed, { preset, geometry, widthPt: g.width, heightPt: g.height, id: this.prefix + "shape-" + ++this.svgSerial, fillFallback: definition.kind === "geometry" ? "#4472c4" : "none", strokeFallback: definition.kind === "connector" ? "#111" : "none", orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV } }));
    if (definition.kind !== "connector") {
      const content = document.createElement("div"); content.className = "presentation-v3-text sdk-ppt-text"; content.dataset.presentationTextObject = object.node.nodeId;
      for (const child of object.node.children) content.append(this.sourceNode(child, scene)); node.append(content); this.decorateText(content);
      this.textLayouts.push(() => layoutTextBox(node, content, object, preset, adjustments, geometry, insets, () => this.prefix + "shape-" + ++this.svgSerial));
    }
  }
  private decorateText(content: HTMLElement): void { decoratePresentationText(content); }
  private paintComments(page: HTMLElement, scene: PresentationV3Scene): void {
    const layer = page.ownerDocument.createElement("div"); layer.className = "presentation-v3-comments"; page.append(layer);
    for (const [index, annotation] of scene.view.annotations.filter(a => a.status !== "closed").entries()) {
      const marker = page.ownerDocument.createElement("button"); marker.className = "presentation-v3-comment"; marker.type = "button"; marker.dataset.annotationId = annotation.annotationId; marker.title = annotation.body; marker.textContent = String(index + 1);
      const id = annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : annotation.range?.nodeId, object = id ? scene.objects.find(o => o.node.nodeId === id || o.node.children.some(child => child.nodeId === id)) : undefined;
      marker.style.left = (object ? (object.geometry.x + object.geometry.width) * 4 / 3 - 18 : scene.width * 4 / 3 - 22) + "px"; marker.style.top = (object ? object.geometry.y * 4 / 3 : index * 22 + 4) + "px"; layer.append(marker);
    }
  }
}

const fieldSourceText = new WeakMap<Node, string>();
/** Derived field display retains its exact cached source for native input. */
export function presentationV3FieldSourceText(node: Node): string | undefined { return fieldSourceText.get(node); }
function presentationSourceNode(document: Document, node: SlideNodeView, scene: Pick<PresentationV3Scene, "view" | "sources" | "resolver" | "slideNumber">): Node {
    if (node.tagName === "#text") {
      const fragment = document.createDocumentFragment(), from = node.from, to = node.to;
      const marks = from === undefined || to === undefined ? [] : scene.view.projection.marks.filter(m => m.from < to && m.to > from);
      const cuts = from === undefined || to === undefined ? [0, node.text?.length ?? 0] : [...new Set([from, to, ...marks.flatMap(mark => [Math.max(from, mark.from), Math.min(to, mark.to)])])].sort((a, b) => a - b);
      for (let i = 0; i + 1 < cuts.length; i++) {
        const start = cuts[i]!, end = cuts[i + 1]!, text = from === undefined ? (node.text ?? "").slice(start, end) : scene.view.projection.text.slice(start, end);
        const span = document.createElement("span"); span.dataset.presentationTextLeaf = node.nodeId; span.dataset.textFrom = String(start - (from ?? 0)); span.textContent = text;
        span.style.cssText = slideMarksStyle(marks.filter(mark => mark.from <= start && mark.to >= end));
        fragment.append(span);
      }
      return fragment;
    }
    const tag = ["script", "iframe", "object", "embed", "style", "link", "meta"].includes(node.tagName) ? "div" : node.tagName;
    const element = document.createElement(tag);
    for (const [name, value] of Object.entries(node.attributes)) if (!/^on/i.test(name) && !["src", "srcset", "href", "style", "id"].includes(name)) element.setAttribute(name, value);
    const source = scene.sources.get(node.nodeId); if (source) { for (const [key, value] of Object.entries(scene.resolver.get(source))) element.style.setProperty(key, value); }
    // Materialized CSS defaults would collapse leading and repeated spaces
    // inside a run and defeat the text body's own wrapping mode.
    if (element.style.whiteSpace === "normal") element.style.whiteSpace = "inherit";
    element.dataset.nodeId = node.nodeId;
    if (node.attributes["data-office-field"] === "slidenum" && scene.slideNumber !== undefined) {
      fieldSourceText.set(element, node.text ?? "");
      element.classList.add("sdk-field-display"); element.contentEditable = "false"; element.textContent = String(scene.slideNumber);
      return element;
    }
    for (const child of node.children) element.append(presentationSourceNode(document, child, scene));
    return element;
  }

/** One resolver and source map per loaded review page, shared by its stories/replies. */
export function createPresentationV3StoryContext(view: SlideChunkView, resolver: SourceStyleResolver): Pick<PresentationV3Scene, "view" | "sources" | "resolver"> {
  const sources = new Map<string, SourceStyleNode>();
  const article: SourceStyleNode = {tag:"article",attrs:{class:"presentation-default"},parent:undefined};
  const parent: SourceStyleNode = {tag:"section",attrs:{class:"sdk-ppt-comments"},parent:article};
  const visit = (node: SlideNodeView, owner: SourceStyleNode): void => {
    const source = {tag:node.tagName,attrs:node.attributes,parent:owner}; sources.set(node.nodeId,source);
    node.children.forEach(child=>visit(child,source));
  };
  for (const annotation of view.annotations) {
    const original = annotation.original;
    const ids = [original && "bodyNodeId" in original ? original.bodyNodeId : undefined, ...(original?.replies ?? []).map(reply=>"bodyNodeId" in reply ? reply.bodyNodeId : undefined)];
    for (const id of ids) { const root = id ? view.nodes.get(id) : undefined; if (root) visit(root,parent); }
  }
  return {view,sources,resolver};
}
/** The container must be connected before role fonts and colors are projected. */
export function paintPresentationV3Story(container: HTMLElement, scene: Pick<PresentationV3Scene, "view" | "sources" | "resolver">, nodeId: string): void {
  const root=scene.view.nodes.get(nodeId); if (!root) return;
  const story = presentationSourceNode(container.ownerDocument,root,scene) as HTMLElement;
  container.append(story); decoratePresentationText(story,false);
}

function decoratePresentationText(content: HTMLElement, typographyEnabled = true): void {
    const document = content.ownerDocument, view = document.defaultView!, walker = document.createTreeWalker(content, view.NodeFilter.SHOW_TEXT), texts: Text[] = [];
    for (let node = walker.nextNode(); node; node = walker.nextNode()) if (node.textContent) texts.push(node as Text);
    for (const text of texts) {
      const parent = text.parentElement!, computed = view.getComputedStyle(parent), fragment = document.createDocumentFragment();
      for (const segment of officeFontSegments(text.data)) { const span = document.createElement("span"); span.dataset.officeFontRole = segment.role; span.dataset.officeScript = segment.role; span.textContent = segment.text; if (computed.getPropertyValue("--office-text-color").trim()) span.style.color = resolvedColor(document, computed, "--office-text"); const family = computed.getPropertyValue("--office-font-" + segment.role).trim(); if (family) span.style.fontFamily = family; fragment.append(span); } text.replaceWith(fragment);
    }
    if (!typographyEnabled) return;
    const typography = new PresentationTypography();
    for (const p of content.querySelectorAll<HTMLElement>("p,li")) {
      typography.prepareParagraph(p);
      const css = view.getComputedStyle(p);
      if (css.getPropertyValue("--office-hanging-punctuation").trim() === "allow-end") p.style.setProperty("hanging-punctuation", "allow-end");
      if (css.getPropertyValue("--office-ea-line-break").trim() === "false") p.style.lineBreak = "anywhere";
      if (css.getPropertyValue("--office-line-spacing-rule").trim() !== "proportional") continue;
      const ratio = detectUnitlessLineHeight(p, view, css);
      if (ratio && ratio > 0) {
        p.style.lineHeight = String(Math.round(ratio * 12000) / 10000);
        // The source resolver materializes inherited declarations on runs.
        for (const run of p.querySelectorAll<HTMLElement>("span[data-node-id]"))
          if (Number(run.style.lineHeight) === ratio) run.style.lineHeight = "inherit";
      }
    }
  }

// DrawingML bodyPr defaults, in points. An explicit zero overrides them.
function textInsets(node: HTMLElement): string[] {
  return [node.style.paddingTop || "3.6pt", node.style.paddingRight || "7.2pt", node.style.paddingBottom || "3.6pt", node.style.paddingLeft || "7.2pt"];
}
function setObjectFrame(node: HTMLElement, g: PresentationGeometry): void {
  node.style.position = "absolute"; node.style.left = g.x + "pt"; node.style.top = g.y + "pt"; node.style.width = g.width + "pt"; node.style.height = g.height + "pt"; node.style.margin = "0"; node.style.padding = "0"; node.style.transform = `rotate(${g.rotation}deg) scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1})`; node.style.transformOrigin = "50% 50%";
}
function textGeometry(object: PresentationV3SceneObject): { preset: string; adjustments: Record<string, number>; geometry: ReturnType<typeof evaluatePresentationPreset> } {
  const { definition, geometry: g } = object;
    const preset = definition.kind === "geometry" ? definition.preset : definition.kind === "connector" ? object.node.attributes["data-office-connector-preset"] ?? (definition.routing === "straight" ? "straightConnector1" : "bentConnector3") : object.inheritedShape?.preset ?? "rect";
    const adjustments: Record<string, number> = {};
    for (let source: SourceStyleNode | undefined = object.source; source; source = source.parent) {
      for (const [key, value] of Object.entries(source.attrs)) if (key.startsWith("data-office-adjust-")) adjustments[key.slice(19)] ??= Number(value);
      if (!object.inheritedShape || source.attrs["data-node-id"] === object.inheritedShape.nodeId) break;
    }
    const custom = definition.kind === "geometry" ? definition.customGeometry : object.inheritedShape?.customGeometry;
    const geometry = custom ? evaluatePresentationCustomGeometry(custom, g.width, g.height) : evaluatePresentationPreset(preset, g.width, g.height, adjustments);
  return { preset, adjustments, geometry };
}
function layoutTextBox(node: HTMLElement, content: HTMLElement, object: PresentationV3SceneObject, preset: string, adjustments: Record<string, number>, geometry: ReturnType<typeof evaluatePresentationPreset>, insets: readonly string[], nextSvgId: () => string, resetGeometry = false): void {
  const { definition, geometry: g } = object, document = node.ownerDocument, computed = document.defaultView!.getComputedStyle(node), anchor = computed.getPropertyValue("--office-text-anchor").trim() || "t", textProperties = "text" in definition ? definition.text ?? {} : {}, outline = content.style.outline;
  const place = (rect: { x: number; y: number; width: number; height: number }): void => {
    content.style.cssText = "position:absolute;" + textTransform(node, rect) + `;padding:${insets.join(" ")};justify-content:${anchor === "ctr" ? "center" : anchor === "b" ? "flex-end" : "flex-start"};white-space:${textProperties.wrap === false ? "pre" : "pre-wrap"}`;
    if (outline) content.style.outline = outline;
    const direction = computed.getPropertyValue("--office-text-direction").trim();
    if (direction === "eaVert" || direction === "vert" || textProperties.direction === "vertical") {
      content.style.writingMode = "vertical-rl"; content.style.textOrientation = direction === "vert" ? "sideways" : "mixed";
    } else if (direction === "vert270" || textProperties.direction === "vertical270") content.style.writingMode = "sideways-lr";
    if ((textProperties.columns ?? 1) > 1) {
      content.style.display = "block";
      content.style.columnCount = String(textProperties.columns);
      content.style.columnGap = (textProperties.columnSpacing ?? 0) + "pt";
    }
  };
  const resize = (width: number, height: number): void => {
    const custom = definition.kind === "geometry" ? definition.customGeometry : object.inheritedShape?.customGeometry;
    const updated = custom ? evaluatePresentationCustomGeometry(custom, width, height) : evaluatePresentationPreset(preset, width, height, adjustments);
    const replacement = createDrawingGeometryView(document, computed, { preset, geometry: updated, widthPt: width, heightPt: height, id: nextSvgId(), fillFallback: definition.kind === "geometry" ? "#4472c4" : "none", strokeFallback: "none", orientation: { rotationDegrees: g.rotation, flipH: g.flipH, flipV: g.flipV } });
    node.querySelector(":scope > svg")?.replaceWith(replacement); node.style.width = width + "pt"; node.style.height = height + "pt"; place(updated.textRect ?? { x: 0, y: 0, width, height });
  };
  place(geometry.textRect ?? { x: 0, y: 0, width: g.width, height: g.height }); if (resetGeometry) resize(g.width, g.height);
  fitPresentationV3Text(content, textProperties, { width: g.width, height: g.height, anchor, rotated: g.rotation !== 0 || g.flipH || g.flipV, resize });
}
let nextInputShapeId = 0;
/** Ownership is carried by the renderer's WeakMap, never copied source attributes. */
export function isPresentationV3GeneratedNode(node: Node): boolean { return viewNodeRole(node) === "remove"; }
const textProbes = new WeakMap<HTMLElement, FontProbeCache>();
/** Reconcile one active input surface with the slide/print text and box layout. */
export function renderPresentationV3TextContent(content: HTMLElement, scene: PresentationV3Scene, node: SlideNodeView): void {
  const find = (objects: readonly PresentationV3SceneObject[]): PresentationV3SceneObject | undefined => { for (const object of objects) { if (object.node.nodeId === node.nodeId) return object; const child = find(object.children); if (child) return child; } return undefined; };
  const rawObject = find(scene.objects), frame = rawObject ? content.closest<HTMLElement>("[data-presentation-object]") : null, units = Number(frame?.dataset.presentationCoordinateScale ?? 1);
  const object = rawObject && units !== 1 ? { ...rawObject, geometry: { ...rawObject.geometry, x: rawObject.geometry.x * units, y: rawObject.geometry.y * units, width: rawObject.geometry.width * units, height: rawObject.geometry.height * units } } : rawObject;
  let insets: string[] = [], resetGeometry = false;
  if (object && frame) {
    resetGeometry = parseFloat(frame.style.width) !== object.geometry.width || parseFloat(frame.style.height) !== object.geometry.height;
    frame.style.cssText = ""; for (const [key, value] of Object.entries(scene.resolver.get(object.source))) frame.style.setProperty(key, value);
    insets = textInsets(frame); setObjectFrame(frame, object.geometry);
    if (object.node.attributes["data-office-hidden"] === "true") frame.style.visibility = "hidden";
  }
  content.replaceChildren(...node.children.map(child => presentationSourceNode(content.ownerDocument, child, scene))); decoratePresentationText(content);
  // Reconciliation replaced only this input subtree. Reapply role choices
  // without invalidating the entire slide or changing the authored fonts.
  let probes = textProbes.get(content);
  if (!probes) textProbes.set(content, probes = new FontProbeCache());
  resolvePreviewFontsInScope(content.ownerDocument, content, "[data-office-font-role]", probes);
  if (object && frame) { const { preset, adjustments, geometry } = textGeometry(object); layoutTextBox(frame, content, object, preset, adjustments, geometry, insets, () => "v3-input-shape-" + ++nextInputShapeId, resetGeometry); }
  decorateDrawingLists(content, () => {});
}
