import { presentationSlideSurface } from "@doffi/core";
import { DocumentError, SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS, readPresentationGeometry, matchPresentationPlaceholder } from "@doffi/core";
import type { DeepReadonly, PresentationCasReference, PresentationGeometry, PresentationMetadata, PresentationObject, PresentationStyles, PresentationSourceNode, SlideChunkView, SlideNodeView, SourceStyleNode } from "@doffi/core";

export interface PresentationV3SceneObject {
  readonly definition: DeepReadonly<PresentationObject>;
  readonly inheritedShape?: Extract<DeepReadonly<PresentationObject>, { kind: "geometry" }>;
  readonly node: SlideNodeView;
  readonly geometry: PresentationGeometry;
  readonly source: SourceStyleNode;
  readonly inherited: boolean;
  readonly children: readonly PresentationV3SceneObject[];
}
export interface PresentationV3Scene {
  readonly view: SlideChunkView;
  readonly width: number;
  readonly height: number;
  readonly slideNumber?: number;
  readonly objects: readonly PresentationV3SceneObject[];
  readonly source: SourceStyleNode;
  readonly background?: PresentationCasReference;
  readonly resolver: SourceStyleResolver;
  readonly sources: ReadonlyMap<string, SourceStyleNode>;
  readonly charts: DeepReadonly<PresentationMetadata>["charts"];
  readonly dataSets: DeepReadonly<PresentationMetadata>["dataSets"];
}
export function presentationV3Geometry(node: SlideNodeView): PresentationGeometry | undefined { return readPresentationGeometry(node.attributes); }
export function presentationV3Text(node: SlideNodeView): string { return node.text ?? node.children.map(presentationV3Text).join(""); }
function slideStyles(css: string): SourceStyleResolver {
  // An unspecified face must not report the shared resolver's Noto default
  // as a missing document font on hosts that use another system font.
  return new SourceStyleResolver([css], DEFAULT_DOCUMENT_READ_LIMITS, new Set(), { initial: { "font-family": "sans-serif" } });
}
/** A small view model built only from one slide plus immutable shared definitions.
 * It never assembles a document package or creates an alternative editing model. */
export class PresentationV3SceneBuilder {
  private readonly templates = new Map<string, SlideNodeView>();
  private readonly templateSources = new Map<string, SourceStyleNode>();
  resolver: SourceStyleResolver;
  private currentStyles: PresentationStyles;
  constructor(readonly styles: PresentationStyles) {
    this.currentStyles = styles;
    this.resolver = slideStyles(styles.themeCss);
    this.rebuildTemplates(styles);
  }
  private rebuildTemplates(styles: PresentationStyles): void {
    this.templates.clear(); this.templateSources.clear();
    let serial = 0;
    const visit = (node: PresentationSourceNode, parentId: string | null, parent: SourceStyleNode | undefined): SlideNodeView | undefined => {
      if (node.kind === "slide-slot") return undefined;
      if (node.kind === "text") return { nodeId: "v3-shared-text-" + serial++, sourceIdentity: false, tagName: "#text", attributes: {}, properties: {}, parentId, children: [], text: node.text };
      const id = node.attributes["data-node-id"] ?? "v3-shared-" + serial++, source: SourceStyleNode = { tag: node.tagName, attrs: node.attributes, parent };
      const view: SlideNodeView = { nodeId: id, sourceIdentity: !!node.attributes["data-node-id"], tagName: node.tagName, attributes: node.attributes, properties: {}, parentId,
        children: node.children.map(child => visit(child, id, source)).filter((n): n is SlideNodeView => !!n) };
      this.templates.set(id, view); this.templateSources.set(id, source); return view;
    };
    visit(styles.presentation.shell, null, undefined);
  }
  build(view: SlideChunkView, styles: PresentationStyles = this.currentStyles): PresentationV3Scene {
    if (styles !== this.currentStyles) {
      if (styles.themeCss !== this.currentStyles.themeCss) this.resolver = slideStyles(styles.themeCss);
      if (styles.presentation.shell !== this.currentStyles.presentation.shell) this.rebuildTemplates(styles);
      this.currentStyles = styles;
    }
    const metadata = this.currentStyles.presentation.metadata.presentation, layout = metadata.layouts.find(l => l.layoutId === view.descriptor.slide.layoutId), master = metadata.masters.find(m => m.masterId === layout?.masterId);
    if (!layout || !master) throw new DocumentError("InvalidDocument", "The slide layout or master is missing.");
    const theme = metadata.themes.find(t => t.themeId === master.themeId), masterNode = this.templates.get(master.rootNodeId), layoutNode = this.templates.get(layout.rootNodeId), rawSlide = view.nodes.get(view.descriptor.rootNodeId), slideNode = rawSlide && presentationSlideSurface(styles, view.chunkId, rawSlide);
    if (!masterNode || !layoutNode || !slideNode) throw new DocumentError("InvalidDocument", "The slide source definitions are missing.");
    const objects = new Map([...metadata.objects, ...view.objects].map(o => [o.nodeId, o])), sources = new Map<string, SourceStyleNode>();
    const withTheme = (node: SlideNodeView): Readonly<Record<string, string>> => ({ ...node.attributes, class: [node.attributes.class, theme?.cssClass].filter(Boolean).join(" ") });
    const masterSource: SourceStyleNode = { tag: masterNode.tagName, attrs: withTheme(masterNode), parent: this.templateSources.get(master.rootNodeId)?.parent };
    const layoutSource: SourceStyleNode = { tag: layoutNode.tagName, attrs: layoutNode.attributes, parent: masterSource };
    const rootSource: SourceStyleNode = { tag: slideNode.tagName, attrs: slideNode.attributes, parent: layoutSource };
    sources.set(slideNode.nodeId, rootSource);
    const surface = (node: SlideNodeView) => node.children.filter(n => objects.has(n.nodeId));
    const prototype = (parent: SlideNodeView, definition: DeepReadonly<PresentationObject>, kind: "master" | "layout") => definition.placeholder ? matchPresentationPlaceholder(surface(parent), definition.placeholder, candidate => objects.get(candidate.nodeId)?.placeholder, kind) : undefined;
    const build = (node: SlideNodeView, inherited: boolean, parentSource: SourceStyleNode, chain: readonly SlideNodeView[] = []): PresentationV3SceneObject => {
      let definition = objects.get(node.nodeId);
      if (!definition) throw new DocumentError("InvalidDocument", "The slide object is missing its typed definition.");
      if (definition.kind === "text" || definition.kind === "geometry") {
        const inheritedText = Object.assign({}, ...chain.map(prototype => { const entry = objects.get(prototype.nodeId); return entry && "text" in entry ? entry.text ?? {} : {}; }));
        definition = { ...definition, text: { ...inheritedText, ...definition.text } };
      }
      let current = parentSource;
      for (const proto of chain) current = { tag: proto.tagName, attrs: proto.attributes, parent: current };
      const source: SourceStyleNode = { tag: node.tagName, attrs: node.attributes, parent: current };
      sources.set(node.nodeId, source);
      const candidates = [...chain, node].map(presentationV3Geometry), geometry = [...candidates].reverse().find((g): g is PresentationGeometry => !!g);
      if (!geometry) throw new DocumentError("InvalidDocument", "The slide object has no resolved geometry.");
      const addSources = (child: SlideNodeView, parent: SourceStyleNode): void => {
        if (child.tagName === "#text") return;
        let inheritedSource = parent;
        if (child.tagName === "p" || child.tagName === "li") {
          const role = definition.placeholder?.type, style = role === "title" || role === "ctrTitle" ? master.titleStyle : role === "body" ? master.bodyStyle : master.otherStyle;
          const level = child.attributes["data-office-level"] ?? "0";
          if (style) inheritedSource = { tag: "p", attrs: { class: style + " " + style + "-level-" + level }, parent };
          // Free text boxes take the deck's per-level face before the master
          // fallback. Table entries and shape font references stay independent.
          if (definition.kind === "text" && !definition.placeholder)
            inheritedSource = { tag: "p", attrs: { class: "presentation-default presentation-default-level-" + level }, parent: inheritedSource };
        }
        const styleNode: SourceStyleNode = { tag: child.tagName, attrs: child.attributes, parent: inheritedSource }; sources.set(child.nodeId, styleNode);
        child.children.forEach(c => addSources(c, styleNode));
      };
      node.children.forEach(child => addSources(child, source));
      const children = definition.kind === "group" ? node.children.filter(c => objects.has(c.nodeId)).map(child => build(child, inherited, source)) : [];
      const inheritedShape = definition.kind === "text" && definition.placeholder
        ? [...chain].reverse().map(proto => objects.get(proto.nodeId)).find(item => item?.kind === "geometry") : undefined;
      const effective = definition.kind === "text" || definition.kind === "geometry" ? {
        ...definition,
        text: Object.assign({}, ...chain.map(n => objects.get(n.nodeId)).map(o => o && "text" in o ? o.text : undefined), definition.text),
      } : definition;
      return { definition: effective, node, source, geometry, inherited, children, ...(inheritedShape?.kind === "geometry" ? { inheritedShape } : {}) };
    };
    const inherited: PresentationV3SceneObject[] = [];
    if (view.descriptor.slide.showMasterShapes !== false) {
      const prototypes = [...(layout.showMasterShapes === false ? [] : surface(masterNode)), ...surface(layoutNode)];
      for (const node of prototypes) {
        const definition = objects.get(node.nodeId)!, placeholder = definition.placeholder;
        if (placeholder) {
          if (!["ftr", "hdr", "dt", "sldNum"].includes(placeholder.type)) continue;
          if (surface(slideNode).some(n => objects.get(n.nodeId)?.placeholder?.type === placeholder.type)) continue;
          const field = ({ ftr: "footer", hdr: "header", dt: "date", sldNum: "slide-number" } as Record<string, string>)[placeholder.type];
          const setting = slideNode.attributes["data-office-show-" + field] ?? layoutNode.attributes["data-office-show-" + field] ?? masterNode.attributes["data-office-show-" + field];
          if (setting !== "true") continue;
          if (node.parentId === master.rootNodeId && surface(layoutNode).some(n => objects.get(n.nodeId)?.placeholder?.type === placeholder.type)) continue;
        }
        inherited.push(build(node, true, rootSource, node.parentId === layout.rootNodeId ? [prototype(masterNode, definition, "master")].filter((n): n is SlideNodeView => !!n) : []));
      }
    }
    const explicit = styles.backgrounds?.has(view.chunkId) || styles.backgrounds?.has("*");
    const backgroundNode = (explicit ? [slideNode] : [slideNode, layoutNode, masterNode]).map(surface => surface.children.find(child => child.tagName === "img" && child.attributes["data-office-background-image"] === "true")).find((node): node is SlideNodeView => !!node);
    const background = backgroundNode ? backgroundNode.properties.asset as unknown as PresentationCasReference | undefined ?? this.currentStyles.presentation.assets[backgroundNode.attributes.src ?? ""] : undefined;
    const own = surface(slideNode).map(node => { const definition = objects.get(node.nodeId)!; return build(node, false, rootSource,
      [prototype(masterNode, definition, "master"), prototype(layoutNode, definition, "layout")].filter((n): n is SlideNodeView => !!n)); });
    const ordered = this.currentStyles.presentation.slides.filter(slide => !slide.deleted).slice().sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.chunkId.localeCompare(b.chunkId));
    const slideNumber = (metadata.firstSlideNumber ?? 1) + ordered.findIndex(slide => slide.chunkId === view.chunkId);
    // Share the compiled theme, but charge inline CSS only to this scene.
    return { view, width: metadata.size.width, height: metadata.size.height, slideNumber, objects: [...inherited, ...own], source: rootSource, ...(background ? { background } : {}), resolver: this.resolver.fork(), sources,
      charts: [...metadata.charts, ...(view.records.charts as unknown as PresentationMetadata["charts"] ?? [])], dataSets: [...metadata.dataSets, ...(view.records.dataSets as unknown as PresentationMetadata["dataSets"] ?? [])] };
  }
}
