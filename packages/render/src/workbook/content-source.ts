import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError, SourceStyleResolver, evaluatePresentationPreset, resolveWorkbookCommentMention } from "@doffi/core";
import { workbookDrawingClasses, type WorkbookDisplayMetadata } from "@doffi/core/internal";
import { packagePath } from "../preview-package.js";
import { markViewNode } from "../view-nodes.js";
import { workbookDrawingOrientation } from "./drawing-view.js";
import type { WorkbookDrawingOrientation } from "./drawing-view.js";

export type WorkbookDrawingMetadata = Pick<WorkbookDisplayMetadata,
  "documentId" | "revision" | "workbook" | "assets" | "annotations" | "contentHtml" | "themeCss">;

export interface WorkbookContentProjection {
  readonly nodes: number;
  readonly assets: readonly { readonly nodeId: string; readonly path: string }[];
  get(nodeId: string): HTMLElement | undefined;
  order(nodeId: string): number;
  release(nodeId: string): void;
  dispose(): void;
}
const tags = new Set(["article", "section", "div", "p", "span", "strong", "em", "u", "s", "sub", "sup", "br", "img"]);
const globals = new Set(["id", "class", "title", "lang", "dir", "style"]);
const imageAttributes = new Set(["src", "alt", "width", "height"]);
function invalid(): never { throw new DocumentError("InvalidDocument", "Workbook auxiliary HTML does not match its validated source structure."); }

function admitDrawing(element: HTMLElement, object: NonNullable<WorkbookDrawingMetadata["workbook"]["objects"]>[number],
  titles: ReadonlySet<string> | undefined): void {
  const adjustments: Record<string, number> = {};
  for (const { name, value } of element.attributes) {
    if (!name.startsWith("data-office-") || ["data-office-kind", "data-office-alt", "data-office-rotation",
      "data-office-flip-h", "data-office-flip-v", "data-office-hidden"].includes(name)) continue;
    if (object.kind === "image" && name === "data-office-image-rotate-with-shape") {
      if (!["true", "false"].includes(value)) invalid();
    } else if (object.kind === "image" && /^data-office-crop-(left|right|top|bottom)$/.test(name)) {
      if (!/^-?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value) || !(Number(value) >= 0 && Number(value) < 1)) invalid();
    } else if ((object.kind === "geometry" || object.kind === "text") && /^data-office-adjust-[a-z][a-z0-9]*$/.test(name)) {
      if (!/^-?\d+$/.test(value) || !Number.isSafeInteger(Number(value))) invalid();
      adjustments[name.slice("data-office-adjust-".length)] = Number(value);
    } else invalid();
  }
  if (object.kind === "image") {
    const crop = (side: string) => Number(element.getAttribute("data-office-crop-" + side));
    if (element.children.length !== 1 || element.firstElementChild?.localName !== "img" ||
      crop("left") + crop("right") >= 1 || crop("top") + crop("bottom") >= 1) invalid();
  } else if (object.kind === "chart") {
    if (element.children.length !== titles?.size) invalid();
    for (const title of element.children) if (title.localName !== "div" || !titles.has(title.getAttribute("data-node-id")!) ||
      [...title.childNodes].some(node => node.nodeType === 3 ? !!node.textContent?.trim() : (node as Element).localName !== "p")) invalid();
  } else {
    if (object.text && !element.children.length || [...element.children].some(node => node.localName !== "p")) invalid();
    evaluatePresentationPreset(object.kind === "geometry" ? object.preset : "rect", 100, 100, adjustments);
  }
}

function admitMentions(snapshot: WorkbookDrawingMetadata, nodes: ReadonlyMap<string, HTMLElement>): void {
  const annotations = new Map(snapshot.annotations.map(annotation => [annotation.annotationId, annotation]));
  for (const comment of snapshot.workbook.comments ?? []) {
    if (comment.format !== "modern" || comment.recoveryReasons?.includes("invalid-mention-range")) continue;
    const annotation = annotations.get(comment.annotationId)!;
    const check = (body: { instruction?: string | undefined; bodyNodeId?: string | undefined }, mentions: typeof comment.mentions) => {
      if (!mentions?.length) return;
      const read = (node: Node): string => node.nodeType === 3 ? node.textContent! :
        node.nodeName === "BR" ? "\n" : [...node.childNodes].map(read).join("");
      const text = body.instruction ?? (body.bodyNodeId && read(nodes.get(body.bodyNodeId)!));
      if (text === undefined || mentions.some(mention => !resolveWorkbookCommentMention(text, mention))) invalid();
    };
    check(annotation, comment.mentions);
    const replies = new Map(annotation.replies?.map(reply => [reply.replyId, reply]));
    for (const reply of comment.replies) check(replies.get(reply.replyId)!, reply.mentions);
  }
}

/** Admit the drawing and comment HTML in an inert template.
 * Strip image URLs while nodes still belong to the template document, before
 * cloning/adoption can start a fetch. Source CSS is core's resource-free CSS;
 * the owning preview surface supplies that validated stylesheet separately.
 * Only requested object/story subtrees are connected for CSS measurement. */
export class WorkbookContentSources {
  private version: Readonly<{ documentId: string; revision: number }>;
  get identity(): Readonly<{ documentId: string; revision: number }> { return this.version; }
  setRevision(revision: number): void { this.check(); this.version = { documentId: this.version.documentId, revision }; }
  private root: HTMLElement | undefined;
  private readonly roots = new Map<string, HTMLElement>();
  private readonly orientations = new Map<string, WorkbookDrawingOrientation>();
  private readonly images = new Map<string, string>();
  private readonly active = new Set<WorkbookContentProjection>();
  private readonly themeCssClass: string;
  private disposed = false;
  constructor(private readonly document: Document, snapshot: WorkbookDrawingMetadata, contentPath = "content.html", maxNodes: number = 100_000, maxCodeUnits: number = 8 * 1024 * 1024) {
    this.version = { documentId: snapshot.documentId, revision: snapshot.revision };
    this.themeCssClass = snapshot.workbook.themeCssClass ?? "";
    if (![maxNodes, maxCodeUnits].every(value => Number.isSafeInteger(value) && value > 0)) throw new DocumentError("InvalidOperation", "Auxiliary source budgets must be positive safe integers.");
    const content = snapshot.contentHtml;
    const { objects = [], stories = [], charts = [], objectHyperlinks = [] } = snapshot.workbook;
    if (!content) {
      if (objects.length || stories.length || objectHyperlinks.length) invalid();
      return;
    }
    const classes = workbookDrawingClasses(snapshot.themeCss);
    const nodes = new Map<string, HTMLElement>();
    if (content.length > maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary HTML exceeds its source budget.");
    const template = document.createElement("template"); template.innerHTML = content;
    const candidates = template.content.querySelectorAll<HTMLElement>('[data-office-kind="workbook-content"]');
    if (candidates.length !== 1) invalid();
    const root = candidates[0]!;
    if (!root.dataset.nodeId || root.parentElement || root.dataset.officeStory !== undefined ||
      !["section", "article", "div"].includes(root.localName)) invalid();
    for (const sibling of template.content.childNodes) {
      if (sibling === root || sibling.nodeType === 3 && !sibling.textContent?.trim()) continue;
      const element = sibling as HTMLElement;
      if (element.localName === "meta" && element.attributes.length === 1 && element.getAttribute("charset")?.toLowerCase() === "utf-8") continue;
      if (element.localName !== "link" || element.attributes.length !== 2 || element.getAttribute("rel") !== "stylesheet" || element.getAttribute("href") !== "styles.css") invalid();
    }
    const owners = new Map(objects.map(object => [object.nodeId, object]));
    const stack = [{ node: root as Node, depth: 0 }], domIds = new Set<string>(), assets = new Set(snapshot.assets.map(asset => asset.path));
    const inlineStyles = new SourceStyleResolver([], { ...DEFAULT_DOCUMENT_READ_LIMITS, maxFileBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxFileBytes, maxCodeUnits * 4), maxPackageBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxPackageBytes, maxCodeUnits * 4) });
    let count = 0;
    while (stack.length) {
      const { node, depth } = stack.pop()!;
      if (++count > maxNodes || depth > 64) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary HTML exceeds its node or depth budget.");
      if (node.nodeType === 3) continue;
      if (node.nodeType !== 1) invalid();
      const element = node as HTMLElement, id = element.dataset.nodeId;
      if (!id || nodes.has(id) || element.namespaceURI !== "http://www.w3.org/1999/xhtml" || !tags.has(element.localName)) invalid();
      nodes.set(id, element);
      if (element.id && domIds.has(element.id)) invalid();
      if (element.id) domIds.add(element.id);
      for (const name of element.classList) if (!classes.has(name)) invalid();
      const end = element.dataset.officeEndStyle;
      if (end !== undefined && (element.localName !== "p" || !classes.has(end))) invalid();
      if (element !== root && element.parentElement !== root) {
        const parent = element.parentElement!, owner = owners.get(parent.dataset.nodeId!);
        if (element.dataset.officeKind !== undefined || element.dataset.officeStory !== undefined ||
          element.localName === "section" || element.localName === "article" ||
          element.localName === "img" && owner?.kind !== "image" ||
          element.localName === "div" && owner?.kind !== "chart" ||
          element.localName === "p" && parent.localName !== "div" && parent.localName !== "section") invalid();
      }
      for (const attribute of element.attributes) if (attribute.namespaceURI || !globals.has(attribute.name) && !/^(?:data-[a-z0-9-]+|aria-[a-z-]+)$/.test(attribute.name) && !(element.localName === "img" && imageAttributes.has(attribute.name))) invalid();
      // A host may supply chunk bytes directly. Admit inline CSS before any
      // source subtree becomes connected, including escaped URL functions.
      const style = element.getAttribute("style"); if (style) inlineStyles.specified({ tag: element.localName, attrs: { style }, parent: undefined });
      if (element.localName === "img") {
        const src = element.getAttribute("src"); if (!src) invalid();
        let path: string;
        try { path = packagePath(src!, contentPath); } catch { return invalid(); }
        if (!assets.has(path)) invalid();
        this.images.set(id!, path); element.removeAttribute("src");
      }
      for (const child of [...node.childNodes].reverse()) stack.push({ node: child, depth: depth + 1 });
    }
    const bodies = new Set(stories.map(story => story.rootNodeId));
    const titles = new Map(charts.map(chart => [chart.nodeId, new Set([chart.titleNodeId,
      chart.categoryAxisTitle?.nodeId, chart.valueAxisTitle?.nodeId].filter(id => id !== undefined))]));
    for (const node of root.childNodes) {
      if (node.nodeType === 3 && !node.textContent?.trim()) continue;
      const element = node as HTMLElement, id = element.dataset?.nodeId;
      if (!id) invalid();
      const object = owners.get(id);
      if (object) {
        if (element.localName !== "div" || element.dataset.officeKind !== object.kind || element.dataset.officeStory !== undefined ||
          [...element.childNodes].some(child => child.nodeType === 3 && child.textContent?.trim())) invalid();
        admitDrawing(element, object, titles.get(id));
        this.orientations.set(id, workbookDrawingOrientation(element));
      } else if (!bodies.has(id) || element.localName !== "section" || element.dataset.officeKind !== "comment" ||
        element.dataset.officeStory !== "comment") invalid();
      this.roots.set(id, element);
    }
    if (this.roots.size !== objects.length + stories.length) invalid();
    const links = new Set<string>();
    for (const link of objectHyperlinks) {
      let element = nodes.get(link.nodeId);
      while (element && element.parentElement !== root) element = element.parentElement ?? undefined;
      if (!element || !owners.has(element.dataset.nodeId!) || links.has(link.nodeId)) invalid();
      links.add(link.nodeId);
    }
    admitMentions(snapshot, nodes);
    this.root = root;
  }
  private check(): void { if (this.disposed) throw new DocumentError("InvalidOperation", "This workbook auxiliary source has been disposed."); }
  orientation(nodeId: string): WorkbookDrawingOrientation { this.check(); const orientation = this.orientations.get(nodeId); if (!orientation) throw new DocumentError("InvalidOperation", "A drawing source is absent."); return orientation; }

  project(scope: HTMLElement, rootIds: readonly string[], maxNodes = 50_000, lazy = false): WorkbookContentProjection {
    this.check();
    if (!scope.isConnected || scope.ownerDocument !== this.document || !this.document.defaultView || !Number.isSafeInteger(maxNodes) || maxNodes < 1) throw new DocumentError("InvalidOperation", "Auxiliary measurement requires a connected source surface and a positive node budget.");
    if (rootIds.length > 5000) throw new DocumentError("ResourceLimitExceeded", "An auxiliary projection exceeds its root budget.");
    const selected = new Set(rootIds);
    if (selected.size !== rootIds.length || rootIds.some(id => !this.roots.has(id))) throw new DocumentError("InvalidOperation", "Auxiliary projection roots must be unique declared objects or stories.");
    const wrapper = markViewNode(this.document.createElement("office-workbook-source")), byId = new Map<string, HTMLElement>(), assets: { nodeId: string; path: string }[] = [];
    wrapper.dataset.officeView = "workbook-content-measurement"; wrapper.setAttribute("aria-hidden", "true");
    wrapper.style.cssText = "position:absolute;visibility:hidden;pointer-events:none;contain:layout;overflow:hidden;left:0;top:0;width:0;height:0";
    wrapper.className = this.themeCssClass;
    const root = this.root?.cloneNode(false) as HTMLElement | undefined;
    let nodes = root ? 2 : 1;
    const retained = new Map<string, { element: HTMLElement; count: number; ids: string[] }>(), order = new Map([...this.roots.keys()].map((id, index) => [id, index]));
    const materialize = (id: string): void => {
      if (!root || retained.has(id) || !selected.has(id)) return;
      const source = this.roots.get(id)!; const stack = [source as Node]; let count = 0;
      while (stack.length) { const node = stack.pop()!; if (nodes + ++count > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary projection exceeds its node budget."); stack.push(...node.childNodes); }
      const clone = source.cloneNode(true) as HTMLElement, ids: string[] = [];
      for (const element of [clone, ...clone.querySelectorAll<HTMLElement>("[data-node-id]")]) { const nodeId = element.dataset.nodeId!; ids.push(nodeId); byId.set(nodeId, element); }
      nodes += count; retained.set(id, { element: clone, count, ids }); root.append(clone);
    };
    if (root) {
      byId.set(root.dataset.nodeId!, root); wrapper.append(root);
      // Preserve source order, regardless of selection/request order.
      for (const [id, source] of this.roots) if (selected.has(id)) {
        for (const element of [source, ...source.querySelectorAll<HTMLElement>("[data-node-id]")]) {
          const nodeId = element.dataset.nodeId!, path = this.images.get(nodeId);
          if (path) assets.push(Object.freeze({ nodeId, path }));
        }
        if (!lazy) materialize(id);
      }
    }
    if (nodes > maxNodes) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary projection exceeds its node budget.");
    let disposed = false;
    const projection: WorkbookContentProjection = Object.freeze({ get nodes() { return nodes; }, assets: Object.freeze(assets), order: (nodeId: string) => order.get(nodeId) ?? -1, release(nodeId: string) { const entry = retained.get(nodeId); if (!entry) return; entry.element.remove(); for (const id of entry.ids) byId.delete(id); nodes -= entry.count; retained.delete(nodeId); }, get(nodeId: string) {
      if (disposed) throw new DocumentError("InvalidOperation", "This workbook auxiliary projection has been disposed.");
      materialize(nodeId);
      return byId.get(nodeId);
    }, dispose: () => { if (!disposed) { disposed = true; wrapper.remove(); wrapper.replaceChildren(); byId.clear(); this.active.delete(projection); } } });
    scope.append(wrapper); this.active.add(projection); return projection;
  }
  dispose(): void {
    if (this.disposed) return;
    for (const projection of this.active) projection.dispose();
    this.root?.replaceChildren(); this.root = undefined; this.roots.clear(); this.orientations.clear(); this.images.clear(); this.disposed = true;
  }
}
