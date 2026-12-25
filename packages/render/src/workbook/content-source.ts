import { DEFAULT_DOCUMENT_READ_LIMITS, DocumentError, SourceStyleResolver } from "@doffi/core";
import type { WorkbookDisplayMetadata } from "@doffi/core/internal";
import { packagePath } from "../preview-package.js";
import { markViewNode } from "../view-nodes.js";
import { workbookDrawingOrientation } from "./drawing-view.js";
import type { WorkbookDrawingOrientation } from "./drawing-view.js";

export type WorkbookDrawingMetadata = Pick<WorkbookDisplayMetadata,
  "documentId" | "revision" | "workbook" | "assets" | "annotations" | "contentHtml">;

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

/** An inert index of already core-validated auxiliary HTML, never cell chunks.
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
  private readonly images = new Map<string, string>();
  private readonly active = new Set<WorkbookContentProjection>();
  private readonly themeCssClass: string;
  private disposed = false;
  constructor(private readonly document: Document, snapshot: WorkbookDrawingMetadata, contentPath = "content.html", maxNodes: number = 100_000, maxCodeUnits: number = 8 * 1024 * 1024) {
    this.version = { documentId: snapshot.documentId, revision: snapshot.revision };
    this.themeCssClass = snapshot.workbook.themeCssClass ?? "";
    if (![maxNodes, maxCodeUnits].every(value => Number.isSafeInteger(value) && value > 0)) throw new DocumentError("InvalidOperation", "Auxiliary source budgets must be positive safe integers.");
    const content = snapshot.contentHtml;
    if (!content) return;
    if (content.length > maxCodeUnits) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary HTML exceeds its source budget.");
    const template = document.createElement("template"); template.innerHTML = content;
    const candidates = template.content.querySelectorAll<HTMLElement>('[data-office-kind="workbook-content"]');
    if (candidates.length !== 1) invalid();
    const root = candidates[0]!;
    if (!root.dataset.nodeId) invalid();
    const stack = [{ node: root as Node, depth: 0 }], ids = new Set<string>(), assets = new Set(snapshot.assets.map(asset => asset.path));
    const inlineStyles = new SourceStyleResolver([], { ...DEFAULT_DOCUMENT_READ_LIMITS, maxFileBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxFileBytes, maxCodeUnits * 4), maxPackageBytes: Math.max(DEFAULT_DOCUMENT_READ_LIMITS.maxPackageBytes, maxCodeUnits * 4) });
    let count = 0;
    while (stack.length) {
      const { node, depth } = stack.pop()!;
      if (++count > maxNodes || depth > 64) throw new DocumentError("ResourceLimitExceeded", "Workbook auxiliary HTML exceeds its node or depth budget.");
      if (node.nodeType === 3) continue;
      if (node.nodeType !== 1) invalid();
      const element = node as HTMLElement, id = element.dataset.nodeId;
      if (!id || ids.has(id) || element.namespaceURI !== "http://www.w3.org/1999/xhtml" || !tags.has(element.localName)) invalid();
      ids.add(id!);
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
    const declared = new Set([...(snapshot.workbook.objects ?? []).map(object => object.nodeId), ...(snapshot.workbook.stories ?? []).map(story => story.rootNodeId)]);
    for (const node of root.childNodes) {
      if (node.nodeType === 3 && !node.textContent?.trim()) continue;
      const element = node as HTMLElement, id = element.dataset?.nodeId;
      if (node.nodeType !== 1 || !id || !declared.delete(id)) invalid();
      this.roots.set(id!, element);
    }
    if (declared.size) invalid();
    this.root = root;
  }
  private check(): void { if (this.disposed) throw new DocumentError("InvalidOperation", "This workbook auxiliary source has been disposed."); }
  orientation(nodeId: string): WorkbookDrawingOrientation { this.check(); const source = this.roots.get(nodeId); if (!source) throw new DocumentError("InvalidOperation", "A drawing source is absent."); return workbookDrawingOrientation(source); }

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
    this.root?.replaceChildren(); this.root = undefined; this.roots.clear(); this.images.clear(); this.disposed = true;
  }
}
