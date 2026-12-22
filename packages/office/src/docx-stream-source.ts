import { checkWordString, DocumentError, walkWordNode, walkWordSource } from "@doffi/core";
import { bodyTags, byteSize, resolveReference, structuralTags, validateHtmlAttribute } from "@doffi/core/internal";
import type { DocumentReadLimits, WordNodeView, WordProjectionOptions, WordSourceNode, WordSourceVisitor } from "@doffi/core";
import type { WordValidationIndex } from "@doffi/core/internal";
import {
  element,
  sourceText,
  type SourceElement,
  type SourceNode,
  type SourceTree,
} from "./export/source.js";
import { WordFlow } from "./docx-export.js";
import { ExportCss } from "./export/css.js";

export function invalid(message: string): never {
  throw new DocumentError("InvalidDocument", message);
}
export function limit(value: number, maximum: number): void {
  if (value > maximum) throw new DocumentError("ResourceLimitExceeded", "Word source exceeds its budget.");
}

export class SourceBudget {
  count: number = 2; // document and doctype
  bytes: number = 15;
  readonly domIds: Set<string> = new Set();
  readonly assets: Set<string> = new Set();
  constructor(readonly limits: DocumentReadLimits) {}
  check(depth: number, bytes: number): void {
    limit(++this.count, this.limits.maxNodes);
    limit(depth, this.limits.maxDepth);
    limit((this.bytes += bytes), this.limits.maxFileBytes);
  }
}

/** No parser or HTML string. A parent is a CSS ancestor, never a retained
 * back-reference from the shell to a completed block. */
export class ChunkSource implements WordSourceVisitor {
  readonly nodes: SourceNode[] = [];
  readonly byId: Map<string, SourceElement> = new Map();
  readonly elements: SourceElement[] = [];
  readonly order: SourceNode[] = [];
  private parent: SourceElement | undefined;
  private depth = 0;
  private readonly implied = new Set<SourceElement>();
  offset: number;
  readonly start: number;
  constructor(
    private readonly base: SourceElement | undefined,
    offset: number,
    private readonly budget: SourceBudget | undefined = undefined,
    private readonly resolve:
      | ((ids: readonly string[], id: string | undefined, parent: SourceElement) => void)
      | undefined = undefined,
  ) {
    this.start = this.offset = offset;
    this.parent = base;
    for (let p = base; p; p = p.parent) this.depth++;
  }
  chunks(ids: readonly string[], id?: string): void {
    if (!this.resolve || !this.parent) invalid("Unexpected nested Word chunk reference.");
    this.resolve(ids, id, this.parent);
  }
  private children(): SourceNode[] {
    return this.parent === this.base ? this.nodes : this.parent!.children;
  }
  enter(tag: string, attrs: Readonly<Record<string, string>>): void {
    if (this.parent && this.implied.has(this.parent) && tag !== "tr") this.leave("tbody");
    if (tag === "tr" && this.parent?.tag === "table") {
      this.enter("tbody", {});
      this.implied.add(this.parent);
    }
    const parent = this.parent,
      id = attrs["data-node-id"];
    if (this.budget && tag !== "#document") {
      const shell =
        !this.base &&
        ((tag === "html" && parent?.tag === "#document") ||
          ((tag === "head" || tag === "body") && parent?.tag === "html") ||
          ((tag === "link" || tag === "title" || tag === "meta") && parent?.tag === "head"));
      if (!shell && !bodyTags.has(tag)) invalid("Unsupported Word source tag.");
      if (shell ? id !== undefined : id === undefined && !structuralTags.has(tag))
        invalid("Invalid Word source identity.");
      let bytes = ["img", "br", "meta", "link"].includes(tag) ? tag.length + 2 : tag.length * 2 + 5;
      for (const name in attrs) {
        const value = attrs[name]!;
        validateHtmlAttribute(tag, name, value);
        bytes += name.length + 4 + byteSize(value, "html");
      }
      this.budget.check(this.depth, bytes);
      if (attrs.id !== undefined) {
        if (!attrs.id || this.budget.domIds.has(attrs.id)) invalid("Invalid HTML id.");
        this.budget.domIds.add(attrs.id);
      }
      if (tag === "img") {
        if (!attrs.src) invalid("A Word image requires an asset.");
        this.budget.assets.add(resolveReference(attrs.src, "content.html"));
      }
      if (
        (tag === "meta" && attrs.charset?.toLowerCase() !== "utf-8") ||
        (tag === "link" && (attrs.rel !== "stylesheet" || !attrs.href))
      )
        invalid("Invalid Word document head.");
    }
    const item: SourceElement = { tag, attrs, parent, children: [], from: this.offset, to: this.offset };
    if (id !== undefined) {
      if (!id || this.byId.has(id)) invalid("Duplicate or empty Word node identity.");
      this.byId.set(id, item);
    }
    this.children().push(item);
    this.elements.push(item);
    this.order.push(item);
    if (tag === "br" || tag === "img") this.offset++;
    this.parent = item;
    this.depth++;
  }
  leave(tag: string): void {
    if (tag === "table" && this.parent && this.implied.has(this.parent)) this.leave("tbody");
    if (!this.parent || this.parent.tag !== tag) invalid("Invalid Word source nesting.");
    this.parent.to = this.offset;
    this.parent = this.parent.parent;
    this.depth--;
  }
  text(text: string): void {
    if (!text) return;
    const parent = this.parent ?? invalid("Invalid Word text.");
    const nodes = this.children(),
      last = nodes.at(-1);
    if (last && !element(last)) {
      if (this.budget) limit((this.budget.bytes += byteSize(text, "html")), this.budget.limits.maxFileBytes);
      Object.assign(last, { text: last.text + text, to: (this.offset += text.length) });
      return;
    }
    this.budget?.check(this.depth, byteSize(text, "html"));
    const item = { parent, text, from: this.offset, to: (this.offset += text.length) };
    nodes.push(item);
    this.order.push(item);
  }
}

export function buildShell(
  shell: WordSourceNode,
  options: WordProjectionOptions,
  resolve: (
    ids: readonly string[],
    id: string | undefined,
    parent: SourceElement,
    source: ChunkSource,
  ) => void,
  budget?: SourceBudget,
): SourceTree {
  const source: ChunkSource = new ChunkSource(undefined, 0, budget, (ids, id, parent) =>
    resolve(ids, id, parent, source),
  );
  source.enter("#document", {});
  walkWordSource(shell, source, options);
  source.leave("#document");
  const root = source.elements.find(
    (item) => item.parent?.tag === "body" && item.attrs["data-office-kind"] === "document",
  );
  if (
    !root ||
    root.parent!.children.filter(element).length !== 1 ||
    !source.elements.some((n) => n.tag === "head")
  )
    invalid("Expected a Word document shell.");
  return { root, document: source.elements[0]!, elements: source.elements, byId: source.byId };
}
export function buildChunkSource(
  blocks: readonly WordNodeView[],
  parent: SourceElement,
  start: number,
  options: WordProjectionOptions,
  budget?: SourceBudget,
): ChunkSource {
  const result = new ChunkSource(parent, start, budget);
  for (const block of blocks) walkWordNode(block, result, options);
  return result;
}

/** Structural wrappers without IDs are transparent to the Word validation index. */
export function validationIndex(nodes: ReadonlyMap<string, SourceElement>): WordValidationIndex {
  // Every cell style walks to its table ancestor. Resolve that ancestor's
  // potentially thousands of row IDs once for the lifetime of this block.
  const rows = new WeakMap<SourceElement, string[]>();
  function peekNode(nodeId: string) {
    const n = nodes.get(nodeId);
    if (!n) return;
    let parent = n.parent;
    while (parent && !parent.attrs["data-node-id"]) parent = parent.parent;
    const cached = rows.get(n),
      childNodeIds: string[] = cached ?? [];
    const add = (child: SourceNode): void => {
      if (!element(child)) return;
      const id = child.attrs["data-node-id"];
      if (id && nodes.has(id)) childNodeIds.push(id);
      else child.children.forEach(add);
    };
    if (!cached) {
      n.children.forEach(add);
      if (n.tag === "table" || n.tag === "tbody") rows.set(n, childNodeIds);
    }
    return {
      nodeId,
      tagName: n.tag,
      attributes: n.attrs,
      parentNodeId: parent?.attrs["data-node-id"] ?? null,
      childNodeIds,
    };
  }
  return {
    nodeIds: () => [...nodes.keys()],
    hasNode: (id) => nodes.has(id),
    peekNode,
    getNode(id) {
      const info = peekNode(id);
      return info && { ...info, html: "", text: sourceText(nodes.get(id)!) };
    },
    isContainer: (id) => ["section", "div", "article"].includes(nodes.get(id)?.tag ?? ""),
    textOffset: (id) => nodes.get(id)?.from,
    textScope(id) {
      for (let p = nodes.get(id); p; p = p.parent)
        if (p.attrs["data-office-story"]) return p.attrs["data-node-id"];
      return undefined;
    },
  };
}

type EventSite = [number, SourceNode];
export interface Probe {
  readonly nodes: SourceNode[];
  readonly sites: EventSite[];
  readonly emitted: WeakSet<SourceNode>;
  readonly start: number;
  readonly end: number;
}

/** Keep exact selected leaves and their pre-order coordinates. Between
 * targets a single interval suffices for the disjoint-range test. */
export function probeChunk(
  source: ChunkSource,
  targets: ReadonlySet<string>,
  textTargets: ReadonlySet<string>,
  css: ExportCss,
  marker: (id: string) => boolean,
  active: boolean,
  shellAnchor = false,
): Probe {
  const flow = new WordFlow(css, marker);
  if (active) flow.markText(source.elements);
  const emitted = new WeakSet<SourceNode>(),
    sites: EventSite[] = [],
    nodes: SourceNode[] = [];
  let ordinal = -1;
  function prune(n: SourceNode, selected: boolean, text: boolean): boolean {
    const index = ++ordinal;
    if (!element(n)) {
      if (text || (active && flow.emittedText.has(n))) {
        if (selected) sites.push([index, n]);
        if (flow.emittedText.has(n)) emitted.add(n);
        return true;
      }
      return false;
    }
    const id = n.attrs["data-node-id"]!;
    text ||= textTargets.has(id);
    selected ||= text || targets.has(id);
    if (selected) sites.push([index, n]);
    const kept = n.children.filter((child) => prune(child, selected, text));
    n.children.length = 0;
    for (const child of kept) n.children.push(child);
    return (
      selected ||
      kept.length > 0 ||
      (active &&
        (n.tag === "br" ||
          n.tag === "img" ||
          !!n.attrs["data-word-drawing"] ||
          !!n.attrs["data-word-native-object"] ||
          !!n.attrs["data-word-note-reference"] ||
          !!n.attrs["data-word-equation"]))
    );
  }
  // Collapse unselected blocks, including all of a comment-free chunk.
  let gap: SourceNode | undefined;
  for (const block of source.nodes) {
    const before = sites.length;
    const keep = prune(block, shellAnchor, false);
    if (sites.length !== before) {
      nodes.push(block);
      gap = undefined;
    } else if ((keep || !active) && block.to > block.from) {
      if (gap) Object.assign(gap, { to: block.to });
      else {
        gap = { text: "", from: block.from, to: block.to, parent: block.parent! };
        nodes.push(gap);
        emitted.add(gap);
      }
    }
  }
  return { nodes, sites, emitted, start: source.start, end: source.offset };
}

export function checkStrings(value: unknown): void {
  if (typeof value === "string") checkWordString(value);
  else if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i++) checkStrings(value[i]);
  } else if (value && typeof value === "object") {
    for (const key in value)
      if (Object.prototype.hasOwnProperty.call(value, key)) checkStrings((value as Record<string, unknown>)[key]);
  }
}
