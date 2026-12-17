import type { DefaultTreeAdapterTypes } from "parse5";
import type { ContentDocumentManifest } from "../contracts/document.js";
import type {
  DeepReadonly,
  DocumentNode,
  DocumentPackage,
  DocumentReadLimits,
} from "../runtime.js";
import { DocumentError } from "../errors.js";
import { normalizeCss } from "./css.js";
import type { CssBudget } from "./css.js";
import { parseHtmlTree, serializeHtmlOuter, serializeHtmlTree } from "./html-parser.js";
import { validateImageAsset } from "./assets.js";
import { resolveReference } from "./package.js";
import { checkLimit, invalid, unsupported } from "./validation.js";
import { textPositions } from "./text.js";
import { htmlAttr, htmlTextContent, isHtmlElement } from "../internal/html-utils.js";

type Element = DefaultTreeAdapterTypes.Element;
type Node = DefaultTreeAdapterTypes.Node;
export const bodyTags: ReadonlySet<string> = new Set([
  "article",
  "section",
  "div",
  "h1",
  "h2",
  "h3",
  "h4",
  "h5",
  "h6",
  "p",
  "span",
  "strong",
  "em",
  "u",
  "s",
  "sub",
  "sup",
  "br",
  "ul",
  "ol",
  "li",
  "table",
  "thead",
  "tbody",
  "tfoot",
  "tr",
  "th",
  "td",
  "img",
  "ins",
  "del",
]);
const shellTags = new Set(["html", "head", "body", "meta", "title", "link"]);
export const supportedTags: ReadonlySet<string> = new Set([...bodyTags, ...shellTags]);
export const structuralTags: ReadonlySet<string> = new Set(["thead", "tbody", "tfoot", "br"]);
const containers = new Set(["article", "section", "div"]);
const globalAttributes = new Set(["id", "class", "title", "lang", "dir", "style"]);
const tagAttributes: Readonly<Record<string, readonly string[]>> = {
  img: ["src", "alt", "width", "height"],
  td: ["colspan", "rowspan"],
  th: ["colspan", "rowspan", "scope"],
  ol: ["start", "reversed", "type"],
  li: ["value"],
  meta: ["charset"],
  link: ["rel", "href"],
};

const isElement = isHtmlElement;
const attribute = htmlAttr;
const textContent = htmlTextContent;

export interface ParsedHtmlStats {
  readonly paragraphCount: number;
  readonly paragraphMarkIds: readonly string[];
  readonly resetTextIds: readonly string[];
  readonly imageNodeIds: readonly string[];
}

export type WordValidationIndex = Pick<ParsedHtml, "nodeIds" | "peekNode" | "getNode" | "isContainer" | "hasNode" | "textOffset" | "textScope">;

export interface ParsedHtml {
  readonly html: string;
  readonly stats?: ParsedHtmlStats | undefined;
  readonly inlineCssStyles?: ReadonlyMap<string, { readonly nodes: number; readonly uses: number }> | undefined;
  directText(nodeId: string): string | undefined;
  nodeIds(): readonly string[];
  peekNode(nodeId: string): Omit<DocumentNode, "text" | "html"> | undefined;
  getNode(nodeId: string): DocumentNode | undefined;
  hasNode(nodeId: string): boolean;
  textOffset(nodeId: string): number | undefined;
  textLength(nodeId: string): number | undefined;
  textScope(nodeId: string, from: number, to: number): string | undefined;
  isContainer(nodeId: string): boolean;
  signature(nodeId: string): string | undefined;
  readTree?: () => DefaultTreeAdapterTypes.Document;
  cloneTree?: (() => DefaultTreeAdapterTypes.Document) | undefined;
  cloneTreeWithIndex?: (() => {
    tree: DefaultTreeAdapterTypes.Document;
    index: Map<string, Element>;
  }) | undefined;
  releaseTree?: (() => void) | undefined;
}

function cloneParse5Node(
  node: DefaultTreeAdapterTypes.ChildNode,
  parent: DefaultTreeAdapterTypes.ParentNode,
  onElement?: (source: Element, clone: Element) => void,
): DefaultTreeAdapterTypes.ChildNode {
  if ("tagName" in node) {
    const childNodes: DefaultTreeAdapterTypes.ChildNode[] = [];
    const out: DefaultTreeAdapterTypes.Element = {
      nodeName: node.nodeName,
      tagName: node.tagName,
      attrs: node.attrs.map((a) => ({ name: a.name, value: a.value })),
      namespaceURI: node.namespaceURI,
      childNodes,
      parentNode: parent,
    };
    onElement?.(node, out);
    for (const child of node.childNodes) childNodes.push(cloneParse5Node(child, out, onElement));
    return out;
  }
  if (node.nodeName === "#text" && "value" in node) {
    return { nodeName: "#text", value: node.value, parentNode: parent };
  }
  if (node.nodeName === "#comment" && "data" in node) {
    return { nodeName: "#comment", data: node.data, parentNode: parent };
  }
  return { ...node, parentNode: parent };
}

function cloneParse5Document(
  tree: DefaultTreeAdapterTypes.Document,
  onElement?: (source: Element, clone: Element) => void,
): DefaultTreeAdapterTypes.Document {
  const childNodes: DefaultTreeAdapterTypes.ChildNode[] = [];
  const out: DefaultTreeAdapterTypes.Document = {
    nodeName: "#document",
    mode: tree.mode,
    childNodes,
  };
  for (const child of tree.childNodes) childNodes.push(cloneParse5Node(child, out, onElement));
  return out;
}

/** The same scriptless HTML boundary serves document bodies and bounded
 * workbook object/comment content. Cell chunks retain their compact parser. */
export interface HtmlSourceDescriptor {
  readonly kind: "document" | "presentation" | "workbook-content";
  readonly entrypoint: string;
  readonly styles: readonly string[];
  readonly assets: DeepReadonly<ContentDocumentManifest["assets"]>;
}
export function parseHtml(
  source: string,
  manifest: HtmlSourceDescriptor,
  files: DocumentPackage,
  limits: DocumentReadLimits,
  cssBudget: CssBudget,
): ParsedHtml {
  try {
    const tree = parseHtmlTree(source, limits, supportedTags);
    return buildParsedHtmlFromTree(tree, manifest, files, limits, cssBudget);
  } catch (error) {
    if (error instanceof DocumentError) throw error;
    return invalid("The HTML source could not be parsed or validated.");
  }
}

export interface InlineCssEntry {
  readonly source: string;
  readonly nodes: number;
}

interface HtmlIndexEntry {
  element: Element;
  parentId: string | null;
  children: string[];
  signature?: string;
  text?: string;
  html?: string;
  peek?: Omit<DocumentNode, "text" | "html">;
  view?: DocumentNode;
}

export interface HtmlStreamBudget {
  count: number;
  assets?: Map<string, HtmlSourceDescriptor["assets"][number]>;
  domIds: Set<string>;
  inlineStyles: Map<string, { css: string; nodes: number }>;
  start?: { node: Node; depth: number; inBody: boolean; parentId: null };
}

function documentShell(tree: DefaultTreeAdapterTypes.Document, manifest: HtmlSourceDescriptor) {
  const html = tree.childNodes.find((node) => isElement(node) && node.tagName === "html") as
    | Element
    | undefined;
  const head = html?.childNodes.find((node) => isElement(node) && node.tagName === "head") as
    | Element
    | undefined;
  const body = html?.childNodes.find((node) => isElement(node) && node.tagName === "body") as
    | Element
    | undefined;
  if (!html || !head || !body) invalid("The HTML document shell is missing.");
  const roots = body.childNodes.filter(isElement);
  const root = roots[0];
  if (
    roots.length !== 1 ||
    !root ||
    !containers.has(root.tagName) ||
    attribute(root, "data-office-kind") !== manifest.kind ||
    body.childNodes.some(
      (node) => node.nodeName === "#text" && "value" in node && node.value.trim() !== "",
    )
  ) {
    invalid("The body must contain one document root container.");
  }
  return { head, body, root };
}

/** One traversal and one CSS policy for both complete trees and detached subtrees. */
export function validateTree(
  tree: DefaultTreeAdapterTypes.Document, manifest: HtmlSourceDescriptor, files: DocumentPackage,
  limits: DocumentReadLimits, cssBudget: CssBudget, inlineCssCache?: WeakMap<Element, InlineCssEntry>,
  normalizedSize?: { normalized: number; attributeBytes: (value: string) => number },
  stream?: HtmlStreamBudget,
): {
  root: Element; index: Map<string, HtmlIndexEntry>; styleMutated: boolean; paragraphCount: number;
  paragraphMarkIds: string[]; resetTextIds: string[]; imageNodeIds: string[];
  inlineCssStyles: Map<string, { nodes: number; uses: number }>;
} | undefined {
  const partial = !!stream?.start?.inBody;
  const shell = partial ? undefined : documentShell(tree, manifest);
  // Streamed subtrees are indexed by wordIndex immediately after validation.
  const full = partial ? undefined : {
    index: new Map<string, HtmlIndexEntry>(),
    inlineCssStyles: new Map<string, { nodes: number; uses: number }>(),
    paragraphMarkIds: [] as string[],
    resetTextIds: [] as string[],
    imageNodeIds: [] as string[],
    paragraphCount: 0,
  };
  const index = full?.index;
  let styleMutated = false;
  const domIds = stream?.domIds ?? new Set<string>();
  const stylePaths: string[] = [];
  const assets = stream?.assets ?? new Map<string, HtmlSourceDescriptor["assets"][number]>();
  for (let i = assets.size; i < manifest.assets.length; i++) {
    const asset = manifest.assets[i]!;
    assets.set(asset.path, asset);
  }
  if (stream) stream.assets = assets;
  const inlineStyles = stream?.inlineStyles ?? new Map<string, { css: string; nodes: number }>();
  const stack: { node: Node; depth: number; inBody: boolean; parentId: string | null }[] = [
    stream?.start ?? { node: tree, depth: 0, inBody: false, parentId: null },
  ];
  let count = stream?.count ?? 0;
  let charsets = 0;
  let titles = 0;
  while (stack.length) {
    const { node, depth, inBody, parentId } = stack.pop()!;
    checkLimit(++count, limits.maxNodes, "maxNodes", "HTML");
    checkLimit(depth, limits.maxDepth, "maxDepth", "HTML");
    let childParentId = parentId;
    if (isElement(node)) {
      const tag = node.tagName;
      if (stream && tag === "a") {
        for (let p = node.parentNode; p && isElement(p); p = p.parentNode)
          if (p.tagName === "a") invalid("Links cannot nest.");
      }
      if (node.namespaceURI !== "http://www.w3.org/1999/xhtml")
        unsupported("Foreign HTML namespaces are not supported.");
      if (inBody ? !bodyTags.has(tag) : !shellTags.has(tag)) {
        unsupported("The HTML element is outside the supported document structure.");
      }
      if (["meta", "title", "link"].includes(tag) && node.parentNode !== shell?.head) {
        invalid("Document head elements must be inside head.");
      }
      for (const attr of node.attrs) {
        if (attr.namespace || attr.prefix) invalid("Namespaced HTML attributes are not allowed.");
        validateHtmlAttribute(tag, attr.name, attr.value);
        if (attr.name === "style") {
          const source = attr.value;
          const elementEntry = inlineCssCache?.get(node);
          const cached = inlineStyles.get(source);
          let nodes: number;
          if (cached !== undefined) {
            checkLimit(++cssBudget.nodes, limits.maxCssNodes, "maxCssNodes", "inline CSS");
            if (cached.css !== source) {
              attr.value = cached.css;
              styleMutated = true;
            }
            nodes = cached.nodes;
          } else if (elementEntry !== undefined && elementEntry.source === source) {
            nodes = elementEntry.nodes;
            checkLimit(cssBudget.nodes += nodes, limits.maxCssNodes, "maxCssNodes", "inline CSS");
          } else {
            const before = cssBudget.nodes;
            attr.value = normalizeCss(source, "declarationList", limits, cssBudget);
            if (attr.value !== source) styleMutated = true;
            nodes = cssBudget.nodes - before;
          }
          if (cached === undefined) inlineStyles.set(source, { css: attr.value, nodes });
          inlineCssCache?.set(node, { source: attr.value, nodes });
          if (normalizedSize && attr.value !== source)
            normalizedSize.normalized += normalizedSize.attributeBytes(attr.value) - normalizedSize.attributeBytes(source);
          if (full) {
            const countEntry = full.inlineCssStyles.get(attr.value);
            if (countEntry) countEntry.uses++;
            else full.inlineCssStyles.set(attr.value, { nodes, uses: 1 });
          }
        }
      }
      const domId = attribute(node, "id");
      if (domId !== undefined) {
        if (!domId || domIds.has(domId))
          invalid("HTML id attributes must be nonempty and unique.");
        domIds.add(domId);
      }
      const nodeId = attribute(node, "data-node-id");
      if (!inBody && nodeId !== undefined)
        invalid("Document node identities belong inside the body root.");
      if (
        inBody &&
        (manifest.kind === "workbook-content" || !structuralTags.has(tag)) &&
        nodeId === undefined
      )
        invalid("A document element is missing its node identity.");
      if (nodeId !== undefined) {
        if (!nodeId || index?.has(nodeId))
          invalid("Document node identities must be nonempty and unique.");
        if (full) {
          full.index.set(nodeId, { element: node, parentId, children: [] });
          if (parentId !== null) full.index.get(parentId)!.children.push(nodeId);
          if (tag === "p" || (tag.length === 2 && tag[0] === "h" && tag[1]! >= "1" && tag[1]! <= "6"))
            full.paragraphCount++;
          if (tag === "img") full.imageNodeIds.push(nodeId);
          if (attribute(node, "data-word-paragraph-mark") === "true") full.paragraphMarkIds.push(nodeId);
          if (attribute(node, "data-word-reset-text") === "true") full.resetTextIds.push(nodeId);
          childParentId = nodeId;
        }
      }
      if (tag === "meta") {
        if (attribute(node, "charset")?.toLowerCase() !== "utf-8")
          unsupported("Only UTF-8 charset metadata is supported.");
        charsets++;
      }
      if (tag === "title") titles++;
      if (tag === "link") {
        const href = attribute(node, "href");
        if (attribute(node, "rel")?.toLowerCase() !== "stylesheet" || !href)
          unsupported("Only package stylesheet links are supported.");
        stylePaths.push(resolveReference(href, manifest.entrypoint));
      }
      if (tag === "img") {
        const src = attribute(node, "src");
        if (!src) invalid("Document images require a package resource reference.");
        const path = resolveReference(src, manifest.entrypoint);
        const asset = assets.get(path);
        if (!asset) invalid("An image refers to an undeclared package resource.");
        validateImageAsset(asset);
        if (!files.has(path))
          throw new DocumentError(
            "AssetUnavailable",
            "A referenced image is not supplied in the package.",
          );
      }
    } else if (node.nodeName === "#documentType" && "name" in node) {
      if (node.name !== "html" || node.publicId || node.systemId)
        unsupported("Only the HTML5 doctype is supported.");
    }
    if ("childNodes" in node) {
      for (let child = node.childNodes.length - 1; child >= 0; child--) {
        stack.push({
          node: node.childNodes[child]!,
          depth: depth + 1,
          inBody: inBody || node === shell?.body,
          parentId: childParentId,
        });
      }
    }
  }
  if (stream) stream.count = count;
  if (!stream?.start) {
    if (charsets !== 1 || titles > 1)
      invalid("The HTML head requires one UTF-8 charset and at most one title.");
    if (
      stylePaths.length !== manifest.styles.length ||
      stylePaths.some((path, order) => path !== manifest.styles[order])
    ) {
      invalid("HTML stylesheet links must match the manifest order exactly.");
    }
  }
  if (!full || !shell) return;
  return { root: shell.root, styleMutated, ...full };
}

/** Validate an edited AST without tokenizing the complete serialized document again. */
export function buildParsedHtmlFromTree(
  tree: DefaultTreeAdapterTypes.Document,
  manifest: HtmlSourceDescriptor,
  files: DocumentPackage,
  limits: DocumentReadLimits,
  cssBudget: CssBudget,
  inlineCssCache?: WeakMap<Element, InlineCssEntry>,
  preSerializedHtml?: string,
  normalizedSize?: { normalized: number; attributeBytes: (value: string) => number },
): ParsedHtml {
  let { root, index, styleMutated, paragraphCount, paragraphMarkIds, resetTextIds, imageNodeIds, inlineCssStyles } =
    validateTree(tree, manifest, files, limits, cssBudget, inlineCssCache, normalizedSize)!;
  // A preparation can continue mutating its private tree after this checkpoint.
  // Retain an AST snapshot so prior ParsedHtml views keep their original state.
  if (inlineCssCache) tree = cloneParse5Document(tree, (source, clone) => {
    if (source === root) root = clone;
    const id = attribute(source, "data-node-id");
    if (id !== undefined) index.get(id)!.element = clone;
  });
  let serializedHtml = preSerializedHtml !== undefined && !styleMutated ? preSerializedHtml : undefined;
  const stats: ParsedHtmlStats = Object.freeze({
    paragraphCount,
    paragraphMarkIds: Object.freeze(paragraphMarkIds),
    resetTextIds: Object.freeze(resetTextIds),
    imageNodeIds: Object.freeze(imageNodeIds),
  });
  interface LiveHtmlState {
    tree: DefaultTreeAdapterTypes.Document;
    root: Element;
    index: Map<string, HtmlIndexEntry>;
    nodeIds?: readonly string[];
    positions?: ReturnType<typeof textPositions>;
    scopes?: { from: number; to: number; scope: string }[];
  }
  let live: LiveHtmlState | undefined = { tree, root: root!, index };
  const ensureLive = (): LiveHtmlState => {
    if (live) return live;
    // Lazily rebuild the AST from already-validated canonical HTML when an
    // older history entry is revisited (e.g. undo/redo or captured model read).
    const rebuiltTree = parseHtmlTree(serializedHtml!, limits, supportedTags);
    const htmlEl = rebuiltTree.childNodes.find((n) => isElement(n) && n.tagName === "html") as Element;
    const bodyEl = htmlEl.childNodes.find((n) => isElement(n) && n.tagName === "body") as Element;
    const rootEl = bodyEl.childNodes.find(isElement)!;
    const rebuiltIndex = new Map<string, HtmlIndexEntry>();
    const walkStack: { node: Node; parentId: string | null }[] = [{ node: rootEl, parentId: null }];
    while (walkStack.length) {
      const { node: current, parentId: currentParent } = walkStack.pop()!;
      let nextParent = currentParent;
      if (isElement(current)) {
        const id = attribute(current, "data-node-id");
        if (id !== undefined) {
          rebuiltIndex.set(id, { element: current, parentId: currentParent, children: [] });
          if (currentParent !== null) rebuiltIndex.get(currentParent)!.children.push(id);
          nextParent = id;
        }
      }
      if ("childNodes" in current) {
        for (let c = current.childNodes.length - 1; c >= 0; c--) {
          walkStack.push({ node: current.childNodes[c]!, parentId: nextParent });
        }
      }
    }
    live = { tree: rebuiltTree, root: rootEl, index: rebuiltIndex };
    return live;
  };
  const buildPeek = (
    nodeId: string,
    entry: HtmlIndexEntry,
  ): Omit<DocumentNode, "text" | "html"> => {
    if (entry.peek) return entry.peek;
    const attrs: Record<string, string> = {};
    for (let i = 0; i < entry.element.attrs.length; i++) {
      const a = entry.element.attrs[i]!;
      attrs[a.name] = a.value;
    }
    const attributes = Object.freeze(attrs);
    const childNodeIds = Object.freeze([...entry.children]);
    return (entry.peek = Object.freeze({
      nodeId,
      tagName: entry.element.tagName,
      attributes,
      parentNodeId: entry.parentId,
      childNodeIds,
    }));
  };
  const inheritedScope = (state: LiveHtmlState, element: Element): string => {
    for (
      let node: Node | null = element;
      node;
      node = "parentNode" in node ? node.parentNode : null
    ) {
      if (isElement(node) && attribute(node, "data-office-story") !== undefined) {
        const id = attribute(node, "data-node-id");
        if (id !== undefined) return id;
      }
    }
    return attribute(state.root, "data-node-id")!;
  };
  const readScopes = (state: LiveHtmlState) => {
    if (state.scopes) return state.scopes;
    state.positions ??= textPositions(state.tree);
    const list: { from: number; to: number; scope: string }[] = [];
    const visit = (node: Node, scope: string): void => {
      if (isElement(node) && attribute(node, "data-office-story") !== undefined)
        scope = attribute(node, "data-node-id") ?? scope;
      if (
        node.nodeName === "#text" ||
        (isElement(node) && ["br", "img"].includes(node.tagName))
      ) {
        const range = state.positions!.get(node)!;
        if (range.from < range.to) list.push({ ...range, scope });
      } else if ("childNodes" in node) for (const child of node.childNodes) visit(child, scope);
    };
    visit(state.root, inheritedScope(state, state.root));
    state.scopes = list;
    return list;
  };
  return {
    get html() { return serializedHtml ??= serializeHtmlTree(ensureLive().tree); },
    readTree: () => ensureLive().tree,
    stats,
    inlineCssStyles,
    directText: (nodeId) =>
      ensureLive()
        .index.get(nodeId)
        ?.element.childNodes.filter(
          (node): node is DefaultTreeAdapterTypes.TextNode => node.nodeName === "#text",
        )
        .map((node) => node.value)
        .join(""),
    nodeIds: () => {
      const state = ensureLive();
      return (state.nodeIds ??= Object.freeze([...state.index.keys()]));
    },
    signature: (nodeId) => {
      const entry = ensureLive().index.get(nodeId);
      if (!entry) return undefined;
      if (entry.signature !== undefined) return entry.signature;
      const tokens = (node: Node): unknown => {
        if (isElement(node)) {
          const id = attribute(node, "data-node-id");
          if (node !== entry.element && id !== undefined) return { id };
          return [node.tagName, node.attrs, node.childNodes.map(tokens)];
        }
        return node.nodeName === "#text" && "value" in node
          ? node.value
          : node.nodeName === "#comment" && "data" in node
            ? { comment: node.data }
            : null;
      };
      return (entry.signature = JSON.stringify([entry.parentId, tokens(entry.element)]));
    },
    peekNode: (nodeId) => {
      const entry = ensureLive().index.get(nodeId);
      return entry ? buildPeek(nodeId, entry) : undefined;
    },
    textOffset: (nodeId) => {
      const state = ensureLive();
      state.positions ??= textPositions(state.tree);
      const element = state.index.get(nodeId)?.element;
      return element ? state.positions.get(element)?.from : undefined;
    },
    textLength: (nodeId) => {
      const state = ensureLive();
      state.positions ??= textPositions(state.tree);
      const element = state.index.get(nodeId)?.element,
        bounds = element ? state.positions.get(element) : undefined;
      return bounds ? bounds.to - bounds.from : undefined;
    },
    textScope: (nodeId, from, to) => {
      const state = ensureLive();
      const element = state.index.get(nodeId)?.element;
      if (!element) return undefined;
      const runs = readScopes(state);
      const bounds = state.positions!.get(element)!;
      const offset = bounds.from;
      if (bounds.from === bounds.to) return inheritedScope(state, element);
      let low = 0;
      let high = runs.length;
      while (low < high) {
        const middle = Math.floor((low + high) / 2);
        if (runs[middle]!.to <= offset + from) low = middle + 1;
        else high = middle;
      }
      // Points follow the next source leaf, or the preceding leaf at this node's end.
      if (from === to) return runs[low - (offset + from === bounds.to ? 1 : 0)]?.scope;
      const scope = runs[low]?.scope;
      for (let idx = low; idx < runs.length && runs[idx]!.from < offset + to; idx++) {
        if (runs[idx]!.scope !== scope) return undefined;
      }
      return scope;
    },
    hasNode: (nodeId) => ensureLive().index.has(nodeId),
    isContainer: (nodeId) => {
      const element = ensureLive().index.get(nodeId)?.element;
      return element !== undefined && containers.has(element.tagName);
    },
    getNode: (nodeId) => {
      const entry = ensureLive().index.get(nodeId);
      if (!entry) return undefined;
      if (entry.view) return entry.view;
      const peek = buildPeek(nodeId, entry);
      let cachedText = entry.text;
      let cachedHtml = entry.html;
      const view: DocumentNode = Object.freeze({
        nodeId,
        tagName: peek.tagName,
        attributes: peek.attributes,
        parentNodeId: peek.parentNodeId,
        childNodeIds: peek.childNodeIds,
        get text() {
          if (cachedText === undefined) {
            const current = ensureLive().index.get(nodeId)!;
            cachedText = current.text ??= textContent(current.element);
          }
          return cachedText;
        },
        get html() {
          if (cachedHtml === undefined) {
            const current = ensureLive().index.get(nodeId)!;
            cachedHtml = current.html ??= serializeHtmlOuter(current.element);
          }
          return cachedHtml;
        },
      });
      return (entry.view = view);
    },
    cloneTree: () => cloneParse5Document(ensureLive().tree),
    cloneTreeWithIndex: () => {
      const index = new Map<string, Element>();
      const tree = cloneParse5Document(ensureLive().tree, (_source, clone) => {
        const id = attribute(clone, "data-node-id");
        if (id !== undefined) index.set(id, clone);
      });
      return { tree, index };
    },
    releaseTree: () => {
      if (live) serializedHtml ??= serializeHtmlTree(live.tree);
      live = undefined;
    },
  };
}

/** @internal Apply the same HTML allowlist before constructing DOM-free Office source nodes. */
export function validateHtmlAttribute(tag: string, name: string, value: string): void {
  if (name.startsWith("on"))
    invalid("Executable or namespaced HTML attributes are not allowed.");
  const extension = /^data-[a-z0-9-]+$/.test(name) || /^aria-[a-z-]+$/.test(name);
  if (
    !globalAttributes.has(name) &&
    !extension &&
    !tagAttributes[tag]?.includes(name)
  ) {
    unsupported("The HTML attribute is outside the supported document structure.");
  }
  if (name === "dir" && !["ltr", "rtl", "auto"].includes(value))
    invalid("The HTML text direction is invalid.");
  if (
    ["width", "height", "colspan", "rowspan"].includes(name) &&
    (!/^\d+$/.test(value) ||
      !Number.isSafeInteger(Number(value)) ||
      Number(value) < (name === "rowspan" ? 0 : 1))
  ) {
    invalid("HTML dimensions and table spans must be supported integer values.");
  }
  if (
    ["start", "value"].includes(name) &&
    (!/^-?\d+$/.test(value) || !Number.isSafeInteger(Number(value)))
  ) {
    invalid("HTML list numbering must be a safe integer.");
  }
  if (name === "scope" && !["row", "col", "rowgroup", "colgroup"].includes(value))
    invalid("The table header scope is invalid.");
  if (name === "type" && !["1", "a", "A", "i", "I"].includes(value))
    invalid("The list numbering type is not supported.");
}
