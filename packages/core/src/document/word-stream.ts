import type { DefaultTreeAdapterTypes as Tree } from "parse5";
import type { ContentDocumentManifest, WordDocumentMetadata } from "../contracts/document.js";
import type { DocumentReadLimits, DocumentPackage } from "../runtime.js";
import { parseContract } from "../schema-registry.js";
import { htmlAttr, htmlTextContent, isHtmlElement } from "../internal/html-utils.js";
import {
  nativeTree,
  nativeTreeWriter,
  byteSize,
  normalizeJsonSizes,
  type ContentTreeNode,
} from "./tree-input.js";
import { validateTree, type HtmlStreamBudget, type WordValidationIndex } from "./html.js";
import { normalizeCss } from "./css.js";
import { validateManifest } from "./manifest.js";
import { validatePackage } from "./package.js";
import { checkLimit, invalid } from "./validation.js";
import { WordMetadataSchema, WordNativeContentSchema, type WordMetadata } from "../contracts/word.js";
import type { WordRecord } from "../word-v3/types.js";
import { validateTableRecords, validateWord } from "./word.js";
import { validateAnnotations } from "./annotations.js";

// Keep source order and edges, never the body tree or its text. Only semantic
// attributes, atomic markers and exact comment targets are read after release.
function wordIndex() {
  const ids: string[] = [],
    positions = new Map<string, number>(),
    tags: string[] = [];
  const parents: number[] = [],
    first: number[] = [],
    last: number[] = [],
    next: number[] = [];
  const properties = new Map<number, Record<string, string>>();
  const interned = new Map<string, Record<string, string>>();
  const retained = (name: string) => name !== "data-node-id" && name !== "style" && name !== "data-word-script";
  const texts = new Map<number, string>(),
    offsets = new Map<number, number>();
  const childCache = new Map<number, string[]>();
  let offset = 0;
  function visit(node: Tree.Node, parent: number, targets?: ReadonlySet<string>): void {
    if (node.nodeName === "#text" && "value" in node) {
      offset += node.value.length;
      return;
    }
    if (isHtmlElement(node)) {
      const id = htmlAttr(node, "data-node-id");
      if (id) {
        if (positions.has(id)) invalid("Duplicate Word source identity.");
        const index = ids.length;
        positions.set(id, index);
        ids.push(id);
        tags.push(node.tagName);
        parents.push(parent);
        if (parent >= 0) {
          if (last[parent] === undefined) first[parent] = index;
          else next[last[parent]!] = index;
          last[parent] = index;
          childCache.delete(parent);
        }
        parent = index;
        let key = "";
        for (const { name, value } of node.attrs)
          if (retained(name)) key += name + "\0" + value + "\0";
        if (key) {
          let attrs = interned.get(key);
          if (!attrs) {
            attrs = {};
            for (const { name, value } of node.attrs)
              if (retained(name)) attrs[name] = value;
            if (interned.size < 4096) interned.set(key, Object.freeze(attrs));
          }
          properties.set(index, attrs);
        }
        if (
          targets?.has(id) ||
          node.attrs.some((a) =>
            /^data-word-(native-object|equation|note-reference|drawing|move-range|paragraph-mark|grid-gap)$/.test(
              a.name,
            ),
          )
        ) {
          texts.set(index, htmlTextContent(node));
          offsets.set(index, offset);
        }
      }
      if (node.tagName === "br" || node.tagName === "img") offset++;
    }
    if ("childNodes" in node) for (const child of node.childNodes) visit(child, parent, targets);
  }
  const empty: Record<string, string> = {};

  function peekNode(nodeId: string) {
    const i = positions.get(nodeId);
    if (i === undefined) return;
    let childNodeIds = childCache.get(i);
    if (!childNodeIds) {
      childNodeIds = [];
      for (let j = first[i]; j !== undefined; j = next[j]) childNodeIds.push(ids[j]!);
      if (childNodeIds.length > 16) childCache.set(i, childNodeIds);
    }
    return {
      nodeId,
      tagName: tags[i]!,
      attributes: properties.get(i) ?? empty,
      parentNodeId: ids[parents[i]!] ?? null,
      childNodeIds,
    };
  }
  const index: WordValidationIndex = {
    peekNode,
    nodeIds: () => ids,
    hasNode: (id) => positions.has(id),
    isContainer: (id) => ["article", "section", "div"].includes(tags[positions.get(id)!]!),
    getNode(id) {
      const value = peekNode(id);
      return value && { ...value, text: texts.get(positions.get(id)!) ?? "", html: "" };
    },
    textOffset: (id) => offsets.get(positions.get(id)!),
    textScope(id) {
      for (let i = positions.get(id); i !== undefined && i >= 0; i = parents[i])
        if (properties.get(i)?.["data-office-story"]) return ids[i];
      return undefined;
    },
  };
  return { index, visit, positions };
}

export function wordStreamTree(
  manifest: ContentDocumentManifest,
  root: ContentTreeNode,
  locale: string | undefined,
  files: DocumentPackage,
  limits: DocumentReadLimits,
): {
  tree: Tree.Document;
  article: Tree.Element;
  index: WordValidationIndex;
  append(
    parent: Tree.Element,
    source: ContentTreeNode,
    targets?: ReadonlySet<string>,
    implied?: boolean,
  ): Tree.Element;
  rowspan(value: number): void;
  retire(word: WordMetadata, records: readonly WordRecord[]): void;
  finish(
    metadata: WordDocumentMetadata,
    annotations: unknown,
    stylesheet: string,
    lengths: ReadonlyMap<string, number>,
  ): {
    metadata: WordDocumentMetadata;
    annotations: import("../contracts/annotations.js").Annotation[];
    style: string;
  };
} {
  const shell = nativeTree(
    { root, manifest, metadata: { locale }, annotations: [], styles: [], assets: files },
    limits,
  );
  const writer = nativeTreeWriter(limits),
    css = { nodes: 0 };
  const budget: HtmlStreamBudget = { count: 0, domIds: new Set(), inlineStyles: new Map() };
  const sizes = { normalized: shell.normalized, attributeBytes: (s: string) => byteSize(s, "attribute") };
  const article = validateTree(shell.tree, manifest, files, limits, css, undefined, sizes, budget)!.root;
  const { index, visit, positions } = wordIndex();
  visit(article, -1);
  function append(
    parent: Tree.Element,
    source: ContentTreeNode,
    targets?: ReadonlySet<string>,
    implied = false,
  ) {
    let depth = 1,
      parentId: string | undefined;
    for (let node: Tree.ParentNode | null = parent; node && isHtmlElement(node); node = node.parentNode) {
      parentId ??= htmlAttr(node, "data-node-id");
      depth++;
    }
    const node = writer.append(parent, source, depth, implied);
    budget.start = { node, depth, inBody: true, parentId: null };
    validateTree(shell.tree, manifest, files, limits, css, undefined, sizes, budget);
    delete budget.start;
    visit(node, positions.get(parentId!) ?? -1, targets);
    checkLimit(shell.raw + writer.sizes.raw, limits.maxFileBytes, "maxFileBytes", "HTML");
    return node;
  }
  function rowspan(value: number) {
    const extra = value === 2 ? ' rowspan="2"'.length : String(value).length - String(value - 1).length;
    writer.sizes.raw += extra;
    writer.sizes.normalized += extra;
  }
  // Discard closed payloads after validation. Keep identity and cross-record
  // edges for the global checks at EOF. Charge the exact compact and canonical
  // byte difference at the array element's original JSON depth.
  let compactDelta = 0,
    prettyDelta = 0;
  let styles: Map<string, WordMetadata["styles"][number]> | undefined;
  let levels: Map<string, Set<number>> | undefined;
  function replace<T>(array: T[], at: number, small: T, depth = 3) {
    const before = normalizeJsonSizes(array[at], depth),
      after = normalizeJsonSizes(small, depth);
    compactDelta += before[0] - after[0];
    prettyDelta += before[1] - after[1];
    array[at] = small;
  }
  function retire(word: WordMetadata, records: readonly WordRecord[]) {
    for (const { field, index: at } of records) {
      const schema = WordMetadataSchema.shape;
      if (field === "tables" || field === "tabs") {
        const result = schema[field].element.safeParse(word[field][at]);
        if (!result.success) invalid("Invalid Word table or tab record.");
        const value = result.data;
        const table = "grid" in value;
        styles ??= new Map(word.styles.map((s) => [s.styleId, s]));
        levels ??= new Map(
          word.numbering.map((n) => [n.numberingId, new Set(n.levels.map((l) => l.level))]),
        );
        validateTableRecords(
          table ? [] : [value],
          table ? [value] : [],
          (id) => index.peekNode(id) ?? invalid("Missing Word source node."),
          styles,
          levels,
        );
        if (table) replace(word.tables, at, { nodeId: value.nodeId, grid: value.grid });
        else
          replace(word.tabs, at, {
            paragraphNodeId: value.paragraphNodeId,
            defaultInterval: value.defaultInterval,
            stops: [],
          });
      } else if (field === "revisions") {
        const result = schema.revisions.element.safeParse(word.revisions[at]);
        if (!result.success) invalid("Invalid Word revision.");
        const { author, date, ...identity } = result.data;
        // Only previous attributes, style references, section and grid edges
        // can participate in checks involving other parts of the document.
        if (identity.before) {
          delete identity.before.properties;
          delete identity.before.tabs;
          delete identity.before.conditionalFormat;
          delete identity.before.tableStyleOptions;
        }
        replace(word.revisions, at, identity);
      } else if (field === "nativeFragments") {
        const fragments = word.nativeContent!.fragments;
        const result = WordNativeContentSchema.shape.fragments.element.safeParse(fragments[at]);
        if (!result.success) invalid("Invalid Word native fragment.");
        const value = result.data;
        delete value.propertyIndices;
        delete value.styleReferences;
        delete value.numberingReferences;
        if (!value.numberingKind) value.propertyPath = [];
        replace(fragments, at, value, 4);
      }
    }
  }
  function finish(
    metadata: WordDocumentMetadata,
    annotations: unknown,
    stylesheet: string,
    assetLengths: ReadonlyMap<string, number>,
  ) {
    const checked = validateManifest(manifest);
    if (checked.kind !== "document") invalid("Expected a Word manifest.");
    const paths = new Map<string, Uint8Array>();
    const empty = new Uint8Array();
    let raw = 0,
      normalized = 0;
    const charge = (path: string, [a, b]: [number, number]) => {
      checkLimit(Math.max(a, b), limits.maxFileBytes, "maxFileBytes", path);
      raw += a;
      normalized += b;
      paths.set(path, empty);
    };
    for (const asset of checked.assets) {
      const length = assetLengths.get(asset.path);
      if (length === undefined) invalid("Missing Word asset.");
      charge(asset.path, [length, length]);
    }
    const parsed = parseContract("document-metadata", metadata);
    if ("workbook" in parsed || "presentation" in parsed) invalid("Expected Word metadata.");
    const notes = parseContract("annotations", annotations);
    const style = normalizeCss(stylesheet, "stylesheet", limits, css);
    charge("manifest.json", normalizeJsonSizes(checked));
    const [compact, pretty] = normalizeJsonSizes(parsed);
    charge(checked.metadata, [compact + compactDelta, pretty + prettyDelta]);
    charge(checked.annotations, normalizeJsonSizes(notes));
    charge(checked.styles[0]!, [byteSize(stylesheet), byteSize(style)]);
    charge(checked.entrypoint, [shell.raw + writer.sizes.raw, sizes.normalized + writer.sizes.normalized]);
    validatePackage(paths, limits);
    checkLimit(Math.max(raw, normalized), limits.maxPackageBytes, "maxPackageBytes", "the package");
    const sections = new Set<string>(),
      roots = new Set<string>();
    for (const section of parsed.sections) {
      if (
        sections.has(section.sectionId) ||
        roots.has(section.rootNodeId) ||
        !index.isContainer(section.rootNodeId)
      )
        invalid("Document sections require unique identities and existing root containers.");
      sections.add(section.sectionId);
      roots.add(section.rootNodeId);
    }
    validateWord(parsed, notes, index, checked.assets);
    validateAnnotations(notes, checked, index);
    return { metadata: parsed, annotations: notes, style };
  }
  return { tree: shell.tree, article, append, rowspan, retire, finish, index };
}
