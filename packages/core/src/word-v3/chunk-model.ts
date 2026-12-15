import type { ContentDocumentSnapshot, DocumentPackage, DocumentReadLimits } from "../runtime.js";
import type { ContentDocumentManifest } from "../contracts/document.js";
import type { ContentTreeNode } from "../document/tree-input.js";
import type { WordMetadata } from "../contracts/word.js";
import { wordStreamTree } from "../document/word-stream.js";
import { createWordNodeChunkIndex, wordChunkNodeBucket, wordNodeChunk, type WordChunkNodeBucket } from "./node-chunk-index.js";
import { drawingEntry } from "./drawing-directory.js";
import { wordCssMarks, wordNativeMarkProperties } from "./mark-css.js";
import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { htmlTextContent } from "../internal/html-utils.js";
import { contentSource } from "../document/model-source.js";
import { parse as parseCss, generate } from "css-tree";
import { createInitialChunkSnapshotBuilder } from "../kernel/initial-snapshot.js";
import type { ItemId, KernelChunkSnapshot, KernelMarkKey, KernelValue } from "../kernel/types.js";
import type { ContentDocumentModel, DeepReadonly } from "../runtime.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import { SourceStyleResolver } from "../document/source-css.js";
import type { SourceStyleNode } from "../document/source-css.js";
import { DEFAULT_DOCUMENT_READ_LIMITS } from "../document/validation.js";
import { DocumentError } from "../errors.js";
import { setWordStyles, wordValue } from "./storage.js";
import { DEFAULT_WORD_BLOCKS_PER_CHUNK, WORD_V3_OBJECT, WORD_V3_SEPARATOR } from "./types.js";
import type { WordChunkDescriptor, WordChunkModelOptions, WordChunkPlan, WordEmbed, WordInlineOrigin, WordRecord, WordSharedData, WordSourceElement, WordSourceNode, WordParagraphItemRange } from "./types.js";
export const isWordDirectoryField = (instruction: string): boolean =>
  /^\s*(TOC|INDEX|TOA|BIBLIOGRAPHY)(?:\s|$)/i.test(instruction);
export const WORD_SCOPED_FIELDS = ["conditionalFormats", "comments", "moves", "controls", "equations", "notes", "noteReferences", "drawings", "hyperlinks", "bookmarks", "fields", "tabs", "revisions", "tables"] as const;
const paragraphTags = new Set(["p", "h1", "h2", "h3", "h4", "h5", "h6", "li"]);
export const wordParagraphTag = (tag: string): boolean => paragraphTags.has(tag);
const cssPropertiesCache = new Map<string, Readonly<Record<string, string>>>();
export function wordCssProperties(style: string): Record<string, string> {
  if (!style) return {};
  const cached = cssPropertiesCache.get(style);
  if (cached) return { ...cached };
  const result: Record<string, string> = Object.create(null) as Record<string, string>;
  const ast = parseCss(style, { context: "declarationList", parseCustomProperty: true });
  if (ast.type === "DeclarationList")
    ast.children.forEach(node => {
      if (node.type === "Declaration")
        result[node.property] = generate(node.value) + (node.important ? "!important" : "");
    });
  if (cssPropertiesCache.size >= 4096) cssPropertiesCache.delete(cssPropertiesCache.keys().next().value!);
  cssPropertiesCache.set(style, result);
  return { ...result };
}
function attrs(node: Tree.Element): Record<string, string> {
  return Object.fromEntries(node.attrs.map(a => [a.prefix ? `${a.prefix}:${a.name}` : a.name, a.value]));
}
function id(node: Tree.Element): string | undefined {
  return node.attrs.find(a => a.name === "data-node-id")?.value;
}
function containsTable(node: Tree.Node): boolean {
  return element(node) && (node.tagName === "table" || node.childNodes.some(containsTable));
}
function element(node: Tree.Node): node is Tree.Element {
  return "tagName" in node;
}
function ownElement(node: Tree.Element): WordSourceElement {
  return { kind: "element", tagName: node.tagName, attributes: attrs(node), children: [] };
}
function nativeId(record: unknown): string | undefined {
  if (!record || typeof record !== "object")
    return undefined;
  const value = record as Record<string, unknown>;
  for (const key of ["nodeId", "paragraphNodeId", "rootNodeId", "startNodeId", "referenceNodeId"])
    if (typeof value[key] === "string")
      return value[key];
  return undefined;
}
/** Derived SEQ state uses the same Word switches as the renderer; it contains no document authority. */
export function wordSequenceInstruction(instruction: string): { key: string; reset?: number; repeat: boolean } | undefined {
  const match = /^\s*SEQ\s+(?:"([^"]+)"|([^\s\\]+))/i.exec(instruction); if (!match) return undefined;
  const reset = /\\r\s+(-?\d+)/i.exec(instruction);
  return { key: match[1] ?? match[2]!, ...(reset && Number.isSafeInteger(Number(reset[1])) ? { reset: Number(reset[1]) } : {}), repeat: /\\c(?:\s|$)/i.test(instruction) };
}
export function wordSequenceEffect(effects: Record<string, { reset?: number; increment: number }>, instruction: string): void {
  const seq = wordSequenceInstruction(instruction); if (!seq || seq.repeat) return;
  const effect = effects[seq.key] ?? { increment: 0 };
  effects[seq.key] = seq.reset === undefined ? { ...effect, increment: effect.increment + 1 } : { reset: seq.reset, increment: 0 };
}
function embedKind(node: Tree.Element): WordEmbed["kind"] | undefined {
  const a = attrs(node);
  if (node.tagName === "img")
    return "img";
  if (node.tagName === "br")
    return "br";
  if (a["data-word-tab"] !== undefined)
    return "tab";
  if (["text", "richText", "checkBox", "date", "dropDown"].includes(a["data-word-content-control"] ?? ""))
    return "native-inline";
  if (a["data-word-field"])
    return "field";
  if (a["data-word-note-reference"])
    return "note-ref";
  if (node.tagName === "math" || a["data-word-equation"])
    return "equation";
  if (a["data-word-drawing"])
    return "drawing";
  if (a["data-word-paragraph-mark"])
    return "paragraph-mark";
  if (a["data-word-native-object"])
    return "native-inline";
  if (node.childNodes.length === 0 && node.tagName !== "wbr")
    return "native-inline";
  return undefined;
}
type WordChunkStream = Omit<WordChunkPlan, "snapshots"> & { readonly snapshots: Iterable<KernelChunkSnapshot> };
/** Native import consumes each snapshot once, with storage backpressure. */
export function createWordChunkPlan(model: ContentDocumentModel, options: WordChunkModelOptions, stream: true): WordChunkStream;
export function createWordChunkPlan(model: ContentDocumentModel, options?: WordChunkModelOptions): WordChunkPlan;
export function createWordChunkPlan(model: ContentDocumentModel, options: WordChunkModelOptions = {}, stream = false): WordChunkStream {
  const snapshot = model.snapshot();
  if (snapshot.manifest.kind !== "document")
    throw new DocumentError("UnsupportedFormat", "Word chunks require a document model.");
  const blocksPerChunk = options.blocksPerChunk ?? DEFAULT_WORD_BLOCKS_PER_CHUNK, rowLimit = options.tableRowsPerChunk ?? blocksPerChunk;
  if (![blocksPerChunk, rowLimit].every(value => Number.isSafeInteger(value) && value > 0))
    throw new DocumentError("InvalidOperation", "Word chunk capacities must be positive integers.");
  const borrowed = stream ? contentSource(model)?.html.readTree?.() : undefined;
  const tree = borrowed ?? contentSource(model)?.html.cloneTree?.() ?? parse(snapshot.html);
  return partitionWord(snapshot, tree, options, contentSource(model)?.limits ?? DEFAULT_DOCUMENT_READ_LIMITS,
    blocksPerChunk, rowLimit, !!borrowed).finish(snapshot, stream);
}

type LiveTree = ReturnType<typeof wordStreamTree>;
type Source = Pick<ContentDocumentSnapshot, "metadata" | "styles">;
function partitionWord(source: Source, tree: Tree.Document, options: WordChunkModelOptions, limits: DocumentReadLimits,
  blocksPerChunk: number, rowLimit: number, borrowed: boolean, live?: LiveTree) {
  const metadata = source.metadata as DeepReadonly<WordDocumentMetadata>;
  const nodes = new Map<string, Tree.Element>();
  const sourceOrder = new WeakMap<Tree.Node, number>(), subtreeEnds = new Map<string, number>(); let nextSourceOrder = 0;
  const visit = (node: Tree.Node): void => {
    sourceOrder.set(node, nextSourceOrder++);
    if (element(node) && id(node))
      nodes.set(id(node)!, node);
    if ("childNodes" in node)
      for (const child of node.childNodes)
        visit(child);
    if (element(node) && id(node)) subtreeEnds.set(id(node)!, nextSourceOrder);
  };
  if (!live) visit(tree);
  // Native Office links are inert source containers or ordered marker ranges.
  // Resolve them while partitioning, so a later cold projection needs no peers.
  type NativeLink = { nodeId: string; target: string; from: number; to: number; index: number };
  const linkContainers = new Map<string, NativeLink>(), linkRanges: NativeLink[] = [];
  if (!live) for (const [index, link] of (metadata.word?.hyperlinks ?? []).entries()) {
    if (!link.target) continue;
    const start = nodes.get(link.nodeId), from = start ? sourceOrder.get(start) : undefined, to = subtreeEnds.get(link.endNodeId ?? link.nodeId);
    if (from === undefined || to === undefined || to <= from) continue;
    const value = { nodeId: link.nodeId, target: link.target, from, to, index };
    if (link.endNodeId) linkRanges.push(value); else linkContainers.set(link.nodeId, value);
  }
  subtreeEnds.clear();
  linkRanges.sort((a, b) => a.from - b.from || b.to - a.to || a.index - b.index);
  const linkPrefixEnds: number[] = []; let furthestLinkEnd = 0;
  for (const range of linkRanges) { furthestLinkEnd = Math.max(furthestLinkEnd, range.to); linkPrefixEnds.push(furthestLinkEnd); }
  const nativeLink = (position: number, owners: readonly string[]): NativeLink | undefined => {
    let selected: NativeLink | undefined;
    const consider = (candidate: NativeLink): void => {
      if (!selected || candidate.from > selected.from || candidate.from === selected.from && (candidate.to < selected.to || candidate.to === selected.to && candidate.index > selected.index)) selected = candidate;
    };
    for (const owner of owners) { const candidate = linkContainers.get(owner); if (candidate) consider(candidate); }
    let lo = 0, hi = linkRanges.length;
    while (lo < hi) { const mid = (lo + hi) >>> 1; if (linkRanges[mid]!.from <= position) lo = mid + 1; else hi = mid; }
    for (let index = lo - 1; index >= 0 && linkPrefixEnds[index]! > position; index--) {
      const range = linkRanges[index]!; if (range.to > position) consider(range);
      if (selected && range.from < selected.from) break;
    }
    return selected;
  };
  const descriptors: WordChunkDescriptor[] = [], nodeChunks = new Map<string, string>(), owners = new Map<string, string[]>(), work = new Map<string, Tree.Element[]>();
  const numbers: Record<string, number[]> = Object.create(null) as Record<string, number[]>, numbering = new Map((metadata.word?.numbering ?? []).map(n => [n.numberingId, n])), styleLinks = new Map<string, {
    numberingId: string;
    level: number;
  }>();
  for (const definition of numbering.values())
    for (const level of definition.levels)
      if (level.pStyle && !styleLinks.has(level.pStyle))
        styleLinks.set(level.pStyle, { numberingId: definition.numberingId, level: level.level });
  const sequence: Record<string, number> = Object.create(null), sequenceFields = new Map((metadata.word?.fields ?? []).map(field => [field.nodeId, field]));
  let sequenceEffects: Record<string, { reset?: number; increment: number }> = Object.create(null);
  let numberingEffects: Record<string,{increment:number;reset?:number}[]> = Object.create(null);
  const snapshotNumbers = (): Record<string, readonly number[]> => Object.fromEntries(Object.entries(numbers).map(([key, value]) => [key, [...value]]));
  const countNumbers = (node: Tree.Node): void => {
    if (element(node)) { const field = sequenceFields.get(id(node) ?? ""), seq = field ? wordSequenceInstruction(field.instruction) : undefined;
      if (seq) { wordSequenceEffect(sequenceEffects, field!.instruction); if (!seq.repeat) sequence[seq.key] = seq.reset ?? (sequence[seq.key] ?? 0) + 1; }
    }
    if (element(node) && paragraphTags.has(node.tagName)) {
      const a = attrs(node), linked = styleLinks.get(a["data-word-style"] ?? ""), key = a["data-word-numbering"] ?? linked?.numberingId, level = Number(a["data-word-level"] ?? linked?.level ?? 0), definition = key ? numbering.get(key) : undefined, rule = definition?.levels.find(l => l.level === level);
      if (key && definition && rule && a["data-word-numbering-off"] !== "true") {
        const counters = numbers[key] ??= Array.from({ length: 9 }, (_, index) => (definition.levels.find(l => l.level === index)?.start ?? 1) - 1);
        counters[level] = (counters[level] ?? rule.start - 1) + 1;
        const effects=numberingEffects[key]??=Array.from({length:9},()=>({increment:0}));effects[level]!.increment++;
        for (const deeper of definition.levels)
          if (deeper.level > level && deeper.restart !== 0 && (deeper.restart === undefined || deeper.restart - 1 >= level))
            {counters[deeper.level] = deeper.start - 1;effects[deeper.level]={reset:deeper.start-1,increment:0};}
      }
    }
    if ("childNodes" in node)
      for (const child of node.childNodes)
        countNumbers(child);
  };
  const add = (chunkId: string, ownerNodeId: string, roots: Tree.Element[], sectionIndex: number | undefined, storyIds: readonly string[], tableRows?: WordChunkDescriptor["tableRows"]): void => {
    const seqStart = { ...sequence }; sequenceEffects = Object.create(null); numberingEffects=Object.create(null);
    const descriptor: WordChunkDescriptor = { chunkId, rootNodeId: `word-chunk-${chunkId}`, ownerNodeId, topNodeIds: roots.map(root => id(root) ?? ""), mayHaveTables: roots.some(containsTable), storyIds, numberingStart: snapshotNumbers(), numberingEffects, ...(Object.keys(seqStart).length ? { seqStart } : {}), seqEffects: sequenceEffects, ...(sectionIndex === undefined ? {} : { sectionIndex }), ...(tableRows ? { tableRows } : {}) };
    descriptors.push(descriptor);
    if (!owners.has(ownerNodeId)) nodeChunks.set(ownerNodeId, chunkId);
    work.set(chunkId, roots);
    const chunks = owners.get(ownerNodeId) ?? [];
    chunks.push(chunkId);
    owners.set(ownerNodeId, chunks);
    for (const root of roots)
      countNumbers(root);
    if ((!live || sectionIndex === undefined) && !Object.keys(sequenceEffects).length) { const { seqEffects: _effects, ...withoutEffects } = descriptor; descriptors[descriptors.length - 1] = withoutEffects; }
  };
  const storyRoots = new Map<string, string>();
  const sourceNode = (node: Tree.Node, ownChunk?: string): WordSourceNode => {
    if (element(node)) {
      const nodeId = id(node), story = nodeId ? storyRoots.get(nodeId) : undefined;
      if (story && story !== ownChunk)
        return { kind: "chunks", chunkIds: [story], nodeId: nodeId! };
      const body = nodeId ? owners.get(nodeId) : undefined;
      if (body && !story)
        return { ...ownElement(node), children: [{ kind: "chunks", chunkIds: body }] };
      return { ...ownElement(node), children: node.childNodes.map(child => sourceNode(child, ownChunk)) };
    }
    return { kind: "text", text: "value" in node ? String(node.value) : "" };
  };
  const htmlRoot = tree.childNodes.find(n => element(n) && n.tagName === "html")!;
  const anonymousTitle = (node: Tree.Node): string => {
    if (element(node)) return embedKind(node) ? "" : node.childNodes.map(anonymousTitle).join("");
    return "value" in node ? String(node.value) : "";
  };
  const outline: WordChunkPlan["manifest"]["outline"][number][] = [];
  // Establish cross-chunk ownership before building the independent snapshots. Mirror the
  // paragraph/opaque boundaries of build and flatten, including nested stories.
  const connectors = new Set<string>(), unresolved = new Set<string>();
  const sealed: Record<string, WordChunkNodeBucket> = Object.create(null);
  const members = new Map<string, string[]>();
  // The compact lookup is immutable once EOF lookups start. Only pending
  // builders need individual node entries during the streaming pass.
  let complete = false;
  function ownerOf(id: string) {
    return nodeChunks.get(id) ?? (complete ? wordNodeChunk({ nodeChunkIndex: sealed }, id) : undefined);
  }
  function indexer(descriptor: WordChunkDescriptor, ids?: string[]) {
    const register = (nodeId: string) => {
      const chunk = descriptor.chunkId;
      nodeChunks.set(nodeId, chunk);
      if (!ids) return;
      ids.push(nodeId);
      if (connectors.delete(nodeId)) unresolved.add(chunk);
      const deferred = waiting.get(nodeId);
      if (deferred) {
        const list = records.get(chunk) ?? [];
        for (const record of deferred) list.push(record);
        records.set(chunk, list);
        waiting.delete(nodeId);
      }
    };
    let serial = 0;
    const index = (node: Tree.Element, inline: boolean): void => {
      const sourceId = id(node), story = sourceId && storyRoots.get(sourceId);
      if (!inline && story && story !== descriptor.chunkId) return;
      const nodeId = sourceId ?? (inline ? undefined : `${descriptor.chunkId}.anonymous.${serial++}`);
      if (nodeId) register(nodeId);
      if (ids && nodeId && node.attrs.some(a => a.name === "data-word-drawing" && a.value === "group")) {
        const visitGroup = (node: Tree.Element) => {
          for (const child of node.childNodes) if (element(child) && attrs(child)["data-word-drawing"]) {
            register(id(child)!);
            visitGroup(child);
          }
        };
        visitGroup(node);
      }
      const paragraph = !inline && paragraphTags.has(node.tagName);
      if (paragraph) {
        const level = /^h[1-6]$/.test(node.tagName) ? Number(node.tagName[1]) : attrs(node)["data-word-outline-level"] ? Number(attrs(node)["data-word-outline-level"]) + 1 : 0;
        if (level > 0 && level <= 9)
          outline.push({ nodeId: nodeId!, chunkId: descriptor.chunkId, level, title: sourceId ? htmlTextContent(node) : node.childNodes.map(anonymousTitle).join("") });
      } else if (embedKind(node)) return;
      for (const child of node.childNodes) if (element(child)) index(child, inline || paragraph);
    };
    return (root: Tree.Element) => index(root, false);
  }
  const revisionNodes = new Map((metadata.word?.revisions ?? []).map(revision => [revision.nodeId, revision]));
  const resolver = new SourceStyleResolver(source.styles.map(style => style.css), limits, new Set(revisionNodes.keys())), styleNodes = new WeakMap<Tree.Element, SourceStyleNode>();
  const styleNode = (node: Tree.Element): SourceStyleNode => {
    let value = styleNodes.get(node);
    if (!value) {
      value = { tag: node.tagName, attrs: attrs(node), parent: node.parentNode && element(node.parentNode) ? styleNode(node.parentNode) : undefined };
      styleNodes.set(node, value);
    }
    return value;
  };
  const annotationFragments: Record<string, string[]> = {};
  const annotationChunks: Record<string, string> = Object.create(null);
  const nativeCommentPoints = new Map<string, string | undefined>();
  const pointMarkers = new Set<string>();
  type SourceRange = Extract<ContentDocumentSnapshot["annotations"][number]["anchor"], { kind: "text" }>;
  const anchorIndex = new Map<string, { annotation: ContentDocumentSnapshot["annotations"][number]; nodeId: string | undefined; ranges: Omit<SourceRange, "kind">[] }[]>();
  function addAnnotations(annotations: ContentDocumentSnapshot["annotations"]) {
    for (const annotation of annotations) {
      const sourceRanges = annotation.anchor.kind === "text" ? [annotation.anchor] : annotation.anchor.kind === "text-set" ? annotation.anchor.ranges : [], groups = new Map<string, (typeof sourceRanges)[number][]>();
      for (const range of sourceRanges) {
        const chunkId = ownerOf(range.nodeId);
        if (!chunkId)
          continue;
        const group = groups.get(chunkId) ?? [];
        group.push(range);
        groups.set(chunkId, group);
      }
      const nodeId = "nodeId" in annotation.anchor ? annotation.anchor.nodeId : "nodeIds" in annotation.anchor ? annotation.anchor.nodeIds[0] : undefined;
      if (!groups.size && nodeId) {
        const owner = ownerOf(nodeId);
        if (owner) groups.set(owner, []);
      }
      for (const [chunkId, ranges] of groups) {
        annotationChunks[annotation.annotationId] ??= chunkId;
        (annotationFragments[annotation.annotationId] ??= []).push(chunkId);
        const targets = anchorIndex.get(chunkId) ?? [];
        targets.push({ annotation, nodeId, ranges });
        anchorIndex.set(chunkId, targets);
      }
    }
  }
  const records = new Map<string, WordRecord[]>();
  const encoder = (descriptor: WordChunkDescriptor, targets?: ReadonlySet<string>) => {
    const chunkId = descriptor.chunkId, actorId = `word-import:${chunkId}`;
    const builder = createInitialChunkSnapshotBuilder({ chunkId, actorId, clock: 1 });
    const drawingItems = new Map<number, string>(), paragraphTextStartOffset = new Map<string, number>();
    let totalTextLength = 0;
    const originsByNode = new Map<string, { paragraphId: string; from: number; to: number; sourceFrom: number; sourceTo: number }[]>();
    const anchored = anchorIndex.has(chunkId);
    const set = (nodeId: string, key: string, value: unknown): void => builder.setProperty(nodeId, key, wordValue(value));
    builder.addTreeNode(descriptor.rootNodeId, null, "0", "section-slice");
    let serial = 0;
    const profileKeys = new Map<string, string>(), profiles: Record<string, KernelValue> = {};
    const build = (node: Tree.Element, parentId: string, position: number): void => {
      const nodeId = id(node) ?? `${descriptor.chunkId}.anonymous.${serial++}`, otherStory = id(node) ? storyRoots.get(id(node)!) : undefined;
      if (otherStory && otherStory !== descriptor.chunkId)
        return;
      const kind = paragraphTags.has(node.tagName) ? node.tagName.startsWith("h") ? "heading" : "paragraph" : node.tagName === "table" ? "table" : node.tagName === "tr" ? "row" : ["td", "th"].includes(node.tagName) ? "cell" : "container";
      builder.addTreeNode(nodeId, parentId, String(position).padStart(8, "0"), kind);
      set(nodeId, "tagName", node.tagName);
      set(nodeId, "sourceIdentity", id(node) !== undefined);
      for (const [key, value] of Object.entries(attrs(node)))
        if (key !== "data-node-id" && key !== "style")
          set(nodeId, `attr:${key}`, value);
      for (const [key, value] of Object.entries(wordCssProperties(attrs(node).style ?? "")))
        set(nodeId, `css:${key}`, value);
      if (kind === "paragraph" || kind === "heading") {
        const flattened: {
          text: string;
          path: WordSourceElement[];
          sourceOrder: number;
          node?: Tree.Element;
          embed?: WordEmbed["kind"];
        }[] = [];
        const flatten = (child: Tree.Node, path: WordSourceElement[]): void => {
          if (element(child)) {
            const embed = embedKind(child);
            if (embed)
              flattened.push({ text: WORD_V3_OBJECT, path, sourceOrder: sourceOrder.get(child)!, node: child, embed });
            else
              for (const nested of child.childNodes)
                flatten(nested, [...path, ownElement(child)]);
          }
          else if ("value" in child && child.value)
            flattened.push({ text: String(child.value), path, sourceOrder: sourceOrder.get(child)!, node: child.parentNode && element(child.parentNode) ? child.parentNode : node });
        };
        for (const child of node.childNodes)
          flatten(child, []);
        const text = WORD_V3_SEPARATOR + flattened.map(piece => piece.text).join("") + WORD_V3_SEPARATOR;
        const { startSeq, chunkTextOffset } = builder.appendText(text);
        const at = (index: number): ItemId => ({ actor: actorId, seq: startSeq + index });
        const anchors = anchored || !!targets?.size;
        if (anchors) paragraphTextStartOffset.set(nodeId, chunkTextOffset + 1);
        totalTextLength += text.length;
        set(nodeId, "textRange", { start: at(0), end: at(text.length - 1) } satisfies WordParagraphItemRange);
        const origins: WordInlineOrigin[] = [], embeds: WordEmbed[] = [], pendingMarks = new Map<KernelMarkKey, {
          from: number;
          to: number;
          value: KernelValue;
        }[]>();
        let cursor = 1, sourceCursor = 0;
        for (const piece of flattened) {
          if (piece.embed && piece.node) {
            const source = sourceNode(piece.node, descriptor.chunkId) as WordSourceElement, asset = options.assets?.[source.attributes.src ?? ""];
            if(anchors && (piece.embed==="img"||piece.embed==="drawing") && source.attributes["data-node-id"])
              drawingItems.set(startSeq + cursor, source.attributes["data-node-id"]);
            embeds.push({ itemId: at(cursor), kind: piece.embed, source, path: piece.path, ...(asset ? { sha256: asset.sha256, mimeType: asset.mimeType, byteLength: asset.byteLength } : {}) });
          }
          const sourceMarks: Record<string, KernelValue> = {}; let hyperlinkNodeId: string | undefined;
          const sourceLength = anchors && piece.embed && piece.node && id(piece.node) ? htmlTextContent(piece.node).length : piece.text.length;
          if (anchors) for (const owner of [nodeId, ...piece.path.map(p => p.attributes["data-node-id"]).filter((value): value is string => !!value), ...(piece.node && id(piece.node) ? [id(piece.node)!] : [])]) {
            const ranges = originsByNode.get(owner) ?? [];
            ranges.push({ paragraphId: nodeId, from: cursor - 1, to: cursor - 1 + piece.text.length, sourceFrom: sourceCursor, sourceTo: sourceCursor + sourceLength });
            originsByNode.set(owner, ranges);
          }
          if (!piece.embed && piece.text.length) {
            // Only authored inline overrides become marks; paragraph/default style
            // inheritance remains a shared style reference, so changing Heading works.
            const css = Object.assign({}, ...piece.path.map(p => wordCssProperties(p.attributes.style ?? ""))) as Record<string, string>;
            const effective = resolver.get(styleNode(piece.node ?? node)), base = resolver.get(styleNode(node));
            for (const property of ["font-weight", "font-style", "text-decoration-line", "background-color", "color", "font-size", "--word-font-ascii", "--word-font-hAnsi", "--word-font-eastAsia", "--word-font-cs",...Object.values(wordNativeMarkProperties),"vertical-align","font-variant","text-transform","letter-spacing","text-decoration-color"])
              if (css[property] === undefined && effective[property] !== undefined && effective[property] !== base[property])
                css[property] = effective[property]!;
            const mark = (key: KernelMarkKey, value: KernelValue): void => {
              sourceMarks[key] = value;
              const ranges = pendingMarks.get(key) ?? [], last = ranges[ranges.length - 1];
              if (last && last.to === cursor && last.value === value)
                last.to += piece.text.length;
              else
                ranges.push({ from: cursor, to: cursor + piece.text.length, value });
              pendingMarks.set(key, ranges);
            };
            if (css["font-weight"] !== undefined)
              mark("bold", /bold|^[6-9]00$/.test(css["font-weight"]));
            if (css["font-style"] !== undefined)
              mark("italic", css["font-style"] === "italic");
            if (css["text-decoration-line"] !== undefined) {
              mark("underline", css["text-decoration-line"].includes("underline"));
              mark("strike", css["--word-dstrike"] !== "1" && css["text-decoration-line"].includes("line-through"));
            }
            if (css["background-color"] !== undefined) mark("background", css["background-color"]);
            if (css.color !== undefined)
              mark("color", css.color);
            if (css["font-size"] !== undefined)
              mark("fontSize", css["font-size"]);
            for (const role of ["ascii", "hAnsi", "eastAsia", "cs"] as const)
              if (css[`--word-font-${role}`] !== undefined)
                mark(role, css[`--word-font-${role}`]!);
            for (const [key, value] of Object.entries(wordCssMarks(css))) mark(key as KernelMarkKey, value);
            const revision = piece.path.map(p => revisionNodes.get(p.attributes["data-node-id"] ?? "")).find(Boolean);
            if (revision)
              mark("revision", revision.revisionId ?? revision.nodeId);
            const link = nativeLink(piece.sourceOrder, [nodeId, ...piece.path.map(parent => parent.attributes["data-node-id"]).filter((value): value is string => !!value), ...(piece.node && id(piece.node) ? [id(piece.node)!] : [])]);
            if (link) { mark("hyperlink", link.target); hyperlinkNodeId = link.nodeId; }
          }
          if (!piece.embed && piece.text.length) {
            const signature = JSON.stringify(sourceMarks);
            let markProfile = profileKeys.get(signature);
            if (!markProfile) {
              markProfile = `profile-${profileKeys.size}`;
              profileKeys.set(signature, markProfile);
              profiles[markProfile] = sourceMarks;
            }
            origins.push({ start: at(cursor), end: at(cursor + piece.text.length - 1), path: piece.path, markProfile, ...(hyperlinkNodeId ? { hyperlinkNodeId } : {}) });
          }
          cursor += piece.text.length;
          sourceCursor += sourceLength;
        }
        for (const [key, ranges] of pendingMarks)
          for (const range of ranges)
            builder.addMark(startSeq + range.from, startSeq + range.to - 1, key, range.value);
        set(nodeId, "origins", origins);
        set(nodeId, "embeds", embeds);
      }
      else {
        const opaque = live && node.tagName === "tbody" ? undefined : embedKind(node);
        if (opaque)
          set(nodeId, "opaque", sourceNode(node, descriptor.chunkId));
        else {
          let childPosition = 0;
          for (const child of node.childNodes)
            if (element(child))
              build(child, nodeId, childPosition++);
        }
      }
    };
    const ancestry: WordSourceElement[] = [];
    let parent: Tree.ParentNode | undefined = work.get(chunkId)?.[0]?.parentNode ?? nodes.get(descriptor.ownerNodeId);
    while (parent) {
      if (element(parent)) ancestry.unshift(ownElement(parent));
      parent = "parentNode" in parent ? parent.parentNode ?? undefined : undefined;
    }
    function seal(): KernelChunkSnapshot {
      set(descriptor.rootNodeId, "markProfiles", profiles);
      set(descriptor.rootNodeId, "styleAncestry", ancestry);
      const values = records.get(chunkId) ?? [];
      for (const record of values) if (record.field === "nativeFragments") {
        const fragment = record.value as { nodeId: string; nativeId: string; assetPath: string };
        const asset = options.assets?.[fragment.assetPath];
        set(fragment.nodeId, `nativeResidual:${fragment.nativeId}`, { nativeId: fragment.nativeId, assetPath: fragment.assetPath, ...(asset ? { sha256: asset.sha256 } : {}) });
      }
      for (const record of values) {
        set(descriptor.rootNodeId, `record:${record.field}:${record.index}`, record);
        const value = record.value as Record<string, KernelValue>;
        if (record.field === "tables" && typeof value.nodeId === "string")
          for (const key of ["grid", "lookMask", "rowBandSize", "columnBandSize"])
            if (value[key] !== undefined)
              set(value.nodeId, key, value[key]);
      }
      // The initial run is contiguous. Each paragraph's two sentinels also
      // provide the identities on either side of a point in an empty paragraph.
      const itemAt = (offset: number): ItemId => ({ actor: actorId, seq: offset + 1 });
      for (const { annotation, nodeId, ranges } of anchorIndex.get(chunkId) ?? []) {
        const resolved: { from: number; to: number }[] = [];
        for (const target of ranges) {
          const positions = originsByNode.get(target.nodeId) ?? [];
          const base = paragraphTextStartOffset.get(positions[0]?.paragraphId ?? target.nodeId);
          if (base === undefined || target.to < target.from) continue;
          const sourceBase = positions[0]?.sourceFrom ?? 0;
          const boundary = (offset: number, end: boolean): number => {
            const absolute = sourceBase + offset;
            for (const position of positions) {
              if (position.sourceFrom === position.sourceTo) {
                if(target.from===target.to&&absolute<=position.sourceFrom)return position.from;
                continue;
              }
              if (absolute <= position.sourceFrom)
                return position.from;
              if (absolute <= position.sourceTo)
                return position.to - position.from === position.sourceTo - position.sourceFrom ? position.from + absolute - position.sourceFrom : end ? position.to : position.from;
            }
            return positions[positions.length - 1]?.to??0;
          };
          const from=base+boundary(target.from,false);resolved.push({from,to:target.from===target.to?from:base+boundary(target.to,true)});
        }
        // A native point comment owns an exact empty reference marker. Preserve
        // its gap identity rather than degrading it to a whole-node annotation.
        // Auxiliary stories still have their trees at EOF, even on a streamed import.
        if (!ranges.length && nodeId && nativeCommentPoints.get(annotation.annotationId) === nodeId &&
            (live && descriptor.sectionIndex !== undefined ? pointMarkers.has(nodeId)
              : nodes.get(nodeId)?.tagName === "span" && nodes.get(nodeId)!.childNodes.length === 0)) {
          const position = originsByNode.get(nodeId)?.[0];
          if (position) {
            const from = paragraphTextStartOffset.get(position.paragraphId)! + position.from;
            resolved.push({ from, to: from });
          }
        }
        const valid = resolved.filter(range => range.to > range.from && range.to <= totalTextLength);
        const anchor: import("../kernel/types.js").ItemRangeAnchor | import("../kernel/types.js").MovableContainerAnchor =
          resolved.length === 1 && resolved[0]!.from === resolved[0]!.to
            ? { kind: "item-range", chunkId, start: itemAt(resolved[0]!.from - 1), end: itemAt(resolved[0]!.from), bias: "after", quoteFallback: "", collapsed: true }
            : valid.length ? { kind: "item-range", chunkId, start: itemAt(valid[0]!.from), end: itemAt(valid[valid.length - 1]!.to - 1),
              bias: "after", quoteFallback: ranges.map(r => r.quote).join(""),
              originalSpans: valid.map(range => ({ start: itemAt(range.from), length: range.to - range.from })) }
            : { kind: "node-item", nodeId: ranges[0]?.nodeId ?? nodeId! };
        // DOCX writes an object comment as the exact atomic range of
        // its drawing. Recover the movable target instead of a text range.
        const objectId=anchor.kind==="item-range" && !anchor.collapsed && valid.length===1 && valid[0]!.to===valid[0]!.from+1
          ? drawingItems.get(anchor.start.seq) : undefined;
        const value = { annotationId: annotation.annotationId, chunkId, anchor:objectId?{kind:"node-item",nodeId:objectId}:anchor, ...(annotation.anchor.kind==="region"?{region:annotation.anchor}:{}), body: "instruction" in annotation ? annotation.instruction ?? "" : "", status: annotation.status, original: annotation };
        set(`annotation:${annotation.annotationId}`, "annotation", value);
      }
      return builder.build();
    }
    return { build, seal, set };
  };
  function makeSnapshot(descriptor: WordChunkDescriptor) {
    const writer = encoder(descriptor);
    for (const [position, root] of work.get(descriptor.chunkId)!.entries())
      writer.build(root, descriptor.rootNodeId, position);
    return writer.seal();
  }

  const pending = new Map<string, ReturnType<typeof encoder>>();
  const routed = new Map<string, number>();
  const waiting = new Map<string, WordRecord[]>();
  const comments = new Map<string, { annotation: ContentDocumentSnapshot["annotations"][number]; record: WordRecord }>();
  // Several root comments can share the same text node and close in different blocks.
  const awaitingComments = new Map<string, Set<string>>();
  function comment(annotation: ContentDocumentSnapshot["annotations"][number], record: WordRecord) {
    comments.set(annotation.annotationId, { annotation, record });
  }
  function routeComments() {
    for (const [key, { annotation, record }] of comments) {
      const anchor = annotation.anchor, point = nativeId(record.value);
      const targets = anchor.kind === "text-set" ? anchor.ranges.map(r => r.nodeId) : "nodeId" in anchor ? [anchor.nodeId] : [];
      if (point) targets.push(point);
      if (targets.some(id => !nodeChunks.has(id))) continue;
      nativeCommentPoints.set(key, point);
      addAnnotations([annotation]);
      const owner = point ?? ("nodeId" in anchor ? anchor.nodeId : undefined);
      const chunk = owner && ownerOf(owner);
      if (chunk) {
        const list = records.get(chunk) ?? [];
        list.push(record);
        records.set(chunk, list);
      }
      for (const [chunk, set] of awaitingComments) {
        set.delete(key);
        if (!set.size) awaitingComments.delete(chunk);
      }
      comments.delete(key);
    }
  }
  let links = 0, revisions = 0, fields = 0;
  function sync() {
    const word = metadata.word!;
    for (; links < word.hyperlinks.length; links++) {
      const link = word.hyperlinks[links]!;
      if (link.target) linkContainers.set(link.nodeId, { nodeId: link.nodeId, target: link.target, from: 0, to: 1, index: links });
    }
    for (; revisions < word.revisions.length; revisions++) {
      const revision = word.revisions[revisions]!;
      resolver.addRevisionId(revision.nodeId);
      revisionNodes.set(revision.nodeId, revision);
    }
    for (; fields < word.fields.length; fields++) {
      const field = word.fields[fields]!;
      sequenceFields.set(field.nodeId, field);
    }
  }
  // Records are routed by source identity, including records that close in a later block.
  function route() {
    const word = metadata.word!;
    for (const field of [...WORD_SCOPED_FIELDS, "nativeFragments"] as const) {
      const values = field === "nativeFragments" ? word.nativeContent?.fragments : word[field];
      if (!values) continue;
      for (let index = routed.get(field) ?? 0; index < values.length; index++) {
        const value = values[index], owner = nativeId(value), chunk = owner && ownerOf(owner);
        if (owner && !chunk) {
          const queue = waiting.get(owner) ?? [];
          queue.push({ field, index, value: wordValue(value) });
          waiting.set(owner, queue);
          continue;
        }
        if (!chunk || !pending.has(chunk)) continue;
        const list = records.get(chunk) ?? [];
        list.push({ field, index, value: wordValue(value) });
        records.set(chunk, list);
      }
      routed.set(field, values.length);
    }
  }
  function flush(hold: ReadonlySet<string>, stage: (snapshot: KernelChunkSnapshot) => void) {
    route();
    routeComments();
    for (const [chunk, writer] of pending) {
      if (hold.has(chunk) || unresolved.has(chunk) || awaitingComments.get(chunk)?.size) continue;
      const scoped = records.get(chunk) ?? [];
      live!.retire(metadata.word as WordMetadata, scoped);
      for (const record of scoped) {
        const id = nativeId(record.value);
        if (!id) continue;
        if (record.field === "revisions") revisionNodes.delete(id);
        if (record.field === "fields") sequenceFields.delete(id);
        if (record.field === "hyperlinks") linkContainers.delete(id);
      }
      stage(writer.seal());
      const ids = members.get(chunk)!;
      sealed[chunk] = wordChunkNodeBucket(ids);
      for (const id of ids) nodeChunks.delete(id);
      members.delete(chunk);
      anchorIndex.delete(chunk);
      awaitingComments.delete(chunk);
      records.delete(chunk);
      pending.delete(chunk);
    }
  }
  function begin(section: Tree.Element, sectionIndex: number, roots: Tree.Element[], targets: ReadonlySet<string>, commentIds: ReadonlySet<string>, total?: number) {
    sync();
    const owner = id(section)!, chunkId = `s${sectionIndex}.c${owners.get(owner)?.length ?? 0}`;
    nodes.set(owner, section);
    add(chunkId, owner, roots, sectionIndex, ["main"], total ? { tableId: id(roots[0]!)!, from: 0, to: total, total } : undefined);
    const ids = owners.get(owner)!.length === 1 ? [owner] : [];
    members.set(chunkId, ids);
    const descriptor = descriptors.at(-1)!, index = indexer(descriptor, ids);
    const writer = encoder(descriptor, targets);
    pending.set(chunkId, writer);
    work.delete(chunkId);
    const write = (node: Tree.Element, parent: string, position: number) => {
      index(node);
      writer.build(node, parent, position);
    };
    const registerTargets = () => {
      for (const target of targets) {
        const n = live!.index.peekNode(target);
        if (n?.tagName === "span" && !n.childNodeIds.length && !live!.index.getNode(target)?.text)
          pointMarkers.add(target);
      }
      if (commentIds.size) {
        const set = awaitingComments.get(chunkId) ?? new Set<string>();
        for (const key of commentIds) set.add(key);
        awaitingComments.set(chunkId, set);
      }
    };
    roots.forEach((root, i) => write(root, descriptor.rootNodeId, i));
    registerTargets();
    const done = () => {
      if (!Object.keys(sequenceEffects).length) {
        const { seqEffects: _effects, ...rest } = descriptor;
        descriptors[descriptors.length - 1] = rest;
      }
    };
    return { chunkId, writer, write, registerTargets, done };
  }
  function append(section: Tree.Element, sectionIndex: number, roots: Tree.Element[], targets: ReadonlySet<string>, commentIds: ReadonlySet<string>, total?: number) {
    begin(section, sectionIndex, roots, targets, commentIds, total).done();
  }
  function openTable(section: Tree.Element, sectionIndex: number, table: Tree.Element, total: number, targets: ReadonlySet<string>, commentIds: ReadonlySet<string>) {
    const batch = begin(section, sectionIndex, [table], targets, commentIds, total);
    let row = 0;
    return {
      chunkId: batch.chunkId,
      append(node: Tree.Element) {
        sync();
        countNumbers(node);
        batch.write(node, batch.chunkId + ".anonymous.0", row++);
        batch.registerTargets();
      },
      rowspan(nodeId: string, value: number) {
        batch.writer.set(nodeId, "attr:rowspan", String(value));
        live!.rowspan(value);
      },
      done: batch.done,
    };
  }

  function finish(snapshot: ContentDocumentSnapshot, stream: boolean): WordChunkStream {
    const metadata = snapshot.metadata as DeepReadonly<WordDocumentMetadata>;
    if (live) {
      complete = true;
      records.clear();
      anchorIndex.clear();
      for (const key of Object.keys(annotationFragments)) delete annotationFragments[key];
      for (const key of Object.keys(annotationChunks)) delete annotationChunks[key];
      sync();
      visit(tree);
    }
    else {
      for (const [sectionIndex, section] of metadata.sections.entries()) {
        const source = nodes.get(section.rootNodeId);
        if (!source)
          throw new DocumentError("InvalidDocument", "A section root is missing.");
        let batch: Tree.Element[] = [], chunk = 0;
        const flush = (): void => {
          if (batch.length) {
            add(`s${sectionIndex}.c${chunk++}`, section.rootNodeId, batch, sectionIndex, ["main"]);
            batch = [];
          }
        };
        for (const child of source.childNodes)
          if (element(child)) {
            const rows: Tree.Element[] = [];
            const tableRows = (n: Tree.Node): void => {
              if (element(n) && n.tagName === "tr")
                rows.push(n);
              else if ("childNodes" in n)
                for (const c of n.childNodes)
                  tableRows(c);
            };
            if (child.tagName === "table")
              tableRows(child);
            if (rows.length > rowLimit) {
              flush();
              add(`s${sectionIndex}.c${chunk++}`, section.rootNodeId, [child], sectionIndex, ["main"], { tableId: id(child)!, from: 0, to: rows.length, total: rows.length });
            }
            else {
              batch.push(child);
              if (batch.length === blocksPerChunk)
                flush();
            }
          }
        flush();
        if (chunk === 0)
          add(`s${sectionIndex}.c0`, section.rootNodeId, [], sectionIndex, ["main"]);
      }
    }
    for (const [index, story] of (metadata.word?.stories ?? []).entries())
      if (story.kind !== "main") {
        const prefix = { header: "hdr", footer: "ftr", footnote: "fn", endnote: "en", comment: "cmt", textBox: "box" }[story.kind], chunkId = ["footnote", "endnote"].includes(story.kind) ? `story.${prefix}` : `story.${prefix}.${index}`;
        const root = nodes.get(story.rootNodeId);
        if (!root)
          continue;
        storyRoots.set(story.rootNodeId, chunkId);
        if (work.has(chunkId)) {
          work.get(chunkId)!.push(root);
          const at = descriptors.findIndex(d => d.chunkId === chunkId), previous = descriptors[at]!;
          descriptors[at] = { ...previous, topNodeIds: [...previous.topNodeIds, story.rootNodeId], storyIds: [...previous.storyIds, story.storyId] };
        }
        else
          add(chunkId, story.rootNodeId, [root], undefined, [story.storyId]);
      }
    const shell = sourceNode(htmlRoot);
    for (const descriptor of descriptors) {
      const roots = work.get(descriptor.chunkId);
      if (!roots) continue;
      const index = indexer(descriptor);
      for (const root of roots) index(root);
    }
    // Nested group children share the outer embed's owner. Walk only drawing
    // ancestors here, while the import tree is still available.
    const drawingDirectory = [];
    for (const drawing of metadata.word?.drawings ?? []) {
      let source = nodes.get(drawing.nodeId), chunkId: string | undefined, parentId: string | undefined, storyRootId: string | undefined;
      if (live && !source) {
        for (let n = live.index.peekNode(drawing.nodeId); n; n = n.parentNodeId ? live.index.peekNode(n.parentNodeId) : undefined) {
          chunkId ??= ownerOf(n.nodeId);
          if (n.nodeId !== drawing.nodeId && n.attributes["data-word-drawing"]) parentId ??= n.nodeId;
        }
      }
      while (source) {
        const nodeId = id(source);
        if (nodeId) {
          chunkId ??= ownerOf(nodeId);
          if (storyRoots.has(nodeId)) { storyRootId = nodeId; break; }
          if (nodeId !== drawing.nodeId && attrs(source)["data-word-drawing"]) parentId ??= nodeId;
        }
        source = source.parentNode && element(source.parentNode) ? source.parentNode : undefined;
      }
      if (chunkId) {
        if (!sealed[chunkId]) nodeChunks.set(drawing.nodeId, chunkId);
        drawingDirectory.push(drawingEntry(drawing, chunkId, parentId, storyRootId));
      }
    }
    for (const comment of metadata.word?.comments ?? []) nativeCommentPoints.set(comment.annotationId, comment.referenceNodeId);
    addAnnotations(snapshot.annotations);
    const sourceAnnotations = new Map(snapshot.annotations.map(a => [a.annotationId, a]));
    const sharedMetadata = { ...metadata, ...(metadata.word ? { word: { ...metadata.word } } : {}) } as unknown as WordDocumentMetadata;
    if (sharedMetadata.word) {
      for (const field of WORD_SCOPED_FIELDS) {
        const entries = (metadata.word as unknown as Record<string, unknown>)[field];
        if (!Array.isArray(entries))
          continue;
        const remaining: unknown[] = [];
        for (const [index, value] of entries.entries()) {
          const nodeId = nativeId(value), commentId = (value as {
            annotationId?: string;
          }).annotationId, annotation = commentId ? sourceAnnotations.get(commentId) : undefined;
          const target = nodeId ? ownerOf(nodeId) : annotation && "nodeId" in annotation.anchor ? ownerOf(annotation.anchor.nodeId) : undefined;
          if (target && (!live || work.has(target) || pending.has(target))) {
            const list = records.get(target) ?? [];
            list.push({ field, index, value: wordValue(value) });
            records.set(target, list);
          }
          else if (!target)
            remaining.push(value);
        }
        (sharedMetadata.word as unknown as Record<string, unknown>)[field] = remaining;
      }
      if (metadata.word?.nativeContent) {
        const fragments = metadata.word.nativeContent.fragments, remaining = [] as unknown[];
        for (const [index, fragment] of fragments.entries()) {
          const chunkId = fragment.nodeId ? ownerOf(fragment.nodeId) : undefined;
          if (!chunkId) {
            remaining.push(fragment);
            continue;
          }
          if (live && !work.has(chunkId) && !pending.has(chunkId)) continue;
          const list = records.get(chunkId) ?? [];
          list.push({ field: "nativeFragments", index, value: wordValue(fragment) });
          records.set(chunkId, list);
        }
        sharedMetadata.word.nativeContent = { ...metadata.word.nativeContent, fragments: remaining } as NonNullable<NonNullable<WordDocumentMetadata["word"]>["nativeContent"]>;
      }
    }
    const revisionChunks: Record<string, string[]> = Object.create(null);
    const revisions = (metadata.word?.revisions ?? []).map(({ revisionId, nodeId, groupId, moveId }) =>
      ({ key: revisionId ?? nodeId, chunkId: ownerOf(nodeId), groupId, moveId }));
    const parents = revisions.map((_, index) => index), groupOwners = new Map<string, number>();
    const component = (index: number): number => parents[index] === index ? index : (parents[index] = component(parents[index]!));
    for (const [index, revision] of revisions.entries())
      for (const key of [...(revision.groupId ? ["group:" + revision.groupId] : []), ...(revision.moveId ? ["move:" + revision.moveId] : [])]) {
        const previous = groupOwners.get(key);
        if (previous === undefined)
          groupOwners.set(key, index);
        else
          parents[component(index)] = component(previous);
      }
    const componentChunks = new Map<number, Set<string>>();
    for (const [index, revision] of revisions.entries()) {
      const root = component(index), chunks = componentChunks.get(root) ?? new Set<string>(), chunkId = revision.chunkId;
      if (chunkId)
        chunks.add(chunkId);
      componentChunks.set(root, chunks);
    }
    for (const [index, revision] of revisions.entries())
      revisionChunks[revision.key] = [...(componentChunks.get(component(index)) ?? [])];
    const bookmarkTargets: NonNullable<WordSharedData["bookmarkTargets"]> = Object.fromEntries((metadata.word?.bookmarks ?? []).flatMap(bookmark => {
      const chunkId = ownerOf(bookmark.startNodeId), descriptor = descriptors.find(d => d.chunkId === chunkId); if (!descriptor) return [];
      let source = nodes.get(bookmark.startNodeId), blockNodeId: string | undefined;
      if (live && !source) {
        for (let n = live.index.peekNode(bookmark.startNodeId); n; n = n.parentNodeId ? live.index.peekNode(n.parentNodeId) : undefined)
          if (descriptor.topNodeIds.includes(n.nodeId)) { blockNodeId = n.nodeId; break; }
      }
      while (source) { const nodeId = id(source); if (nodeId && descriptor.topNodeIds.includes(nodeId)) { blockNodeId = nodeId; break; } source = source.parentNode && element(source.parentNode) ? source.parentNode : undefined; }
      return blockNodeId ? [[bookmark.name, { startNodeId: bookmark.startNodeId, blockNodeId, chunkId: descriptor.chunkId }]] : [];
    }));
    const noteTargets = (metadata.word?.noteReferences??[]).flatMap(ref=>{
      const chunkId = ownerOf(ref.nodeId); return chunkId ? [{...ref,chunkId}]:[];
    });
    const directoryChunks = new Set((metadata.word?.fields ?? []).filter(field => /^\s*(XE|TA)\s/i.test(field.instruction)).map(field => ownerOf(field.nodeId)));
    const directoryOwners = new Set((metadata.word?.fields ?? []).filter(field => isWordDirectoryField(field.instruction)).map(field => ownerOf(field.nodeId)));
    const chunks = descriptors.map(descriptor => ({
      ...descriptor, hasDirectoryEntries: directoryChunks.has(descriptor.chunkId),
      ...(directoryOwners.has(descriptor.chunkId) ? { hasDirectoryFields: true } : {}),
    }));
    const word: Omit<WordSharedData, "nodeChunks"> = { metadata: sharedMetadata, shell, chunks, nodeChunkIndex: { ...sealed, ...createWordNodeChunkIndex(nodeChunks) }, drawingDirectory, ...(noteTargets.length ? {noteTargets}:{}), ...(Object.keys(bookmarkTargets).length ? { bookmarkTargets } : {}), assets: options.assets ?? {}, stylePaths: snapshot.styles.map(s => s.path), revisionChunks, annotationChunks, annotationFragments, blocksPerChunk };
    nodeChunks.clear();
    const themeCss = snapshot.styles.map((style, index) => `/*doffi-style:${index}*/\n${style.css}`).join("\n"), styles = setWordStyles({ colors: {}, fonts: {}, styles: {}, numbering: {} }, themeCss, word);
    function* generateSnapshots(): Generator<KernelChunkSnapshot> {
      // The index is no longer needed for global lookups. Retain the
      // empty-chunk ancestry and exact native point markers used by makeSnapshot.
      const keep = new Set<string | undefined>(nativeCommentPoints.values());
      for (const descriptor of descriptors) if (!work.get(descriptor.chunkId)?.length) keep.add(descriptor.ownerNodeId);
      for (const id of nodes.keys()) if (!keep.has(id)) nodes.delete(id);
      for (const descriptor of descriptors) {
        if (live && descriptor.sectionIndex !== undefined) {
          const writer = pending.get(descriptor.chunkId);
          if (writer) {
            yield writer.seal();
            pending.delete(descriptor.chunkId);
          }
          continue;
        }
        const result = makeSnapshot(descriptor);
        records.delete(descriptor.chunkId);
        anchorIndex.delete(descriptor.chunkId);
        // Only a private clone can be pruned. Streamed core trees are borrowed.
        if (!borrowed) for (const root of work.get(descriptor.chunkId)!) {
          const owner = storyRoots.get(id(root) ?? "");
          if (!owner || owner === descriptor.chunkId) root.childNodes.length = 0;
        }
        work.delete(descriptor.chunkId);
        yield result;
      }
    }
    const snapshots = stream ? generateSnapshots() : [...generateSnapshots()];
    return { styles, snapshots, manifest: { formatVersion: 2, documentId: snapshot.manifest.documentId, kind: "document", outline, chunkIndex: Object.fromEntries(descriptors.map(d => [d.chunkId, { snapshotPath: `chunks/${d.chunkId}.snap.bin`, opLogPath: `chunks/${d.chunkId}.oplog.bin` }])), assetIndex: Object.fromEntries(Object.values(options.assets ?? {}).map(a => [a.sha256, { mimeType: a.mimeType, byteLength: a.byteLength }])), versionVector: {} } };
  }
  return { resolver, append, openTable, flush, comment, finish, connectors };
}

/** Stateful native input. The returned writer accepts only committed subtrees.
 * It shares descriptor, numbering, indexing, projection and snapshot code with
 * createWordChunkPlan. No parse5 object crosses the package boundary. */
export function createWordChunkStream(input: {
  manifest: ContentDocumentManifest;
  metadata: WordDocumentMetadata & { word: WordMetadata };
  root: ContentTreeNode;
  files: DocumentPackage;
  limits: DocumentReadLimits;
  stylesheet: string;
  options: WordChunkModelOptions;
  stage: (snapshot: KernelChunkSnapshot) => void;
}) {
  const { options, manifest, metadata, limits } = input;
  const capacity = options.blocksPerChunk ?? DEFAULT_WORD_BLOCKS_PER_CHUNK;
  const rowLimit = options.tableRowsPerChunk ?? capacity;
  if (![capacity, rowLimit].every(n => Number.isSafeInteger(n) && n > 0))
    throw new DocumentError("InvalidOperation", "Word chunk capacities must be positive integers.");
  const live = wordStreamTree(manifest, input.root, metadata.locale, input.files, limits);
  const main = live.article.childNodes[0] as Tree.Element;
  const source = { metadata, styles: [{ path: manifest.styles[0]!, css: input.stylesheet }] };
  const plan = partitionWord(source, live.tree, options, limits, capacity, rowLimit, true, live);
  const budget = { nodes: 0 };
  const hold = new Set<string>();
  let section: Tree.Element, sectionIndex = -1, hasChunk = false;
  let batch: Tree.Element[] = [];
  const targets = new Set<string>();
  const pendingComments = new Set<string>();
  function flush(total?: number) {
    if (!batch.length && hasChunk) return;
    plan.append(section, sectionIndex, batch, targets, pendingComments, total);
    batch = [];
    targets.clear();
    pendingComments.clear();
    section.childNodes.length = 0;
    hasChunk = true;
  }
  return {
    section(node: ContentTreeNode) {
      // Section properties arrive at the end, including residuals owned by the first chunk.
      if (sectionIndex >= 0) {
        flush();
        hold.delete(`s${sectionIndex}.c0`);
      }
      sectionIndex++;
      hold.add(`s${sectionIndex}.c0`);
      section = live.append(main, node);
      hasChunk = false;
    },
    commit(css: string, connectors: readonly string[]) {
      if (css) plan.resolver.appendRules(css, limits, budget);
      for (const id of connectors) plan.connectors.add(id);
    },
    append(node: ContentTreeNode, anchored: ReadonlySet<string>, commentIds: ReadonlySet<string>) {
      const total = node.tag === "table" ? node.children.filter(c => typeof c !== "string" && c.tag === "tr").length : 0;
      if (total > rowLimit && batch.length) flush();
      for (const id of anchored) targets.add(id);
      for (const key of commentIds) pendingComments.add(key);
      batch.push(live.append(section, node, targets));
      if (total > rowLimit) flush(total);
      else if (batch.length >= capacity) flush();
    },
    table(node: ContentTreeNode, total: number) {
      if (batch.length) flush();
      const table = live.append(section, node);
      const body = live.append(table, { tag: "tbody", attrs: {}, children: [] }, undefined, true);
      const writer = plan.openTable(section, sectionIndex, table, total, targets, pendingComments);
      hasChunk = true;
      return {
        rowspan: writer.rowspan,
        append(row: ContentTreeNode, anchored: ReadonlySet<string>, commentIds: ReadonlySet<string>) {
          for (const id of anchored) targets.add(id);
          for (const key of commentIds) pendingComments.add(key);
          writer.append(live.append(body, row, targets));
          body.childNodes.length = 0;
          targets.clear();
          pendingComments.clear();
        },
        done() {
          writer.done();
          section.childNodes.length = 0;
        },
      };
    },
    comment(annotation: ContentDocumentSnapshot["annotations"][number], index: number, binding: NonNullable<WordMetadata["comments"]>[number]) {
      plan.comment(annotation, { field: "comments", index, value: wordValue(binding) });
    },
    drain() { plan.flush(hold, input.stage); },
    finish(auxiliary: readonly ContentTreeNode[], annotations: ContentDocumentSnapshot["annotations"], stylesheet: string,
      assetLengths: ReadonlyMap<string, number>) {
      flush();
      const auxiliaryTargets = new Set<string>();
      for (const { anchor } of annotations) {
        if ("nodeId" in anchor) auxiliaryTargets.add(anchor.nodeId);
        if (anchor.kind === "text-set") for (const range of anchor.ranges) auxiliaryTargets.add(range.nodeId);
      }
      for (const story of auxiliary) live.append(live.article, story, auxiliaryTargets);
      const checked = live.finish(metadata, annotations, stylesheet, assetLengths);
      const result = plan.finish({ manifest, metadata: checked.metadata, html: "", annotations: checked.annotations,
        styles: [{ path: manifest.styles[0]!, css: checked.style }] }, true);
      for (const snapshot of result.snapshots) input.stage(snapshot);
      return { manifest: result.manifest, styles: result.styles };
    },
  };
}
