import { itemKey } from "../kernel/fugue-text.js";
import { drawingEntry } from "./drawing-directory.js";
import { wordCssMarks, wordNativeMarkProperties } from "./mark-css.js";
import { parse, type DefaultTreeAdapterTypes as Tree } from "parse5";
import { htmlTextContent } from "../internal/html-utils.js";
import { contentSource } from "../document/model-source.js";
import { parse as parseCss, generate } from "css-tree";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import type { ItemId, KernelChunkSnapshot, KernelMarkKey, KernelValue, OpEnvelope } from "../kernel/types.js";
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
  const metadata = snapshot.metadata as DeepReadonly<WordDocumentMetadata>, tree = contentSource(model)?.html.cloneTree?.() ?? parse(snapshot.html), nodes = new Map<string, Tree.Element>();
  if (stream) contentSource(model)?.html.releaseTree?.();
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
  visit(tree);
  // Native Office links are inert source containers or ordered marker ranges.
  // Resolve them while partitioning, so a later cold projection needs no peers.
  type NativeLink = { nodeId: string; target: string; from: number; to: number; index: number };
  const linkContainers = new Map<string, NativeLink>(), linkRanges: NativeLink[] = [];
  for (const [index, link] of (metadata.word?.hyperlinks ?? []).entries()) {
    if (!link.target) continue;
    const start = nodes.get(link.nodeId), from = start ? sourceOrder.get(start) : undefined, to = subtreeEnds.get(link.endNodeId ?? link.nodeId);
    if (from === undefined || to === undefined || to <= from) continue;
    const value = { nodeId: link.nodeId, target: link.target, from, to, index };
    if (link.endNodeId) linkRanges.push(value); else linkContainers.set(link.nodeId, value);
  }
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
  const descriptors: WordChunkDescriptor[] = [], nodeChunks: Record<string, string> = Object.create(null) as Record<string, string>, owners = new Map<string, string[]>(), work = new Map<string, Tree.Element[]>();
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
    nodeChunks[ownerNodeId] ??= chunkId;
    work.set(chunkId, roots);
    const chunks = owners.get(ownerNodeId) ?? [];
    chunks.push(chunkId);
    owners.set(ownerNodeId, chunks);
    for (const root of roots)
      countNumbers(root);
    if (!Object.keys(sequenceEffects).length) { const { seqEffects: _effects, ...withoutEffects } = descriptor; descriptors[descriptors.length - 1] = withoutEffects; }
  };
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
  const storyRoots = new Map<string, string>();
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
  const shell = sourceNode(htmlRoot), outline: WordChunkPlan["manifest"]["outline"][number][] = [];
  // Establish cross-chunk ownership before allocating any kernel. Mirror the
  // paragraph/opaque boundaries of build and flatten, including nested stories.
  for (const descriptor of descriptors) {
    let serial = 0;
    const index = (node: Tree.Element, inline: boolean): void => {
      const sourceId = id(node), story = sourceId && storyRoots.get(sourceId);
      if (!inline && story && story !== descriptor.chunkId) return;
      const nodeId = sourceId ?? (inline ? undefined : `${descriptor.chunkId}.anonymous.${serial++}`);
      if (nodeId) nodeChunks[nodeId] = descriptor.chunkId;
      const paragraph = !inline && paragraphTags.has(node.tagName);
      if (paragraph) {
        const level = /^h[1-6]$/.test(node.tagName) ? Number(node.tagName[1]) : attrs(node)["data-word-outline-level"] ? Number(attrs(node)["data-word-outline-level"]) + 1 : 0;
        if (level > 0 && level <= 9)
          outline.push({ nodeId: nodeId!, chunkId: descriptor.chunkId, level, title: sourceId ? htmlTextContent(node) : node.childNodes.map(anonymousTitle).join("") });
      } else if (embedKind(node)) return;
      for (const child of node.childNodes) if (element(child)) index(child, inline || paragraph);
    };
    for (const root of work.get(descriptor.chunkId)!) index(root, false);
  }
  const revisionNodes = new Map((metadata.word?.revisions ?? []).map(revision => [revision.nodeId, revision]));
  const resolver = new SourceStyleResolver(snapshot.styles.map(style => style.css), contentSource(model)?.limits ?? DEFAULT_DOCUMENT_READ_LIMITS, new Set(revisionNodes.keys())), styleNodes = new WeakMap<Tree.Element, SourceStyleNode>();
  const styleNode = (node: Tree.Element): SourceStyleNode => {
    let value = styleNodes.get(node);
    if (!value) {
      value = { tag: node.tagName, attrs: attrs(node), parent: node.parentNode && element(node.parentNode) ? styleNode(node.parentNode) : undefined };
      styleNodes.set(node, value);
    }
    return value;
  };
  const records = new Map<string, WordRecord[]>();
  const makeSnapshot = (descriptor: WordChunkDescriptor): KernelChunkSnapshot => {
    const chunkId = descriptor.chunkId, kernel = createDocumentKernel({ actorId: `word-import:${chunkId}`, actorKind: "system" });
    const batch: OpEnvelope[] = [];
    const local = (payload: Parameters<typeof kernel.createLocalOp>[1]): OpEnvelope => {
      const op = kernel.createLocalOp(chunkId, payload);
      batch.push(op);
      return op;
    };
    const drawingItems = new Map<string, string>();
    const originsByNode = new Map<string, { paragraphId: string; from: number; to: number; sourceFrom: number; sourceTo: number }[]>();
    const anchors = anchorIndex.get(chunkId);
    let textTail: ItemId | null = null;
    const appendText = (text: string): OpEnvelope => {
      const op = local({ kind: "text-insert", left: textTail, right: null, text });
      textTail = { actor: op.opId.actor, seq: op.opId.seq + text.length - 1 }; return op;
    };
    const set = (nodeId: string, key: string, value: unknown): void => { local({ kind: "map-set", nodeId, key, value: wordValue(value) }); };
    local({ kind: "tree-create", nodeId: descriptor.rootNodeId, parentId: null, position: "0", nodeKind: "section-slice" });
    let serial = 0;
    const profileKeys = new Map<string, string>(), profiles: Record<string, KernelValue> = {};
    const build = (node: Tree.Element, parentId: string, position: number): void => {
      const nodeId = id(node) ?? `${descriptor.chunkId}.anonymous.${serial++}`, otherStory = id(node) ? storyRoots.get(id(node)!) : undefined;
      if (otherStory && otherStory !== descriptor.chunkId)
        return;
      const kind = paragraphTags.has(node.tagName) ? node.tagName.startsWith("h") ? "heading" : "paragraph" : node.tagName === "table" ? "table" : node.tagName === "tr" ? "row" : ["td", "th"].includes(node.tagName) ? "cell" : "container";
      local({ kind: "tree-create", nodeId, parentId, position: String(position).padStart(8, "0"), nodeKind: kind });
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
        const text = WORD_V3_SEPARATOR + flattened.map(piece => piece.text).join("") + WORD_V3_SEPARATOR, insertion = appendText(text.slice(0, 1000000)), at = (index: number): ItemId => ({ actor: insertion.opId.actor, seq: insertion.opId.seq + index });
        for (let inserted = 1000000; inserted < text.length; inserted += 1000000)
          appendText(text.slice(inserted, inserted + 1000000));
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
              drawingItems.set(itemKey(at(cursor)),source.attributes["data-node-id"]);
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
            local({ kind: "mark", start: at(range.from), end: at(range.to - 1), key, value: range.value, expand: "none", context: [] });
        set(nodeId, "origins", origins);
        set(nodeId, "embeds", embeds);
      }
      else {
        const opaque = embedKind(node);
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
    for (const [position, root] of work.get(descriptor.chunkId)!.entries())
      build(root, descriptor.rootNodeId, position);
    set(descriptor.rootNodeId, "markProfiles", profiles);
    const ancestry: WordSourceElement[] = [];
    let parent: Tree.ParentNode | undefined = work.get(descriptor.chunkId)![0]?.parentNode ?? nodes.get(descriptor.ownerNodeId);
    while (parent) {
      if (element(parent))
        ancestry.unshift(ownElement(parent));
      parent = "parentNode" in parent ? parent.parentNode ?? undefined : undefined;
    }
    set(descriptor.rootNodeId, "styleAncestry", ancestry);

    const values = records.get(chunkId) ?? [];
    for (const record of values) if (record.field === "nativeFragments") {
      const fragment = record.value as { nodeId: string; nativeId: string; assetPath: string };
      const asset = options.assets?.[fragment.assetPath];
      set(fragment.nodeId, `nativeResidual:${fragment.nativeId}`, { nativeId: fragment.nativeId, assetPath: fragment.assetPath, ...(asset ? { sha256: asset.sha256 } : {}) });
    }
    for (const record of values) {
      local({ kind: "map-set", nodeId: descriptor.rootNodeId, key: `record:${record.field}:${record.index}`, value: wordValue(record) });
      const value = record.value as Record<string, KernelValue>;
      if (record.field === "tables" && typeof value.nodeId === "string")
        for (const key of ["grid", "lookMask", "rowBandSize", "columnBandSize"])
          if (value[key] !== undefined)
            local({ kind: "map-set", nodeId: value.nodeId, key, value: value[key]! });
    }
    kernel.applyLocalOps(batch);
    if (!anchors) return kernel.exportChunk(chunkId);
    batch.length = 0;
    const text = kernel.text(chunkId), projection = kernel.projectChunk(chunkId);
    for (const { annotation, nodeId, ranges } of anchors) {
      const resolved: { from: number; to: number }[] = [];
      for (const target of ranges) {
        const positions = originsByNode.get(target.nodeId) ?? [], paragraphId = positions[0]?.paragraphId??(projection.properties[target.nodeId]?.textRange?target.nodeId:undefined), range = paragraphId ? projection.properties[paragraphId]?.textRange as unknown as WordParagraphItemRange | undefined : undefined;
        if (!range || target.to < target.from)
          continue;
        const base = text.positions(range.start, range.start)!.to, sourceBase = positions.length?Math.min(...positions.map(p => p.sourceFrom)):0;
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
      if(!ranges.length&&nodeId&&nativeCommentPoints.get(annotation.annotationId)===nodeId&&nodes.get(nodeId)?.tagName==="span"&&nodes.get(nodeId)!.childNodes.length===0){
        const position=originsByNode.get(nodeId)?.[0],range=position?projection.properties[position.paragraphId]?.textRange as unknown as WordParagraphItemRange|undefined:undefined;
        if(position&&range){const from=text.positions(range.start,range.start)!.to+position.from;resolved.push({from,to:from});}
      }
      const valid = resolved.filter(range => range.to > range.from && range.to <= text.length), anchor: import("../kernel/types.js").ItemRangeAnchor | import("../kernel/types.js").MovableContainerAnchor = resolved.length===1&&resolved[0]!.from===resolved[0]!.to?{kind:"item-range",chunkId,start:text.itemAt(resolved[0]!.from-1),end:text.itemAt(resolved[0]!.from),bias:"after",quoteFallback:"",collapsed:true}:valid.length ? { kind: "item-range", chunkId, start: text.itemAt(valid[0]!.from), end: text.itemAt(valid[valid.length - 1]!.to - 1), bias: "after", quoteFallback: ranges.map(r => r.quote).join(""), originalSpans: valid.flatMap(range => text.deletePayload(range.from, range.to).spans) } : { kind: "node-item", nodeId: ranges[0]?.nodeId ?? nodeId! };
      // DOCX writes an object comment as the exact atomic range of
      // its drawing. Recover the movable target instead of a text range.
      const objectId=anchor.kind==="item-range" && !anchor.collapsed && valid.length===1 && valid[0]!.to===valid[0]!.from+1
        ? drawingItems.get(itemKey(anchor.start)) : undefined;
      const value = { annotationId: annotation.annotationId, chunkId, anchor:objectId?{kind:"node-item",nodeId:objectId}:anchor, ...(annotation.anchor.kind==="region"?{region:annotation.anchor}:{}), body: "instruction" in annotation ? annotation.instruction ?? "" : "", status: annotation.status, original: annotation };
      local({ kind: "map-set", nodeId: `annotation:${annotation.annotationId}`, key: "annotation", value: wordValue(value) });
    }
    kernel.applyLocalOps(batch);
    return kernel.exportChunk(chunkId);
  };
  // Nested group children share the outer embed's owner. Walk only drawing
  // ancestors here, while the import tree is still available.
  const drawingDirectory = [];
  for (const drawing of metadata.word?.drawings ?? []) {
    let source = nodes.get(drawing.nodeId), chunkId: string | undefined, parentId: string | undefined, storyRootId: string | undefined;
    while (source) {
      const nodeId = id(source);
      if (nodeId) {
        chunkId ??= nodeChunks[nodeId];
        if (storyRoots.has(nodeId)) { storyRootId = nodeId; break; }
        if (nodeId !== drawing.nodeId && attrs(source)["data-word-drawing"]) parentId ??= nodeId;
      }
      source = source.parentNode && element(source.parentNode) ? source.parentNode : undefined;
    }
    if (chunkId) {
      nodeChunks[drawing.nodeId] = chunkId;
      drawingDirectory.push(drawingEntry(drawing, chunkId, parentId, storyRootId));
    }
  }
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
        const target = nodeId ? nodeChunks[nodeId] : annotation && "nodeId" in annotation.anchor ? nodeChunks[annotation.anchor.nodeId] : undefined;
        if (target) {
          const list = records.get(target) ?? [];
          list.push({ field, index, value: wordValue(value) });
          records.set(target, list);
        }
        else
          remaining.push(value);
      }
      (sharedMetadata.word as unknown as Record<string, unknown>)[field] = remaining;
    }
    if (metadata.word?.nativeContent) {
      const fragments = metadata.word.nativeContent.fragments, remaining = [] as unknown[];
      for (const [index, fragment] of fragments.entries()) {
        const chunkId = fragment.nodeId ? nodeChunks[fragment.nodeId] : undefined;
        if (!chunkId) {
          remaining.push(fragment);
          continue;
        }
        const list = records.get(chunkId) ?? [];
        list.push({ field: "nativeFragments", index, value: wordValue(fragment) });
        records.set(chunkId, list);
      }
      sharedMetadata.word.nativeContent = { ...metadata.word.nativeContent, fragments: remaining } as NonNullable<NonNullable<WordDocumentMetadata["word"]>["nativeContent"]>;
    }
  }
  const revisionChunks: Record<string, string[]> = Object.create(null) as Record<string, string[]>, annotationChunks: Record<string, string> = Object.create(null) as Record<string, string>;
  const revisions = metadata.word?.revisions ?? [], parents = revisions.map((_, index) => index), groupOwners = new Map<string, number>();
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
    const root = component(index), chunks = componentChunks.get(root) ?? new Set<string>(), chunkId = nodeChunks[revision.nodeId];
    if (chunkId)
      chunks.add(chunkId);
    componentChunks.set(root, chunks);
  }
  for (const [index, revision] of revisions.entries())
    revisionChunks[revision.revisionId ?? revision.nodeId] = [...(componentChunks.get(component(index)) ?? [])];
  const annotationFragments: Record<string, string[]> = {};
  const nativeCommentPoints=new Map((metadata.word?.comments??[]).map(comment=>[comment.annotationId,comment.referenceNodeId]));
  type SourceRange = Extract<(typeof snapshot.annotations)[number]["anchor"], { kind: "text" }>;
  const anchorIndex = new Map<string, { annotation: (typeof snapshot.annotations)[number]; nodeId: string | undefined; ranges: Omit<SourceRange, "kind">[] }[]>();
  for (const annotation of snapshot.annotations) {
    const sourceRanges = annotation.anchor.kind === "text" ? [annotation.anchor] : annotation.anchor.kind === "text-set" ? annotation.anchor.ranges : [], groups = new Map<string, (typeof sourceRanges)[number][]>();
    for (const range of sourceRanges) {
      const chunkId = nodeChunks[range.nodeId];
      if (!chunkId)
        continue;
      const group = groups.get(chunkId) ?? [];
      group.push(range);
      groups.set(chunkId, group);
    }
    const nodeId = "nodeId" in annotation.anchor ? annotation.anchor.nodeId : "nodeIds" in annotation.anchor ? annotation.anchor.nodeIds[0] : undefined;
    if (!groups.size && nodeId && nodeChunks[nodeId])
      groups.set(nodeChunks[nodeId]!, []);
    for (const [chunkId, ranges] of groups) {
      annotationChunks[annotation.annotationId] ??= chunkId;
      (annotationFragments[annotation.annotationId] ??= []).push(chunkId);
      const targets = anchorIndex.get(chunkId) ?? [];
      targets.push({ annotation, nodeId, ranges });
      anchorIndex.set(chunkId, targets);
    }
  }
  const bookmarkTargets: NonNullable<WordSharedData["bookmarkTargets"]> = Object.fromEntries((metadata.word?.bookmarks ?? []).flatMap(bookmark => {
    const chunkId = nodeChunks[bookmark.startNodeId], descriptor = descriptors.find(d => d.chunkId === chunkId); if (!descriptor) return [];
    let source = nodes.get(bookmark.startNodeId), blockNodeId: string | undefined;
    while (source) { const nodeId = id(source); if (nodeId && descriptor.topNodeIds.includes(nodeId)) { blockNodeId = nodeId; break; } source = source.parentNode && element(source.parentNode) ? source.parentNode : undefined; }
    return blockNodeId ? [[bookmark.name, { startNodeId: bookmark.startNodeId, blockNodeId, chunkId: descriptor.chunkId }]] : [];
  }));
  const noteTargets = (metadata.word?.noteReferences??[]).flatMap(ref=>{
    const chunkId = nodeChunks[ref.nodeId]; return chunkId ? [{...ref,chunkId}]:[];
  });
  const directoryChunks = new Set((metadata.word?.fields ?? []).filter(field => /^\s*(XE|TA)\s/i.test(field.instruction)).map(field => nodeChunks[field.nodeId]));
  const directoryOwners = new Set((metadata.word?.fields ?? []).filter(field => isWordDirectoryField(field.instruction)).map(field => nodeChunks[field.nodeId]));
  const chunks = descriptors.map(descriptor => ({
    ...descriptor, hasDirectoryEntries: directoryChunks.has(descriptor.chunkId),
    ...(directoryOwners.has(descriptor.chunkId) ? { hasDirectoryFields: true } : {}),
  }));
  const word: WordSharedData = { metadata: sharedMetadata, shell, chunks, nodeChunks, drawingDirectory, ...(noteTargets.length ? {noteTargets}:{}), ...(Object.keys(bookmarkTargets).length ? { bookmarkTargets } : {}), assets: options.assets ?? {}, stylePaths: snapshot.styles.map(s => s.path), revisionChunks, annotationChunks, annotationFragments, blocksPerChunk };
  const themeCss = snapshot.styles.map((style, index) => `/*doffi-style:${index}*/\n${style.css}`).join("\n"), styles = setWordStyles({ colors: {}, fonts: {}, styles: {}, numbering: {} }, themeCss, word);
  function* generateSnapshots(): Generator<KernelChunkSnapshot> {
    // The private clone is no longer needed for global lookups. Retain the
    // empty-chunk ancestry and exact native point markers used by makeSnapshot.
    const keep = new Set<string | undefined>(nativeCommentPoints.values());
    for (const descriptor of descriptors) if (!work.get(descriptor.chunkId)!.length) keep.add(descriptor.ownerNodeId);
    for (const id of nodes.keys()) if (!keep.has(id)) nodes.delete(id);
    for (const descriptor of descriptors) {
      const result = makeSnapshot(descriptor);
      records.delete(descriptor.chunkId);
      anchorIndex.delete(descriptor.chunkId);
      // Nested stories are rooted independently in work; preserve their ancestry
      // links while releasing completed paragraph and table descendants.
      for (const root of work.get(descriptor.chunkId)!) {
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
