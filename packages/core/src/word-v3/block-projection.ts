import { hasWordObject } from "./drawing-connections.js";
import { wordMarkCssEntries, wordDecorationRun, wordHasDecorationOverride } from "./mark-css.js";
import { DocumentError } from "../errors.js";
import { escapeHtmlWithCr as escapeHtml } from "../internal/html-utils.js";
import type { ChunkProjectionSnapshot, ItemId, ItemSpan, KernelTextRun, KernelValue } from "../kernel/types.js";
import { wordParagraphTag } from "./chunk-model.js";
import type { WordAnnotation, WordAnnotationView, WordChunkView, WordEmbed, WordInlineOrigin, WordInlineRun, WordNodeView, WordRecord, WordSourceElement, WordSourceNode, WordStyles, WordParagraphItemRange } from "./types.js";
const same = (a: ItemId, b: ItemId): boolean => a.actor === b.actor && a.seq === b.seq;
interface IndexedRun {
  readonly run: KernelTextRun;
  readonly offset: number;
}
/** A per-projection interval index, never a second authoritative text state. */
export class WordTextIndex {
  private readonly actors = new Map<string, IndexedRun[]>();
  private readonly visible: IndexedRun[] = [];
  private readonly aliases: {
    source: ItemId;
    target: ItemId;
    length: number;
  }[] = [];
  readonly length: number;
  constructor(readonly snapshot: ChunkProjectionSnapshot) {
    let offset = 0;
    for (const run of snapshot.runs) {
      const entry = { run, offset }, actor = this.actors.get(run.start.actor) ?? [];
      actor.push(entry);
      this.actors.set(run.start.actor, actor);
      if (!run.deleted && run.text.length) {
        this.visible.push(entry);
        offset += run.text.length;
      }
    }
    for (const actor of this.actors.values())
      actor.sort((a, b) => a.run.start.seq - b.run.start.seq);
    this.length = offset;
    const pending = new Map(snapshot.suggestions.map(h => [h.hunkId, h.status]));
    if (!pending.size) return;
    const chosen = new Map<string, {
      source: ItemId;
      target: ItemId;
      length: number;
      clock: number;
      decision: ItemId;
    }>();
    for (const properties of Object.values(snapshot.properties))
      for (const [key, value] of Object.entries(properties))
        if (key.startsWith("word-item-alias:"))
          for (const alias of value as unknown as {
            hunkId: string;
            source: ItemId;
            target: ItemId;
            length: number;
            clock: number;
            decision: ItemId;
          }[]) {
            if (pending.get(alias.hunkId) !== "accepted")
              continue;
            const old = chosen.get(alias.hunkId);
            if (!old || alias.clock > old.clock || alias.clock === old.clock && (alias.decision.actor > old.decision.actor || alias.decision.actor === old.decision.actor && alias.decision.seq > old.decision.seq))
              chosen.set(alias.hunkId, alias);
          }
    this.aliases.push(...chosen.values());
  }
  locate(item: ItemId): {
    readonly offset: number;
    readonly deleted: boolean;
  } | undefined {
    const alias = this.aliases.find(a => a.source.actor === item.actor && item.seq >= a.source.seq && item.seq < a.source.seq + a.length);
    if (alias)
      item = { actor: alias.target.actor, seq: alias.target.seq + item.seq - alias.source.seq };
    const runs = this.actors.get(item.actor);
    if (!runs)
      return undefined;
    let lo = 0, hi = runs.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (runs[mid]!.run.start.seq <= item.seq)
        lo = mid + 1;
      else
        hi = mid;
    }
    const entry = runs[lo - 1];
    if (!entry || item.seq >= entry.run.start.seq + (entry.run.length ?? entry.run.text.length))
      return undefined;
    return { offset: entry.offset + (entry.run.deleted ? 0 : item.seq - entry.run.start.seq), deleted: entry.run.deleted };
  }
  itemAt(index: number): ItemId {
    if (!Number.isInteger(index) || index < 0 || index >= this.length)
      throw new DocumentError("InvalidOperation", "Text offset is outside the loaded chunk.");
    let lo = 0, hi = this.visible.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (this.visible[mid]!.offset <= index)
        lo = mid + 1;
      else
        hi = mid;
    }
    const entry = this.visible[lo - 1]!;
    return { actor: entry.run.start.actor, seq: entry.run.start.seq + index - entry.offset };
  }
  spans(from: number, to: number): readonly ItemSpan[] {
    const result: ItemSpan[] = [];
    if (to <= from)
      return result;
    let low = 0, high = this.visible.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (this.visible[mid]!.offset + this.visible[mid]!.run.text.length <= from)
        low = mid + 1;
      else
        high = mid;
    }
    for (let i = low; i < this.visible.length; i++) {
      const { run, offset } = this.visible[i]!;
      if (offset >= to)
        break;
      const a = Math.max(from, offset), b = Math.min(to, offset + run.text.length);
      if (b > a)
        result.push({ start: { actor: run.start.actor, seq: run.start.seq + a - offset }, length: b - a });
    }
    return result;
  }
  surviving(spans: readonly ItemSpan[]): boolean {
    return spans.some(span => {
      const alias = this.aliases.find(a => a.source.actor === span.start.actor && span.start.seq >= a.source.seq && span.start.seq < a.source.seq + a.length);
      if (alias)
        span = { start: { actor: alias.target.actor, seq: alias.target.seq + span.start.seq - alias.source.seq }, length: span.length };
      return (this.actors.get(span.start.actor) ?? []).some(({ run }) => !run.deleted && run.start.seq < span.start.seq + span.length && run.start.seq + run.text.length > span.start.seq);
    });
  }
  range(start: ItemId, end: ItemId): {
    from: number;
    to: number;
  } | undefined {
    const a = this.locate(start), b = this.locate(end);
    if (!a || !b)
      return undefined;
    return { from: Math.min(a.offset, b.offset), to: Math.max(a.offset + (a.deleted ? 0 : 1), b.offset + (b.deleted ? 0 : 1)) };
  }
}
function paragraphRuns(node: {
  textRange: WordParagraphItemRange;
}, properties: Readonly<Record<string, KernelValue>>, snapshot: ChunkProjectionSnapshot, index: WordTextIndex, profiles: Readonly<Record<string, KernelValue>>): {
  text: string;
  from: number;
  to: number;
  runs: WordInlineRun[];
} {
  const start = index.locate(node.textRange.start), end = index.locate(node.textRange.end);
  if (!start || !end)
    return { text: "", from: 0, to: 0, runs: [] };
  const from = start.offset + (start.deleted ? 0 : 1), to = Math.max(from, end.offset), text = snapshot.text.slice(from, to);
  const origins = (properties.origins ?? []) as unknown as readonly WordInlineOrigin[], embeds = (properties.embeds ?? []) as unknown as readonly WordEmbed[];
  const ranges = origins.map(origin => ({ ...index.range(origin.start, origin.end), path: origin.path, hyperlinkNodeId: origin.hyperlinkNodeId, sourceMarks: profiles[origin.markProfile ?? ""] as Readonly<Record<string, KernelValue>> | undefined })).filter((r): r is {
    from: number;
    to: number;
    path: readonly WordSourceElement[];
    hyperlinkNodeId: string | undefined;
    sourceMarks: Readonly<Record<string, KernelValue>> | undefined;
  } => r.from !== undefined && r.to !== undefined && r.to > from && r.from < to).sort((a, b) => a.from - b.from);
  const objects = embeds.map(embed => ({ embed, position: index.locate(embed.itemId) })).filter(entry => entry.position && !entry.position.deleted && entry.position.offset >= from && entry.position.offset < to);
  const marks = snapshot.marks.filter(mark => mark.from < to && mark.to > from), boundaries = new Set<number>([from, to]);
  for (const range of ranges) {
    boundaries.add(Math.max(from, range.from));
    boundaries.add(Math.min(to, range.to));
  }
  for (const { position } of objects) {
    boundaries.add(position!.offset);
    boundaries.add(position!.offset + 1);
  }
  for (const mark of marks) {
    boundaries.add(Math.max(from, mark.from));
    boundaries.add(Math.min(to, mark.to));
  }
  const points = [...boundaries].sort((a, b) => a - b), runs: WordInlineRun[] = [], objectMap = new Map(objects.map(entry => [entry.position!.offset, entry.embed])), events = marks.flatMap(mark => [{ at: Math.max(from, mark.from), add: true, mark }, { at: Math.min(to, mark.to), add: false, mark }]).sort((a, b) => a.at - b.at || Number(a.add) - Number(b.add));
  let previousPath: readonly WordSourceElement[] = [], originIndex = 0, eventIndex = 0;
  const active: Record<string, KernelValue> = {};
  for (let i = 0; i < points.length - 1; i++) {
    const a = points[i]!, b = points[i + 1]!;
    if (b <= a)
      continue;
    while (originIndex < ranges.length && ranges[originIndex]!.to <= a)
      originIndex++;
    const candidate = ranges[originIndex], origin = candidate && candidate.from <= a && candidate.to >= b ? candidate : undefined, object = objectMap.get(a);
    let path = object?.path ?? origin?.path ?? (previousPath.length ? previousPath : candidate?.path ?? []);
    while (eventIndex < events.length && events[eventIndex]!.at <= a) {
      const event = events[eventIndex++]!, value = event.mark.value;
      if (event.add)
        active[event.mark.key] = value && typeof value === "object" && !Array.isArray(value) && (value as Record<string, KernelValue>).wordReset === true ? ["bold", "italic", "underline", "strike", "dstrike", "vanish", "snapToGrid", "openTypeContextualAlternates", "csBold", "csItalic"].includes(event.mark.key) ? false : null : value;
      else
        delete active[event.mark.key];
    }
    const values = { ...active };
    if (values.hyperlink === null)
      path = path.filter(p => p.tagName !== "a");
    runs.push({ from: a - from, to: b - from, text: snapshot.text.slice(a, b), path, marks: values, ...(origin?.sourceMarks ? { sourceMarks: origin.sourceMarks } : {}), ...(origin?.hyperlinkNodeId ? { sourceHyperlinkNodeId: origin.hyperlinkNodeId } : {}), ...(object ? { embed: object } : {}) });
    previousPath = path;
  }
  return { text, from, to, runs };
}
/** Projects only this snapshot; no store access or dependence on unloaded chunks. */
export function projectWordChunk(snapshot: ChunkProjectionSnapshot, _styles: WordStyles, index = new WordTextIndex(snapshot)): WordChunkView {
  const rootProperties = snapshot.properties[snapshot.nodes.find(node => node.parentId === null)?.nodeId ?? ""] ?? {}, inlineFormats = new Map(Object.entries(rootProperties).filter(([key]) => key.startsWith("inline-format:")).map(([key, value]) => [key.slice(14), value as unknown as WordSourceElement])), unwrapped = new Set(Object.entries(rootProperties).flatMap(([key, value]) => {
    if (!key.startsWith("record:review:"))
      return [];
    const record = value as unknown as {
      value: {
        revision: {
          nodeId: string;
          kind: string;
        };
      };
    };
    return record.value.revision.kind === "format" ? [] : [record.value.revision.nodeId];
  }));
  const path = (input: readonly WordSourceElement[]): readonly WordSourceElement[] => input.filter(element => !unwrapped.has(element.attributes["data-node-id"] ?? "")).map(element => inlineFormats.get(element.attributes["data-node-id"] ?? "") ?? element);
  const markProfiles = (rootProperties.markProfiles ?? {}) as Readonly<Record<string, KernelValue>>, byParent = new Map<string | null, typeof snapshot.nodes[number][]>(), properties = snapshot.properties;
  for (const node of snapshot.nodes) {
    if (node.deleted)
      continue;
    const siblings = byParent.get(node.parentId) ?? [];
    siblings.push(node);
    byParent.set(node.parentId, siblings);
  }
  for (const siblings of byParent.values())
    siblings.sort((a, b) => a.position < b.position ? -1 : a.position > b.position ? 1 : a.nodeId < b.nodeId ? -1 : 1);
  const nodes = new Map<string, WordNodeView>();
  const build = (source: typeof snapshot.nodes[number]): WordNodeView => {
    const props = properties[source.nodeId] ?? {}, tagName = typeof props.tagName === "string" ? props.tagName : "div", attributes: Record<string, string> = {}, css: Record<string, string> = {};
    if (props.sourceIdentity !== false)
      attributes["data-node-id"] = source.nodeId;
    for (const [key, value] of Object.entries(props)) {
      if (key.startsWith("attr:") && key !== "attr:style" && typeof value === "string")
        attributes[key.slice(5)] = value;
      if (key.startsWith("css:") && typeof value === "string")
        css[key.slice(4)] = value;
    }
    if (Object.keys(css).length)
      attributes.style = Object.entries(css).map(([key, value]) => `${key}:${value}`).join(";");
    const children = (byParent.get(source.nodeId) ?? []).map(build), range = props.textRange as unknown as WordParagraphItemRange | undefined;
    const node: WordNodeView = { nodeId: source.nodeId, kind: source.nodeKind, tagName, attributes, properties: props, children, ...(range && wordParagraphTag(tagName) ? { textRange: range, ...paragraphRuns({ textRange: range }, props, snapshot, index, markProfiles) } : {}) };
    const projected = node.runs && (unwrapped.size || inlineFormats.size) ? { ...node, runs: node.runs.map(run => ({ ...run, path: path(run.path), ...(run.embed ? { embed: { ...run.embed, path: path(run.embed.path) } } : {}) })) } : node;
    nodes.set(projected.nodeId, projected);
    return projected;
  };
  const roots = (byParent.get(null) ?? []).map(build), blocks = roots.flatMap(root => root.kind === "section-slice" ? root.children.filter(node=>node.kind!=="story") : [root]), records: WordRecord[] = [];
  for (const root of roots)
    for (const [key, value] of Object.entries(root.properties))
      if (key.startsWith("record:"))
        records.push(value as unknown as WordRecord);
  const headings = [...nodes.values()].filter(node => (/^h[1-6]$/.test(node.tagName) || /^[0-8]$/.test(node.attributes["data-word-outline-level"] ?? "")) && !node.properties.continuationOf).map(node => ({ nodeId: node.nodeId, chunkId: snapshot.chunkId, level: /^h[1-6]$/.test(node.tagName) ? Number(node.tagName[1]) : Number(node.attributes["data-word-outline-level"])+1, title: wordNativeText(node).replace(/\ufffc/g, "") }));
  const annotations: WordAnnotationView[] = [];
  for (const props of Object.values(properties))
    if (props.annotation) {
      const annotation = props.annotation as unknown as WordAnnotation, anchor = annotation.anchor;
      if (anchor.kind === "node-item") {
        const node = hasWordObject({nodes},anchor.nodeId);
        annotations.push({ ...annotation, ...(!node ? { status: "needs_reanchor" as const } : {}) });
        continue;
      }
      if(anchor.collapsed){
        const left=index.locate(anchor.start),right=index.locate(anchor.end),offset=left&&right?(anchor.bias==="after"?right.offset:left.offset+(left.deleted?0:1)):undefined;
        const node=offset!==undefined&&left&&right&&left.offset+(left.deleted?0:1)<=right.offset?[...nodes.values()].find(node=>node.from!==undefined&&node.to!==undefined&&offset>=node.from&&offset<=node.to):undefined;
        annotations.push({...annotation,...node?{range:{nodeId:node.nodeId,from:offset!-node.from!,to:offset!-node.from!}}:{status:"needs_reanchor" as const,quoteFallback:anchor.quoteFallback}});continue;
      }
      const range = index.range(anchor.start, anchor.end), exists = anchor.originalSpans ? index.surviving(anchor.originalSpans) : range && range.to > range.from;
      const paragraphs = exists && range ? [...nodes.values()].filter(node => node.from !== undefined && node.to !== undefined && range.from < node.to && range.to > node.from).map(node => ({ nodeId: node.nodeId, from: Math.max(0, range.from - node.from!), to: Math.min(node.text!.length, range.to - node.from!) })) : [];
      annotations.push({ ...annotation, ...(!exists || !paragraphs.length || !range ? { status: "needs_reanchor" as const, quoteFallback: anchor.quoteFallback } : paragraphs.length === 1 ? { range: paragraphs[0]! } : { ranges: paragraphs }) });
    }
  return { chunkId: snapshot.chunkId, blocks, nodes, records, headings, annotations, suggestions: snapshot.suggestions };
}
const voidTags = new Set(["area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"]);
const attributesHtml = (attributes: Readonly<Record<string, string>>): string => Object.entries(attributes).map(([key, value]) => ` ${key}="${escapeHtml(value)}"`).join("");
const open = (node: Pick<WordSourceElement, "tagName" | "attributes">): string => `<${node.tagName}${attributesHtml(node.attributes)}>`;
function reserveSourceIds(source: WordSourceNode, ids: Set<string>): void {
  if (source.kind !== "element") return;
  if (source.attributes["data-node-id"]) ids.add(source.attributes["data-node-id"]);
  for (const child of source.children) reserveSourceIds(child, ids);
}
export function reserveNodeIds(node: WordNodeView, ids: Set<string>): void {
  ids.add(node.nodeId);
  if (node.properties.opaque) reserveSourceIds(node.properties.opaque as unknown as WordSourceElement, ids);
  for (const run of node.runs ?? []) { for (const path of run.path) reserveSourceIds(path, ids); if (run.embed) reserveSourceIds(run.embed.source, ids); }
  for (const child of node.children) reserveNodeIds(child, ids);
}
type WordHyperlinkSink = (nodeId: string, target: string) => void;
type Attributes = Readonly<Record<string, string>>;
/** @internal Both native and HTML output consume these balanced source events. */
export interface WordSourceVisitor {
  enter(tag: string, attributes: Attributes): void;
  leave(tag: string): void;
  text(text: string): void;
  chunks(ids: readonly string[], nodeId?: string): void;
}
export interface WordProjectionOptions {
  readonly allocated: Set<string>;
  readonly baseReservedIds?: Pick<ReadonlySet<string>, "has">;
  readonly clearedMarkers?: ReadonlySet<string>;
  readonly links?: WordHyperlinkSink;
  readonly aliases?: (original: string, alias: string) => void;
}
export function checkWordString(value: string): void {
  if (typeof value !== "string" || /[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value))
    throw new DocumentError("InvalidDocument", "Native Word strings must be well-formed XML text.");
}
function effective(attributes: Attributes, options: WordProjectionOptions): Attributes {
  if (attributes["data-word-link"] === undefined || !options.clearedMarkers?.has(attributes["data-node-id"]!)) return attributes;
  const copy = { ...attributes };
  delete copy["data-word-link"];
  return copy;
}
function enter(visitor: WordSourceVisitor, tag: string, attrs: Attributes): void {
  for (const key in attrs) checkWordString(attrs[key]!);
  visitor.enter(tag, attrs);
}
function allocate(candidate: string, options: WordProjectionOptions, alias = false): string {
  let id = candidate, suffix = 0;
  while (options.allocated.has(id) || options.baseReservedIds?.has(id))
    id = alias ? id + "_" : candidate + "-" + ++suffix;
  options.allocated.add(id);
  return id;
}

export function walkWordSource(source: WordSourceNode, visitor: WordSourceVisitor, options: WordProjectionOptions, cacheIdentity?: string): void {
  if (source.kind === "text") { checkWordString(source.text); return visitor.text(source.text); }
  if (source.kind === "chunks") return visitor.chunks(source.chunkIds, source.nodeId);
  const lines = (source.attributes.class ?? "").split(/\s+/).includes("sdk-field-lines");
  const cache = cacheIdentity ?? (lines ? source.attributes["data-node-id"] + "-v3cache" : undefined);
  let attrs = effective(source.attributes, options);
  if (cache) {
    const copy = { ...attrs };
    if (copy["data-node-id"] === undefined) copy["data-node-id"] = allocate(cache, options);
    if (lines && copy.style) copy.style = copy.style.replace(/(?:^|;)\s*width\s*:\s*100%\s*(?=;|$)/gi, "");
    if (!lines || !copy.style) delete copy.style;
    attrs = copy;
  }
  enter(visitor, source.tagName, attrs);
  if (!voidTags.has(source.tagName)) source.children.forEach((child, index) => {
    walkWordSource(child, visitor, options, cache ? cache + "." + index : undefined);
    if (child.kind === "element" && (child.attributes.class ?? "").split(/\s+/).includes("sdk-field-line") && index + 1 < source.children.length) {
      enter(visitor, "br", { "data-node-id": allocate(cache + ".break" + index, options) });
      visitor.leave("br");
    }
  });
  visitor.leave(source.tagName);
}

function walkRun(run: WordInlineRun, identity: string, visitor: WordSourceVisitor, options: WordProjectionOptions): void {
  const { marks, embed } = run, target = marks.hyperlink !== undefined ? marks.hyperlink : run.sourceMarks?.hyperlink;
  let marked = typeof target === "string";
  for (const _ in marks) { marked = true; break; }
  if (embed && !marked) return walkWordSource(embed.source, visitor, options);
  // Allocate cache IDs before the enclosing CSS/link spans, exactly as when
  // rendering the embed argument to markHtml. Only one embed is buffered.
  const events: (() => void)[] = [];
  if (embed) walkWordSource(embed.source, {
    enter: (tag, attrs) => events.push(() => visitor.enter(tag, attrs)),
    leave: tag => events.push(() => visitor.leave(tag)),
    text: text => events.push(() => visitor.text(text)),
    chunks: (ids, id) => events.push(() => visitor.chunks(ids, id)),
  }, options);
  const css = marked ? wordMarkCssEntries(marks, run.sourceMarks, run.text, run.path).map(([key, value]) => key + ":" + value) : [];
  if (embed?.kind === "paragraph-mark") {
    const source = embed.source, style = [source.attributes.style, ...css].filter(Boolean).join(";");
    enter(visitor, source.tagName, { ...effective(source.attributes, options), ...(style ? { style } : {}) });
    return visitor.leave(source.tagName);
  }
  const styleId = css.length ? allocate(identity, options) : undefined;
  if (typeof target === "string") {
    const id = allocate(identity + "-link", options);
    options.links?.(id, target);
    enter(visitor, "span", { "data-node-id": id });
  }
  if (styleId) enter(visitor, "span", { "data-node-id": styleId, style: css.join(";") });
  if (embed) for (const emit of events) emit();
  else { checkWordString(run.text); visitor.text(run.text); }
  if (styleId) visitor.leave("span");
  if (typeof target === "string") visitor.leave("span");
}
/** @internal Inline path identity depends on the tag and own attributes, in any order. */
export function samePathElement(a: WordSourceElement, b: WordSourceElement): boolean {
  if (a === b) return true;
  if (a.tagName !== b.tagName) return false;
  const left = a.attributes, right = b.attributes;
  if (left === right) return true;
  const owns = Object.prototype.hasOwnProperty;
  let count = 0;
  for (const key in left) {
    if (!owns.call(left, key)) continue;
    if (!owns.call(right, key) || left[key] !== right[key]) return false;
    count++;
  }
  for (const key in right) if (owns.call(right, key)) count--;
  return count === 0;
}

export function walkWordNode(node: WordNodeView, visitor: WordSourceVisitor, options: WordProjectionOptions): void {
  if (node.properties.opaque)
    return walkWordSource(node.properties.opaque as unknown as WordSourceElement, visitor, options);
  const reset = node.runs ? wordHasDecorationOverride(node.runs) : false;
  const attrs = effective(node.attributes, options);
  enter(visitor, node.tagName, reset ? { ...attrs, style: [attrs.style, "text-decoration:none;text-decoration-line:none"].filter(Boolean).join(";") } : attrs);
  if (node.runs) {
    let path: readonly WordSourceElement[] = [];
    const seen = new Set<string>();
    for (const original of node.runs) {
      const run = wordDecorationRun(original, reset);
      const next = options.clearedMarkers?.size ? run.path.map(p => ({ ...p, attributes: effective(p.attributes, options) })) : run.path;
      let shared = 0;
      while (shared < path.length && shared < next.length && samePathElement(path[shared]!, next[shared]!)) shared++;
      for (let i = path.length - 1; i >= shared; i--) visitor.leave(path[i]!.tagName);
      for (let i = shared; i < next.length; i++) {
        const source = next[i]!, id = source.attributes["data-node-id"];
        let attributes = source.attributes;
        if (id && seen.has(id)) {
          const alias = allocate(id + "-v3-path-" + run.from + "-" + i, options, true);
          attributes = { ...attributes, "data-node-id": alias };
          if (attributes["data-word-revision"]) options.aliases?.(id, alias);
        }
        if (id) seen.add(id);
        enter(visitor, source.tagName, attributes);
      }
      walkRun(run, node.nodeId + "-v3-" + run.from, visitor, options);
      path = next;
    }
    for (let i = path.length - 1; i >= 0; i--) visitor.leave(path[i]!.tagName);
  } else if (!voidTags.has(node.tagName)) {
    for (const child of node.children) walkWordNode(child, visitor, options);
  }
  visitor.leave(node.tagName);
}

type Resolve = (chunkIds: readonly string[], nodeId?: string) => string;
function render(resolve: Resolve, walk: (visitor: WordSourceVisitor) => void): string {
  let result = "";
  walk({
    enter(tagName, attributes) { result += open({ tagName, attributes }); },
    leave(tag) { if (!voidTags.has(tag)) result += "</" + tag + ">"; },
    text(text) { result += escapeHtml(text); },
    chunks(ids, id) { result += resolve(ids, id); },
  });
  return result;
}
export function wordSourceHtml(source: WordSourceNode, resolve: Resolve, cacheIdentity?: string, reservedIds?: Set<string>): string {
  const allocated = reservedIds ?? new Set<string>();
  if (!reservedIds) reserveSourceIds(source, allocated);
  return render(resolve, visitor => walkWordSource(source, visitor, { allocated }, cacheIdentity));
}
export function wordNodeHtml(node: WordNodeView, resolve: Resolve = () => "", reservedIds?: Set<string>, links?: WordHyperlinkSink, aliases?: (original: string, alias: string) => void, clearedMarkers?: ReadonlySet<string>): string {
  const allocated = reservedIds ?? new Set<string>();
  if (!reservedIds) reserveNodeIds(node, allocated);
  return render(resolve, visitor => walkWordNode(node, visitor, { allocated, ...(links && { links }), ...(aliases && { aliases }), ...(clearedMarkers && { clearedMarkers }) }));
}
export function wordChunkHtml(view: WordChunkView, resolve?: (chunkIds: readonly string[], nodeId?: string) => string, reservedIds?: Set<string>, links?: WordHyperlinkSink): string {
  const ids = reservedIds ?? new Set<string>(); if (!reservedIds) for (const block of view.blocks) reserveNodeIds(block, ids);
  return view.blocks.map(node => wordNodeHtml(node, resolve, ids, links)).join("");
}
export { same as sameWordItem };
/** Native text counts cached fields and zero-width OOXML markers as the V1 mapper does. */
export function wordSourceText(source: WordSourceNode): string {
  if (source.kind === "text")
    return source.text;
  if (source.kind === "chunks")
    return "";
  if (source.tagName === "br")
    return "\n";
  if (source.tagName === "img")
    return "\ufffc";
  return source.children.map((child, index) => wordSourceText(child) + (child.kind === "element" && (child.attributes.class ?? "").split(/\s+/).includes("sdk-field-line") && index + 1 < source.children.length ? "\n" : "")).join("");
}
export function wordNativeText(node: WordNodeView): string {
  return (node.runs ?? []).map(run => run.embed ? wordSourceText(run.embed.source) : run.text).join("");
}
export function wordNativeOffset(node: WordNodeView, offset: number): number {
  let result = 0;
  for (const run of node.runs ?? []) {
    if (offset <= run.from)
      break;
    const length = Math.min(offset, run.to) - run.from;
    result += run.embed ? (length ? wordSourceText(run.embed.source).length : 0) : length;
  }
  return result;
}
