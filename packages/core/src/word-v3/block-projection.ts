import { wordScriptRole } from "../word-script.js";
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
        active[event.mark.key] = value && typeof value === "object" && !Array.isArray(value) && (value as Record<string, KernelValue>).wordReset === true ? ["bold", "italic", "underline", "strike"].includes(event.mark.key) ? false : null : value;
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
  const roots = (byParent.get(null) ?? []).map(build), blocks = roots.flatMap(root => root.kind === "section-slice" ? root.children : [root]), records: WordRecord[] = [];
  for (const root of roots)
    for (const [key, value] of Object.entries(root.properties))
      if (key.startsWith("record:"))
        records.push(value as unknown as WordRecord);
  const headings = [...nodes.values()].filter(node => /^h[1-6]$/.test(node.tagName) && !node.properties.continuationOf).map(node => ({ nodeId: node.nodeId, chunkId: snapshot.chunkId, level: Number(node.tagName[1]), title: wordNativeText(node).replace(/\ufffc/g, "") }));
  const annotations: WordAnnotationView[] = [];
  for (const props of Object.values(properties))
    if (props.annotation) {
      const annotation = props.annotation as unknown as WordAnnotation, anchor = annotation.anchor;
      if (anchor.kind === "node-item") {
        const node = nodes.get(anchor.nodeId) ?? [...nodes.values()].find(node => (node.runs ?? []).some(run => run.path.some(p => p.attributes["data-node-id"] === anchor.nodeId) || run.embed?.source.attributes["data-node-id"] === anchor.nodeId));
        annotations.push({ ...annotation, ...(!node ? { status: "needs_reanchor" as const } : {}) });
        continue;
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
function reserveNodeIds(node: WordNodeView, ids: Set<string>): void {
  ids.add(node.nodeId);
  if (node.properties.opaque) reserveSourceIds(node.properties.opaque as unknown as WordSourceElement, ids);
  for (const run of node.runs ?? []) { for (const path of run.path) reserveSourceIds(path, ids); if (run.embed) reserveSourceIds(run.embed.source, ids); }
  for (const child of node.children) reserveNodeIds(child, ids);
}
export function wordSourceHtml(source: WordSourceNode, resolve: (chunkIds: readonly string[], nodeId?: string) => string, cacheIdentity?: string, reservedIds?: Set<string>): string {
  if (source.kind === "text") return escapeHtml(source.text);
  if (source.kind === "chunks") return resolve(source.chunkIds, source.nodeId);
  const ids = reservedIds ?? new Set<string>(); if (!reservedIds) reserveSourceIds(source, ids);
  const allocate = (candidate: string): string => { let id = candidate, suffix = 0; while (ids.has(id)) id = candidate + "-" + ++suffix; ids.add(id); return id; };
  // Native cache identities are temporary and never replace permanent ItemIds.
  // Reserve all document IDs at the assembly boundary before assigning them.
  const cache = cacheIdentity ?? ((source.attributes.class ?? "").split(/\s+/).includes("sdk-field-lines") ? source.attributes["data-node-id"] + "-v3cache" : undefined);
  const attributes: Record<string, string> = { ...source.attributes, ...(cache && !source.attributes["data-node-id"] ? { "data-node-id": allocate(cache) } : {}) };
  if (cache) {
    if ((attributes.class ?? "").split(/\s+/).includes("sdk-field-lines")) {
      if (attributes.style) attributes.style = attributes.style.replace(/(?:^|;)\s*width\s*:\s*100%\s*(?=;|$)/gi, "");
    } else delete attributes.style;
    if (!attributes.style) delete attributes.style;
  }
  const element = { ...source, attributes };
  return open(element) + (voidTags.has(source.tagName) ? "" : source.children.map((child, index) => wordSourceHtml(child, resolve, cache ? cache + "." + index : undefined, ids) + (child.kind === "element" && (child.attributes.class ?? "").split(/\s+/).includes("sdk-field-line") && index + 1 < source.children.length ? `<br data-node-id="${escapeHtml(allocate(cache + ".break" + index))}">` : "")).join("") + `</${source.tagName}>`);
}

type WordHyperlinkSink = (nodeId: string, target: string) => void;
function markHtml(run: WordInlineRun, content: string, identity: string, ids: Set<string>, links?: WordHyperlinkSink): string {
  const marks = run.marks, target = marks.hyperlink !== undefined ? marks.hyperlink : run.sourceMarks?.hyperlink;
  let any = false;
  for (const _ in marks) { any = true; break; }
  if (!any && typeof target !== "string") return content;
  const css: string[] = [];
  let decorationChanged = false, hasScriptFont = false;
  for (const key in marks) {
    const value = marks[key], scriptFont = key === "ascii" || key === "hAnsi" || key === "eastAsia" || key === "cs";
    if (run.sourceMarks && run.sourceMarks[key] === value)
      continue;
    if ((key === "underline" || key === "strike") && value !== undefined) decorationChanged = true;
    if (scriptFont && value !== undefined) hasScriptFont = true;
    if (key === "bold")
      css.push(`font-weight:${value === true ? "bold" : "normal"}`);
    else if (key === "italic")
      css.push(`font-style:${value === true ? "italic" : "normal"}`);
    else if (key === "background")
      css.push(`background-color:${value === null ? "transparent" : String(value)}`);
    else if (key === "color")
      css.push(`color:${value === null ? "inherit" : String(value)}`);
    else if (key === "fontSize")
      css.push(`font-size:${value === null ? "inherit" : typeof value === "number" ? value + "pt" : String(value)}`);
    else if (scriptFont)
      css.push(`--word-font-${key}:${value === null ? "initial" : String(value)}`);
  }
  if (decorationChanged) {
    const underline = (marks.underline !== undefined ? marks.underline : run.sourceMarks?.underline) === true;
    const strike = (marks.strike !== undefined ? marks.strike : run.sourceMarks?.strike) === true;
    css.push("text-decoration-line:" + (underline ? strike ? "underline line-through" : "underline" : strike ? "line-through" : "none"));
    css.push("--office-font-decoration-reset:all");
  }
  if (hasScriptFont) {
    let role: string | undefined;
    for (const item of run.path) if (item.attributes["data-word-script"]) role = item.attributes["data-word-script"];
    role ??= wordScriptRole(String.fromCodePoint(run.text.codePointAt(0) ?? 32));
    css.push(`font-family:var(--word-font-${role},var(--word-font-ascii,inherit))`);
  }
  // The paragraph mark is a structural empty span directly owned by P/H.
  // Formatting belongs on that span; wrapping it (especially in a link) would
  // produce an invalid persisted source on native reopen.
  if (run.embed?.kind === "paragraph-mark") {
    const source = run.embed.source, style = [source.attributes.style, ...css].filter(Boolean).join(";");
    return open({ tagName: source.tagName, attributes: { ...source.attributes, ...(style ? { style } : {}) } }) + `</${source.tagName}>`;
  }
  const allocate = (candidate: string): string => {
    let nodeId = candidate, suffix = 0;
    while (ids.has(nodeId)) nodeId = candidate + "-" + ++suffix;
    ids.add(nodeId); return nodeId;
  };
  let html = css.length ? `<span data-node-id="${escapeHtml(allocate(identity))}" style="${escapeHtml(css.join(";"))}">${content}</span>` : content;
  if (typeof target === "string") {
    const nodeId = allocate(identity + "-link");
    // Persist inert source HTML; the native hyperlink lives in Word metadata.
    html = `<span data-node-id="${escapeHtml(nodeId)}">${html}</span>`;
    links?.(nodeId, target);
  }
  return html;
}
const pathKey = (node: WordSourceElement): string => node.tagName + "\u0000" + JSON.stringify(node.attributes);
export function wordNodeHtml(node: WordNodeView, resolve: (chunkIds: readonly string[], nodeId?: string) => string = () => "", reservedIds?: Set<string>, links?: WordHyperlinkSink): string {
  const ids = reservedIds ?? new Set<string>(); if (!reservedIds) reserveNodeIds(node, ids);
  if (node.properties.opaque)
    return wordSourceHtml(node.properties.opaque as unknown as WordSourceElement, resolve, undefined, ids);
  let body = "";
  if (node.runs) {
    let path: readonly WordSourceElement[] = [];
    for (const run of node.runs) {
      let shared = 0;
      while (shared < path.length && shared < run.path.length && pathKey(path[shared]!) === pathKey(run.path[shared]!))
        shared++;
      for (let i = path.length - 1; i >= shared; i--)
        body += `</${path[i]!.tagName}>`;
      for (let i = shared; i < run.path.length; i++)
        body += open(run.path[i]!);
      body += markHtml(run, run.embed ? wordSourceHtml(run.embed.source, resolve, undefined, ids) : escapeHtml(run.text), `${node.nodeId}-v3-${run.from}`, ids, links);
      path = run.path;
    }
    for (let i = path.length - 1; i >= 0; i--)
      body += `</${path[i]!.tagName}>`;
  }
  else
    body = node.children.map(child => wordNodeHtml(child, resolve, ids, links)).join("");
  return open(node) + (voidTags.has(node.tagName) ? "" : body + `</${node.tagName}>`);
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
