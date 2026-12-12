import { DocumentError } from "@doffi/core";
import type { ItemId, WordChunkView, WordKernelSession, WordNodeView } from "@doffi/core";

export interface WordV3Point { readonly chunkId: string; readonly nodeId: string; readonly offset: number; readonly item?: ItemId; readonly side?: "before" | "after" }
export interface WordV3Range { readonly anchor: WordV3Point; readonly focus: WordV3Point }
export interface WordV3TextPart { readonly chunkId: string; readonly node: WordNodeView; readonly from: number; readonly to: number }
export const wordV3Paragraphs = (view: WordChunkView, activeNodeId?: string): WordNodeView[] => {
  const result: WordNodeView[] = [];
  const seen = new Set<string>();
  const visit = (node: WordNodeView): void => { if (seen.has(node.nodeId)) return; seen.add(node.nodeId); if (node.text !== undefined) result.push(node); else node.children.forEach(visit); };
  view.blocks.forEach(visit);
  if (!activeNodeId || result.some(node => node.nodeId === activeNodeId)) return result;
  const contains = (node: WordNodeView): boolean => node.nodeId === activeNodeId || node.children.some(contains);
  const stories = [...view.nodes.values()].filter(node => node.kind === "story");
  if (activeNodeId !== "*") {
    const story = stories.find(contains), node = story ?? view.nodes.get(activeNodeId);
    if (node) { result.length = 0; seen.clear(); visit(node); }
  } else stories.forEach(visit);
  return result;
};
const paragraphs = wordV3Paragraphs;
/** Kernel coordinates remain authoritative even when neither endpoint has DOM. */
export class WordV3Selection {
  private value: WordV3Range | undefined;
  // Logical endpoints can outlive their mounted pages. No intermediate
  // source is required to resolve a permanent anchor or focus item.
  private readonly endpoints = new Set<string>();
  private releaseEndpoints: (() => void) | undefined;
  private readonly order: Map<string, number>;
  private readonly paragraphOrder = new WeakMap<WordChunkView, Map<string, number>>();
  constructor(readonly session: WordKernelSession) { this.order = new Map(session.getStyles().word.chunks.map((d, i) => [d.chunkId, i])); }
  get range(): WordV3Range | undefined { return this.value ? { anchor: this.resolve(this.value.anchor), focus: this.resolve(this.value.focus) } : undefined; }
  private point(point: WordV3Point): WordV3Point {
    const loaded = this.session.loadedChunk(point.chunkId), node = loaded.view.nodes.get(point.nodeId);
    if (!node || node.from === undefined || !Number.isInteger(point.offset) || point.offset < 0 || point.offset > (node.text?.length ?? 0)) throw new DocumentError("InvalidOperation", "Selection is outside its source paragraph.");
    if (!node.text?.length) return { chunkId: point.chunkId, nodeId: point.nodeId, offset: 0, ...(node.textRange ? { item: node.textRange.start, side: "after" as const } : {}) };
    const end = point.offset === node.text.length;
    return { chunkId: point.chunkId, nodeId: point.nodeId, offset: point.offset, item: loaded.index.itemAt(node.from + point.offset - (end ? 1 : 0)), side: end ? "after" : "before" };
  }
  private resolve(point: WordV3Point): WordV3Point {
    const loaded = this.session.loadedChunk(point.chunkId), location = point.item ? loaded.index.locate(point.item) : undefined;
    let node = loaded.view.nodes.get(point.nodeId);
    if (node?.textRange && point.item && point.item.actor === node.textRange.start.actor && point.item.seq === node.textRange.start.seq) return { ...point, offset: 0 };
    if (location && (!node || node.from !== undefined && node.to !== undefined && (location.offset < node.from || location.offset > node.to))) {
      const nodes = paragraphs(loaded.view, point.nodeId);
      node = nodes.find(n => n.from !== undefined && n.to !== undefined && n.from <= location.offset && n.to >= location.offset) ?? [...nodes].reverse().find(n => (n.from ?? Infinity) <= location.offset) ?? nodes[0];
    }
    return location && node?.from !== undefined ? { ...point, nodeId: node.nodeId, offset: Math.max(0, Math.min(node.text?.length ?? 0, location.offset - node.from + (point.side === "after" && !location.deleted ? 1 : 0))) } : point;
  }

  set(anchor: WordV3Point, focus: WordV3Point = anchor): void {
    this.value = { anchor: this.point(anchor), focus: this.point(focus) };
    this.endpoints.clear();
    this.endpoints.add(anchor.chunkId);
    this.endpoints.add(focus.chunkId);
    this.releaseEndpoints ??= this.session.protectReadChunks?.(() => this.endpoints);
  }
  extend(focus: WordV3Point): void { this.set(this.range?.anchor ?? focus, focus); }
  clear(): void {
    this.value = undefined;
    this.endpoints.clear();
    this.releaseEndpoints?.();
    this.releaseEndpoints = undefined;
  }
  compare(a: WordV3Point, b: WordV3Point): number {
    const chunk = (this.order.get(a.chunkId) ?? -1) - (this.order.get(b.chunkId) ?? -1);
    if (chunk) return chunk;
    const view = this.session.getChunk(a.chunkId)!;
    let indices = this.paragraphOrder.get(view);
    if (!indices) { indices = new Map(paragraphs(view, "*").map((node, i) => [node.nodeId, i])); this.paragraphOrder.set(view, indices); }
    return (indices.get(a.nodeId) ?? -1) - (indices.get(b.nodeId) ?? -1) || a.offset - b.offset;
  }
  ordered(): readonly [WordV3Point, WordV3Point] | undefined { const range = this.range; return range ? this.compare(range.anchor, range.focus) <= 0 ? [range.anchor, range.focus] : [range.focus, range.anchor] : undefined; }
  async selectAll(): Promise<void> {
    const active = this.range?.focus, view = active && this.session.getChunk(active.chunkId);
    if (active && view) {
      const descriptor = this.session.getStyles().word.chunks.find(chunk => chunk.chunkId === active.chunkId);
      const body = paragraphs(view);
      if (descriptor?.sectionIndex === undefined || !body.some(node => node.nodeId === active.nodeId)) {
        const story = paragraphs(view, active.nodeId), first = story[0], last = story[story.length - 1];
        if (first && last) { this.set({ chunkId: active.chunkId, nodeId: first.nodeId, offset: 0 }, { chunkId: active.chunkId, nodeId: last.nodeId, offset: last.text!.length }); return; }
      }
    }
    const ids = this.session.getStyles().word.chunks.filter(d => d.sectionIndex !== undefined).map(d => d.chunkId);
    let first: WordV3Point | undefined, last: WordV3Point | undefined;
    for (const id of ids) { await this.session.ensureChunksLoaded([id]); const node = paragraphs(this.session.getChunk(id)!)[0]; if (node) { first = { chunkId: id, nodeId: node.nodeId, offset: 0 }; break; } }
    for (let i = ids.length - 1; i >= 0; i--) { const id = ids[i]!; await this.session.ensureChunksLoaded([id]); const nodes = paragraphs(this.session.getChunk(id)!); const node = nodes[nodes.length - 1]; if (node) { last = { chunkId: id, nodeId: node.nodeId, offset: node.text!.length }; break; } }
    if (first && last) this.set(first, last);
  }
  /** Only small selections warm models for synchronous ClipboardEvent access. */
  async prepareClipboard(maxChunks: number, cancelled: () => boolean): Promise<void> {
    const selected = this.value, ordered = this.ordered(); if (!ordered) return;
    const descriptors = this.session.getStyles().word.chunks, ids: string[] = [];
    for (let i = this.order.get(ordered[0].chunkId)!; i <= this.order.get(ordered[1].chunkId)!; i++) {
      if (descriptors[i]!.sectionIndex !== undefined || ordered[0].chunkId === ordered[1].chunkId) ids.push(descriptors[i]!.chunkId);
      if (ids.length > maxChunks) return;
    }
    for (const id of ids) { if (cancelled() || this.value !== selected) return; await this.session.ensureChunksLoaded([id]); }
  }
  async parts(): Promise<readonly WordV3TextPart[]> {
    const ordered = this.ordered(); if (!ordered) return [];
    const [start, end] = ordered, parts: WordV3TextPart[] = [], ids = this.session.getStyles().word.chunks;
    for (let i = this.order.get(start.chunkId)!; i <= this.order.get(end.chunkId)!; i++) {
      if (ids[i]!.sectionIndex === undefined && start.chunkId !== end.chunkId) continue;
      const id = ids[i]!.chunkId; await this.session.ensureChunksLoaded([id]);
      for (const node of paragraphs(this.session.getChunk(id)!, id === start.chunkId ? start.nodeId : undefined)) {
        const point = { chunkId: id, nodeId: node.nodeId, offset: 0 };
        if (this.compare({ ...point, offset: node.text!.length }, start) < 0 || this.compare(point, end) > 0) continue;
        parts.push({ chunkId: id, node, from: node.nodeId === start.nodeId && id === start.chunkId ? start.offset : 0, to: node.nodeId === end.nodeId && id === end.chunkId ? end.offset : node.text!.length });
      }
    }
    return parts;
  }
  async text(): Promise<string> {
    const parts = await this.parts();
    return parts.map((part, i) => (i && !part.node.properties.continuationOf ? "\n" : "") + part.node.text!.slice(part.from, part.to)).join("");
  }
  /** Synchronous ClipboardEvent path after selection preparation; reads no DOM. */
  clipboardText(): string | undefined {
    const ordered = this.ordered(); if (!ordered) return "";
    const [start, end] = ordered, ids = this.session.getStyles().word.chunks, values: string[] = [];
    for (let i = this.order.get(start.chunkId)!; i <= this.order.get(end.chunkId)!; i++) {
      if (ids[i]!.sectionIndex === undefined && start.chunkId !== end.chunkId) continue;
      const id = ids[i]!.chunkId, view = this.session.getChunk(id); if (!view) return undefined;
      for (const node of paragraphs(view, id === start.chunkId ? start.nodeId : undefined)) {
        const point = { chunkId: id, nodeId: node.nodeId, offset: 0 };
        if (this.compare({ ...point, offset: node.text!.length }, start) < 0 || this.compare(point, end) > 0) continue;
        const from = id === start.chunkId && node.nodeId === start.nodeId ? start.offset : 0, to = id === end.chunkId && node.nodeId === end.nodeId ? end.offset : node.text!.length;
        values.push((values.length && !node.properties.continuationOf ? "\n" : "") + node.text!.slice(from, to));
      }
    }
    return values.join("");
  }
  async replace(text = ""): Promise<readonly string[]> {
    const parts = await this.parts(), start = this.ordered()?.[0];
    // Section boundaries are structural; one atomic text replacement must not
    // ask the kernel to merge paragraphs across them.
    const descriptors = this.session.getStyles().word.chunks, section = start ? descriptors[this.order.get(start.chunkId)!]!.sectionIndex : undefined;
    const joinParagraphs = parts.every(part => descriptors[this.order.get(part.chunkId)!]!.sectionIndex === section);
    await this.session.replaceTextRanges(parts.map((part, i) => ({ target: { chunkId: part.chunkId, nodeId: part.node.nodeId }, from: part.from, to: part.to, ...(i === 0 ? { text } : {}) })), { joinParagraphs });
    if (start) this.set({ ...start, offset: start.offset + text.length });
    return [...new Set(parts.map(p => p.chunkId))];
  }
  delete(): Promise<readonly string[]> { return this.replace(); }

}

/** A transient mounted fragment coordinate; never persisted as semantic selection. */
export function wordV3DomPage(node: Node | null): number | undefined {
  const element = node?.nodeType === 1 ? node as Element : node?.parentElement;
  const page = element?.closest<HTMLElement>("[data-word-page-index]"); return page ? Number(page.dataset.wordPageIndex) : undefined;
}
export function wordV3DomPoint(stage: HTMLElement, node: Node | null, offset: number): WordV3Point | undefined {
  if (!node) return undefined;
  const element = node.nodeType === 1 ? node as Element : node.parentElement;
  let span = element?.closest<HTMLElement>("[data-word-source-node]");
  if (!span && element && stage.contains(element)) {
    const candidates = [...element.querySelectorAll<HTMLElement>("[data-word-source-node]")];
    const child = node.nodeType === 1 ? node.childNodes[offset] : undefined, previous = node.nodeType === 1 && offset > 0 ? node.childNodes[offset - 1] : undefined;
    const inside = (value: Node | undefined, last: boolean): HTMLElement | undefined => {
      if (!value || value.nodeType !== 1) return undefined;
      const e = value as HTMLElement;
      if (e.matches("[data-word-source-node]")) return e;
      const all = [...e.querySelectorAll<HTMLElement>("[data-word-source-node]")]; return last ? all[all.length - 1] : all[0];
    };
    const next = inside(child, false), prior = inside(previous, true), fallback = candidates.length === 1 && candidates[0]!.dataset.wordFrom === candidates[0]!.dataset.wordTo ? candidates[0] : undefined;
    span = next ?? prior ?? fallback;
    const chunkId = span?.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
    if (span && chunkId) return { chunkId, nodeId: span.dataset.wordSourceNode!, offset: Number(next || fallback ? span.dataset.wordFrom : span.dataset.wordTo) };
  }
  if (!span || !stage.contains(span)) return undefined;
  const chunkId = span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
  if (!chunkId) return undefined;
  const range = stage.ownerDocument.createRange(); range.selectNodeContents(span);
  try { range.setEnd(node, offset); } catch { return undefined; }
  return { chunkId, nodeId: span.dataset.wordSourceNode!, offset: Math.min(Number(span.dataset.wordTo), Number(span.dataset.wordFrom) + range.toString().length) };
}
export function wordV3NativeSelection(stage: HTMLElement): Selection | null {
  const root = stage.getRootNode() as ShadowRoot & { getSelection?(): Selection | null };
  return root.getSelection?.() ?? stage.ownerDocument.getSelection();
}
export function wordV3DomBoundary(stage: HTMLElement, point: WordV3Point, pageIndex?: number): { node: Node; offset: number } | undefined {
  const candidates = [...stage.querySelectorAll<HTMLElement>('[data-word-source-node="' + CSS.escape(point.nodeId) + '"]')];
  if (pageIndex !== undefined) candidates.sort((a, b) => Number(wordV3DomPage(b) === pageIndex) - Number(wordV3DomPage(a) === pageIndex));
  for (const span of candidates) {
    if (span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId !== point.chunkId) continue;
    const from = Number(span.dataset.wordFrom), to = Number(span.dataset.wordTo);
    if (point.offset < from || point.offset > to) continue;
    let remaining = point.offset - from; const walker = stage.ownerDocument.createTreeWalker(span, 4);
    let characters = 0;
    for (let text = walker.nextNode(); text; text = walker.nextNode()) { if (remaining <= text.textContent!.length) return { node: text, offset: remaining }; remaining -= text.textContent!.length; characters += text.textContent!.length; }
    if (!characters && to - from <= 1) return { node: span, offset: point.offset === from ? 0 : span.childNodes.length };
    // A clipped envelope can cover more source than the text in this fragment.
    // Another mounted fragment owns that offset; never clamp it to this tail.
  }
  if (point.offset === 0) {
    const elements = [...stage.querySelectorAll<HTMLElement>('[data-node-id="' + CSS.escape(point.nodeId) + '"]')];
    if (pageIndex !== undefined) elements.sort((a, b) => Number(wordV3DomPage(b) === pageIndex) - Number(wordV3DomPage(a) === pageIndex));
    for (const element of elements) if (element.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId === point.chunkId) return { node: element, offset: 0 };
  }
  return undefined;
}
/** One viewport-sized canvas paints projected ranges without adding per-run DOM.
 * The bitmap is bounded independently of document height and hardware DPR. */
export function paintWordV3Selection(stage: HTMLElement, logical: WordV3Selection, layer: HTMLCanvasElement, viewport: HTMLElement): void {
  const width = Math.max(1, viewport.clientWidth), height = Math.max(1, viewport.clientHeight), ratio = viewport.ownerDocument.defaultView!.devicePixelRatio;
  const scale = Math.min(2, Number.isFinite(ratio) ? Math.max(1, ratio) : 1, 4096 / Math.max(width, height));
  const pixelWidth = Math.max(1, Math.ceil(width * scale)), pixelHeight = Math.max(1, Math.ceil(height * scale));
  if (layer.width !== pixelWidth) layer.width = pixelWidth;
  if (layer.height !== pixelHeight) layer.height = pixelHeight;
  layer.style.width = width + "px"; layer.style.height = height + "px";
  // The canvas is an absolute sibling of the stage. Cancel native scrolling so
  // it stays over the visible content without affecting document scroll extent.
  layer.style.left = viewport.scrollLeft + "px"; layer.style.top = viewport.scrollTop + "px";
  const context = layer.getContext("2d");
  if (!context) throw new DocumentError("UnsupportedFeature", "Word selection requires a Canvas 2D context.");
  context.setTransform(1, 0, 0, 1, 0, 0); context.clearRect(0, 0, layer.width, layer.height); context.setTransform(scale, 0, 0, scale, 0, 0);
  context.fillStyle = "rgba(70,139,223,0.27)";
  let painted = 0;
  const finish = (): void => { layer.dataset.wordV3SelectionRects = String(painted); };
  const ordered = logical.ordered(); if (!ordered || logical.compare(ordered[0], ordered[1]) === 0 || viewport.clientWidth === 0 || viewport.clientHeight === 0) { finish(); return; }
  const box = viewport.getBoundingClientRect(), left = box.left + viewport.clientLeft, top = box.top + viewport.clientTop, right = left + width, bottom = top + height;
  for (const span of stage.querySelectorAll<HTMLElement>("[data-word-source-node]")) {
    const bounds = span.getBoundingClientRect();
    if (bounds.bottom <= top || bounds.top >= bottom || bounds.right <= left || bounds.left >= right) continue;
    const chunkId = span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId; if (!chunkId) continue;
    const start = { chunkId, nodeId: span.dataset.wordSourceNode!, offset: Number(span.dataset.wordFrom) }, end = { ...start, offset: Number(span.dataset.wordTo) };
    if (logical.compare(end, ordered[0]) <= 0 || logical.compare(start, ordered[1]) >= 0) continue;
    const range = stage.ownerDocument.createRange(); range.selectNodeContents(span);
    const from = logical.compare(start, ordered[0]) < 0 ? wordV3DomBoundary(stage, ordered[0]) : undefined;
    const to = logical.compare(end, ordered[1]) > 0 ? wordV3DomBoundary(stage, ordered[1]) : undefined;
    if (from) range.setStart(from.node, from.offset); if (to) range.setEnd(to.node, to.offset);
    for (const rect of range.getClientRects()) {
      const x = Math.max(left, rect.left), y = Math.max(top, rect.top), endX = Math.min(right, rect.right), endY = Math.min(bottom, rect.bottom);
      if (endX <= x || endY <= y) continue;
      context.fillRect(x - left, y - top, endX - x, endY - y); painted++;
    }
  }
  finish();
}
