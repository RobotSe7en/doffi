import { DocumentError } from "@doffi/core";
import type { ItemId, WordChunkView, WordKernelSession, WordNodeView } from "@doffi/core";

export interface WordV3Point { readonly chunkId: string; readonly nodeId: string; readonly offset: number; readonly item?: ItemId; readonly side?: "before" | "after" }
export interface WordV3Range { readonly anchor: WordV3Point; readonly focus: WordV3Point }
export interface WordV3TextPart { readonly chunkId: string; readonly node: WordNodeView; readonly from: number; readonly to: number }
const paragraphs = (view: WordChunkView): WordNodeView[] => {
  const result: WordNodeView[] = [];
  const visit = (node: WordNodeView): void => { if (node.text !== undefined) result.push(node); else node.children.forEach(visit); };
  view.blocks.forEach(visit); return result;
};
/** Kernel coordinates remain authoritative even when neither endpoint has DOM. */
export class WordV3Selection {
  private value: WordV3Range | undefined;
  private readonly order: Map<string, number>;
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
    if (location && (!node || node.from !== undefined && node.to !== undefined && (location.offset < node.from || location.offset > node.to))) {
      const nodes = paragraphs(loaded.view);
      node = nodes.find(n => n.from !== undefined && n.to !== undefined && n.from <= location.offset && n.to >= location.offset) ?? [...nodes].reverse().find(n => (n.from ?? Infinity) <= location.offset) ?? nodes[0];
    }
    return location && node?.from !== undefined ? { ...point, nodeId: node.nodeId, offset: Math.max(0, Math.min(node.text?.length ?? 0, location.offset - node.from + (point.side === "after" && !location.deleted ? 1 : 0))) } : point;
  }

  set(anchor: WordV3Point, focus: WordV3Point = anchor): void { this.value = { anchor: this.point(anchor), focus: this.point(focus) }; }
  extend(focus: WordV3Point): void { this.set(this.range?.anchor ?? focus, focus); }
  clear(): void { this.value = undefined; }
  compare(a: WordV3Point, b: WordV3Point): number {
    const chunk = (this.order.get(a.chunkId) ?? -1) - (this.order.get(b.chunkId) ?? -1);
    if (chunk) return chunk;
    const nodes = paragraphs(this.session.getChunk(a.chunkId)!);
    return nodes.findIndex(n => n.nodeId === a.nodeId) - nodes.findIndex(n => n.nodeId === b.nodeId) || a.offset - b.offset;
  }
  ordered(): readonly [WordV3Point, WordV3Point] | undefined { const range = this.range; return range ? this.compare(range.anchor, range.focus) <= 0 ? [range.anchor, range.focus] : [range.focus, range.anchor] : undefined; }
  async selectAll(): Promise<void> {
    const ids = this.session.getStyles().word.chunks.filter(d => d.sectionIndex !== undefined).map(d => d.chunkId);
    let first: WordV3Point | undefined, last: WordV3Point | undefined;
    for (const id of ids) { await this.session.ensureChunksLoaded([id]); const node = paragraphs(this.session.getChunk(id)!)[0]; if (node) { first = { chunkId: id, nodeId: node.nodeId, offset: 0 }; break; } }
    for (let i = ids.length - 1; i >= 0; i--) { const id = ids[i]!; await this.session.ensureChunksLoaded([id]); const nodes = paragraphs(this.session.getChunk(id)!); const node = nodes[nodes.length - 1]; if (node) { last = { chunkId: id, nodeId: node.nodeId, offset: node.text!.length }; break; } }
    if (first && last) this.set(first, last);
  }
  async parts(): Promise<readonly WordV3TextPart[]> {
    const ordered = this.ordered(); if (!ordered) return [];
    const [start, end] = ordered, parts: WordV3TextPart[] = [], ids = this.session.getStyles().word.chunks;
    for (let i = this.order.get(start.chunkId)!; i <= this.order.get(end.chunkId)!; i++) {
      const id = ids[i]!.chunkId; await this.session.ensureChunksLoaded([id]);
      for (const node of paragraphs(this.session.getChunk(id)!)) {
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
      const id = ids[i]!.chunkId, view = this.session.getChunk(id); if (!view) return undefined;
      for (const node of paragraphs(view)) {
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
    await this.session.replaceTextRanges(parts.map((part, i) => ({ target: { chunkId: part.chunkId, nodeId: part.node.nodeId }, from: part.from, to: part.to, ...(i === 0 ? { text } : {}) })), { joinParagraphs: true });
    if (start) this.set({ ...start, offset: start.offset + text.length });
    return [...new Set(parts.map(p => p.chunkId))];
  }
  delete(): Promise<readonly string[]> { return this.replace(); }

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
export function wordV3DomBoundary(stage: HTMLElement, point: WordV3Point): { node: Node; offset: number } | undefined {
  for (const span of stage.querySelectorAll<HTMLElement>("[data-word-source-node]")) {
    if (span.dataset.wordSourceNode !== point.nodeId || span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId !== point.chunkId) continue;
    const from = Number(span.dataset.wordFrom), to = Number(span.dataset.wordTo);
    if (point.offset < from || point.offset > to) continue;
    let remaining = point.offset - from; const walker = stage.ownerDocument.createTreeWalker(span, 4);
    for (let text = walker.nextNode(); text; text = walker.nextNode()) { if (remaining <= text.textContent!.length) return { node: text, offset: remaining }; remaining -= text.textContent!.length; }
    return { node: span, offset: span.childNodes.length };
  }
  return undefined;
}
/** Highlight only projected, mounted fragments; never asks the canvas for cold pages. */
export function paintWordV3Selection(stage: HTMLElement, logical: WordV3Selection, layer: HTMLElement): void {
  layer.replaceChildren(); const ordered = logical.ordered(); if (!ordered) return;
  const bounds = stage.getBoundingClientRect();
  for (const span of stage.querySelectorAll<HTMLElement>("[data-word-source-node]")) {
    const chunkId = span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId; if (!chunkId) continue;
    const start = { chunkId, nodeId: span.dataset.wordSourceNode!, offset: Number(span.dataset.wordFrom) }, end = { ...start, offset: Number(span.dataset.wordTo) };
    if (logical.compare(end, ordered[0]) <= 0 || logical.compare(start, ordered[1]) >= 0) continue;
    const range = stage.ownerDocument.createRange(); range.selectNodeContents(span);
    const from = logical.compare(start, ordered[0]) < 0 ? wordV3DomBoundary(stage, ordered[0]) : undefined;
    const to = logical.compare(end, ordered[1]) > 0 ? wordV3DomBoundary(stage, ordered[1]) : undefined;
    if (from) range.setStart(from.node, from.offset); if (to) range.setEnd(to.node, to.offset);
    for (const rect of range.getClientRects()) { const box = stage.ownerDocument.createElement("i"); box.style.cssText = `position:absolute;pointer-events:none;background:#468bdf44;left:${rect.left - bounds.left}px;top:${rect.top - bounds.top}px;width:${rect.width}px;height:${rect.height}px`; layer.append(box); }
  }
}
