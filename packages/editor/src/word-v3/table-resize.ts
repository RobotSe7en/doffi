import type { WordKernelSession, WordNodeTarget } from "@doffi/core";
import type { VirtualizedWordCanvas, WordCanvasPin, WordDomData } from "@doffi/render";
import type { WordV3Point } from "./selection.js";

interface PinLease { readonly layout: VirtualizedWordCanvas["layout"]; readonly handles: readonly WordCanvasPin[]; readonly chunkId: string; readonly nodeId: string; readonly page: number; readonly start: number; readonly end: number }
/** Independent leases prevent blur from releasing an active IME or drag pin. */
export class WordV3Pins {
  private readonly leases = new Map<string, PinLease>();
  constructor(readonly canvas: VirtualizedWordCanvas) {}
  has(reason: string): boolean { return this.leases.has(reason); }
  get count(): number { return [...this.leases.values()].reduce((n, lease) => n + lease.handles.length, 0); }
  pageForPoint(point: WordV3Point, preferred: number | undefined = this.leases.get("focus")?.page): number {
    const spans = [...this.canvas.stage.querySelectorAll<HTMLElement>('[data-word-source-node="' + CSS.escape(point.nodeId) + '"]')].filter(span => span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId === point.chunkId && Number(span.dataset.wordFrom) <= point.offset && Number(span.dataset.wordTo) >= point.offset);
    // The previous page remains the exact fragment while this UTF-16 offset is
    // still in its source span. No geometry read or lease change is needed.
    if (preferred !== undefined && spans.some(span => Number(span.closest<HTMLElement>("[data-word-page-index]")?.dataset.wordPageIndex) === preferred)) return preferred;
    const viewport = this.canvas.element.getBoundingClientRect(), candidates = new Map<number, number>();
    const add = (element: HTMLElement): void => {
      const page = element.closest<HTMLElement>("[data-word-page-index]"); if (!page) return;
      const index = Number(page.dataset.wordPageIndex), rect = element.getBoundingClientRect(), distance = Math.max(viewport.top - rect.bottom, rect.top - viewport.bottom, 0);
      candidates.set(index, Math.min(candidates.get(index) ?? Infinity, distance));
    };
    for (const span of spans) add(span);
    if (!candidates.size) for (const element of this.canvas.stage.querySelectorAll<HTMLElement>('[data-node-id="' + CSS.escape(point.nodeId) + '"]')) if (element.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId === point.chunkId) add(element);
    if (preferred !== undefined && candidates.has(preferred)) return preferred;
    if (candidates.size) return [...candidates].sort((a, b) => a[1] - b[1])[0]![0];
    const first = this.canvas.layout.firstPageForChunk(point.chunkId), matches = (data: WordDomData): boolean => data.attrs["data-word-source-node"] === point.nodeId && Number(data.attrs["data-word-from"]) <= point.offset && Number(data.attrs["data-word-to"]) >= point.offset || data.children.some(child => typeof child !== "string" && matches(child));
    const fragment = this.canvas.measurePool.get(point.chunkId)?.fragments.find(item => matches(item.data));
    if (fragment) return first + fragment.page;
    const block = this.canvas.layout.getChunk(point.chunkId).blocks.find(item => item.blockId === point.nodeId);
    return Math.min(this.canvas.layout.pageCount() - 1, first + (block?.startPage ?? 0));
  }
  pin(reason: string, point: WordV3Point, pageIndex?: number): void {
    const previous = this.leases.get(reason), page = pageIndex ?? this.pageForPoint(point, previous?.page);
    const start = Math.max(0, page - 2), end = Math.min(this.canvas.layout.pageCount() - 1, page + 2);
    if (previous && previous.layout === this.canvas.layout && previous.chunkId === point.chunkId && previous.nodeId === point.nodeId && previous.page === page && previous.start === start && previous.end === end) return;
    this.release(reason);
    const handles: WordCanvasPin[] = [];
    try {
      // Auxiliary header/text-box chunks project into a physical body page;
      // they do not own a measured body band. Keep that mounted page leased.
      if (this.canvas.layout.chunkIds.includes(point.chunkId)) handles.push(this.canvas.pinBlock(point.chunkId, point.nodeId, page));
      handles.push(this.canvas.pinPageRange(start, end));
      this.leases.set(reason, { layout: this.canvas.layout, handles, chunkId: point.chunkId, nodeId: point.nodeId, page, start, end });
    } catch (error) { handles.forEach(handle => this.canvas.unpin(handle)); throw error; }
  }
  release(reason: string): void { for (const pin of this.leases.get(reason)?.handles ?? []) this.canvas.unpin(pin); this.leases.delete(reason); }
  dispose(): void { for (const reason of [...this.leases.keys()]) this.release(reason); }
}
export interface WordV3Resize {
  readonly target: WordNodeTarget; readonly point: WordV3Point; readonly pageIndex?: number;
  readonly axis: "column" | "row"; readonly index?: number; readonly widths?: readonly number[]; readonly height?: number;
}
/** A host may attach native pointer handles via begin(); no document globals survive end/dispose. */
export class WordV3TableResize {
  private cancelDrag: (() => void) | undefined;
  constructor(readonly canvas: VirtualizedWordCanvas, readonly session: WordKernelSession, readonly pins: WordV3Pins, readonly changed: (ids: readonly string[]) => Promise<void>, readonly onError: (error: unknown) => void) {}
  begin(event: PointerEvent, resize: WordV3Resize): void {
    this.cancel(); event.preventDefault(); this.pins.pin("table-drag", resize.point, resize.pageIndex);
    const view = this.canvas.element.ownerDocument.defaultView!, origin = resize.axis === "column" ? event.clientX : event.clientY;
    let delta = 0, ended = false;
    const move = (next: PointerEvent): void => { if (next.pointerId !== event.pointerId) return; delta = ((resize.axis === "column" ? next.clientX : next.clientY) - origin) * 3 / 4 / this.canvas.zoom; };
    const cleanup = (): void => { if (ended) return; ended = true; view.removeEventListener("pointermove", move); view.removeEventListener("pointerup", up); view.removeEventListener("pointercancel", cancel); this.pins.release("table-drag"); this.cancelDrag = undefined; void this.changed([]).catch(this.onError); };
    const cancel = (next: PointerEvent): void => { if (next.pointerId === event.pointerId) cleanup(); };
    const up = (next: PointerEvent): void => {
      if (next.pointerId !== event.pointerId) return;
      move(next); cleanup();
      const run = resize.axis === "column" ? this.session.setTableColumnWidths(resize.target, (resize.widths ?? []).map((width, i) => i === (resize.index ?? 0) ? Math.max(1, width + delta) : width)) : this.session.setTableRowHeight(resize.target, Math.max(1, (resize.height ?? 18) + delta), "exact");
      void run.then(() => this.changed([resize.point.chunkId])).catch(this.onError);
    };
    this.cancelDrag = cleanup; view.addEventListener("pointermove", move); view.addEventListener("pointerup", up); view.addEventListener("pointercancel", cancel);
  }
  cancel(): void { this.cancelDrag?.(); }
  dispose(): void { this.cancel(); }
}
