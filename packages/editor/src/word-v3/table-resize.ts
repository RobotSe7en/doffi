import type { WordKernelSession, WordNodeTarget } from "@doffi/core";
import type { VirtualizedWordCanvas, WordCanvasPin } from "@doffi/render";
import type { WordV3Point } from "./selection.js";

interface PinLease { readonly layout: VirtualizedWordCanvas["layout"]; readonly handles: readonly WordCanvasPin[]; readonly chunkId: string; readonly nodeId: string; readonly page: number; readonly start: number; readonly end: number }
/** Independent leases prevent blur from releasing an active IME or drag pin. */
export class WordV3Pins {
  private readonly leases = new Map<string, PinLease>();
  private focusMoved = false;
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
    return this.currentPage(point, preferred ?? 0);
  }
  private bodyChunk(chunkId: string): boolean {
    const layout = this.canvas.layout;
    return layout.hasChunk?.(chunkId) ?? layout.chunkIds.includes(chunkId);
  }
  private currentPage(point: WordV3Point, preferred: number): number {
    const layout = this.canvas.layout;
    if (!this.bodyChunk(point.chunkId)) return Math.max(0, Math.min(layout.pageCount() - 1, preferred));
    if (typeof layout.page !== "function") return preferred;
    return this.canvas.fragmentPage(point.chunkId, point.nodeId, preferred, point.offset);
  }
  get focusPage(): number | undefined { return this.leases.get("focus")?.page; }
  /** Only a mounted focus can migrate. Never attach the offscreen endpoint
   * of a logical selection (e.g. Select All) to a former input lease. */
  refreshFocus(point: WordV3Point | undefined): boolean {
    const previous = this.leases.get("focus");
    if (!previous) return false;
    if (!point || previous.chunkId !== point.chunkId || previous.nodeId !== point.nodeId) {
      this.release("focus");
      return true;
    }
    const page = this.currentPage(point, previous.page);
    const moved = page !== previous.page || this.focusMoved || previous.layout !== this.canvas.layout;
    if (moved) this.pin("focus", point, page);
    this.focusMoved = false;
    return moved;
  }
  pin(reason: string, point: WordV3Point, pageIndex?: number): void {
    const previous = this.leases.get(reason), layout = this.canvas.layout;
    const preferred = pageIndex ?? this.pageForPoint(point, previous?.page);
    const page = this.currentPage(point, preferred);
    const start = Math.max(0, page - 2), end = Math.min(layout.pageCount() - 1, page + 2);
    const body = this.bodyChunk(point.chunkId);
    const valid = !body || typeof layout.page !== "function" || layout.page(page).chunkSlices.some(slice => slice.chunkId === point.chunkId);
    if (valid && previous && previous.layout === layout && previous.chunkId === point.chunkId && previous.nodeId === point.nodeId && previous.page === page && previous.start === start && previous.end === end) return;
    const handles: WordCanvasPin[] = [];
    try {
      // Auxiliary stories and zero-height source chunks own no body band.
      if (body && valid) handles.push(this.canvas.pinBlock(point.chunkId, point.nodeId, page));
      handles.push(handles.length && typeof layout.page === "function"
        ? this.canvas.pinPageRange(start, end, handles[0]) : this.canvas.pinPageRange(start, end));
    } catch (error) { handles.forEach(handle => this.canvas.unpin(handle)); throw error; }
    this.leases.set(reason, { layout, handles, chunkId: point.chunkId, nodeId: point.nodeId, page, start, end });
    if (reason === "focus") this.focusMoved = page !== preferred;
    for (const handle of previous?.handles ?? []) this.canvas.unpin(handle);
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
    const move = (next: PointerEvent): void => { if (next.pointerId !== event.pointerId) return; delta = ((resize.axis === "column" ? next.clientX : next.clientY) - origin) * 3 / 4 / this.canvas.displayScale; };
    const cleanup = (): void => { if (ended) return; ended = true; view.removeEventListener("pointermove", move); view.removeEventListener("pointerup", up); view.removeEventListener("pointercancel", cancel); this.pins.release("table-drag"); this.cancelDrag = undefined; void this.changed([]).catch(this.onError); };
    const cancel = (next: PointerEvent): void => { if (next.pointerId === event.pointerId) cleanup(); };
    const up = (next: PointerEvent): void => {
      if (next.pointerId !== event.pointerId) return;
      move(next); cleanup();
      if (!delta) return;
      const run = resize.axis === "column" ? this.session.setTableColumnWidths(resize.target, (resize.widths ?? []).map((width, i) => i === (resize.index ?? 0) ? Math.max(1, width + delta) : width)) : this.session.setTableRowHeight(resize.target, Math.max(1, (resize.height ?? 18) + delta), "exact");
      void run.then(() => this.changed([resize.point.chunkId])).catch(this.onError);
    };
    this.cancelDrag = cleanup; view.addEventListener("pointermove", move); view.addEventListener("pointerup", up); view.addEventListener("pointercancel", cancel);
  }
  cancel(): void { this.cancelDrag?.(); }
  dispose(): void { this.cancel(); }
}
