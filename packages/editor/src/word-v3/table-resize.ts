import type { WordKernelSession, WordNodeTarget } from "@doffi/core";
import type { VirtualizedWordCanvas, WordCanvasPin } from "@doffi/render";
import type { WordV3Point } from "./selection.js";

/** Independent leases prevent blur from releasing an active IME or drag pin. */
export class WordV3Pins {
  private readonly leases = new Map<string, WordCanvasPin[]>();
  constructor(readonly canvas: VirtualizedWordCanvas) {}
  has(reason: string): boolean { return this.leases.has(reason); }
  get count(): number { return [...this.leases.values()].reduce((n, pins) => n + pins.length, 0); }
  pin(reason: string, point: WordV3Point): void {
    this.release(reason);
    const page = this.canvas.layout.firstPageForChunk(point.chunkId) + (this.canvas.layout.getChunk(point.chunkId).blocks.find(b => b.blockId === point.nodeId)?.startPage ?? 0);
    this.leases.set(reason, [this.canvas.pinBlock(point.chunkId, point.nodeId), this.canvas.pinPageRange(Math.max(0, page - 2), Math.min(this.canvas.layout.pageCount() - 1, page + 2))]);
  }
  release(reason: string): void { for (const pin of this.leases.get(reason) ?? []) this.canvas.unpin(pin); this.leases.delete(reason); }
  dispose(): void { for (const reason of [...this.leases.keys()]) this.release(reason); }
}
export interface WordV3Resize {
  readonly target: WordNodeTarget; readonly point: WordV3Point;
  readonly axis: "column" | "row"; readonly index?: number; readonly widths?: readonly number[]; readonly height?: number;
}
/** A host may attach native pointer handles via begin(); no document globals survive end/dispose. */
export class WordV3TableResize {
  private cancelDrag: (() => void) | undefined;
  constructor(readonly canvas: VirtualizedWordCanvas, readonly session: WordKernelSession, readonly pins: WordV3Pins, readonly changed: (ids: readonly string[]) => Promise<void>, readonly onError: (error: unknown) => void) {}
  begin(event: PointerEvent, resize: WordV3Resize): void {
    this.cancel(); event.preventDefault(); this.pins.pin("table-drag", resize.point);
    const view = this.canvas.element.ownerDocument.defaultView!, origin = resize.axis === "column" ? event.clientX : event.clientY;
    let delta = 0, ended = false;
    const move = (next: PointerEvent): void => { if (next.pointerId !== event.pointerId) return; delta = ((resize.axis === "column" ? next.clientX : next.clientY) - origin) * 3 / 4; };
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
