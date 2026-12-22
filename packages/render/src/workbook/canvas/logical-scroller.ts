export interface WorkbookScrollPosition { readonly top: number; readonly left: number }
export function workbookScrollbarThumb(total: number, viewport: number, track: number, position: number): { readonly size: number; readonly offset: number } {
  if (![total, viewport, track, position].every(value => Number.isFinite(value) && value >= 0)) throw new Error("Invalid scrollbar geometry.");
  const size = Math.min(track, Math.max(22, track * Math.min(1, viewport / Math.max(1, total))));
  return { size, offset: total > viewport ? Math.min(1, position / (total - viewport)) * (track - size) : 0 };
}
export interface LogicalWorkbookScrollerOptions { readonly onScroll: (position: WorkbookScrollPosition) => void; readonly inertia?: boolean; readonly headerWidth?: number; readonly zoom?: () => number }
/** Scroll positions are JS doubles. DOM tracks remain viewport sized, so neither
 * CSS height limits nor device-pixel rounding can truncate the worksheet. */
export class LogicalWorkbookScroller {
  readonly vertical: HTMLDivElement; readonly horizontal: HTMLDivElement;
  private readonly vThumb: HTMLDivElement; private readonly hThumb: HTMLDivElement;
  private width = 1; private height = 1; private totalWidth = 1; private totalHeight = 1;
  private verticalLength = 0; private horizontalLength = 0;
  private top = 0; private left = 0; private frame = 0; private velocityX = 0; private velocityY = 0; private disposed = false;
  private readonly cleanup: (() => void)[] = [];
  constructor(readonly host: HTMLElement, readonly options: LogicalWorkbookScrollerOptions) {
    const doc = host.ownerDocument;
    const track = (vertical: boolean): [HTMLDivElement, HTMLDivElement] => {
      const bar = doc.createElement("div"), thumb = doc.createElement("div");
      bar.dataset.workbookScrollbar = vertical ? "vertical" : "horizontal"; bar.setAttribute("role", "scrollbar"); bar.setAttribute("aria-orientation", vertical ? "vertical" : "horizontal");
      bar.style.cssText = `position:absolute;background:#eef0f3;touch-action:none;${vertical ? "right:0;top:24px;bottom:14px;width:14px" : "left:" + (options.headerWidth ?? 48) + "px;right:14px;bottom:0;height:14px"}`;
      thumb.style.cssText = `position:absolute;background:#a5acb8;border-radius:5px;${vertical ? "width:10px;left:2px" : "height:10px;top:2px"}`;
      bar.append(thumb); host.append(bar);
      let dragging: { pointer: number; start: number; value: number } | undefined;
      const down = (event: PointerEvent): void => {
        event.preventDefault(); this.stopInertia(); const box = bar.getBoundingClientRect(), point = vertical ? event.clientY - box.top : this.rtl ? box.right - event.clientX : event.clientX - box.left;
        if (event.target !== thumb) { const ratio = point / Math.max(1, vertical ? box.height : box.width); this.scrollTo(vertical ? this.left : ratio * this.maxLeft, vertical ? ratio * this.maxTop : this.top); }
        dragging = { pointer: event.pointerId, start: vertical ? event.clientY : event.clientX, value: vertical ? this.top : this.left }; bar.setPointerCapture?.(event.pointerId);
      };
      const move = (event: PointerEvent): void => {
        if (!dragging || dragging.pointer !== event.pointerId) return;
        const length = vertical ? bar.clientHeight : bar.clientWidth, thumbLength = vertical ? thumb.clientHeight : thumb.clientWidth;
        const value = dragging.value + ((vertical ? event.clientY : event.clientX) - dragging.start) * (!vertical && this.rtl ? -1 : 1) / Math.max(1, (length - thumbLength) * (this.options.zoom?.() ?? 1)) * (vertical ? this.maxTop : this.maxLeft);
        this.scrollTo(vertical ? this.left : value, vertical ? value : this.top);
      };
      const up = (): void => { dragging = undefined; };
      bar.addEventListener("pointerdown", down); bar.addEventListener("pointermove", move); bar.addEventListener("pointerup", up); bar.addEventListener("pointercancel", up);
      this.cleanup.push(() => { bar.removeEventListener("pointerdown", down); bar.removeEventListener("pointermove", move); bar.removeEventListener("pointerup", up); bar.removeEventListener("pointercancel", up); });
      return [bar, thumb];
    };
    [this.vertical, this.vThumb] = track(true); [this.horizontal, this.hThumb] = track(false);
    const wheel = (event: WheelEvent): void => {
      event.preventDefault(); const scale = event.deltaMode === 1 ? 20 : event.deltaMode === 2 ? this.height : 1 / (this.options.zoom?.() ?? 1);
      const dx = (event.shiftKey && !event.deltaX ? event.deltaY : event.deltaX) * scale * (this.rtl && event.deltaX ? -1 : 1), dy = (event.shiftKey && !event.deltaX ? 0 : event.deltaY) * scale;
      this.scrollBy(dx, dy);
      if (this.options.inertia && event.deltaMode !== 0) { this.velocityX = dx * .25; this.velocityY = dy * .25; }
    };
    host.addEventListener("wheel", wheel, { passive: false }); this.cleanup.push(() => host.removeEventListener("wheel", wheel));
  }
  private rtl=false;
  setRightToLeft(rtl:boolean):void {
    if (this.rtl===rtl) return;
    this.rtl=rtl;
    this.stopInertia();
    this.vertical.style.left=rtl?"0":"";
    this.vertical.style.right=rtl?"":"0";
    const inset = (this.options.headerWidth ?? 48) + "px";
    this.horizontal.style.left=rtl?"14px":inset;
    this.horizontal.style.right=rtl?inset:"14px";
    this.paint();
  }
  get position(): WorkbookScrollPosition { return { top: this.top, left: this.left }; }
  get maxTop(): number { return Math.max(0, this.totalHeight - this.height); }
  get maxLeft(): number { return Math.max(0, this.totalWidth - this.width); }
  configure(totalWidth: number, totalHeight: number, width: number, height: number): void {
    if (![totalWidth, totalHeight, width, height].every(value => Number.isFinite(value) && value >= 0)) throw new Error("Invalid logical scroll extent.");
    width = Math.max(1, width); height = Math.max(1, height);
    if (totalWidth === this.totalWidth && totalHeight === this.totalHeight && width === this.width && height === this.height) return;
    if (width !== this.width || height !== this.height || !this.verticalLength || !this.horizontalLength) { this.verticalLength = this.vertical.clientHeight; this.horizontalLength = this.horizontal.clientWidth; }
    const left = this.left, top = this.top;
    this.totalWidth = totalWidth; this.totalHeight = totalHeight; this.width = width; this.height = height;
    this.left = Math.max(0, Math.min(this.maxLeft, left)); this.top = Math.max(0, Math.min(this.maxTop, top)); this.paint();
    if (left !== this.left || top !== this.top) this.schedule();
  }
  scrollBy(left: number, top: number): void { this.scrollTo(this.left + left, this.top + top); }
  scrollTo(left: number, top: number, notify = true): void {
    if (this.disposed || !Number.isFinite(left) || !Number.isFinite(top)) return;
    if (!notify) { this.stopInertia(); if (this.frame) this.host.ownerDocument.defaultView!.cancelAnimationFrame(this.frame); this.frame = 0; }
    left = Math.max(0, Math.min(this.maxLeft, left)); top = Math.max(0, Math.min(this.maxTop, top));
    if (left === this.left && top === this.top) return;
    this.left = left; this.top = top; this.paint(); if (notify) this.schedule();
  }
  /** Deliver the current coalesced position before a caller awaits painting. */
  flush(): void {
    if (!this.frame || this.disposed) return;
    this.host.ownerDocument.defaultView!.cancelAnimationFrame(this.frame); this.frame = 0; this.options.onScroll(this.position);
    if (Math.abs(this.velocityX) + Math.abs(this.velocityY) > .5) this.schedule();
  }
  page(direction: -1 | 1): void { this.scrollBy(0, direction * this.height); }
  home(end = false): void { this.scrollTo(end ? this.maxLeft : 0, end ? this.maxTop : 0); }
  private schedule(): void {
    if (this.frame || this.disposed) return;
    const win = this.host.ownerDocument.defaultView!;
    this.frame = win.requestAnimationFrame(() => {
      this.frame = 0; if (this.disposed) return; this.options.onScroll(this.position);
      if (Math.abs(this.velocityX) + Math.abs(this.velocityY) > .5) {
        this.velocityX *= .8; this.velocityY *= .8;
        this.left = Math.max(0, Math.min(this.maxLeft, this.left + this.velocityX)); this.top = Math.max(0, Math.min(this.maxTop, this.top + this.velocityY)); this.paint(); this.schedule();
      }
    });
  }
  private stopInertia(): void { this.velocityX = 0; this.velocityY = 0; }
  private paint(): void {
    for (const [bar, thumb, total, view, value, vertical] of [[this.vertical, this.vThumb, this.totalHeight, this.height, this.top, true], [this.horizontal, this.hThumb, this.totalWidth, this.width, this.left, false]] as const) {
      const track = vertical ? this.verticalLength : this.horizontalLength, { size, offset } = workbookScrollbarThumb(total, view, track, value);
      thumb.style[vertical ? "height" : "width"] = size + "px"; thumb.style[vertical ? "top" : "left"] = (!vertical && this.rtl ? track-size-offset:offset) + "px";
      bar.setAttribute("aria-valuemin", "0"); bar.setAttribute("aria-valuemax", String(Math.max(0, total - view))); bar.setAttribute("aria-valuenow", String(value));
    }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.stopInertia(); if (this.frame) this.host.ownerDocument.defaultView!.cancelAnimationFrame(this.frame); this.frame = 0; this.cleanup.splice(0).forEach(fn => fn()); this.vertical.remove(); this.horizontal.remove(); }
}
