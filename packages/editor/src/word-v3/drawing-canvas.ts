import type { WordDrawing, DeepReadonly, WordDrawingChanges } from "@doffi/core";
import type { WordEditorController } from "./editor.js";

type Point = { x: number; y: number };
type Grip = "rotate" | "top" | "right" | "bottom" | "left";
type Region = { pageIndex: number; x: number; y: number; width: number; height: number };
const local = (value: Point, degrees: number): Point => {
  const a = (degrees * Math.PI) / 180;
  return { x: value.x * Math.cos(a) - value.y * Math.sin(a), y: value.x * Math.sin(a) + value.y * Math.cos(a) };
};
const bounds = (a: Point, b: Point) => ({
  x: Math.min(a.x, b.x),
  y: Math.min(a.y, b.y),
  width: Math.abs(a.x - b.x),
  height: Math.abs(a.y - b.y),
});
const clamp = (x: number, min: number, max: number) => Math.max(min, Math.min(x, max));

/** Reuse the text selection bitmap. All hit regions are in viewport CSS
 * pixels. Durable rectangle coordinates are in physical page points. */
export class WordDrawingCanvas {
  region: Readonly<Region> | undefined;
  regionMode = false;
  cropMode = false;
  private grips: { kind: Grip; position: Point }[] = [];
  private end: (() => void) | undefined;
  private marked = false;
  constructor(
    readonly editor: WordEditorController,
    readonly ids: () => readonly string[],
    readonly frame: (id: string) => HTMLElement | null,
    readonly choose: (ids: readonly string[]) => void,
  ) {
    editor.setSelectionOverlay(this.paint);
  }
  private page(index: number): HTMLElement | null {
    return this.editor.canvas.stage.querySelector<HTMLElement>('[data-word-page-index="' + index + '"]');
  }
  private regionBox(): { x: number; y: number; width: number; height: number } | undefined {
    const region = this.region;
    if (!region) return;
    const page = this.page(region.pageIndex)?.getBoundingClientRect();
    if (!page) return;
    const ratio = this.editor.canvas.displayScale / 0.75;
    return {
      x: page.left + region.x * ratio,
      y: page.top + region.y * ratio,
      width: region.width * ratio,
      height: region.height * ratio,
    };
  }
  private paint = (ctx: CanvasRenderingContext2D, viewport: HTMLElement): void => {
    this.grips = [];
    const ids = this.ids(),
      box = this.regionBox();
    if (!box && !ids.length) return;
    const offset = viewport.getBoundingClientRect();
    ctx.save();
    ctx.translate(-offset.left - viewport.clientLeft, -offset.top - viewport.clientTop);
    ctx.strokeStyle = "#2f5496";
    ctx.lineWidth = 1.5;
    if (box) {
      ctx.fillStyle = "rgba(46,102,197,.1)";
      ctx.fillRect(box.x, box.y, box.width, box.height);
      ctx.setLineDash([4, 3]);
      ctx.strokeRect(box.x, box.y, box.width, box.height);
      ctx.setLineDash([]);
    }
    if (ids.length > 1) {
      const selected = new Set(ids);
      for (const frame of this.editor.canvas.stage.querySelectorAll<HTMLElement>("[data-sdk-word-object]")) {
        if (!selected.has(frame.dataset.sdkWordObject!)) continue;
        const rect = frame.getBoundingClientRect();
        if (rect.width || rect.height) ctx.strokeRect(rect.left, rect.top, rect.width, rect.height);
      }
    } else if (ids.length === 1 && this.editor.editable && !box) {
      const id = ids[0]!,
        frame = this.frame(id);
      const drawing = this.editor.session.getDrawings().find((d) => d.nodeId === id);
      if (frame && drawing && drawing.kind !== "connector" && !frame.querySelector('[contenteditable="true"]')) {
        const rect = frame.getBoundingClientRect(),
          zoom = this.editor.canvas.displayScale;
        const hw = (frame.offsetWidth * zoom) / 2,
          hh = (frame.offsetHeight * zoom) / 2,
          cx = rect.left + rect.width / 2,
          cy = rect.top + rect.height / 2;
        const angle = Number(/rotate\(([-.\d]+)deg\)/.exec(frame.style.transform)?.[1] ?? drawing.geometry.rotation);
        const add = (kind: Grip, x: number, y: number) => {
          const p = local({ x, y }, angle);
          this.grips.push({ kind, position: { x: cx + p.x, y: cy + p.y } });
        };
        ctx.translate(cx, cy);
        ctx.rotate((angle * Math.PI) / 180);
        if (drawing.kind === "image" && this.cropMode) {
          ctx.fillStyle = "#111";
          for (const [side, x, y] of [
            ["left", -hw, 0],
            ["top", 0, -hh],
            ["right", hw, 0],
            ["bottom", 0, hh],
          ] as const) {
            add(side, x, y);
            if (x) ctx.fillRect(x - 3, -9, 6, 18);
            else ctx.fillRect(-9, y - 3, 18, 6);
          }
        } else {
          add("rotate", 0, -hh - 23);
          ctx.beginPath();
          ctx.moveTo(0, -hh);
          ctx.lineTo(0, -hh - 17);
          ctx.stroke();
          ctx.fillStyle = "#fff";
          ctx.beginPath();
          ctx.arc(0, -hh - 23, 6, 0, Math.PI * 2);
          ctx.fill();
          ctx.stroke();
        }
      }
    }
    ctx.restore();
  };
  redraw(): void {
    const active = !!this.ids().length || !!this.region;
    if (active || this.marked) this.editor.repaintSelection();
    this.marked = active;
  }
  reset(): void {
    this.end?.();
    this.cropMode = false;
    this.regionMode = false;
    this.region = undefined;
    this.redraw();
  }
  toggle(mode: "region" | "crop"): void {
    const enable = mode === "region" ? !this.regionMode : !this.cropMode;
    this.reset();
    if (mode === "region") this.regionMode = enable;
    else this.cropMode = enable;
    this.editor.canvas.stage.focus({ preventScroll: true });
    this.redraw();
  }
  pointer(event: PointerEvent): boolean {
    if (event.button !== 0 || this.editor.input.composing) return false;
    const p = { x: event.clientX, y: event.clientY };
    const grip = this.grips.find((hit) => Math.hypot(p.x - hit.position.x, p.y - hit.position.y) <= 10);
    if (this.regionMode || event.altKey) {
      const page = (event.target as Element).closest<HTMLElement>("[data-word-page-index]");
      if (!page) return false;
      const pageIndex = Number(page.dataset.wordPageIndex);
      const point = (next: PointerEvent) => {
        const rect = page.getBoundingClientRect(),
          ratio = 0.75 / this.editor.canvas.displayScale;
        return {
          x: clamp(next.clientX - rect.left, 0, rect.width) * ratio,
          y: clamp(next.clientY - rect.top, 0, rect.height) * ratio,
        };
      };
      const first = point(event),
        saved = this.region;
      this.watch(
        event,
        (next) => {
          this.region = { pageIndex, ...bounds(first, point(next)) };
          this.redraw();
        },
        (commit) => {
          if (!commit) {
            this.region = saved;
            this.redraw();
            return;
          }
          const area = this.regionBox(),
            ids: string[] = [];
          if (area)
            for (const frame of page.querySelectorAll<HTMLElement>("[data-sdk-word-object]")) {
              const rect = frame.getBoundingClientRect();
              if (
                rect.left >= area.x &&
                rect.right <= area.x + area.width &&
                rect.top >= area.y &&
                rect.bottom <= area.y + area.height &&
                (rect.width || rect.height) &&
                getComputedStyle(frame).visibility !== "hidden"
              )
                ids.push(frame.dataset.sdkWordObject!);
            }
          this.regionMode = false;
          this.choose(event.shiftKey ? [...this.ids(), ...ids] : ids);
          this.redraw();
        },
      );
      return true;
    }
    this.region = undefined;
    const id = this.ids()[0],
      frame = id && this.frame(id),
      drawing = id && this.editor.session.getDrawings().find((item) => item.nodeId === id);
    if (!grip || !id || !this.editor.editable || !drawing || !frame) {
      this.cropMode = false;
      this.redraw();
      return false;
    }
    this.change(event, grip.kind, frame, drawing);
    return true;
  }
  private watch(start: PointerEvent, update: (next: PointerEvent) => void, finish: (commit: boolean) => void): void {
    this.end?.();
    start.preventDefault();
    start.stopImmediatePropagation();
    this.editor.canvas.stage.focus({ preventScroll: true });
    const doc = this.editor.canvas.stage.ownerDocument;
    const move = (event: PointerEvent) => {
      if (event.pointerId === start.pointerId) update(event);
    };
    const stop = (commit: boolean) => {
      doc.removeEventListener("pointermove", move);
      doc.removeEventListener("pointerup", up);
      doc.removeEventListener("pointercancel", cancel);
      this.end = undefined;
      finish(commit);
    };
    const up = (event: PointerEvent) => {
      if (event.pointerId === start.pointerId) {
        update(event);
        stop(true);
      }
    };
    const cancel = (event: PointerEvent) => {
      if (event.pointerId === start.pointerId) stop(false);
    };
    this.end = () => stop(false);
    doc.addEventListener("pointermove", move);
    doc.addEventListener("pointerup", up);
    doc.addEventListener("pointercancel", cancel);
  }
  private change(start: PointerEvent, grip: Grip, frame: HTMLElement, drawing: DeepReadonly<WordDrawing>): void {
    const { transform, clipPath } = frame.style,
      g = drawing.geometry,
      box = frame.getBoundingClientRect();
    const angle = (next: PointerEvent) =>
      (Math.atan2(next.clientY - box.top - box.height / 2, next.clientX - box.left - box.width / 2) * 180) / Math.PI;
    let change: WordDrawingChanges | undefined;
    this.watch(
      start,
      (next) => {
        const dx = next.clientX - start.clientX,
          dy = next.clientY - start.clientY;
        if (Math.hypot(dx, dy) < 1) {
          change = undefined;
          frame.style.transform = transform;
          frame.style.clipPath = clipPath;
          return;
        }
        if (grip === "rotate") {
          let degrees = g.rotation + angle(next) - angle(start);
          if (next.shiftKey) degrees = Math.round(degrees / 15) * 15;
          const rotation = ((degrees % 360) + 360) % 360;
          change = { geometry: { ...g, rotation } };
          frame.style.transform = "rotate(" + rotation + "deg) " + transform.replace(/rotate\([^)]+\)/g, "");
        } else if (drawing.kind === "image") {
          const crop = { ...(drawing.crop ?? { left: 0, right: 0, top: 0, bottom: 0 }) };
          const p = local({ x: dx, y: dy }, -g.rotation);
          const h = grip === "left" || grip === "right",
            flipped = h ? g.flipH : g.flipV;
          const a = h ? "left" : "top",
            b = h ? "right" : "bottom",
            side = flipped ? (grip === a ? b : a) : grip,
            other = side === a ? b : a;
          const delta =
            ((grip === a ? 1 : -1) * (h ? p.x : p.y)) /
            Math.max(1, (h ? frame.offsetWidth : frame.offsetHeight) * this.editor.canvas.displayScale);
          const remaining = 1 - crop[a] - crop[b],
            old = crop[side];
          crop[side] = clamp(old + delta * remaining, 0, 1 - crop[other] - 0.001);
          const inset = Math.max(0, (crop[side] - old) / remaining) * 100;
          frame.style.clipPath =
            "inset(" +
            ["top", "right", "bottom", "left"].map((key) => (grip === key ? inset + "%" : "0")).join(" ") +
            ")";
          change = crop[side] !== old ? { crop } : undefined;
        }
        this.redraw();
      },
      (commit) => {
        frame.style.transform = transform;
        frame.style.clipPath = clipPath;
        this.redraw();
        if (commit && change && this.editor.editable && this.ids().includes(drawing.nodeId)) {
          const next = change;
          void this.editor
            .run(() => this.editor.session.updateDrawing(drawing.nodeId, next))
            .catch((error) => this.editor.error(error));
        }
      },
    );
  }
  dispose(): void {
    this.end?.();
    this.editor.setSelectionOverlay(undefined);
  }
}
