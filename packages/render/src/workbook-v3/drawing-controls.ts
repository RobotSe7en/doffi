import type { WorkbookDrawingEdit, WorkbookSnapshot } from "@doffi/core";

export interface WorkbookDrawingInteraction {
    editable(): boolean;
    select(nodeId: string | undefined): void;
    open(nodeId: string): void;
    edit(input: WorkbookDrawingEdit): void;
    follow(nodeId: string): void;
}
type ObjectInfo = NonNullable<WorkbookSnapshot["metadata"]["workbook"]["objects"]>[number];

/** Pointer ownership stays on the rendered object body. Frozen fragments are
 * clipped views of the same unscaled object, so deltas never include scrolling
 * offsets or the clip's origin. Capture is cancelled if its source is replaced. */
export class WorkbookDrawingControls {
    private nodeId: string | undefined;
    private abort: (() => void) | undefined;
    private readonly bodies = new Map<HTMLElement, ObjectInfo>();
    constructor(private readonly view: HTMLElement, private readonly host: WorkbookDrawingInteraction) {}
    clear(): void {
        this.abort?.();
        this.bodies.clear();
    }
    attach(root: HTMLElement, snapshot: WorkbookSnapshot, sheetId: string): void {
        this.clear();
        const objects = new Map((snapshot.metadata.workbook.objects ?? []).filter(o => o.sheetId === sheetId).map(o => [o.nodeId, o]));
        const rtl = snapshot.metadata.workbook.sheets.find(s => s.sheetId === sheetId)?.rightToLeft ?? false;
        for (const fragment of root.querySelectorAll<HTMLElement>('[data-office-view="workbook-drawing"]')) {
            const source = objects.get(fragment.dataset.sourceNodeId!);
            const body = fragment.querySelector<HTMLElement>('[data-office-view="workbook-drawing-body"]');
            if (!body || !source || source.locks?.noSelect) continue;
            this.bodies.set(body, source);
            body.style.pointerEvents = "auto";
            body.style.touchAction = "none";
            body.setAttribute("aria-label", source.name ?? "绘图");
            body.setAttribute("role", "img");
            body.addEventListener("pointerdown", event => this.begin(event, body, source, rtl));
            body.addEventListener("dblclick", event => {
                event.preventDefault(); event.stopPropagation();
                if (this.host.editable()) this.host.open(source.nodeId); else this.host.follow(source.nodeId);
            });
        }
        this.select(this.nodeId);
    }
    select(nodeId: string | undefined): void {
        this.nodeId = nodeId;
        for (const [body, source] of this.bodies) {
            const selected = source.nodeId === nodeId;
            const editable = this.host.editable();
            body.style.cursor = editable && !source.locks?.noMove ? "move" : "pointer";
            body.style.outline = selected ? "2px solid #217346" : "";
            body.style.outlineOffset = "-2px";
            body.dataset.selected = String(selected);
            for (const control of body.querySelectorAll("[data-drawing-handle]")) control.remove();
            if (!selected || !editable) continue;
            const handle = (kind: string, label: string, style: string) => {
                const point = body.ownerDocument.createElement("span");
                point.dataset.drawingHandle = kind;
                point.setAttribute("aria-label", label); point.title = label;
                point.style.cssText = "position:absolute;box-sizing:border-box;width:12px;height:12px;background:white;border:2px solid #217346;pointer-events:auto;" + style;
                body.append(point);
            };
            if (!source.locks?.noResize) handle("resize", "调整绘图大小", "right:0;bottom:0;cursor:nwse-resize");
            if (!source.locks?.noRot) handle("rotate", "旋转绘图", "left:calc(50% - 6px);top:0;border-radius:50%;cursor:grab");
        }
    }
    private begin(event: PointerEvent, body: HTMLElement, source: ObjectInfo, rtl: boolean): void {
        if (event.button !== 0 || !event.isPrimary) return;
        event.preventDefault(); event.stopPropagation();
        const kind = (event.target as HTMLElement).dataset.drawingHandle ?? "move";
        this.abort?.();
        this.host.select(source.nodeId);
        if (event.ctrlKey || event.metaKey) { this.host.follow(source.nodeId); return; }
        if (!this.host.editable() || (kind === "move" && source.locks?.noMove)) return;
        const document = body.ownerDocument, win = document.defaultView!;
        const rect = body.getBoundingClientRect();
        const host = this.view.getRootNode() as ShadowRoot;
        const layer = host.host as HTMLElement, origin = layer.getBoundingClientRect();
        const scaleX = origin.width / parseFloat(layer.style.width);
        const scaleY = origin.height / parseFloat(layer.style.height);
        if (!(scaleX > 0 && scaleY > 0)) return;
        const width = parseFloat(win.getComputedStyle(body).width), height = parseFloat(win.getComputedStyle(body).height);
        const cx = rect.left + rect.width / 2, cy = rect.top + rect.height / 2;
        const left = (cx - origin.left) / scaleX - width / 2, top = (cy - origin.top) / scaleY - height / 2;
        const transform = new win.DOMMatrixReadOnly(win.getComputedStyle(body).transform);
        const inverse = transform.inverse(), direction = rtl ? -1 : 1;
        const ghost = document.createElement("div");
        ghost.style.cssText = "position:absolute;pointer-events:none;border:1px dashed #217346;box-sizing:border-box;background:rgba(33,115,70,.1);";
        let result: WorkbookDrawingEdit | undefined;
        const update = (move: PointerEvent) => {
            if (move.pointerId !== event.pointerId) return;
            const dx = (move.clientX - event.clientX) / scaleX, dy = (move.clientY - event.clientY) / scaleY;
            if (Math.hypot(dx, dy) < 2) { result = undefined; ghost.remove(); return; }
            let x = dx, y = dy, dw = 0, dh = 0;
            ghost.style.transform = body.style.transform;
            if (kind === "rotate") {
                const angle = (p: PointerEvent) => Math.atan2((p.clientY - cy) / scaleY, (p.clientX - cx) / scaleX);
                const rotation = parseFloat(body.style.transform.match(/rotate\(([-+.\de]+)deg/)?.[1] ?? "0");
                const delta = (angle(move) - angle(event)) * 180 / Math.PI;
                result = { nodeId: source.nodeId, rotation: Math.round((rotation + delta) * 100) / 100 % 360 };
                ghost.style.transform = "rotate(" + delta + "deg) " + body.style.transform;
                x = y = 0;
            } else {
                if (kind === "resize") {
                    dw = Math.max(4 - width, inverse.a * dx + inverse.c * dy);
                    dh = Math.max(4 - height, inverse.b * dx + inverse.d * dy);
                    if (source.locks?.noChangeAspect && width && height) {
                        if (Math.abs(dw) > Math.abs(dh)) dh = dw * height / width;
                        else dw = dh * width / height;
                    }
                    // Keep the opposite, transformed corner fixed as the center moves.
                    x = (transform.a * dw + transform.c * dh - dw) / 2;
                    y = (transform.b * dw + transform.d * dh - dh) / 2;
                }
                // Round subpixel DOM noise to the native DrawingML coordinate unit.
                const pt = (pixels: number) => Math.round(pixels * 9525) / 12700;
                result = { nodeId: source.nodeId, motion: { dxPt: pt(direction > 0 ? x : -x - dw),
                    dyPt: pt(y), dwPt: pt(dw), dhPt: pt(dh) } };
            }
            Object.assign(ghost.style, { left: left + x + "px", top: top + y + "px", width: width + dw + "px", height: height + dh + "px" });
            if (!ghost.isConnected) this.view.append(ghost);
        };
        const cleanup = () => {
            this.abort = undefined;
            body.removeEventListener("pointermove", update);
            body.removeEventListener("pointerup", finish);
            body.removeEventListener("pointercancel", cleanup);
            body.removeEventListener("lostpointercapture", cleanup);
            if (body.hasPointerCapture(event.pointerId)) body.releasePointerCapture(event.pointerId);
            ghost.remove();
        };
        const finish = (up: PointerEvent) => {
            if (up.pointerId !== event.pointerId) return;
            update(up); cleanup();
            if (result && this.host.editable()) this.host.edit(result);
        };
        body.setPointerCapture(event.pointerId);
        body.addEventListener("pointermove", update);
        body.addEventListener("pointerup", finish);
        body.addEventListener("pointercancel", cleanup);
        body.addEventListener("lostpointercapture", cleanup);
        this.abort = cleanup;
    }
}
