/** A view-only overlay preserves source text, DOM offsets and Kernel history. */
export class WordFormattingMarks {
    readonly canvas: HTMLCanvasElement;
    visible = false;
    constructor(private readonly stage: HTMLElement) { this.canvas = stage.ownerDocument.createElement("canvas"); this.canvas.dataset.doffiWordFormattingMarks = ""; this.canvas.setAttribute("aria-hidden", "true"); this.canvas.contentEditable = "false"; this.canvas.style.cssText = "position:absolute;inset:0;pointer-events:none;z-index:5;display:none"; stage.append(this.canvas); }
    setVisible(visible: boolean): void { this.visible = visible; this.canvas.style.display = visible ? "" : "none"; this.paint(); }
    paint(): void {
        if (!this.visible)
            return;
        const view = this.stage.ownerDocument.defaultView!, viewport=(this.stage.getRootNode() as ShadowRoot).host as HTMLElement,stageBox=this.stage.getBoundingClientRect(),viewportBox=viewport.getBoundingClientRect(),ratio = view.devicePixelRatio || 1, height = Math.max(1,viewport.clientHeight), width = this.stage.clientWidth;
        const topOffset = Math.max(0, viewportBox.top - stageBox.top);
        this.canvas.style.top = topOffset + "px";
        const box = new DOMRect(stageBox.left, stageBox.top + topOffset, width, height);
        this.canvas.width = Math.ceil(width * ratio);
        this.canvas.height = Math.ceil(height * ratio);
        this.canvas.style.width = width + "px";
        this.canvas.style.height = height + "px";
        const ctx = this.canvas.getContext("2d");
        if (!ctx)
            return;
        ctx.scale(ratio, ratio);
        ctx.fillStyle = "#63758b";
        ctx.strokeStyle = "#63758b";
        const label = (text: string, rect: DOMRectReadOnly, size = 12): void => { if (rect.bottom < box.top || rect.top > box.top + height)
            return; ctx.font = size + "px sans-serif"; ctx.fillText(text, rect.left - box.left, rect.bottom - box.top - 2); };
        for (const run of this.stage.querySelectorAll<HTMLElement>("[data-word-source-node]")) {
            let rect = run.getBoundingClientRect();
            if (!rect.width && !rect.height) { const range = this.stage.ownerDocument.createRange(); range.selectNodeContents(run); rect = range.getBoundingClientRect(); }
            if(rect.bottom<box.top||rect.top>box.bottom)continue;
            const css = view.getComputedStyle(run), walker = this.stage.ownerDocument.createTreeWalker(run, 4);
            for (let current = walker.nextNode(); current; current = walker.nextNode()) {
                const text = current as Text;
                for (let at = 0; at < text.length; at++)
                    if (/[ \u00a0\t\n]/.test(text.data[at]!)) {
                        const range = this.stage.ownerDocument.createRange();
                        range.setStart(text, at);
                        range.setEnd(text, at + 1);
                        label(text.data[at] === "\t" ? "→" : text.data[at] === "\n" ? "↵" : text.data[at] === "\u00a0" ? "°" : "·", range.getBoundingClientRect(), parseFloat(css.fontSize) || 12);
                    }
            }
            for (const tab of run.querySelectorAll<HTMLElement>("[data-word-tab]"))
                label("→", tab.getBoundingClientRect());
            if (css.getPropertyValue("--word-run-native-vanish").trim() === "1") {
                const r = run.getBoundingClientRect();
                ctx.setLineDash([2, 2]);
                ctx.strokeRect(r.left - box.left, r.top - box.top, r.width, r.height);
                ctx.setLineDash([]);
            }
        }
        for (const paragraph of this.stage.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")) {
            const range = this.stage.ownerDocument.createRange();
            range.selectNodeContents(paragraph); range.collapse(false);
            let r = Array.from(range.getClientRects()).filter(rect => rect.height > 0).pop();
            if (!r) {
                const walker = this.stage.ownerDocument.createTreeWalker(paragraph, 4); let last: Text | undefined;
                for (let current = walker.nextNode(); current; current = walker.nextNode()) if ((current as Text).length) last = current as Text;
                if (last) { range.setStart(last, last.length); range.collapse(true); r = Array.from(range.getClientRects()).filter(rect => rect.height > 0).pop(); }
            }
            if (!r) r = paragraph.querySelector("br")?.getBoundingClientRect();
            if (!r || !r.height) { range.selectNodeContents(paragraph); r = Array.from(range.getClientRects()).find(rect => rect.height > 0) ?? paragraph.getBoundingClientRect(); }
            label("¶", new DOMRect(r.right, r.top, 0, r.height), 12);
        }
    }
    dispose(): void { this.canvas.remove(); }
}
