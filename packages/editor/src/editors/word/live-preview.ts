import { wordMarkCssEntries } from "@doffi/core";
import type { WordFormat } from "@doffi/core";
import type { WordEditorController } from "./editor.js";
/** Only inline declarations change; child-list observers and Kernel never see a draft. */
export class WordV3LivePreview {
    private readonly originals = new Map<HTMLElement, string | null>();
    private readonly controller: AbortController;
    constructor(private readonly editor: WordEditorController) { const view = editor.canvas.element.ownerDocument.defaultView!; this.controller = new view.AbortController(); const signal = this.controller.signal; editor.canvas.element.addEventListener("scroll", () => this.clear(), { signal, passive: true }); view.addEventListener("blur", () => this.clear(), { signal }); editor.canvas.stage.addEventListener("compositionstart", () => this.clear(), { signal }); editor.canvas.stage.addEventListener("keydown", e => { if (e.key === "Escape")
        this.clear(); }, { signal }); editor.canvas.stage.addEventListener("focusout", () => this.clear(), { signal }); }
    private set(element: HTMLElement, properties: Readonly<Record<string, string>>): void { if (!this.originals.has(element))
        this.originals.set(element, element.getAttribute("style")); for (const [key, value] of Object.entries(properties))
        element.style.setProperty(key, value); }
    format(format: WordFormat | null): void { this.clear(); if (!format)
        return; const range = this.editor.selection.ordered(); if (!range)
        return; const [from, to] = range; const css = Object.fromEntries(wordMarkCssEntries(format as Readonly<Record<string, import("@doffi/core").KernelValue>>)); if (format.eastAsia || format.ascii)
        css["font-family"] = String(format.eastAsia ?? format.ascii); for (const span of this.editor.canvas.stage.querySelectorAll<HTMLElement>("[data-word-source-node]")) {
        const chunkId = span.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
        if (!chunkId)
            continue;
        const start = { chunkId, nodeId: span.dataset.wordSourceNode!, offset: Number(span.dataset.wordFrom) }, end = { ...start, offset: Number(span.dataset.wordTo) };
        if (this.editor.selection.compare(from, to) < 0 ? this.editor.selection.compare(end, from) > 0 && this.editor.selection.compare(start, to) < 0 : this.editor.selection.compare(end, from) >= 0 && this.editor.selection.compare(start, to) <= 0)
            { this.set(span, css); for (const run of span.querySelectorAll<HTMLElement>(".sdk-word-text-run")) this.set(run, css); }
    } }
    paragraph(properties: Readonly<Record<string, string>> | null): void { this.clear(); if (!properties)
        return; const range = this.editor.selection.ordered(); if (!range)
        return; for (const node of this.editor.canvas.stage.querySelectorAll<HTMLElement>("p[data-node-id],h1[data-node-id],h2[data-node-id],h3[data-node-id],h4[data-node-id],h5[data-node-id],h6[data-node-id]")) {
        const chunkId = node.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId;
        if (!chunkId)
            continue;
        const point = { chunkId, nodeId: node.dataset.nodeId!, offset: 0 }, view = this.editor.session.getChunk(chunkId)?.nodes.get(point.nodeId);
        if (view && this.editor.selection.compare({ ...point, offset: view.text?.length ?? 0 }, range[0]) >= 0 && this.editor.selection.compare(point, range[1]) <= 0)
            { this.set(node, properties); const runProperties = Object.fromEntries(Object.entries(properties).filter(([key]) => /^(?:font-|color$|text-decoration|letter-spacing|word-spacing|--word-font-)/.test(key))); for (const run of node.querySelectorAll<HTMLElement>("[data-word-source-node],.sdk-word-text-run")) this.set(run, runProperties); }
    } }
    clear(): void { for (const [element, style] of this.originals)
        if (style === null)
            element.removeAttribute("style");
        else
            element.setAttribute("style", style); this.originals.clear(); }
    dispose(): void { this.clear(); this.controller.abort(); }
}
