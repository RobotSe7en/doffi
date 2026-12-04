import { DocumentError } from "@doffi/core";
import type { WordAnnotationView, WordKernelSession } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { wordV3DomBoundary } from "./selection.js";
import type { WordV3Selection } from "./selection.js";

type ThreadAnnotation = WordAnnotationView & { readonly replyTo?: string };
interface ThreadSession extends WordKernelSession {
  addAnnotation(anchor: WordAnnotationView["anchor"], body: string, options?: { readonly replyTo?: string }): Promise<string>;
}
interface Marker { readonly annotation: ThreadAnnotation; readonly button: HTMLButtonElement }
/** Viewport-only highlights and one reusable thread composer. Permanent ItemIds
 * stay in the session; scrolling never reconstructs the thread or its buffer. */
export class WordV3Annotations {
  readonly element: HTMLElement;
  readonly highlights: HTMLCanvasElement;
  private readonly markers: HTMLElement;
  private readonly toolbar: HTMLButtonElement;
  private readonly thread: HTMLElement;
  private readonly messages: HTMLElement;
  private readonly composer: HTMLTextAreaElement;
  private readonly submit: HTMLButtonElement;
  private readonly resolve: HTMLButtonElement;
  private readonly markerEntries: Marker[] = [];
  private selected: string | undefined;
  private creating = false;
  private signature = "";
  private disposed = false;
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, readonly selection: WordV3Selection,
    private readonly run: <T>(work: () => Promise<T>) => Promise<T>, private readonly editable: () => boolean, private readonly error: (error: unknown) => void) {
    const document = canvas.element.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.wordV3Annotations = "";
    this.element.contentEditable = "false"; this.element.style.cssText = "position:absolute;inset:0;pointer-events:none;z-index:7";
    this.highlights = document.createElement("canvas"); this.highlights.dataset.wordV3AnnotationHighlights = ""; this.highlights.setAttribute("aria-hidden", "true");
    this.highlights.style.cssText = "position:absolute;left:0;top:0;pointer-events:none";
    this.markers = document.createElement("div");
    this.toolbar = document.createElement("button"); this.toolbar.type = "button"; this.toolbar.textContent = "新建批注"; this.toolbar.dataset.wordV3NewAnnotation = "";
    this.toolbar.style.cssText = "position:absolute;right:16px;pointer-events:auto";
    this.toolbar.addEventListener("pointerdown", event => event.preventDefault()); this.toolbar.addEventListener("click", () => this.openComposer());
    this.thread = document.createElement("aside"); this.thread.dataset.wordV3AnnotationThread = ""; this.thread.setAttribute("aria-label", "批注线程");
    this.thread.style.cssText = "position:absolute;right:16px;width:260px;max-height:360px;overflow:auto;padding:10px;background:white;border:1px solid #b6bac6;box-shadow:0 3px 12px #0002;pointer-events:auto;font:13px sans-serif";
    this.messages = document.createElement("div"); this.messages.style.cssText = "white-space:pre-wrap;overflow-wrap:break-word";
    this.composer = document.createElement("textarea"); this.composer.dataset.wordV3AnnotationReply = ""; this.composer.setAttribute("aria-label", "批注内容或回复"); this.composer.style.cssText = "box-sizing:border-box;width:100%;min-height:60px";
    this.submit = document.createElement("button"); this.submit.type = "button"; this.submit.textContent = "发送";
    this.submit.addEventListener("click", () => { void this.submitBody().catch(this.error); });
    this.resolve = document.createElement("button"); this.resolve.type = "button"; this.resolve.dataset.wordV3ResolveAnnotation = "";
    this.resolve.addEventListener("click", () => { const annotation = this.current(); if (annotation) void this.run(() => this.session.resolveAnnotation(annotation.annotationId, annotation.status !== "resolved")).catch(this.error); });
    const close = document.createElement("button"); close.type = "button"; close.textContent = "关闭"; close.addEventListener("click", () => this.close());
    this.thread.append(this.messages, this.composer, this.submit, this.resolve, close);
    this.thread.hidden = true; this.element.append(this.highlights, this.markers, this.toolbar, this.thread); canvas.element.shadowRoot!.append(this.element);
  }
  private annotations(): readonly ThreadAnnotation[] { return this.session.getAnnotations() as readonly ThreadAnnotation[]; }
  private current(): ThreadAnnotation | undefined { return this.annotations().find(annotation => annotation.annotationId === this.selected); }
  private root(annotation: ThreadAnnotation, all: readonly ThreadAnnotation[]): string {
    const seen = new Set<string>(); let current = annotation;
    while (current.replyTo && !seen.has(current.annotationId)) { seen.add(current.annotationId); const parent = all.find(a => a.annotationId === current.replyTo); if (!parent) break; current = parent; }
    return current.annotationId;
  }
  async create(body: string): Promise<string> {
    if (!this.editable()) throw new DocumentError("InvalidOperation", "Comments need edit mode.");
    return this.run(async () => {
      const parts = (await this.selection.parts()).filter(part => part.to > part.from);
      if (parts.length !== 1) throw new DocumentError("InvalidOperation", "Select text in one paragraph to create a comment.");
      const part = parts[0]!, anchor = await this.session.createTextAnchor({ chunkId: part.chunkId, nodeId: part.node.nodeId }, part.from, part.to);
      return this.session.addAnnotation(anchor, body);
    });
  }
  async reply(annotationId: string, body: string): Promise<string> {
    if (!this.editable()) throw new DocumentError("InvalidOperation", "Replies need edit mode.");
    return this.run(async () => {
      const annotation = this.annotations().find(value => value.annotationId === annotationId);
      if (!annotation) throw new DocumentError("InvalidOperation", "The comment is unavailable.");
      return (this.session as ThreadSession).addAnnotation(annotation.anchor, body, { replyTo: annotationId });
    });
  }
  openComposer(): void { if (!this.editable() || this.disposed) return; this.selected = undefined; this.creating = true; this.signature = ""; this.composer.value = ""; this.thread.hidden = false; this.renderThread(); this.paint(); this.composer.focus(); }
  async open(annotationId: string): Promise<void> {
    const all = this.annotations(), annotation = all.find(value => value.annotationId === annotationId);
    if (!annotation) throw new DocumentError("InvalidOperation", "The comment is unavailable.");
    this.selected = this.root(annotation, all); this.creating = false; this.signature = ""; this.composer.value = ""; this.thread.hidden = false;
    const range = annotation.range ?? annotation.ranges?.[0], nodeId = range?.nodeId ?? (annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : undefined);
    if (nodeId) await this.canvas.jumpToNode(nodeId, annotation.chunkId);
    this.renderThread(); this.paint();
  }
  close(): void { this.thread.hidden = true; this.selected = undefined; this.creating = false; this.composer.value = ""; }
  private async submitBody(): Promise<void> {
    if (!this.composer.value.trim()) return;
    const body = this.composer.value, id = this.creating ? await this.create(body) : this.selected ? await this.reply(this.selected, body) : undefined;
    if (id) { this.composer.value = ""; this.creating = false; this.selected ??= id; this.signature = ""; this.renderStructure(); }
  }
  private renderThread(): void {
    const all = this.annotations(), selected = this.current(), values = this.selected ? all.filter(annotation => this.root(annotation, all) === this.selected) : [];
    const signature = JSON.stringify([this.creating, values.map(annotation => [annotation.annotationId, annotation.body, annotation.status])]);
    if (signature !== this.signature) {
      this.signature = signature; this.messages.replaceChildren();
      if (this.creating) this.messages.textContent = "在所选文字上新建批注";
      for (const annotation of values) { const message = this.element.ownerDocument.createElement("p"); message.dataset.wordV3AnnotationMessage = annotation.annotationId; message.textContent = (annotation.replyTo ? "回复：" : "") + annotation.body; this.messages.append(message); }
    }
    this.composer.hidden = !this.editable(); this.submit.hidden = !this.editable(); this.resolve.hidden = !this.editable() || !selected;
    this.resolve.textContent = selected?.status === "resolved" ? "重新打开" : "解决";
  }
  renderStructure(): void {
    if (this.disposed) return;
    this.markerEntries.splice(0); this.markers.replaceChildren(); this.toolbar.hidden = !this.editable();
    for (const annotation of this.annotations()) {
      if (annotation.replyTo || annotation.status === "closed") continue;
      const nodeId = annotation.range?.nodeId ?? annotation.ranges?.[0]?.nodeId ?? (annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : undefined);
      if (!nodeId || !this.canvas.stage.querySelector('[data-node-id="' + CSS.escape(nodeId) + '"]')) continue;
      const button = this.element.ownerDocument.createElement("button"); button.type = "button"; button.dataset.wordV3Annotation = annotation.annotationId;
      button.textContent = annotation.status === "resolved" ? "✓" : "批注"; button.setAttribute("aria-label", annotation.body);
      button.style.cssText = "position:absolute;pointer-events:auto;background:#fff3b8;border:1px solid #b79e39;border-radius:3px;font:11px sans-serif";
      button.addEventListener("pointerdown", event => event.preventDefault()); button.addEventListener("click", () => { void this.open(annotation.annotationId).catch(this.error); });
      this.markerEntries.push({ annotation, button }); this.markers.append(button);
    }
    if (!this.thread.hidden) this.renderThread(); this.paint();
  }
  paint(): void {
    if (this.disposed) return;
    const element = this.canvas.element, width = element.clientWidth, height = element.clientHeight, dpr = Math.min(2, element.ownerDocument.defaultView!.devicePixelRatio || 1);
    this.highlights.style.top = element.scrollTop + "px"; this.highlights.style.left = element.scrollLeft + "px";
    this.highlights.style.width = width + "px"; this.highlights.style.height = height + "px";
    const w = Math.min(4096, Math.ceil(width * dpr)), h = Math.min(4096, Math.ceil(height * dpr));
    if (this.highlights.width !== w) this.highlights.width = w; if (this.highlights.height !== h) this.highlights.height = h;
    const context = this.highlights.getContext("2d"); if (!context) return;
    context.setTransform(w / Math.max(1, width), 0, 0, h / Math.max(1, height), 0, 0); context.clearRect(0, 0, width, height);
    const bounds = element.getBoundingClientRect();
    for (const { annotation, button } of this.markerEntries) {
      let first: DOMRect | undefined;
      for (const part of annotation.ranges ?? (annotation.range ? [annotation.range] : [])) {
        const start = wordV3DomBoundary(this.canvas.stage, { chunkId: annotation.chunkId, nodeId: part.nodeId, offset: part.from }), end = wordV3DomBoundary(this.canvas.stage, { chunkId: annotation.chunkId, nodeId: part.nodeId, offset: part.to });
        if (!start || !end) continue;
        const range = element.ownerDocument.createRange(); range.setStart(start.node, start.offset); range.setEnd(end.node, end.offset);
        context.fillStyle = annotation.status === "resolved" ? "rgba(170,180,190,.12)" : "rgba(255,205,30,.24)";
        for (const rect of range.getClientRects()) { if (rect.bottom <= bounds.top || rect.top >= bounds.bottom) continue; first ??= rect; context.fillRect(rect.left - bounds.left, rect.top - bounds.top, rect.width, rect.height); }
      }
      if (!first && annotation.anchor.kind === "node-item") first = this.canvas.stage.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(annotation.anchor.nodeId) + '"]')?.getBoundingClientRect();
      button.hidden = !first || first.bottom <= bounds.top || first.top >= bounds.bottom;
      if (first) { button.style.left = Math.min(width - 42, Math.max(0, first.right - bounds.left + element.scrollLeft + 4)) + "px"; button.style.top = first.top - bounds.top + element.scrollTop + "px"; }
    }
    this.toolbar.style.top = element.scrollTop + 12 + "px"; this.thread.style.top = element.scrollTop + 46 + "px";
  }
  dispose(): void { this.disposed = true; this.markerEntries.splice(0); this.highlights.width = 0; this.highlights.height = 0; this.element.replaceChildren(); this.element.remove(); }
}
