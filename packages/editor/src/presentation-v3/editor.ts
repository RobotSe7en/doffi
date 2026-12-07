import { DocumentError, readPresentationGeometry } from "@doffi/core";
import type { ActorPresence, PresentationAtomicEdit, PresentationGeometry, PresentationKernelSession, PresentationNodeTarget, PresentationTextFormat, SlideChunkView, SuggestionHunk } from "@doffi/core";
import { PresentationV3Stage, PresentationThumbnailStrip } from "@doffi/render";
import type { PresentationV3SceneObject, PresentationV3StageOptions } from "@doffi/render";
import { PresentationV3TextInput } from "./text-input.js";
export interface PresentationV3EditorOptions {
  readonly mode?: "readonly" | "edit";
  readonly stage?: PresentationV3StageOptions;
  readonly thumbnails?: boolean;
  readonly onError?: (error: unknown) => void;
  readonly onSelectionChange?: (nodeIds: readonly string[]) => void;
}
interface Drag { readonly pointerId: number; readonly kind: "move" | "resize" | "rotate" | "marquee"; readonly handle?: string; readonly startX: number; readonly startY: number; readonly original: ReadonlyMap<string, PresentationGeometry>; x: number; y: number; target: HTMLElement }
const handles = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const;
/** Object, native text and collaboration UI over the same single-page stage. */
export class PresentationV3Editor {
  readonly element: HTMLElement;
  readonly stage: PresentationV3Stage;
  readonly thumbnails: PresentationThumbnailStrip | undefined;
  readonly ready: Promise<void>;
  readonly notes: HTMLTextAreaElement;
  private readonly toolbar: HTMLElement;
  private readonly collaboration: HTMLElement;
  private readonly selected = new Set<string>();
  private readonly presences = new Map<string, ActorPresence>();
  private readonly offs: (() => void)[] = [];
  private mode: "readonly" | "edit";
  private drag: Drag | undefined;
  private dragFrame = 0;
  private input: PresentationV3TextInput | undefined;
  private queue: Promise<unknown> = Promise.resolve();
  private disposed = false;
  private presentationMode = false;
  private ownedFullscreen = false;
  private modeRequest = 0;
  private pendingMode: { readonly mode: "readonly" | "edit"; readonly request: number } | undefined;
  private notesComposing = false;
  constructor(container: HTMLElement, readonly session: PresentationKernelSession, readonly options: PresentationV3EditorOptions = {}) {
    const mediaBudget = options.stage?.media?.maxBytes ?? options.stage?.mediaOptions?.maxBytes ?? 120_000_000;
    if (options.thumbnails !== false && mediaBudget + 24_000_000 >= 150_000_000) throw new DocumentError("InvalidOperation", "The combined media and thumbnail budget must stay below 150 MB.");
    const document = container.ownerDocument; this.mode = options.mode ?? "edit"; this.element = document.createElement("div"); this.element.className = "presentation-v3-editor"; this.element.tabIndex = 0; this.element.style.cssText = "display:flex;flex-direction:column;width:100%;height:100%;min-height:420px;font:13px sans-serif;color:#172033;background:#edf0f5;outline:none"; container.append(this.element);
    this.toolbar = document.createElement("div"); this.toolbar.className = "presentation-v3-toolbar"; this.toolbar.setAttribute("role", "toolbar"); this.toolbar.style.cssText = "display:flex;gap:4px;padding:6px;flex-wrap:wrap;background:white;border-bottom:1px solid #ccd2dd"; this.element.append(this.toolbar);
    const body = document.createElement("div"); body.style.cssText = "display:flex;flex:1;min-height:0"; this.element.append(body);
    const strip = document.createElement("div"); strip.style.cssText = "flex:0 0 auto;height:100%;min-height:0"; if (options.thumbnails !== false) body.append(strip);
    const center = document.createElement("div"); center.style.cssText = "display:flex;flex-direction:column;flex:1;min-width:0;min-height:0"; body.append(center);
    const stageHost = document.createElement("div"); stageHost.style.cssText = "position:relative;flex:1;min-height:240px"; center.append(stageHost);
    this.stage = new PresentationV3Stage(stageHost, session, { ...options.stage, onError: error => this.report(error) });
    this.thumbnails = options.thumbnails === false ? undefined : new PresentationThumbnailStrip(strip, session, { width: 160, maxEntries: 64, maxBytes: 24_000_000, onSelect: id => { void this.showSlide(id).catch(error => this.report(error)); }, imageSource: sha => [...this.stage.slide?.querySelectorAll<HTMLImageElement>("img[data-asset-sha256]") ?? []].find(image => image.dataset.assetSha256 === sha && image.complete && image.naturalWidth > 0), onError: error => this.report(error) });
    const notesLabel = document.createElement("label"); notesLabel.textContent = "演讲者备注"; notesLabel.style.cssText = "display:flex;flex-direction:column;padding:4px 8px;background:white"; this.notes = document.createElement("textarea"); this.notes.setAttribute("aria-label", "演讲者备注"); this.notes.style.cssText = "height:58px;resize:vertical;border:1px solid #cbd5e1;font:13px sans-serif"; notesLabel.append(this.notes); center.append(notesLabel);
    this.listen(this.notes, "compositionstart", () => { this.notesComposing = true; });
    this.listen(this.notes, "compositionend", () => { this.notesComposing = false; this.commitNotes(); this.finishPendingMode(); });
    this.listen(this.notes, "change", () => this.commitNotes());
    this.collaboration = document.createElement("aside"); this.collaboration.setAttribute("aria-label", "协作建议与批注"); this.collaboration.style.cssText = "width:190px;flex:0 0 190px;overflow:auto;background:white;border-left:1px solid #ccd2dd;padding:8px"; body.append(this.collaboration);
    this.makeToolbar();
    const style = document.createElement("style"); style.textContent = "@keyframes presentation-v3-pulse{0%,100%{opacity:.45}50%{opacity:1}}.presentation-v3-presence{animation:presentation-v3-pulse 1.4s ease-in-out infinite}"; this.stage.root.append(style);
    this.listen(this.stage.root, "pointerdown", event => this.pointerDown(event as PointerEvent));
    this.listen(this.stage.root, "pointermove", event => this.pointerMove(event as PointerEvent));
    this.listen(this.stage.root, "pointerup", event => this.pointerUp(event as PointerEvent));
    this.listen(this.stage.root, "pointercancel", () => this.cancelDrag());
    this.listen(this.stage.root, "dblclick", event => { if (this.mode === "readonly") return; const target = (event.target as Element).closest<HTMLElement>("[data-presentation-object]"); if (!target || target.dataset.presentationInherited) return; const cell = (event.target as Element).closest<HTMLElement>("[data-presentation-table-cell]"); void this.beginTextEdit(target.dataset.nodeId!, cell?.dataset.nodeId).catch(error => this.report(error)); });
    this.listen(this.element, "keydown", event => this.keydown(event as KeyboardEvent));
    this.listen(document, "fullscreenchange", () => { if (!document.fullscreenElement && this.ownedFullscreen) { this.ownedFullscreen = false; void this.setPresentationMode(false).catch(error => this.report(error)); } });
    this.offs.push(this.stage.onSlide(view => this.onSlide(view)), session.onChange(() => { if (!this.disposed) this.renderCollaboration(); }));
    if (session.options.transport) this.offs.push(session.options.transport.onPresence(presence => this.setPresence(presence)));
    session.getPresence().forEach(p => this.presences.set(p.actorId, p)); this.setMode(this.mode);
    this.ready = Promise.all([this.stage.ready, this.thumbnails?.ready]).then(() => { if (this.stage.scene) this.onSlide(this.stage.scene.view); });
  }
  private listen(target: EventTarget, name: string, listener: EventListener): void { target.addEventListener(name, listener); this.offs.push(() => target.removeEventListener(name, listener)); }
  private report(error: unknown): void { this.options.onError?.(error); }
  private run(work: () => Promise<unknown>): void { this.queue = this.queue.then(() => { if (!this.disposed) return work(); return undefined; }).catch(error => this.report(error)); }
  async idle(): Promise<void> { for (;;) { const pending = this.queue, input = this.input; await pending; await input?.idle(); await this.session.idle(); await this.stage.settled(); if (pending === this.queue && input === this.input) return; } }
  get selectedNodeIds(): readonly string[] { return [...this.selected]; }
  get editingMode(): "readonly" | "edit" { return this.mode; }
  private objects(): readonly PresentationV3SceneObject[] { const result: PresentationV3SceneObject[] = []; const visit = (object: PresentationV3SceneObject): void => { result.push(object); object.children.forEach(visit); }; this.stage.scene?.objects.forEach(visit); return result; }
  private geometry(object: PresentationV3SceneObject): PresentationGeometry { const node = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId)?.nodes.get(object.node.nodeId) : undefined; return node ? readPresentationGeometry(node.attributes) ?? object.geometry : object.geometry; }
  private target(nodeId: string): PresentationNodeTarget { const chunkId = this.stage.activeChunkId; if (!chunkId) throw new DocumentError("InvalidOperation", "No slide is active."); return { chunkId, nodeId }; }
  private commitNotes(): void {
    if (this.notesComposing || this.mode === "readonly" || !this.stage.activeChunkId) return;
    const chunkId = this.stage.activeChunkId, text = this.notes.value;
    this.run(async () => { const view = this.session.getSlide(chunkId), stories = view?.records.stories as unknown as readonly { kind: string; rootNodeId: string; bodyNodeId?: string }[] | undefined, story = stories?.find(s => s.kind === "notes"), current = story ? view?.nodes.get(story.bodyNodeId ?? story.rootNodeId)?.text ?? "" : ""; if (current !== text) await this.session.setNotes(chunkId, text); });
  }
  private finishPendingMode(): void {
    const pending = this.pendingMode;
    if (!pending || this.input?.isComposing || this.notesComposing) return;
    this.pendingMode = undefined;
    this.run(async () => {
      if (pending.request !== this.modeRequest) return;
      await this.finishTextEdit(() => pending.request === this.modeRequest);
      if (pending.request !== this.modeRequest) return;
      this.requestMode(pending.mode, pending.request);
    });
  }
  setMode(mode: "readonly" | "edit"): void { const request = ++this.modeRequest; this.pendingMode = undefined; this.requestMode(mode, request); }
  private requestMode(mode: "readonly" | "edit", request: number): void {
    if (request !== this.modeRequest || this.disposed) return;
    if (mode === "readonly" && (this.input?.isComposing || this.notesComposing)) { this.pendingMode = { mode, request }; return; }
    if (mode === "readonly" && this.input) { this.pendingMode = { mode, request }; this.finishPendingMode(); return; }
    if (mode === "readonly") this.commitNotes();
    this.mode = mode; this.element.dataset.mode = mode; this.notes.readOnly = mode === "readonly";
    for (const control of this.toolbar.querySelectorAll<HTMLButtonElement | HTMLInputElement>("button[data-edit-command],input,select")) control.disabled = mode === "readonly";
    if (mode === "readonly") { this.stage.holdRendering(false); this.cancelDrag(); }
    this.decorate(); this.renderCollaboration();
  }
  async showSlide(indexOrId: number | string): Promise<void> { if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish the active IME composition before switching slides."); await this.finishTextEdit(); if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish the active IME composition before switching slides."); this.cancelDrag(); this.selected.clear(); await this.stage.showSlide(indexOrId); }
  select(nodeIds: readonly string[]): void { const available = new Set((this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId)?.objects : [])?.map(object => object.nodeId) ?? []); this.selected.clear(); nodeIds.forEach(id => { if (available.has(id)) this.selected.add(id); }); this.options.onSelectionChange?.(this.selectedNodeIds); this.decorate(); const id = this.selectedNodeIds[0]; if (id) this.session.sendPresence({ chunkId: this.stage.activeChunkId!, anchor: { kind: "node-item", nodeId: id }, status: "idle" }); }
  private onSlide(view: SlideChunkView): void {
    this.thumbnails?.setActive(view.chunkId); const stories = view.records.stories as unknown as readonly { kind: string; rootNodeId: string; bodyNodeId?: string }[] | undefined, notes = stories?.find(s => s.kind === "notes");
    if (this.element.ownerDocument.activeElement !== this.notes) this.notes.value = notes ? view.nodes.get(notes.bodyNodeId ?? notes.rootNodeId)?.text ?? "" : "";
    for (const id of this.selected) if (!view.nodes.has(id)) this.selected.delete(id); this.decorate(); this.renderCollaboration();
  }
  setPresence(presence: ActorPresence): void { this.presences.set(presence.actorId, presence); this.decorate(); }
  private decorate(): void {
    if (this.disposed || !this.stage.scene) return; const layer = this.stage.interactionLayer; layer.replaceChildren();
    const document = layer.ownerDocument, objects = this.objects();
    const box = (object: PresentationV3SceneObject, color: string, kind: string): HTMLElement => { const node = document.createElement("div"), element = this.stage.objectElement(object.node.nodeId), page = this.stage.slide!;
      const rect = element?.getBoundingClientRect(), origin = page.getBoundingClientRect(), scale = this.stage.scale;
      const geometry = object.geometry, left = rect ? (rect.left - origin.left) / scale : geometry.x * 4 / 3, top = rect ? (rect.top - origin.top) / scale : geometry.y * 4 / 3, width = rect ? rect.width / scale : geometry.width * 4 / 3, height = rect ? rect.height / scale : geometry.height * 4 / 3;
      node.dataset.presentationDecoration = kind; node.dataset.nodeId = object.node.nodeId; node.style.cssText = `position:absolute;left:${left}px;top:${top}px;width:${width}px;height:${height}px;border:1.5px solid ${color};box-sizing:border-box;pointer-events:none`; layer.append(node); return node; };
    for (const id of this.selected) { const object = objects.find(o => o.node.nodeId === id); if (!object) continue; const outline = box(object, "#2563eb", "selection");
      if (this.mode === "edit" && this.selected.size === 1 && !this.input) {
        handles.forEach(handle => { const grip = document.createElement("span"); grip.dataset.presentationHandle = handle; grip.dataset.nodeId = id; grip.style.cssText = `position:absolute;width:8px;height:8px;background:white;border:1px solid #2563eb;pointer-events:auto;cursor:${handle}-resize;left:${handle.includes("w") ? "0" : handle.includes("e") ? "100%" : "50%"};top:${handle.includes("n") ? "0" : handle.includes("s") ? "100%" : "50%"};transform:translate(-50%,-50%)`; outline.append(grip); });
        const rotate = document.createElement("span"); rotate.dataset.presentationHandle = "rotate"; rotate.dataset.nodeId = id; rotate.style.cssText = "position:absolute;left:50%;top:-24px;width:10px;height:10px;background:#2563eb;border-radius:50%;transform:translateX(-50%);pointer-events:auto;cursor:grab"; outline.append(rotate);
      }
    }
    for (const presence of this.presences.values()) if (presence.chunkId === this.stage.activeChunkId && presence.actorId !== this.session.options.actorId) {
      const anchor = presence.anchor, object = anchor?.kind === "node-item" ? objects.find(o => o.node.nodeId === anchor.nodeId) : undefined;
      const outline = object ? box(object, presence.actorKind === "agent" ? "#a855f7" : "#059669", "presence") : document.createElement("div"); outline.classList.add("presentation-v3-presence"); outline.dataset.actorId = presence.actorId; outline.title = presence.displayName ?? presence.actorId;
      if (!object) { outline.style.cssText = "position:absolute;inset:2px;border:2px solid #a855f7;pointer-events:none"; layer.append(outline); }
    }
    for (const hunk of this.stage.scene.view.suggestions.filter(h => h.status === "pending")) {
      const payload = hunk.operation.payload, id = "nodeId" in payload ? payload.nodeId : undefined, object = objects.find(o => o.node.nodeId === id), outline = object ? box(object, "#d97706", "suggestion") : document.createElement("div"); outline.dataset.hunkId = hunk.hunkId; outline.dataset.branchId = hunk.branchId;
      if (!object) { outline.style.cssText = "position:absolute;inset:4px;border:2px dashed #d97706;pointer-events:none"; layer.append(outline); }
    }
  }
  private point(event: PointerEvent): { x: number; y: number } { const rect = this.stage.slide!.getBoundingClientRect(), scale = this.stage.scale; return { x: (event.clientX - rect.left) / scale * .75, y: (event.clientY - rect.top) / scale * .75 }; }
  private pointerDown(event: PointerEvent): void {
    if (this.disposed || this.mode !== "edit" || event.button !== 0 || !this.stage.slide || this.input || (event.target as Element).closest("video,audio,button,[contenteditable=true]")) return;
    const element = event.target as HTMLElement, handle = element.closest<HTMLElement>("[data-presentation-handle]"), object = element.closest<HTMLElement>("[data-presentation-object]"); if (object?.dataset.presentationInherited) return;
    if (handle?.dataset.nodeId) { if (!this.selected.has(handle.dataset.nodeId)) this.select([handle.dataset.nodeId]); }
    else if (object?.dataset.nodeId) { if (event.shiftKey) { const ids = new Set(this.selected); if (ids.has(object.dataset.nodeId)) ids.delete(object.dataset.nodeId); else ids.add(object.dataset.nodeId); this.select([...ids]); } else if (!this.selected.has(object.dataset.nodeId)) this.select([object.dataset.nodeId]); }
    else this.select([]);
    const at = this.point(event), original = new Map(this.objects().filter(o => this.selected.has(o.node.nodeId)).map(o => [o.node.nodeId, o.geometry]));
    const target = handle ?? object ?? this.stage.slide;
    this.drag = { pointerId: event.pointerId, kind: handle ? handle.dataset.presentationHandle === "rotate" ? "rotate" : "resize" : object ? "move" : "marquee", ...(handle ? { handle: handle.dataset.presentationHandle! } : {}), startX: at.x, startY: at.y, x: at.x, y: at.y, original, target };
    this.stage.holdRendering(true); target.setPointerCapture(event.pointerId); event.preventDefault(); this.element.focus();
  }
  private pointerMove(event: PointerEvent): void { const drag = this.drag; if (!drag || drag.pointerId !== event.pointerId) return; const at = this.point(event); drag.x = at.x; drag.y = at.y; if (!this.dragFrame) this.dragFrame = this.element.ownerDocument.defaultView!.requestAnimationFrame(() => { this.dragFrame = 0; this.paintDrag(); }); }
  private changedGeometry(drag: Drag, g: PresentationGeometry): PresentationGeometry {
    const dx = drag.x - drag.startX, dy = drag.y - drag.startY;
    if (drag.kind === "move") return { ...g, x: g.x + dx, y: g.y + dy };
    if (drag.kind === "rotate") { const cx = g.x + g.width / 2, cy = g.y + g.height / 2, start = Math.atan2(drag.startY - cy, drag.startX - cx), end = Math.atan2(drag.y - cy, drag.x - cx); return { ...g, rotation: g.rotation + (end - start) * 180 / Math.PI }; }
    const handle = drag.handle ?? "se", left = handle.includes("w") ? Math.min(g.x + dx, g.x + g.width - 1) : g.x, top = handle.includes("n") ? Math.min(g.y + dy, g.y + g.height - 1) : g.y;
    return { ...g, x: left, y: top, width: Math.max(1, handle.includes("e") ? g.width + dx : handle.includes("w") ? g.width + g.x - left : g.width), height: Math.max(1, handle.includes("s") ? g.height + dy : handle.includes("n") ? g.height + g.y - top : g.height) };
  }
  private paintDrag(): void {
    const drag = this.drag; if (!drag) return;
    if (drag.kind === "marquee") { const layer = this.stage.interactionLayer; layer.querySelector('[data-presentation-decoration="marquee"]')?.remove(); const box = layer.ownerDocument.createElement("div"); box.dataset.presentationDecoration = "marquee"; box.style.cssText = `position:absolute;left:${Math.min(drag.startX, drag.x) * 4 / 3}px;top:${Math.min(drag.startY, drag.y) * 4 / 3}px;width:${Math.abs(drag.x - drag.startX) * 4 / 3}px;height:${Math.abs(drag.y - drag.startY) * 4 / 3}px;background:#2563eb22;border:1px solid #2563eb`; layer.append(box); return; }
    for (const [id, original] of drag.original) { const element = this.stage.objectElement(id); if (!element) continue; const g = this.changedGeometry(drag, original); element.style.left = g.x + "pt"; element.style.top = g.y + "pt"; element.style.width = g.width + "pt"; element.style.height = g.height + "pt"; element.style.transform = `rotate(${g.rotation}deg) scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1})`; }
  }
  private pointerUp(event: PointerEvent): void {
    const drag = this.drag; if (!drag || drag.pointerId !== event.pointerId) return; const at = this.point(event); drag.x = at.x; drag.y = at.y; this.drag = undefined; if (drag.target.hasPointerCapture(event.pointerId)) drag.target.releasePointerCapture(event.pointerId);
    if (this.dragFrame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.dragFrame); this.dragFrame = 0;
    if (drag.kind === "marquee") { this.select(this.objects().filter(o => !o.inherited && o.geometry.x >= Math.min(drag.startX, drag.x) && o.geometry.y >= Math.min(drag.startY, drag.y) && o.geometry.x + o.geometry.width <= Math.max(drag.startX, drag.x) && o.geometry.y + o.geometry.height <= Math.max(drag.startY, drag.y)).map(o => o.node.nodeId)); this.stage.holdRendering(false); return; }
    if (Math.abs(drag.x - drag.startX) + Math.abs(drag.y - drag.startY) < .1) { this.stage.holdRendering(false); return; }
    const commands: PresentationAtomicEdit[] = [...drag.original].map(([id, original]) => { const g = this.changedGeometry(drag, original); return { kind: "setObjectProperties", target: this.target(id), properties: { x: g.x, y: g.y, width: g.width, height: g.height, rotation: g.rotation } }; });
    this.run(async () => { try { await this.session.applyAtomicEdits(commands); } finally { this.stage.holdRendering(false); } });
  }
  private cancelDrag(): void { const drag = this.drag; this.drag = undefined; if (drag?.target.hasPointerCapture(drag.pointerId)) drag.target.releasePointerCapture(drag.pointerId); if (this.dragFrame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.dragFrame); this.dragFrame = 0; if (drag && !this.disposed) { this.stage.holdRendering(false); void this.stage.refresh().catch(error => this.report(error)); } }
  async beginTextEdit(nodeId: string, cellNodeId?: string): Promise<void> {
    if (this.mode === "readonly") return; await this.finishTextEdit(); this.select([nodeId]); const object = this.stage.objectElement(nodeId); const element = cellNodeId ? [...object?.querySelectorAll<HTMLElement>("[data-presentation-table-cell]") ?? []].find(c => c.dataset.nodeId === cellNodeId) : object?.querySelector<HTMLElement>("[data-presentation-text-object]");
    if (!element) throw new DocumentError("InvalidOperation", "This object has no editable text surface."); this.stage.holdRendering(true);
    this.input = new PresentationV3TextInput(element, this.session, this.target(cellNodeId ?? nodeId), { onCommit: () => this.thumbnails?.invalidate(this.stage.activeChunkId!), onError: error => this.report(error), onClose: () => { this.input = undefined; this.stage.holdRendering(false); }, onCompositionEnd: () => this.finishPendingMode() }); this.decorate();
  }
  async finishTextEdit(shouldClose: () => boolean = () => true): Promise<void> { if (this.input?.isComposing || !shouldClose()) return; const input = this.input; if (!input) return; await input.finish(shouldClose); if (!input.isClosed || !shouldClose()) return; if (this.input === input) { this.input = undefined; this.stage.holdRendering(false); } }
  async formatSelection(format: PresentationTextFormat): Promise<void> { if (this.input) { await this.input.format(format); return; } const edits: PresentationAtomicEdit[] = []; for (const id of this.selected) { const node = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId)?.nodes.get(id) : undefined; if (node?.text) edits.push({ kind: "formatText", target: this.target(id), from: 0, to: node.text.length, format }); } if (edits.length) await this.session.applyAtomicEdits(edits); }
  async moveSelection(dx: number, dy: number): Promise<void> { await this.session.applyAtomicEdits(this.objects().filter(o => this.selected.has(o.node.nodeId)).map(object => ({ kind: "setObjectProperties", target: this.target(object.node.nodeId), properties: { x: this.geometry(object).x + dx, y: this.geometry(object).y + dy } }))); }
  async alignSelection(axis: "left" | "center" | "right" | "top" | "middle" | "bottom"): Promise<void> { const objects = this.objects().filter(o => this.selected.has(o.node.nodeId)); if (!objects.length) return; const horizontal = ["left", "center", "right"].includes(axis), from = Math.min(...objects.map(o => horizontal ? this.geometry(o).x : this.geometry(o).y)), to = Math.max(...objects.map(o => horizontal ? this.geometry(o).x + this.geometry(o).width : this.geometry(o).y + this.geometry(o).height)); await this.session.applyAtomicEdits(objects.map(object => { const g = this.geometry(object), size = horizontal ? g.width : g.height, value = axis === "left" || axis === "top" ? from : axis === "right" || axis === "bottom" ? to - size : (from + to - size) / 2; return { kind: "setObjectProperties", target: this.target(object.node.nodeId), properties: { x: horizontal ? value : g.x, y: horizontal ? g.y : value } }; })); }
  async groupSelection(): Promise<void> { const id = await this.session.groupObjects(this.stage.activeChunkId!, this.selectedNodeIds); this.select([id]); }
  async ungroupSelection(): Promise<void> {
    const view = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId) : undefined, groups = new Set(this.selectedNodeIds.filter(id => view?.objects.find(object => object.nodeId === id)?.kind === "group"));
    const outer = [...groups].filter(id => { let parent = view?.nodes.get(id)?.parentId; while (parent) { if (groups.has(parent)) return false; parent = view?.nodes.get(parent)?.parentId; } return true; });
    await this.session.applyAtomicEdits(outer.map(id => ({ kind: "ungroupObject", target: this.target(id) }))); this.select([]);
  }
  async reorderSelection(front: boolean): Promise<void> { const objects = this.objects(), selected = objects.filter(object => this.selected.has(object.node.nodeId)); await this.session.applyAtomicEdits(selected.map(object => { const beforeNodeId = front ? undefined : objects.find(candidate => !candidate.inherited && !this.selected.has(candidate.node.nodeId) && candidate.node.parentId === object.node.parentId)?.node.nodeId; return { kind: "reorderObject", target: this.target(object.node.nodeId), ...(beforeNodeId === undefined ? {} : { beforeNodeId }) }; })); }
  async deleteSelection(): Promise<void> { await this.session.applyAtomicEdits(this.selectedNodeIds.map(id => ({ kind: "deleteObject", target: this.target(id) }))); this.select([]); }
  async addSlide(): Promise<string> { const id = await this.session.addSlide(); await this.showSlide(id); return id; }
  async duplicateSlide(): Promise<string> { const id = await this.session.duplicateSlide(this.stage.activeChunkId!); await this.showSlide(id); return id; }
  async deleteSlide(): Promise<void> { const id = this.stage.activeChunkId!; await this.session.deleteSlide(id); await this.showSlide(0); }
  async reorderSlide(beforeChunkId?: string): Promise<void> { await this.session.reorderSlide(this.stage.activeChunkId!, beforeChunkId); }
  async acceptBranch(branchId: `sug:${string}`): Promise<void> { await this.session.acceptBranch(branchId); }
  async rejectBranch(branchId: `sug:${string}`): Promise<void> { await this.session.rejectBranch(branchId); }
  async acceptHunk(hunk: SuggestionHunk): Promise<void> { await this.session.acceptHunk(hunk.branchId, hunk.hunkId); }
  async rejectHunk(hunk: SuggestionHunk): Promise<void> { await this.session.rejectHunk(hunk.branchId, hunk.hunkId); }
  async revertAgentRun(runId: string): Promise<void> { await this.session.revertAgentRun(runId); }
  async setPresentationMode(enabled: boolean, fullscreen = false): Promise<void> { this.presentationMode = enabled; this.toolbar.style.display = enabled ? "none" : "flex"; this.collaboration.style.display = enabled ? "none" : "block"; if (this.thumbnails) this.thumbnails.element.style.display = enabled ? "none" : "block"; this.notes.parentElement!.style.display = enabled ? "none" : "flex"; if (fullscreen && enabled && this.element.requestFullscreen) { this.ownedFullscreen = true; try { await this.element.requestFullscreen(); } catch (error) { this.ownedFullscreen = false; throw error; } } else if (!enabled && this.element.ownerDocument.fullscreenElement === this.element) { this.ownedFullscreen = false; await this.element.ownerDocument.exitFullscreen(); } if (enabled) this.element.focus({ preventScroll: true }); this.stage.resize(); }
  private keydown(event: KeyboardEvent): void {
    const target = event.composedPath()[0] as HTMLElement; if (target.tagName === "TEXTAREA" || target.tagName === "INPUT" || target.isContentEditable) return;
    const ctrl = event.ctrlKey || event.metaKey, key = event.key.toLowerCase();
    if (key === "escape") { if (this.presentationMode) void this.setPresentationMode(false); this.select([]); return; }
    if (key === "f5") { event.preventDefault(); void this.setPresentationMode(true, true).catch(error => this.report(error)); return; }
    const slides = this.session.getSlides(), at = slides.findIndex(s => s.chunkId === this.stage.activeChunkId);
    if (["pageup", "pagedown", "home", "end"].includes(key) || this.presentationMode && ["arrowleft", "arrowright", " "].includes(key)) { event.preventDefault(); const next = key === "home" ? 0 : key === "end" ? slides.length - 1 : at + (["pageup", "arrowleft"].includes(key) ? -1 : 1); if (next >= 0 && next < slides.length) this.run(() => this.showSlide(next)); return; }
    if (this.mode === "readonly") return;
    if (ctrl && key === "a") { event.preventDefault(); this.select(this.stage.scene?.objects.filter(o => !o.inherited).map(o => o.node.nodeId) ?? []); }
    else if (ctrl && key === "z") { event.preventDefault(); this.run(() => event.shiftKey ? this.session.redo() : this.session.undo()); }
    else if (ctrl && key === "y") { event.preventDefault(); this.run(() => this.session.redo()); }
    else if (ctrl && key === "g") { event.preventDefault(); this.run(() => event.shiftKey ? this.ungroupSelection() : this.groupSelection()); }
    else if (ctrl && key === "d") { event.preventDefault(); this.run(() => this.duplicateSlide()); }
    else if (["delete", "backspace"].includes(key)) { event.preventDefault(); this.run(() => this.deleteSelection()); }
    else if (["arrowleft", "arrowright", "arrowup", "arrowdown"].includes(key)) { event.preventDefault(); const step = event.shiftKey ? 10 : 1; this.run(() => this.moveSelection(key === "arrowleft" ? -step : key === "arrowright" ? step : 0, key === "arrowup" ? -step : key === "arrowdown" ? step : 0)); }
    else if (key === "enter" && this.selected.size === 1) { event.preventDefault(); this.run(() => this.beginTextEdit(this.selectedNodeIds[0]!)); }
  }
  private makeToolbar(): void {
    const add = (label: string, command: string, work: () => Promise<unknown>, edit = true): void => { const button = this.element.ownerDocument.createElement("button"); button.type = "button"; button.textContent = label; button.dataset.command = command; if (edit) button.dataset.editCommand = "true"; button.addEventListener("pointerdown", event => { if (this.input) event.preventDefault(); }); button.addEventListener("click", () => this.run(work)); this.toolbar.append(button); };
    add("撤销", "undo", () => this.session.undo()); add("重做", "redo", () => this.session.redo()); add("新建页", "add-slide", () => this.addSlide()); add("复制页", "duplicate-slide", () => this.duplicateSlide()); add("删除页", "delete-slide", () => this.deleteSlide());
    add("前移页", "slide-up", async () => { const slides = this.session.getSlides(), at = slides.findIndex(s => s.chunkId === this.stage.activeChunkId); if (at > 0) await this.reorderSlide(slides[at - 1]!.chunkId); }); add("后移页", "slide-down", async () => { const slides = this.session.getSlides(), at = slides.findIndex(s => s.chunkId === this.stage.activeChunkId); if (at + 1 < slides.length) await this.reorderSlide(slides[at + 2]?.chunkId); });
    add("组合", "group", () => this.groupSelection()); add("解组", "ungroup", () => this.ungroupSelection()); add("置顶", "front", () => this.reorderSelection(true)); add("置底", "back", () => this.reorderSelection(false));
    add("左对齐", "align-left", () => this.alignSelection("left")); add("居中对齐", "align-center", () => this.alignSelection("center")); add("顶端对齐", "align-top", () => this.alignSelection("top"));
    add("加粗", "bold", () => this.formatSelection({ bold: true })); add("斜体", "italic", () => this.formatSelection({ italic: true })); add("下划线", "underline", () => this.formatSelection({ underline: true }));
    const size = this.element.ownerDocument.createElement("input"); size.type = "number"; size.min = "1"; size.max = "400"; size.value = "18"; size.style.width = "52px"; size.setAttribute("aria-label", "字号"); size.addEventListener("change", () => this.run(() => this.formatSelection({ fontSize: Number(size.value) }))); this.toolbar.append(size);
    const color = this.element.ownerDocument.createElement("input"); color.type = "color"; color.setAttribute("aria-label", "文字颜色"); color.style.width = "30px"; color.addEventListener("change", () => this.run(() => this.formatSelection({ color: color.value }))); this.toolbar.append(color);
    add("文本框", "insert-text", async () => { const id = await this.session.insertTextBox(this.stage.activeChunkId!, "文本", { x: 60, y: 60, width: 240, height: 80 }); this.select([id]); });
    add("表格", "insert-table", async () => { const id = await this.session.insertTable(this.stage.activeChunkId!, 2, 2, { x: 60, y: 80, width: 240, height: 120 }); this.select([id]); });
    add("放映", "present", () => this.setPresentationMode(true, true), false);
    add("查看/编辑", "mode", async () => this.setMode(this.mode === "edit" ? "readonly" : "edit"), false);
  }
  private renderCollaboration(): void {
    const view = this.stage.scene?.view; if (!view || this.disposed) return; const document = this.element.ownerDocument; this.collaboration.replaceChildren(); const heading = document.createElement("strong"); heading.textContent = "协作与批注"; this.collaboration.append(heading);
    const button = (parent: HTMLElement, label: string, command: string, work: () => Promise<unknown>): void => { const element = document.createElement("button"); element.type = "button"; element.textContent = label; element.dataset.command = command; element.disabled = this.mode === "readonly"; element.addEventListener("click", () => this.run(work)); parent.append(element); };
    const branches = new Map<string, SuggestionHunk[]>(); for (const hunk of view.suggestions.filter(h => h.status === "pending")) { const list = branches.get(hunk.branchId) ?? []; list.push(hunk); branches.set(hunk.branchId, list); }
    for (const [branch, hunks] of branches) { const group = document.createElement("section"); group.dataset.branchId = branch; group.style.cssText = "padding:6px 0;border-bottom:1px solid #ddd"; const name = document.createElement("div"); name.textContent = "建议 " + branch.slice(4); group.append(name); button(group, "全部接受", "accept-branch", () => this.acceptBranch(branch as `sug:${string}`)); button(group, "全部拒绝", "reject-branch", () => this.rejectBranch(branch as `sug:${string}`));
      for (const hunk of hunks) { const item = document.createElement("div"); item.dataset.hunkId = hunk.hunkId; const description = document.createElement("span"); description.textContent = hunk.operation.payload.kind; item.append(description); button(item, "接受", "accept-hunk", () => this.acceptHunk(hunk)); button(item, "拒绝", "reject-hunk", () => this.rejectHunk(hunk)); group.append(item); } this.collaboration.append(group); }
    const runs = this.session.getStyles().presentation.collaboration?.agentRunChunks ?? {}; for (const [run, ids] of Object.entries(runs)) if (ids.includes(view.chunkId)) { const item = document.createElement("div"); item.textContent = "Agent " + run; button(item, "撤回本次直写", "revert-agent-run", () => this.revertAgentRun(run)); this.collaboration.append(item); }
    for (const annotation of view.annotations) { const item = document.createElement("div"); item.dataset.annotationId = annotation.annotationId; item.style.cssText = "white-space:pre-wrap;padding:6px 0;border-top:1px solid #ddd"; item.textContent = annotation.body + " · " + annotation.status; button(item, "解决", "resolve-comment", () => this.session.updateAnnotation(view.chunkId, annotation.annotationId, { status: "resolved" })); this.collaboration.append(item); }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.input?.dispose(); this.input = undefined; this.cancelDrag(); for (const off of this.offs.splice(0)) off(); this.thumbnails?.dispose(); this.stage.dispose(); this.presences.clear(); this.selected.clear(); this.element.replaceChildren(); this.element.remove(); }
}
export function mountPresentationV3Editor(container: HTMLElement, session: PresentationKernelSession, options?: PresentationV3EditorOptions): PresentationV3Editor { return new PresentationV3Editor(container, session, options); }
