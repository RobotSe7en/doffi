import { presentationClipboardRuns, createOpaqueId, DocumentError, DrawingPresetSchema, readPresentationGeometry, slideMarksStyle } from "@doffi/core";
import type { ActorPresence, PresentationAtomicEdit, PresentationGeometry, PresentationKernelSession, PresentationNodeTarget, PresentationTextFormat, PresentationMetadata, PresentationObject, PresentationParagraphProperties, PresentationTextBoxProperties, SlideAnnotation, SlideNodeView, SlideChunkView, SuggestionHunk } from "@doffi/core";
import { PresentationV3Stage, PresentationThumbnailStrip } from "@doffi/render";
import type { PresentationV3SceneObject, PresentationV3StageOptions } from "@doffi/render";
import { PresentationV3TextInput } from "./text-input.js";
import { croppedPicture, pictureCrop, pictureMimeType } from "./picture.js";
import { cellEdits, copyCells, gridCursor, resizeTable, selectedCells, tableBoundary } from "./table-gestures.js";
import type { TableBoundary } from "./table-gestures.js";
import { PresentationV3ObjectClipboard } from "./clipboard.js";
import { presentationV3ReadTextFormat, presentationV3TableCells, presentationV3MergeTextFormats, presentationV3FormatFromScene } from "./state.js";
import type { PresentationV3ChromeOptions, PresentationV3EditorState, PresentationV3ObjectStylePatch, PresentationV3ObjectSummary, PresentationV3TableCellRef, PresentationV3TextFormatState } from "./state.js";
export interface PresentationV3EditorOptions {
  readonly mode?: "readonly" | "edit";
  readonly stage?: PresentationV3StageOptions;
  readonly thumbnails?: boolean;
  readonly chrome?: PresentationV3ChromeOptions;
  readonly onRequest?: (request: "print") => void;
  readonly onError?: (error: unknown) => void;
  readonly onSelectionChange?: (nodeIds: readonly string[]) => void;
}
interface Drag { readonly crop?: ReturnType<typeof pictureCrop>; readonly table?: { view: SlideChunkView; cell: PresentationV3TableCellRef; edge: TableBoundary | undefined }; proportional: boolean; readonly pointerId: number; readonly kind: "move" | "resize" | "rotate" | "marquee"; readonly handle?: string; readonly startX: number; readonly startY: number; readonly original: ReadonlyMap<string, PresentationGeometry>; readonly parents: ReadonlyMap<string, readonly [number, number, number, number, number, number]>; x: number; y: number; target: HTMLElement }
const handles = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const;
/** Read inert inline custom properties without allocating an offscreen CSSOM node. */
function officeInlineProperties(style: string): Readonly<Record<string, string>> {
  const result: Record<string, string> = {}, important = new Set<string>();
  let start = 0, depth = 0, quote = "", comment = false;
  const declaration = (end: number): void => {
    const source = style.slice(start, end).replace(/\/\*[\s\S]*?\*\//g, ""), colon = source.indexOf(":");
    if (colon < 0) return;
    const key = source.slice(0, colon).trim(); if (!/^--office-[\w-]+$/.test(key)) return;
    const raw = source.slice(colon + 1).trim(), priority = /!\s*important\s*$/i.test(raw);
    if (!raw || important.has(key) && !priority) return;
    result[key] = priority ? raw.replace(/!\s*important\s*$/i, "").trim() : raw;
    if (priority) important.add(key);
  };
  for (let i = 0; i <= style.length; i++) {
    const char = style[i];
    if (comment) { if (char === "*" && style[i + 1] === "/") { comment = false; i++; } continue; }
    if (quote) { if (char === "\\") i++; else if (char === quote) quote = ""; continue; }
    if (char === "/" && style[i + 1] === "*") { comment = true; i++; }
    else if (char === "\\") i++;
    else if (char === '"' || char === "'") quote = char;
    else if (char === "(" || char === "[") depth++;
    else if (char === ")" || char === "]") depth = Math.max(0, depth - 1);
    else if ((char === ";" && depth === 0) || i === style.length) { declaration(i); start = i + 1; }
  }
  return result;
}
/** Object, native text and collaboration UI over the same single-page stage. */
export class PresentationEditorController {
  readonly element: HTMLElement;
  readonly stage: PresentationV3Stage;
  readonly thumbnails: PresentationThumbnailStrip | undefined;
  readonly ready: Promise<void>;
  readonly notes: HTMLTextAreaElement | undefined;
  private readonly toolbar: HTMLElement | undefined;
  private readonly collaboration: HTMLElement | undefined;
  private readonly chrome: Required<PresentationV3ChromeOptions>;
  private readonly listeners = new Set<(state: PresentationV3EditorState) => void>();
  private readonly clipboard:PresentationV3ObjectClipboard;
  private cropTarget: string | undefined;
  private tableEnd: string | undefined;
  private activeTableCell: PresentationV3TableCellRef | null = null;
  private readonly selected = new Set<string>();
  private readonly presences = new Map<string, ActorPresence>();
  private readonly offs: (() => void)[] = [];
  private mode: "readonly" | "edit";
  private drag: Drag | undefined;
  private dragFrame = 0;
  private input: PresentationV3TextInput | undefined;
  private fontAuditSource: { readonly chunkId: string; readonly styles: ReturnType<PresentationKernelSession["getStyles"]>; readonly formatRevision: number } | undefined;
  private readonly previewStyles = new Map<HTMLElement, string | null>();
  private queue: Promise<unknown> = Promise.resolve();
  private disposed = false;
  private presentationMode = false;
  private showControls: {
    element: HTMLElement; status: HTMLElement; previous: HTMLButtonElement; next: HTMLButtonElement;
  } | undefined;
  private ownedFullscreen = false;
  private modeRequest = 0;
  private pendingMode: { readonly mode: "readonly" | "edit"; readonly request: number } | undefined;
  private notesComposing = false;
  private showStartId: string | undefined;
  private returnSlideIndex: number | undefined;
  private returnTrigger: HTMLElement | null = null;
  constructor(container: HTMLElement, readonly session: PresentationKernelSession, readonly options: PresentationV3EditorOptions = {}) {
    const mediaBudget = options.stage?.media?.maxBytes ?? options.stage?.mediaOptions?.maxBytes ?? 120_000_000;
    if (options.thumbnails !== false && mediaBudget + 24_000_000 >= 150_000_000) throw new DocumentError("InvalidOperation", "The combined media and thumbnail budget must stay below 150 MB.");
    this.chrome = { toolbar: options.chrome?.toolbar !== false, notes: options.chrome?.notes !== false, collaboration: options.chrome?.collaboration !== false };
    const document = container.ownerDocument; this.mode = options.mode ?? "edit"; this.element = document.createElement("div"); this.element.className = "presentation-v3-editor"; this.element.tabIndex = 0; this.element.style.cssText = "display:flex;flex-direction:column;width:100%;height:100%;min-height:420px;font:13px sans-serif;color:#172033;background:#edf0f5;outline:none"; container.append(this.element);
    if (this.chrome.toolbar) { this.toolbar = document.createElement("div"); this.toolbar.className = "presentation-v3-toolbar"; this.toolbar.setAttribute("role", "toolbar"); this.toolbar.style.cssText = "display:flex;gap:4px;padding:6px;flex-wrap:wrap;background:white;border-bottom:1px solid #ccd2dd"; this.element.append(this.toolbar); }
    const body = document.createElement("div"); body.style.cssText = "display:flex;flex:1;min-height:0"; this.element.append(body);
    const strip = document.createElement("div"); strip.style.cssText = "flex:0 0 auto;height:100%;min-height:0"; if (options.thumbnails !== false) body.append(strip);
    const center = document.createElement("div"); center.style.cssText = "display:flex;flex-direction:column;flex:1;min-width:0;min-height:0"; body.append(center);
    const stageHost = document.createElement("div"); stageHost.style.cssText = "position:relative;flex:1;min-height:240px"; center.append(stageHost);
    this.stage = new PresentationV3Stage(stageHost, session, { ...options.stage, onError: error => this.report(error) });
    const unpin = session.protectReadChunks?.(() => {
      const ids = new Set<string>();
      if (this.input) ids.add(this.input.target.chunkId);
      if ((this.drag || this.notesComposing) && this.stage.activeChunkId) ids.add(this.stage.activeChunkId);
      return ids;
    });
    if (unpin) this.offs.push(unpin);
    this.thumbnails = options.thumbnails === false ? undefined : new PresentationThumbnailStrip(strip, session, { width: 160, maxEntries: 64, maxBytes: 24_000_000, onSelect: id => { void this.showSlide(id).catch(error => this.report(error)); }, imageSource: sha => [...this.stage.slide?.querySelectorAll<HTMLImageElement>("img[data-asset-sha256]") ?? []].find(image => image.dataset.assetSha256 === sha && image.complete && image.naturalWidth > 0), onError: error => this.report(error) });
    if (this.chrome.notes) {
      const notesLabel = document.createElement("label"); notesLabel.textContent = "演讲者备注"; notesLabel.style.cssText = "display:flex;flex-direction:column;padding:4px 8px;background:white";
      const notes = document.createElement("textarea"); this.notes = notes; notes.setAttribute("aria-label", "演讲者备注"); notes.style.cssText = "height:58px;resize:vertical;border:1px solid #cbd5e1;font:13px sans-serif"; notesLabel.append(notes); center.append(notesLabel);
      this.listen(notes, "compositionstart", () => { this.notesComposing = true; this.emit(); });
      this.listen(notes, "compositionend", () => { this.notesComposing = false; this.commitNotes(); this.finishPendingMode(); this.emit(); });
      this.listen(notes, "change", () => this.commitNotes());
    }
    if (this.chrome.collaboration) { this.collaboration = document.createElement("aside"); this.collaboration.setAttribute("aria-label", "协作建议与批注"); this.collaboration.style.cssText = "width:190px;flex:0 0 190px;overflow:auto;background:white;border-left:1px solid #ccd2dd;padding:8px"; body.append(this.collaboration); }
    this.clipboard = new PresentationV3ObjectClipboard(document.defaultView!);
    this.offs.push(this.clipboard.subscribe(()=>this.emit()));
    this.makeToolbar();
    const style = document.createElement("style"); style.textContent = "@keyframes presentation-v3-pulse{0%,100%{opacity:.45}50%{opacity:1}}.presentation-v3-presence{animation:presentation-v3-pulse 1.4s ease-in-out infinite}"; this.stage.root.append(style);
    this.listen(this.stage.root, "pointerdown", event => this.pointerDown(event as PointerEvent));
    this.listen(this.stage.root, "click", event => {
      if (!this.presentationMode || !this.stage.advancesOnClick || event.defaultPrevented ||
          (event.target as Element).closest("a,button,input,video,audio,[contenteditable=true]")) return;
      const click = event as MouseEvent;
      if (click.button === 0 && !click.metaKey && !click.ctrlKey && !click.altKey)
        this.navigateSlides(click.shiftKey ? "pageup" : "pagedown");
    });
    this.listen(this.stage.root, "click", event => { const cell = (event.target as Element).closest<HTMLElement>("[data-presentation-table-cell]"); const object = cell?.closest<HTMLElement>("[data-presentation-object]"); if (!(event as MouseEvent).shiftKey && cell?.dataset.nodeId && object?.dataset.nodeId && this.selected.has(object.dataset.nodeId)) { this.trackTableCell(object.dataset.nodeId, cell.dataset.nodeId); this.emit(); } });
    this.listen(this.stage.root, "pointermove", event => this.pointerMove(event as PointerEvent));
    this.listen(this.stage.root, "pointerup", event => this.pointerUp(event as PointerEvent));
    this.listen(this.stage.root, "pointercancel", () => this.cancelDrag());
    this.listen(this.stage.root, "dblclick", event => {
      if (this.mode === "readonly" || this.presentationMode) return;
      const target = (event.target as Element).closest<HTMLElement>("[data-presentation-object]");
      if (!target || target.dataset.presentationInherited || this.input) return;
      const cell = (event.target as Element).closest<HTMLElement>("[data-presentation-table-cell]");
      if (cell || target.querySelector(":scope > [data-presentation-text-object]"))
        void this.beginTextEdit(target.dataset.nodeId!, cell?.dataset.nodeId).catch(error => this.report(error));
    });
    for (const name of ["copy","cut","paste"]) this.listen(this.element, name, raw => {
      const event = raw as ClipboardEvent;
      if (this.input || this.notesComposing || this.presentationMode || event.defaultPrevented || !event.clipboardData ||
          (event.target as HTMLElement).closest("textarea,input,[contenteditable=true]")) return;
      if (this.activeTableCell && this.selected.size === 1 && this.mode === "edit") {
        const view = this.session.getSlide(this.activeChunk())!;
        const cells = selectedCells(view, this.activeTableCell, this.tableEnd);
        if (name === "paste" && !this.clipboard.match(event.clipboardData)) {
          const text = event.clipboardData.getData("text/plain");
          if (text && (cells.length > 1 || /[\r\n\t]/.test(text))) {
            event.preventDefault();
            this.replaceCells(view, cells, text);
            return;
          }
        } else if (cells.length > 1 && name !== "paste") {
          event.preventDefault();
          event.clipboardData.setData("text/plain", copyCells(view, cells));
          if (name === "cut") this.replaceCells(view, cells, "");
          return;
        }
      }
      if (name === "copy" || name === "cut" && this.mode === "edit") this.copyObjects(name === "cut",event);
      else if (name === "paste" && this.mode === "edit") {
        if (this.clipboard.match(event.clipboardData)) {
          event.preventDefault(); this.run(()=>this.pasteObjects());
        } else {
          const runs=presentationClipboardRuns(event.clipboardData.getData("text/html"));
          const text=event.clipboardData.getData("text/plain");
          if(!runs.length && text && text.length<=1_000_000)runs.push({text,format:{}});
          if(!runs.length)return;
          event.preventDefault();
          this.run(async()=>{
            this.assertEditable();
            const nodeId=await this.session.insertRichTextBox(this.activeChunk(),runs,{x:60,y:60,width:360,height:120});
            this.select([nodeId]);
          });
        }
      }
    });
    this.listen(this.element, "keydown", event => this.keydown(event as KeyboardEvent));
    this.listen(document, "fullscreenchange", () => { if (!document.fullscreenElement && this.ownedFullscreen) { this.ownedFullscreen = false; if (!this.presentationMode) return; void this.setPresentationMode(false).catch(error => this.report(error)); } });
    const cancelPreview = (): void => this.previewTextFormat(null), previewKey = (event: KeyboardEvent): void => { if (event.key === "Escape") cancelPreview(); };
    for (const target of [this.element, this.stage.root]) { target.addEventListener("compositionstart", cancelPreview); target.addEventListener("focusout", cancelPreview); target.addEventListener("scroll", cancelPreview, true); target.addEventListener("keydown", previewKey as EventListener); this.offs.push(() => { target.removeEventListener("compositionstart", cancelPreview); target.removeEventListener("focusout", cancelPreview); target.removeEventListener("scroll", cancelPreview, true); target.removeEventListener("keydown", previewKey as EventListener); }); }
    this.offs.push(this.stage.onSlide(view => this.onSlide(view)), session.onChange(() => { if (!this.disposed) { this.previewTextFormat(null); this.renderCollaboration(); this.refreshTableCell(); void session.idle().then(() => this.emit()).catch(error => this.report(error)); } }));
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
  subscribe(listener: (state: PresentationV3EditorState) => void): () => void {
    this.listeners.add(listener); listener(this.getState()); return () => this.listeners.delete(listener);
  }
  private emit(): void {
    if (this.disposed) return;
    if (this.presentationMode) this.syncShowControls();
    if (!this.listeners.size) return;
    const state = this.getState();
    for (const listener of this.listeners) { try { listener(state); } catch (error) { this.report(error); } }
  }
  private notesText(view: SlideChunkView | undefined): string {
    const stories = view?.records.stories as unknown as readonly { kind: string; rootNodeId: string; bodyNodeId?: string }[] | undefined;
    const story = stories?.find(item => item.kind === "notes");
    return story ? view?.nodes.get(story.bodyNodeId ?? story.rootNodeId)?.text ?? "" : "";
  }
  getState(): PresentationV3EditorState {
    const slides = this.session.getSlides(), chunkId = this.stage.activeChunkId, view = chunkId ? this.session.getSlide(chunkId) : undefined;
    const objects = this.objects(), selectedObjects: PresentationV3ObjectSummary[] = [];
    for (const id of this.selected) {
      const node = view?.nodes.get(id), object = view?.objects.find(object => object.nodeId === id), scene = objects.find(object => object.node.nodeId === id);
      if (!node || !object) continue;
      const geometry = readPresentationGeometry(node.attributes) ?? scene?.geometry; if (!geometry) continue;
      const source = scene ? this.stage.scene?.resolver.get(scene.source) : undefined;
      const inline = officeInlineProperties(node.attributes.style ?? "");
      const css = (key: string): string => (inline[key] ?? "").trim() || source?.[key] || "";
      const width = css("--office-line-width"), strokeWidth = parseFloat(width) * (/pt$/i.test(width) ? 4 / 3 : 1);
      selectedObjects.push({ nodeId: id, type: object.kind, ...(object.name ? { name: object.name } : {}), ...geometry,
        fillColor: css("--office-fill-kind") === "none" ? null : css("--office-fill-color") || null,
        fillOpacity: css("--office-fill-alpha") ? Number(css("--office-fill-alpha")) : 1,
        strokeColor: css("--office-line-kind") === "none" ? null : css("--office-line-color") || null,
        strokeWidth: Number.isFinite(strokeWidth) ? strokeWidth : 0,
      });
    }
    const selected = this.input?.selection();
    const formats = view ? this.textNodes().map(node => presentationV3ReadTextFormat(view, node.nodeId, 0, node.text?.length ?? 0, source => this.sourceTextFormat(source))) : [];
    const selectionTextFormat = formats.length ? presentationV3MergeTextFormats(formats) : null;
    return { mode: this.mode, presenting: this.presentationMode, canUndo: this.session.canUndo, canRedo: this.session.canRedo, canPaste: !!this.clipboard.read(),
      activeSlideIndex: slides.findIndex(slide => slide.chunkId === chunkId), slideCount: slides.length,
      slides: slides.map((slide, index) => {
        const loaded = this.session.getSlide(slide.chunkId), titleObject = loaded?.objects.find(object => object.placeholder?.type === "title" || object.placeholder?.type === "ctrTitle") ?? loaded?.objects.find(object => object.kind === "text");
        const title = titleObject ? loaded?.nodes.get(titleObject.nodeId)?.text?.trim().slice(0, 120) : undefined;
        return { chunkId: slide.chunkId, title: title || slide.slide.name || `幻灯片 ${index + 1}`, commentCount: loaded?.annotations.length ?? slide.commentCount ?? null };
      }),
      selectedObjects, activeTableCell: this.activeTableCell ? { ...this.activeTableCell } : null,
      textEditing: this.input && selected ? { nodeId: this.input.target.nodeId, ...selected, composing: this.input.isComposing, ...this.input.getFormatState() } : null,
      notesComposing: this.notesComposing, selectionTextFormat, notes: this.notesText(view), comments: view ? [...view.annotations] : [], zoom: this.stage.scale,
    };
  }
  setExternalNotesComposing(composing: boolean): void { this.notesComposing = composing; if (!composing) this.finishPendingMode(); this.emit(); }
  private assertEditable(): void {
    if (this.disposed || this.mode === "readonly" || this.presentationMode) throw new DocumentError("InvalidOperation", "This presentation is not editable.");
    if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish the active IME composition first.");
  }
  private activeChunk(): string { return this.target("").chunkId; }
  private sourceTextFormat(node: SlideNodeView): PresentationV3TextFormatState { return this.input ? this.input.sourceFormat(node) : presentationV3FormatFromScene(this.stage.scene, node); }
  private textNodes(): SlideNodeView[] {
    const view = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId) : undefined;
    if (!view) return [];
    if (this.input) { const node = view.nodes.get(this.input.target.nodeId); return node ? [node] : []; }
    if (this.activeTableCell && this.selected.size === 1 && this.selected.has(this.activeTableCell.tableNodeId))
      return selectedCells(view, this.activeTableCell, this.tableEnd).flatMap(c => view.nodes.get(c.cellNodeId) ?? []);
    return this.selectedNodeIds.flatMap(id => { const node = view.nodes.get(id), object = view.objects.find(object => object.nodeId === id); return node && object && ["text", "geometry", "table"].includes(object.kind) ? [node] : []; });
  }
  async toggleFormat(field: "bold" | "italic" | "underline" | "strike"): Promise<void> {
    this.assertEditable();
    if (this.input) { await this.input.toggleFormat(field); this.emit(); return; }
    const view = this.session.getSlide(this.activeChunk())!, all = this.textNodes(), nonEmpty = all.filter(node => !!node.text?.length), nodes = nonEmpty.length ? nonEmpty : all;
    const active = nodes.length > 0 && nodes.every(node => presentationV3ReadTextFormat(view, node.nodeId, 0, node.text?.length ?? 0, source => this.sourceTextFormat(source))[field]);
    await this.formatSelection({ [field]: !active }); this.emit();
  }
  async setSelectionStyle(patch: PresentationV3ObjectStylePatch): Promise<void> {
    this.assertEditable();
    if (!patch || typeof patch !== "object" || Array.isArray(patch) || Object.keys(patch).some(key => !["fillColor", "fillOpacity", "strokeColor", "strokeWidth"].includes(key))) throw new DocumentError("InvalidOperation", "Unknown object style property.");
    await this.finishTextEdit();
    await this.session.applyAtomicEdits(this.selectedNodeIds.map(nodeId => ({ kind: "setObjectProperties", target: this.target(nodeId), properties: { ...patch } })));
  }
  async setSelectionGeometry(patch: Partial<PresentationGeometry>): Promise<void> {
    this.assertEditable(); await this.finishTextEdit();
    await this.session.applyAtomicEdits(this.selectedNodeIds.map(nodeId => ({ kind: "setObjectProperties", target: this.target(nodeId), properties: { ...patch } })));
  }
  async insertTextBox(text = "文本"): Promise<string> {
    this.assertEditable(); await this.finishTextEdit();
    const id = await this.session.insertTextBox(this.activeChunk(), text, { x: 60, y: 60, width: 240, height: 80 }); this.select([id]); return id;
  }
  async insertShape(preset: Extract<PresentationObject, { kind: "geometry" }>["preset"]): Promise<string> {
    this.assertEditable(); const parsed = DrawingPresetSchema.safeParse(preset);
    if (!parsed.success) throw new DocumentError("InvalidOperation", "Unknown shape preset.");
    await this.finishTextEdit();
    const id = await this.session.insertObject(this.activeChunk(), { object: { kind: "geometry", nodeId: "shape-" + createOpaqueId(), preset: parsed.data }, geometry: { x: 80, y: 90, width: 180, height: preset === "line" ? 2 : 100 } }); this.select([id]); return id;
  }
  async insertConnector(routing: "straight" | "elbow" = "straight"): Promise<string> {
    this.assertEditable(); await this.finishTextEdit();
    const id = await this.session.insertObject(this.activeChunk(), {
      object: { kind: "connector", nodeId: "connector-" + createOpaqueId(), routing },
      geometry: { x: 80, y: 100, width: 180, height: 60 },
      attributes: { style: "--office-line-kind:solid;--office-line-color:var(--office-theme-accent1);--office-line-width:1.5pt" },
    });
    this.select([id]); return id;
  }
  async insertTable(rows = 2, columns = 2): Promise<string> {
    this.assertEditable(); await this.finishTextEdit();
    const id = await this.session.insertTable(this.activeChunk(), rows, columns, { x: 60, y: 80, width: 300, height: 160 }); this.select([id]);
    const first = presentationV3TableCells(this.session.getSlide(this.activeChunk())!, id)[0]; this.activeTableCell = first ?? null; this.emit(); return id;
  }
  async insertChart(kind: "column" | "line" | "pie", data: Omit<PresentationMetadata["dataSets"][number], "dataSetId"> = { categories: ["甲", "乙", "丙"], series: [{ seriesId: "series-1", name: "数值", values: [10, 20, 30] }] }): Promise<string> {
    this.assertEditable(); if (!["column", "line", "pie"].includes(kind)) throw new DocumentError("InvalidOperation", "Unknown chart kind.");
    await this.finishTextEdit(); const chunkId = this.activeChunk();
    const chartId = await this.session.insertChart(chunkId, kind, data, { x: 100, y: 100, width: 360, height: 240 });
    const charts = this.session.getSlide(chunkId)?.records.charts as unknown as PresentationMetadata["charts"] | undefined;
    const nodeId = charts?.find(chart => chart.chartId === chartId)?.nodeId;
    if (!nodeId) throw new DocumentError("InvalidOperation", "The inserted chart object is missing.");
    this.select([nodeId]); return nodeId;
  }
  async insertImageFile(file: File): Promise<string> {
    this.assertEditable(); const mimeType = pictureMimeType(file);
    await this.finishTextEdit();
    const id = await this.session.insertImage(this.activeChunk(), new Uint8Array(await file.arrayBuffer()), mimeType, { x: 90, y: 90, width: 240, height: 160 }); this.select([id]); return id;
  }
  get cropping(): boolean { return !!this.cropTarget; }
  toggleCrop(): void {
    this.assertEditable();
    const id = this.selectedNodeIds[0];
    if (this.selected.size !== 1 || !id || this.stage.objectElement(id)?.dataset.presentationObject !== "image")
      throw new DocumentError("InvalidOperation", "请选择图片。");
    this.cropTarget = this.cropTarget === id ? undefined : id;
    this.element.focus({ preventScroll: true }); this.decorate(); this.emit();
  }
  async replaceImageFile(file: File, target: PresentationNodeTarget): Promise<void> {
    this.assertEditable();
    const mimeType = pictureMimeType(file), bytes = new Uint8Array(await file.arrayBuffer());
    this.assertEditable();
    if (this.activeChunk() !== target.chunkId || this.selected.size !== 1 || !this.selected.has(target.nodeId))
      throw new DocumentError("RevisionConflict", "选择的图片已更改。");
    await this.session.replaceImage(target, bytes, mimeType);
  }
  private copyObjects(cut: boolean, event?: ClipboardEvent): void {
    const sourceChunkId = this.activeChunk(), view = this.session.getSlide(sourceChunkId)!;
    const ids = this.selectedNodeIds.filter(id => view.nodes.get(id)?.parentId === view.descriptor.rootNodeId);
    if (!ids.length) return;
    const token = createOpaqueId(), snapshot = this.session.captureObjects(sourceChunkId, ids);
    this.clipboard.copy(sourceChunkId, ids, cut, snapshot, token);
    const plain = ids.map(id => view.nodes.get(id)?.text || view.objects.find(o=>o.nodeId===id)?.name || "幻灯片对象").join("\n");
    const span = this.element.ownerDocument.createElement("span");
    span.dataset.doffiPresentation = token; span.textContent = plain;
    if (event?.clipboardData) {
      event.preventDefault();
      event.clipboardData.setData("text/plain", plain);
      event.clipboardData.setData("text/html", span.outerHTML);
      event.clipboardData.setData("application/x-doffi-presentation",token);
    } else {
      // Clipboard privileges are optional on LAN/embedded hosts. The captured
      // Kernel view remains available even if an OS write is denied.
      const browser = this.element.ownerDocument.defaultView;
      if (browser?.navigator.clipboard?.write && browser.ClipboardItem)
        void browser.navigator.clipboard.write([new browser.ClipboardItem({
          "text/plain": new Blob([plain], {type:"text/plain"}),
          "text/html": new Blob([span.outerHTML], {type:"text/html"}),
        })]).catch(()=>{});
    }
    this.emit();
  }
  async copySelectedObjects(): Promise<void> {
    await this.finishTextEdit(); this.copyObjects(false);
  }
  async cutSelectedObjects(): Promise<void> {
    this.assertEditable(); await this.finishTextEdit(); this.copyObjects(true);
  }
  async pasteObjects(): Promise<readonly string[]> {
    this.assertEditable(); const snapshot = this.clipboard.read(); if (!snapshot) return []; await this.finishTextEdit();
    const chunkId = this.activeChunk(), distance = snapshot.cut ? 0 : (snapshot.pasteCount + 1) * 20;
    const ids = await this.session.cloneObjects(snapshot.sourceChunkId, snapshot.nodeIds, chunkId, { x: distance, y: distance }, { removeSources: snapshot.cut, ...(snapshot.capture ? {snapshot:snapshot.capture} : {}) });
    this.clipboard.pasted(chunkId, ids, snapshot); this.select(ids); return ids;
  }
  async duplicateSelectedObjects(): Promise<readonly string[]> {
    this.assertEditable(); await this.finishTextEdit();
    if (!this.selected.size) return [];
    const ids = await this.session.cloneObjects(this.activeChunk(), this.selectedNodeIds, this.activeChunk(), { x: 20, y: 20 }); this.select(ids); return ids;
  }
  private async orderSelected(direction: "front" | "back" | "forward" | "backward"): Promise<void> {
    this.assertEditable(); await this.finishTextEdit(); const view = this.session.getSlide(this.activeChunk())!;
    const parents = new Set(this.selectedNodeIds.map(id => view.nodes.get(id)?.parentId)), commands: PresentationAtomicEdit[] = [];
    for (const parentId of parents) {
      const desired = view.projection.nodes.filter(node => node.parentId === parentId && !node.deleted && view.nodes.get(node.nodeId)?.properties.object).map(node => node.nodeId);
      if (direction === "front" || direction === "back") {
        const selected = desired.filter(id => this.selected.has(id)), others = desired.filter(id => !this.selected.has(id));
        desired.splice(0, desired.length, ...(direction === "front" ? [...others, ...selected] : [...selected, ...others]));
      } else if (direction === "forward") {
        for (let index = desired.length - 2; index >= 0; index--) if (this.selected.has(desired[index]!) && !this.selected.has(desired[index + 1]!)) [desired[index], desired[index + 1]] = [desired[index + 1]!, desired[index]!];
      } else {
        for (let index = 1; index < desired.length; index++) if (this.selected.has(desired[index]!) && !this.selected.has(desired[index - 1]!)) [desired[index], desired[index - 1]] = [desired[index - 1]!, desired[index]!];
      }
      for (let index = desired.length - 1; index >= 0; index--) if (this.selected.has(desired[index]!)) {
        const beforeNodeId = desired[index + 1]; commands.push({ kind: "reorderObject", target: this.target(desired[index]!), ...(beforeNodeId ? { beforeNodeId } : {}) });
      }
    }
    await this.session.applyAtomicEdits(commands);
  }
  bringToFront(): Promise<void> { return this.orderSelected("front"); }
  sendToBack(): Promise<void> { return this.orderSelected("back"); }
  bringForward(): Promise<void> { return this.orderSelected("forward"); }
  sendBackward(): Promise<void> { return this.orderSelected("backward"); }
  alignSelected(axis: "left" | "center" | "right" | "top" | "middle" | "bottom"): Promise<void> { this.assertEditable(); return this.alignSelection(axis); }
  nudgeSelected(dx: number, dy: number): Promise<void> {
    this.assertEditable(); if (!Number.isFinite(dx) || !Number.isFinite(dy)) return Promise.reject(new DocumentError("InvalidOperation", "Nudge offsets must be finite.")); return this.moveSelection(dx, dy);
  }
  async distributeSelected(axis: "horizontal" | "vertical"): Promise<void> {
    this.assertEditable(); if (axis !== "horizontal" && axis !== "vertical") throw new DocumentError("InvalidOperation", "Unknown distribution axis."); await this.finishTextEdit();
    const objects = this.objects().filter(object => this.selected.has(object.node.nodeId)); if (objects.length < 3) return;
    if (new Set(objects.map(object => object.node.parentId)).size > 1) throw new DocumentError("InvalidOperation", "Distributing objects requires one coordinate space.");
    const horizontal = axis === "horizontal";
    objects.sort((one, two) => horizontal ? this.geometry(one).x - this.geometry(two).x : this.geometry(one).y - this.geometry(two).y);
    const first = this.geometry(objects[0]!), last = this.geometry(objects[objects.length - 1]!), from = horizontal ? first.x : first.y, to = horizontal ? last.x + last.width : last.y + last.height;
    const total = objects.reduce((sum, object) => sum + (horizontal ? this.geometry(object).width : this.geometry(object).height), 0), gap = (to - from - total) / (objects.length - 1);
    let at = from; const commands: PresentationAtomicEdit[] = objects.map(object => { const g = this.geometry(object), properties = horizontal ? { x: at } : { y: at }; at += (horizontal ? g.width : g.height) + gap; return { kind: "setObjectProperties", target: this.target(object.node.nodeId), properties }; });
    await this.session.applyAtomicEdits(commands);
  }
  private replaceCells(view: SlideChunkView, cells: readonly PresentationV3TableCellRef[], text: string): void {
    this.run(async () => {
      this.assertEditable();
      const edits = cellEdits(view, cells, text);
      if (edits.length) await this.session.applyAtomicEdits(edits, { expectedProjections: [view.projection] });
    });
  }
  private trackTableCell(tableNodeId: string, cellNodeId: string): void {
    const view = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId) : undefined;
    this.activeTableCell = view ? presentationV3TableCells(view, tableNodeId).find(cell => cell.cellNodeId === cellNodeId) ?? null : null;
  }
  private refreshTableCell(): void { if (this.activeTableCell) this.trackTableCell(this.activeTableCell.tableNodeId, this.activeTableCell.cellNodeId); }
  private tableTarget(): PresentationNodeTarget {
    const id = this.activeTableCell?.tableNodeId ?? this.selectedNodeIds.find(id => this.session.getSlide(this.activeChunk())?.objects.find(object => object.nodeId === id)?.kind === "table");
    if (!id) throw new DocumentError("InvalidOperation", "Select a table cell first."); return this.target(id);
  }
  async insertTableRow(position: "before" | "after" = "after"): Promise<void> { this.assertEditable(); await this.finishTextEdit(); const cell = this.activeTableCell; await this.session.insertTableRow(this.tableTarget(), cell ? cell.row + (position === "after" ? cell.rowSpan : 0) : 0); }
  async deleteTableRow(): Promise<void> { this.assertEditable(); await this.finishTextEdit(); await this.session.deleteTableRow(this.tableTarget(), this.activeTableCell?.row ?? 0); }
  async insertTableColumn(position: "before" | "after" = "after"): Promise<void> { this.assertEditable(); await this.finishTextEdit(); const cell = this.activeTableCell; await this.session.insertTableColumn(this.tableTarget(), cell ? cell.column + (position === "after" ? cell.colSpan : 0) : 0); }
  async deleteTableColumn(): Promise<void> { this.assertEditable(); await this.finishTextEdit(); await this.session.deleteTableColumn(this.tableTarget(), this.activeTableCell?.column ?? 0); }
  async mergeTableCells(fromRow: number, fromColumn: number, toRow: number, toColumn: number): Promise<void> { this.assertEditable(); await this.finishTextEdit(); await this.session.mergeTableCells(this.tableTarget(), fromRow, fromColumn, toRow, toColumn); this.refreshTableCell(); this.emit(); }
  async splitTableCell(tableTarget: PresentationNodeTarget = this.tableTarget(), row: number = this.activeTableCell?.row ?? 0, column: number = this.activeTableCell?.column ?? 0): Promise<void> { this.assertEditable(); await this.finishTextEdit(); await this.session.splitTableCell(tableTarget, row, column); this.refreshTableCell(); this.emit(); }
  async setNotes(text: string): Promise<void> { this.assertEditable(); await this.session.setNotes(this.activeChunk(), text); }
  private commitNotes(): void {
    if (!this.notes || this.notesComposing || this.mode === "readonly" || !this.stage.activeChunkId) return;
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
    this.mode = mode; this.element.dataset.mode = mode; if (this.notes) this.notes.readOnly = mode === "readonly";
    for (const control of this.toolbar?.querySelectorAll<HTMLButtonElement | HTMLInputElement>("button[data-edit-command],input,select") ?? []) control.disabled = mode === "readonly";
    if (mode === "readonly") { this.cropTarget = undefined; this.stage.holdRendering(false); this.cancelDrag(); }
    this.updateChromeVisibility(); this.decorate(); this.renderCollaboration(); this.emit();
  }
  async showSlide(indexOrId: number | string): Promise<void> { if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish the active IME composition before switching slides."); await this.finishTextEdit(); if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish the active IME composition before switching slides."); this.cancelDrag(); this.cropTarget = undefined; this.selected.clear(); this.activeTableCell = null; this.tableEnd = undefined; this.cancelAdvance(); await this.stage.showSlide(indexOrId); }
  select(nodeIds: readonly string[]): void { this.previewTextFormat(null); this.cropTarget = undefined; this.tableEnd = undefined; const available = new Set((this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId)?.objects : [])?.map(object => object.nodeId) ?? []); this.selected.clear(); nodeIds.forEach(id => { if (available.has(id)) this.selected.add(id); }); if (!this.activeTableCell || !this.selected.has(this.activeTableCell.tableNodeId)) this.activeTableCell = null; this.options.onSelectionChange?.(this.selectedNodeIds); this.decorate(); this.emit(); const id = this.selectedNodeIds[0]; if (id) this.session.sendPresence({ chunkId: this.stage.activeChunkId!, anchor: { kind: "node-item", nodeId: id }, status: "idle" }); }
  private pendingAdvance?: AbortController | undefined;
  private cancelAdvance(): void {
    this.pendingAdvance?.abort();
    this.pendingAdvance = undefined;
  }
  private scheduleAdvance(): void {
    this.cancelAdvance();
    if (!this.presentationMode || this.disposed) return;
    const delay = this.stage.transition.advanceAfterMs, id = this.stage.activeChunkId;
    if (delay === undefined || !id) return;
    const controller = this.pendingAdvance = new AbortController();
    const win = this.element.ownerDocument.defaultView!;
    let timer: number | undefined;
    controller.signal.addEventListener("abort", () => win.clearTimeout(timer), { once: true });
    const start = (remaining: number): void => {
      if (controller.signal.aborted) return;
      const interval = Math.min(remaining, 2147483647);
      timer = win.setTimeout(() => {
        if (controller.signal.aborted || id !== this.stage.activeChunkId || !this.presentationMode) return;
        if (remaining > interval) return start(remaining - interval);
        const slides = this.playableSlides(), at = slides.findIndex(slide => slide.chunkId === id);
        if (at < 0) return;
        if (at + 1 < slides.length) this.navigateSlides("pagedown");
        else this.run(() => this.setPresentationMode(false));
      }, interval);
    };
    // The dwell time starts once the incoming slide is fully visible.
    const animation = this.stage.transitionFinished;
    if (animation) void animation.then(() => start(delay), () => {});
    else start(delay);
  }
  private onSlide(view: SlideChunkView): void {
    this.scheduleAdvance();
    this.highlightComment(view);
    if (this.stage.scene?.view === view) this.fontAuditSource = {chunkId:view.chunkId,styles:this.session.getStyles(),formatRevision:this.session.loadedChunk(view.chunkId).formatRevision};
    else this.auditSourceFonts(view);
    this.thumbnails?.setActive(view.chunkId); const stories = view.records.stories as unknown as readonly { kind: string; rootNodeId: string; bodyNodeId?: string }[] | undefined, notes = stories?.find(s => s.kind === "notes");
    if (this.notes && this.element.ownerDocument.activeElement !== this.notes) this.notes.value = notes ? view.nodes.get(notes.bodyNodeId ?? notes.rootNodeId)?.text ?? "" : "";
    if (this.cropTarget && !view.nodes.has(this.cropTarget)) this.cropTarget = undefined;
    for (const id of this.selected) if (!view.nodes.has(id)) this.selected.delete(id); this.refreshTableCell(); this.decorate(); this.renderCollaboration(); this.emit();
  }
  private auditSourceFonts(view: SlideChunkView, force = false): void {
    const styles = this.session.getStyles(), formatRevision = this.session.loadedChunk(view.chunkId).formatRevision;
    const prior = this.fontAuditSource, changed = !prior || prior.chunkId !== view.chunkId || prior.styles !== styles || prior.formatRevision !== formatRevision;
    this.fontAuditSource = { chunkId: view.chunkId, styles, formatRevision };
    // Text offsets and character contents may move during native typing without
    // changing any font/style declaration. Explicit formatting still forces an
    // audit, while a different slide, stylesheet or declaration is never skipped.
    if (force || !this.input || changed) this.stage.auditFonts(false);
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
        // Keep a draggable center and distinct corner targets even for dots
        // and narrow rules. Overlapping handles otherwise grab the wrong axis.
        const compactX = parseFloat(outline.style.width) < 22;
        const compactY = parseFloat(outline.style.height) < 22;
        handles.forEach(handle => {
          if (compactX && (handle === "n" || handle === "s") || compactY && (handle === "e" || handle === "w")) return;
          const grip = document.createElement("span");
          grip.dataset.presentationHandle = handle;
          grip.dataset.nodeId = id;
          grip.style.cssText = `position:absolute;width:8px;height:8px;background:white;border:1px solid #2563eb;pointer-events:auto;cursor:${handle}-resize;left:${handle.includes("w") ? "0" : handle.includes("e") ? "100%" : "50%"};top:${handle.includes("n") ? "0" : handle.includes("s") ? "100%" : "50%"};transform:translate(-50%,-50%)`;
          if (compactX && /[we]/.test(handle)) grip.style.left = handle.includes("w") ? "-6px" : "calc(100% + 6px)";
          if (compactY && /[ns]/.test(handle)) grip.style.top = handle.includes("n") ? "-6px" : "calc(100% + 6px)";
          if (id === this.cropTarget) {
            grip.dataset.presentationCrop = handle;
            grip.style.background = "#151515";
            grip.style.borderColor = "white";
            grip.style.width = /[ns]/.test(handle) ? "14px" : "5px";
            grip.style.height = /[ew]/.test(handle) ? "14px" : "5px";
          }
          outline.append(grip);
        });
        if (id === this.cropTarget) continue;
        const rotate = document.createElement("span"); rotate.dataset.presentationHandle = "rotate"; rotate.dataset.nodeId = id; rotate.style.cssText = "position:absolute;left:50%;top:-24px;width:10px;height:10px;background:#2563eb;border-radius:50%;transform:translateX(-50%);pointer-events:auto;cursor:grab"; outline.append(rotate);
      }
    }
    if (this.tableEnd && this.activeTableCell && !this.input && this.mode === "edit") {
      const table = this.stage.objectElement(this.activeTableCell.tableNodeId);
      const cells = selectedCells(this.stage.scene.view, this.activeTableCell, this.tableEnd);
      const selected = new Set(cells.map(c => c.cellNodeId)), origin = this.stage.slide!.getBoundingClientRect();
      const scale = this.stage.scale;
      for (const cell of table?.querySelectorAll<HTMLElement>("[data-presentation-table-cell]") ?? []) {
        if (!selected.has(cell.dataset.nodeId!)) continue;
        const rect = cell.getBoundingClientRect(), highlight = document.createElement("div");
        highlight.dataset.presentationDecoration = "table-cell";
        highlight.dataset.nodeId = cell.dataset.nodeId;
        Object.assign(highlight.style, { position: "absolute", pointerEvents: "none", backgroundColor: "rgba(72,137,221,.28)",
          left: (rect.left - origin.left) / scale + "px", top: (rect.top - origin.top) / scale + "px",
          width: rect.width / scale + "px", height: rect.height / scale + "px" });
        layer.append(highlight);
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
  private hitObject(element: HTMLElement): HTMLElement | null {
    const hit = element.closest<HTMLElement>("[data-presentation-object]");
    if (!hit) return null;
    // Select a group as a unit before drilling into the selected group.
    // A group is also open when another one of its members is selected.
    const path = [hit];
    for (let group = hit.parentElement?.closest<HTMLElement>('[data-presentation-object="group"]'); group;
      group = group.parentElement?.closest<HTMLElement>('[data-presentation-object="group"]')) path.unshift(group);
    for (const group of path.slice(0, -1)) {
      if (!this.selectedNodeIds.some(id => group.contains(this.stage.objectElement(id) ?? null))) return group;
    }
    return hit;
  }
  private pointerDown(event: PointerEvent): void {
    if (this.disposed || this.mode !== "edit" || this.presentationMode || event.button !== 0 || !this.stage.slide || this.input?.isComposing || (event.target as Element).closest("video,audio,button,[contenteditable=true]")) return;
    const element = event.target as HTMLElement, handle = element.closest<HTMLElement>("[data-presentation-handle]"), object = this.hitObject(element);
    if (this.input) {
      const chunkId = this.stage.activeChunkId, id = object?.dataset.presentationInherited ? undefined : object?.dataset.nodeId;
      const cell = element.closest<HTMLElement>("[data-presentation-table-cell]")?.dataset.nodeId;
      const input = this.input;
      event.preventDefault(); this.element.focus({ preventScroll: true });
      this.run(async () => {
        if (input !== this.input) return;
        await this.finishTextEdit();
        if (this.input || this.stage.activeChunkId !== chunkId || this.mode !== "edit") return;
        this.select(id ? [id] : []);
        if (id && cell && this.selected.has(id)) { this.trackTableCell(id, cell); this.emit(); }
      });
      return;
    }
    if (object?.dataset.presentationInherited) return;
    const cell = object?.dataset.presentationObject === "table" ? element.closest<HTMLTableCellElement>("[data-presentation-table-cell]") : null;
    if (cell?.dataset.nodeId && event.shiftKey && this.selected.size === 1 && this.activeTableCell && this.activeTableCell.tableNodeId === object?.dataset.nodeId) {
      this.tableEnd = cell.dataset.nodeId;
      this.decorate(); this.emit(); this.element.focus(); event.preventDefault();
      return;
    }
    if (this.tableEnd) { this.tableEnd = undefined; this.decorate(); }
    if (handle?.dataset.nodeId) { if (!this.selected.has(handle.dataset.nodeId)) this.select([handle.dataset.nodeId]); }
    else if (object?.dataset.nodeId) { if (event.shiftKey) { const ids = new Set(this.selected); if (ids.has(object.dataset.nodeId)) ids.delete(object.dataset.nodeId); else ids.add(object.dataset.nodeId); this.select([...ids]); } else if (!this.selected.has(object.dataset.nodeId)) this.select([object.dataset.nodeId]); }
    else this.select([]);
    let table: Drag["table"];
    if (object?.dataset.nodeId && cell?.dataset.nodeId && this.selected.has(object.dataset.nodeId) && this.selected.size === 1) {
      this.trackTableCell(object.dataset.nodeId, cell.dataset.nodeId);
      if (this.activeTableCell) {
        const edge = tableBoundary(cell, event, this.activeTableCell, this.stage.scale);
        if (edge !== "move") table = { edge, cell: this.activeTableCell, view: this.session.getSlide(this.activeChunk())! };
      }
    }
    const at = this.point(event), original = new Map(this.objects().filter(o => this.selected.has(o.node.nodeId)).map(o => [o.node.nodeId, o.geometry]));
    // Pointer capture retargets the ensuing click and double-click. Keep
    // the actual cell so both gestures can identify its text surface.
    const target = handle ?? cell ?? object ?? this.stage.slide;
    const parents = new Map([...original.keys()].map(id => [id, this.session.slideToObjectParentTransform(this.target(id))]));
    const crop = handle?.dataset.presentationCrop && this.cropTarget && this.stage.scene?.view.nodes.get(this.cropTarget);
    this.drag = { ...(crop ? { crop: pictureCrop(crop) } : {}), ...(table ? { table } : {}), proportional: event.shiftKey, pointerId: event.pointerId, kind: handle ? handle.dataset.presentationHandle === "rotate" ? "rotate" : "resize" : object ? "move" : "marquee", ...(handle ? { handle: handle.dataset.presentationHandle! } : {}), startX: at.x, startY: at.y, x: at.x, y: at.y, original, parents, target };
    this.stage.holdRendering(true); target.setPointerCapture(event.pointerId); event.preventDefault(); this.element.focus();
  }
  private pointerMove(event: PointerEvent): void {
    const drag = this.drag;
    if (!drag && !this.input && this.mode === "edit" && !this.presentationMode) {
      const cell = (event.target as Element).closest<HTMLTableCellElement>("[data-presentation-table-cell]");
      if (cell) gridCursor(cell, event);
      return;
    }
    if (!drag || drag.pointerId !== event.pointerId) return;
    const at = this.point(event);
    drag.proportional = event.shiftKey; drag.x = at.x; drag.y = at.y;
    if (!this.dragFrame) this.dragFrame = this.element.ownerDocument.defaultView!.requestAnimationFrame(() => {
      this.dragFrame = 0; this.paintDrag();
    });
  }
  private changedGeometry(drag: Drag, g: PresentationGeometry, id: string): PresentationGeometry {
    const m = drag.parents.get(id) ?? [1, 0, 0, 1, 0, 0] as const, startX = m[0] * drag.startX + m[2] * drag.startY + m[4], startY = m[1] * drag.startX + m[3] * drag.startY + m[5], endX = m[0] * drag.x + m[2] * drag.y + m[4], endY = m[1] * drag.x + m[3] * drag.y + m[5];
    const dx = endX - startX, dy = endY - startY;
    if (drag.kind === "move") return { ...g, x: g.x + dx, y: g.y + dy };
    if (drag.kind === "rotate") { const cx = g.x + g.width / 2, cy = g.y + g.height / 2, start = Math.atan2(startY - cy, startX - cx), end = Math.atan2(endY - cy, endX - cx); return { ...g, rotation: g.rotation + (end - start) * 180 / Math.PI }; }
    const minimumWidth = Math.hypot(m[0], m[1]), minimumHeight = Math.hypot(m[2], m[3]);
    const handle = drag.handle ?? "se", left = handle.includes("w") ? Math.min(g.x + dx, g.x + g.width - minimumWidth) : g.x, top = handle.includes("n") ? Math.min(g.y + dy, g.y + g.height - minimumHeight) : g.y;
    const width = Math.max(minimumWidth, handle.includes("e") ? g.width + dx : g.width + g.x - left);
    const height = Math.max(minimumHeight, handle.includes("s") ? g.height + dy : g.height + g.y - top);
    if (drag.proportional && handle.length === 2 && g.width > 0 && g.height > 0) {
      const horizontal = width / g.width, vertical = height / g.height;
      const ratio = Math.max(minimumWidth / g.width, minimumHeight / g.height,
        Math.abs(horizontal - 1) >= Math.abs(vertical - 1) ? horizontal : vertical);
      return { ...g, width: g.width * ratio, height: g.height * ratio,
        x: g.x + (handle.includes("w") ? g.width * (1 - ratio) : 0),
        y: g.y + (handle.includes("n") ? g.height * (1 - ratio) : 0) };
    }
    return { ...g, x: left, y: top, width, height };
  }
  private paintTableDrag(drag: Drag, table: NonNullable<Drag["table"]>): void {
    const scale = this.stage.scale, rect = this.stage.slide!.getBoundingClientRect();
    const x = drag.x * scale * 4 / 3 + rect.left, y = drag.y * scale * 4 / 3 + rect.top;
    const { edge, cell } = table;
    if (!edge) {
      const hit = this.stage.root.elementFromPoint(x, y)?.closest<HTMLElement>("[data-presentation-table-cell]");
      if (hit?.closest<HTMLElement>("[data-presentation-object]")?.dataset.nodeId !== cell.tableNodeId) return;
      const id = hit.dataset.nodeId === cell.cellNodeId ? undefined : hit.dataset.nodeId;
      if (id !== this.tableEnd) { this.tableEnd = id; this.decorate(); this.emit(); }
      return;
    }
    const layer = this.stage.interactionLayer;
    let line = layer.querySelector<HTMLElement>('[data-presentation-decoration="table-divider"]');
    if (!line) { line = layer.ownerDocument.createElement("div"); line.dataset.presentationDecoration = "table-divider"; layer.append(line); }
    const horizontal = edge.axis === "row", bounds = this.stage.objectElement(cell.tableNodeId)!.getBoundingClientRect();
    Object.assign(line.style, { position: "absolute", pointerEvents: "none", background: "#2563eb",
      left: ((horizontal ? bounds.left : x) - rect.left) / scale + "px", top: ((horizontal ? y : bounds.top) - rect.top) / scale + "px",
      width: horizontal ? bounds.width / scale + "px" : "1px", height: horizontal ? "1px" : bounds.height / scale + "px" });
  }
  private paintDrag(): void {
    const drag = this.drag; if (!drag) return;
    if (drag.table) return this.paintTableDrag(drag, drag.table);
    if (drag.kind === "marquee") { const layer = this.stage.interactionLayer; layer.querySelector('[data-presentation-decoration="marquee"]')?.remove(); const box = layer.ownerDocument.createElement("div"); box.dataset.presentationDecoration = "marquee"; box.style.cssText = `position:absolute;left:${Math.min(drag.startX, drag.x) * 4 / 3}px;top:${Math.min(drag.startY, drag.y) * 4 / 3}px;width:${Math.abs(drag.x - drag.startX) * 4 / 3}px;height:${Math.abs(drag.y - drag.startY) * 4 / 3}px;background:#2563eb22;border:1px solid #2563eb`; layer.append(box); return; }
    for (const [id, original] of drag.original) {
      const element = this.stage.objectElement(id);
      if (!element) continue;
      const next = this.changedGeometry(drag, original, id), units = Number(element.dataset.presentationCoordinateScale ?? 1);
      const picture = drag.crop && croppedPicture(original, next, drag.crop);
      const g = picture ?? next;
      Object.assign(element.style, { left: g.x * units + "pt", top: g.y * units + "pt",
        width: g.width * units + "pt", height: g.height * units + "pt",
        transform: `rotate(${g.rotation}deg) scale(${g.flipH ? -1 : 1},${g.flipV ? -1 : 1})` });
      const image = picture && element.querySelector("img");
      if (picture && image) {
        const { left, top, right, bottom } = picture.crop;
        const width = 100 / (1 - left - right), height = 100 / (1 - top - bottom);
        Object.assign(image.style, { left: -left * width + "%", top: -top * height + "%",
          width: width + "%", height: height + "%" });
      }
    }
  }
  private pointerUp(event: PointerEvent): void {
    const drag = this.drag; if (!drag || drag.pointerId !== event.pointerId) return; const at = this.point(event); drag.proportional = event.shiftKey; drag.x = at.x; drag.y = at.y; this.drag = undefined; if (drag.target.hasPointerCapture(event.pointerId)) drag.target.releasePointerCapture(event.pointerId);
    if (this.dragFrame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.dragFrame); this.dragFrame = 0;
    if (drag.table) {
      const { edge, cell, view } = drag.table;
      if (!edge) {
        this.paintTableDrag(drag, drag.table);
        this.stage.holdRendering(false);
      } else {
        this.stage.interactionLayer.querySelector('[data-presentation-decoration="table-divider"]')?.remove();
        const delta = edge.axis === "row" ? drag.y - drag.startY : drag.x - drag.startX;
        if (Math.abs(delta) < .1) { this.stage.holdRendering(false); return; }
        this.run(async () => {
          try { this.assertEditable(); await resizeTable(this.session, view, cell, edge, delta); }
          finally { this.stage.holdRendering(false); }
        });
      }
      return;
    }
    if (drag.kind === "marquee") { this.select(this.objects().filter(o => !o.inherited && o.geometry.x >= Math.min(drag.startX, drag.x) && o.geometry.y >= Math.min(drag.startY, drag.y) && o.geometry.x + o.geometry.width <= Math.max(drag.startX, drag.x) && o.geometry.y + o.geometry.height <= Math.max(drag.startY, drag.y)).map(o => o.node.nodeId)); this.stage.holdRendering(false); return; }
    if (Math.abs(drag.x - drag.startX) + Math.abs(drag.y - drag.startY) < .1) { this.stage.holdRendering(false); return; }
    const commands: PresentationAtomicEdit[] = [...drag.original].map(([id, original]) => {
      const next = this.changedGeometry(drag, original, id);
      const picture = drag.crop && croppedPicture(original, next, drag.crop);
      const { x, y, width, height, rotation } = picture ?? next;
      return { kind: "setObjectProperties", target: this.target(id),
        properties: { x, y, width, height, rotation, ...(picture ? { crop: picture.crop } : {}) } };
    });
    this.run(async () => { try { await this.session.applyAtomicEdits(commands); } finally { this.stage.holdRendering(false); } });
  }
  private cancelDrag(): void { const drag = this.drag; this.drag = undefined; if (drag?.target.hasPointerCapture(drag.pointerId)) drag.target.releasePointerCapture(drag.pointerId); if (this.dragFrame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.dragFrame); this.dragFrame = 0; if (drag && !this.disposed) { this.stage.holdRendering(false); void this.stage.refresh().catch(error => this.report(error)); } }
  async beginTextEdit(nodeId: string, cellNodeId?: string): Promise<void> {
    if (this.mode === "readonly" || this.presentationMode) return; await this.finishTextEdit(); this.select([nodeId]); const object = this.stage.objectElement(nodeId); const element = cellNodeId ? [...object?.querySelectorAll<HTMLElement>("[data-presentation-table-cell]") ?? []].find(c => c.dataset.nodeId === cellNodeId) : object?.querySelector<HTMLElement>("[data-presentation-text-object]");
    if (!element) throw new DocumentError("InvalidOperation", "This object has no editable text surface."); this.stage.holdRendering(true);
    if (cellNodeId) this.trackTableCell(nodeId, cellNodeId);
    this.input = new PresentationV3TextInput(element, this.session, this.target(cellNodeId ?? nodeId), {
      onSelectionChange: () => this.emit(),
      onCommit: formatChanged => {
        const view = this.session.getSlide(this.stage.activeChunkId!);
        if (view) this.auditSourceFonts(view, !!formatChanged);
        this.thumbnails?.invalidate(this.stage.activeChunkId!); this.decorate(); this.emit();
      },
      onError: error => this.report(error),
      onEscape: () => {
        // Removing a focused contenteditable drops focus onto the page body.
        // Restore the editor synchronously and serialize the close ahead of
        // any immediately following shortcut, including Undo.
        this.element.focus({ preventScroll: true });
        this.run(() => this.finishTextEdit());
      },
      onClose: () => {
        this.input = undefined; this.stage.holdRendering(false);
        const view = this.session.getSlide(this.stage.activeChunkId!);
        if (view) this.auditSourceFonts(view, true);
        this.emit();
      },
      onCompositionEnd: () => this.finishPendingMode(),
    });
    this.decorate(); this.emit();
  }
  async finishTextEdit(shouldClose: () => boolean = () => true): Promise<void> { if (this.input?.isComposing || !shouldClose()) return; const input = this.input; if (!input) return; await input.finish(shouldClose); if (!input.isClosed || !shouldClose()) return; if (this.input === input) { this.input = undefined; this.stage.holdRendering(false); } }
  async formatSelection(format: PresentationTextFormat): Promise<void> {
    this.assertEditable(); this.previewTextFormat(null);
    const input = this.input, selection = input?.selection(), chunkId = this.stage.activeChunkId, selected = this.selectedNodeIds, cellId = this.activeTableCell?.cellNodeId, tableEnd = this.tableEnd;
    await this.stage.loadTextFonts([format.ascii, format.hAnsi, format.eastAsia, format.cs].filter((family): family is string => typeof family === "string" && !!family)); this.assertEditable();
    const currentSelection = this.input?.selection();
    if (this.input !== input || chunkId !== this.stage.activeChunkId || cellId !== this.activeTableCell?.cellNodeId || tableEnd !== this.tableEnd || selected.length !== this.selected.size || selected.some(id => !this.selected.has(id)) || selection?.from !== currentSelection?.from || selection?.to !== currentSelection?.to) throw new DocumentError("RevisionConflict", "Text selection changed while loading the requested font.");
    if (this.input) { await this.input.format(format); this.emit(); return; }
    const edits: PresentationAtomicEdit[] = this.textNodes().map(node => ({ kind: "formatText", target: this.target(node.nodeId), from: 0, to: node.text?.length ?? 0, format }));
    if (edits.length) await this.session.applyAtomicEdits(edits); this.emit();
  }
  async clearTextFormatting(): Promise<void> {
    this.assertEditable(); this.previewTextFormat(null);
    if (this.input) { await this.input.clearFormat(); this.emit(); return; }
    await this.session.applyAtomicEdits(this.textNodes().map(node => ({ kind: "clearTextFormat", target: this.target(node.nodeId), from: 0, to: node.text?.length ?? 0 }))); this.emit();
  }
  async setParagraphAndTextLayout(changes: { readonly paragraph?: PresentationParagraphProperties; readonly listKind?: "none" | "bullet" | "number"; readonly listLevel?: number; readonly textBox?: PresentationTextBoxProperties }): Promise<void> {
    this.assertEditable(); this.previewTextFormat(null); await this.input?.idle();
    const edits: PresentationAtomicEdit[] = [];
    for (const node of this.textNodes()) {
      const target = this.target(node.nodeId), paragraphIndices = this.input?.paragraphIndices() ?? "all";
      if (changes.paragraph) edits.push({ kind: "setParagraphProperties", target, paragraphIndices, properties: changes.paragraph });
      if (changes.listKind !== undefined || changes.listLevel !== undefined) edits.push({ kind: "setParagraphList", target, paragraphIndices, listKind: changes.listKind ?? (this.getState().textEditing ?? this.getState().selectionTextFormat)?.listKind ?? "bullet", level: changes.listLevel ?? 0 });
    }
    if (changes.textBox) {
      const view = this.session.getSlide(this.activeChunk())!;
      for (const id of this.selectedNodeIds) { const node = view.nodes.get(id), object = node?.properties.object as unknown as PresentationObject | undefined; if (object?.kind === "text" || object?.kind === "geometry") edits.push({ kind: "setTextBoxProperties", target: this.target(id), changes: changes.textBox }); }
    }
    if (edits.length) await this.session.applyAtomicEdits(edits); this.input?.refreshSource(); this.emit();
  }
  /** Temporary style overlays are view-only and restored synchronously before
   * source commits, IME, focus/selection changes and menu disposal. */
  previewTextFormat(format: PresentationTextFormat | null): void {
    for (const [node, style] of this.previewStyles) { if (style === null) node.removeAttribute("style"); else node.setAttribute("style", style); } this.previewStyles.clear();
    if (!format || this.disposed || this.mode !== "edit" || this.input?.isComposing) return;
    const root = this.input?.element, range = root ? this.input?.selection() : undefined;
    for (const source of this.textNodes()) {
      const object = this.stage.objectElement(this.activeTableCell?.tableNodeId ?? source.nodeId), surface = root ?? (this.activeTableCell ? [...object?.querySelectorAll<HTMLElement>("[data-presentation-table-cell]") ?? []].find(node => node.dataset.nodeId === source.nodeId) : object?.querySelector<HTMLElement>("[data-presentation-text-object]") ?? object);
      if (!surface) continue; let offset = 0;
      const targets = [...surface.querySelectorAll<HTMLElement>("[data-office-font-role]")];
      for (const node of targets.length ? targets : [surface]) { const length = node.textContent?.length ?? 0, selected = !range || range.from === range.to || offset < range.to && offset + length > range.from; offset += length; if (!selected) continue; this.previewStyles.set(node, node.getAttribute("style"));
        const overlay = node.ownerDocument.createElement("span"); overlay.style.cssText = slideMarksStyle(Object.entries(format).map(([key, value]) => ({ key, value: value ?? null })));
        for (let index = 0; index < overlay.style.length; index++) { const key = overlay.style[index]!; node.style.setProperty(key, overlay.style.getPropertyValue(key)); }
        const role = node.dataset.officeFontRole, font = role === "east-asia" ? format.eastAsia ?? format.ascii : format.ascii ?? format.eastAsia; if (font) node.style.fontFamily = font;
      }
    }
  }
  focusTextSelection(): void { if (this.input) this.input.focusSelection(); else this.element.focus({ preventScroll: true }); }
  async moveSelection(dx: number, dy: number): Promise<void> { await this.session.applyAtomicEdits(this.objects().filter(o => this.selected.has(o.node.nodeId)).map(object => ({ kind: "setObjectProperties", target: this.target(object.node.nodeId), properties: { x: this.geometry(object).x + dx, y: this.geometry(object).y + dy } }))); }
  async alignSelection(axis: "left" | "center" | "right" | "top" | "middle" | "bottom"): Promise<void> { const objects = this.objects().filter(o => this.selected.has(o.node.nodeId)); if (!objects.length) return; const horizontal = ["left", "center", "right"].includes(axis), from = Math.min(...objects.map(o => horizontal ? this.geometry(o).x : this.geometry(o).y)), to = Math.max(...objects.map(o => horizontal ? this.geometry(o).x + this.geometry(o).width : this.geometry(o).y + this.geometry(o).height)); await this.session.applyAtomicEdits(objects.map(object => { const g = this.geometry(object), size = horizontal ? g.width : g.height, value = axis === "left" || axis === "top" ? from : axis === "right" || axis === "bottom" ? to - size : (from + to - size) / 2; return { kind: "setObjectProperties", target: this.target(object.node.nodeId), properties: { x: horizontal ? value : g.x, y: horizontal ? g.y : value } }; })); }
  private activeAnnotation: string | undefined;
  get currentCommentId(): string | undefined { return this.activeAnnotation; }
  async commentAnchor(): Promise<SlideAnnotation["anchor"]> {
    const chunkId = this.activeChunk(), view = this.session.getSlide(chunkId)!;
    const range = this.input?.selection();
    if (this.input && range && range.to > range.from)
      return this.session.createTextAnchor(this.input.target, range.from, range.to);
    return { kind: "node-item", nodeId: this.selectedNodeIds[0] ?? view.descriptor.rootNodeId };
  }
  async stepComment(delta: -1 | 1): Promise<void> {
    const state = this.getState(), index = state.comments.findIndex(c => c.annotationId === this.activeAnnotation);
    let next = state.comments[index < 0 ? delta > 0 ? 0 : state.comments.length-1 : index+delta];
    for (let i = 1; !next && i <= state.slideCount; i++) {
      const slide = state.slides[(state.activeSlideIndex + delta*i + state.slideCount) % state.slideCount]!;
      if (!slide.commentCount) continue;
      const view = await this.session.loadSlide(slide.chunkId);
      if (!view.annotations.length) continue;
      if (slide.chunkId !== this.stage.activeChunkId) await this.showSlide(slide.chunkId);
      next = view.annotations[delta > 0 ? 0 : view.annotations.length - 1];
    }
    if (next) this.focusComment(next.annotationId);
  }
  focusComment(id: string): void {
    const view = this.session.getSlide(this.activeChunk())!, annotation = view.annotations.find(a => a.annotationId === id);
    if (!annotation) return;
    this.activeAnnotation = id;
    if (!this.input) {
      let node = view.nodes.get(annotation.range?.nodeId ?? (annotation.anchor.kind === "node-item" ? annotation.anchor.nodeId : ""));
      while (node && !node.properties.object && node.parentId) node = view.nodes.get(node.parentId);
      if (node?.properties.object) this.select([node.nodeId]);
    }
    this.highlightComment(view); this.emit();
  }
  private highlightComment(view: SlideChunkView): void {
    const slide = this.stage.slide;
    if (!slide) return;
    for (const node of slide.querySelectorAll("[data-comment-highlight]")) node.remove();
    const annotation = view.annotations.find(a => a.annotationId === this.activeAnnotation);
    if (!annotation) return;
    const frame = slide.getBoundingClientRect(), scale = this.stage.scale;
    const highlight = (rect: DOMRect, text: boolean) => {
      const node = slide.ownerDocument.createElement("div");
      node.dataset.commentHighlight = annotation.annotationId;
      Object.assign(node.style, { pointerEvents: "none", position: "absolute", left: (rect.left-frame.left)/scale+"px", top: (rect.top-frame.top)/scale+"px",
        width: rect.width/scale+"px", height: rect.height/scale+"px", background: text ? "rgba(255,201,50,.36)" : "transparent",
        outline: text ? "1px solid #ca8a04" : "2px solid #ca8a04" });
      slide.append(node);
    };
    const source = (id: string) => [...slide.querySelectorAll<HTMLElement>("[data-node-id]")].find(el => el.dataset.nodeId === id);
    if (annotation.anchor.kind === "node-item") {
      const element = source(annotation.anchor.nodeId) ?? (annotation.anchor.nodeId === view.descriptor.rootNodeId ? slide : null);
      if (element) highlight(element.getBoundingClientRect(), false);
    }
    for (const r of annotation.ranges ?? (annotation.range ? [annotation.range] : [])) {
      const element = source(r.nodeId);
      if (!element) continue;
      const walker = element.ownerDocument.createTreeWalker(element, 4);
      let offset = 0;
      for (let leaf = walker.nextNode(); leaf; leaf = walker.nextNode()) {
        const length = leaf.textContent?.length ?? 0, start = Math.max(0, r.from-offset), end = Math.min(length, r.to-offset);
        if (start < end) {
          const range = element.ownerDocument.createRange(); range.setStart(leaf,start); range.setEnd(leaf,end);
          for (const rect of range.getClientRects()) highlight(rect, true);
        }
        offset += length;
      }
    }
  }
  async groupSelection(): Promise<void> { const id = await this.session.groupObjects(this.stage.activeChunkId!, this.selectedNodeIds); this.select([id]); }
  async ungroupSelection(): Promise<void> {
    const view = this.stage.activeChunkId ? this.session.getSlide(this.stage.activeChunkId) : undefined, groups = new Set(this.selectedNodeIds.filter(id => view?.objects.find(object => object.nodeId === id)?.kind === "group"));
    const outer = [...groups].filter(id => { let parent = view?.nodes.get(id)?.parentId; while (parent) { if (groups.has(parent)) return false; parent = view?.nodes.get(parent)?.parentId; } return true; });
    await this.session.applyAtomicEdits(outer.map(id => ({ kind: "ungroupObject", target: this.target(id) }))); this.select([]);
  }
  async reorderSelection(front: boolean): Promise<void> { await this.orderSelected(front ? "front" : "back"); }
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
  private playableSlides() {
    return this.session.getSlides().filter(item => !item.slide.hidden || item.chunkId === this.showStartId);
  }
  private navigateSlides(key: string): void {
    const slides = this.presentationMode ? this.playableSlides() : this.session.getSlides();
    const at = slides.findIndex(item => item.chunkId === this.stage.activeChunkId);
    const next = key === "home" ? 0 : key === "end" ? slides.length - 1 : at + (["pageup", "arrowleft", "arrowup"].includes(key) ? -1 : 1);
    const target = slides[next];
    if (target && next !== at) this.run(() => this.showSlide(target.chunkId));
  }
  private syncShowControls(): void {
    if (!this.showControls) {
      const doc = this.element.ownerDocument, controls = doc.createElement("div");
      controls.setAttribute("role", "toolbar");
      controls.setAttribute("aria-label", "幻灯片放映");
      controls.style.cssText = "position:absolute;inset:clamp(10px, 2vw, 24px);display:flex;flex-direction:column;justify-content:space-between;pointer-events:none;color:#e9f0fb;font:14px sans-serif";
      const header = doc.createElement("div"), footer = doc.createElement("div");
      header.style.cssText = "display:flex;align-items:center;gap:10px";
      footer.style.cssText = "display:flex;justify-content:center;gap:10px";
      const status = doc.createElement("span");
      status.setAttribute("role", "status");
      status.setAttribute("aria-live", "polite");
      status.style.cssText = "flex:1;min-width:0;overflow:hidden;white-space:nowrap;text-overflow:ellipsis";
      const makeButton = (label: string, key: string) => {
        const button = doc.createElement("button");
        button.type = "button"; button.textContent = label;
        button.style.cssText = "pointer-events:auto;cursor:pointer;font:14px/18px sans-serif;height:36px;box-sizing:border-box;padding:7px 13px;border:1px solid #506485;border-radius:6px;background:#263954;color:#fff";
        button.onclick = () => {
          if (key === "escape") void this.setPresentationMode(false).catch(error => this.report(error));
          else { this.element.focus({ preventScroll:true }); this.navigateSlides(key); }
        };
        return button;
      };
      const previous = makeButton("上一张", "pageup"), next = makeButton("下一张", "pagedown");
      header.append(status, makeButton("退出放映", "escape"));
      footer.append(previous, next);
      controls.append(header, footer);
      this.stage.element.parentElement!.before(controls);
      this.showControls = { element: controls, status, previous, next };
    }
    const slides = this.playableSlides(), at = slides.findIndex(item => item.chunkId === this.stage.activeChunkId);
    const { status, previous, next } = this.showControls;
    const label = at < 0 ? "" : `${at + 1} / ${slides.length} · ${slides[at]!.slide.name ?? "幻灯片"}`;
    if (status.textContent !== label) status.textContent = label;
    previous.disabled = at <= 0;
    next.disabled = at < 0 || at >= slides.length - 1;
    for (const button of [previous, next]) button.style.opacity = button.disabled ? ".42" : "1";
  }
  private updateChromeVisibility(): void {
    const host = this.stage.element.parentElement!, center = host.parentElement!;
    // Reserve both toolbars and the 14px gaps outside the fitted slide.
    const inset = "clamp(10px, 2vw, 24px)";
    center.style.position = this.presentationMode ? "relative" : "";
    center.style.background = this.presentationMode ? "#132033" : "";
    host.style.margin = this.presentationMode ? `calc(${inset} + 50px) ${inset}` : "";
    host.style.minHeight = this.presentationMode ? "0" : "240px";
    this.stage.setPresenting(this.presentationMode);
    this.scheduleAdvance();
    if (!this.presentationMode) { this.showControls?.element.remove(); this.showControls = undefined; }
    if (this.toolbar) this.toolbar.style.display = this.presentationMode || !this.chrome.toolbar ? "none" : "flex";
    if (this.collaboration) this.collaboration.style.display = this.presentationMode || !this.chrome.collaboration ? "none" : "block";
    if (this.thumbnails) this.thumbnails.element.style.display = this.presentationMode ? "none" : "block";
    if (this.notes?.parentElement) this.notes.parentElement.style.display = this.presentationMode || !this.chrome.notes ? "none" : "flex";
  }
  private get presentationRoot(): Document | ShadowRoot {
    const root = this.element.getRootNode();
    return "fullscreenElement" in root ? root as Document | ShadowRoot : this.element.ownerDocument;
  }
  async startSlideShow(fromCurrent: boolean, trigger: HTMLElement | null = null): Promise<void> {
    if (this.disposed || this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish IME composition before presenting.");
    if (this.presentationMode) return;
    const start = fromCurrent ? this.stage.activeChunkId : this.session.getSlides().find(item => !item.slide.hidden)?.chunkId;
    if (!start) return;
    this.returnSlideIndex = this.getState().activeSlideIndex; this.returnTrigger = trigger ?? this.presentationRoot.activeElement as HTMLElement | null;
    // Request fullscreen before the first await; cold first slides must not consume activation.
    let fullscreen: Promise<void> | undefined;
    if (this.element.requestFullscreen) { this.ownedFullscreen = true; try { fullscreen = this.element.requestFullscreen(); } catch (error) { this.ownedFullscreen = false; throw error; } }
    const exited = (): boolean => this.disposed || !!fullscreen && (!this.ownedFullscreen || this.presentationRoot.fullscreenElement !== this.element);
    const restore = async (): Promise<void> => {
      if (this.disposed) return;
      const at = this.returnSlideIndex; this.showStartId = undefined; this.presentationMode = false; this.ownedFullscreen = false; this.updateChromeVisibility();
      if (at !== undefined && this.getState().activeSlideIndex !== at) await this.showSlide(at);
      const focus = this.returnTrigger; this.returnSlideIndex = undefined; this.returnTrigger = null;
      if (!this.disposed) { (focus?.isConnected ? focus : this.element).focus({ preventScroll: true }); this.stage.resize(); this.emit(); }
    };
    try {
      if (fullscreen) await fullscreen; await this.finishTextEdit(); if (exited()) { await restore(); return; }
      this.commitNotes(); if (this.stage.activeChunkId !== start) await this.showSlide(start);
      if (exited()) { await restore(); return; }
      this.showStartId = start; this.presentationMode = true; this.updateChromeVisibility(); this.element.focus({ preventScroll: true }); this.stage.resize(); this.emit();
    }
    catch (error) { this.showStartId = undefined; this.ownedFullscreen = false; this.presentationMode = false; if (this.presentationRoot.fullscreenElement === this.element) await this.element.ownerDocument.exitFullscreen(); this.updateChromeVisibility(); this.emit(); throw error; }
  }
  async setPresentationMode(enabled: boolean, fullscreen = false): Promise<void> {
    if (enabled && fullscreen) return this.startSlideShow(true);
    if (enabled) { if (this.input?.isComposing || this.notesComposing) throw new DocumentError("InvalidOperation", "Finish IME composition before presenting."); await this.finishTextEdit(); this.commitNotes(); this.returnSlideIndex = this.getState().activeSlideIndex; this.returnTrigger = this.presentationRoot.activeElement as HTMLElement | null; }
    this.showStartId = enabled ? this.stage.activeChunkId : undefined;
    const wasPresenting = this.presentationMode; this.presentationMode = enabled; this.updateChromeVisibility(); this.emit();
    if (!enabled) {
      this.ownedFullscreen = false; if (this.presentationRoot.fullscreenElement === this.element) await this.element.ownerDocument.exitFullscreen();
      const at = this.returnSlideIndex, trigger = this.returnTrigger; this.returnSlideIndex = undefined; this.returnTrigger = null;
      if (wasPresenting && at !== undefined && at >= 0 && !this.disposed && this.getState().activeSlideIndex !== Math.min(at, this.session.getSlides().length - 1)) await this.showSlide(Math.min(at, this.session.getSlides().length - 1));
      if (!this.disposed) (trigger?.isConnected ? trigger : this.element).focus({ preventScroll: true });
    }
    if (enabled) this.element.focus({ preventScroll: true }); this.stage.resize(); this.emit();
  }
  private keydown(event: KeyboardEvent): void {
    if (event.isComposing || this.input?.isComposing || this.notesComposing) return;
    if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && event.key.toLowerCase() === "p") { event.preventDefault(); this.options.onRequest?.("print"); return; }
    if (event.key === "Escape" && (this.presentationMode || this.ownedFullscreen)) {
      event.preventDefault();
      if (this.presentationMode) void this.setPresentationMode(false);
      else if (this.presentationRoot.fullscreenElement === this.element) void this.element.ownerDocument.exitFullscreen().catch(() => {});
      return;
    }
    const target = event.composedPath()[0] as HTMLElement; if (target.tagName === "TEXTAREA" || target.tagName === "INPUT" || target.isContentEditable) return;
    const ctrl = event.ctrlKey || event.metaKey, key = event.key.toLowerCase();
    if (this.presentationMode && (ctrl || event.altKey)) return;
    if (this.cropTarget && (key === "escape" || key === "enter")) {
      event.preventDefault(); this.cancelDrag(); this.toggleCrop(); return;
    }
    if (key === "escape") { if (this.presentationMode) void this.setPresentationMode(false); this.select([]); return; }
    if (key === "f5") { event.preventDefault(); void this.startSlideShow(event.shiftKey).catch(error => this.report(error)); return; }
    if (key === " " && this.showControls?.element.contains(target)) return;
    if (["pageup", "pagedown", "home", "end"].includes(key) || this.presentationMode && ["arrowleft", "arrowright", "arrowup", "arrowdown", " "].includes(key)) {
      event.preventDefault();
      this.navigateSlides(key);
      return;
    }
    if (this.mode === "readonly" || this.presentationMode) return;
    if (ctrl && key === "a") { event.preventDefault(); this.select(this.stage.scene?.objects.filter(o => !o.inherited).map(o => o.node.nodeId) ?? []); }
    else if (ctrl && key === "z") { event.preventDefault(); this.run(() => event.shiftKey ? this.session.redo() : this.session.undo()); }
    else if (ctrl && key === "y") { event.preventDefault(); this.run(() => this.session.redo()); }
    else if (ctrl && key === "g") { event.preventDefault(); this.run(() => event.shiftKey ? this.ungroupSelection() : this.groupSelection()); }
    // Native shortcuts deliver ClipboardEvents. A host-dispatched keyboard
    // shortcut has no OS default action, so handle it through the local capture.
    else if (ctrl && key === "c" && !event.isTrusted) { event.preventDefault(); this.run(() => this.copySelectedObjects()); }
    else if (ctrl && key === "x" && !event.isTrusted) { event.preventDefault(); this.run(() => this.cutSelectedObjects()); }
    else if (ctrl && key === "v" && !event.isTrusted) { event.preventDefault(); this.run(() => this.pasteObjects()); }
    else if (ctrl && key === "d") { event.preventDefault(); this.run(() => this.duplicateSelectedObjects()); }
    else if (ctrl && ["b", "i", "u"].includes(key)) { event.preventDefault(); this.run(() => this.toggleFormat(key === "b" ? "bold" : key === "i" ? "italic" : "underline")); }
    else if (["delete", "backspace"].includes(key)) {
      event.preventDefault();
      if (this.activeTableCell && this.tableEnd) {
        const view = this.session.getSlide(this.activeChunk())!;
        this.replaceCells(view, selectedCells(view, this.activeTableCell, this.tableEnd), "");
      } else this.run(() => this.deleteSelection());
    }
    else if (["arrowleft", "arrowright", "arrowup", "arrowdown"].includes(key)) { event.preventDefault(); const step = event.shiftKey ? 10 : 1; this.run(() => this.moveSelection(key === "arrowleft" ? -step : key === "arrowright" ? step : 0, key === "arrowup" ? -step : key === "arrowdown" ? step : 0)); }
    else if (key === "enter" && this.selected.size === 1) { event.preventDefault(); this.run(() => this.beginTextEdit(this.selectedNodeIds[0]!, this.activeTableCell?.cellNodeId)); }
  }
  private makeToolbar(): void {
    const toolbar = this.toolbar; if (!toolbar) return;
    const add = (label: string, command: string, work: () => Promise<unknown>, edit = true): void => { const button = this.element.ownerDocument.createElement("button"); button.type = "button"; button.textContent = label; button.dataset.command = command; if (edit) button.dataset.editCommand = "true"; button.addEventListener("pointerdown", event => { if (this.input) event.preventDefault(); }); button.addEventListener("click", () => this.run(work)); toolbar.append(button); };
    add("撤销", "undo", () => this.session.undo()); add("重做", "redo", () => this.session.redo()); add("新建页", "add-slide", () => this.addSlide()); add("复制页", "duplicate-slide", () => this.duplicateSlide()); add("删除页", "delete-slide", () => this.deleteSlide());
    add("前移页", "slide-up", async () => { const slides = this.session.getSlides(), at = slides.findIndex(s => s.chunkId === this.stage.activeChunkId); if (at > 0) await this.reorderSlide(slides[at - 1]!.chunkId); }); add("后移页", "slide-down", async () => { const slides = this.session.getSlides(), at = slides.findIndex(s => s.chunkId === this.stage.activeChunkId); if (at + 1 < slides.length) await this.reorderSlide(slides[at + 2]?.chunkId); });
    add("组合", "group", () => this.groupSelection()); add("解组", "ungroup", () => this.ungroupSelection()); add("置顶", "front", () => this.reorderSelection(true)); add("置底", "back", () => this.reorderSelection(false));
    add("左对齐", "align-left", () => this.alignSelection("left")); add("居中对齐", "align-center", () => this.alignSelection("center")); add("顶端对齐", "align-top", () => this.alignSelection("top"));
    add("加粗", "bold", () => this.toggleFormat("bold")); add("斜体", "italic", () => this.toggleFormat("italic")); add("下划线", "underline", () => this.toggleFormat("underline"));
    const size = this.element.ownerDocument.createElement("input"); size.type = "number"; size.min = "1"; size.max = "400"; size.value = "18"; size.style.width = "52px"; size.setAttribute("aria-label", "字号"); size.addEventListener("change", () => this.run(() => this.formatSelection({ fontSize: Number(size.value) }))); toolbar.append(size);
    const color = this.element.ownerDocument.createElement("input"); color.type = "color"; color.setAttribute("aria-label", "文字颜色"); color.style.width = "30px"; color.addEventListener("change", () => this.run(() => this.formatSelection({ color: color.value }))); toolbar.append(color);
    add("文本框", "insert-text", async () => { const id = await this.session.insertTextBox(this.stage.activeChunkId!, "文本", { x: 60, y: 60, width: 240, height: 80 }); this.select([id]); });
    add("表格", "insert-table", async () => { const id = await this.session.insertTable(this.stage.activeChunkId!, 2, 2, { x: 60, y: 80, width: 240, height: 120 }); this.select([id]); });
    add("放映", "present", () => this.setPresentationMode(true, true), false);
    add("查看/编辑", "mode", async () => this.setMode(this.mode === "edit" ? "readonly" : "edit"), false);
  }
  private renderCollaboration(): void {
    const collaboration = this.collaboration, view = this.stage.scene?.view; if (!collaboration || !view || this.disposed) return; const document = this.element.ownerDocument; collaboration.replaceChildren(); const heading = document.createElement("strong"); heading.textContent = "协作与批注"; collaboration.append(heading);
    const button = (parent: HTMLElement, label: string, command: string, work: () => Promise<unknown>): void => { const element = document.createElement("button"); element.type = "button"; element.textContent = label; element.dataset.command = command; element.disabled = this.mode === "readonly"; element.addEventListener("click", () => this.run(work)); parent.append(element); };
    const branches = new Map<string, SuggestionHunk[]>(); for (const hunk of view.suggestions.filter(h => h.status === "pending")) { const list = branches.get(hunk.branchId) ?? []; list.push(hunk); branches.set(hunk.branchId, list); }
    for (const [branch, hunks] of branches) { const group = document.createElement("section"); group.dataset.branchId = branch; group.style.cssText = "padding:6px 0;border-bottom:1px solid #ddd"; const name = document.createElement("div"); name.textContent = "建议 " + branch.slice(4); group.append(name); button(group, "全部接受", "accept-branch", () => this.acceptBranch(branch as `sug:${string}`)); button(group, "全部拒绝", "reject-branch", () => this.rejectBranch(branch as `sug:${string}`));
      for (const hunk of hunks) { const item = document.createElement("div"); item.dataset.hunkId = hunk.hunkId; const description = document.createElement("span"); description.textContent = hunk.operation.payload.kind; item.append(description); button(item, "接受", "accept-hunk", () => this.acceptHunk(hunk)); button(item, "拒绝", "reject-hunk", () => this.rejectHunk(hunk)); group.append(item); } collaboration.append(group); }
    const runs = this.session.getStyles().presentation.collaboration?.agentRunChunks ?? {}; for (const [run, ids] of Object.entries(runs)) if (ids.includes(view.chunkId)) { const item = document.createElement("div"); item.textContent = "Agent " + run; button(item, "撤回本次直写", "revert-agent-run", () => this.revertAgentRun(run)); collaboration.append(item); }
    for (const annotation of view.annotations) { const item = document.createElement("div"); item.dataset.annotationId = annotation.annotationId; item.style.cssText = "white-space:pre-wrap;padding:6px 0;border-top:1px solid #ddd"; item.textContent = annotation.body + " · " + annotation.status; button(item, "解决", "resolve-comment", () => this.session.updateAnnotation(view.chunkId, annotation.annotationId, { status: "resolved" })); collaboration.append(item); }
  }
  dispose(): void { this.previewTextFormat(null); if (this.disposed) return; this.disposed = true; this.cancelAdvance(); this.input?.dispose(); this.input = undefined; this.cancelDrag(); for (const off of this.offs.splice(0)) off(); this.thumbnails?.dispose(); this.stage.dispose(); this.presences.clear(); this.selected.clear(); this.listeners.clear(); this.element.replaceChildren(); this.element.remove(); }
}
export function mountPresentationEditor(container: HTMLElement, session: PresentationKernelSession, options?: PresentationV3EditorOptions): PresentationEditorController { return new PresentationEditorController(container, session, options); }
