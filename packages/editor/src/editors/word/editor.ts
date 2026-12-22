import { loadWordV3DefaultTemplate } from "./default-template.js";
import { clipboardRasterTypes } from "./clipboard-images.js";
import { WordV3LivePreview } from "./live-preview.js";
import { DocumentError, projectWordRevisionView, type WordRevisionDisplay } from "@doffi/core";
import type { WordFormat } from "@doffi/core";
import { WordV3Find } from "./find.js";
import type { WordV3FindMatch, WordV3FindOptions, WordV3FindResult } from "./find.js";
import { WordV3StateReader } from "./state.js";
import type { WordV3EditorState } from "./state.js";
import type { WordV3Point } from "./selection.js";
import { prepareWordClipboardStories } from "./clipboard-semantics.js";
import { wordV3ClipboardContent, wordV3ClipboardHtml, authorizeWordV3ClipboardImages } from "./clipboard.js";
import type { WordV3PasteData } from "./clipboard.js";
import { reconcileWordV3Fragments } from "./dom.js";
import { mountVirtualizedWordCanvas, getWordExactRowHeightInset } from "@doffi/render";
import type { VirtualizedWordCanvas, VirtualizedWordCanvasOptions } from "@doffi/render";
import type { WordClipboardContent, WordPasteMode, WordKernelSession } from "@doffi/core";
import { wordV3Paragraphs, paintWordV3Selection, WordV3Selection, wordV3DomBoundary, wordV3DomPage } from "./selection.js";
import { WordV3Pins, WordV3TableResize } from "./table-resize.js";
import { WordV3Input } from "./input.js";
import { WordV3Commands } from "./commands.js";
import { WordV3Review } from "./review.js";
import { WordV3Fields } from "./fields.js";
import { WordV3Annotations } from "./annotations.js";
import { WordV3Collaboration } from "./collaboration-ui.js";
export type WordV3EditorMode = "readonly" | "edit";
export interface WordV3ChromeOptions { readonly newAnnotationButton?: boolean; }
export interface WordV3EditorOptions {
  readonly chrome?: WordV3ChromeOptions;
  readonly session: WordKernelSession;
  readonly mode?: WordV3EditorMode;
  readonly canvas?: VirtualizedWordCanvasOptions;
  readonly onError?: (error: unknown) => void;
  readonly disposeSession?: boolean;
  readonly onRequest?: (request: "link" | "find" | "replace" | "print" | "goto" | "font" | "paste-special") => void;
}
/** One virtual canvas is shared by both modes. The host retains storage, identity and networking. */
export class WordEditorController {
  static readonly loadDefaultTemplate: typeof loadWordV3DefaultTemplate = loadWordV3DefaultTemplate;
  readonly canvas: VirtualizedWordCanvas;
  readonly livePreview: WordV3LivePreview;
  readonly selection: WordV3Selection;
  readonly pins: WordV3Pins;
  readonly commands: WordV3Commands;
  readonly collaboration: WordV3Collaboration;
  readonly annotations: WordV3Annotations;
  readonly fields: WordV3Fields;
  readonly review: WordV3Review;
  readonly tableResize: WordV3TableResize;
  readonly ready: Promise<void>;
  readonly input: WordV3Input;
  readonly session: WordKernelSession;
  private readonly stateReader = new WordV3StateReader();
  private readonly stateListeners = new Set<(state: WordV3EditorState) => void>();
  private readonly finder: WordV3Find;
  private currentMode: WordV3EditorMode;
  private readonly selectionLayer: HTMLCanvasElement;
  private readonly selectionResize: ResizeObserver | undefined;
  private readonly resizeLayer: HTMLElement;
  private readonly observer: MutationObserver;
  private readonly unsubs: (() => void)[] = [];
  private readonly dirty = new Set<string>();
  private overlayOnly = false;
  private operationQueue: Promise<unknown> = Promise.resolve();
  private refreshQueue: Promise<void> = Promise.resolve();
  private scheduled: number | undefined;
  private disposed = false;
  private selectionGeneration = 0;
  private readonly clipboardGuards = new Set<() => void>();
  private localClipboard: { content?: WordClipboardContent; text: string } | undefined;
  private structureDirty = true;
  private editing = 0;
  private readonly media = new Map<string, { url: string; owned: boolean; release: () => void }>();
  private readonly pendingMedia = new Map<string, Promise<void>>();
  private readonly pendingMediaReleases = new Map<string, () => void>();
  constructor(host: HTMLElement, readonly options: WordV3EditorOptions) {
    this.session = options.session; this.finder = new WordV3Find(this.session); this.currentMode = options.mode ?? "readonly";
    this.canvas = mountVirtualizedWordCanvas(host, this.session, { reuseUnchangedSuffix: true, ...options.canvas, onPaginationComplete: () => {
      this.emitState();
      options.canvas?.onPaginationComplete?.();
    }, onLayoutChange: () => {
      if (this.disposed) return;
      this.structureDirty = true;
      void this.refresh().then(() => { if (!this.disposed && !this.input.composing) { this.input.restore(); this.changedSelection(); } }).catch(error => this.error(error));
      options.canvas?.onLayoutChange?.();
    } });
    this.selection = new WordV3Selection(this.session); this.pins = new WordV3Pins(this.canvas);
    this.selectionLayer = host.ownerDocument.createElement("canvas"); this.selectionLayer.dataset.wordV3Selection = "";
    this.selectionLayer.contentEditable = "false"; this.selectionLayer.style.cssText = "position:absolute;left:0;top:0;pointer-events:none;z-index:4"; this.selectionLayer.setAttribute("aria-hidden", "true"); this.canvas.element.shadowRoot!.append(this.selectionLayer);
    this.resizeLayer = host.ownerDocument.createElement("div"); this.resizeLayer.dataset.wordV3Resize = "";
    this.resizeLayer.contentEditable = "false"; this.resizeLayer.style.cssText = "position:absolute;inset:0;pointer-events:none;z-index:6"; this.canvas.stage.append(this.resizeLayer);
    this.commands = new WordV3Commands(this.session, this.selection, work => { if (this.input?.composing) return Promise.reject(new Error("Finish IME composition before invoking an editing command.")); return this.run(work); }, () => this.fields);
    this.collaboration = new WordV3Collaboration(this.session, this.canvas, this.selection, work => this.run(work), error => this.error(error));
    this.collaboration.canReview = () => this.editable && !this.input.composing;
    this.review = new WordV3Review(this.session, this.canvas, work => this.run(work), () => this.editable, error => this.error(error),
      (a,b) => { this.selection.set(a,b);this.mapReviewSelection();this.input.restore();this.changedSelection(); });
    this.fields = new WordV3Fields(this.session, this.canvas, work => this.run(work));
    this.annotations = new WordV3Annotations(this.session, this.canvas, this.selection, work => this.run(work), () => this.canComment, error => this.error(error), options.chrome?.newAnnotationButton !== false);
    this.input = new WordV3Input(this);
    this.livePreview = new WordV3LivePreview(this);
    this.tableResize = new WordV3TableResize(this.canvas, this.session, this.pins, async ids => { ids.forEach(id => this.dirty.add(id)); await this.refresh(); }, error => this.error(error));
    const changed = (ids: readonly string[], overlayOnly = false): void => {
      this.overlayOnly = overlayOnly && (!this.dirty.size || this.overlayOnly);
      ids.forEach(id => this.dirty.add(id));
      if (!overlayOnly) {
        this.canvas.stage.contentEditable = this.editable ? "true" : "false";
        this.canvas.stage.setAttribute("aria-readonly", String(!this.editable));
      }
      this.schedule(!overlayOnly);
    };
    this.unsubs.push(this.session.subscribe(changed, ids => changed(ids, true)));
    if (this.session.options.transport) this.unsubs.push(this.session.options.transport.onPresence(() => this.schedule(true)));
    this.observer = new host.ownerDocument.defaultView!.MutationObserver(records => {
      if (records.some(record => { const target = record.target.nodeType === 1 ? record.target as Element : record.target.parentElement; return !target?.closest("[data-word-v3-selection],[data-word-v3-collaboration],[data-word-v3-resize]"); })) this.schedule(true);
    });
    this.observer.observe(this.canvas.stage, { childList: true, subtree: true });
    const repaint = (): void => this.schedule(), view = host.ownerDocument.defaultView!;
    this.canvas.element.addEventListener("scroll", repaint, { passive: true }); view.addEventListener("resize", repaint);
    this.unsubs.push(() => { this.canvas.element.removeEventListener("scroll", repaint); view.removeEventListener("resize", repaint); });
    this.selectionResize = view.ResizeObserver ? new view.ResizeObserver(repaint) : undefined; this.selectionResize?.observe(this.canvas.element);
    this.canvas.stage.setAttribute("role", "textbox"); this.canvas.stage.setAttribute("aria-multiline", "true"); this.setMode(this.currentMode);
    this.ready = this.canvas.ready.then(() => { this.paintStructure(); this.paint(); });
  }
  get typingFormat(): WordFormat | undefined { return this.commands.typingFormat; }
  advanceTyping(point: WordV3Point): void { this.commands.advanceTyping(point); }
  clearTypingFormat(): void { this.commands.clearTypingFormat(); }
  getState(): WordV3EditorState {
    const state = this.stateReader.read(this.session, this.canvas, this.currentMode, this.selection.range), pending = this.typingFormat;
    if (!state.selection || !pending) return { ...state, composing: this.input.composing, zoom: this.canvas.zoom };
    const selection = { ...state.selection, ...pending, bold:pending.bold??state.selection.bold,italic:pending.italic??state.selection.italic,underline:pending.underline??state.selection.underline,strike:pending.strike??state.selection.strike };
    for (const key of ["bold", "italic", "underline", "strike"] as const) if (Object.prototype.hasOwnProperty.call(pending, key)) selection[key] = pending[key] === true;
    for (const key of ["color", "background", "fontSize", "hyperlink"] as const) if (pending[key] !== undefined) Object.assign(selection, { [key]: pending[key] });
    const family = pending.eastAsia ?? pending.ascii; if (family !== undefined) selection.fontFamily = family?.replace(/^"(.*)"$/, "$1") ?? null;
    return { ...state, composing: this.input.composing, selection, zoom: this.canvas.zoom };
  }
  async setLayoutMode(mode: "pages" | "draft" | "continuous"): Promise<void> {
    if (this.input.composing) throw new DocumentError("InvalidOperation", "请先完成组合输入。");
    await this.run(async () => {
      await this.refreshQueue;
      this.tableResize.cancel(); this.pins.dispose(); await this.canvas.setLayoutMode(mode); this.structureDirty = true; this.input.restore(); this.changedSelection();
    });
  }
  private mapReviewSelection():void{
    const range=this.selection.range,mode=this.canvas.revisionDisplay;
    if(!range)return;
    const map=(point:WordV3Point):WordV3Point|undefined=>{
      const source=this.session.getChunk(point.chunkId);if(!source)return;
      const view=projectWordRevisionView(source,mode);
      const node=view.nodes.get(point.nodeId);
      if(node?.text===undefined){
        const sourceParagraphs=wordV3Paragraphs(source);
        const at=sourceParagraphs.findIndex(item=>item.nodeId===point.nodeId);
        const visible=sourceParagraphs.slice(Math.max(at,0)).find(item=>view.nodes.has(item.nodeId))??
          wordV3Paragraphs(view).at(-1);
        return visible&&{chunkId:point.chunkId,nodeId:visible.nodeId,offset:0};
      }
      if(!node.attributes["data-word-hidden-revisions"])return point;
      let offset=0,distance=Infinity;
      for(const run of node.runs??[]){
        if(run.from<=point.offset&&point.offset<=run.to)return point;
        for(const edge of [run.from,run.to]){
          const diff=Math.abs(edge-point.offset);
          if(diff<distance){distance=diff;offset=edge;}
        }
      }
      return {chunkId:point.chunkId,nodeId:point.nodeId,offset};
    };
    const a=map(range.anchor),b=map(range.focus);
    if(!a&&!b)this.selection.clear();
    else if(a!==range.anchor||b!==range.focus)this.selection.set(a??b!,b??a!);
  }
  async setRevisionDisplay(mode:WordRevisionDisplay):Promise<void>{
    if(this.input.composing)throw new DocumentError("InvalidOperation","请先完成组合输入。");
    await this.run(async()=>{
      await this.refreshQueue;
      this.tableResize.cancel();this.pins.dispose();
      await this.canvas.setRevisionDisplay(mode);
      this.structureDirty=true;this.mapReviewSelection();this.input.restore();this.changedSelection();
    });
  }
  async setShowFormattingMarks(visible: boolean): Promise<void> {
    await this.run(async () => { await this.refreshQueue; await this.canvas.setShowFormattingMarks(visible); this.structureDirty = true; });
  }
  async setZoom(zoom: number): Promise<void> { await this.canvas.setZoom(zoom); this.paintTableHandles(); this.paint(); }
  subscribe(listener: (state: WordV3EditorState) => void): () => void {
    this.stateListeners.add(listener); listener(this.getState());
    return () => { this.stateListeners.delete(listener); };
  }
  private emitState(): void { if (!this.stateListeners.size || this.disposed) return; const state = this.getState(); for (const listener of this.stateListeners) listener(state); }
  compositionChanged(): void { this.canvas.holdLayoutChanges(this.input.composing); this.emitState(); }
  toggleMark(key: "bold" | "italic" | "underline"): Promise<void> { return this.commands.toggleMark(key); }
  request(request: "link" | "find" | "replace" | "print" | "goto" | "font" | "paste-special"): void {
    this.options.onRequest?.(request);
    this.canvas.element.dispatchEvent(new CustomEvent("word-v3-request", { bubbles: true, composed: true, detail: { kind: request } }));
  }
  find(query: string, options?: WordV3FindOptions): Promise<WordV3FindResult> { return this.finder.find(query, options); }
  replaceMatch(match: WordV3FindMatch, replacement: string): Promise<void> {
    return this.run(async () => {
      const paragraph = await this.session.readParagraph({ chunkId: match.chunkId, nodeId: match.nodeId });
      if (Object.prototype.hasOwnProperty.call(paragraph.attributes, "data-word-native-object") || match.text.includes("\ufffc") || paragraph.text?.slice(match.from, match.to) !== match.text) throw new DocumentError("RevisionConflict", "The find result no longer matches its source.");
      await this.session.replaceTextRanges([{ target: { chunkId: match.chunkId, nodeId: match.nodeId }, from: match.from, to: match.to, text: replacement }]);
    });
  }
  replaceAll(query: string, replacement: string, options?: WordV3FindOptions): Promise<number> {
    return this.run(async () => {
      const result = await this.find(query, options);
      if (options?.signal?.aborted) throw new DocumentError("OperationCancelled", "Word replace was cancelled.");
      if (result.matches.length) await this.session.replaceTextRanges(result.matches.map(match => ({ target: { chunkId: match.chunkId, nodeId: match.nodeId }, from: match.from, to: match.to, text: replacement })));
      return result.matches.length;
    });
  }
  async scrollToMatch(match: WordV3FindMatch): Promise<void> {
    const point = async (offset: number): Promise<WordV3Point> => {
      let chunkId = match.chunkId, nodeId = match.nodeId; const visited = new Set<string>();
      while (true) {
        const key = JSON.stringify([chunkId, nodeId]); if (visited.has(key)) throw new DocumentError("InvalidOperation", "A Word continuation has a cycle."); visited.add(key);
        await this.session.ensureChunksLoaded([chunkId]); const node = this.session.getChunk(chunkId)?.nodes.get(nodeId);
        if (!node) throw new DocumentError("AnchorNotFound", "The find paragraph was removed.");
        if (offset <= (node.text?.length ?? 0)) return { chunkId, nodeId, offset };
        offset -= node.text?.length ?? 0;
        const next = node.properties.continuationNext as unknown as { chunkId: string; nodeId: string } | undefined;
        if (!next) throw new DocumentError("RevisionConflict", "The find range is no longer in its paragraph."); chunkId = next.chunkId; nodeId = next.nodeId;
      }
    };
    const [anchor, focus] = await Promise.all([point(match.from), point(match.to)]);
    await this.canvas.jumpToNode(anchor.nodeId, anchor.chunkId); this.selection.set(anchor, focus); this.changedSelection();
    if (this.editable) { this.canvas.stage.focus(); this.input.restore(); }
  }
  get mode(): WordV3EditorMode { return this.currentMode; }
  get canComment(): boolean { const protection=this.session.getStyles().word.metadata.word?.protection; return this.currentMode === "edit" && (!protection?.enforcement || protection.edit === "none" || protection.edit === "trackedChanges" || protection.edit === "comments"); }
  get editable(): boolean { const protection=this.session.getStyles().word.metadata.word?.protection; return this.currentMode === "edit" && (!protection?.enforcement || protection.edit === "none" || protection.edit === "trackedChanges"); }
  setMode(mode: WordV3EditorMode): void {
    if (this.disposed) return;
    if (mode !== "edit" && mode !== "readonly") throw new Error("Unknown Word v3 editor mode.");
    if (this.input?.composing && mode !== this.currentMode) throw new Error("Finish IME composition before switching editor mode.");
    this.currentMode = mode; this.canvas.stage.contentEditable = this.editable ? "true" : "false";
    this.canvas.stage.setAttribute("aria-readonly", String(!this.editable)); this.canvas.stage.tabIndex = 0;
    this.canvas.element.dataset.wordV3Mode = mode;
    if (mode === "readonly") { this.pins.release("focus"); this.tableResize?.cancel(); }
    this.schedule(true);
  }
  error(error: unknown): void { this.options.onError?.(error); }
  private schedule(structure = false): void {
    if (structure) this.structureDirty = true;
    if (this.disposed || this.scheduled !== undefined) return;
    this.scheduled = this.canvas.element.ownerDocument.defaultView!.requestAnimationFrame(() => {
      this.scheduled = undefined;
      if (this.dirty.size || this.structureDirty) void this.refresh().catch(error => this.error(error)); else this.paint();
    });
  }
  changedSelection(): void {
    const generation = ++this.selectionGeneration;
    this.paint(); this.collaboration.sendPresence();
    const cancelled = (): boolean => this.disposed || generation !== this.selectionGeneration;
    void this.selection.prepareClipboard(4, cancelled).catch(error => { if (!cancelled()) this.error(error); });
  }
  private decorate(): void {
    for (const element of this.canvas.stage.querySelectorAll<HTMLElement>("p[data-node-id],h1[data-node-id],h2[data-node-id],h3[data-node-id],h4[data-node-id],h5[data-node-id],h6[data-node-id]")) {
      if (element.querySelector("[data-word-source-node]")) continue;
      const chunk = element.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId, id = element.dataset.nodeId;
      const node = chunk && id ? this.session.getChunk(chunk)?.nodes.get(id) : undefined;
      if (node?.text === "") { const span = element.ownerDocument.createElement("span"); span.dataset.wordSourceNode = node.nodeId; span.dataset.wordFrom = "0"; span.dataset.wordTo = "0"; span.append(element.ownerDocument.createTextNode("")); element.append(span); }
    }
  }
  private overlay:((ctx:CanvasRenderingContext2D,viewport:HTMLElement)=>void)|undefined;
  setSelectionOverlay(painter:((ctx:CanvasRenderingContext2D,viewport:HTMLElement)=>void)|undefined):void {this.overlay=painter;}
  repaintSelection():void {
    if(this.disposed)return;
    paintWordV3Selection(this.canvas.stage,this.selection,this.selectionLayer,this.canvas.element);
    if(this.overlay)this.overlay(this.selectionLayer.getContext("2d")!,this.canvas.element);
  }
  private paint(): void { if (!this.disposed) { this.repaintSelection(); this.annotations.paint(); this.review.paint(); this.emitState(); } }
  private paintStructure(decorated = false): void {
    if (this.disposed) return;
    this.structureDirty = false; if (!decorated) this.decorate(); this.releaseUnusedMedia(); this.collaboration.render(); this.annotations.renderStructure(); this.review.renderStructure(); this.paintTableHandles();
  }
  private paintTableHandles(): void {
    if (!this.editable) { this.resizeLayer.replaceChildren(); return; }
    // Read every table/row box before replacing the absolute handle layer.
    // Appending handles between row reads repeatedly flushes document layout.
    const handles = this.canvas.stage.ownerDocument.createDocumentFragment(), bounds = this.canvas.stage.getBoundingClientRect();
    for (const table of this.canvas.stage.querySelectorAll<HTMLElement>(".word-v3-body table[data-node-id]")) {
      const chunkId = table.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId, nodeId = table.dataset.nodeId;
      if (!chunkId || !nodeId) continue;
      const node = this.session.getChunk(chunkId)?.nodes.get(nodeId), grid = node?.properties.grid as readonly number[] | undefined; if (!grid) continue;
      const body = table.closest<HTMLElement>(".word-v3-body"), page = table.closest<HTMLElement>("[data-word-page-index]");
      if (!body || !page) continue;
      const rect = table.getBoundingClientRect(), clip = body.getBoundingClientRect(), pageIndex = Number(page.dataset.wordPageIndex);
      const top = Math.max(rect.top, clip.top), bottom = Math.min(rect.bottom, clip.bottom); if (bottom <= top) continue; let x = rect.left;
      // Auto-fit and percentage tables redistribute the authored grid.
      // Use the rendered columns, including when the first row is merged.
      const columns = table.querySelectorAll(":scope > colgroup > col");
      const boxes = columns.length === grid.length ? Array.from(columns, col => col.getBoundingClientRect()) : [];
      const measured = boxes.length > 0 && boxes.every(box => box.width > 0);
      // Persist the drag delta against the source grid. Writing the resolved
      // widths back here would also resize every untouched auto-fit column.
      for (let index = 0; index < grid.length; index++) {
        x = measured ? boxes[index]!.right : x + grid[index]! * 4 / 3 * this.canvas.displayScale;
        const handle = this.canvas.stage.ownerDocument.createElement("span"); handle.dataset.wordV3ResizeColumn = String(index); handle.dataset.wordV3ResizeTable = nodeId; handle.dataset.wordV3ResizePage = String(pageIndex);
        handle.style.cssText = `position:absolute;left:${x - bounds.left - 3}px;top:${top - bounds.top}px;width:6px;height:${Math.max(8, bottom - top)}px;cursor:col-resize;pointer-events:auto`;
        handle.addEventListener("pointerdown", event => this.tableResize.begin(event, { target: { chunkId, nodeId }, point: { chunkId, nodeId, offset: 0 }, pageIndex, axis: "column", index, widths: grid })); handles.append(handle);
      }
      for (const [index, row] of [...table.querySelectorAll<HTMLTableRowElement>("tr[data-node-id]")].entries()) {
        const rowId = row.dataset.nodeId!, rowRect = row.getBoundingClientRect(), handle = this.canvas.stage.ownerDocument.createElement("button"), height = rowRect.height * 3 / 4 / this.canvas.displayScale - getWordExactRowHeightInset(row);
        handle.type = "button"; handle.setAttribute("aria-label", `调整第 ${index + 1} 行高度`); handle.dataset.wordV3ResizeRow = rowId; handle.dataset.wordV3ResizePage = String(pageIndex);
        handle.style.cssText = `position:absolute;left:${rowRect.left - bounds.left}px;top:${Math.min(rowRect.bottom, clip.bottom) - bounds.top - 3}px;width:${rowRect.width}px;height:6px;min-height:0;border:0;padding:0;background:transparent;cursor:row-resize;pointer-events:auto`;
        handle.addEventListener("pointerdown", event => this.tableResize.begin(event, { target: { chunkId, nodeId: rowId }, point: { chunkId, nodeId, offset: 0 }, pageIndex, axis: "row", height }));
        handle.addEventListener("keydown", event => { if (!["ArrowUp", "ArrowDown"].includes(event.key)) return; event.preventDefault(); event.stopPropagation(); void this.run(() => { const current = [...this.canvas.stage.querySelectorAll<HTMLTableRowElement>("tr[data-node-id]")].find(row => row.dataset.nodeId === rowId && row.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId === chunkId), base = current ? current.getBoundingClientRect().height * .75 / this.canvas.displayScale - getWordExactRowHeightInset(current) : height; return this.session.setTableRowHeight({ chunkId, nodeId: rowId }, Math.max(1, base + (event.key === "ArrowDown" ? 1 : -1)), "exact"); }).catch(error => this.error(error)); }); handles.append(handle);
      }
    }
    this.resizeLayer.replaceChildren(handles);
  }

  private async activatePatchedMedia(): Promise<void> {
    const images = [...this.canvas.stage.querySelectorAll<HTMLImageElement>("img[data-word-asset-sha256]")];
    for (const image of images) {
      if (image.getAttribute("src")) continue;
      const sha = image.dataset.wordAssetSha256!;
      if (!this.media.has(sha)) {
        let pending = this.pendingMedia.get(sha);
        if (!pending) {
          const unpin = this.session.assetCache.pin(sha); let released = false;
          const release = (): void => { if (!released) { released = true; unpin(); } }; this.pendingMediaReleases.set(sha, release);
          pending = this.session.loadAsset(sha).then(asset => {
            if (!asset.mimeType.startsWith("image/")) throw new Error("An inserted Word image must have an image MIME type.");
            const owned = !asset.url, url = asset.url ?? URL.createObjectURL(new Blob([new Uint8Array(asset.bytes)], { type: asset.mimeType }));
            if (this.disposed) { if (owned) URL.revokeObjectURL(url); release(); return; }
            this.media.set(sha, { url, owned, release });
          }).catch(error => { release(); throw error; }).finally(() => { this.pendingMedia.delete(sha); this.pendingMediaReleases.delete(sha); });
          this.pendingMedia.set(sha, pending);
        }
        await pending;
      }
      const asset = this.media.get(sha); if (asset && image.isConnected) image.src = asset.url;
    }
    this.releaseUnusedMedia();
  }
  private releaseUnusedMedia(): void {
    if (!this.media.size) return;
    const used = new Set([...this.canvas.stage.querySelectorAll<HTMLImageElement>("img[data-word-asset-sha256]")].map(image => image.getAttribute("src")));
    for (const [sha, asset] of this.media) if (!used.has(asset.url)) { if (asset.owned) URL.revokeObjectURL(asset.url); asset.release(); this.media.delete(sha); }
  }

  refresh(): Promise<void> {
    const task = this.refreshQueue.then(async () => {
      if (this.disposed) return;
      if (this.input.composing || this.editing || this.pins.has("table-drag")) { this.paint(); return; }
      // A committed command consumes the change notification immediately.
      // Later mutations can still schedule their own frame during measurement.
      if (this.scheduled !== undefined) {
        this.canvas.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled);
        this.scheduled = undefined;
      }
      const ids = [...this.dirty], overlayOnly = this.overlayOnly;
      this.dirty.clear(); this.overlayOnly = false;
      let decorated = false;
      if (ids.length) {
        const resume = this.input.suspendSelection();
        try {
          const previousContents = new Map([...this.canvas.stage.querySelectorAll<HTMLElement>(".word-v3-page")].map(page => [page, page.firstElementChild]));
          const projectedIds = await this.canvas.invalidateChunks(ids, overlayOnly && !this.structureDirty);
          if (!projectedIds.length && !this.structureDirty) return;
          this.mapReviewSelection();
          const focus = this.selection.range?.focus;
          const moved = !this.input.composing && this.pins.refreshFocus(focus);
          if (moved) await this.canvas.syncViewport();
          // Repainting may reuse the page surface. Only unchanged inner trees
          // retain the input buffer and require reconciliation from the pool.
          const retainedPages = new Set([...previousContents].filter(([page, content]) => page.firstElementChild === content).map(([page]) => page));
          reconcileWordV3Fragments(this.canvas, projectedIds, retainedPages, this.pins.has("focus") ? focus : undefined, this.pins.focusPage);
          await this.canvas.refreshFieldsForPages(retainedPages);
          await this.activatePatchedMedia();
          this.structureDirty = true; this.decorate(); decorated = true; this.input.restore();
          // Even an unchanged lease can be many pages away after a scroll.
          // Recheck once if mounting the new viewport shifts its input again.
          for (let pass = 0; pass < 2; pass++) {
            const active = (this.canvas.stage.getRootNode() as ShadowRoot).activeElement;
            const range = this.selection.range;
            if (!this.editable || !range || this.input.composing || !(active === this.canvas.stage || this.canvas.stage.contains(active))) break;
            const restored = range.focus, boundary = wordV3DomBoundary(this.canvas.stage, restored, this.pins.focusPage);
            if (!boundary) break;
            this.pins.pin("focus", restored, wordV3DomPage(boundary.node));
            if (range.anchor.chunkId !== restored.chunkId || range.anchor.nodeId !== restored.nodeId ||
                range.anchor.offset !== restored.offset || !this.input.revealInputCaret(restored, boundary)) break;
            await this.canvas.syncViewport();
          }
          this.collaboration.sendPresence("typing");
        } finally { resume(); }
      }
      if (this.structureDirty) this.paintStructure(decorated);
      this.paint();
    });
    this.refreshQueue = task.catch(error => this.error(error)); return task;
  }
  run<T>(work: () => Promise<T>): Promise<T> {
    this.livePreview.clear();
    const task = this.operationQueue.then(async () => { if (this.disposed) throw new Error("Word v3 editor is disposed."); const resume = this.input.suspendSelection(); this.editing++;
      try { const result = await work(); this.editing--; await this.refresh(); return result; }
      catch (error) { if (this.editing) this.editing--; throw error; }
      finally { resume(); } });
    this.operationQueue = task.catch(() => {}); return task;
  }
  paste(data: WordV3PasteData | WordClipboardContent | string, mode: WordPasteMode = "keepSource"): Promise<void> { return this.run(() => this.input.paste(data, mode)); }
  private clipboardGuard(): () => void {
    const selection = this.selection.range;
    const same=(a?:WordV3Point,b?:WordV3Point):boolean=>a?.nodeId===b?.nodeId&&a?.chunkId===b?.chunkId&&a?.offset===b?.offset&&a?.side===b?.side&&a?.item?.actor===b?.item?.actor&&a?.item?.seq===b?.item?.seq;
    let changed = false;
    const off = this.session.subscribe(() => { changed = true; }); let active = true;
    const release = (): void => { if (!active) return; active = false; off(); this.clipboardGuards.delete(release); }; this.clipboardGuards.add(release);
    return () => { release(); const current=this.disposed?undefined:this.selection.range; if (this.disposed || changed || !same(selection?.anchor,current?.anchor)||!same(selection?.focus,current?.focus)) throw new DocumentError("RevisionConflict", "剪贴板操作期间文档或选区已改变。"); };
  }
  private async copyToClipboard(): Promise<void> {
    if (this.disposed || this.input.composing || !this.selection.range) throw new DocumentError("InvalidOperation", "请选择可复制的内容并完成组合输入。");
    const check = this.clipboardGuard(); let text: string;
    try {
      const parts=await this.selection.parts();
      text=parts.map((part,i)=>(i&&!part.node.properties.continuationOf?"\n":"")+part.node.text!.slice(part.from,part.to)).join("");
      await prepareWordClipboardStories(this.session,parts);
    } catch (error) { check(); throw error; } check();
    if (text.length > 32 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "剪贴板内容超过 64 MiB。");
    let content = wordV3ClipboardContent(this.session, this.selection); if (content) { const mediaGuard = this.clipboardGuard(); try { content = await authorizeWordV3ClipboardImages(this.session, content); } finally { mediaGuard(); } } this.localClipboard = { text, ...(content ? { content } : {}) };
    const document = this.canvas.element.ownerDocument, view = document.defaultView!, clipboard = view.navigator.clipboard;
    try {
      if (clipboard?.write && view.ClipboardItem) { const entries: Record<string, Blob> = { "text/plain": new Blob([text], { type: "text/plain" }) }; if (content) entries["text/html"] = new Blob([wordV3ClipboardHtml(content)], { type: "text/html" }); await clipboard.write([new view.ClipboardItem(entries)]); return; }
    } catch { /* A session buffer is still available on LAN HTTP. */ }
    const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.cssText = "position:fixed;left:-10000px;top:0"; document.body.append(textarea);
    const nativeCopy = (event: ClipboardEvent): void => { if (!event.clipboardData) return; event.clipboardData.setData("text/plain", text); if (content) event.clipboardData.setData("text/html", wordV3ClipboardHtml(content)); event.preventDefault(); };
    document.addEventListener("copy",nativeCopy);
    const resume = this.input.suspendSelection(); try { textarea.select(); document.execCommand("copy"); } finally { document.removeEventListener("copy",nativeCopy); textarea.remove(); resume(); this.canvas.stage.focus({ preventScroll: true }); this.input.restore(); }
  }
  copySelection(): Promise<void> { return this.copyToClipboard(); }
  async cutSelection(): Promise<void> {
    if (!this.editable) throw new DocumentError("InvalidOperation", "剪切需要编辑模式。");
    const check = this.clipboardGuard(); try { await this.copyToClipboard(); } catch (error) { check(); throw error; } check();
    if (!this.editable) throw new DocumentError("InvalidOperation", "剪切需要编辑模式。"); await this.run(() => this.selection.delete());
  }
  async pasteWithMode(mode: WordPasteMode): Promise<void> {
    if (!this.editable || this.disposed || this.input.composing) throw new DocumentError("InvalidOperation", "当前不能粘贴。");
    const check = this.clipboardGuard(); let data: WordV3PasteData | undefined, bytes = 0;
    try {
      const clipboard = this.canvas.element.ownerDocument.defaultView!.navigator.clipboard;
      if (clipboard?.read) {
        const items = await clipboard.read();
        const images:Blob[]=[];
        for (const item of items) {
          const raster=mode!=="plainText" && item.types.find(type=>clipboardRasterTypes.includes(type));
          if(raster) {const image=await item.getType(raster);images.push(image);bytes+=image.size;}
          for (const type of ["text/html", "text/plain"]) if (item.types.includes(type)) {
          const blob = await item.getType(type); bytes += blob.size;
          if (bytes > 64 * 1024 * 1024) throw new DocumentError("ResourceLimitExceeded", "剪贴板内容超过 64 MiB。");
          data = { ...data, [type === "text/html" ? "html" : "text"]: await blob.text() };
          }
        }
        if(images.length) data={...data,images};
      }
    } catch (error) { if (error instanceof DocumentError) { check(); throw error; } }
    check();
    if (!this.editable || this.input.composing) throw new DocumentError("InvalidOperation", "当前不能粘贴。");
    if (!data && this.localClipboard) data = { text: this.localClipboard.text, ...(this.localClipboard.content ? { content: this.localClipboard.content } : {}) };
    if (!data) throw new DocumentError("UnsupportedFeature", "浏览器不允许读取系统剪贴板，请使用 Ctrl/⌘+V。");
    await this.paste(mode === "plainText" && data.text !== undefined ? { text: data.text } : data, mode);
  }
  async pasteImage():Promise<void>{const clipboard=this.canvas.element.ownerDocument.defaultView!.navigator.clipboard;if(!clipboard?.read)throw new DocumentError("UnsupportedFeature","浏览器不允许读取图片剪贴板，请使用上传图片。");const guard=this.clipboardGuard();let image:Blob|undefined;try{for(const item of await clipboard.read())for(const type of ["image/png","image/jpeg","image/webp"])if(item.types.includes(type)){image=await item.getType(type);break;}}finally{guard();}if(!image)throw new DocumentError("InvalidOperation","剪贴板中没有 PNG/JPEG/WebP 图片。");if(image.size>16*1024*1024)throw new DocumentError("ResourceLimitExceeded","粘贴图片超过16MiB。");const bytes=new Uint8Array(await image.arrayBuffer()),point=this.selection.range?.focus;if(!point)throw new DocumentError("InvalidOperation","请先选择插入位置。");await this.commands.insertImage(point,point.offset,bytes,image.type);}
  selectInlineImage(element: HTMLImageElement): void {
    if (!this.canvas.stage.contains(element) || element.closest("[data-word-native-object]")) throw new DocumentError("InvalidOperation", "图片不是可编辑行内对象。");
    const chunkId = element.closest<HTMLElement>("[data-word-chunk-id]")?.dataset.wordChunkId, sha = element.dataset.wordAssetSha256;
    const view = chunkId ? this.session.getChunk(chunkId) : undefined;
    const span = element.closest<HTMLElement>("[data-word-source-node]");
    for (const node of view?.nodes.values() ?? []) for (const run of node.runs ?? []) if (run.embed?.kind === "img" && (!span || span.dataset.wordSourceNode === node.nodeId) && (span ? Number(span.dataset.wordFrom) === run.from : this.session.getStyles().word.assets[run.embed.source.attributes.src ?? ""]?.sha256 === sha)) {
      this.selection.set({ chunkId: chunkId!, nodeId: node.nodeId, offset: run.from }, { chunkId: chunkId!, nodeId: node.nodeId, offset: run.to }); this.changedSelection(); return;
    }
    throw new DocumentError("InvalidOperation", "无法定位图片来源。");
  }
  async idle(): Promise<void> { await this.operationQueue; await this.session.idle(); await this.refresh(); }
  async dispose(): Promise<void> {
    if (this.disposed) return; this.disposed = true; this.selectionGeneration++;
    if (this.scheduled !== undefined) this.canvas.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled);
    this.livePreview.dispose(); this.stateListeners.clear(); this.observer.disconnect(); this.selectionResize?.disconnect(); this.unsubs.splice(0).forEach(unsubscribe => unsubscribe()); this.input.dispose(); this.tableResize.dispose(); this.collaboration.dispose(); this.annotations.dispose(); this.review.dispose(); this.pins.dispose(); this.selection.clear();
    this.selectionLayer.width = 0; this.selectionLayer.height = 0; this.selectionLayer.remove(); this.resizeLayer.replaceChildren(); this.resizeLayer.remove(); for (const release of this.clipboardGuards) release(); this.clipboardGuards.clear(); this.localClipboard = undefined; this.dirty.clear(); for (const asset of this.media.values()) { if (asset.owned) URL.revokeObjectURL(asset.url); asset.release(); } this.media.clear(); for (const release of this.pendingMediaReleases.values()) release(); this.pendingMediaReleases.clear(); this.canvas.dispose();
    await this.operationQueue; await this.refreshQueue;
    if (this.options.disposeSession) await this.session.dispose();
  }
}
export function mountWordEditor(host: HTMLElement, options: WordV3EditorOptions): WordEditorController { return new WordEditorController(host, options); }
