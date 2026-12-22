import { wordNodeChunk } from "@doffi/core";
import { WordFormattingMarks } from "./formatting-marks.js";
import { DocumentError } from "@doffi/core";
import { applyWordTheme, type WordDomData } from "./chunk-dom.js";
import type { WordRevisionDisplay, WordChunkView, WordKernelSession } from "@doffi/core";
import type { FontResolution } from "../contracts.js";
import type { WordWebFont } from "../fonts.js";
import { wordPageSetup } from "../word-grid.js";
import { WordLayoutIndex, wordPx, type WordChunkSlice } from "./layout-index.js";
import { OffscreenMeasurePool } from "./measure-pool.js";
import type { WordMeasuredChunk, WordPageFragment } from "./measure-pool.js";
import { WORD_CANVAS_CSS, WordPagePainter } from "./page-dom.js";
import type { WordPaintedPage } from "./page-dom.js";

export interface WordCanvasPin { readonly id: number }
export interface MountedPageWindow { readonly startPage: number; readonly endPage: number; readonly mountedPages: readonly number[] }
export interface VirtualizedWordCanvasOptions {
  readonly reuseUnchangedSuffix?: boolean;
  readonly overscan?: number;
  /** Render one point as one screen CSS pixel at 100%, as in Word for Mac.
   * Source geometry, pagination and standalone print output stay at 96 dpi. */
  readonly macPointScale?: boolean;
  readonly fonts?: readonly WordWebFont[];
  readonly sliceBudgetMs?: number;
  readonly maxScrollHeightPx?: number;
  readonly onSlice?: (durationMs: number) => void;
  readonly onUnitStart?: (chunkId: string) => void;
  readonly onUnitEnd?: (chunkId: string) => void;
  readonly onError?: (error: unknown) => void;
  /** A view-only layout change invalidates DOM endpoints, never source anchors. */
  readonly onLayoutChange?: () => void;
  /** Notify status controls once the background page estimates settle. */
  readonly onPaginationComplete?: () => void;
  readonly background?: boolean;
}
interface Mounted { page: WordPaintedPage; slices: readonly WordChunkSlice[]; fragments: readonly WordPageFragment[]; signature: string; nodeCount: number }
interface Pin {
  readonly chunkId?: string; readonly nodeId?: string; readonly pageIndex?: number;
  readonly start?: number; readonly end?: number; readonly owner?: Pin;
  resolved?: { version: number; measured: WordMeasuredChunk | undefined; page: number };
}
/** The scroll extent is data. Only page fragments inside the bidirectional
 * window (plus explicit pins) become live DOM. The measurement pool is a sibling
 * of the stage and is emptied after every bounded unit. */
export class VirtualizedWordCanvas {
  readonly element: HTMLElement;
  readonly stage: HTMLElement;
  private currentLayout: WordLayoutIndex;
  private currentPool: OffscreenMeasurePool;
  get layout(): WordLayoutIndex { return this.currentLayout; }
  get measurePool(): OffscreenMeasurePool { return this.currentPool; }
  readonly ready: Promise<void>;
  readonly overscan: number;
  private readonly root: ShadowRoot;
  private readonly themeStyle: HTMLStyleElement;
  private appliedThemeCss: string;
  private styleWord: unknown;
  private readonly formattingMarks: WordFormattingMarks;
  get showFormattingMarks(): boolean { return this.formattingMarks.visible; }
  async setShowFormattingMarks(visible: boolean): Promise<void> {
    if (visible === this.showFormattingMarks) return;
    this.element.toggleAttribute("data-doffi-show-marks", visible); this.formattingMarks.setVisible(visible);
    const affected = this.measurePool.hiddenTextChunkIds;
    if (affected.length) { this.measurePool.clearStyleCaches(affected); await this.invalidateChunks(affected); }
  }
  private reviewMode: WordRevisionDisplay = "all";
  get revisionDisplay():WordRevisionDisplay {return this.reviewMode;}
  async setRevisionDisplay(mode: WordRevisionDisplay):Promise<void>{
    if(!["all","none","original","simple"].includes(mode))throw new DocumentError("InvalidOperation","Unknown revision display.");
    if(this.disposed)throw new DocumentError("OperationCancelled","Canvas disposed.");
    if(mode===this.reviewMode)return;
    this.reviewMode=mode;
    this.stage.dataset.wordRevisionDisplay=mode;
    const owners=new Set(Object.values(this.session.getStyles().word.revisionChunks).flat());
    for(const id of this.session.loadedChunkIds){
      if(this.session.getChunk(id)?.records.some(record=>record.field==="revisions"))owners.add(id);
    }
    if(!owners.size)return;
    const affected=[...owners];
    this.measurePool.clearStyleCaches(affected);
    for(const id of affected)this.adoptedSources.delete(id);
    await this.invalidateChunks(affected);
  }
  private painter: WordPagePainter;
  private readonly measureHost: HTMLElement;
  private mode: "pages" | "draft" | "continuous" = "pages";
  get layoutMode(): "pages" | "draft" | "continuous" { return this.mode; }
  private changingLayout = false;
  private layoutDirty = false;
  private layoutWork: Promise<void> | undefined;
  private layoutHeld = false;
  private layoutRequest: number | undefined;
  holdLayoutChanges(held: boolean): void { this.layoutHeld = held; if (!held && (this.layoutDirty || this.mode === "draft")) this.scheduleLayoutRebuild(); }
  private metadataLayout: ReturnType<WordKernelSession["getStyles"]>["word"]["metadata"];
  private readonly mounted = new Map<number, Mounted>();
  private mountedNodeCount = 0;
  private readonly invalidatingChunks = new Map<string, number>();
  private readonly adoptedSources = new Map<string, WordChunkView>();
  private measureReservations = 0;
  private reservedStageNodes = Infinity;
  private readonly navigationChunks = new Set<string>();
  private readonly pins = new Map<WordCanvasPin, Pin>();
  private pinSequence = 0;
  private disposed = false;
  private scheduled: number | undefined;
  private rendering = false;
  private rerender = false;
  private paintVersion = 0;
  private navigationSequence = 0;
  private clampedJump?: { page: number; top: number; sequence: number } | undefined;
  /** A tall viewport can hit the scroll limit before the requested sheet
   * reaches the top. Keep that visible target until the reader scrolls. */
  get clampedPageIndex(): number | undefined {
    const jump = this.clampedJump;
    if (jump && jump.sequence === this.navigationSequence && jump.top === this.element.scrollTop &&
        jump.page < this.layout.pageCount()) return jump.page;
    return undefined;
  }
  private scale = 1;
  private userZoom = 1;
  get zoom(): number { return this.userZoom; }
  /** Ratio of screen distances to the untransformed layout coordinates. */
  get displayScale(): number { return this.userZoom * (this.options.macPointScale ? .75 : 1); }
  private applyScreenMetrics(): void {
    if (!this.stage.hasAttribute("data-word-mac-screen")) return;
    this.stage.style.setProperty("--sdk-word-pixel", String(1 / this.displayScale));
    this.stage.toggleAttribute("data-word-scaled-down", this.displayScale < 1);
  }
  async setZoom(zoom: number): Promise<void> {
    if (!Number.isFinite(zoom) || zoom < .25 || zoom > 4) throw new DocumentError("InvalidOperation", "Word zoom must be between .25 and 4.");
    if (zoom === this.userZoom) return;
    const clamped = this.clampedPageIndex;
    const top = this.element.scrollTop / this.scale;
    this.clampedJump = undefined;
    // The page transform scales CSS strokes as well as glyphs. Word keeps
    // part of a synthetic bold edge at screen-pixel thickness across zooms.
    this.userZoom = zoom;
    this.applyScreenMetrics(); this.extent(); this.element.scrollTop = top * this.scale;
    if (this.mode === "draft") { await this.rebuildLayout(); return; }
    for (const mounted of this.mounted.values()) this.scalePage(mounted.page.element);
    if (clamped !== undefined) this.alignPage(clamped);
    await this.syncViewport();
  }
  private scalePage(element: HTMLElement): void {
    const transform = this.displayScale === 1 ? "" : `scale(${this.displayScale})`;
    if (element.style.transform !== transform) { element.style.transform = transform; element.style.transformOrigin = this.displayScale === 1 ? "" : "top left"; }
  }
  /** Reconcile retained input trees before repainting their derived labels. */
  async refreshFieldsForPages(pages: ReadonlySet<HTMLElement>): Promise<void> {
    if (this.disposed) return;
    // Reconciliation can retain an old input surface until its replacement is
    // painted. A shrinking layout has no field context for that former page.
    for (const [index, mounted] of this.mounted) if (index < this.layout.pageCount() && pages.has(mounted.page.element)) await this.painter.fields(mounted.page.element, this.layout.page(index));
  }
  private resolveReady!: () => void;
  private rejectReady!: (error: unknown) => void;
  private readyDone = false;
  private observer: ResizeObserver | undefined;
  private readonly releaseReadPins: () => void;
  private readonly releasedPaint = new Set<string>();
  private backgroundCursor = 0;
  private backgroundTimer: number | undefined;
  private measuringAll = 0;
  private sweepScrollDelta = 0;
  constructor(host: HTMLElement, readonly session: WordKernelSession, readonly options: VirtualizedWordCanvasOptions = {}) {
    this.overscan = options.overscan ?? 4;
    if (!Number.isInteger(this.overscan) || this.overscan < 4 || this.overscan > 8) throw new DocumentError("InvalidOperation", "Word overscan must be in [4, 8].");
    const document = host.ownerDocument;
    this.element = document.createElement("div"); this.element.dataset.doffiWordCanvas = "";
    this.element.style.cssText = "height:100%;overflow:auto;position:relative;background:#e8ebef;overflow-anchor:none";
    this.root = this.element.attachShadow({ mode: "open" });
    const sheet = document.createElement("style"); sheet.textContent = WORD_CANVAS_CSS;
    const theme = this.themeStyle = document.createElement("style"); theme.dataset.sdkSourceStyles = ""; applyWordTheme(theme, session.getStyles()); this.appliedThemeCss = session.getStyles().themeCss;
    this.stage = document.createElement("div"); this.stage.className = "doffi-word-stage";
    if (document.defaultView?.navigator.platform.startsWith("Mac")) this.stage.dataset.wordMacScreen = "";
    if (options.macPointScale) {
      this.stage.dataset.wordMacPointScale = "";
      this.applyScreenMetrics();
    }
    this.root.append(sheet, theme, this.stage); host.append(this.element);
    this.styleWord = session.getStyles().word.metadata.word;
    this.formattingMarks = new WordFormattingMarks(this.stage);
    this.currentLayout = new WordLayoutIndex(session.getStyles().word);
    this.metadataLayout = session.getStyles().word.metadata;
    this.ready = new Promise<void>((resolve, reject) => { this.resolveReady = resolve; this.rejectReady = reject; });
    // A separate host within the same shadow tree shares exactly the same CSS.
    this.measureHost = document.createElement("div"); this.measureHost.style.position = "absolute"; this.root.append(this.measureHost);
    this.currentPool = this.createMeasurePool();
    this.releaseReadPins = session.protectReadChunks?.(() => {
      const retained = this.measurePool.protectedSources();
      // Keep the actual painted band as well as the incoming one. During
      // reflow a pinned surface can still belong to the previous layout.
      for (const id of this.retainedChunks(this.wanted(false))) retained.add(id);
      for (const { slices } of this.mounted.values()) for (const slice of slices) retained.add(slice.chunkId);
      return retained;
    }) ?? (() => {});
    this.painter = new WordPagePainter(session, this.layout, this.measurePool, options.fonts);
    this.element.addEventListener("scroll", this.onScroll, { passive: true });
    const Resize = document.defaultView!.ResizeObserver;
    if (Resize) { this.observer = new Resize(() => {
      if (this.mode === "draft" && Math.abs((this.layout.view.draftWidthPx ?? 0) - this.draftWidth()) > .5) this.scheduleLayoutRebuild();
      else this.schedule();
    }); this.observer.observe(this.element); }
    this.extent(); this.schedule();
  }
  private createMeasurePool(): OffscreenMeasurePool {
    const options = this.options;
    const pool = new OffscreenMeasurePool(this.measureHost, this.session, this.layout, {
      revisionDisplay:()=>this.reviewMode,
      ...(options.reuseUnchangedSuffix === undefined ? {} : { reuseUnchangedSuffix: options.reuseUnchangedSuffix }),
      ...(options.fonts ? { fonts: options.fonts } : {}), ...(options.sliceBudgetMs ? { sliceBudgetMs: options.sliceBudgetMs } : {}), ...(options.onSlice ? { onSlice: options.onSlice } : {}),
      ...(options.onUnitStart ? { onUnitStart: options.onUnitStart } : {}), ...(options.onUnitEnd ? { onUnitEnd: options.onUnitEnd } : {}),
      onProgress: result => { if (this.currentPool === pool && !this.invalidatingChunks.has(result.chunkId)) this.schedule(); }, onMeasured: result => { if (this.currentPool === pool) this.measured(result); },
    });
    return pool;
  }
  private draftWidth(): number { return Math.max(1, this.element.clientWidth / this.displayScale); }
  private scheduleLayoutRebuild(): void {
    if (this.disposed || this.layoutHeld || this.layoutRequest !== undefined) return;
    this.layoutRequest = this.element.ownerDocument.defaultView!.requestAnimationFrame(() => {
      this.layoutRequest = undefined;
      if (this.disposed || this.layoutHeld || !this.layoutDirty && (this.mode !== "draft" || Math.abs((this.layout.view.draftWidthPx ?? 0) - this.draftWidth()) <= .5)) return;
      if (this.changingLayout || this.invalidatingChunks.size || this.measureReservations || this.measuringAll) { this.scheduleLayoutRebuild(); return; }
      void this.rebuildLayout().catch(error => this.error(error));
    });
  }
  async setLayoutMode(mode: "pages" | "draft" | "continuous"): Promise<void> {
    if (mode !== "pages" && mode !== "draft" && mode !== "continuous") throw new DocumentError("InvalidOperation", "Unknown Word layout mode.");
    if (this.disposed) throw new DocumentError("OperationCancelled", "Canvas disposed.");
    if (this.mode === mode) return;
    if (this.measureReservations || this.measuringAll || this.changingLayout || this.invalidatingChunks.size) throw new DocumentError("InvalidOperation", "Finish the current Word measurement before switching layout.");
    this.mode = mode; await this.rebuildLayout();
  }
  private rebuildLayout(): Promise<void> {
    if (this.disposed) return Promise.resolve();
    this.layoutDirty = true;
    if (this.layoutHeld) return Promise.resolve();
    if (this.layoutWork) return this.layoutWork;
    const work = async (): Promise<void> => {
      do { this.layoutDirty = false; await this.rebuildLayoutOnce(); } while (this.layoutDirty && !this.disposed && !this.layoutHeld);
    };
    this.layoutWork = work().finally(() => { this.layoutWork = undefined; });
    return this.layoutWork;
  }
  private async waitForPaint(): Promise<void> {
    while (this.rendering) await new Promise<void>(yes => this.element.ownerDocument.defaultView!.requestAnimationFrame(() => yes()));
  }
  private async rebuildLayoutOnce(): Promise<void> {
    if (this.disposed) return;
    this.changingLayout = true;
    this.paintVersion++;
    try {
      if (this.rendering) await this.waitForPaint();
      if (this.layoutHeld) { this.layoutDirty = true; return; }
      const visible = this.layout.page(this.layout.pageAtScrollY(this.element.scrollTop / this.scale)), anchor = visible.chunkSlices[0]?.chunkId;
      this.navigationSequence++; this.navigationChunks.clear(); this.invalidatingChunks.clear(); this.adoptedSources.clear(); this.pins.clear();
      // An inserted or removed section changes physical group membership.
      // Retain unrelated measured sources across the index replacement.
      const shared = this.session.getStyles().word, previous = this.layout.shared;
      const reusable: WordMeasuredChunk[] = [];
      if (this.mode === "pages" && !this.layout.draft && previous.metadata.sections !== shared.metadata.sections &&
          previous.metadata.pageSetup === shared.metadata.pageSetup) {
        const boundaries = new Set([...(previous.sectionStarts ?? []), ...(shared.sectionStarts ?? [])].map(start=>start.chunkId));
        for (const descriptor of shared.chunks) {
          if (descriptor.sectionIndex === undefined || boundaries.has(descriptor.chunkId) || !this.layout.hasChunk(descriptor.chunkId)) continue;
          const old = this.layout.descriptor(descriptor.chunkId), result = this.measurePool.get(descriptor.chunkId);
          if (result && !result.metrics.estimated && previous.metadata.sections[old.sectionIndex!] === shared.metadata.sections[descriptor.sectionIndex])
            reusable.push(result);
        }
      }
      // Discarding a layout abandons its paint cache before normal LRU
      // eviction. Hand the outgoing sources back after the new window is
      // protected, including batches below the normal eight-chunk cutoff.
      const outgoing = this.measurePool.protectedSources();
      for (const id of this.releasedPaint) outgoing.add(id);
      this.releasedPaint.clear();
      this.measurePool.dispose(); this.painter.dispose(); for (const index of this.mounted.keys()) this.unmount(index);
      this.metadataLayout = shared.metadata;
      this.currentLayout = new WordLayoutIndex(shared, this.mode === "draft" ? { draftWidthPx: this.draftWidth() } : { continuous: this.mode === "continuous" });
      this.stage.dataset.wordLayoutMode = this.mode;
      this.currentPool = this.createMeasurePool(); this.painter = new WordPagePainter(this.session, this.layout, this.measurePool, this.options.fonts);
      for (const result of reusable) {
        this.layout.updateChunkMetrics(result.chunkId,result.metrics);
        this.measurePool.seedMeasuredChunk(result);
      }
      this.backgroundCursor = 0; this.extent();
      if (anchor && this.layout.chunkIds.includes(anchor)) { await this.measurePool.request(anchor, "viewport"); this.element.scrollTop = this.layout.chunkTop(anchor) * this.scale; }
      await this.syncViewport(); this.background(); this.options.onLayoutChange?.();
      if (outgoing.size) void this.session.releaseReadChunks?.([...outgoing]).catch(error => this.error(error));
    } finally { this.changingLayout = false; }
  }
  private onScroll = (): void => {
    if (this.clampedJump && this.clampedJump.top !== this.element.scrollTop) this.clampedJump = undefined;
    this.sweepScrollDelta = 0;
    this.schedule();
  };
  private visibleInputPin(top: number): Pin | undefined {
    if (this.mode !== "pages" || this.layoutHeld || this.measuringAll || this.navigationChunks.size) return;
    for (const { owner } of this.pins.values()) {
      if (!owner?.chunkId) continue;
      const page = owner.resolved?.page ?? owner.pageIndex!;
      if (page >= this.layout.pageAtScrollY(top) && page <= this.layout.pageAtScrollY(top + this.element.clientHeight / this.displayScale)) return owner;
    }
    return;
  }
  private inputTop(pin: Pin): number | undefined {
    const id = pin.chunkId!, metrics = this.layout.getChunk(id);
    const block = metrics.blocks.find(item => item.blockId === pin.nodeId);
    if (!block || metrics.estimated || metrics.startInsetPx === undefined) return;
    // Until a shifted chunk remeasures, its old first-page inset is still
    // baked into the mounted fragments. Follow the same block across both
    // the initial page shift and the later fractional inset correction.
    return this.layout.scrollTopForPage(this.layout.firstPageForChunk(id)) + metrics.startInsetPx + block.relTopPx;
  }
  private measured(result: WordMeasuredChunk): void {
    if (this.disposed) return;
    const top = this.element.scrollTop / this.scale + this.sweepScrollDelta;
    // A partial fragment can already be visible beyond its chunk's estimated
    // end. Anchoring to the next estimated chunk would scroll the caret by the
    // entire newly measured suffix. Use the actual visible block instead.
    const input = this.visibleInputPin(top);
    const previous = input && this.inputTop(input);
    const update = this.layout.updateChunkMetrics(result.chunkId, result.metrics, input?.chunkId === result.chunkId ? undefined : top);
    const current = previous !== undefined && input ? this.inputTop(input) : undefined;
    const delta = previous !== undefined && current !== undefined ? current - previous : update.scrollDeltaPx;
    // The explicit ordered sweep publishes one settled viewport. Repainting
    // every changing global prefix needlessly rebuilds identical tail DOM.
    // Scroll events still request an interactive window during the sweep.
    if (this.measuringAll) { this.sweepScrollDelta += delta; return; }
    this.extent(); if (delta) this.element.scrollTop = (top + delta) * this.scale;
    const retained = this.retainedChunks();
    this.measurePool.retainWindow(retained);
    if (!this.measureReservations && !this.invalidatingChunks.size) {
      for (const id of this.measurePool.releasePaintCache(retained)) this.releasedPaint.add(id);
      if (this.releasedPaint.size >= 8) {
        const ids = [...this.releasedPaint]; this.releasedPaint.clear();
        void this.session.releaseReadChunks?.(ids).catch(error => this.error(error));
      }
    }
    this.schedule();
  }
  private extent(): void {
    const height = this.layout.totalHeightPx(), cap = this.options.maxScrollHeightPx ?? 16_000_000;
    if (!(cap > 0 && Number.isFinite(cap))) throw new DocumentError("InvalidOperation", "Invalid maximum scroll height.");
    this.scale = height * this.displayScale > cap ? cap / height : this.displayScale;
    const metadata = this.session.getStyles().word.metadata;
    const paper = this.mode === "continuous" ? wordPageSetup(metadata.sections[0]!, metadata.pageSetup) : undefined;
    const width = paper ? wordPx(paper.width) : this.layout.view.draftWidthPx ??
      Math.max(1, ...metadata.sections.map(s => wordPx((s.pageSetup ?? metadata.pageSetup).width)));
    this.stage.style.width = width * this.displayScale + "px";
    this.stage.style.height = Math.min(cap, height * this.displayScale) + "px";
    if (paper) {
      // Outer margins belong to the flow once, never to each virtual band.
      this.stage.style.boxSizing = "content-box";
      this.stage.style.borderTop = wordPx(paper.margins.top) * this.displayScale + "px solid white";
      this.stage.style.borderBottom = wordPx(paper.margins.bottom) * this.displayScale + "px solid white";
      this.stage.style.overflow = "clip";
    } else if (this.stage.style.borderTop) {
      this.stage.style.boxSizing = this.stage.style.borderTop = this.stage.style.borderBottom = this.stage.style.overflow = "";
    }
  }
  private schedule(): void {
    if (this.disposed) return;
    if (this.rendering) { this.rerender = true; return; }
    if (this.scheduled !== undefined) return;
    this.scheduled = this.element.ownerDocument.defaultView!.requestAnimationFrame(() => { this.scheduled = undefined; void this.syncViewport().catch(error => this.error(error)); });
  }
  private error(error: unknown): void { if (this.disposed) return; if (!this.readyDone) { this.readyDone = true; this.rejectReady(error); } this.options.onError?.(error); }
  window(): MountedPageWindow {
    const start = this.layout.pageAtScrollY(this.element.scrollTop / this.scale), end = this.layout.pageAtScrollY(this.element.scrollTop / this.scale + this.element.clientHeight / this.displayScale);
    return { startPage: Math.max(0, start - this.overscan), endPage: Math.min(this.layout.pageCount() - 1, end + this.overscan), mountedPages: [...this.mounted.keys()].sort((a, b) => a - b) };
  }
  /** A page ordinal can outlive its paragraph while measurements settle.
   * Prefer the old fragment when both sides of a split own the same caret. */
  fragmentPage(chunkId: string, nodeId: string, preferred: number, offset?: number): number {
    const valid = (page: number): boolean => Number.isSafeInteger(page) && page >= 0 && page < this.layout.pageCount()
      && this.layout.page(page).chunkSlices.some(slice => slice.chunkId === chunkId);
    const first = this.layout.firstPageForChunk(chunkId), measured = this.measurePool.get(chunkId);
    const block = this.layout.getChunk(chunkId).blocks.find(item => item.blockId === nodeId);
    if (measured && !measured.metrics.estimated) {
      const matches = (data: WordDomData): boolean =>
        (offset === undefined && data.attrs["data-node-id"] === nodeId) ||
        (data.attrs["data-word-source-node"] === nodeId && (offset === undefined ||
          Number(data.attrs["data-word-from"]) <= offset && Number(data.attrs["data-word-to"]) >= offset)) ||
        data.children.some(child => typeof child !== "string" && matches(child));
      const owns = (f: WordPageFragment): boolean => {
        if (f.blockId === nodeId && (offset === undefined || block && block.startPage === block.endPage)) return true;
        return (!block || f.blockId === nodeId) && matches(f.data);
      };
      if (measured.fragments.some(f => first + f.page === preferred && owns(f)) && valid(preferred)) return preferred;
      const fragment = measured.fragments.find(owns);
      if (fragment && valid(first + fragment.page)) return first + fragment.page;
    }
    if (valid(preferred)) return preferred;
    return this.layout.pageForChunkOffset(chunkId, block?.startPage ?? 0);
  }
  private pinnedPage(pin: Pin): number {
    if (this.layoutHeld) return pin.pageIndex!;
    const version = this.layout.version, measured = this.measurePool.get(pin.chunkId!);
    if (pin.resolved?.version !== version || pin.resolved.measured !== measured) {
      pin.resolved = { version, measured, page: this.fragmentPage(pin.chunkId!, pin.nodeId!, pin.pageIndex!) };
    }
    return pin.resolved.page;
  }
  private protectedPage(index: number, mounted: Mounted): boolean {
    for (const pin of this.pins.values()) {
      if (pin.chunkId && (pin.pageIndex === undefined || this.pinnedPage(pin) === index) && mounted.page.element.querySelector('[data-word-chunk-id="' + CSS.escape(pin.chunkId) + '"] [data-node-id="' + CSS.escape(pin.nodeId!) + '"]')) return true;
      // The editor's buffer keeps neighbors mounted, not frozen. An explicit
      // host range, an auxiliary story or a live IME retains its original DOM.
      if (pin.start !== undefined && (!pin.owner || this.layoutHeld) && index >= pin.start && index <= pin.end!) return true;
    }
    return false;
  }
  private addPinnedPages(pages: Set<number>): void {
    for (const pin of this.pins.values()) {
      if (pin.chunkId) {
        if (pin.pageIndex !== undefined) { pages.add(this.pinnedPage(pin)); continue; }
        const metrics = this.layout.getChunk(pin.chunkId), block = metrics.blocks.find(b => b.blockId === pin.nodeId), first = this.layout.firstPageForChunk(pin.chunkId);
        for (let i = first + (block?.startPage ?? 0); i <= first + (block?.endPage ?? Math.max(0, metrics.pageCount - 1)); i++) pages.add(i);
      } else if (!pin.owner || this.pinnedPage(pin.owner) === pin.owner.pageIndex) {
        for (let i = pin.start!; i <= pin.end!; i++) pages.add(i);
      }
    }
  }
  private wanted(checkMounted = true): Set<number> {
    const window = this.window(), wanted = new Set<number>();
    const first = this.measureReservations ? this.layout.pageAtScrollY(this.element.scrollTop / this.scale) : window.startPage;
    const last = this.measureReservations ? this.layout.pageAtScrollY(this.element.scrollTop / this.scale + this.element.clientHeight / this.displayScale) : window.endPage;
    for (let i = first; i <= last; i++) wanted.add(i);
    this.addPinnedPages(wanted);
    if (checkMounted) for (const [index, mounted] of this.mounted) if (this.protectedPage(index, mounted)) wanted.add(index);
    return wanted;
  }
  private retainedChunks(wanted: ReadonlySet<number> = this.wanted()): Set<string> {
    // A refresh awaits every previously active dirty chunk, including chunks
    // that become empty or move outside the window after a prefix reflow.
    // Their lifetime belongs to that transaction, not the new viewport.
    const needed = new Set([...this.navigationChunks, ...this.invalidatingChunks.keys()]);
    for (const page of wanted) if (page < this.layout.pageCount()) for (const slice of this.layout.page(page).chunkSlices) needed.add(slice.chunkId);
    return needed;
  }
  private unmount(index: number): void {
    const mounted = this.mounted.get(index); if (!mounted) return;
    this.mountedNodeCount -= mounted.nodeCount; mounted.page.dispose(); this.mounted.delete(index);
  }
  private requiredPages(): Set<number> {
    const required = new Set<number>(), start = this.layout.pageAtScrollY(this.element.scrollTop / this.scale), end = this.layout.pageAtScrollY(this.element.scrollTop / this.scale + this.element.clientHeight / this.displayScale);
    for (let i = start; i <= end; i++) required.add(i);
    this.addPinnedPages(required);
    for (const [index, mounted] of this.mounted) if (this.protectedPage(index, mounted)) required.add(index);
    return required;
  }
  async syncViewport(): Promise<void> {
    if (this.disposed) return;
    if (this.rendering) { this.rerender = true; return; }
    // An explicit sync also covers work already queued for the next frame.
    if (this.scheduled !== undefined) {
      this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.scheduled);
      this.scheduled = undefined;
    }
    this.rendering = true;
    const version = this.paintVersion;
    try {
      const wanted = this.wanted(), required = this.requiredPages(), skipped = new Set<number>();
      const start = this.layout.pageAtScrollY(this.element.scrollTop / this.scale), end = this.layout.pageAtScrollY(this.element.scrollTop / this.scale + this.element.clientHeight / this.displayScale);
      const distance = (i: number): number => Math.max(start - i, i - end, 0);
      this.measurePool.retainWindow(this.retainedChunks(wanted));
      // Drop whole pages first, including body, stories, decorations and URLs.
      for (const i of this.mounted.keys()) if (!wanted.has(i)) this.unmount(i);
      // Required pages win the budget, followed by the closest overscan pages.
      for (const i of [...wanted].sort((a, b) => Number(required.has(b)) - Number(required.has(a)) || distance(a) - distance(b) || a - b)) {
        if (skipped.has(i)) continue;
        if (this.disposed) break;
        if (i >= this.layout.pageCount()) continue;
        const band = this.layout.page(i);
        // An explicit edit refresh awaits complete measurements. Keep its old
        // mounted fragment intact while bounded units publish partial data;
        // the final sync replaces it once, rather than painting every prefix.
        const refreshing = this.mounted.get(i);
        if (refreshing && band.chunkSlices.some(slice => this.invalidatingChunks.has(slice.chunkId))) {
          refreshing.page.element.style.top = this.pagePhysicalTop(band.rect.y) + "px";
          continue;
        }
        for (const slice of band.chunkSlices) {
          const priority = i >= this.layout.pageAtScrollY(this.element.scrollTop / this.scale) && i <= this.layout.pageAtScrollY(this.element.scrollTop / this.scale + this.element.clientHeight / this.displayScale) ? "viewport" : "nearby";
          if (this.navigationChunks.size && !this.navigationChunks.has(slice.chunkId) || this.invalidatingChunks.size && !this.invalidatingChunks.has(slice.chunkId)) continue;
          // An ordered sweep will revisit each cached chunk with its final
          // prefix. Do not repeatedly remeasure the tail on every prefix edit.
          if (this.measuringAll && this.measurePool.get(slice.chunkId)?.metrics.estimated === false) continue;
          void this.measurePool.request(slice.chunkId, priority).catch(error => { if (!(error instanceof DocumentError && error.code === "OperationCancelled")) this.error(error); });
        }
        // The index also lists estimated slices which the page painter skips.
        // Pin only sources contributing to this paint. During a long reflow
        // the previous band may otherwise hold whole batches of unseen text.
        const paintedSlices: WordChunkSlice[] = [];
        const fragments = band.chunkSlices.flatMap(slice => {
          const measured = this.measurePool.get(slice.chunkId);
          if (!measured) return [];
          paintedSlices.push(slice);
          return measured.fragments.filter(f => f.page === i - this.layout.firstPageForChunk(slice.chunkId));
        });
        const signature = band.sectionIndex + ":" + band.rect.y + ":" + band.chunkSlices.map(s => s.chunkId + ":" + s.offsetPx + (this.layout.descriptor(s.chunkId).tableRows ? ":" + this.layout.getChunk(s.chunkId).heightPx : "")).join("|");
        const protectedMount = this.mounted.get(i);
        if (protectedMount && this.protectedPage(i, protectedMount)) {
          // Native editing can change a pinned surface between paints.
          // Reuse its remaining capacity across suffix, story and field work.
          const surface = protectedMount.page.element;
          const remaining = 7999 - this.root.querySelectorAll("*").length;
          let pageNodes = surface.querySelectorAll("*").length;
          const maxPageNodes = Math.max(0, remaining + pageNodes);
          if (this.layout.draft && !this.layoutHeld && !this.invalidatingChunks.size &&
              (fragments.length !== protectedMount.fragments.length || fragments.some((f,j)=> f !== protectedMount.fragments[j]))) {
            const available = Math.min(this.reservedStageNodes - this.mountedNodeCount, remaining);
            if (this.painter.refinePinnedFlow(surface, band, available)) {
              protectedMount.slices = paintedSlices;
              protectedMount.fragments = fragments;
              // After the input lease ends repaint from the canonical flow.
              protectedMount.signature = "";
              pageNodes = surface.querySelectorAll("*").length;
              void protectedMount.page.activate().catch(error => this.error(error));
            }
          } else if (fragments.length > protectedMount.fragments.length && protectedMount.fragments.every((f, j) => f === fragments[j])) {
            const available = Math.min(this.reservedStageNodes - this.mountedNodeCount, remaining);
            if (this.painter.appendFragments(protectedMount.page, band, fragments.slice(protectedMount.fragments.length), available)) {
              protectedMount.slices = paintedSlices;
              protectedMount.fragments = fragments;
              pageNodes = surface.querySelectorAll("*").length;
              void protectedMount.page.activate().catch(error => this.error(error));
            }
          }
          protectedMount.page.element.style.top = this.pagePhysicalTop(band.rect.y) + "px";
          if (!this.layoutHeld && await this.painter.refreshStories(surface, band, maxPageNodes - pageNodes))
            void protectedMount.page.activate().catch(error => this.error(error));
          if (version !== this.paintVersion) { this.rerender = true; break; }
          await this.painter.fields(surface, band, maxPageNodes);
          const nodeCount = surface.querySelectorAll("*").length + 1;
          this.mountedNodeCount += nodeCount - protectedMount.nodeCount; protectedMount.nodeCount = nodeCount;
          continue;
        }
        let mounted = this.mounted.get(i);
        if (!mounted || signature !== mounted.signature || mounted.fragments.length !== fragments.length || fragments.some((f, j) => f !== mounted!.fragments[j])) {
          const page = await this.painter.page(this.element.ownerDocument, band);
          if (version !== this.paintVersion) { page.dispose(); this.rerender = true; break; }
          if (this.disposed || !this.wanted().has(i)) { page.dispose(); continue; }
          const liveRequired = this.requiredPages();
          const nodeCount = page.element.querySelectorAll("*").length + 1, oldNodes = mounted?.nodeCount ?? 0;
          const otherNodes = this.root.querySelectorAll("*").length + 1 - this.mountedNodeCount;
          const maxStageNodes = Math.min(this.reservedStageNodes, 7999 - otherNodes);
          for (const index of [...this.mounted.keys()].filter(index => index !== i && !liveRequired.has(index)).sort((a, b) => distance(b) - distance(a))) {
            if (this.mountedNodeCount - oldNodes + nodeCount <= maxStageNodes) break;
            // The detached candidate participates in distance ordering too.
            if (!liveRequired.has(i) && distance(i) >= distance(index)) break;
            this.unmount(index); skipped.add(index);
          }
          if (this.mountedNodeCount - oldNodes + nodeCount > maxStageNodes) {
            page.dispose();
            if (liveRequired.has(i)) throw new DocumentError("ResourceLimitExceeded", "Visible and explicitly pinned Word pages exceed the 8,000-node budget.");
            skipped.add(i); continue;
          }
          if (mounted) {
            const surface = mounted.page.element; mounted.page.dispose(false); page.reuseSurface(surface); this.mountedNodeCount -= mounted.nodeCount;
          } else this.stage.append(page.element);
          this.scalePage(page.element); this.mountedNodeCount += nodeCount;
          mounted = { page, slices: paintedSlices, fragments, signature, nodeCount }; this.mounted.set(i, mounted);
          void page.activate().catch(error => this.error(error));
        } else await this.painter.fields(mounted.page.element, band);
        mounted.page.element.style.top = this.pagePhysicalTop(band.rect.y) + "px";
      }
      this.formattingMarks.paint();
      const visible = this.layout.pageAtScrollY(this.element.scrollTop / this.scale), current = this.mounted.get(visible);
      const blankResolved = this.layout.page(visible).chunkSlices.every(slice => this.measurePool.get(slice.chunkId)?.metrics.estimated === false);
      if (!this.readyDone && current && (current.fragments.length || blankResolved)) { this.readyDone = true; this.resolveReady(); this.background(); }
    } catch (error) {
      // An edit/navigation can replace the measurement awaited by this paint.
      // Only that obsolete paint is retried; public measurement/navigation
      // requests keep their cancellation, and current failures still surface.
      if (error instanceof DocumentError && error.code === "OperationCancelled" && version !== this.paintVersion) this.rerender = true;
      else throw error;
    } finally { this.rendering = false; if (this.rerender) { this.rerender = false; this.schedule(); } }
  }
  private pagePhysicalTop(logicalY: number): number {
    // Preserve local page geometry even when the scroll range is compressed.
    const scroll = this.element.scrollTop; return (logicalY - scroll / this.scale) * this.displayScale + scroll;
  }
  private background(): void {
    if (this.options.background === false || this.disposed || this.backgroundTimer !== undefined) return;
    this.backgroundTimer = this.element.ownerDocument.defaultView!.setTimeout(() => {
      this.backgroundTimer = undefined;
      if (this.disposed) return;
      const pool = this.measurePool, id = this.layout.chunkIds[this.backgroundCursor];
      if (!id) { this.options.onPaginationComplete?.(); return; }
      void pool.request(id, "background").then(() => {
        if (this.measurePool !== pool || this.disposed) return;
        this.backgroundCursor++;
        this.background();
      }, error => {
        if (!(error instanceof DocumentError && error.code === "OperationCancelled")) this.error(error);
        // A jump can preempt the sweep. Resume from the interrupted chunk
        // after navigation, leaving a replacement pool to start its own pass.
        else if (this.measurePool === pool) this.background();
      });
    }, 40);
  }
  async jumpToPage(pageIndex: number): Promise<void> {
    if (this.disposed) throw new DocumentError("OperationCancelled", "Canvas disposed.");
    const band = this.layout.page(pageIndex), navigation = ++this.navigationSequence; this.paintVersion++;
    this.navigationChunks.clear(); this.measurePool.preempt(true);
    for (const slice of band.chunkSlices) this.navigationChunks.add(slice.chunkId);
    try { await Promise.all(band.chunkSlices.map(slice => this.measurePool.request(slice.chunkId, "viewport"))); }
    finally { if (navigation === this.navigationSequence) this.navigationChunks.clear(); }
    if (this.disposed || navigation !== this.navigationSequence) throw new DocumentError("OperationCancelled", "Jump superseded.");
    this.extent();
    this.alignPage(Math.min(pageIndex, this.layout.pageCount() - 1));
    await this.syncViewport();
  }
  private alignPage(page: number): void {
    // The workbench adds a paper gutter outside the stage. Align subsequent
    // paper edges to the viewport, including fractional sheet pitches.
    const gutter = page ? parseFloat(getComputedStyle(this.element).paddingTop) || 0 : 0;
    const target = Math.ceil(this.layout.scrollTopForPage(page) * this.scale + gutter);
    this.element.scrollTop = target;
    const top = this.element.scrollTop;
    this.clampedJump = top < target - 1 ? { page, top, sequence: this.navigationSequence } : undefined;
  }
  async jumpToNode(nodeId: string, chunkId: string | undefined = wordNodeChunk(this.session.getStyles().word, nodeId)): Promise<void> {
    if (!chunkId) throw new DocumentError("AnchorNotFound", "Unknown Word node.");
    if (this.disposed) throw new DocumentError("OperationCancelled", "Canvas disposed.");
    const navigation = ++this.navigationSequence; this.paintVersion++;
    this.navigationChunks.clear(); this.measurePool.preempt(true); this.navigationChunks.add(chunkId);
    try { await this.measurePool.request(chunkId, "viewport"); }
    finally { if (navigation === this.navigationSequence) this.navigationChunks.clear(); }
    if (this.disposed || navigation !== this.navigationSequence) throw new DocumentError("OperationCancelled", "Jump superseded.");
    this.element.scrollTop = this.layout.scrollTopForBlock(chunkId, nodeId) * this.scale; await this.syncViewport();
  }
  async jumpToOutlineEntry(entry: number | { readonly nodeId: string; readonly chunkId: string }): Promise<void> {
    const target = typeof entry === "number" ? this.session.readOutline()[entry] : entry;
    if (!target) throw new DocumentError("AnchorNotFound", "Unknown outline entry.");
    await this.jumpToNode(target.nodeId, target.chunkId);
  }
  /** Scope an active input/drag lease to its mounted fragment. Without a page,
   * preserve the original whole-block pin contract for explicit host callers. */
  pinBlock(chunkId: string, nodeId: string, pageIndex?: number): WordCanvasPin {
    this.layout.getChunk(chunkId);
    if (pageIndex !== undefined && (!Number.isSafeInteger(pageIndex) || pageIndex < 0 || pageIndex >= this.layout.pageCount() || !this.layout.page(pageIndex).chunkSlices.some(slice => slice.chunkId === chunkId))) throw new DocumentError("InvalidOperation", "Invalid pinned block fragment page.");
    const handle = { id: ++this.pinSequence }; this.pins.set(handle, { chunkId, nodeId, ...(pageIndex === undefined ? {} : { pageIndex }) }); this.schedule(); return handle;
  }
  pinPageRange(startPage: number, endPage: number, fragment?: WordCanvasPin): WordCanvasPin {
    if (!Number.isInteger(startPage) || !Number.isInteger(endPage) || startPage < 0 || endPage < startPage || endPage >= this.layout.pageCount()) throw new DocumentError("InvalidOperation", "Invalid pinned page range.");
    const owner = fragment && this.pins.get(fragment);
    const handle = { id: ++this.pinSequence }; this.pins.set(handle, { start: startPage, end: endPage, ...(owner?.pageIndex !== undefined ? { owner } : {}) }); this.schedule(); return handle;
  }
  unpin(handle: WordCanvasPin): void { this.pins.delete(handle); this.schedule(); }
  /** A candidate shares the same real DOM budget as the live viewport. Only
   * nonvisible, unpinned overscan is released; the active canvas stays mounted. */
  reserveMeasurementSpace(): { readonly maxNodes: number; release(): void } {
    if (this.measureReservations) throw new DocumentError("RevisionConflict", "Another Word layout candidate is already active.");
    this.measureReservations++;
    const required = this.requiredPages();
    for (const index of [...this.mounted.keys()]) if (!required.has(index)) this.unmount(index);
    this.reservedStageNodes = this.mountedNodeCount;
    const maxNodes = 7996 - this.root.querySelectorAll("*").length;
    let released = false;
    const release = (): void => { if (released) return; released = true; this.measureReservations--; this.reservedStageNodes = Infinity; this.schedule(); };
    if (maxNodes < 1) { release(); throw new DocumentError("ResourceLimitExceeded", "Visible Word pages leave no candidate measurement budget."); }
    return { maxNodes, release };
  }
  /** Install an exactly measured committed candidate before the editor consumes
   * its dirty notification. Source identity prevents reuse after another edit. */
  adoptMeasurements(measurements: readonly WordMeasuredChunk[], changedChunks: readonly string[], source?: OffscreenMeasurePool): void {
    if (this.mode !== "pages" || this.reviewMode!=="all") return; // Directory candidates retain physical print pagination.
    const top = this.element.scrollTop / this.scale; let delta = 0;
    for (const measured of measurements) delta += this.layout.updateChunkMetrics(measured.chunkId, measured.metrics, top + delta).scrollDeltaPx;
    for (const measured of measurements) this.measurePool.seedMeasuredChunk(measured);
    if (source) this.measurePool.adoptLanguageProjections(source, changedChunks);
    for (const id of changedChunks) { const view = this.session.getChunk(id); if (view) this.adoptedSources.set(id, view); }
    this.extent(); if (delta) this.element.scrollTop = (top + delta) * this.scale;
  }
  async invalidateChunks(chunkIds: readonly string[], overlayOnly = false): Promise<readonly string[]> {
    const styles = this.session.getStyles();
    const metadata = styles.word.metadata, previousMetadata = this.metadataLayout;
    const unchanged = metadata === previousMetadata && this.appliedThemeCss === styles.themeCss;
    this.metadataLayout = metadata;
    if (metadata.sections !== previousMetadata.sections || metadata.pageSetup !== previousMetadata.pageSetup) {
      // A change to the physical dimensions of the entire document replaces
      // the page coordinate system. Coalesce any follow-up resize while that
      // pool measures its first viewport. Header-only changes and edits to
      // individual sections continue to use the local invalidation path.
      const before = previousMetadata.sections[0]?.pageSetup ?? previousMetadata.pageSetup;
      const after = metadata.sections[0]?.pageSetup ?? metadata.pageSetup;
      const resized = metadata.sections.length === 1 && previousMetadata.sections.length === 1 &&
        (before.width !== after.width || before.height !== after.height);
      const affected = resized || this.layoutWork ? undefined : this.layout.updateSections(styles.word);
      if (!affected) { await this.rebuildLayout(); return [...new Set([...chunkIds, ...this.layout.chunkIds])]; }
      chunkIds = [...new Set([...chunkIds, ...affected])];
      this.extent();
    }
    const previous = this.styleWord as Record<string, unknown> | undefined, word = styles.word.metadata.word;
    // Stories are projected by storySnapshot and references live on their
    // section. They do not change the metrics of unrelated body paragraphs.
    const local = (key: string): boolean => key === "trackChanges" || key === "tabs" || key === "notes" || key === "footnoteOptions" || key === "endnoteOptions" || key === "stories" || key === "evenAndOddHeaders";
    const globalMetadataChanged = previous !== word && (!previous || !word ||
      Object.keys(previous).some(key => !local(key) && !(key in word)) ||
      Object.entries(word).some(([key, value]) => !local(key) && value !== previous[key]));
    this.styleWord = word;
    applyWordTheme(this.themeStyle, styles);
    // Another pool may already have written the sheet before invalidation.
    if (this.appliedThemeCss !== styles.themeCss || globalMetadataChanged) {
      this.appliedThemeCss = styles.themeCss;
      this.measurePool.clearStyleCaches(); chunkIds = [...new Set([...chunkIds, ...this.measurePool.measuredChunkIds])];
    }
    const active = new Set([...this.mounted.values()].flatMap(m => [...m.page.element.querySelectorAll<HTMLElement>("[data-word-chunk-id]")].map(e => e.dataset.wordChunkId!)));
    // A migrating lease can temporarily have neither its old nor new DOM.
    for (const pin of this.pins.values()) if (pin.chunkId) active.add(pin.chunkId);
    const adopted = chunkIds.filter(id => this.adoptedSources.has(id) && this.adoptedSources.get(id) === this.session.getChunk(id) && this.measurePool.get(id)?.metrics.estimated === false);
    for (const id of chunkIds) this.adoptedSources.delete(id);
    const affected = [...adopted, ...this.measurePool.invalidate(chunkIds.filter(id => !adopted.includes(id)))];
    // Invalidate every dependency even when the changed suggestion has
    // no mounted anchor. A later jump must read the new projection.
    if (overlayOnly && unchanged && !adopted.length && chunkIds.every(id => this.layout.hasChunk(id))) {
      const retained = this.retainedChunks();
      for (const mounted of this.mounted.values()) for (const slice of mounted.slices) retained.add(slice.chunkId);
      if (affected.every(id => !active.has(id) && !retained.has(id))) return [];
    }
    this.paintVersion++;
    for (const id of affected) this.invalidatingChunks.set(id, (this.invalidatingChunks.get(id) ?? 0) + 1);
    // Estimated page bands may have queued a neighboring chunk before this
    // edit. Finish the dirty source first; the final viewport sync can request
    // its settled neighbors without letting those stale estimates win the queue.
    this.measurePool.retainWindow(new Set([...affected, ...this.navigationChunks]));
    try { await Promise.all(affected.filter(id => active.has(id)).map(id => this.measurePool.request(id, "viewport"))); }
    finally { for (const id of affected) { const count = (this.invalidatingChunks.get(id) ?? 1) - 1; if (count) this.invalidatingChunks.set(id, count); else this.invalidatingChunks.delete(id); } }
    // An older paint can still be awaiting fields or stories. Its deferred
    // rerender is too late for the editor's synchronous DOM reconciliation.
    if (this.rendering) await this.waitForPaint();
    await this.syncViewport();
    return [...new Set([...chunkIds, ...affected])];
  }
  fontResolutions(): readonly FontResolution[] { return this.measurePool.measuredChunkIds.flatMap(id => this.measurePool.get(id)?.fonts ?? []); }
  async measureAll(): Promise<void> {
    if (this.mode === "draft" && !this.layoutHeld && Math.abs((this.layout.view.draftWidthPx ?? 0) - this.draftWidth()) > .5) await this.rebuildLayout();
    if (this.layoutWork) await this.layoutWork;
    this.measuringAll++;
    try { await this.measurePool.measureAll(); }
    finally {
      if (!--this.measuringAll && !this.disposed) {
        const top = this.element.scrollTop / this.scale + this.sweepScrollDelta;
        this.sweepScrollDelta = 0; this.extent(); this.element.scrollTop = top * this.scale;
      }
    }
    // A directory on a partial page may itself be awaiting the sweep.
    // Let that paint finish before publishing the complete fragments.
    if (this.rendering) await this.waitForPaint();
    await this.syncViewport();
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true; this.navigationSequence++;
    const view = this.element.ownerDocument.defaultView!;
    if (this.scheduled !== undefined) view.cancelAnimationFrame(this.scheduled);
    if (this.backgroundTimer !== undefined) view.clearTimeout(this.backgroundTimer);
    if (this.layoutRequest !== undefined) view.cancelAnimationFrame(this.layoutRequest);
    this.observer?.disconnect(); this.element.removeEventListener("scroll", this.onScroll);
    this.releaseReadPins();
    this.formattingMarks.dispose(); this.measurePool.dispose(); for (const i of this.mounted.keys()) this.unmount(i); this.pins.clear(); this.adoptedSources.clear(); this.painter.dispose(); this.root.replaceChildren(); this.element.remove();
    if (!this.readyDone) { this.readyDone = true; this.rejectReady(new DocumentError("OperationCancelled", "Canvas disposed before first paint.")); }
  }
}
export function mountVirtualizedWordCanvas(host: HTMLElement, session: WordKernelSession, options: VirtualizedWordCanvasOptions = {}): VirtualizedWordCanvas { return new VirtualizedWordCanvas(host, session, options); }
