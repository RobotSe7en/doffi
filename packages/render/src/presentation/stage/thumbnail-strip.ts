import { presentationTablePaint } from "./table-paint.js";
import { DocumentError, evaluatePresentationCustomGeometry, evaluatePresentationPreset } from "@doffi/core";
import type { PresentationKernelSession, PresentationStyles, SlideNodeView } from "@doffi/core";
import { paintPresentationV3ChartThumbnail, planPresentationV3ChartThumbnail, thumbnailChartPalette } from "./chart-thumbnail.js";
import { svgPath } from "../../drawing/svg.js";
import { PresentationV3SceneBuilder, presentationV3Text } from "./scene.js";
import type { PresentationV3Scene, PresentationV3SceneObject } from "./scene.js";

export interface PresentationThumbnailStripOptions {
  readonly width?: number;
  readonly pitch?: number;
  readonly overscan?: number;
  readonly maxEntries?: number;
  readonly maxBytes?: number;
  readonly onSelect?: (chunkId: string) => void;
  readonly imageSource?: (sha256: string) => CanvasImageSource | undefined;
  readonly onError?: (error: unknown) => void;
}
interface Thumbnail { readonly source: HTMLCanvasElement | ImageBitmap; readonly bytes: number }
export class PresentationThumbnailCache {
  private readonly entries = new Map<string, Thumbnail>();
  private bytes = 0;
  private byteBudget: number;
  constructor(readonly maxEntries = 64, maxBytes = 24_000_000) {
    this.byteBudget = maxBytes;
    if (!Number.isSafeInteger(maxEntries) || maxEntries < 1 || !Number.isSafeInteger(maxBytes) || maxBytes < 1) throw new DocumentError("InvalidOperation", "Invalid thumbnail cache budget.");
  }
  get maxBytes(): number { return this.byteBudget; }
  setBudget(bytes: number): void { if (!Number.isSafeInteger(bytes) || bytes < 1) throw new DocumentError("ResourceLimitExceeded", "Visible thumbnails exceed their pixel budget."); this.byteBudget = bytes; while (this.bytes > bytes) this.delete(this.entries.keys().next().value!); }
  ids(): IterableIterator<string> { return this.entries.keys(); }
  get size(): number { return this.entries.size; }
  get residentBytes(): number { return this.bytes; }
  get(id: string): Thumbnail | undefined { const entry = this.entries.get(id); if (entry) { this.entries.delete(id); this.entries.set(id, entry); } return entry; }
  add(id: string, entry: Thumbnail): void {
    this.delete(id);
    if (entry.bytes > this.maxBytes) { release(entry.source); throw new DocumentError("ResourceLimitExceeded", "Thumbnail exceeds its bitmap budget."); }
    while (this.entries.size >= this.maxEntries || this.bytes + entry.bytes > this.maxBytes) this.delete(this.entries.keys().next().value!);
    this.entries.set(id, entry); this.bytes += entry.bytes;
  }
  delete(id: string): void { const entry = this.entries.get(id); if (!entry) return; this.entries.delete(id); this.bytes -= entry.bytes; release(entry.source); }
  dispose(): void { for (const id of [...this.entries.keys()]) this.delete(id); }
}
function release(source: HTMLCanvasElement | ImageBitmap): void { if ("close" in source) source.close(); else { source.width = 0; source.height = 0; } }
/** Direct low-resolution 2D projection. It creates no slide DOM and never reads
 * offscreen slide media; already decoded active media can be shared by the host. */
export function paintPresentationV3Thumbnail(canvas: HTMLCanvasElement, scene: PresentationV3Scene, imageSource?: PresentationThumbnailStripOptions["imageSource"], assets?: PresentationStyles["presentation"]["assets"]): void {
  const context = canvas.getContext("2d"); if (!context) throw new DocumentError("UnsupportedFeature", "A standard 2D canvas is required.");
  context.clearRect(0, 0, canvas.width, canvas.height); context.save(); context.scale(canvas.width / scene.width, canvas.height / scene.height);
  const background = scene.resolver.get(scene.source);
  context.fillStyle = background["--office-fill-color"] ?? "white";
  if (background["--office-fill-kind"] === "linear") {
    const angle = Number(background["--office-fill-angle"] ?? 0) * Math.PI / 180;
    const x = scene.width / 2, y = scene.height / 2, length = Math.abs(Math.cos(angle) * x) + Math.abs(Math.sin(angle) * y);
    const dx = Math.cos(angle) * length, dy = Math.sin(angle) * length;
    const gradient = context.createLinearGradient(x - dx, y - dy, x + dx, y + dy);
    for (let i = 0; i < Math.min(1024, Number(background["--office-fill-stop-count"])); i++) {
      const prefix = "--office-fill-stop-" + i;
      gradient.addColorStop(Math.min(1, Math.max(0, Number(background[prefix + "-position"]) || 0)), background[prefix + "-color"] ?? "white");
    }
    context.fillStyle = gradient;
  }
  context.fillRect(0, 0, scene.width, scene.height);
  const picture = scene.background && imageSource?.(scene.background.sha256);
  if (picture) context.drawImage(picture, 0, 0, scene.width, scene.height);
  const cssFor = (node: SlideNodeView) => {
    const source = scene.sources.get(node.nodeId);
    return source ? scene.resolver.get(source) : undefined;
  };
  const paintText = (node: SlideNodeView, width: number, height: number): void => {
    if (width <= 0 || height <= 0) return;
    const paragraphs: SlideNodeView[] = [];
    const collect = (n: SlideNodeView): void => {
      if (n.tagName === "p" || n.tagName === "li") paragraphs.push(n);
      else n.children.forEach(collect);
    };
    collect(node);
    if (!paragraphs.length) paragraphs.push(node);
    context.save();
    context.beginPath();
    context.rect(0, 0, width, height);
    context.clip();
    const box = cssFor(node);
    const left = parseFloat(box?.["padding-left"] ?? "0") || 0;
    const right = parseFloat(box?.["padding-right"] ?? "0") || 0;
    let y = parseFloat(box?.["padding-top"] ?? "0") || 0;
    for (const paragraph of paragraphs) {
      const text = presentationV3Text(paragraph);
      if (!text) continue;
      let run = paragraph;
      while (run.children[0] && run.children[0].tagName !== "#text") run = run.children[0];
      const style = cssFor(run) ?? box;
      const size = parseFloat(style?.["font-size"] ?? "16") || 16;
      const align = style?.["text-align"];
      const available = Math.max(1, width - left - right);
      context.textAlign = align === "right" ? "right" : align === "center" ? "center" : "left";
      const x = left + (align === "right" ? available : align === "center" ? available / 2 : 0);
      context.font = `${style?.["font-style"] ?? "normal"} ${style?.["font-weight"] ?? "normal"} ${size}px ${style?.["font-family"] ?? "sans-serif"}`;
      context.fillStyle = style?.color ?? "#111";
      for (const line of text.split("\n")) {
        context.fillText(line, x, y + Math.min(size, height * .85), available);
        y += size * 1.2;
      }
    }
    context.restore();
  };
  const paint = (object: PresentationV3SceneObject): void => {
    const { geometry: g, definition, node } = object, style = scene.resolver.get(object.source);
    if (node.attributes["data-office-hidden"] === "true") return;
    context.save(); context.translate(g.x + g.width / 2, g.y + g.height / 2); context.rotate(g.rotation * Math.PI / 180); context.scale(g.flipH ? -1 : 1, g.flipV ? -1 : 1); context.translate(-g.width / 2, -g.height / 2);
    context.fillStyle = style["--office-fill-color"] ?? (definition.kind === "geometry" ? "#4472c4" : "transparent"); context.strokeStyle = style["--office-line-color"] ?? "#666"; context.lineWidth = parseFloat(style["--office-line-width"] ?? "1") || 1;
    if (definition.kind === "group") {
      const x = Number(node.attributes["data-office-child-x"] ?? 0), y = Number(node.attributes["data-office-child-y"] ?? 0), w = Number(node.attributes["data-office-child-width"] ?? g.width), h = Number(node.attributes["data-office-child-height"] ?? g.height); context.scale(g.width / w, g.height / h); context.translate(-x, -y); object.children.forEach(paint);
    } else if (definition.kind === "image") {
      const imageNode = (function findImage(node: typeof object.node): typeof node | undefined { return node.tagName === "img" ? node : node.children.map(findImage).find(Boolean); })(node);
      const asset = (node.properties.asset ?? imageNode?.properties.asset ?? assets?.[node.attributes.src ?? imageNode?.attributes.src ?? ""]) as unknown as { sha256?: string } | undefined;
      const image = asset?.sha256 ? imageSource?.(asset.sha256) : undefined;
      if (image) {
        const crop = (side: string) => Number(node.attributes["data-office-crop-" + side] ?? 0);
        const left = crop("left"), top = crop("top"), width = 1 - left - crop("right"), height = 1 - top - crop("bottom");
        context.beginPath(); context.rect(0, 0, g.width, g.height); context.clip();
        if (width > 0 && height > 0) context.drawImage(image, -g.width * left / width, -g.height * top / height, g.width / width, g.height / height);
      } else { context.fillStyle = "#dbe4ec"; context.fillRect(0, 0, g.width, g.height); context.strokeRect(0, 0, g.width, g.height); context.beginPath(); context.moveTo(0, g.height); context.lineTo(g.width * .4, g.height * .3); context.lineTo(g.width, g.height); context.stroke(); }
    } else if (definition.kind === "chart") {
      const chart = scene.charts.find(c => c.chartId === definition.chartId), data = scene.dataSets.find(d => d.dataSetId === chart?.dataSetId);
      if (chart && data) {
        const palette = thumbnailChartPalette(canvas.ownerDocument, chart, data, scene.resolver, style);
        paintPresentationV3ChartThumbnail(context, planPresentationV3ChartThumbnail(chart, data, g.width, g.height), g.width, g.height, palette);
      }
    } else if (definition.kind === "table") {
      const table = node.children.find(child => child.tagName === "table") ?? node;
      const rows = table.children.flatMap(child => child.tagName === "tbody" || child.tagName === "thead" ? child.children : child.tagName === "tr" ? [child] : []);
      const offsets = (sizes: readonly number[], extent: number) => {
        const scale = extent / sizes.reduce((a, b) => a + b, 0);
        const result = [0];
        for (const size of sizes) result.push(result[result.length - 1]! + size * scale);
        return result;
      };
      const x = offsets(definition.grid, g.width);
      const y = offsets(rows.map(row => parseFloat(cssFor(row)?.height ?? "") || g.height / rows.length), g.height);
      const place = presentationTablePaint(canvas.ownerDocument, node, rows.length, definition.grid.length);
      for (const [r, row] of rows.entries()) {
        for (const cell of row.children) {
          if (cell.tagName !== "td" && cell.tagName !== "th") continue;
          const css = cssFor(cell), rowSpan = Number(cell.attributes.rowspan) || 1;
          const paint = place(r, Number(cell.attributes.colspan) || 1, rowSpan, {
            color: css?.color ?? "#000", getPropertyValue: key => css?.[key] ?? "",
          });
          const width = x[paint.end]! - x[paint.start]!, height = y[r + rowSpan]! - y[r]!;
          context.save(); context.translate(x[paint.start]!, y[r]!);
          context.fillStyle = paint.background;
          context.fillRect(0, 0, width, height);
          context.strokeRect(0, 0, width, height);
          paintText(cell, width, height);
          context.restore();
        }
      }
    } else {
      const preset = definition.kind === "geometry" ? definition.preset : definition.kind === "connector" ? definition.routing === "straight" ? "straightConnector1" : "bentConnector3" : "rect", evaluated = definition.kind === "geometry" && definition.customGeometry ? evaluatePresentationCustomGeometry(definition.customGeometry, g.width, g.height) : evaluatePresentationPreset(preset, g.width, g.height);
      for (const path of evaluated.paths) {
        const shape = new Path2D(svgPath(path));
        if (path.fill && definition.kind === "geometry" && style["--office-fill-kind"] !== "none") context.fill(shape);
        if (path.stroke && definition.kind !== "text" && style["--office-line-kind"] !== "none") context.stroke(shape);
      }
      if (presentationV3Text(node)) paintText(node, g.width, g.height);
    }
    context.restore();
  };
  scene.objects.forEach(paint); context.restore();
}
/** Virtual strip with a separate bitmap LRU. Scroll only moves/reuses slots;
 * dirty edits invalidate precisely the affected chunk's thumbnail. */
export class PresentationThumbnailStrip {
  readonly element: HTMLElement;
  readonly cache: PresentationThumbnailCache;
  readonly ready: Promise<void>;
  private readonly track: HTMLElement;
  private readonly builder: PresentationV3SceneBuilder;
  private readonly slots = new Map<string, { button: HTMLButtonElement; canvas: HTMLCanvasElement }>();
  private readonly pending = new Map<string, { readonly version: number; readonly promise: Promise<void> }>();
  private readonly cold = new Set<string>();
  private releaseTimer: number | undefined;
  private readonly invalidations = new Map<string, number>();
  // One downsampled background, shared by the visible window and released
  // together with the other bitmap surfaces on resize or disposal.
  private background: { key: string; image: ImageBitmap } | undefined;
  private paintQueue: Promise<void> = Promise.resolve();
  private readonly disposers: (() => void)[] = [];
  private frame = 0;
  private generation = 0;
  private active: string | undefined;
  private disposed = false;
  private pitch: number;
  private width: number;
  private height: number;
  private readonly maxBytes: number;
  constructor(container: HTMLElement, readonly session: PresentationKernelSession, readonly options: PresentationThumbnailStripOptions = {}) {
    this.maxBytes = options.maxBytes ?? 24_000_000;
    this.width = options.width ?? 200; const size = session.getStyles().presentation.metadata.presentation.size; this.height = Math.max(1, Math.round(this.width * size.height / size.width)); this.pitch = options.pitch ?? this.height + 30;
    if (!Number.isFinite(this.pitch) || this.pitch < this.height || this.pitch > 2048 || !Number.isFinite(this.width) || this.width < 16 || this.width > 1024 || !Number.isSafeInteger(options.overscan ?? 2) || (options.overscan ?? 2) < 0 || (options.overscan ?? 2) > 10) throw new DocumentError("InvalidOperation", "Invalid thumbnail viewport.");
    const document = container.ownerDocument; this.element = document.createElement("nav"); this.element.className = "presentation-v3-thumbnails"; this.element.setAttribute("aria-label", "幻灯片缩略图"); this.element.style.cssText = `position:relative;overflow:auto;height:100%;min-height:120px;width:${this.width + 24}px;background:#f1f3f6`;
    this.track = document.createElement("div"); this.track.style.cssText = "position:relative;width:100%"; this.element.append(this.track); container.append(this.element); this.builder = new PresentationV3SceneBuilder(session.getStyles()); this.cache = new PresentationThumbnailCache(options.maxEntries, options.maxBytes);
    const schedule = (): void => { if (!this.frame && !this.disposed) this.frame = document.defaultView!.requestAnimationFrame(() => { this.frame = 0; void this.refresh().catch(error => options.onError?.(error)); }); };
    this.element.addEventListener("scroll", schedule, { passive: true }); this.disposers.push(() => this.element.removeEventListener("scroll", schedule));
    const unpin = session.protectReadChunks?.(() => new Set([...this.slots.keys(), ...this.pending.keys()]),
      id => this.slots.has(id) || this.pending.has(id));
    if (unpin) this.disposers.push(unpin);
    this.disposers.push(session.onChange(ids => { ids.forEach(id => this.invalidateChunk(id)); schedule(); }));
    this.disposers.push(session.onDefinitionsChange(affects => {
      const size = session.getStyles().presentation.metadata.presentation.size;
      const height = Math.max(1, Math.round(this.width * size.height / size.width));
      if (height !== this.height) {
        const width = Math.min(this.width, Math.floor(2000 * size.width / size.height));
        void this.setViewport(width, Math.round(width * size.height / size.width) + this.pitch - this.height).catch(error => options.onError?.(error));
        return;
      }
      // Never walk the deck or materialize a page to invalidate a definition.
      const local = new Set([...this.cache.ids(), ...this.pending.keys(), ...this.slots.keys()]);
      for (const id of local) if (affects(id)) this.invalidateChunk(id);
      schedule();
    }));
    const observer = new document.defaultView!.ResizeObserver(schedule); observer.observe(this.element); this.disposers.push(() => observer.disconnect()); this.ready = this.refresh();
  }
  // A bitmap can outlive its source page. Debounce during ordinary scrolling,
  // but start a batch before a continuous scroll grows the resident set.
  private scheduleRelease(): void {
    if (this.disposed || !this.cold.size || !this.session.releaseReadChunks) return;
    const view = this.element.ownerDocument.defaultView!;
    if (this.releaseTimer !== undefined) view.clearTimeout(this.releaseTimer);
    const urgent = this.cold.size >= 24 || this.session.loadedChunkIds.length >= 28;
    this.releaseTimer = view.setTimeout(() => {
      this.releaseTimer = undefined;
      const ids = [...this.cold].filter(id => !this.slots.has(id) && !this.pending.has(id));
      this.cold.clear();
      if (ids.length) void this.session.releaseReadChunks(ids).catch(error => this.options.onError?.(error));
    }, urgent ? 0 : 120);
  }
  get mountedCount(): number { return this.slots.size; }
  get residentBytes(): number { return this.cache.residentBytes + (this.slots.size + (this.background ? 1 : 0)) * this.width * this.height * 4; }
  async setViewport(width: number, pitch: number): Promise<void> {
    const size = this.session.getStyles().presentation.metadata.presentation.size, height = Math.max(1, Math.round(width * size.height / size.width));
    if (!Number.isFinite(width) || width < 16 || width > 1024 || !Number.isFinite(pitch) || pitch < height || pitch > 2048)
      throw new DocumentError("InvalidOperation", "Invalid thumbnail viewport.");
    if (width === this.width && pitch === this.pitch && height === this.height)
      return;
    for (const id of this.pending.keys())
      this.invalidations.set(id, this.chunkVersion(id) + 1);
    for (const id of this.slots.keys()) this.cold.add(id);
    this.pending.clear();
    this.cache.dispose();
    this.background?.image.close(); this.background = undefined;
    for (const slot of this.slots.values()) {
      slot.canvas.width = 0;
      slot.canvas.height = 0;
      slot.button.remove();
    }
    this.slots.clear();
    this.width = width;
    this.height = height;
    this.pitch = pitch;
    this.element.style.width = width + 24 + "px";
    await this.refresh();
  }
  setActive(chunkId: string): void { this.active = chunkId; for (const [id, slot] of this.slots) { slot.button.setAttribute("aria-current", String(id === chunkId)); slot.button.style.borderColor = id === chunkId ? "#2563eb" : "#aab2bf"; } }
  private chunkVersion(chunkId: string): number { return this.invalidations.get(chunkId) ?? 0; }
  private invalidateChunk(chunkId: string): void { this.invalidations.set(chunkId, this.chunkVersion(chunkId) + 1); this.cache.delete(chunkId); this.pending.delete(chunkId); }
  invalidate(chunkId: string): void { this.invalidateChunk(chunkId); if (!this.disposed) void this.refresh().catch(error => this.options.onError?.(error)); }
  async refresh(): Promise<void> {
    if (this.disposed) return; const generation = ++this.generation, slides = this.session.getSlides(); this.track.style.height = slides.length * this.pitch + "px";
    const overscan = this.options.overscan ?? 2, start = Math.max(0, Math.floor(this.element.scrollTop / this.pitch) - overscan), end = Math.min(slides.length, Math.ceil((this.element.scrollTop + (this.element.clientHeight || 600)) / this.pitch) + overscan), visible = new Set(slides.slice(start, end).map(s => s.chunkId));
    const rasterBytes = this.width * this.height * 4;
    // Visible backings, one downsampled background and the transient canvas/bitmap pair.
    if ((end - start + 3) * rasterBytes >= this.maxBytes) throw new DocumentError("ResourceLimitExceeded", "The thumbnail viewport exceeds its total pixel budget.");
    this.cache.setBudget(this.maxBytes - (end - start + 3) * rasterBytes);
    for (const [id, slot] of this.slots) if (!visible.has(id)) { slot.canvas.width = 0; slot.canvas.height = 0; slot.button.remove(); this.slots.delete(id); this.cold.add(id); }
    this.scheduleRelease();
    const jobs: Promise<void>[] = [];
    for (let i = start; i < end; i++) {
      const descriptor = slides[i]!, id = descriptor.chunkId; let slot = this.slots.get(id);
      this.cold.delete(id);
      if (!slot) {
        const button = this.element.ownerDocument.createElement("button"), canvas = this.element.ownerDocument.createElement("canvas"), label = this.element.ownerDocument.createElement("span"); button.type = "button"; button.dataset.slideChunkId = id; button.style.cssText = `position:absolute;left:8px;width:${this.width + 4}px;height:${this.height + 25}px;padding:0;border:2px solid #aab2bf;background:white;cursor:pointer`; canvas.width = this.width; canvas.height = this.height; label.style.cssText = "display:block;font:12px sans-serif"; button.append(canvas, label); button.addEventListener("click", () => this.options.onSelect?.(id)); this.track.append(button); slot = { button, canvas }; this.slots.set(id, slot);
      }
      slot.button.style.top = i * this.pitch + 4 + "px"; slot.button.lastElementChild!.textContent = String(i + 1); slot.button.setAttribute("aria-label", "幻灯片 " + (i + 1));
      const target = slot;
      jobs.push((async () => {
        const expectedVersion = this.chunkVersion(id), cached = this.cache.get(id);
        if (cached && this.chunkVersion(id) === expectedVersion) { target.canvas.getContext("2d")!.drawImage(cached.source, 0, 0); return; }
        let job = this.pending.get(id);
        if (!job || job.version !== expectedVersion) {
          const work = (async () => {
            const view = await this.session.loadSlide(id); if (this.disposed || !this.slots.has(id) || this.chunkVersion(id) !== expectedVersion) return;
            const paint = this.paintQueue.catch(() => {}).then(async () => {
              if (this.disposed || !this.slots.has(id) || this.chunkVersion(id) !== expectedVersion) return;
              const scene = this.builder.build(view, this.session.getStyles()), bg = scene.background;
              const create = this.element.ownerDocument.defaultView?.createImageBitmap;
              if (bg && create && !this.options.imageSource?.(bg.sha256) && this.background?.key !== bg.sha256) {
                const asset = await this.session.loadAsset(bg);
                if (this.disposed || !this.slots.has(id) || this.chunkVersion(id) !== expectedVersion) return;
                const image = await create(new Blob([asset.bytes.slice()], { type: asset.mimeType }), { resizeWidth: this.width, resizeHeight: this.height });
                if (this.disposed || !this.slots.has(id) || this.chunkVersion(id) !== expectedVersion) { image.close(); return; }
                this.background?.image.close();
                this.background = { key: bg.sha256, image };
              }
              const canvas = this.element.ownerDocument.createElement("canvas"); canvas.width = this.width; canvas.height = this.height;
              paintPresentationV3Thumbnail(canvas, scene, sha => this.options.imageSource?.(sha) ?? (sha === this.background?.key ? this.background.image : undefined), this.session.getStyles().presentation.assets);
              let source: HTMLCanvasElement | ImageBitmap = canvas;
              const createBitmap = this.element.ownerDocument.defaultView!.createImageBitmap;
              if (typeof createBitmap === "function") { try { source = await createBitmap(canvas); canvas.width = 0; canvas.height = 0; } catch { source = canvas; } }
              if (this.disposed || !this.slots.has(id) || this.chunkVersion(id) !== expectedVersion) { release(source); return; }
              this.cache.add(id, { source, bytes: this.width * this.height * 4 });
            });
            this.paintQueue = paint; await paint;
          })();
          job = { version: expectedVersion, promise: work };
          this.pending.set(id, job);
          const current = job;
          void work.finally(() => {
            if (this.pending.get(id) === current) this.pending.delete(id);
            if (!this.disposed && !this.slots.has(id)) { this.cold.add(id); this.scheduleRelease(); }
          }).catch(() => {});
        }
        await job.promise; if (!this.disposed && generation === this.generation && this.chunkVersion(id) === expectedVersion && this.slots.get(id) === target) { const bitmap = this.cache.get(id); if (bitmap) { target.canvas.getContext("2d")!.clearRect(0, 0, target.canvas.width, target.canvas.height); target.canvas.getContext("2d")!.drawImage(bitmap.source, 0, 0); } }
      })());
    }
    this.setActive(this.active ?? slides[0]?.chunkId ?? ""); await Promise.all(jobs);
  }
  dispose(): void { if (this.disposed) return; this.disposed = true;
    if (this.releaseTimer !== undefined) this.element.ownerDocument.defaultView!.clearTimeout(this.releaseTimer);
    this.cold.clear(); this.background?.image.close(); this.background = undefined; this.generation++; for (const off of this.disposers.splice(0)) off(); if (this.frame) this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.frame); this.frame = 0; for (const slot of this.slots.values()) { slot.canvas.width = 0; slot.canvas.height = 0; } this.slots.clear(); this.cache.dispose(); this.element.replaceChildren(); this.element.remove(); }
}
