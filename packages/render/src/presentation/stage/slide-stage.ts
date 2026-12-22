import { SourceStyleResolver, DEFAULT_DOCUMENT_READ_LIMITS } from "@doffi/core";
import { transitionPlan } from "./transitions.js";
import { DocumentError, readSlideTransition } from "@doffi/core";
import type { PresentationKernelSession, PresentationSlideTransition, SlideChunkView } from "@doffi/core";
import {
  resolvePreviewFontsInScope,
  loadWordWebFonts,
  collectDocumentFontNames,
} from "../../fonts.js";
import type { WordWebFont } from "../../fonts.js";
import type { FontResolution } from "../../contracts.js";
import { FontProbeCache } from "../../font-probe-cache.js";
import { PresentationMediaScheduler } from "./media-scheduler.js";
import type { PresentationMediaSchedulerOptions } from "./media-scheduler.js";
import { PresentationSceneBuilder } from "./scene.js";
import type { PresentationScene } from "./scene.js";
import {
  PRESENTATION_BASE_CSS,
  loadPresentationFonts,
  paintPresentationSlide,
  paintPresentationStory,
  createPresentationStoryContext,
} from "./slide-painter.js";

export interface PresentationStageOptions {
  /** Office workbench paper, notes and comments in a scrollable document plane. */
  readonly layout?: "fit" | "document";
  readonly initialSlide?: number | string;
  readonly fonts?: readonly WordWebFont[];
  readonly media?: PresentationMediaScheduler;
  readonly mediaOptions?: PresentationMediaSchedulerOptions;
  readonly maxNodes?: number;
  readonly prewarm?: boolean;
  readonly onError?: (error: unknown) => void;
}
/** Single mounted slide; adjacent prewarming loads data only and never media. */
export class PresentationStage {
  private outgoing?: { page: HTMLElement; animations: Animation[] } | undefined;
  private transitionSource() {
    const slide = this.currentScene?.source;
    return [slide, slide?.parent, slide?.parent?.parent].find(source => source?.attrs["data-office-wipe"] !== undefined)?.attrs;
  }
  get transition(): PresentationSlideTransition {
    return readSlideTransition(this.transitionSource());
  }
  get transitionFinished(): Promise<Animation> | undefined {
    return this.outgoing?.animations[0]?.finished;
  }
  get advancesOnClick(): boolean {
    return this.transitionSource()?.["data-office-advance-click"] !== "false";
  }
  previewTransition(): void {
    this.clearTransition();
    const page = this.activePage;
    if (!page || this.presenting || (!this.transition.effect && this.transition.wipe === "none")) return;
    const cover = page.ownerDocument.createElement("div");
    Object.assign(cover.style, {
      left: page.style.left, top: page.style.top, width: page.style.width,
      height: page.style.height, transform: page.style.transform, background: "#fff",
    });
    this.animateTransition(cover, page, 0);
  }
  private clearTransition(): void {
    const outgoing = this.outgoing;
    if (!outgoing) return;
    this.outgoing = undefined;
    outgoing.page.remove();
    for (const animation of outgoing.animations) animation.cancel();
  }
  private animateTransition(previous: HTMLElement, page: HTMLElement, count: number): void {
    const transition = this.transition;
    const duration = transition.durationMs ?? (transition.speed === "slow" ? 1000 : transition.speed === "med" ? 750 : 500);
    if (!duration || typeof previous.animate !== "function" ||
        previous.ownerDocument.defaultView?.matchMedia("(prefers-reduced-motion: reduce)").matches ||
        count + previous.querySelectorAll("*").length + 1 > (this.options.maxNodes ?? 50000)) return;
    const plan = transitionPlan(transition, page);
    if (!plan) return;
    previous.inert = true;
    previous.setAttribute("aria-hidden", "true");
    previous.className = "doffi-presentation-outgoing";
    previous.removeAttribute("data-slide-chunk-id");
    Object.assign(previous.style, {
      position:"absolute", pointerEvents:"none", transformOrigin:"0 0", overflow:"hidden",
      zIndex: plan.incomingOnTop ? "0" : "1",
      ...(this.documentPlane ? { left: page.offsetLeft + "px", top: page.offsetTop + "px" } : {}),
    });
    page.before(previous);
    const timing: KeyframeAnimationOptions = { duration, easing: "linear", fill: "both" };
    const animations = [previous.animate(plan.outgoing, timing)];
    if (plan.incoming) animations.push(page.animate(plan.incoming, timing));
    this.outgoing = { page: previous, animations };
    for (const animation of animations) {
      animation.onfinish = animation.oncancel = () => {
        if (this.outgoing?.animations === animations) this.clearTransition();
      };
    }
  }
  readonly element: HTMLElement;
  readonly root: ShadowRoot;
  readonly viewport: HTMLElement;
  readonly interactionLayer: HTMLElement;
  readonly media: PresentationMediaScheduler;
  readonly ready: Promise<void>;
  private readonly builder: PresentationSceneBuilder;
  private configuredFonts: readonly WordWebFont[] | undefined;
  private readonly themeStyle: HTMLStyleElement;
  private readonly observers: (() => void)[] = [];
  private readonly listeners = new Set<(view: SlideChunkView) => void>();
  private readonly resizeListeners = new Set<(scale: number) => void>();
  private lastScale = 1;
  private presenting = false;
  private requestedZoom: number | undefined;
  private documentPlane: HTMLElement | undefined;
  private readonly reviewChunks = new Set<string>();
  private readonly loadingReviews = new Set<ReadonlySet<string>>();
  private readonly recent = new Set<string>();
  private neighbors: string[] = [];
  private reviewLimit = 4;
  private reviewTheme = "";
  private reviewResolver: SourceStyleResolver | undefined;
  private readonly reviews = new Map<string, {view: SlideChunkView; element: HTMLElement; fonts: readonly FontResolution[]}>();
  private documentHeight = 0;
  private readonly ownMedia: boolean;
  private readonly fontProbes = new FontProbeCache();
  private fontResults: readonly FontResolution[] = [];
  private currentScene: PresentationScene | undefined;
  private activePage: HTMLElement | undefined;
  private requestedId: string | undefined;
  private generation = 0;
  private work: Promise<void> = Promise.resolve();
  private mediaWork: Promise<unknown>[] = [];
  private disposed = false;
  private refreshPending = false;
  private frame = 0;
  private held = false;
  private dirty = false;
  constructor(
    container: HTMLElement,
    readonly session: PresentationKernelSession,
    readonly options: PresentationStageOptions = {},
  ) {
    const document = container.ownerDocument;
    this.configuredFonts = options.fonts;
    this.element = document.createElement("div");
    this.element.className = "doffi-presentation-stage";
    this.element.style.cssText =
      "position:relative;width:100%;height:100%;min-height:240px";
    container.append(this.element);
    this.root = this.element.attachShadow({ mode: "open" });
    const style = document.createElement("style"),
      theme = document.createElement("style");
    style.textContent = PRESENTATION_BASE_CSS;
    theme.dataset.sdkSourceStyles = "";
    theme.textContent = session.getStyles().themeCss;
    this.themeStyle = theme;
    this.viewport = document.createElement("div");
    this.viewport.className = "doffi-presentation-viewport";
    this.interactionLayer = document.createElement("div");
    this.interactionLayer.className = "doffi-presentation-overlay";
    if (options.layout === "document") {
      this.element.style.cssText =
        "position:relative;width:100%;height:100%;min-height:240px;display:flex;flex-direction:column;overflow:auto;background:#f5f5f5";
      style.textContent +=
        ".doffi-presentation-viewport{position:relative;inset:auto;flex:none;margin-block:auto;overflow:visible}.doffi-presentation-document{position:absolute;transform-origin:0 0;padding:24px;box-sizing:border-box}.doffi-presentation-document>.doffi-presentation-slide{position:relative;left:0;top:0;margin:0 0 24px!important}.doffi-presentation-document .doffi-presentation-comments{display:none}.sdk-ppt-notes,.sdk-ppt-comments{font:14px sans-serif;white-space:pre-wrap;background:#fff;padding:12px;margin:12px 0}.sdk-ppt-notes summary{font-weight:bold;cursor:pointer}.sdk-ppt-comments p{margin:0;line-height:1.2}.sdk-ppt-comments .comment-meta{font:11px sans-serif}";
    }
    style.textContent += ".doffi-presentation-document[data-paper-only]{padding:0}" +
      ".doffi-presentation-document[data-paper-only]>.doffi-presentation-slide{margin:0!important;box-shadow:0 6px 20px #0001}" +
      ":host([data-presenting]){overflow:hidden!important;background:#132033!important}" +
      ":host([data-presenting]) .doffi-presentation-document{padding:0}" +
      ":host([data-presenting]) .doffi-presentation-document>:not(.doffi-presentation-slide):not(.doffi-presentation-outgoing)," +
      ":host([data-presenting]) .doffi-presentation-overlay{display:none!important}" +
      ":host([data-presenting]) .doffi-presentation-slide{margin:0!important;box-shadow:none}";
    this.root.append(style, theme, this.viewport);
    this.builder = new PresentationSceneBuilder(session.getStyles());
    this.ownMedia = !options.media;
    this.media =
      options.media ??
      new PresentationMediaScheduler(session, options.mediaOptions);
    const view = document.defaultView!;
    const observer = new view.ResizeObserver(() => {
      if (!this.frame)
        this.frame = view.requestAnimationFrame(() => {
          this.frame = 0;
          this.resize();
        });
    });
    observer.observe(this.element);
    this.observers.push(() => observer.disconnect());
    const planeObserver = new view.ResizeObserver(entries => {
      this.documentHeight = entries[0]!.contentRect.height + 48;
      this.resize();
    });
    if (options.layout === "document") {
      this.documentPlane = document.createElement("div");
      this.documentPlane.className = "doffi-presentation-document";
      this.viewport.append(this.documentPlane); planeObserver.observe(this.documentPlane);
    }
    this.observers.push(() => planeObserver.disconnect());
    const changed = (ids: readonly string[]): void => {
        for (const id of ids) this.reviews.delete(id);
        // Another page's catalog move can change this page's derived number.
        // Ordinary current-page input keeps its existing short circuit.
        const sequenceChanged = this.requestedId && !ids.includes(this.requestedId) && this.currentScene && this.activePage?.querySelector('[data-office-field="slidenum"]')
          ? this.currentScene.slideNumber !== (session.getStyles().presentation.metadata.presentation.firstSlideNumber ?? 1) + session.getSlides().findIndex(slide => slide.chunkId === this.requestedId)
          : false;
        if (
          this.requestedId &&
          (ids.includes(this.requestedId) || sequenceChanged ||
            (this.options.layout === "document" &&
              ids.some((id) =>
                this.session
                  .getSlides()
                  .some(
                    (slide) =>
                      slide.chunkId === id && ((slide.commentCount ?? 0) > 0 || this.reviewChunks.has(id)),
                  ),
              )) ||
            !session.getSlides().some((s) => s.chunkId === this.requestedId))
        ) {
          if (this.held) {
            this.dirty = true;
            return;
          }
          if (!this.refreshPending) {
            this.refreshPending = true;
            void Promise.resolve()
              .then(() => {
                this.refreshPending = false;
                if (!this.disposed)
                  return this.showSlide(
                    session
                      .getSlides()
                      .some((s) => s.chunkId === this.requestedId)
                      ? this.requestedId!
                      : 0,
                  );
                return undefined;
              })
              .catch((error) => options.onError?.(error));
          }
        }
    };
    this.observers.push(session.onChange(changed), session.onDefinitionsChange(affects => {
      if (this.requestedId && affects(this.requestedId)) changed([this.requestedId]);
    }));
    const unpin = session.protectReadChunks?.(() => {
      const pinned = new Set([...this.neighbors, ...this.reviewChunks]);
      if (this.requestedId) pinned.add(this.requestedId);
      if (this.activeChunkId) pinned.add(this.activeChunkId);
      for (const loading of this.loadingReviews) for (const id of loading) pinned.add(id);
      return pinned;
    });
    if (unpin) this.observers.push(unpin);
    this.ready = this.showSlide(options.initialSlide ?? 0);
  }
  get fonts(): readonly FontResolution[] {
    return this.fontResults;
  }
  get slide(): HTMLElement | undefined {
    return this.activePage;
  }
  get scene(): PresentationScene | undefined {
    return this.currentScene;
  }
  get activeChunkId(): string | undefined {
    return this.currentScene?.view.chunkId;
  }
  get scale(): number {
    return this.activePage
      ? Number(this.activePage.dataset.presentationScale ?? 1)
      : 1;
  }
  get mountedSlideCount(): number {
    return this.viewport.querySelectorAll(".doffi-presentation-slide").length;
  }
  onSlide(listener: (view: SlideChunkView) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  onResize(listener: (scale: number) => void): () => void {
    this.resizeListeners.add(listener);
    return () => {
      this.resizeListeners.delete(listener);
    };
  }
  /** Keep the active input DOM alive during IME and local reconciliation. */
  holdRendering(hold: boolean): void {
    this.held = hold;
    if (!hold && this.dirty) {
      this.dirty = false;
      void this.refresh().catch((error) => this.options.onError?.(error));
    }
  }
  async refresh(): Promise<void> {
    if (this.requestedId) await this.showSlide(this.requestedId);
  }
  async settled(): Promise<void> {
    await this.work;
    await Promise.all(this.mediaWork);
  }
  private remember(ids: Iterable<string>): void {
    for (const id of ids) { this.recent.delete(id); this.recent.add(id); }
    if (this.recent.size <= 12 || this.disposed || !this.session.releaseReadChunks) return;
    // Release outside the navigation promise. The session rechecks pins after
    // the Worker replies, including a competing navigation or inline input.
    void this.work.catch(() => {}).then(() => {
      if (this.disposed || this.recent.size <= 12) return;
      const ids = [...this.recent].slice(0, this.recent.size - 12);
      for (const id of ids) this.recent.delete(id);
      return this.session.releaseReadChunks(ids);
    }).catch(error => this.options.onError?.(error));
  }
  async showSlide(indexOrChunkId: number | string): Promise<void> {
    if (this.disposed)
      throw new DocumentError(
        "InvalidOperation",
        "Presentation stage is disposed.",
      );
    const slides = this.session.getSlides(),
      id =
        typeof indexOrChunkId === "number"
          ? slides[indexOrChunkId]?.chunkId
          : indexOrChunkId;
    if (!id || !slides.some((s) => s.chunkId === id))
      throw new DocumentError(
        "InvalidOperation",
        "Slide index is outside the presentation.",
      );
    if (this.held && id === this.requestedId) {
      this.dirty = true;
      return;
    }
    this.clearTransition();
    this.requestedId = id;
    const index = slides.findIndex(s => s.chunkId === id);
    this.neighbors = [slides[index - 1]?.chunkId, slides[index + 1]?.chunkId].filter((s): s is string => !!s);
    const generation = ++this.generation,
      mediaGeneration = this.media.beginSlide();
    const operation = (async () => {
      const view = await this.session.loadSlide(id);
      this.remember([id]);
      if (this.disposed || generation !== this.generation) return;
      const styles = this.session.getStyles();
      if (this.themeStyle.textContent !== styles.themeCss)
        this.themeStyle.textContent = styles.themeCss;
      const scene = this.builder.build(view, styles);
      await loadPresentationFonts(
        this.element.ownerDocument,
        scene,
        this.configuredFonts,
      );
      if (this.disposed || generation !== this.generation) return;
      const document = this.element.ownerDocument;
      const page = document.createElement("section");
      page.dataset.officeKind = "slide";
      page.dataset.slideChunkId = id;
      page.dataset.nodeId = view.descriptor.rootNodeId;
      page.className = "doffi-presentation-slide";
      this.mediaWork = [];
      this.fontResults = [];
      const outgoing = this.presenting && this.activePage && index > slides.findIndex(s => s.chunkId === this.activeChunkId)
        ? this.activePage : undefined;
      this.currentScene = scene;
      this.activePage = page;
      if (this.documentPlane) this.documentPlane.replaceChildren(page);
      else this.viewport.replaceChildren(page);
      page.append(this.interactionLayer);
      const finishTextLayout = paintPresentationSlide(page, scene, {
        assets: styles.presentation.assets,
        media: this.media,
        generation: mediaGeneration,
        observeMedia: (work, element) => this.observeMedia(work, element, mediaGeneration),
        insertBefore: this.interactionLayer,
      });
      if (this.documentPlane) {
        const stories = view.records.stories as unknown as
          | readonly { kind: string; rootNodeId: string; bodyNodeId?: string }[]
          | undefined;
        const notes = stories?.find((story) => story.kind === "notes");
        const notesText = notes && view.nodes.get(notes.bodyNodeId ?? notes.rootNodeId)?.text;
        if (notesText?.trim()) {
          const details = document.createElement("details"),
            summary = document.createElement("summary"),
            body = document.createElement("p");
          details.className = "sdk-ppt-notes";
          summary.textContent = "演讲者备注";
          body.textContent = notesText;
          details.append(summary, body);
          details.addEventListener("toggle", () => this.resize());
          this.documentPlane.append(details);
        }
        if (!this.reviewResolver || this.reviewTheme !== styles.themeCss) {
          this.reviews.clear(); this.reviewTheme = styles.themeCss;
          this.reviewResolver = new SourceStyleResolver([".sdk-ppt-comments{font-family:sans-serif;font-size:14px}p{margin:0;line-height:1.2}",styles.themeCss],DEFAULT_DOCUMENT_READ_LIMITS);
        }
        const descriptors = slides.filter(slide => (slide.commentCount ?? 0) > 0 || slide.chunkId === id && view.annotations.length > 0);
        const requested = descriptors.slice(0,this.reviewLimit);
        const activeReview = descriptors.findIndex(slide => slide.chunkId === id);
        // Keep the active slide inside the bounded preview, in document order.
        if (activeReview >= this.reviewLimit) requested[requested.length - 1] = descriptors[activeReview]!;
        const live = new Set(requested.map(slide=>slide.chunkId));
        for (const key of this.reviews.keys()) if (!live.has(key)) this.reviews.delete(key);
        this.loadingReviews.add(live);
        let reviewViews: SlideChunkView[];
        try {
          reviewViews = await Promise.all(requested.map(descriptor => descriptor.chunkId === id ? view : this.reviews.get(descriptor.chunkId)?.view ?? this.session.loadSlide(descriptor.chunkId)));
        } finally {
          this.loadingReviews.delete(live);
          this.remember(live);
        }
        if (this.disposed || generation !== this.generation) return;
        this.reviewChunks.clear(); requested.forEach(slide=>this.reviewChunks.add(slide.chunkId));
        if (reviewViews.some(review=>review.annotations.length)) {
          const comments = document.createElement("section");
          comments.className = "sdk-ppt-comments"; comments.setAttribute("aria-label","文档批注预览");
          this.documentPlane.append(comments);
          let storyNodes = 0;
          let reviewStyles: SourceStyleResolver | undefined;
          for (const review of reviewViews) {
            const cached = this.reviews.get(review.chunkId);
            if (cached?.view === review) { comments.append(cached.element); continue; }
            const reviewScene = createPresentationStoryContext(review, reviewStyles ??= this.reviewResolver.fork());
            const group = document.createElement("div"); group.dataset.reviewChunkId = review.chunkId; comments.append(group);
            for (const annotation of review.annotations) {
              const card = document.createElement("section"),
                meta = document.createElement("p");
              meta.className = "comment-meta";
              meta.textContent = [
                annotation.original?.author?.name,
                annotation.original?.date,
                annotation.status === "open" ? "待处理" : annotation.status,
              ]
                .filter(Boolean)
                .join(" · ");
              card.append(meta); group.append(card);
              if (
                annotation.original &&
                "bodyNodeId" in annotation.original &&
                annotation.original.bodyNodeId
              )
                paintPresentationStory(
                  card,
                  reviewScene,
                  annotation.original.bodyNodeId,
                );
              else {
                const body = document.createElement("p");
                body.textContent = annotation.body;
                card.append(body);
              }
              for (const reply of annotation.original?.replies ?? []) {
                const replyMeta = document.createElement("p");
                replyMeta.className = "comment-meta";
                replyMeta.textContent =
                  [reply.author?.name, reply.date].filter(Boolean).join(" · ") +
                  "：";
                card.append(replyMeta);
                if ("bodyNodeId" in reply && reply.bodyNodeId)
                  paintPresentationStory(
                    card,
                    reviewScene,
                    reply.bodyNodeId,
                  );
                else if ("body" in reply) {
                  const text = document.createElement("p");
                  text.textContent = String(reply.body);
                  card.append(text);
                }
              }
              storyNodes += card.querySelectorAll("*").length + 1;
              if (storyNodes > (this.options.maxNodes ?? 50000)) throw new DocumentError("ResourceLimitExceeded", "Presentation comment preview exceeds its DOM node budget.");

            }
            await loadPresentationFonts(document,reviewScene,this.configuredFonts);
            if (this.disposed || generation !== this.generation) return;
            const fonts = resolvePreviewFontsInScope(document,group,"[data-office-font-role]",this.fontProbes);
            this.reviews.set(review.chunkId,{view:review,element:group,fonts});
          }
          if (requested.length < descriptors.length) {
            const more = document.createElement("button"); more.type="button"; more.textContent="更多批注";
            more.addEventListener("click",()=>{this.reviewLimit += 4; void this.refresh().catch(error=>this.options.onError?.(error));}); comments.append(more);
          }
        }
        const resolutions = this.auditFonts(true),
          substitutions = resolutions.filter((font) => font.substituted);
        if (substitutions.length) {
          const note = document.createElement("p");
          note.className = "sdk-font-note";
          note.style.cssText =
            "font:12px sans-serif;color:#694800;margin:12px 0 0";
          note.textContent =
            "字体替代：" +
            substitutions
              .map((font) => font.requestedFamily + " → " + font.selectedFamily)
              .join("；") +
            "。";
          this.documentPlane.append(note);
        }
      } else this.auditFonts();
      finishTextLayout();
      this.resize();
      const count = (this.documentPlane ?? page).querySelectorAll("*").length;
      if (count > (this.options.maxNodes ?? 50000)) {
        (this.documentPlane ?? page).replaceChildren(); this.reviews.clear();
        throw new DocumentError(
          "ResourceLimitExceeded",
          "The active slide exceeds its DOM node budget.",
        );
      }
      if (outgoing && this.presenting) this.animateTransition(outgoing, page, count);
      this.listeners.forEach((listener) => listener(view));
      if (this.options.prewarm !== false) {
        const neighbors = this.neighbors;
        void this.session.ensureChunksLoaded(neighbors)
          .then(() => this.remember(neighbors))
          .catch((error) => this.options.onError?.(error));
      }
    })().catch(error => {
      if (generation === this.generation) {
        (this.documentPlane ?? this.viewport).replaceChildren(); this.reviews.clear();
        this.activePage = undefined; this.currentScene = undefined;
      }
      throw error;
    });
    this.work = operation;
    await operation;
  }
  private observeMedia(work: Promise<unknown>, element: HTMLElement, generation: number): void {
    const safe = work.catch((error) => {
      // An old page can remain mounted while its replacement is loading fonts.
      if (!this.disposed && generation === this.media.activeGeneration && element.isConnected) {
        element.dataset.mediaError = "true";
        element.setAttribute("aria-label", "媒体不可用");
        this.options.onError?.(error);
      }
    });
    this.mediaWork.push(safe);
  }
  auditFonts(resetDiagnostics = true): readonly FontResolution[] {
    if (!this.activePage) return [];
    const resolved = resolvePreviewFontsInScope(
      this.element.ownerDocument,
      this.activePage,
      "[data-office-font-role]",
      this.fontProbes,
    );
    const diagnostics = new Map(
      [...(!resetDiagnostics ? this.fontResults : []), ...[...this.reviews.values()].flatMap(review=>review.fonts)].map(
        (font) => [font.requestedFamily + "\0" + font.selectedFamily, font],
      ),
    );
    for (const font of resolved)
      diagnostics.set(font.requestedFamily + "\0" + font.selectedFamily, font);
    this.fontResults = [...diagnostics.values()];
    return this.fontResults;
  }
  objectElement(nodeId: string): HTMLElement | undefined {
    return [
      ...(this.activePage?.querySelectorAll<HTMLElement>(
        "[data-presentation-object]",
      ) ?? []),
    ].find((node) => node.dataset.nodeId === nodeId);
  }
  async loadTextFonts(families: readonly string[]): Promise<void> {
    if (!this.configuredFonts?.length || !families.length) return;
    const requested = collectDocumentFontNames({
      html: "",
      styles: [
        { css: families.map((family) => "font-family:" + family).join(";") },
      ],
    });
    if (!requested.size) return;
    await loadWordWebFonts(
      this.element.ownerDocument,
      this.configuredFonts,
      requested,
    );
    this.fontProbes.clear();
  }
  setFonts(fonts: readonly WordWebFont[]): void {
    this.fontProbes.clear();
    this.reviews.clear();
    this.configuredFonts = fonts;
    if (this.activePage)
      void this.refresh().catch((error) => this.options.onError?.(error));
  }
  /** Changes only the view; undefined restores the initial Office fit rule. */
  setZoom(value?: number): void {
    if (
      value !== undefined &&
      (!Number.isFinite(value) || value < 0.25 || value > 4)
    )
      throw new DocumentError(
        "InvalidOperation",
        "Slide zoom must be between 25% and 400%.",
      );
    this.requestedZoom = value;
    this.resize();
  }
  setPresenting(enabled: boolean): void {
    if (this.presenting === enabled) return;
    this.clearTransition();
    this.presenting = enabled;
    this.element.toggleAttribute("data-presenting", enabled);
    if (enabled) this.element.scrollTo(0, 0);
    this.resize();
  }
  resize(): void {
    if (!this.activePage || !this.currentScene) return;
    const width = this.element.clientWidth || (this.currentScene.width * 4) / 3,
      height = this.element.clientHeight || (this.currentScene.height * 4) / 3;
    const pageWidth = (this.currentScene.width * 4) / 3,
      pageHeight = (this.currentScene.height * 4) / 3;
    const documentMode = !!this.documentPlane;
    // A single sheet without a report below it fits the window with a
    // fixed screen gutter. Actual notes/comments keep the scrolling layout.
    const paperOnly = this.documentPlane?.childElementCount === 1 ||
      (this.documentPlane?.childElementCount === 2 && this.documentPlane.lastElementChild?.classList.contains("sdk-font-note"));
    this.documentPlane?.toggleAttribute("data-paper-only", paperOnly);
    const scale =
      this.presenting ? Math.min(width / pageWidth, height / pageHeight) : this.requestedZoom ??
      (paperOnly ? Math.max(.25, Math.floor(100 * Math.min(4, (width - 36) / pageWidth, (height - 36) / pageHeight)) / 100) : documentMode
        ? Math.max(
            0.5,
            Math.min(
              1,
              Math.floor(
                Math.min(width / (pageWidth + 48), height / (pageHeight + 48)) *
                  20,
              ) / 20,
            ),
          )
        : Math.max(0.01, Math.min(width / pageWidth, height / pageHeight)));
    if (this.documentPlane) {
      this.activePage.style.transform = "none";
      this.activePage.style.left = "0";
      this.activePage.style.top = "0";
      const paperWidth = pageWidth + (this.presenting || paperOnly ? 0 : 48);
      this.documentPlane.style.width = paperWidth + "px";
      this.documentPlane.style.transform = `scale(${scale})`;
      this.documentPlane.style.left =
        Math.max(0, (width - paperWidth * scale) / 2) + "px";
      this.viewport.style.width =
        Math.max(width, paperWidth * scale) + "px";
      this.viewport.style.height =
        (this.presenting || paperOnly ? pageHeight : this.documentHeight || pageHeight + 48) * scale + "px";
    } else {
      this.activePage.style.transform = `scale(${scale})`;
      this.activePage.style.left = (width - pageWidth * scale) / 2 + "px";
      this.activePage.style.top = (height - pageHeight * scale) / 2 + "px";
    }
    this.activePage.dataset.presentationScale = String(scale);
    if (scale !== this.lastScale) {
      this.lastScale = scale;
      this.resizeListeners.forEach((listener) => listener(scale));
    }
  }
  dispose(): void {
    if (this.disposed) return;
    this.clearTransition();
    this.disposed = true;
    this.generation++;
    for (const off of this.observers.splice(0)) off();
    if (this.frame)
      this.element.ownerDocument.defaultView!.cancelAnimationFrame(this.frame);
    this.frame = 0;
    if (this.ownMedia) this.media.dispose();
    else this.media.beginSlide();
    this.listeners.clear();
    this.resizeListeners.clear();
    this.fontProbes.clear();
    this.fontResults = [];
    this.reviews.clear();
    this.recent.clear(); this.reviewChunks.clear(); this.loadingReviews.clear();
    this.viewport.replaceChildren();
    this.root.replaceChildren();
    this.element.remove();
    this.activePage = undefined;
    this.currentScene = undefined;
  }
}
export function mountPresentationStage(
  container: HTMLElement,
  session: PresentationKernelSession,
  options?: PresentationStageOptions,
): PresentationStage {
  return new PresentationStage(container, session, options);
}
