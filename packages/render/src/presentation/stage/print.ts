import { DocumentError, encodeThemeCss } from "@doffi/core";
import type { PresentationKernelSession } from "@doffi/core";
import { renderLimits } from "../../contracts.js";
import type { FontResolution, RenderedSlide, LayoutFieldResult, RenderLimits } from "../../contracts.js";
import { resolvePreviewFontsInScope } from "../../fonts.js";
import type { WordWebFont } from "../../fonts.js";
import { FontProbeCache } from "../../font-probe-cache.js";
import { PresentationMediaScheduler } from "./media-scheduler.js";
import type { PresentationMediaSchedulerOptions } from "./media-scheduler.js";
import { PresentationV3SceneBuilder } from "./scene.js";
import { PRESENTATION_V3_BASE_CSS, loadPresentationV3Fonts, paintPresentationV3Slide } from "./slide-painter.js";

export interface PresentationV3PrintOptions {
  readonly container?: HTMLElement;
  readonly document?: Document;
  readonly fonts?: readonly WordWebFont[];
  readonly limits?: Partial<RenderLimits>;
  readonly mediaOptions?: PresentationMediaSchedulerOptions;
}
export interface PresentationV3PrintDocument {
  readonly element: HTMLElement;
  readonly pages: readonly HTMLElement[];
  readonly slides: readonly (RenderedSlide & { readonly number: number })[];
  readonly fields: readonly LayoutFieldResult[];
  readonly nodePages: Readonly<Record<string, readonly string[]>>;
  readonly fonts: readonly FontResolution[];
  dispose(): void;
}
/** Complete, read-only output uses the stage's scene builder and slide painter. */
export async function renderPresentationV3Print(session: PresentationKernelSession, options: PresentationV3PrintOptions = {}): Promise<PresentationV3PrintDocument> {
  const document = options.document ?? options.container?.ownerDocument ?? globalThis.document;
  if (!document) throw new DocumentError("InvalidOperation", "Presentation print needs a browser document.");
  const limits = renderLimits(options.limits), descriptors = session.getSlides().filter(slide => !slide.deleted);
  if (descriptors.length > limits.maxPages) throw new DocumentError("ResourceLimitExceeded", "Presentation print exceeds its page budget.");
  const styles = session.getStyles(); encodeThemeCss(styles.themeCss);
  const element = document.createElement("div"), root = element.attachShadow({ mode: "open" });
  element.className = "presentation-v3-print";
  const style = document.createElement("style"), theme = document.createElement("style");
  style.textContent = PRESENTATION_V3_BASE_CSS + ":host{height:auto;min-height:0;background:white;overflow:visible}.presentation-v3-slide{position:relative;break-after:page;break-inside:avoid;margin:0}.presentation-v3-slide:last-child{break-after:auto}";
  theme.dataset.sdkSourceStyles = ""; theme.textContent = styles.themeCss;
  root.append(style, theme); (options.container ?? document.body).append(element);
  const media = new PresentationMediaScheduler(session, options.mediaOptions), generation = media.beginSlide(), probes = new FontProbeCache();
  const pages: HTMLElement[] = [], slides: (RenderedSlide & { number: number })[] = [], fields: LayoutFieldResult[] = [], nodePages: Record<string, string[]> = Object.create(null) as Record<string, string[]>, fonts: FontResolution[] = [];
  const preloaded = new Set(session.loadedChunkIds), acquired: string[] = [];
  const release = async () => {
    if (acquired.length) await session.releaseReadChunks?.(acquired.splice(0));
  };
  let disposed = false;
  const dispose = (): void => { if (disposed) return; disposed = true; media.dispose(); probes.clear(); root.replaceChildren(); element.remove(); };
  try {
    const builder = new PresentationV3SceneBuilder(styles); let totalNodes = 0, top = 0;
    for (const [index, descriptor] of descriptors.entries()) {
      const view = await session.loadSlide(descriptor.chunkId);
      if (!preloaded.has(descriptor.chunkId)) acquired.push(descriptor.chunkId);
      const scene = builder.build(view);
      if (scene.sources.size > limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "A presentation print slide exceeds its source node budget.");
      await loadPresentationV3Fonts(document, scene, options.fonts);
      const page = document.createElement("section"), pageId = "presentation-v3-" + index;
      page.className = "presentation-v3-slide"; page.dataset.officeKind = "slide"; page.dataset.nodeId = descriptor.rootNodeId; page.dataset.slideChunkId = descriptor.chunkId; page.dataset.pageId = pageId;
      root.append(page);
      const pending: Promise<void>[] = []; let mediaError: unknown;
      const finishTextLayout = paintPresentationV3Slide(page, scene, { assets: styles.presentation.assets, media, generation, includeComments: false, svgPrefix: pageId + "-",
        observeMedia: work => { pending.push(work.then(() => {}, error => { mediaError ??= error; })); } });
      fonts.push(...resolvePreviewFontsInScope(document, page, "[data-office-font-role]", probes));
      finishTextLayout();
      const nodes = page.querySelectorAll("*").length + 1; totalNodes += nodes;
      if (nodes > limits.maxNodes || totalNodes > limits.maxPrintNodes) throw new DocumentError("ResourceLimitExceeded", "Presentation print exceeds its DOM node budget.");
      await Promise.all(pending); if (mediaError !== undefined) throw mediaError;
      await Promise.all([...page.querySelectorAll<HTMLImageElement>("img[src]")].map(image => image.decode()));
      const rect = { x: 0, y: top, width: scene.width, height: scene.height };
      top += scene.height;
      slides.push({ number: scene.slideNumber ?? index + 1, slideId: descriptor.slideId, rootNodeId: descriptor.rootNodeId, index, hidden: descriptor.slide.hidden ?? false, rect });
      for (const node of [page, ...page.querySelectorAll<HTMLElement>("[data-node-id]")]) {
        const id = node.dataset.nodeId; if (!id) continue;
        if (node.dataset.officeField === "slidenum" && node.classList.contains("sdk-field-display"))
          fields.push({ fieldNodeId: id, resultNodeIds: [id], value: node.textContent ?? "", kind: "PAGE" });
        const entries = nodePages[id] ??= []; if (!entries.includes(pageId)) entries.push(pageId);
      }
      pages.push(page);
      if (acquired.length >= 12) await release();
    }
    return { element, pages, slides, fields, nodePages, fonts, dispose };
  } catch (error) { dispose(); throw error; }
  finally {
    try { await release(); } catch (error) { dispose(); throw error; }
  }
}
