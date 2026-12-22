import { DocumentError, encodeThemeCss } from "@doffi/core";
import type { WordKernelSession } from "@doffi/core";
import type { FontResolution } from "../contracts.js";
import { renderLimits } from "../contracts.js";
import type { WordWebFont } from "../fonts.js";
import { WordLayoutIndex } from "./layout-index.js";
import { OffscreenMeasurePool } from "./measure-pool.js";
import { WORD_CANVAS_CSS, WordPagePainter } from "./page-dom.js";
import type { WordPaintedPage } from "./page-dom.js";
export interface WordPrintOptions {
  readonly container?: HTMLElement;
  readonly document?: Document;
  readonly fonts?: readonly WordWebFont[];
  /** Maximum source/projected nodes in one bounded measurement unit. */
  readonly maxNodes?: number;
  /** Maximum physical pages, checked before constructing any print page. */
  readonly maxPages?: number;
  readonly maxLayoutPasses?: number;
  /** Cumulative nodes across the materialized physical print pages. */
  readonly maxPrintNodes?: number;
  readonly onSlice?: (durationMs: number) => void;
}
export interface WordPrintDocument {
  readonly element: HTMLElement;
  readonly pages: readonly HTMLElement[];
  readonly layout: WordLayoutIndex;
  readonly fonts: readonly FontResolution[];
  dispose(): void;
}
/** Full output deliberately materializes every physical page. It shares the
 * viewport's inert chunk factory, flow measurements and page projections. */
export async function renderWordPrint(session: WordKernelSession, options: WordPrintOptions = {}): Promise<WordPrintDocument> {
  const document = options.document ?? options.container?.ownerDocument ?? globalThis.document;
  if (!document) throw new DocumentError("InvalidOperation", "Word print needs a browser document.");
  // Measurement and complete-output budgets have different lifetimes: the
  // former caps each reusable unit, the latter caps all physical pages. Check
  // explicit values before attaching either measurement or print DOM.
  const limits = renderLimits({ maxNodes: options.maxNodes ?? 7900, maxPages: options.maxPages ?? 100000,
    maxLayoutPasses: options.maxLayoutPasses ?? 8, maxPrintNodes: options.maxPrintNodes ?? 2_000_000 });
  encodeThemeCss(session.getStyles().themeCss);
  const element = document.createElement("div"), root = element.attachShadow({ mode: "open" }), measureHost = document.createElement("div");
  const style = document.createElement("style");
  style.textContent = WORD_CANVAS_CSS + "@media print{.doffi-word-page{box-shadow:none;margin:0!important}}";
  const theme = document.createElement("style"); theme.dataset.sdkSourceStyles = ""; theme.textContent = session.getStyles().themeCss;
  root.append(style, theme, measureHost); (options.container ?? document.body).append(element);
  const layout = new WordLayoutIndex(session.getStyles().word), painted: WordPaintedPage[] = [];
  let pool: OffscreenMeasurePool | undefined, painter: WordPagePainter | undefined;
  let disposed = false;
  const dispose = (): void => { if (disposed) return; disposed = true; pool?.dispose(); for (const p of painted) p.dispose(); painter?.dispose(); root.replaceChildren(); element.remove(); };
  try {
    // A local batch may span several pages. The complete output quota is
    // checked against the ordered document layout before constructing pages.
    const measurePool = new OffscreenMeasurePool(measureHost, session, layout, {
      checkDirectorySource: options.maxNodes !== undefined,
      limits: { ...limits, maxPages: Math.max(100000, limits.maxPages) }, ...(options.fonts ? { fonts: options.fonts } : {}), ...(options.onSlice ? { onSlice: options.onSlice } : {}), onMeasured: result => { layout.updateChunkMetrics(result.chunkId, result.metrics); } });
    pool = measurePool;
    const pagePainter = new WordPagePainter(session, layout, measurePool, options.fonts);
    painter = pagePainter;
    await measurePool.measureAll();
    if (layout.pageCount() > limits.maxPages) throw new DocumentError("ResourceLimitExceeded", "Word print exceeds its explicit page budget.");
    let nodes = 0;
    for (let i = 0; i < layout.pageCount(); i++) {
      const band = layout.page(i), page = await pagePainter.page(document, band);
      nodes += page.element.querySelectorAll("*").length + 1;
      if (nodes > limits.maxPrintNodes) { page.dispose(); throw new DocumentError("ResourceLimitExceeded", "Word print exceeds its explicit node budget."); }
      page.element.style.position = "relative"; page.element.style.top = "0"; page.element.style.margin = "0 auto 24px"; page.element.style.breakAfter = "page";
      painted.push(page); root.append(page.element); await page.activate();
    }
    const fonts = measurePool.measuredChunkIds.flatMap(id => measurePool.get(id)?.fonts ?? []);
    measurePool.dispose(); measureHost.remove();
    await Promise.all(painted.flatMap(page => [...page.element.querySelectorAll<HTMLImageElement>("img[src]")].map(image => image.decode())));
    return { element, pages: painted.map(p => p.element), layout, fonts, dispose };
  } catch (error) { dispose(); throw error; }
}
