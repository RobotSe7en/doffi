import { wordNodeChunk } from "@doffi/core";
import { countWordBody, DocumentError, wordNativeText } from "@doffi/core";
import type { WordChunkDescriptor, WordChunkView, WordKernelSession, WordNodeView, WordSourceNode, WordStyles } from "@doffi/core";
import type { WordWebFont } from "../fonts.js";
import { composeWordPageBorders } from "../word-page-borders.js";
import { wordFieldsFromRecords } from "./field-records.js";
import { wordNodePage, wordPageLabel } from "./page-projection.js";
import { buildWordCitationOrder, evaluateWordFieldInstruction, paintWordFieldResult } from "./field-eval.js";
import { tokenizeWordFieldArgs } from "../word-fields-eval.js";
import { pageLabel } from "../page-label.js";
import { instantiateWordDomData, createWordChunkDom, wordDomData, applyWordChunkAncestry } from "./chunk-dom.js";
import type { WordDomData } from "./chunk-dom.js";
import type { WordPageBand } from "./layout-index.js";
import { wordPx } from "./layout-index.js";
import type { WordLayoutIndex } from "./layout-index.js";
import type { OffscreenMeasurePool, WordMeasuredChunk, WordPageFragment } from "./measure-pool.js";

// Layout-only spaces and word joiners must never contribute to source UTF-16
// offsets, native selection/IME reconciliation, clipboard or printed text.
// Native Word paragraphs without explicit widow control can leave a lone
// line at a physical page boundary under single spacing. Multiple and
// exact main-story paragraphs keep two lines. The zero-specificity selector
// gives authored widow control priority over the fallback.
export const WORD_CANVAS_CSS = `.doffi-word-stage [data-word-simple-revision]{box-shadow:inset 2px 0 #ba292e}
.doffi-word-stage [data-word-revision="insert"]{color:#1b6095;text-decoration:underline}
.doffi-word-stage [data-word-revision="delete"]{color:#ba292e;text-decoration:line-through}
.doffi-word-page{color:#000}
.doffi-word-stage[data-word-mac-point-scale] :is(td,th)[style*="--sdk-word-merge-fill"]{
  --sdk-word-merge-base:var(--sdk-word-merge-fill)
}
.doffi-word-stage[data-word-mac-point-scale] :is(td,th)[style*="--sdk-word-merge-fill"] > .sdk-word-continuation-segment{
  background-color:var(--sdk-word-merge-fill)!important
}
.sdk-page-story [data-word-content-control]:not(:focus-within):not(:hover){outline:none!important}
@media print{.sdk-page-story [data-word-content-control]{outline:none!important}}
/* The Mac editing window rasterizes heavier edges than Word's PDF output.
   Limit optical compensation and pixel snapping to the live canvas. */
@media screen and (max-resolution:1.499dppx){
  .doffi-word-stage[data-word-mac-screen] .doffi-word-page{
    --sdk-word-edge-delta:clamp(-0.45px, (var(--sdk-word-pixel,1) - 1) * 1px, 1.75px);
    --sdk-word-mac-stroke:calc(0.53px + max(0px,0.61px - 0.043em) + 0.96 * var(--sdk-word-edge-delta));
    --sdk-word-mac-cjk-stroke:calc(0.45px + max(0px,0.61px - 0.043em) + 0.85 * var(--sdk-word-edge-delta));
    --sdk-word-mac-edge:0.18px;
    --sdk-word-light-stroke:0.03em;
    --sdk-word-light-smoothing:antialiased;
    --sdk-word-mac-display-stroke:0.31px;
    --sdk-word-mac-symbol-stroke:0.6px;
    --sdk-word-mac-rule:1;
    --sdk-word-mac-smoothing:auto
  }
  /* Use grayscale coverage for CJK and repeated tab glyphs. A real CJK
     bold face supplies its own edges. Synthetic weights keep their stroke. */
  .doffi-word-stage[data-word-mac-screen] .doffi-word-page [data-word-script="eastAsia"],
  .doffi-word-stage[data-word-mac-screen] .doffi-word-page [data-word-tab]{
    -webkit-font-smoothing:antialiased
  }
  .doffi-word-stage[data-word-mac-screen] .doffi-word-page [data-sdk-word-script-view][data-word-script="eastAsia"]{
    --sdk-word-mac-edge:0px;
    --sdk-word-mac-smoothing:antialiased
  }
  .doffi-word-stage[data-word-mac-screen][data-word-scaled-down] [data-sdk-word-hairline]{
    stroke-width:calc(0.75px * var(--sdk-word-pixel));
    shape-rendering:crispEdges
  }
}
@media screen and (min-resolution:1.5dppx){
  .doffi-word-stage .doffi-word-page{--sdk-word-hidpi-stroke:min(0.041em,max(0.025em,0.021em + 0.23px,min(0.044em,0.54px)))}
}
.word-main{widows:1;orphans:1;font-kerning:none}
.word-main td,.word-main th{overflow-wrap:anywhere}
.doffi-word-page .doffi-word-fragment[data-word-block-id^="float:"]>[data-word-drawing]{display:block!important}
.doffi-word-page :is(p,h1,h2,h3,h4,h5,h6)[style*="--sdk-word-ink-shift"]>:is([data-word-run],.sdk-number-marker):not([data-sdk-word-graphic-run]){position:relative;top:var(--sdk-word-ink-shift)}

:where(.word-main section > p[data-sdk-word-exact-line],.word-main section > p[data-word-line-rule="auto"][data-sdk-word-auto-line-multiple]:not([data-sdk-word-auto-line-multiple="1"])){widows:2;orphans:2}
[data-sdk-word-autospace]::before{content:" "}span.sdk-word-kinsoku-boundary[aria-hidden="true"]::before{content:"\\2060"}
[data-word-source-node][style*="--word-run-shading"]{background-color:var(--word-run-shading)}:host{display:block;font-family:serif;font-size:12pt}*{box-sizing:border-box}p,h1,h2,h3,h4,h5,h6{margin:0;font-size:inherit;font-weight:inherit;line-height:normal}td,th{padding:0;font-weight:inherit;text-align:inherit;vertical-align:top}p{min-height:1em}.doffi-word-stage{overflow-wrap:normal;position:relative;margin:0 auto}.doffi-word-page{position:absolute;isolation:isolate;overflow:hidden;background:white;box-shadow:0 1px 5px #0003}.doffi-word-body{position:absolute;overflow:hidden;z-index:0}.doffi-word-behind{position:absolute;inset:0;z-index:-1;pointer-events:none}.doffi-word-front{position:absolute;inset:0;z-index:2;pointer-events:none}.doffi-word-front [data-node-id],.doffi-word-behind [data-node-id]{pointer-events:auto}.doffi-word-fragment{position:absolute;display:flow-root}.doffi-word-fragment>*:not(.sdk-word-floating-table){margin-top:0!important;margin-bottom:0!important;margin-left:0!important;margin-right:0!important}.sdk-story-label{display:none}.sdk-auxiliary{display:block}.sdk-page-gap{visibility:hidden}.sdk-field-display.sdk-field-lines{display:block;width:100%}.sdk-field-line{display:flex;align-items:baseline;box-sizing:border-box}.sdk-field-line-leader{flex:1;opacity:.75;overflow:hidden}.sdk-page-story{position:absolute;overflow:hidden}.sdk-line-numbers{position:absolute;left:0;top:0;pointer-events:none;font-size:10pt;line-height:1;color:#555;z-index:3}.sdk-line-number{position:absolute;right:0;text-align:right}.doffi-word-fragment img{max-width:100%}.doffi-word-page [data-word-break]{display:none}
[data-sdk-word-hidden="true"]{display:none}:host([data-doffi-show-marks]) [data-sdk-word-hidden="true"]{display:inline;text-decoration-line:underline;text-decoration-style:dotted;text-decoration-color:#666}
[data-word-layout-mode="continuous"] .doffi-word-page,[data-word-layout-mode="draft"] .doffi-word-page{box-shadow:none;background:white}[data-word-layout-mode="draft"] .sdk-auxiliary,[data-word-layout-mode="draft"] .sdk-page-story{display:none!important}
[data-word-draft-break]::before{content:"···分页符···";color:#777;font:11px sans-serif}[data-word-draft-break="column"]::before{content:"···分栏符···"}`;
export function createWordChunkLayer(document: Document, chunkId: string, layer: "body" | "behind" | "front", view: WordChunkView | undefined, descriptor: WordChunkDescriptor, styles: WordStyles): { chunk: HTMLElement; flow: HTMLElement } {
  const chunk = document.createElement("div"), article = document.createElement("article"), main = document.createElement("div"), flow = document.createElement("section");
  chunk.dataset.wordChunkId = chunkId; chunk.dataset.wordLayer = layer;
  article.dataset.officeKind = "document"; main.dataset.officeStory = "main";
  if (view) applyWordChunkAncestry(chunk, article, main, flow, view, descriptor, styles);
  article.append(main); main.append(flow); chunk.append(article);
  return { chunk, flow };
}
interface Media { url: string; refs: number; release(): void; owned: boolean }
/** URL ownership is per render surface; byte eviction remains the session's
 * AssetCacheManager LRU. Only attached page images acquire media references. */
export class WordPagePainter {
  private readonly media = new Map<string, Media>();
  private readonly pending = new Map<string, Promise<void>>();
  private disposed = false;
  private readonly storySignatures = new WeakMap<HTMLElement, readonly unknown[]>();
  constructor(readonly session: WordKernelSession, readonly index: WordLayoutIndex, readonly pool: OffscreenMeasurePool, readonly fonts: readonly WordWebFont[] | undefined = undefined) {}
  private paintFragments(band: WordPageBand, layers: Record<"body" | "behind" | "front", HTMLElement>, only?: ReadonlySet<WordPageFragment>): void {
    const { body, behind, front } = layers, document = body.ownerDocument;
    for (const slice of band.chunkSlices) {
      const result = this.pool.get(slice.chunkId); if (!result) continue;
      const localPage = band.pageIndex - this.index.firstPageForChunk(slice.chunkId);
      const fragments = result.fragments.filter(fragment => fragment.page === localPage && (!only || only.has(fragment)));
      if (only && !fragments.length) continue;
      const bodyFragments = fragments.filter(fragment => !fragment.layer || fragment.layer === "body");
      const projected = this.index.descriptor(slice.chunkId).tableRows && bodyFragments.length
        ? [tablePageSlice(bodyFragments, this.index.getChunk(slice.chunkId).heightPx), ...fragments.filter(fragment => fragment.layer && fragment.layer !== "body")] : fragments;
      for (const [layer, parent] of [["body", body], ["behind", behind], ["front", front]] as const) {
        if ((only || layer !== "body") && !projected.some(fragment => (fragment.layer ?? "body") === layer)) continue;
        const { chunk, flow } = createWordChunkLayer(document, slice.chunkId, layer, this.session.getChunk(slice.chunkId), this.index.descriptor(slice.chunkId), this.session.getStyles());
        parent.append(chunk);
        for (const fragment of projected) {
          if ((fragment.layer ?? "body") !== layer) continue;
          const wrapper = document.createElement("div"); wrapper.className = "doffi-word-fragment"; wrapper.dataset.wordBlockId = fragment.blockId; wrapper.dataset.wordLayer = layer;
          wrapper.style.cssText = `top:${fragment.topPx}px;left:${fragment.leftPx}px;width:${fragment.widthPx}px`;
          wrapper.append(instantiateWordDomData(document, fragment.data));
          if (layer !== "body" && wrapper.firstElementChild?.matches('[data-sdk-word-height="0"],[data-sdk-word-width="0"]')) {
            // Preserve fractional anchors for print. Mac Word centers a
            // one-pixel rule on the nearest pixel in its editing window.
            const svg = wrapper.firstElementChild.querySelector("svg");
            if (svg) {
              const x = fragment.leftPx - Math.round(fragment.leftPx);
              const y = fragment.topPx - Math.round(fragment.topPx);
              svg.style.left = -x + "px";
              svg.style.top = -y + "px";
              svg.style.transform = `translate(${x}px,${y}px)`;
              // Keep the SVG viewport, selection and print coordinates fixed.
              // Only the painted 0.75 pt path moves. Its local units are pt.
              const object = wrapper.firstElementChild;
              const rule = svg.querySelector<SVGPathElement>('path[stroke-width="0.75"]');
              if (rule) {
                rule.setAttribute("data-sdk-word-hairline", "");
                const center = (offset: number): number => ((offset < 0 ? -0.5 : 0.5) - offset) * 0.75;
                const dx = object.getAttribute("data-sdk-word-width") === "0" ? center(x) : 0;
                const dy = object.getAttribute("data-sdk-word-height") === "0" ? center(y) : 0;
                rule.style.transform = `translate(calc(${dx}px * var(--sdk-word-mac-rule,0)),calc(${dy}px * var(--sdk-word-mac-rule,0)))`;
              }
            }
          }
          flow.append(wrapper);
        }
      }
    }
  }
  /** In a continuous band the active paragraph can be measured before
   * preceding chunks. Insert newly discovered prefixes and adjust offsets
   * without replacing live input nodes or increasing the DOM allowance. */
  refinePinnedFlow(surface:HTMLElement,band:WordPageBand,budget:number):boolean {
    if (band.chunkSlices.some(slice => this.index.descriptor(slice.chunkId).tableRows)) return false;
    const create = () => surface.ownerDocument.createElement("div");
    const layers = { body: create(), behind: create(), front: create() };
    this.paintFragments(band,layers);
    const commit: (()=>void)[] = [];
    for (const [name,layer] of Object.entries(layers)) {
      const host=surface.querySelector<HTMLElement>(":scope > .doffi-word-"+name)!;
      let before:Element|null=null;
      for(const chunk of [...layer.children].reverse() as HTMLElement[]){
        const existing = [...host.children].find(item => (item as HTMLElement).dataset.wordChunkId===chunk.dataset.wordChunkId);
        if(!existing){
          budget-=1+chunk.querySelectorAll("*").length;
          const next=before;
          commit.push(()=>host.insertBefore(chunk,next));
          before=chunk;
          continue;
        }
        before=existing;
        const flow=existing.querySelector("article > div > section")!;
        const sources=new Map([...flow.children].map(el=>[(el as HTMLElement).dataset.wordBlockId,el as HTMLElement]));
        let cursor:Element|null=null;
        for(const wrapper of [...chunk.querySelector("article > div > section")!.children].reverse() as HTMLElement[]){
          const source=sources.get(wrapper.dataset.wordBlockId);
          if(source) {
            commit.push(()=>{source.style.cssText=wrapper.style.cssText;});
            cursor=source;
          } else {
            budget-=1+wrapper.querySelectorAll("*").length;
            const next=cursor;
            commit.push(()=>flow.insertBefore(wrapper,next));
            cursor=wrapper;
          }
        }
      }
    }
    if (budget<0) return false;
    for(const apply of commit)apply();
    return true;
  }
  /** Complete a provisional page without detaching a pinned text node. Only
   * immutable suffixes are eligible. Replacements wait for normal unpin. */
  appendFragments(page: WordPaintedPage, band: WordPageBand, suffix: readonly WordPageFragment[], budget: number): boolean {
    if (band.chunkSlices.some(slice => this.index.descriptor(slice.chunkId).tableRows)) return false;
    const surface = page.element, create = () => surface.ownerDocument.createElement("div");
    const layers = { body: create(), behind: create(), front: create() };
    this.paintFragments(band, layers, new Set(suffix));
    const count = Object.values(layers).reduce((n, layer) => n + layer.querySelectorAll("*").length, 0);
    if (count > budget) return false;
    for (const [layer, container] of Object.entries(layers)) {
      const host = surface.querySelector<HTMLElement>(":scope > .doffi-word-" + layer)!;
      for (const chunk of [...container.children] as HTMLElement[]) {
        const matching = [...host.children].find(item => (item as HTMLElement).dataset.wordChunkId === chunk.dataset.wordChunkId);
        const flow = matching?.querySelector("article > div > section"), additions = chunk.querySelector("article > div > section");
        if (flow && additions) flow.append(...additions.childNodes);
        else host.append(chunk);
      }
    }
    return true;
  }
  async page(document: Document, band: WordPageBand): Promise<WordPaintedPage> {
    let page: HTMLElement = document.createElement("div");
    const body = document.createElement("div"), behind = document.createElement("div"), front = document.createElement("div");
    page.className = "doffi-word-page"; page.dataset.wordPageIndex = String(band.pageIndex);
    page.style.cssText = `top:${band.rect.y}px;width:${band.rect.width}px;height:${band.rect.height}px`;
    body.className = "doffi-word-body";
    body.style.cssText = `left:${wordPx(band.setup.margins.left)}px;top:${wordPx(band.setup.margins.top)}px;width:${wordPx(band.setup.width - band.setup.margins.left - band.setup.margins.right)}px;height:${wordPx(band.setup.height - band.setup.margins.top - band.setup.margins.bottom)}px`;
    behind.className = "doffi-word-behind"; front.className = "doffi-word-front";
    page.append(behind, body, front);
    this.paintFragments(band, { body, behind, front });
    // Native table edges may extend into the side margins. The page still
    // clips the paper edges, and the text area still clips vertically.
    if (body.querySelector("table")) {
      body.style.overflow = "visible";
      body.style.clipPath = `inset(0 ${-wordPx(band.setup.margins.right)}px 0 ${-wordPx(band.setup.margins.left)}px)`;
    }
    if (!this.index.draft) await this.stories(page, band);
    await this.fields(page, band);
    const metadata = this.session.getStyles().word.metadata, section = metadata.sections[band.sectionIndex]!;
    if (!this.index.draft && metadata.word?.pageBackground?.color) page.style.backgroundColor = "#" + metadata.word.pageBackground.color;
    const verticalInset = this.index.draft ? 0 : this.verticalInset(band);
    if (verticalInset) body.style.top = wordPx(band.setup.margins.top) + verticalInset + "px";
    if (!this.index.draft) {
      this.lineNumbers(page, band, verticalInset);
      composeWordPageBorders(document, page, page, front, { pageId: "doffi-word-" + band.pageIndex, index: band.pageIndex, sectionId: section.sectionId, number: band.pageIndex + 1, label: String(band.pageIndex + 1), rect: { x: 0, y: 0, width: band.setup.width, height: band.setup.height }, setup: band.setup, blank: false }, section.pageBorders, band.sectionPageIndex === 0, metadata.word);
    }
    const releases = new Map<HTMLImageElement,()=>void>(), activated = new WeakSet<HTMLImageElement>(); let dead = false;
    return { get element(): HTMLElement { return page; }, reuseSurface: (surface: HTMLElement): void => {
      if (surface === page) return;
      surface.className = page.className; surface.style.cssText = page.style.cssText; surface.dataset.wordPageIndex = page.dataset.wordPageIndex!;
      // CSSOM serializes lengths with reduced decimal precision. Restore the
      // measured dimensions instead of reparsing rounded CSS text, which can
      // shift paper edges and bottom-anchored stories by a layout quantum.
      surface.style.width = band.rect.width + "px"; surface.style.height = band.rect.height + "px";
      surface.replaceChildren(...page.childNodes);
      const storySignature = this.storySignatures.get(page); if (storySignature) this.storySignatures.set(surface, storySignature);
      page = surface;
    }, dispose: (removeElement = true) => { if (dead) return; dead = true; for (const release of releases.values()) release(); if (removeElement) page.remove(); }, ...{
      // The canvas explicitly starts media after committing a page to the stage.
      activate: async () => {
        for(const [image,release] of releases) if(!page.contains(image)) { release(); releases.delete(image); }
        for (const image of page.querySelectorAll<HTMLImageElement>("img[data-word-asset-sha256]")) {
          if (activated.has(image)) continue;
          activated.add(image);
          const sha = image.dataset.wordAssetSha256!;
          if (!this.media.has(sha)) {
            let pending = this.pending.get(sha);
            if (!pending) {
              const unpin = this.session.assetCache.pin(sha);
              pending = this.session.loadAsset(sha).then(asset => {
                if (!asset.mimeType.startsWith("image/")) throw new DocumentError("InvalidDocument", "Page media is not an image.");
                const owned = asset.url === undefined, bytes = new Uint8Array(asset.bytes);
                const url = asset.url ?? URL.createObjectURL(new Blob([bytes], { type: asset.mimeType }));
                if (this.disposed) { if (owned) URL.revokeObjectURL(url); unpin(); return; }
                this.media.set(sha, { url, refs: 0, release: unpin, owned });
              }).catch(error => { unpin(); throw error; }).finally(() => { this.pending.delete(sha); });
              this.pending.set(sha, pending);
            }
            await pending;
          }
          const entry = this.media.get(sha);
          if (!entry || dead || this.disposed || !page.contains(image)) { if (entry && !entry.refs) this.release(sha, entry); continue; }
          entry.refs++; image.src = entry.url;
          releases.set(image,() => { if (--entry.refs === 0) this.release(sha, entry); });
        }
      },
    } };
  }
  private pageFragments(band: WordPageBand): readonly WordPageFragment[] {
    return band.chunkSlices.flatMap(slice => this.pool.get(slice.chunkId)?.fragments.filter(fragment => fragment.page === band.pageIndex - this.index.firstPageForChunk(slice.chunkId) && (!fragment.layer || fragment.layer === "body")) ?? []);
  }
  private verticalInset(band: WordPageBand): number {
    const align = this.session.getStyles().word.metadata.sections[band.sectionIndex]?.verticalAlign;
    if (align !== "center" && align !== "bottom") return 0;
    const area = wordPx(band.setup.height - band.setup.margins.top - band.setup.margins.bottom);
    const bottom = Math.max(0, ...this.pageFragments(band).map(fragment => fragment.topPx + (fragment.heightPx ?? 0)));
    return Math.max(0, area - bottom) / (align === "center" ? 2 : 1);
  }
  private linePrefix = [0];
  private lineVersion = -1;
  private lineSections?: WordStyles["word"]["metadata"]["sections"];
  private lineNumbers(page: HTMLElement, band: WordPageBand, verticalInset: number): void {
    const section = this.session.getStyles().word.metadata.sections[band.sectionIndex]!, settings = section.lineNumbers;
    if (!settings) return;
    let ordinal = settings.start ?? 1;
    if (settings.restart !== "newPage" && settings.restart !== undefined) {
      const sections = this.session.getStyles().word.metadata.sections;
      if (this.lineVersion !== this.index.version || this.lineSections !== sections) {
        this.linePrefix.length = 1;
        this.lineVersion = this.index.version;
        this.lineSections = sections;
      }
      while (this.linePrefix.length <= band.pageIndex) {
        const i = this.linePrefix.length - 1, previous = this.index.page(i);
        const count = sections[previous.sectionIndex]?.lineNumbers
          ? this.pageFragments(previous).reduce((sum, fragment) => sum + (fragment.lineBands?.length ?? 0), 0) : 0;
        this.linePrefix.push(this.linePrefix[i]! + count);
      }
      const start = settings.restart === "newSection" ? band.pageIndex - band.sectionPageIndex : 0;
      ordinal += this.linePrefix[band.pageIndex]! - this.linePrefix[start]!;
    }
    const container = page.ownerDocument.createElement("div"); container.className = "sdk-line-numbers"; container.setAttribute("aria-hidden", "true");
    container.style.width = wordPx(Math.max(8, band.setup.margins.left - (settings.distance ?? 18))) + "px";
    const bands = this.pageFragments(band).flatMap(fragment => fragment.lineBands ?? []).sort((a, b) => a.top - b.top);
    for (const line of bands) {
      const value = ordinal++; if (value % Math.max(1, settings.countBy ?? 1)) continue;
      const label = page.ownerDocument.createElement("span"); label.className = "sdk-line-number"; label.textContent = String(value);
      label.style.top = wordPx(band.setup.margins.top) + verticalInset + (line.top + line.bottom) / 2 - wordPx(5) + "px"; container.append(label);
    }
    if (container.childElementCount) page.append(container);
  }
  private release(sha: string, entry: Media): void { if (entry.owned) URL.revokeObjectURL(entry.url); entry.release(); this.media.delete(sha); }
  /** Refresh only changed auxiliary source while an input pin retains body DOM.
   * Compare immutable story views and layout inputs without serializing HTML. Never load body
   * chunks outside the referenced stories. The canvas defers this during IME. */
  async refreshStories(page: HTMLElement, band: WordPageBand, maxStoryNodes: number = this.pool.limits.maxNodes): Promise<boolean> {
    if (this.index.draft) return false;
    const snapshot = await this.storySnapshot(band), { signature } = snapshot, old = this.storySignatures.get(page);
    if (old && old.length === signature.length && old.every((item, i) => item === signature[i])) return false;
    // Only a changed story needs its own node budget. The remaining page
    // allowance already excludes every existing descendant of this surface.
    for (const root of page.querySelectorAll(":scope > .sdk-page-story,:scope > [data-word-watermark]")) maxStoryNodes += root.querySelectorAll("*").length + 1;
    const candidate = page.ownerDocument.createElement("div");
    await this.stories(candidate, band, snapshot);
    if (candidate.querySelectorAll("*").length > maxStoryNodes) throw new DocumentError("ResourceLimitExceeded", "Word page stories exceed the mounted node budget.");
    await this.fields(candidate, band, maxStoryNodes);
    if (candidate.querySelectorAll("*").length > maxStoryNodes) throw new DocumentError("ResourceLimitExceeded", "Word page stories exceed the mounted node budget.");
    for (const root of page.querySelectorAll(":scope > .sdk-page-story,:scope > [data-word-watermark]")) root.remove();
    page.append(...candidate.childNodes);
    const next = this.storySignatures.get(candidate); if (next) this.storySignatures.set(page, next);
    return true;
  }
  private async storySnapshot(band: WordPageBand) {
    const stories: { kind: "header" | "footer"; id: string; parts: { descriptor: WordChunkDescriptor; view: WordChunkView; blocks: readonly WordNodeView[] }[] }[] = [];
    const styles = this.session.getStyles(), section = styles.word.metadata.sections[band.sectionIndex]!, values: unknown[] = [styles.themeCss, styles.word.assets, band.setup.width, band.setup.margins.left, band.setup.margins.right, section.headerDistance, section.footerDistance];
    for (const kind of ["header", "footer"] as const) {
      const refs = kind === "header" ? section.headers : section.footers;
      const id = section.differentFirstPage && band.sectionPageIndex === 0 ? refs?.first :
        styles.word.metadata.word?.evenAndOddHeaders && band.pageIndex % 2 === 1 ? refs?.even : refs?.default;
      if (!id) { values.push(kind, null); continue; }
      const story = styles.word.metadata.word?.stories.find(item => item.storyId === id), descriptors = styles.word.chunks.filter(item => item.storyIds.includes(id));
      const views = await this.session.ensureChunksLoaded(descriptors.map(item => item.chunkId));
      const parts = views.map((view, index) => ({
        view, descriptor: descriptors[index]!,
        blocks: story ? [view.nodes.get(story.rootNodeId)].filter((node): node is WordNodeView => !!node) : view.blocks,
      }));
      if (parts.some(part => part.blocks.length)) stories.push({ kind, id, parts });
      values.push(kind, id, story?.rootNodeId, ...views);
    }
    const marks=new Map<string,{drawing:ReturnType<WordKernelSession["getDrawings"]>[number];text?:string}>();
    for(const story of stories) for(const {view,blocks} of story.parts) {
      if(story.kind!=="header") continue;
      const belongs=(node:WordNodeView,id:string):boolean=>!!node.runs?.some(run=>run.embed?.source.attributes["data-node-id"]===id)||node.children.some(child=>belongs(child,id));
      for(const record of view.records) {
        if(record.field!=="drawings") continue;
        const drawing=record.value as unknown as ReturnType<WordKernelSession["getDrawings"]>[number];
        if(!drawing.watermark || drawing.layout.hidden || !blocks.some(block=>belongs(block,drawing.nodeId))) continue;
        if(drawing.kind==="image") marks.set(drawing.nodeId,{drawing});
        else if ("textStoryId" in drawing && drawing.textStoryId) {
          const textStory=styles.word.metadata.word?.stories.find(s=>s.storyId===drawing.textStoryId);
          if(!textStory) continue;
          const views=await this.session.ensureChunksLoaded(styles.word.chunks.filter(c=>c.storyIds.includes(textStory.storyId)).map(c=>c.chunkId));
          const content=(node:WordNodeView):string=>node.runs?wordNativeText(node):node.children.map(content).join("");
          const text=views.map(v=>v.nodes.get(textStory.rootNodeId)).map(root=>root?content(root):"").join("");
          marks.set(drawing.nodeId,{drawing,text});values.push(...views);
        }
      }
    }
    return { styles, section, stories, marks, signature: values };
  }
  // Measure a repeating story with the body font, script and paragraph
  // pipeline once. Page-specific fields are evaluated on the copies below.
  private readonly storyLayouts = new WeakMap<WordNodeView, {
    view: WordChunkView; styles: WordStyles; width: number; sectionIndex: number; blocks: WordDomData[];
  }>();
  private async storyLayout(view: WordChunkView, descriptor: WordChunkDescriptor, blocks: readonly WordNodeView[], styles: WordStyles, band: WordPageBand): Promise<WordDomData[]> {
    const first = blocks[0];
    if (!first) return [];
    const width = wordPx(band.setup.width - band.setup.margins.left - band.setup.margins.right);
    const cached = this.storyLayouts.get(first);
    if (cached?.view === view && cached.styles === styles && cached.width === width && cached.sectionIndex === band.sectionIndex) return cached.blocks;
    // The pool clears its children after each body slice. A sibling keeps
    // this measurement connected while its own fonts are loading.
    const host = this.pool.element.cloneNode(false) as HTMLElement;
    host.removeAttribute("data-word-measure-pool");
    this.pool.element.after(host);
    try {
      const dom = await createWordChunkDom(host.ownerDocument, host, view, styles, { ...descriptor, sectionIndex: band.sectionIndex }, {
        blocks, flowWidthPx: width, sharedThemeStyle: this.pool.theme, limits: this.pool.limits, ...(this.fonts ? { fonts: this.fonts } : {}),
      });
      try {
        const data = [...dom.flow.children].filter(node => !node.classList.contains("sdk-story-label")).map(wordDomData);
        this.storyLayouts.set(first, { view, styles, width, sectionIndex: band.sectionIndex, blocks: data });
        return data;
      } finally { dom.dispose(); }
    } finally { host.remove(); }
  }
  private async stories(page: HTMLElement, band: WordPageBand, prepared?: Awaited<ReturnType<WordPagePainter["storySnapshot"]>>): Promise<void> {
    const { styles, section, stories, marks, signature } = prepared ?? await this.storySnapshot(band);
    if (!stories.length) { this.storySignatures.set(page, signature); return; }
    for (const { kind, id, parts } of stories) {
      const root = page.ownerDocument.createElement("div"); root.className = "sdk-page-story"; root.dataset.officeStory = kind;
      root.style.cssText = `left:${wordPx(band.setup.margins.left)}px;width:${wordPx(band.setup.width - band.setup.margins.left - band.setup.margins.right)}px;${kind === "header" ? "top" : "bottom"}:${wordPx((kind === "header" ? section.headerDistance : section.footerDistance) ?? 36)}px`;
      for (const { view, descriptor, blocks } of parts) {
        const { chunk, flow } = createWordChunkLayer(page.ownerDocument, view.chunkId, "body", view, descriptor, styles);
        chunk.dataset.wordStoryId = id;
        for (const data of await this.storyLayout(view, descriptor, blocks, styles, band)) flow.append(instantiateWordDomData(page.ownerDocument, data));
        root.append(chunk);
      }
      if(marks.size && kind==="header") for(const node of root.querySelectorAll<HTMLElement>("[data-word-drawing]")) {
        const mark=marks.get(node.dataset.nodeId!);
        if(!mark) continue;
        const {width,height,rotation}=mark.drawing.geometry;
        node.dataset.wordWatermark=id;
        node.setAttribute("aria-hidden","true");
        node.style.cssText="position:absolute;left:50%;top:50%;z-index:-1;display:flex;align-items:center;justify-content:center;white-space:nowrap;color:#c0c0c0;pointer-events:none;";
        node.style.width=width+"pt";
        node.style.height=height+"pt";
        node.style.transform="translate(-50%,-50%) rotate("+rotation+"deg)";
        if(mark.text!==undefined) {
          node.textContent=mark.text;
          node.style.fontSize=Math.max(1,Math.min(height*.65,width/(Array.from(mark.text).length+1)))+"pt";
        }
        page.append(node);
      }
      root.dataset.wordStoryChunks = parts.map(part => part.view.chunkId).join(" ");
      page.append(root);
    }
    this.storySignatures.set(page, signature);
  }
  private localFields(page: HTMLElement, band: WordPageBand) {
    const chunks = new Set(band.chunkSlices.map(s => s.chunkId));
    for (const story of page.querySelectorAll<HTMLElement>("[data-word-story-chunks]")) for (const id of story.dataset.wordStoryChunks!.split(" ")) chunks.add(id);
    return wordFieldsFromRecords(this.session.getStyles().word.metadata.word?.fields ?? [], [...chunks].flatMap(id => this.session.getChunk(id)?.records ?? []));
  }
  // Multi-page paragraphs and tables can put a marker far beyond their
  // first page. Cache local offsets so an earlier page shift stays cheap.
  private readonly markers = new WeakMap<WordMeasuredChunk, Map<string, number>>();
  private markerOffsets(chunk: WordMeasuredChunk, owners: ReadonlyMap<string, string>): Map<string, number> {
    const cached = this.markers.get(chunk);
    if (cached) return cached;
    const offsets = new Map<string, number>();
    const collect = (data: WordDomData, page: number): void => {
      const id = data.attrs["data-node-id"];
      if (id && owners.has(id) && !offsets.has(id)) offsets.set(id, page);
      for (const child of data.children) if (typeof child !== "string") collect(child, page);
    };
    for (const fragment of chunk.fragments) collect(fragment.data, fragment.page);
    this.markers.set(chunk, offsets);
    return offsets;
  }
  async fields(page: HTMLElement, band: WordPageBand, maxNodes: number = this.pool.limits.maxNodes): Promise<void> {
    if (this.index.draft) return;
    const local = this.localFields(page, band);
    const needsCount = local.some(field => /\bNUM(?:WORDS|CHARS)\b/i.test(field.instruction));
    const directory = local.some(field => !field.locked && /^\s*(INDEX|TOA)\b/i.test(field.instruction) &&
      (field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId]).some(id =>
        page.querySelector('[data-node-id="' + CSS.escape(id) + '"]')));
    if (needsCount || directory) {
      const needed = this.session.getStyles().word.chunks.filter(chunk =>
        chunk.sectionIndex !== undefined && (needsCount || chunk.hasDirectoryEntries !== false) && !this.session.getChunk(chunk.chunkId));
      if (needed.length) await this.session.ensureChunksLoaded(needed.map(chunk => chunk.chunkId));
    }
    if (directory) {
      // A marker's page depends on the measured advance of the body before
      // it. Stop at the last marker, leaving unrelated later chunks cold.
      const chunks = this.session.getStyles().word.chunks;
      for (let i = chunks.length - 1; i >= 0; i--) {
        const chunk = chunks[i]!;
        if (chunk.sectionIndex === undefined || !chunk.hasDirectoryEntries) continue;
        await this.pool.measureThrough(chunk.chunkId);
        break;
      }
    }
    const metadata = this.session.getStyles().word.metadata, section = metadata.sections[band.sectionIndex]!;
    for (const label of page.querySelectorAll<HTMLElement>(".sdk-field-page[data-word-toc-target],[data-word-toc-target] .sdk-field-page,[data-word-toc-target] .sdk-field-line-page")) {
      const target = label.dataset.wordTocTarget ?? label.closest<HTMLElement>("[data-word-toc-target]")?.dataset.wordTocTarget;
      const chunkId = target ? wordNodeChunk(this.session.getStyles().word, target) : undefined;
      if (target && chunkId) {
        const view = this.session.getChunk(chunkId), block = view?.blocks.find(node => node.nodeId === target) ?? view?.blocks.find(node => containsSourceNode(node, target));
        label.textContent = wordPageLabel(this.session, this.index, wordNodePage(this.index, chunkId, target, block?.nodeId));
      }
    }
    // Recently inserted fields already belong to the live view even when
    // the persisted node-to-chunk index still describes the previous save.
    const owners = directory ? new Map<string, string>() : undefined;
    const fields = owners ? wordFieldsFromRecords(local, this.session.getStyles().word.chunks.flatMap(chunk => {
      if (chunk.hasDirectoryEntries === false || chunk.sectionIndex === undefined) return [];
      const records = this.session.getChunk(chunk.chunkId)?.records ?? [];
      for (const record of records) if (record.field === "fields")
        owners.set((record.value as unknown as { nodeId: string }).nodeId, chunk.chunkId);
      return records;
    })) : local;
    if (!fields.length) return;
    const fieldMap = new Map(fields.map(field => [field.nodeId, field]));
    const instructionOnly = new Set(fields.flatMap(field => field.instructionFields?.map(item => item.fieldNodeId) ?? []));
    const presentIds = new Set([...page.querySelectorAll<HTMLElement>("[data-node-id]")].map(node => node.dataset.nodeId!));
    let citationOrder: ReturnType<typeof buildWordCitationOrder> | undefined;
    const pageForField = (fieldId: string): { number: number; label: string } => {
      const chunkId = owners?.get(fieldId) ?? wordNodeChunk(this.session.getStyles().word, fieldId);
      if (!chunkId || !this.index.hasChunk(chunkId)) return { number: band.pageIndex + 1, label: wordPageLabel(this.session, this.index, band.pageIndex) };
      const measured = this.pool.get(chunkId);
      if (owners && measured && measured.metrics.pageCount > 1) {
        const offset = this.markerOffsets(measured, owners).get(fieldId);
        if (offset !== undefined) {
          const number = this.index.pageForChunkOffset(chunkId, offset);
          return { number: number + 1, label: wordPageLabel(this.session, this.index, number) };
        }
      }
      const view = this.session.getChunk(chunkId), block = view?.blocks.find(node => containsSourceNode(node, fieldId));
      const index = wordNodePage(this.index, chunkId, fieldId, block?.nodeId);
      return { number: index + 1, label: wordPageLabel(this.session, this.index, index) };
    };
    let counts: ReturnType<typeof countWordBody> | undefined;
    const resolve = (kind: string, instruction: string): string | undefined => {
      if (kind === "NUMWORDS" || kind === "NUMCHARS") {
        counts ??= countWordBody(this.index.chunkIds.map(id => this.session.getChunk(id)!));
        return String(kind === "NUMWORDS" ? counts.words : counts.charactersWithoutSpaces);
      }
      if (kind === "PAGE") return pageLabel((section.pageNumberStart ?? (band.pageIndex - band.sectionPageIndex + 1)) + band.sectionPageIndex, section.pageNumberFormat ?? "decimal");
      if (kind === "NUMPAGES") return String(this.index.pageCount());
      if (kind === "SECTION") return String(band.sectionIndex + 1);
      if (kind === "SECTIONPAGES") return String(this.index.sectionPageCount(band.sectionIndex));
      if (kind === "PAGEREF") {
        const name = tokenizeWordFieldArgs(instruction.replace(/^\s*PAGEREF\s*/i, ""))[0], targets = this.session.getStyles().word.bookmarkTargets, target = name && targets && Object.prototype.hasOwnProperty.call(targets, name) ? targets[name] : undefined;
        if (target) return wordPageLabel(this.session, this.index, wordNodePage(this.index, target.chunkId, target.startNodeId, target.blockNodeId));
      }
      if (kind === "STYLEREF") return this.styleReference(page, band, instruction);
      if (kind === "DOCPROPERTY") {
        const name = tokenizeWordFieldArgs(instruction.replace(/^\s*DOCPROPERTY\s*/i, ""))[0]?.toLowerCase();
        if (name === "pages") return String(this.index.pageCount());
      }
      return undefined;
    };
    for (const field of fields) {
      const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId];
      if (!ids.some(id => presentIds.has(id))) continue;
      if (instructionOnly.has(field.nodeId)) { paintWordFieldResult(page, field, "", maxNodes); continue; }
      if (field.locked || /^\s*=/.test(field.instruction)) continue;
      // Page/story evaluation also resolves nested PAGE/NUMPAGES instructions.
      // A table formula has already used its complete source matrix in the pool.
      const value = evaluateWordFieldInstruction(field.instruction, { metadata, ...(metadata.word ? { word: metadata.word } : {}), fields, fieldMap, get citationOrder() { return citationOrder ?? (citationOrder = buildWordCitationOrder(fields)); }, fieldId: field.nodeId, pageForField, resolve });
      if (value !== undefined) paintWordFieldResult(page, field, value, maxNodes);
    }
  }
  private styleReference(page: HTMLElement, band: WordPageBand, instruction: string): string | undefined {
    const name = tokenizeWordFieldArgs(instruction.replace(/^\s*STYLEREF\s*/i, ""))[0]; if (!name) return undefined;
    const word = this.session.getStyles().word, style = word.metadata.word?.styles.find(item => item.styleId === name || item.name?.toLowerCase() === name.toLowerCase());
    const heading = /^(?:Heading\s*)?([1-6])$/i.exec(name), level = heading ? Number(heading[1]) : undefined;
    const matches = (tag: string, attrs: Readonly<Record<string, string>>): boolean => level !== undefined
      ? tag === "h" + level || Number(attrs["data-word-outline-level"]) === level - 1
      : attrs["data-word-style"] === (style?.styleId ?? name) || !!style?.cssClass && (attrs.class ?? "").split(/\s+/).includes(style.cssClass);
    const current = [...page.querySelectorAll<HTMLElement>(".doffi-word-body p,.doffi-word-body h1,.doffi-word-body h2,.doffi-word-body h3,.doffi-word-body h4,.doffi-word-body h5,.doffi-word-body h6")]
      .filter(item => matches(item.localName, Object.fromEntries([...item.attributes].map(attr => [attr.name, attr.value]))));
    if (current.length) return (/\\l\b/i.test(instruction) ? current[current.length - 1] : current[0])!.textContent ?? "";
    if (level !== undefined) {
      const outline = this.session.readOutline().filter(item => item.level === level);
      let previous: string | undefined;
      for (const item of outline) {
        const itemPage = wordNodePage(this.index, item.chunkId, item.nodeId);
        if (itemPage > band.pageIndex) break;
        previous = item.title;
      }
      if (previous !== undefined) return previous;
    }
    // Non-heading styles inspect only source chunks already loaded by the host.
    // No page field may turn a cold reference into an implicit whole-doc read.
    let previous: string | undefined;
    for (const id of this.index.chunkIds) {
      if (this.index.firstPageForChunk(id) > band.pageIndex) break;
      const view = this.session.getChunk(id); if (!view) continue;
      for (const node of view.nodes.values()) {
        if (node.text !== undefined && matches(node.tagName, node.attributes) && wordNodePage(this.index, id, node.nodeId) <= band.pageIndex) previous = node.text;
      }
    }
    return previous;
  }

  dispose(): void { if (this.disposed) return; this.disposed = true; for (const [sha, entry] of this.media) this.release(sha, entry); }
}
export interface WordPaintedPage { readonly element: HTMLElement; reuseSurface(surface: HTMLElement): void; dispose(removeElement?: boolean): void; activate(): Promise<void> }

/** One physical table slice per page. Empty rows represent the omitted prefix
 * and suffix; the wrapper cancels the prefix displacement. Header paint remains
 * at the visible page top while the source row identities stay in the slice. */
export function tablePageSlice(fragments: readonly WordPageFragment[], totalHeight: number): WordPageFragment {
  const first = fragments[0]!, offset = first.tableOffsetPx ?? 0, end = fragments[fragments.length - 1]!.tableEndPx ?? totalHeight;
  const headers: WordDomData[] = [], rows: WordDomData[] = [], seenHeaders = new Set<string>();
  const collect = (node: WordDomData, header = false): void => {
    if (node.tag === "tr") {
      if (header || ["data-word-tbl-header", "data-word-repeat-header"].some(key => node.attrs[key] === "true" || node.attrs[key] === "1")) {
        const id = node.attrs["data-node-id"] ?? String(headers.length);
        if (!seenHeaders.has(id)) { seenHeaders.add(id); headers.push(node); }
      } else rows.push(node);
      return;
    }
    for (const child of node.children) if (typeof child !== "string") collect(child, header || node.tag === "thead");
  };
  for (const fragment of fragments) collect(fragment.data);
  const columns = Math.max(1, ...rows.map(row => row.children.reduce((n, cell) => n + (typeof cell === "string" ? 0 : Number(cell.attrs.colspan ?? 1)), 0)));
  const placeholder = (side: string, height: number): WordDomData => ({ tag: "tr", attrs: { "data-word-row-placeholder": side, "aria-hidden": "true", style: `height:${Math.max(0, height)}px` }, children: [{ tag: "td", attrs: { colspan: String(columns), style: `height:${Math.max(0, height)}px;padding:0;border:0;font-size:0;line-height:0` }, children: [] }] });
  const groups = first.data.children.filter((node): node is WordDomData => typeof node !== "string" && node.tag === "colgroup");
  const data: WordDomData = { ...first.data, children: [...groups,
    ...(headers.length ? [{ tag: "thead", attrs: { "data-word-repeated-header": "true", style: `position:relative;top:${offset}px` }, children: headers } satisfies WordDomData] : []),
    { tag: "tbody", attrs: {}, children: [placeholder("before", offset), ...rows, placeholder("after", totalHeight - end)] },
  ] };
  return { ...first, topPx: first.topPx - offset, data };
}

function containsSourceNode(node: WordNodeView, id: string): boolean {
  if (node.nodeId === id || node.children.some(child => containsSourceNode(child, id))) return true;
  const source = (value: WordSourceNode): boolean => value.kind === "element" && (value.attributes["data-node-id"] === id || value.children.some(source));
  return (node.runs ?? []).some(run => run.path.some(source) || !!run.embed && source(run.embed.source));
}
