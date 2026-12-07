import { DocumentError } from "@doffi/core";
import type { WordKernelSession } from "@doffi/core";
import type { WordWebFont } from "../fonts.js";
import { composeWordPageBorders } from "../word-page-borders.js";
import { wordV3FieldsFromRecords } from "./field-records.js";
import { wordV3NodePage, wordV3PageLabel } from "./page-projection.js";
import { pageLabel } from "../page-label.js";
import { instantiateWordDomData, instantiateWordNode, applyWordChunkAncestry } from "./chunk-dom.js";
import type { WordDomData } from "./chunk-dom.js";
import type { WordPageBand } from "./layout-index.js";
import { wordPx } from "./layout-index.js";
import type { WordLayoutIndex } from "./layout-index.js";
import type { OffscreenMeasurePool, WordPageFragment } from "./measure-pool.js";

export const WORD_V3_CSS = `:host{display:block;font-family:serif;font-size:12pt}*{box-sizing:border-box}.word-v3-stage{position:relative;margin:0 auto}.word-v3-page{position:absolute;isolation:isolate;overflow:hidden;background:white;box-shadow:0 1px 5px #0003}.word-v3-body{position:absolute;overflow:hidden;z-index:0}.word-v3-behind{position:absolute;inset:0;z-index:-1;pointer-events:none}.word-v3-front{position:absolute;inset:0;z-index:2;pointer-events:none}.word-v3-front [data-node-id],.word-v3-behind [data-node-id]{pointer-events:auto}.word-v3-fragment{position:absolute;display:flow-root}.word-v3-fragment>*:not(.sdk-word-floating-table){margin-top:0!important;margin-bottom:0!important}.sdk-story-label{display:none}.sdk-auxiliary{display:block}.sdk-page-gap{visibility:hidden}.sdk-field-display.sdk-field-lines{display:block;width:100%}.sdk-field-line{display:flex;align-items:baseline;box-sizing:border-box}.sdk-field-line-leader{flex:1;opacity:.75;overflow:hidden}.sdk-page-story{position:absolute;overflow:hidden}.word-v3-fragment img{max-width:100%}.word-v3-page [data-word-break]{display:none}`;
interface Media { url: string; refs: number; release(): void; owned: boolean }
/** URL ownership is per render surface; byte eviction remains the session's
 * AssetCacheManager LRU. Only attached page images acquire media references. */
export class WordPagePainter {
  private readonly media = new Map<string, Media>();
  private readonly pending = new Map<string, Promise<void>>();
  private disposed = false;
  constructor(readonly session: WordKernelSession, readonly index: WordLayoutIndex, readonly pool: OffscreenMeasurePool, readonly fonts: readonly WordWebFont[] | undefined = undefined) {}
  async page(document: Document, band: WordPageBand): Promise<WordPaintedPage> {
    const page = document.createElement("div"), body = document.createElement("div"), behind = document.createElement("div"), front = document.createElement("div");
    page.className = "word-v3-page"; page.dataset.wordPageIndex = String(band.pageIndex);
    page.style.cssText = `top:${band.rect.y}px;width:${band.rect.width}px;height:${band.rect.height}px`;
    body.className = "word-v3-body";
    body.style.cssText = `left:${wordPx(band.setup.margins.left)}px;top:${wordPx(band.setup.margins.top)}px;width:${wordPx(band.setup.width - band.setup.margins.left - band.setup.margins.right)}px;height:${wordPx(band.setup.height - band.setup.margins.top - band.setup.margins.bottom)}px`;
    behind.className = "word-v3-behind"; front.className = "word-v3-front";
    page.append(behind, body, front);
    for (const slice of band.chunkSlices) {
      const result = this.pool.get(slice.chunkId); if (!result) continue;
      const localPage = band.pageIndex - this.index.firstPageForChunk(slice.chunkId);
      const fragments = result.fragments.filter(fragment => fragment.page === localPage);
      const bodyFragments = fragments.filter(fragment => !fragment.layer || fragment.layer === "body");
      const projected = this.index.descriptor(slice.chunkId).tableRows && bodyFragments.length
        ? [tablePageSlice(bodyFragments, this.index.getChunk(slice.chunkId).heightPx), ...fragments.filter(fragment => fragment.layer && fragment.layer !== "body")] : fragments;
      for (const [layer, parent] of [["body", body], ["behind", behind], ["front", front]] as const) {
        const chunk = document.createElement("div"), article = document.createElement("article"), main = document.createElement("div"), flow = document.createElement("section");
        chunk.dataset.wordChunkId = slice.chunkId; chunk.dataset.wordLayer = layer;
        article.dataset.officeKind = "document"; main.dataset.officeStory = "main";
        const view = this.session.getChunk(slice.chunkId);
        if (view) applyWordChunkAncestry(chunk, article, main, flow, view, this.index.descriptor(slice.chunkId), this.session.getStyles());
        article.append(main); main.append(flow); chunk.append(article); parent.append(chunk);
        for (const fragment of projected) {
          if ((fragment.layer ?? "body") !== layer) continue;
          const wrapper = document.createElement("div"); wrapper.className = "word-v3-fragment"; wrapper.dataset.wordBlockId = fragment.blockId; wrapper.dataset.wordLayer = layer;
          wrapper.style.cssText = `top:${fragment.topPx}px;left:${fragment.leftPx}px;width:${fragment.widthPx}px`;
          wrapper.append(instantiateWordDomData(document, fragment.data)); flow.append(wrapper);
        }
      }
    }
    await this.stories(page, band);
    this.fields(page, band);
    const metadata = this.session.getStyles().word.metadata, section = metadata.sections[band.sectionIndex]!;
    composeWordPageBorders(document, page, page, front, { pageId: "word-v3-" + band.pageIndex, index: band.pageIndex, sectionId: section.sectionId, number: band.pageIndex + 1, label: String(band.pageIndex + 1), rect: { x: 0, y: 0, width: band.setup.width, height: band.setup.height }, setup: band.setup, blank: false }, section.pageBorders, band.sectionPageIndex === 0, metadata.word);
    const releases: (() => void)[] = []; let dead = false;
    return { element: page, dispose: () => { if (dead) return; dead = true; for (const release of releases) release(); page.remove(); }, ...{
      // The canvas explicitly starts media after committing a page to the stage.
      activate: async () => {
        for (const image of page.querySelectorAll<HTMLImageElement>("img[data-word-asset-sha256]")) {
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
          if (!entry || dead || this.disposed) { if (entry && !entry.refs) this.release(sha, entry); continue; }
          entry.refs++; image.src = entry.url;
          releases.push(() => { if (--entry.refs === 0) this.release(sha, entry); });
        }
      },
    } };
  }
  private release(sha: string, entry: Media): void { if (entry.owned) URL.revokeObjectURL(entry.url); entry.release(); this.media.delete(sha); }
  private async stories(page: HTMLElement, band: WordPageBand): Promise<void> {
    const styles = this.session.getStyles(), section = styles.word.metadata.sections[band.sectionIndex]!;
    const assets = new Map(Object.values(styles.word.assets).map(a => [a.path, a.sha256]));
    for (const kind of ["header", "footer"] as const) {
      const refs = kind === "header" ? section.headers : section.footers;
      const id = section.differentFirstPage && band.sectionPageIndex === 0 && refs?.first ? refs.first : (band.pageIndex % 2 === 1 ? refs?.even : undefined) ?? refs?.default;
      if (!id) continue;
      const descriptors = styles.word.chunks.filter(d => d.storyIds.includes(id));
      const views = await this.session.ensureChunksLoaded(descriptors.map(d => d.chunkId));
      const root = page.ownerDocument.createElement("div"); root.className = "sdk-page-story"; root.dataset.officeStory = kind;
      root.style.cssText = `left:${wordPx(band.setup.margins.left)}px;width:${wordPx(band.setup.width - band.setup.margins.left - band.setup.margins.right)}px;${kind === "header" ? "top" : "bottom"}:${wordPx((kind === "header" ? section.headerDistance : section.footerDistance) ?? 36)}px`;
      const story = styles.word.metadata.word?.stories.find(s => s.storyId === id);
      for (const view of views) for (const block of view.blocks) if (!story || block.nodeId === story.rootNodeId) root.append(instantiateWordNode(page.ownerDocument, block, assets));
      root.dataset.wordStoryChunks = descriptors.map(d => d.chunkId).join(" ");
      page.append(root);
    }
  }
  fields(page: HTMLElement, band: WordPageBand): void {
    const metadata = this.session.getStyles().word.metadata, section = metadata.sections[band.sectionIndex]!;
    for (const label of page.querySelectorAll<HTMLElement>(".sdk-field-page[data-word-toc-target],[data-word-toc-target] .sdk-field-page,[data-word-toc-target] .sdk-field-line-page")) {
      const target = label.dataset.wordTocTarget ?? label.closest<HTMLElement>("[data-word-toc-target]")?.dataset.wordTocTarget;
      const chunkId = target ? this.session.getStyles().word.nodeChunks[target] : undefined;
      if (target && chunkId) label.textContent = wordV3PageLabel(this.session, this.index, wordV3NodePage(this.index, chunkId, target));
    }
    const chunks = new Set(band.chunkSlices.map(s => s.chunkId));
    for (const story of page.querySelectorAll<HTMLElement>("[data-word-story-chunks]")) for (const id of story.dataset.wordStoryChunks!.split(" ")) chunks.add(id);
    const fields = wordV3FieldsFromRecords(metadata.word?.fields ?? [], [...chunks].flatMap(id => this.session.getChunk(id)?.records ?? []));
    for (const field of fields) {
      const kind = field.instruction.trim().split(/\s+/)[0]?.toUpperCase();
      if (kind !== "PAGE" && kind !== "NUMPAGES") continue;
      const value = kind === "NUMPAGES" ? String(this.index.pageCount()) : pageLabel((section.pageNumberStart ?? (band.pageIndex - band.sectionPageIndex + 1)) + band.sectionPageIndex, section.pageNumberFormat ?? "decimal");
      const ids = field.resultNodeIds?.length ? field.resultNodeIds : [field.nodeId];
      for (const id of ids) for (const element of page.querySelectorAll<HTMLElement>('[data-node-id="' + CSS.escape(id) + '"]')) element.textContent = value;
    }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const [sha, entry] of this.media) this.release(sha, entry); }
}
export interface WordPaintedPage { readonly element: HTMLElement; dispose(): void; activate(): Promise<void> }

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
