import { DocumentError } from "@doffi/core";
import type { DeepReadonly, PageSetup, WordChunkDescriptor, WordSharedData } from "@doffi/core";
import { facingWordPageSetup, wordPageSetup } from "../word-grid.js";

export const WORD_V3_PAGE_GAP = 24;
export const wordPx = (pt: number): number => pt * 4 / 3;
/** Zero-based prefix sums; mutation and lower-bound never enumerate the suffix. */
class Fenwick {
  private readonly tree: Float64Array;
  constructor(readonly values: number[]) {
    this.tree = new Float64Array(values.length + 1);
    for (let i = 1; i <= values.length; i++) {
      this.tree[i] = this.tree[i]! + values[i - 1]!;
      const parent = i + (i & -i);
      if (parent <= values.length) this.tree[parent] = this.tree[parent]! + this.tree[i]!;
    }
  }
  prefix(end: number): number { let sum = 0; for (let i = end; i > 0; i -= i & -i) sum += this.tree[i]!; return sum; }
  total(): number { return this.prefix(this.values.length); }
  set(index: number, value: number): void {
    const delta = value - this.values[index]!; this.values[index] = value;
    for (let i = index + 1; i < this.tree.length; i += i & -i) this.tree[i] = this.tree[i]! + delta;
  }
  atOffset(offset: number): number {
    let index = 0, sum = 0, bit = 1;
    while (bit * 2 < this.tree.length) bit *= 2;
    for (; bit; bit = Math.floor(bit / 2)) {
      const next = index + bit;
      if (next < this.tree.length && sum + this.tree[next]! <= offset) { index = next; sum += this.tree[next]!; }
    }
    return Math.min(index, this.values.length - 1);
  }
}
export interface WordBlockMetrics {
  readonly blockId: string;
  /** Page ordinals relative to the first page touched by this chunk. */
  readonly startPage: number;
  readonly endPage: number;
  readonly relTopPx: number;
  readonly heightPx: number;
  readonly splitOffsets: readonly number[];
}
export interface WordChunkMetrics {
  readonly estimated: boolean;
  /** Advance on the physical page-pitch axis, including fragmentation gaps. */
  readonly heightPx: number;
  readonly pageCount: number;
  readonly blocks: readonly WordBlockMetrics[];
  readonly startInsetPx?: number;
  /** Adjacent paragraph margins already included in the preceding advance. */
  readonly precedingMarginPx?: number;
  readonly trailingMarginPx?: number;
}
export interface WordChunkLayout extends WordChunkMetrics {
  readonly chunkId: string;
  readonly sectionIndex: number;
}
export interface WordChunkSlice { readonly chunkId: string; readonly offsetPx: number; readonly topPx: number; readonly heightPx: number }
export interface WordPageBand {
  readonly pageIndex: number;
  readonly sectionIndex: number;
  readonly sectionPageIndex: number;
  readonly setup: DeepReadonly<PageSetup>;
  readonly rect: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
  readonly chunkSlices: readonly WordChunkSlice[];
  readonly hasHeader: boolean;
  readonly hasFooter: boolean;
}
export interface WordLayoutViewOptions { readonly draftWidthPx?: number; readonly continuous?: boolean }
interface Entry { descriptor: WordChunkDescriptor; group: number; local: number; metrics: WordChunkLayout; blocks: Map<string, WordBlockMetrics> }
interface Group { sectionIndex: number; setup: DeepReadonly<PageSetup>; pitch: number; entries: Entry[]; heights: Fenwick }
/** Two levels of prefix sums: chunk advances within a section, then rounded
 * physical section bands. Partial last pages continue across chunk boundaries.
 * Derived page ordinals are resolved at query time, never rewritten in a suffix. */
export class WordLayoutIndex {
  readonly chunkIds: readonly string[];
  private readonly entries = new Map<string, Entry>();
  private readonly groups: Group[] = [];
  private readonly groupHeights: Fenwick;
  private readonly groupPages: Fenwick;
  private readonly boundaries = new Map<string, Map<string, number>>();
  private readonly groupBoundaries = new Map<number, number[]>();
  sectionBoundaries(chunkId: string): ReadonlyMap<string, number> | undefined {
    return this.boundaries.get(chunkId);
  }
  private readonly sectionGroups = new Map<number, number>();
  private readonly bookmarkBlocks = new Map<string, { readonly chunkId: string; readonly blockId: string }>();
  get draft(): boolean { return this.view.draftWidthPx !== undefined || !!this.view.continuous; }
  private source: WordSharedData;
  get shared(): WordSharedData { return this.source; }
  constructor(shared: WordSharedData, readonly view: WordLayoutViewOptions = {}) {
    this.source = shared;
    if (view.draftWidthPx !== undefined && (!Number.isFinite(view.draftWidthPx) || view.draftWidthPx <= 0)) throw new DocumentError("InvalidOperation", "Invalid draft width.");
    for (const descriptor of shared.chunks) {
      if (descriptor.sectionIndex === undefined) continue;
      const sectionIndex = descriptor.sectionIndex, section = shared.metadata.sections[sectionIndex];
      if (!section) throw new DocumentError("InvalidDocument", "Missing chunk section.");
      let group = this.groups[this.groups.length - 1];
      const extension = shared.sectionStarts?.[sectionIndex];
      const continuesPrevious = extension?.nodeId && group && this.entries.get(extension.chunkId)?.group === this.groups.length - 1;
      if (!group || !this.draft && group.sectionIndex !== sectionIndex && !continuesPrevious) {
        const source = wordPageSetup(section, shared.metadata.pageSetup);
        // Both unpaged modes share one vertical flow. Only draft reflows
        // against the viewport. Continuous keeps the document's text width.
        const setup = view.continuous
          ? { ...source, height: 768, margins: { ...source.margins, top: 0, bottom: 0 } }
          : this.draft ? { ...source, width: view.draftWidthPx! * .75, height: 768, margins: { top: 0, right: 0, bottom: 0, left: 0 } } : source;
        group = { sectionIndex, setup, pitch: wordPx(setup.height) + (this.draft ? 0 : WORD_V3_PAGE_GAP), entries: [], heights: new Fenwick([]) };
        this.groups.push(group);
      }
      this.sectionGroups.set(sectionIndex, this.groups.length - 1);
      const area = Math.max(1, wordPx(group.setup.height - group.setup.margins.top - group.setup.margins.bottom));
      const estimatedContent = Math.max(1, descriptor.tableRows ? (descriptor.tableRows.to - descriptor.tableRows.from) * 24 : descriptor.topNodeIds.length * 24);
      const heightPx = estimatedContent / area * group.pitch;
      const metrics: WordChunkLayout = { chunkId: descriptor.chunkId, sectionIndex, estimated: true, heightPx, pageCount: Math.max(1, Math.ceil(heightPx / group.pitch)), blocks: [] };
      const entry: Entry = { descriptor, group: this.groups.length - 1, local: group.entries.length, metrics, blocks: new Map() };
      group.entries.push(entry); this.entries.set(descriptor.chunkId, entry);
    }
    for (const [index, start] of shared.sectionStarts?.entries() ?? []) {
      if (!start.nodeId) continue;
      const group = this.entry(start.chunkId).group;
      const byNode = this.boundaries.get(start.chunkId) ?? new Map<string, number>();
      byNode.set(start.nodeId, index);
      this.boundaries.set(start.chunkId, byNode);
      const indexes = this.groupBoundaries.get(group) ?? [];
      indexes.push(index);
      this.groupBoundaries.set(group, indexes);
      this.sectionGroups.set(index, group);
    }
    for (const group of this.groups) group.heights = new Fenwick(group.entries.map(e => e.metrics.heightPx));
    this.groupPages = new Fenwick(this.groups.map(g => Math.max(1, Math.ceil((g.heights.total() - 0.001) / g.pitch))));
    this.groupHeights = new Fenwick(this.groups.map((g, i) => this.groupPages.values[i]! * g.pitch));
    this.chunkIds = [...this.entries.keys()];
    for (const target of Object.values(shared.bookmarkTargets ?? {})) this.bookmarkBlocks.set(target.startNodeId, { chunkId: target.chunkId, blockId: target.blockNodeId });
  }
  /** Update only changed physical section groups. Prefix trees preserve the
   * measured height and exact source/block offsets of every other group.
   * A structural remap or one shared draft flow needs a new index. */
  updateSections(shared: WordSharedData): readonly string[] | undefined {
    const previous = this.source.metadata, next = shared.metadata;
    if (this.draft || previous.sections.length !== next.sections.length ||
        previous.sections.some((section, i) => section.sectionId !== next.sections[i]?.sectionId)) return;
    const starts = this.source.sectionStarts;
    if (starts !== shared.sectionStarts && (starts?.length !== shared.sectionStarts?.length ||
        starts?.some((start, i) => start.chunkId !== shared.sectionStarts?.[i]?.chunkId ||
          start.nodeId !== shared.sectionStarts?.[i]?.nodeId))) return;
    const affected: string[] = [];
    for (const [index, group] of this.groups.entries()) {
      const before = previous.sections[group.sectionIndex]!, section = next.sections[group.sectionIndex]!;
      const changesInside = this.groupBoundaries.get(index)?.some(i => previous.sections[i] !== next.sections[i]);
      if (before === section && !changesInside && previous.pageSetup === next.pageSetup) continue;
      group.setup = wordPageSetup(section, next.pageSetup);
      group.pitch = wordPx(group.setup.height) + WORD_V3_PAGE_GAP;
      const pages = Math.max(1, Math.ceil((group.heights.total() - .001) / group.pitch));
      this.groupPages.set(index, pages);
      this.groupHeights.set(index, pages * group.pitch);
      for (const entry of group.entries) {
        entry.metrics = { ...entry.metrics, estimated: true };
        affected.push(entry.descriptor.chunkId);
      }
    }
    this.source = shared;
    if (affected.length) this.metricsVersion++;
    return affected;
  }
  private entry(id: string): Entry { const value = this.entries.get(id); if (!value) throw new DocumentError("InvalidOperation", "Unknown body chunk."); return value; }
  hasChunk(id: string): boolean { return this.entries.has(id); }
  private metricsVersion = 0;
  get version(): number { return this.metricsVersion; }
  getChunk(id: string): WordChunkLayout { return this.entry(id).metrics; }
  descriptor(id: string): WordChunkDescriptor { return this.entry(id).descriptor; }
  /** A same-section keep-next probe never traverses the document. */
  followingInSection(id: string): WordChunkDescriptor | undefined {
    const entry = this.entry(id), next = this.groups[entry.group]!.entries[entry.local + 1];
    return next?.descriptor.sectionIndex === entry.descriptor.sectionIndex ? next?.descriptor : undefined;
  }
  precedingMargin(id: string): number {
    const entry = this.entry(id), previous = this.groups[entry.group]!.entries[entry.local - 1];
    if (!previous || previous.metrics.estimated || previous.descriptor.sectionIndex !== entry.descriptor.sectionIndex ||
        this.boundaries.get(id)?.has(entry.descriptor.topNodeIds[0]!)) return 0;
    return previous.metrics.trailingMarginPx ?? 0;
  }
  setupForChunk(id: string): DeepReadonly<PageSetup> { return this.groups[this.entry(id).group]!.setup; }
  pitchForChunk(id: string): number { return this.groups[this.entry(id).group]!.pitch; }
  chunkTop(id: string): number { const e = this.entry(id); return this.groupHeights.prefix(e.group) + this.groups[e.group]!.heights.prefix(e.local); }
  chunkStartInset(id: string): number { const e = this.entry(id), g = this.groups[e.group]!; const top = g.heights.prefix(e.local); return Math.max(0, top - Math.floor((top + 0.001) / g.pitch) * g.pitch); }
  /** A zero-height terminal field belongs to this section's last physical page,
   * including while a refreshed directory replaces older measured blocks. */
  pageForChunkOffset(id: string, localPage: number): number {
    if (!Number.isInteger(localPage) || localPage < 0) throw new DocumentError("InvalidOperation", "Invalid chunk page offset.");
    const e = this.entry(id), g = this.groups[e.group]!, start = Math.floor((g.heights.prefix(e.local) + 0.001) / g.pitch);
    return this.groupPages.prefix(e.group) + Math.min(this.groupPages.values[e.group]! - 1, start + localPage);
  }
  firstPageForChunk(id: string): number { return this.pageForChunkOffset(id, 0); }
  totalHeightPx(): number {
    if (this.view.continuous) return this.groups[0]?.heights.total() ?? 0;
    return Math.max(0, this.groupHeights.total() - (this.draft ? 0 : WORD_V3_PAGE_GAP));
  }
  pageCount(): number { return this.groupPages.total(); }
  /** Section totals stay current with Fenwick updates and need no suffix scan. */
  sectionPageCount(sectionIndex: number): number { const group = this.sectionGroups.get(sectionIndex); return group === undefined ? 0 : this.groupPages.values[group]!; }
  blockIdForNode(chunkId: string, nodeId: string): string | undefined { const target = this.bookmarkBlocks.get(nodeId); return target?.chunkId === chunkId ? target.blockId : undefined; }
  pageAtScrollY(y: number): number {
    if (!this.groups.length) return 0;
    const group = this.groupHeights.atOffset(Math.max(0, y)), g = this.groups[group]!;
    return this.groupPages.prefix(group) + Math.min(this.groupPages.values[group]! - 1, Math.floor(Math.max(0, y - this.groupHeights.prefix(group)) / g.pitch));
  }
  scrollTopForPage(pageIndex: number): number {
    if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= this.pageCount()) throw new DocumentError("InvalidOperation", "Page outside layout.");
    const group = this.groupPages.atOffset(pageIndex);
    return this.groupHeights.prefix(group) + (pageIndex - this.groupPages.prefix(group)) * this.groups[group]!.pitch;
  }
  scrollTopForBlock(chunkId: string, blockId: string): number {
    const entry = this.entry(chunkId), block = entry.blocks.get(blockId);
    return this.chunkTop(chunkId) + (block ? block.relTopPx + wordPx(this.groups[entry.group]!.setup.margins.top) : 0);
  }
  visiblePages(topPx: number, bottomPx: number): readonly WordPageBand[] {
    if (!this.pageCount() || bottomPx <= topPx) return [];
    const start = this.pageAtScrollY(topPx), end = this.pageAtScrollY(Math.max(topPx, bottomPx - 0.001)), pages: WordPageBand[] = [];
    for (let page = start; page <= end; page++) pages.push(this.page(page));
    return pages;
  }
  page(pageIndex: number): WordPageBand {
    const y = this.scrollTopForPage(pageIndex), groupIndex = this.groupPages.atOffset(pageIndex), g = this.groups[groupIndex]!, section = this.shared.metadata.sections[g.sectionIndex]!;
    const sectionPageIndex = pageIndex - this.groupPages.prefix(groupIndex), start = sectionPageIndex * g.pitch, end = start + g.pitch, slices: WordChunkSlice[] = [];
    let local = Math.max(0, g.heights.atOffset(start)), top = g.heights.prefix(local);
    while (local < g.entries.length && top < end - 0.001) {
      const e = g.entries[local]!, height = e.metrics.heightPx;
      if (top + height > start + 0.001) slices.push({ chunkId: e.descriptor.chunkId, offsetPx: Math.max(0, start - top), topPx: Math.max(0, top - start), heightPx: Math.min(end, top + height) - Math.max(start, top) });
      top += height; local++;
    }
    let at = g.sectionIndex, within = sectionPageIndex;
    if (!this.draft) for (const index of this.groupBoundaries.get(groupIndex) ?? []) {
      const boundary = this.shared.sectionStarts![index]!;
      if (!boundary.nodeId) continue;
      const entry = this.entries.get(boundary.chunkId);
      if (entry?.group !== groupIndex) continue;
      const block = entry.blocks.get(boundary.nodeId);
      if (!block) continue;
      const first = this.firstPageForChunk(boundary.chunkId) + block.startPage;
      if (first <= pageIndex) { at = index; within = pageIndex-first; }
    }
    const active = this.shared.metadata.sections[at] ?? section;
    const setup = facingWordPageSetup(at === g.sectionIndex ? g.setup : wordPageSetup(active,this.shared.metadata.pageSetup),
      pageIndex, !this.draft && !!this.shared.metadata.word?.mirrorMargins);
    return { pageIndex, sectionIndex: at, sectionPageIndex: within, setup, rect: { x: 0, y, width: wordPx(setup.width), height: wordPx(setup.height) }, chunkSlices: slices, hasHeader: Boolean(active.headers), hasFooter: Boolean(active.footers) };
  }
  updateChunkMetrics(chunkId: string, metrics: WordChunkMetrics, viewportTopPx?: number): { readonly scrollDeltaPx: number } {
    if (!Number.isFinite(metrics.heightPx) || metrics.heightPx < 0 || !Number.isInteger(metrics.pageCount) || metrics.pageCount < 0) throw new DocumentError("InvalidOperation", "Invalid chunk metrics.");
    const entry = this.entry(chunkId), group = this.groups[entry.group]!, oldTop = this.chunkTop(chunkId), oldHeight = entry.metrics.heightPx;
    // Anchor the same fractional location in the visible chunk. A change in an
    // earlier section includes its rounded-page delta; within a section it uses
    // the exact content advance, including partial pages.
    const anchor = viewportTopPx === undefined ? undefined : this.anchorAt(viewportTopPx);
    const oldAnchorTop = anchor ? this.chunkTop(anchor.id) : 0;
    this.metricsVersion++;
    entry.metrics = { ...metrics, chunkId, sectionIndex: entry.descriptor.sectionIndex! };
    entry.blocks = new Map(metrics.blocks.map(b => [b.blockId, b]));
    group.heights.set(entry.local, metrics.heightPx);
    const pages = Math.max(1, Math.ceil((group.heights.total() - 0.001) / group.pitch));
    this.groupPages.set(entry.group, pages); this.groupHeights.set(entry.group, pages * group.pitch);
    return { scrollDeltaPx: anchor && oldTop + oldHeight <= viewportTopPx! + 0.001 ? this.chunkTop(anchor.id) - oldAnchorTop : 0 };
  }
  private anchorAt(y: number): { id: string } | undefined {
    if (!this.groups.length) return undefined;
    const groupIndex = this.groupHeights.atOffset(Math.max(0, y)), g = this.groups[groupIndex]!, localY = Math.max(0, y - this.groupHeights.prefix(groupIndex));
    return { id: g.entries[g.heights.atOffset(localY)]!.descriptor.chunkId };
  }
}
