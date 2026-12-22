import { appendDirectoryFragment, columnDirectory, directoryEdges, directoryUnit, wordNodeCost } from "./directory-unit.js";
import { noteDirectory } from "./note-directory.js";
import { wordPageSetup } from "../word-grid.js";
import { projectWordRevisionView, type WordRevisionDisplay, DocumentError, isDocumentTextBoundary } from "@doffi/core";
import type { WordChunkDescriptor, WordKernelSession, WordNodeView, WordChunkView, WordMetadata, WordSourceNode, WordStyles } from "@doffi/core";
import { abortableWordRead, wordMeasureCancelled } from "./cancel.js";
import { pageFlow } from "../flow.js";
import { continuationHeader } from "../repeated-header.js";
import { wordTableRepeatHeader } from "../word-table-layout.js";
import { columnFlow } from "../column-flow.js";
import { wordFloatingPlacement } from "../word-floating-placement.js";
import { renderLimits } from "../contracts.js";
import { viewNodeRole } from "../view-nodes.js";
import type { RenderedPage, RenderLimits, FontResolution } from "../contracts.js";
import type { WordWebFont } from "../fonts.js";
import { applyWordTheme, createWordChunkDom, restoreWordReflowUnit, wordTableRowSlice, wordChunkNumberingStarts, releaseWordChunkScope, wordDomData, validateWordChunkRecord, WordLanguageProjectionCache } from "./chunk-dom.js";
import type { WordDomData, WordChunkFontState, WordReflowUnit } from "./chunk-dom.js";
import { WordTaskScheduler } from "./task-scheduler.js";
import { captureWordTocLabels, patchWordTocLabels } from "./toc-labels.js";
import type { WordTocLabelProof } from "./toc-labels.js";
import { WordLayoutIndex, wordPx } from "./layout-index.js";
import type { WordBlockMetrics, WordChunkMetrics } from "./layout-index.js";

export type WordMeasurePriority = "viewport" | "nearby" | "background";
const rank: Record<WordMeasurePriority, number> = { viewport: 0, nearby: 1, background: 2 };
export interface WordPageFragment { readonly page: number; readonly blockId: string; readonly layer?: "body" | "behind" | "front"; readonly topPx: number; readonly leftPx: number; readonly widthPx: number; readonly data: WordDomData; readonly tableOffsetPx?: number; readonly tableEndPx?: number; readonly heightPx?: number; readonly lineBands?: readonly { readonly top: number; readonly bottom: number }[] }
export interface WordMeasuredChunk { readonly chunkId: string; readonly metrics: WordChunkMetrics; readonly fragments: readonly WordPageFragment[]; readonly fonts?: readonly FontResolution[]; readonly hasHiddenText?: boolean }
export interface WordMeasurePoolOptions {
  readonly revisionDisplay?: () => WordRevisionDisplay;
  readonly reuseUnchangedSuffix?: boolean;
  readonly sliceBudgetMs?: number;
  readonly fonts?: readonly WordWebFont[];
  readonly limits?: Partial<RenderLimits>;
  /** An explicit print quota also admits the complete unsliced source field. */
  readonly checkDirectorySource?: boolean;
  readonly onMeasured?: (result: WordMeasuredChunk) => void;
  readonly onProgress?: (result: WordMeasuredChunk) => void;
  readonly onSlice?: (durationMs: number) => void;
  readonly onUnitStart?: (chunkId: string) => void;
  readonly onUnitEnd?: (chunkId: string) => void;
  /** Keep task checkpoints but skip idle waits for a user-initiated sweep. */
  readonly interactiveSweep?: boolean;
  /** Candidate pools borrow inert units and never capture into the live cache. */
  readonly reuseReflowUnits?: boolean;
  readonly captureTocLabels?: readonly string[];
}
interface Job { controller: AbortController; id: string; priority: WordMeasurePriority; sequence: number; cancelled: boolean; resolve(result: WordMeasuredChunk): void; reject(error: unknown): void; promise: Promise<WordMeasuredChunk> }
interface ReuseContext {
  readonly metadata: WordStyles["word"]["metadata"];
  readonly themeCss: string;
  readonly descriptor: WordChunkDescriptor;
  readonly versions: readonly symbol[];
}
interface MeasuredUnit {
  readonly nodeIds: readonly string[];
  readonly versions: readonly symbol[];
  readonly start: number;
  readonly end: number;
  readonly marginIn: number;
  readonly marginOut: number;
  readonly numbering: WordChunkDescriptor["numberingStart"];
  readonly before: string | undefined;
  readonly after: string | undefined;
  readonly probe: { nodeId: string; version: symbol } | null | undefined;
  readonly blocks: readonly WordBlockMetrics[];
  readonly fragments: readonly WordPageFragment[];
  readonly fonts: readonly FontResolution[];
  readonly hasHiddenText: boolean;
}
interface MeasuredSource extends ReuseContext {
  readonly initialInset: number;
  readonly units: ReadonlyMap<string, MeasuredUnit>;
}
interface FloatingTableContext {
  readonly ownerChunkId: string; readonly node: WordNodeView; readonly record?: WordChunkView["records"][number];
  readonly leftPx: number; readonly topPx: number; readonly widthPx: number; readonly heightPx: number; readonly bottomDistancePx: number; readonly remainingChunks: number;
}
interface Progress { precedingMargin: number; previousMargin: number; sectionIndex?: number; hasHiddenText: boolean; floatingDrawingIds: Set<string>; context?: ReuseContext; previous?: MeasuredSource; units: Map<string, MeasuredUnit>; nodes: readonly WordNodeView[]; cursor: number; row: number; rowBatchLimit: number; rowHeightPx?: number; advance: number; initialInset: number; fragments: WordPageFragment[]; blocks: WordBlockMetrics[]; numbering: ReturnType<typeof wordChunkNumberingStarts>; fonts: Map<string, FontResolution> }
const cancelled = wordMeasureCancelled;

/** Capture only the intersecting text/rows. No full-table clone is attached to
 * either the measurement host or the live page stage. UTF-16 source ranges on
 * run wrappers are adjusted when a text node crosses a page boundary. */
interface FragmentNodeGeometry { readonly length: number; readonly children: readonly { node: Node; offset: number }[]; bounds?: DOMRect; whole?: WordDomData; rows?: readonly { node: Node; offset: number; top: number; bottom: number }[] }
interface FragmentGeometry { readonly nodes: WeakMap<Node, FragmentNodeGeometry> }
/** One immutable post-layout unit supplies every physical-page slice. Bounds
 * and UTF-16 child prefixes are captured once; no detached DOM is retained. */
export function fragmentData(element: HTMLElement, top: number, bottom: number, document: Document, preserveColumnGaps = false, geometry: FragmentGeometry = { nodes: new WeakMap() }): WordDomData | undefined {
  let range: Range | undefined;
  const info = (node: Node): FragmentNodeGeometry => {
    const old = geometry.nodes.get(node); if (old) return old;
    let length = 0;
    const children = [...node.childNodes].map(child => { const offset = length; length += info(child).length; return { node: child, offset }; });
    const value: FragmentNodeGeometry = { length: node.nodeType === 3 ? (node as Text).length : length, children }; geometry.nodes.set(node, value); return value;
  };
  const bounds = (node: HTMLElement): DOMRect => { const value = info(node); return value.bounds ??= node.getBoundingClientRect(); };
  interface Slice { readonly data: WordDomData | string; readonly from: number; readonly to: number }
  const visit = (node: Node): Slice | undefined => {
    if (node.nodeType === 3) {
      const text = node as Text, length = text.length;
      if (!length) return { data: "", from: Infinity, to: 0 };
      const charRect = (at: number): DOMRect => { range ??= document.createRange(); range.setStart(text, at); range.setEnd(text, at + 1); return range.getBoundingClientRect(); };
      let lo = 0, hi = length;
      while (lo < hi) { const mid = (lo + hi) >>> 1; if (charRect(mid).bottom <= top + 0.1) lo = mid + 1; else hi = mid; }
      let from = lo; hi = length;
      while (lo < hi) { const mid = (lo + hi) >>> 1; if (charRect(mid).top < bottom - 0.1) lo = mid + 1; else hi = mid; }
      while (from > 0 && !isDocumentTextBoundary(text.data, from)) from--;
      while (lo < length && !isDocumentTextBoundary(text.data, lo)) lo++;
      return lo > from ? { data: text.data.slice(from, lo), from, to: lo } : undefined;
    }
    if (node.nodeType !== 1) return undefined;
    const item = node as HTMLElement;
    if (item.matches(".sdk-story-label,style") || !preserveColumnGaps && item.matches(".sdk-page-gap")) return undefined;
    const value = info(item), rect = bounds(item);
    if (rect.height > 0 && (rect.bottom <= top + 0.1 || rect.top >= bottom - 0.1) && !["col", "colgroup"].includes(item.localName)) return undefined;
    if (rect.height > 0 && rect.top >= top - 0.1 && rect.bottom <= bottom + 0.1 && !item.querySelector(preserveColumnGaps ? ".sdk-story-label,style" : ".sdk-story-label,.sdk-page-gap,style")) {
      return { data: value.whole ??= wordDomData(item), from: value.length ? 0 : Infinity, to: value.length };
    }
    let candidates = value.children;
    if (item.classList.contains("sdk-field-lines") && candidates.length && candidates.every(child => child.node.nodeType === 1 && (child.node as Element).classList.contains("sdk-field-line"))) {
      const rows = value.rows ??= candidates.map(child => { const box = bounds(child.node as HTMLElement); return { ...child, top: box.top, bottom: box.bottom }; });
      // Native field lines have monotonically increasing block bounds. Keep a
      // general traversal for unusual overlapping host typography.
      if (rows.every((row, index) => !index || row.top >= rows[index - 1]!.top && row.bottom >= rows[index - 1]!.bottom)) {
        let low = 0, high = rows.length;
        while (low < high) { const middle = (low + high) >>> 1; if (rows[middle]!.bottom <= top + 0.1) low = middle + 1; else high = middle; }
        const from = low; high = rows.length;
        while (low < high) { const middle = (low + high) >>> 1; if (rows[middle]!.top < bottom - 0.1) low = middle + 1; else high = middle; }
        candidates = rows.slice(from, low);
      }
    }
    const children: (WordDomData | string)[] = []; let first = Infinity, last = 0;
    for (const child of candidates) {
      const slice = visit(child.node); if (!slice) continue;
      children.push(slice.data); first = Math.min(first, child.offset + slice.from); last = Math.max(last, child.offset + slice.to);
    }
    // A split row can have text in just one cell on the next page. Keep
    // the other intersecting grid slots (including spans and borders)
    // without projecting text or source ranges from the previous page.
    if (item.childNodes.length && !children.length && !["colgroup", "col", "td", "th"].includes(item.localName)) return undefined;
    const attrs = Object.fromEntries([...item.attributes].filter(a => a.name !== "src").map(a => [a.name, a.value]));
    if (!preserveColumnGaps && item.localName === "table" && item.querySelector(".sdk-page-gap")) {
      // This path was computed in the unsliced table's coordinate system.
      // After removing the page gaps the rows are contiguous again.
      if (item.style.clipPath.startsWith("path(")) {
        const style = document.createElement("div").style;
        style.cssText = item.style.cssText;
        style.removeProperty("clip-path");
        attrs.style = style.cssText;
      }
      // pageFlow reserves space for the repeating rows. Project these only
      // on continuations that no longer carry the original header.
      if (rect.top < top - 0.1) {
        const headers: WordDomData[] = [];
        for (const row of (item as HTMLTableElement).rows) {
          if (viewNodeRole(row) === "remove") continue;
          if (!wordTableRepeatHeader(row)) break;
          if (bounds(row).bottom > top + 0.1) { headers.length = 0; break; }
          headers.push(wordDomData(continuationHeader(row)));
        }
        const body = children.findIndex(child => typeof child !== "string" && (child.tag === "tbody" || child.tag === "tr"));
        if (headers.length && body >= 0)
          children.splice(body, 0, { tag: "thead", attrs: { "data-word-repeated-header": "true" }, children: headers });
      }
    }
    if (attrs["data-word-from"] !== undefined && first !== Infinity) {
      const base = Number(attrs["data-word-from"]); attrs["data-word-from"] = String(base + first); attrs["data-word-to"] = String(base + last);
    }
    return { data: { tag: item.localName, ...(item.namespaceURI && item.namespaceURI !== "http://www.w3.org/1999/xhtml" ? { namespace: item.namespaceURI } : {}), attrs, children }, from: first, to: last };
  };
  return visit(element)?.data as WordDomData | undefined;
}
/** Capture native paragraph lines in the measured source realm. The page painter
 * consumes plain geometry, never reparses an unmounted document or measures
 * detached page DOM. Tables, ruby, notes and drop caps are not numbered. */
function lineNumberBands(element: HTMLElement, top: number, bottom: number): readonly { top: number; bottom: number }[] {
  const document = element.ownerDocument, range = document.createRange(), bands: { top: number; bottom: number }[] = [];
  const walker = document.createTreeWalker(element, 4);
  for (let child = walker.nextNode(); child; child = walker.nextNode()) {
    const parent = child.parentElement;
    if (!child.textContent?.trim() || !parent || parent.closest('table,.sdk-auxiliary,.sdk-number-marker,.sdk-word-ruby-rt,.sdk-word-enclosed,.sdk-word-drop-cap,[data-sdk-word-drop-cap="drop"],[data-sdk-word-drop-cap="margin"]')) continue;
    const paragraph = parent.closest<HTMLElement>("p,h1,h2,h3,h4,h5,h6");
    if (!paragraph || document.defaultView!.getComputedStyle(paragraph).getPropertyValue("--word-paragraph-native-suppressLineNumbers").trim() === "1") continue;
    range.selectNodeContents(child);
    for (const rect of range.getClientRects()) {
      if (rect.height < 2 || rect.width < 1 || rect.top < top - .1 || rect.bottom > bottom + .1) continue;
      const match = bands.find(band => Math.min(band.bottom, rect.bottom) - Math.max(band.top, rect.top) > Math.min(band.bottom - band.top, rect.height) * .35);
      if (match) { match.top = Math.min(match.top, rect.top); match.bottom = Math.max(match.bottom, rect.bottom); }
      else bands.push({ top: rect.top, bottom: rect.bottom });
    }
  }
  return bands.sort((a, b) => a.top - b.top).map(band => ({ top: band.top - top, bottom: band.bottom - top }));
}
function plainWordSource(node: WordNodeView): boolean {
  return !(node.runs ?? []).some(run => {
    if (run.path.some(part => part.attributes["data-word-field-result"] !== undefined)) return true;
    const embed = run.embed; if (!embed) return false;
    return embed.kind !== "native-inline" || embed.source.tagName !== "span" || embed.source.children.length > 0 || Object.keys(embed.source.attributes).some(key => key !== "data-node-id");
  }) && !node.properties.opaque && node.children.every(plainWordSource);
}
function plainParagraph(node: WordNodeView): boolean {
  return /^(p|h[1-6])$/.test(node.tagName) && plainWordSource(node);
}
function sameExcept(a: object, b: object, ignored: string, skipTabs = false): boolean {
  const left = a as Record<string, unknown>, right = b as Record<string, unknown>, keys = new Set([...Object.keys(left), ...Object.keys(right)]);
  return [...keys].every(key => key === ignored || skipTabs && key === "tabs" || left[key] === right[key]);
}
function sameLayoutMetadata(a: ReuseContext["metadata"], b: ReuseContext["metadata"]): boolean {
  // Recording future edits does not change the display of existing revisions.
  return a === b || !!a.word && !!b.word && sameExcept(a, b, "word") && sameExcept(a.word, b.word, "trackChanges");
}
function samePlainStyles(before: WordStyles, after: WordStyles, languageOnly = false): boolean {
  if (before === after) return true;
  const a = before.word.metadata, b = after.word.metadata;
  // Loading a chunk can materialize its paragraph tabs into tokens.word.
  // Tab positioning follows language composition. Keep seed checks stricter.
  const tokensMatch = before.tokens === after.tokens || languageOnly && sameExcept(before.tokens, after.tokens, "word");
  return tokensMatch && before.themeCss === after.themeCss && sameExcept(a, b, "word") && !!a.word && !!b.word && sameExcept(a.word, b.word, "fields", languageOnly);
}
function keepWithNext(block: WordNodeView | undefined): boolean {
  return !!block && /(?:^|;)\s*(?:page-)?break-after\s*:\s*avoid/.test(block.attributes.style ?? "") && plainParagraph(block);
}
function batchableParagraph(node: WordNodeView): boolean {
  // The shared paginator already honors authored page breaks between blocks.
  // Rebuilding the entire typography pipeline for each such paragraph adds no
  // isolation: units remain bounded by the same block and source-node budgets.
  return /^(p|h[1-6])$/.test(node.tagName) && !node.properties.continuationOf && !node.properties.continuationNext
    && !(node.runs ?? []).some(r => r.embed || r.path.some(p => p.attributes["data-word-break"]));
}
/** Authored source checks run only when a chunk declares floating content. */
function floatingTableSource(node: WordNodeView, styles: WordStyles): boolean {
  if (node.tagName !== "table") return false;
  if ((node.attributes.style ?? "").includes("--word-table-floating")) return true;
  if (!styles.themeCss.includes("--word-table-floating")) return false;
  const names = new Set((node.attributes.class ?? "").split(/\s+/));
  return styles.themeCss.split("}").some(rule => {
    const brace = rule.indexOf("{");
    return rule.slice(brace + 1).includes("--word-table-floating") && [...names].some(name => name && rule.slice(0, brace).includes("." + name));
  });
}
function containsAnyWordSource(node: WordNodeView, ids: ReadonlySet<string>): boolean {
  if (ids.has(node.nodeId) || node.children.some(child => containsAnyWordSource(child, ids))) return true;
  const source = (value: WordSourceNode): boolean => value.kind === "element" && (ids.has(value.attributes["data-node-id"] ?? "") || value.children.some(source));
  return (node.runs ?? []).some(run => run.path.some(source) || !!run.embed && source(run.embed.source));
}
function extendBatch(batch: WordNodeView[], progress: Progress, styles: WordStyles, starts?: ReadonlyMap<string, number>): void {
  const node = batch[0]!;
  if (floatingTableSource(node, styles) || progress.floatingDrawingIds.size > 0 && containsAnyWordSource(node, progress.floatingDrawingIds)) {
    let cost = wordNodeCost(node);
    for (let i = progress.cursor + 1; i < progress.nodes.length && batch.length < 8; i++) {
      const next = progress.nodes[i]!, nextCost = wordNodeCost(next);
      if (starts?.has(next.nodeId) || !batchableParagraph(next) || /(?:break-before|page-break-before)\s*:\s*(?:page|always|left|right)/.test(next.attributes.style ?? "") || cost + nextCost > 400) break;
      batch.push(next); cost += nextCost;
    }
  } else if (batchableParagraph(node)) {
    let cost = wordNodeCost(node);
    for (let i = progress.cursor + 1; i < progress.nodes.length && batch.length < 8; i++) {
      const next = progress.nodes[i]!;
      if (starts?.has(next.nodeId) || !batchableParagraph(next) || cost + wordNodeCost(next) > 200) break;
      batch.push(next); cost += wordNodeCost(next);
    }
  }
  // Avoid splitting a keep chain at an arbitrary measurement batch
  // boundary. Leave the heading group for the next bounded unit.
  if (keepWithNext(progress.nodes[progress.cursor + batch.length]))
    while (batch.length > 1 && keepWithNext(batch.at(-1))) batch.pop();
}

function sameCounters(a: WordChunkDescriptor["numberingStart"], b: WordChunkDescriptor["numberingStart"]): boolean {
  if (a === b) return true;
  const keys = Object.keys(a);
  if (keys.length !== Object.keys(b).length) return false;
  for (const key of keys) {
    const left = a[key]!, right = b[key];
    if (left.length !== right?.length) return false;
    for (let i = 0; i < left.length; i++) if (left[i] !== right[i]) return false;
  }
  return true;
}
function sameLayoutDescriptor(a: WordChunkDescriptor, b: WordChunkDescriptor): boolean {
  return a === b || a.rootNodeId === b.rootNodeId && a.ownerNodeId === b.ownerNodeId && a.sectionIndex === b.sectionIndex &&
    a.tableRows?.tableId === b.tableRows?.tableId && a.tableRows?.from === b.tableRows?.from &&
    a.tableRows?.to === b.tableRows?.to && a.tableRows?.total === b.tableRows?.total &&
    sameCounters(a.numberingStart, b.numberingStart) && (a.seqStart === b.seqStart ||
      Object.keys(a.seqStart ?? {}).length === Object.keys(b.seqStart ?? {}).length &&
      Object.entries(a.seqStart ?? {}).every(([key, value]) => b.seqStart?.[key] === value));
}
function boundaryStyle(node?: WordNodeView): string | undefined {
  return node && (node.attributes["data-word-style"] ?? node.tagName);
}
function followingStyle(node?: WordNodeView): string | undefined {
  return node && /^(p|h[1-6])$/.test(node.tagName) && !node.attributes["data-word-native-object"] ? boundaryStyle(node) : undefined;
}
function addFonts(progress: Progress, fonts: readonly FontResolution[]): void {
  for (const font of fonts) {
    const key = font.requestedFamily + "\u0000" + font.selectedFamily, old = progress.fonts.get(key);
    progress.fonts.set(key, old ? { ...font, glyphAuditComplete: old.glyphAuditComplete && font.glyphAuditComplete, missingCharacters: [...new Set([...old.missingCharacters, ...font.missingCharacters])] } : font);
  }
}
function stripFragmentOffset(data: WordDomData, document: Document): WordDomData {
  const style = document.createElement("div").style; style.cssText = data.attrs.style ?? "";
  for (const key of ["position", "left", "top", "right", "bottom", "margin", "margin-top", "margin-bottom", "margin-left", "margin-right", "float"]) style.removeProperty(key);
  return { ...data, attrs: { ...data.attrs, style: style.cssText } };
}
function hasWordSequenceFields(view: WordChunkView): boolean {
  return view.records.some(record => record.field === "fields" && /^\s*SEQ\b/i.test(String((record.value as unknown as { instruction?: string }).instruction ?? "")));
}
const MAX_TABLE_UNIT_ROWS = 32;
// An optional cache alongside the page fragments and language projections.
// Reject individual units that exceed the remaining budget.
const MAX_REFLOW_BYTES = 32 * 1024 * 1024;
const directoryInstruction = /^\s*(?:TOC|TOF|TOA|INDEX|BIBLIOGRAPHY)\b/i;
interface ReflowEntry {
  readonly view: WordChunkView;
  readonly units: Map<number, WordReflowUnit>;
  bytes: number;
}
/** One hidden, reusable page-width container. A job advances one bounded unit
 * per macrotask. Cancellation is checked before/after every asynchronous read;
 * the next job cannot attach while an older unit is still awaiting fonts. */
export class OffscreenMeasurePool {
  readonly element: HTMLDivElement;
  readonly limits: Readonly<RenderLimits>;
  readonly sliceBudgetMs: number;
  private readonly jobs = new Map<string, Job>();
  private readonly dependents = new Map<string, Set<string>>();
  private readonly physicalChunkIds: ReadonlySet<string>;
  private readonly previousChunks = new Map<string, string>();
  private readonly floatingTableContexts = new Map<string, readonly FloatingTableContext[]>();
  private descriptorChunks: WordStyles["word"]["chunks"] | undefined;
  private readonly descriptors = new Map<string, WordChunkDescriptor>();
  private readonly results = new Map<string, WordMeasuredChunk>();
  private readonly progress = new Map<string, Progress>();
  private readonly endnoteReferences = new Map<string, { reference: NonNullable<WordMetadata["noteReferences"]>[number]; chunkId: string; sectionIndex: number; order: number }>();
  private readonly reflowUnits = new Map<string, ReflowEntry>();
  private reflowBytes = 0;
  private reflowHits = 0;
  private directoryFields: NonNullable<WordStyles["word"]["metadata"]["word"]>["fields"] | undefined;
  private hasDirectoryFields = false;
  private readonly measuredSources = new Map<string, MeasuredSource>();
  private readonly tocLabels = new Map<string, { readonly chunkId: string; readonly proof: WordTocLabelProof }>();
  private readonly sweepLeases = new Map<string, number>();
  private active: Job | undefined;
  private scheduled = false;
  private readonly scheduler: WordTaskScheduler;
  readonly theme: HTMLStyleElement;
  private readonly ownsTheme: boolean;
  private readonly fontState: WordChunkFontState = { loadedFontFamilies: new Set(), requests: new Map() };
  private readonly languageCache = new WordLanguageProjectionCache();
  private languageStyles: WordStyles | undefined;
  private disposed = false;
  private sequence = 0;
  private running = false;
  private idlePending = false;
  private lastIdle = performance.now();
  constructor(host: HTMLElement, readonly session: WordKernelSession, readonly index: WordLayoutIndex, readonly options: WordMeasurePoolOptions = {}) {
    this.physicalChunkIds = new Set(index.chunkIds);
    for (let at = 1; at < index.chunkIds.length; at++) this.previousChunks.set(index.chunkIds[at]!, index.chunkIds[at - 1]!);
    this.sliceBudgetMs = options.sliceBudgetMs ?? 10;
    if (!(this.sliceBudgetMs > 0 && this.sliceBudgetMs <= 10)) throw new DocumentError("InvalidOperation", "Measurement slice budget must be in (0, 10] ms.");
    this.limits = renderLimits({ maxNodes: 7900, maxPages: 100000, ...options.limits });
    this.element = host.ownerDocument.createElement("div"); this.element.dataset.wordMeasurePool = "";
    if (index.draft) this.element.dataset.wordLayoutMode = "draft";
    this.element.setAttribute("aria-hidden", "true");
    // The paginator checks inherited visibility when looking for overflowing
    // text and explicit breaks. Suppress paint without hiding the measured runs.
    this.element.style.cssText = "position:absolute;left:-100000px;top:0;opacity:0;pointer-events:none;contain:layout style;display:block";
    host.append(this.element);
    this.scheduler = new WordTaskScheduler(host.ownerDocument.defaultView!);
    const root = host.getRootNode(), existing = root instanceof ShadowRoot ? root.querySelector<HTMLStyleElement>("style[data-sdk-source-styles]") : undefined;
    this.ownsTheme = !existing;
    this.theme = existing ?? host.ownerDocument.createElement("style");
    if (!existing) { applyWordTheme(this.theme, session.getStyles()); this.theme.dataset.sdkSourceStyles = ""; host.append(this.theme); }
  }
  private dropReflow(id: string): void {
    const entry = this.reflowUnits.get(id);
    if (!entry) return;
    this.reflowBytes -= entry.bytes;
    this.reflowUnits.delete(id);
  }
  private reflowEntry(view: WordChunkView): ReflowEntry | undefined {
    const entry = this.reflowUnits.get(view.chunkId);
    if (entry && entry.view !== view) { this.dropReflow(view.chunkId); return; }
    return entry;
  }
  /** Snapshot of accounting and successful restores, without exposing cached data. */
  reflowStats(chunkId?: string): Readonly<{ units: number; bytes: number; hits: number }> {
    const entry = chunkId === undefined ? undefined : this.reflowUnits.get(chunkId);
    return {
      units: chunkId === undefined ? [...this.reflowUnits.values()].reduce((n, item) => n + item.units.size, 0) : entry?.units.size ?? 0,
      bytes: chunkId === undefined ? this.reflowBytes : entry?.bytes ?? 0,
      hits: this.reflowHits,
    };
  }
  clearStyleCaches(chunkIds?: readonly string[]): void {
    if (chunkIds) {
      for (const id of chunkIds) {
        this.languageCache.clearBlocks(this.session.getChunk(id)?.blocks ?? []);
        this.dropReflow(id);
        this.measuredSources.delete(id);
        this.progress.delete(id);
      }
      return;
    }
    this.languageCache.clear(); this.languageStyles = undefined;
    this.reflowUnits.clear(); this.reflowBytes = 0;
    this.directoryFields = undefined; this.hasDirectoryFields = false;
    this.measuredSources.clear(); this.progress.clear();
  }
  /** Includes offscreen measurements and an active unit. Ordinary formatting
   * marks are a canvas overlay; only hidden text changes paragraph geometry. */
  get hiddenTextChunkIds(): readonly string[] {
    const ids = new Set<string>();
    for (const [id, result] of this.results) if (result.hasHiddenText) ids.add(id);
    for (const [id, progress] of this.progress) if (progress.hasHiddenText) ids.add(id);
    if (this.active && this.element.querySelector('[data-sdk-word-hidden="true"]')) ids.add(this.active.id);
    return [...ids];
  }
  get pendingCount(): number { return this.jobs.size; }
  /** LayoutIndex keeps lightweight page/line offsets. Revisit an evicted
   * physical source through request(), which reconstructs its paint tree. */
  releasePaintCache(retained: ReadonlySet<string>, limit = 32): string[] {
    if (this.results.size <= limit) return [];
    const held = this.dependents.size
      ? this.withInputs(new Set([...retained, ...this.jobs.keys(), ...this.sweepLeases.keys()])) : retained;
    const evicted = new Set<string>();
    for (const id of this.results.keys()) {
      if (this.results.size <= limit) break;
      if (held.has(id) || this.jobs.has(id) || this.sweepLeases.has(id)) continue;
      this.dropReflow(id);
      this.measuredSources.delete(id);
      this.results.delete(id);
      this.floatingTableContexts.delete(id);
      evicted.add(id);
    }
    for (const [key, proof] of this.tocLabels) if (evicted.has(proof.chunkId)) this.tocLabels.delete(key);
    // Previously protected continuation/story inputs can cool down with
    // their last owner. The session still checks every live viewport.
    return [...this.withInputs(evicted)];
  }
  private withInputs(owners: Set<string>): Set<string> {
    // A measurement job records all of its direct and nested inputs using
    // its body ID, including continuations, text-box stories and table carriers.
    for (const [source, jobs] of this.dependents) {
      if (owners.has(source)) continue;
      for (const owner of jobs) if (owners.has(owner)) { owners.add(source); break; }
    }
    return owners;
  }
  protectedSources(): Set<string> {
    return this.withInputs(new Set([...this.jobs.keys(), ...this.sweepLeases.keys(), ...this.results.keys()]));
  }
  get measuredChunkIds(): readonly string[] { return [...this.results.keys()]; }
  get(chunkId: string): WordMeasuredChunk | undefined { return this.results.get(chunkId); }
  tryPatchTocLabels(fieldId: string, labels: ReadonlyMap<string, string>): boolean {
    const captured = this.tocLabels.get(fieldId), result = captured && this.results.get(captured.chunkId);
    if (this.disposed || !captured || !result || result.metrics.estimated) return false;
    const patched = patchWordTocLabels(result, captured.proof, labels, this.element);
    if (!patched) return false;
    this.results.set(captured.chunkId, patched); this.measuredSources.delete(captured.chunkId); this.tocLabels.delete(fieldId); return true;
  }
  /** Call only after validating committed candidate source. Individual blocks
   * still require complete source/mark/origin equality and matching context. */
  adoptLanguageProjections(source: OffscreenMeasurePool, chunkIds: readonly string[]): void {
    const styles = this.session.getStyles();
    if (!source.languageStyles || !samePlainStyles(source.languageStyles, styles) || this.options.fonts !== source.options.fonts) return;
    if (this.languageStyles && !samePlainStyles(this.languageStyles, styles)) this.languageCache.clear();
    this.languageStyles = styles;
    for (const id of chunkIds) {
      if (this.index.descriptor(id) !== source.index.descriptor(id)) continue;
      for (const block of this.session.getChunk(id)?.blocks ?? []) {
        if (!plainWordSource(block)) continue;
        const projection = source.languageCache.get(block, undefined, false); if (projection) this.languageCache.set(block, projection);
      }
    }
  }
  /** Reuse trusted derived measurements in an isolated read-only candidate.
   * request() still verifies its exact start inset before accepting a seed. */
  seedMeasuredChunk(result: WordMeasuredChunk, source?: OffscreenMeasurePool): void {
    if (this.disposed || !this.index.chunkIds.includes(result.chunkId) || result.metrics.estimated) throw new DocumentError("InvalidOperation", "Only complete indexed measurements can seed a candidate.");
    const view = this.session.getChunk(result.chunkId);
    const cached = this.reflowUnits.get(result.chunkId);
    if (cached && cached.view !== view) this.dropReflow(result.chunkId);
    if (view) this.indexEndnotes(view);
    this.results.set(result.chunkId, result);
    const prior = source?.measuredSources.get(result.chunkId);
    if (source && view && view === source.session.getChunk(result.chunkId) && this.index.descriptor(result.chunkId) === source.index.descriptor(result.chunkId) && this.options.fonts === source.options.fonts && samePlainStyles(source.session.getStyles(), this.session.getStyles())) {
      // A TOC candidate changes only global field definitions. Plain source
      // paragraphs cannot consult those definitions; every other layout input
      // must preserve its immutable reference before transferring a history.
      const styles = this.session.getStyles();
      if (prior && view.blocks.every(plainWordSource)) {
        this.measuredSources.set(result.chunkId, { ...prior, metadata: styles.word.metadata });
      }
      if (this.options.reuseReflowUnits && !this.index.draft && !source.index.draft &&
          source.results.get(result.chunkId) === result && source.element.getRootNode() === this.element.getRootNode()) {
        const entry = source.reflowEntry(view);
        this.dropReflow(view.chunkId);
        if (entry && entry.bytes <= MAX_REFLOW_BYTES - this.reflowBytes) {
          // Only immutable snapshots are shared. Later live measurements
          // cannot change a candidate's cursor map or its byte accounting.
          this.reflowUnits.set(view.chunkId, { ...entry, units: new Map(entry.units) });
          this.reflowBytes += entry.bytes;
        }
      }
      if (source.languageStyles && samePlainStyles(source.languageStyles, styles)) for (const block of view.blocks) {
        if (!plainWordSource(block)) continue;
        const projection = source.languageCache.get(block, undefined, false); if (projection) this.languageCache.set(block, projection);
      }
      this.languageStyles = styles;
    }
  }
  request(chunkId: string, priority: WordMeasurePriority = "background"): Promise<WordMeasuredChunk> {
    if (this.disposed) return Promise.reject(cancelled());
    const cached = this.currentMeasurement(chunkId);
    if (cached) return Promise.resolve(cached);
    const existing = this.jobs.get(chunkId);
    if (existing) { if (rank[priority] < rank[existing.priority]) existing.priority = priority; return existing.promise; }
    let resolve!: Job["resolve"], reject!: Job["reject"];
    const promise = new Promise<WordMeasuredChunk>((yes, no) => { resolve = yes; reject = no; });
    this.jobs.set(chunkId, { controller: new AbortController(), id: chunkId, priority, sequence: this.sequence++, cancelled: false, resolve, reject, promise });
    this.schedule(); return promise;
  }
  invalidate(chunkIds: readonly string[]): readonly string[] {
    const affected = new Set(chunkIds.filter(id => this.physicalChunkIds.has(id)));
    for (const [key, value] of (noteDirectory(this.session.getStyles())?.endnotes ?? this.endnoteReferences)) if (chunkIds.includes(value.chunkId)) { const target = this.endnoteTarget(value.sectionIndex); if (target) affected.add(target); this.endnoteReferences.delete(key); }
    for (const id of chunkIds) for (const owner of this.dependents.get(id) ?? []) if (this.physicalChunkIds.has(owner)) affected.add(owner);
    for (const id of affected) {
      this.dropReflow(id);
      this.results.delete(id); this.floatingTableContexts.delete(id); this.cancel(id);
    }
    for (const [id, captured] of this.tocLabels) if (affected.has(captured.chunkId)) this.tocLabels.delete(id);
    return [...affected];
  }
  cancel(chunkId: string): void {
    const job = this.jobs.get(chunkId); if (!job) return;
    job.cancelled = true; job.controller.abort(); this.jobs.delete(chunkId); this.progress.delete(chunkId); job.reject(cancelled());
  }
  retainWindow(chunkIds: ReadonlySet<string>): void { for (const job of [...this.jobs.values()]) if (job.priority !== "background" && !chunkIds.has(job.id) && !this.sweepLeases.has(job.id)) this.cancel(job.id); }
  preempt(includeViewport = false): void { for (const job of [...this.jobs.values()]) if (includeViewport || job.priority !== "viewport") this.cancel(job.id); }
  private schedule(): void {
    if (this.disposed || this.running || this.scheduled || !this.jobs.size) return;
    if (this.idlePending && ![...this.jobs.values()].some(job => job.priority === "viewport")) return;
    this.scheduled = true;
    this.scheduler.post(() => { this.scheduled = false; void this.tick(); });
  }
  private async tick(): Promise<void> {
    if (this.disposed || this.running) return;
    const job = [...this.jobs.values()].sort((a, b) => rank[a.priority] - rank[b.priority] || a.sequence - b.sequence)[0];
    if (!job) return;
    this.running = true; this.active = job;
    try {
      this.options.onUnitStart?.(job.id);
      const result = await this.step(job);
      if (job.cancelled || this.disposed) return;
      if (result) {
        const source = this.progress.get(job.id);
        if (source?.context) this.measuredSources.set(job.id, { ...source.context, initialInset: source.initialInset, units: source.units });
        else this.measuredSources.delete(job.id);
        this.jobs.delete(job.id); this.progress.delete(job.id); this.results.set(job.id, result);
        this.options.onMeasured?.(result); job.resolve(result);
      }
    } catch (error) { if (!job.cancelled) { this.jobs.delete(job.id); this.progress.delete(job.id); job.reject(error); } }
    finally {
      this.element.replaceChildren(); this.running = false; this.active = undefined; this.options.onUnitEnd?.(job.id);
      // Give background sweeps a periodic idle/paint opportunity. Otherwise a
      // perpetually nonempty message queue starves incremental DOM collection.
      // A user-requested TOC refresh is interactive too. It still returns to
      // the browser after each unit and at every slice checkpoint.
      if (!this.disposed && !this.options.interactiveSweep && job.priority !== "viewport" && !this.idlePending && performance.now() - this.lastIdle >= 40) {
        this.idlePending = true;
        this.scheduler.idle(() => { this.idlePending = false; this.lastIdle = performance.now(); this.schedule(); });
      } else this.schedule();
    }
  }
  private indexEndnotes(view: WordChunkView): void {
    if(this.session.getStyles().word.noteTargets)return;
    const shared = this.session.getStyles().word, noteIds = new Set(shared.metadata.word?.notes?.filter(note => note.kind === "endnote").map(note => note.noteId));
    const sectionIndex = shared.chunks.find(chunk => chunk.chunkId === view.chunkId)?.sectionIndex; if (sectionIndex === undefined) return;
    const references = view.records.filter(record => record.field === "noteReferences");
    if (!references.some(record => { const reference = record.value as unknown as { nodeId: string; noteId: string }; return noteIds.has(reference.noteId) && !this.endnoteReferences.has(reference.nodeId); })) return;
    const order = new Map<string, number>(); let sequence = 0;
    const source = (value: import("@doffi/core").WordSourceNode): void => { if (value.kind !== "element") return; if (value.attributes["data-node-id"]) order.set(value.attributes["data-node-id"]!, sequence++); value.children.forEach(source); };
    const visit = (node: WordNodeView): void => { for (const run of node.runs ?? []) { run.path.forEach(source); if (run.embed) source(run.embed.source); } node.children.forEach(visit); };
    view.blocks.forEach(visit);
    for (const record of references) {
      validateWordChunkRecord(record); const reference = record.value as unknown as NonNullable<WordMetadata["noteReferences"]>[number];
      if (!noteIds.has(reference.noteId) || this.endnoteReferences.has(reference.nodeId)) continue;
      this.endnoteReferences.set(reference.nodeId, { reference, chunkId: view.chunkId, sectionIndex, order: order.get(reference.nodeId) ?? record.index });
      const target = this.endnoteTarget(sectionIndex); if (target && target !== view.chunkId && this.results.has(target)) this.invalidate([target]);
    }
  }
  private endnoteTarget(sectionIndex: number): string | undefined {
    const shared = this.session.getStyles().word, sections = shared.metadata.sections;
    let target = shared.metadata.word?.endnoteOptions?.position === "sectEnd" ? sectionIndex : sections.length - 1;
    while (target < sections.length - 1 && sections[target]?.noEndnote) target++;
    return shared.chunks.filter(chunk => chunk.sectionIndex === target).slice(-1)[0]?.chunkId;
  }
  private currentDescriptor(chunkId: string): WordChunkDescriptor {
    const chunks = this.session.getStyles().word.chunks;
    if (chunks !== this.descriptorChunks) {
      this.descriptorChunks = chunks; this.descriptors.clear();
      for (const descriptor of chunks) this.descriptors.set(descriptor.chunkId, descriptor);
    }
    return this.descriptors.get(chunkId)!;
  }
  /** Only the immediately preceding physical source can contribute context.
   * A carrier has no rows and expires at its measured bottom or after eight
   * adjacent chunks. It never becomes a second painted/source table. */
  private async precedingTableContexts(job: Job, view: WordChunkView): Promise<readonly FloatingTableContext[]> {
    const descriptor = this.index.descriptor(job.id), previous = this.previousChunks.get(job.id);
    if (descriptor.tableRows || view.blocks[0]?.tagName === "table" || !previous) return [];
    const before = this.index.descriptor(previous);
    if (before.sectionIndex !== descriptor.sectionIndex) return [];
    let tableSource = Boolean(before.tableRows);
    if (!this.floatingTableContexts.has(previous)) {
      const loaded = this.session.getChunk(previous);
      // A current loaded projection wins over a persisted hint. Otherwise a
      // proven negative avoids reading a cold ordinary paragraph; older
      // packages without this optional fact retain the one-neighbor fallback.
      if (!loaded && !before.tableRows && this.currentDescriptor(previous).mayHaveTables === false) return [];
      if (this.results.get(previous)?.metrics.estimated === false) return [];
      // A native floating flag may live only in this one source chunk's
      // inline properties. A measured non-floating predecessor is a fast
      // negative; otherwise inspect exactly one adjacent source, never a scan.
      const source = loaded ?? (await abortableWordRead(this.session.ensureChunksLoaded([previous]), job.controller.signal))[0];
      tableSource = source?.blocks.some(node => floatingTableSource(node, this.session.getStyles())) ?? false;
      if (!tableSource) return [];
    }
    const cached = this.results.get(previous);
    if (!cached || cached.metrics.estimated || Math.abs((cached.metrics.startInsetPx ?? 0) - this.index.chunkStartInset(previous)) >= .000001) {
      if (!tableSource) return []; // Never recursively read cold body chunks.
      // No main-unit DOM exists yet. The temporary pool retains the normal
      // row batching and shares the remaining live-root node budget.
      const root = this.element.getRootNode(), live = root instanceof ShadowRoot ? root.querySelectorAll("*").length : this.element.ownerDocument.querySelectorAll("*").length;
      const maxNodes = Math.min(this.limits.maxNodes, 7996 - live);
      if (maxNodes < 1) throw new DocumentError("ResourceLimitExceeded", "Floating-table context leaves no measurement node budget.");
      const context = new OffscreenMeasurePool(this.element, this.session, this.index, { ...(this.options.checkDirectorySource ? { checkDirectorySource: true } : {}), ...(this.options.revisionDisplay ? {revisionDisplay:this.options.revisionDisplay}:{}), limits: { ...this.limits, maxNodes }, ...(this.options.fonts ? { fonts: this.options.fonts } : {}), ...(this.options.onSlice ? { onSlice: this.options.onSlice } : {}) });
      try {
        const measured = await abortableWordRead(context.request(previous, "viewport"), job.controller.signal);
        this.results.set(previous, measured); this.floatingTableContexts.set(previous, context.floatingTableContexts.get(previous) ?? []);
        if (this.options.onMeasured) this.options.onMeasured(measured); else this.index.updateChunkMetrics(previous, measured.metrics);
      } finally { context.dispose(); }
    }
    const top = this.index.chunkTop(job.id), contexts = (this.floatingTableContexts.get(previous) ?? []).filter(item => item.remainingChunks > 0 && this.index.chunkTop(item.ownerChunkId) + item.topPx + item.heightPx + item.bottomDistancePx > top + .1).map(item => ({ ...item, remainingChunks: item.remainingChunks - 1 }));
    for (const item of contexts) { const owners = this.dependents.get(item.ownerChunkId) ?? new Set<string>(); owners.add(job.id); this.dependents.set(item.ownerChunkId, owners); }
    return contexts;
  }
  private directoryBatch(node: WordNodeView, start: number, cap?: number): ReturnType<typeof directoryUnit> {
    const unit = directoryUnit(node, start, this.limits.maxNodes, cap);
    // A print caller's explicit source limit applies before the first DOM
    // projection, including a keep-next probe. A candidate's reservation
    // instead limits the temporary DOM of each individual batch.
    if (unit && start === 0 && this.options.checkDirectorySource && wordNodeCost(node) > this.limits.maxNodes)
      throw new DocumentError("ResourceLimitExceeded", "Word measurement unit exceeds its explicit node budget.");
    return unit;
  }
  private async step(job: Job): Promise<WordMeasuredChunk | undefined> {
    let start = performance.now();
    const checkpoint = async (): Promise<void> => {
      if (job.cancelled || this.disposed) throw cancelled();
      const duration = performance.now() - start;
      if (duration >= Math.min(5, this.sliceBudgetMs)) { this.options.onSlice?.(duration); await this.scheduler.yield(); start = performance.now(); }
      if (job.cancelled || this.disposed) throw cancelled();
    };
    const [sourceView] = await abortableWordRead(this.session.ensureChunksLoaded([job.id]), job.controller.signal);
    if (job.cancelled || this.disposed || !sourceView) return undefined;
    const mode=this.options.revisionDisplay?.()??"all";
    const view=projectWordRevisionView(sourceView,mode);
    await checkpoint();
    const currentStyles = this.session.getStyles();
    if (this.languageStyles && !samePlainStyles(this.languageStyles, currentStyles, true)) this.languageCache.clear();
    this.languageStyles = currentStyles;
    applyWordTheme(this.theme, currentStyles);
    let progress = this.progress.get(job.id);
    if (!progress) {
      if (!this.options.reuseReflowUnits && this.options.reuseUnchangedSuffix) {
        const fields = currentStyles.word.metadata.word?.fields;
        if (fields !== this.directoryFields) {
          this.directoryFields = fields;
          this.hasDirectoryFields = !!fields?.some(field => directoryInstruction.test(field.instruction));
        }
        this.hasDirectoryFields ||= view.records.some(record => record.field === "fields" &&
          directoryInstruction.test(String((record.value as { instruction?: string }).instruction ?? "")));
      }
      const tableContexts = await this.precedingTableContexts(job, view); if (job.cancelled || this.disposed) return undefined;
      if (tableContexts.length) this.floatingTableContexts.set(job.id, tableContexts); else this.floatingTableContexts.delete(job.id);
      const numbering = wordChunkNumberingStarts(view, currentStyles, this.currentDescriptor(job.id));
      const context = view !== sourceView || tableContexts.length || this.index.sectionBoundaries(job.id)?.size || keepWithNext(view.blocks.at(-1)) ? undefined : this.reuseContext(view);
      const prior = this.measuredSources.get(job.id);
      const previous = context && prior && sameLayoutMetadata(prior.metadata, context.metadata) && prior.themeCss === context.themeCss &&
        sameLayoutDescriptor(prior.descriptor, context.descriptor) ? prior : undefined;
      const floatingDrawingIds = new Set(view.records.flatMap(record => {
        if (record.field !== "drawings") return [];
        const drawing = record.value as unknown as NonNullable<WordMetadata["drawings"]>[number];
        return drawing.layout.mode === "floating" && drawing.layout.wrap !== "none" ? [drawing.nodeId] : [];
      }));
      // Continue the same margin collapse across storage and measurement
      // boundaries without loading another chunk or retaining live nodes.
      const precedingMargin = this.index.precedingMargin(job.id);
      progress = { precedingMargin, previousMargin: precedingMargin, hasHiddenText: false, floatingDrawingIds, ...(context ? { context } : {}), ...(previous ? { previous } : {}), units: new Map(), nodes: view.blocks, cursor: 0, row: 0, rowBatchLimit: MAX_TABLE_UNIT_ROWS, advance: 0, initialInset: this.index.chunkStartInset(job.id), fragments: [], blocks: [], numbering, fonts: new Map() };
      this.progress.set(job.id, progress);
    }
    this.reuseUnits(progress, currentStyles);
    let node = progress.nodes[progress.cursor];
    if (!node) return this.completed(job.id, progress);
    if (node.properties.continuationOf) { progress.cursor++; return undefined; }
    if (node.properties.continuationNext) {
      const parts: WordNodeView[] = [node], visited = new Set([node.nodeId]);
      let current = node;
      while (current.properties.continuationNext) {
        const ref = current.properties.continuationNext as unknown as { chunkId: string; nodeId: string };
        if (visited.has(ref.nodeId)) throw new DocumentError("InvalidDocument", "Cyclic paragraph continuation.");
        visited.add(ref.nodeId);
        const [nextView] = await abortableWordRead(this.session.ensureChunksLoaded([ref.chunkId]), job.controller.signal);
        if (job.cancelled || this.disposed) return undefined;
        const next = nextView && projectWordRevisionView(nextView,mode).nodes.get(ref.nodeId);
        if (!next) throw new DocumentError("InvalidDocument", "Missing paragraph continuation.");
        const owners = this.dependents.get(ref.chunkId) ?? new Set(); owners.add(job.id); this.dependents.set(ref.chunkId, owners);
        parts.push(next); current = next;
      }
      let offset = 0;
      const projections = parts.map(part => { const from = offset; offset += part.text?.length ?? 0; return { nodeId: part.nodeId, from, to: offset }; });
      const runs = parts.flatMap((part, i) => (part.runs ?? []).map(run => ({ ...run, from: run.from + projections[i]!.from, to: run.to + projections[i]!.from })));
      const properties = { ...node.properties }; delete properties.continuationNext; delete properties.continuationOf;
      node = { ...node, text: parts.map(p => p.text ?? "").join(""), runs, properties: { ...properties, "doffi:continuations": projections } };
    }
    this.indexEndnotes(view);
    const descriptor = this.currentDescriptor(job.id), pitch = this.index.pitchForChunk(job.id);
    // Blocks are consumed in source order. Only a boundary in this chunk
    // can change its current section, including across table row batches.
    const starts = this.index.sectionBoundaries(job.id);
    const sectionIndex = progress.sectionIndex = starts?.get(node.nodeId) ?? progress.sectionIndex ?? descriptor.sectionIndex!;
    const section = currentStyles.word.metadata.sections[sectionIndex]!;
    const setup = !this.index.draft && sectionIndex !== descriptor.sectionIndex
      ? wordPageSetup(section, currentStyles.word.metadata.pageSetup) : this.index.setupForChunk(job.id);
    const isBoundary = (id:string): boolean => !!starts?.has(id);
    if (!this.index.draft && isBoundary(node.nodeId) && section.breakType !== "continuous" && progress.row === 0) {
      const absolute = progress.initialInset + progress.advance;
      let first = Math.ceil((absolute - .001)/pitch);
      const physical = this.index.firstPageForChunk(job.id) + first + 1;
      if (section.breakType === "evenPage" && physical % 2 || section.breakType === "oddPage" && physical % 2 === 0) first++;
      progress.advance = first * pitch - progress.initialInset;
    }
    const area = wordPx(setup.height - setup.margins.top - setup.margins.bottom), width = wordPx(setup.width - setup.margins.left - setup.margins.right);
    // Layout coordinates are quantized to 1/64 CSS px. A painted bottom
    // a few thousandths before the logical pitch must start the next unit on
    // that page boundary, rather than clipping its entire text into the gap.
    const startAdvance = progress.advance, marginIn = progress.previousMargin;
    const blockStartIndex = progress.blocks.length, fragmentStartIndex = progress.fragments.length;
    const rawAbsolute = progress.initialInset + progress.advance, boundary = Math.round(rawAbsolute / pitch) * pitch;
    const absolute = Math.abs(rawAbsolute - boundary) < 1 / 32 ? boundary : rawAbsolute;
    progress.advance += absolute - rawAbsolute;
    const basePage = Math.floor((absolute + 0.001) / pitch), inset = Math.max(0, absolute - basePage * pitch) / pitch * area;
    let rows = 0, rowEnd = 0;
    const batch: WordNodeView[] = [node];
    const directory = this.directoryBatch(node, progress.row);
    if (directory) {
      batch[0] = directory.block; rows = directory.rows; rowEnd = directory.end;
    } else if (descriptor.tableRows && node.nodeId === descriptor.tableRows.tableId) {
      rows = descriptor.tableRows.to - descriptor.tableRows.from;
      // Bound both rows and cells/nodes before instantiating the data slice.
      const sourceRows: WordNodeView[] = [];
      const collect = (n: WordNodeView): void => { if (n.tagName === "tr") sourceRows.push(n); else for (const child of n.children) collect(child); }; collect(node);
      let cells = 0, nodes = 0;
      rowEnd = progress.row;
      // A previous measured row is only a batch-sizing hint. The paginator
      // still checks every new row and retries the exact fitting prefix. Near
      // a page edge, avoid composing dozens of rows merely to discard them.
      const fittingRows = inset > 0.5 && progress.rowHeightPx
        ? Math.max(1, Math.floor((area - inset + 0.1) / progress.rowHeightPx)) : MAX_TABLE_UNIT_ROWS;
      const rowLimit = Math.min(progress.rowBatchLimit, fittingRows);
      while (rowEnd < rows && rowEnd < progress.row + rowLimit) {
        const row = sourceRows[rowEnd]!, count = wordNodeCost(row);
        if (rowEnd > progress.row && (cells + row.children.length > 120 || nodes + count > 200)) break;
        cells += row.children.length; nodes += count; rowEnd++;
      }
      batch[0] = wordTableRowSlice(node, progress.row, rowEnd, progress.row > 0 && inset < 0.5);
    } else extendBatch(batch, progress, currentStyles, starts);
    const columns = this.index.draft ? 1 : section.columns?.count ?? 1;
    const columnPhase = inset / area * columns, startColumn = Math.floor(columnPhase + 0.00001), columnInset = Math.max(0, columnPhase - startColumn) * area;
    const flowInset = columns === 1 ? inset : startColumn * area + columnInset;

    const unitTop = this.index.chunkTop(job.id) - progress.initialInset + basePage * pitch;
    const tableContexts = (this.floatingTableContexts.get(job.id) ?? []).filter(item => !batch.some(block => block.nodeId === item.node.nodeId) && this.index.chunkTop(item.ownerChunkId) + item.topPx + item.heightPx + item.bottomDistancePx > unitTop + inset + .1);
    const tableCarriers = tableContexts.map(item => {
      const y = (this.index.chunkTop(item.ownerChunkId) + item.topPx - unitTop - flowInset) * .75, x = item.leftPx * .75;
      const css: Record<string, string> = { width: item.widthPx + "px", height: item.heightPx + "px", "--word-table-position-h-anchor": "text", "--word-table-position-v-anchor": "text", "--word-table-position-x-align": "none", "--word-table-position-y-align": "none", "--word-table-position-x": (x > 0 ? x + .05 : x) + "pt", "--word-table-position-y": (y > 0 ? y + .05 : y) + "pt" };
      return { ...item.node, attributes: { ...item.node.attributes, style: (item.node.attributes.style ?? "") + ";" + Object.entries(css).map(([key, value]) => key + ":" + value).join(";") }, properties: { ...item.node.properties, ...Object.fromEntries(Object.entries(css).map(([key, value]) => ["css:" + key, value])) }, children: [] };
    });

    const styles = this.session.getStyles(), ids = new Set<string>();
    const sourceIds = (value: { readonly attributes: Readonly<Record<string, string>>; readonly children?: readonly unknown[] }): void => {
      const id = value.attributes["data-node-id"]; if (id) ids.add(id);
      for (const child of value.children ?? []) if (child && typeof child === "object" && "attributes" in child) sourceIds(child as typeof value);
    };
    const blockIds = (n: WordNodeView): void => { ids.add(n.nodeId); for (const child of n.children) blockIds(child); for (const run of n.runs ?? []) { for (const path of run.path) sourceIds(path); if (run.embed) sourceIds(run.embed.source); } };
    for (const block of batch) blockIds(block);
    let next = !rows ? progress.nodes[progress.cursor + batch.length] : undefined;
    let adjacentTable: WordChunkView["records"][number] | undefined;
    let crossChunk = false;
    // A storage boundary does not terminate a keep-with-next chain.
    // Probe just the adjacent paragraph or first table row. Never mount a
    // second story or recursively follow another keep chain.
    if (!next && !rows && !this.index.draft && keepWithNext(view.blocks.at(-1))) {
      const following = this.index.followingInSection(job.id);
      if (following && !this.index.sectionBoundaries(following.chunkId)?.has(following.topNodeIds[0]!)) {
        const [source] = await abortableWordRead(this.session.ensureChunksLoaded([following.chunkId]), job.controller.signal);
        if (job.cancelled || this.disposed || !source) return undefined;
        const adjacent = projectWordRevisionView(source, mode), block = adjacent.blocks[0];
        const probe = block?.tagName === "table" ? wordTableRowSlice(block, 0, 1, false) : block;
        if (probe && (probe.tagName === "table" ? plainWordSource(probe) : plainParagraph(probe))) {
          const owners = this.dependents.get(following.chunkId) ?? new Set<string>();
          owners.add(job.id);
          this.dependents.set(following.chunkId, owners);
          next = probe;
          crossChunk = true;
          if (probe.tagName === "table")
            adjacentTable = adjacent.records.find(record => record.field === "tables" &&
              (record.value as unknown as { nodeId: string }).nodeId === probe.nodeId);
        }
      }
    }
    let directoryProbe = false, probed = false;
    const lookahead = (): WordNodeView | undefined => {
      probed = true;
      const sample = next && this.directoryBatch(next, 0, 2);
      directoryProbe = !!sample;
      const probe = !crossChunk && next?.tagName === "table" ? wordTableRowSlice(next, 0, 1, false) : sample?.block ?? next;
      if (probe && sourceNodes + wordNodeCost(probe) > this.limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Word measurement unit exceeds its explicit node budget.");
      return probe;
    };
    const finalUnit = progress.cursor + batch.length >= progress.nodes.length && (!rows || rowEnd >= rows);
    const finalEndnotes = finalUnit ? [...(noteDirectory(styles)?.endnotes??this.endnoteReferences).values()].filter(value => this.endnoteTarget(value.sectionIndex) === job.id).sort((a, b) => this.index.chunkIds.indexOf(a.chunkId) - this.index.chunkIds.indexOf(b.chunkId) || a.order - b.order).map(value => value.reference) : [];
    const references = view.records.filter(r => r.field === "noteReferences").map(r => r.value as unknown as NonNullable<WordMetadata["noteReferences"]>[number]).filter(r => ids.has(r.nodeId));
    const noteIds = new Set([...references, ...finalEndnotes].map(r => r.noteId)), storyIds = new Set((styles.word.metadata.word?.notes ?? []).filter(n => noteIds.has(n.noteId) || (references.length || finalEndnotes.length) && n.type && n.type !== "normal").map(n => n.storyId));
    const includeDrawings = (records: WordChunkView["records"], owners?: ReadonlySet<string>): void => {
      for (const record of records) if (record.field === "drawings") {
        const drawing = record.value as unknown as {nodeId: string; textStoryId?: string};
        if (drawing.textStoryId && (!owners || owners.has(drawing.nodeId))) storyIds.add(drawing.textStoryId);
      }
    };
    includeDrawings(view.records, ids);
    const loadedStories: WordChunkView[] = [], loadedIds = new Set<string>();
    while (storyIds.size) {
      const pending = styles.word.chunks.filter(d => d.chunkId !== job.id && !loadedIds.has(d.chunkId) && d.storyIds.some(id => storyIds.has(id)));
      if (!pending.length) break;
      const loaded = await abortableWordRead(this.session.ensureChunksLoaded(pending.map(d => d.chunkId)), job.controller.signal);
      for (const story of loaded) {
        loadedIds.add(story.chunkId); loadedStories.push(projectWordRevisionView(story,mode)); includeDrawings(story.records);
        const owners = this.dependents.get(story.chunkId) ?? new Set<string>(); owners.add(job.id); this.dependents.set(story.chunkId, owners);
      }
    }
    if (job.cancelled || this.disposed) return undefined;
    const roots = new Set(styles.word.metadata.word?.stories.filter(s => storyIds.has(s.storyId)).map(s => s.rootNodeId));
    const storyViews: WordChunkView[] = loadedStories.map(v => {
      const blocks = [...roots].flatMap(id=>v.nodes.get(id)??[]);
      // A newly authored auxiliary story can reside in an ordinary body
      // projection. Its sibling body records do not belong to this page.
      if(!v.blocks.some(block=>!roots.has(block.nodeId)))return {...v,blocks};
      const included=new Set<string>();
      const visit=(node:WordNodeView):void=>{
        included.add(node.nodeId);
        for(const run of node.runs??[]){const id=run.embed?.source.attributes["data-node-id"];if(id)included.add(id);}
        node.children.forEach(visit);
      };
      blocks.forEach(visit);
      return {...v,blocks,records:v.records.filter(record=>included.has((record.value as {nodeId?:string})?.nodeId??""))};
    });
    const sourceNodes = [...tableCarriers, ...batch, ...storyViews.flatMap(story => story.blocks)].reduce((total, block) => total + wordNodeCost(block), 0);
    if (sourceNodes > this.limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Word measurement unit exceeds its explicit node budget.");
    let dom: Awaited<ReturnType<typeof createWordChunkDom>> | ReturnType<typeof restoreWordReflowUnit>;
    try {
      const measurementView = { ...view, records: [...view.records.filter(r => r.field !== "noteReferences" || ids.has((r.value as unknown as { nodeId: string }).nodeId)), ...tableContexts.flatMap(item => item.record ? [item.record] : [])] };
      if (adjacentTable) measurementView.records.push(adjacentTable);
      const existingReferences = new Set(measurementView.records.filter(record => record.field === "noteReferences").map(record => (record.value as unknown as { nodeId: string }).nodeId));
      for (const reference of finalEndnotes) if (!existingReferences.has(reference.nodeId)) measurementView.records.push({ field: "noteReferences", index: measurementView.records.length, value: reference as unknown as import("@doffi/core").KernelValue });
      const sequenceChunk = hasWordSequenceFields(view);
      const latestDescriptor = sequenceChunk ? this.currentDescriptor(job.id) : descriptor;
      const eligible = !crossChunk && !storyViews.length && !tableCarriers.length && !finalEndnotes.length && !this.index.draft &&
        columns === 1 && !rows && !sequenceChunk && !node.properties.continuationNext && !node.properties.continuationOf;
      const entry = this.reflowEntry(view), cursor = progress.cursor;
      const existing = entry?.units.get(cursor);
      const reflow = eligible && this.options.reuseReflowUnits ? existing : undefined;
      let captured: WordReflowUnit | undefined;
      const remainingBytes = MAX_REFLOW_BYTES - this.reflowBytes + (existing?.bytes ?? 0);
      const captureReflow = eligible && !this.options.reuseReflowUnits && this.hasDirectoryFields &&
          remainingBytes > 0 && batch.every(plainParagraph) ? {
        remainingBytes,
        save: (unit: WordReflowUnit) => {
          if (job.cancelled || this.disposed || this.session.getChunk(view.chunkId) !== view) return;
          const current = this.reflowEntry(view) ?? { view, units: new Map<number, WordReflowUnit>(), bytes: 0 };
          const delta = unit.bytes - (current.units.get(cursor)?.bytes ?? 0);
          if (this.reflowBytes + delta > MAX_REFLOW_BYTES) return;
          current.units.set(cursor, unit);
          current.bytes += delta;
          this.reflowBytes += delta;
          this.reflowUnits.set(view.chunkId, current);
          captured = unit;
        },
      } : undefined;
      if (reflow) dom = restoreWordReflowUnit(this.element, reflow, this.limits.maxNodes, section, this.theme);
      if (dom) this.reflowHits++;
      else dom = await createWordChunkDom(this.element.ownerDocument, this.element, measurementView, this.session.getStyles(), {
        ...latestDescriptor, sectionIndex, numberingStart: progress.numbering.get(node.nodeId) ?? descriptor.numberingStart,
      }, {
        ...(captureReflow ? { captureReflow } : {}), blocks: [...tableCarriers, ...batch],
        ...(rows && !directory ? { rowOffset: descriptor.tableRows!.from + progress.row, totalRows: descriptor.tableRows!.total } : {}),
        lookahead, sharedThemeStyle: this.theme, fontState: this.fontState, storyViews,
        languageCache: this.languageCache, cacheLanguageBlock: plainParagraph,
        flowWidthPx: this.index.draft ? width : section.columns?.widths ? Math.max(...section.columns.widths.map(wordPx))
          : (width - wordPx(section.columns?.gap ?? 0) * (columns - 1)) / columns,
        scope: this.element, signal: job.controller.signal, checkpoint, limits: this.limits,
        ...(this.options.fonts ? { fonts: this.options.fonts } : {}),
      });
      if (job.cancelled || this.disposed) return undefined;
      progress.hasHiddenText ||= dom.hasHiddenText;
      addFonts(progress, dom.fonts);
      await checkpoint();
      const flow = dom.flow;
      const saved = dom.source ? captured : reflow;
      // Whole, unchanged paragraphs can share their inert data with the
      // captured unit. Fragmented or restyled blocks must be read back.
      const originalBlocks = new Map<Element, WordDomData>();
      saved?.blocks.forEach((item, index) => {
        const child = flow.children[index];
        if (child) originalBlocks.set(child, item);
      });
      dom.scope.style.width = width + "px";
      if (this.index.draft) flow.style.width = width + "px";
      if (this.index.draft) {
        for (const element of flow.querySelectorAll<HTMLElement>("[data-word-break]")) {
          if (!this.index.view.continuous) element.dataset.wordDraftBreak = element.dataset.wordBreak!;
          element.removeAttribute("data-word-break");
        }
        for (const element of flow.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6,table,tr,td,th")) {
          element.style.breakBefore = "auto"; element.style.pageBreakBefore = "auto"; element.style.breakAfter = "auto"; element.style.pageBreakAfter = "auto";
          element.style.breakInside = "auto"; element.style.pageBreakInside = "auto"; element.style.orphans = "1"; element.style.widows = "1";
        }
      }
      if (flowInset > 0.01) { const spacer = flow.ownerDocument.createElement("div"); spacer.style.height = flowInset + "px"; spacer.className = "sdk-page-gap"; flow.prepend(spacer); }
      const currentElement = flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(node.nodeId) + '"]');
      const columnField = columns > 1 && node.runs?.length === 1 && node.runs[0]!.embed
        ? currentElement?.querySelector<HTMLElement>(".sdk-field-lines") : undefined;
      const directoryStyle = currentElement && (directory || columnField) ? currentElement.style.cssText : "";
      if (directory && currentElement) currentElement.style.cssText += directoryEdges(progress.row === 0, rowEnd === rows);
      const previous = directory && progress.row ? undefined : progress.nodes[progress.cursor - 1];
      if (currentElement && previous && (previous.attributes["data-word-style"] ?? previous.tagName) === (node.attributes["data-word-style"] ?? node.tagName)
        && dom.document.defaultView!.getComputedStyle(currentElement).getPropertyValue("--word-contextual-spacing").trim() === "1") { currentElement.style.marginTop = "0"; originalBlocks.delete(currentElement); }
      // A bounded layout unit can end inside a list. Suppress its trailing
      // contextual space against the next paragraph, even before it mounts.
      const tail = batch[batch.length - 1];
      if (tail && next && /^(p|h[1-6])$/.test(next.tagName) &&
          !next.properties.continuationOf && !next.attributes["data-word-native-object"] &&
          (tail.attributes["data-word-style"] ?? tail.tagName) === (next.attributes["data-word-style"] ?? next.tagName)) {
        const end = batch.length === 1 ? currentElement : flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(tail.nodeId) + '"]');
        if (end && dom.document.defaultView!.getComputedStyle(end).getPropertyValue("--word-contextual-spacing").trim() === "1") {
          end.style.marginBottom = "0";
          originalBlocks.delete(end);
        }
      }
      // Adjacent native paragraphs collapse positive margins. The leading
      // spacer carries the previous batch's trailing margin, so only add
      // the part of the new margin that extends beyond that spacer.
      if (currentElement && progress.previousMargin && inset > 0 && columns === 1 &&
          currentElement.matches("p,h1,h2,h3,h4,h5,h6")) {
        const css = dom.document.defaultView!.getComputedStyle(currentElement);
        const top = parseFloat(css.marginTop);
        if (top > 0 && css.breakBefore === "auto") {
          currentElement.style.marginTop = Math.max(0, top - progress.previousMargin) + "px";
          originalBlocks.delete(currentElement);
        }
      }
      const constraints = { reserved: (i: number) => dom!.notes.reserved(i), minimumPage: (n: Node) => dom!.notes.minimumPage(n) };
      const paginator = columns === 1 ? pageFlow(dom.document, flow, area, pitch, this.limits, 1, constraints)
        : columnFlow(dom.document, flow, area, pitch, width, columns, wordPx(section.columns?.gap ?? 0), section.columns?.separator ?? false, this.limits, dom.source!, constraints, undefined, section.columns?.widths?.map(wordPx), section.columns?.spaces?.map(wordPx));
      dom.notes.attachSections([{ definition: dom.metadata.sections[0]!, element: flow }]);
      const endnoteRegions = [...flow.querySelectorAll<HTMLElement>(":scope > .sdk-word-endnotes")];
      if (!finalEndnotes.length) for (const region of endnoteRegions) region.remove();
      let columnBottom = 0;
      let pages: readonly RenderedPage[] = [];
      for (let pass = 0; pass < this.limits.maxLayoutPasses; pass++) {
        if (pass) paginator.reset();
        for (const block of batch) {
          const element = flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(block.nodeId) + '"]');
          const target = element?.closest<HTMLElement>(".sdk-word-floating-table") ?? element;
          if (target) paginator.layout(target);
        }
        if (finalEndnotes.length) for (const region of endnoteRegions) paginator.layout(region);
        const unprojectedOrigin = flow.getBoundingClientRect();
        const flowBlocks = [...batch.map(block => flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(block.nodeId) + '"]')), ...(finalEndnotes.length ? endnoteRegions : [])]
          .filter((element): element is HTMLElement => !!element && element.style.position !== "absolute" && element.closest<HTMLElement>(".sdk-word-floating-table")?.style.position !== "absolute");
        columnBottom = flowBlocks.length ? Math.max(...flowBlocks.map(element => element.getBoundingClientRect().bottom)) - unprojectedOrigin.top - ((paginator.count - 1) * columns + (paginator.endColumn ?? 0)) * area : 0;
        paginator.project?.();
        pages = Array.from({ length: paginator.count }, (_, i) => ({ pageId: "doffi-word-local-" + i, index: i, sectionId: dom!.metadata.sections[0]!.sectionId, number: basePage + i + 1, label: String(basePage + i + 1), rect: { x: -setup.margins.left, y: i * pitch * .75 - setup.margins.top, width: setup.width, height: setup.height }, setup, blank: paginator.blanks.has(i) }));
        if (rows && !directory && inset > 0.5 && paginator.count > 1) {
          // Finish a partial physical page before starting a batch with a
          // repeated header. A tall single row keeps the legacy split path.
          const tableRows = [...flow.querySelectorAll<HTMLTableRowElement>("tr")].filter(r => viewNodeRole(r) !== "remove");
          const fit = tableRows.filter(r => r.getBoundingClientRect().bottom <= unprojectedOrigin.top + area + 0.1).length;
          if (fit > 0 && fit < rowEnd - progress.row) { progress.rowBatchLimit = fit; return undefined; }
          if (!fit && (tableRows[0]?.getBoundingClientRect().height ?? area + 1) <= area) {
            progress.advance = (basePage + 1) * pitch - progress.initialInset; progress.rowBatchLimit = MAX_TABLE_UNIT_ROWS; return undefined;
          }
        }
        if (dom.drawings.active || dom.floatingTables.active) {
          const placement = wordFloatingPlacement(this.limits);
          const finish = dom.drawings.measure(pages, flow, placement);
          dom.floatingTables.measure(pages, flow, placement);
          placement.place(); finish?.(); dom.measureDrawingText();
        }
        if (dom.centeredWrap.active && dom.source) { dom.centeredWrap.measure(pages, flow); if (dom.centeredWrap.changed) dom.source.reindex(); }
        pages = dom.notes.measure(pages);
        if (!dom.notes.changed && !dom.drawings.changed && !dom.floatingTables.changed && !dom.centeredWrap.changed) break;
        if (pass + 1 === this.limits.maxLayoutPasses) throw new DocumentError("ResourceLimitExceeded", dom.drawings.changed || dom.floatingTables.changed || dom.centeredWrap.changed ? "Chunk floating content or footnote pagination did not converge." : "Chunk footnote pagination did not converge.");
        await checkpoint();
      }
      await checkpoint();
      const origin = flow.getBoundingClientRect();
      const projectedDirectory = columnField && currentElement && columnField.querySelector("[data-word-toc-target]")
        ? columnDirectory(currentElement, columnField, origin, pitch) : undefined;
      const flowBlocks = [...batch.map(block => flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(block.nodeId) + '"]')), ...(finalEndnotes.length ? endnoteRegions : [])]
        .filter((element): element is HTMLElement => !!element && element.style.position !== "absolute" && element.closest<HTMLElement>(".sdk-word-floating-table")?.style.position !== "absolute");
      const measuredPageCount = Math.max(paginator.count, pages.length);
      let bottom = paginator.bottom(measuredPageCount - 1);
      for (const element of flowBlocks) bottom = Math.max(bottom, element.getBoundingClientRect().bottom - origin.top - (measuredPageCount - 1) * pitch);
      for (const note of dom.scope.querySelectorAll<HTMLElement>(".sdk-word-notes > *")) bottom = Math.max(bottom, note.getBoundingClientRect().bottom - origin.top - (measuredPageCount - 1) * pitch);
      const trailing = flowBlocks[flowBlocks.length - 1];
      progress.previousMargin = trailing?.matches("p,h1,h2,h3,h4,h5,h6")
        ? Math.max(0, parseFloat(dom.document.defaultView!.getComputedStyle(trailing).marginBottom) || 0) : 0;
      const consumed = (measuredPageCount - 1) * pitch + (columns === 1 ? Math.min(area, Math.max(0, bottom)) / area : ((paginator.endColumn ?? 0) + Math.min(area, Math.max(0, columnBottom)) / area) / columns) * pitch - inset / area * pitch;
      for (const block of batch) {
        const item = flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(block.nodeId) + '"]');
        const box = item?.getBoundingClientRect(), top = box ? box.top - origin.top : inset;
        const projected = item === currentElement ? projectedDirectory : undefined;
        const blockStart = projected?.first ?? Math.max(0, Math.floor((top + 0.1) / pitch));
        const blockEnd = projected?.last ?? (box ? Math.max(blockStart, Math.floor((box.bottom - origin.top - 0.1) / pitch)) : measuredPageCount - 1);
        const relTop = basePage * pitch + (projected?.startTop ?? top) - progress.initialInset;
        const height = rows || projected ? consumed : box?.height ?? 0;
        if (!rows || progress.row === 0) progress.blocks.push({ blockId: block.nodeId, startPage: basePage + blockStart, endPage: basePage + blockEnd, relTopPx: relTop, heightPx: height, splitOffsets: [] });
        else {
          const old = progress.blocks[progress.blocks.length - 1]!;
          progress.blocks[progress.blocks.length - 1] = { ...old, endPage: basePage + blockEnd, heightPx: old.heightPx + consumed, splitOffsets: [...old.splitOffsets, progress.row] };
        }
      }
      dom.continuationCells();
      const batchIds = new Set(batch.map(b => b.nodeId)), geometry: FragmentGeometry = { nodes: new WeakMap() };
      for (let page = 0; page < measuredPageCount; page++) {
        await checkpoint();
        const pageTop = origin.top + page * pitch;
        for (const child of [...flow.children, ...dom.scope.querySelectorAll<HTMLElement>(".sdk-word-notes > *")] as HTMLElement[]) {
          const floatingTable = child.matches(".sdk-word-floating-table") ? child.querySelector<HTMLTableElement>("table[data-node-id]") : null;
          if (child.matches(".sdk-page-gap") || child.parentElement === flow && !batchIds.has(floatingTable?.dataset.nodeId ?? child.dataset.nodeId!) && !child.matches(".sdk-word-endnotes")) continue;
          if (floatingTable) {
            const rect = child.getBoundingClientRect();
            if (child.style.position === "absolute" && (!descriptor.tableRows || descriptor.tableRows.from === 0 && descriptor.tableRows.to === descriptor.tableRows.total && progress.row === 0 && rowEnd === rows)) {
              const source = view.nodes.get(floatingTable.dataset.nodeId!), box = floatingTable.getBoundingClientRect();
              if (source && box.height <= area) {
                const record = view.records.find(item => item.field === "tables" && (item.value as unknown as { nodeId: string }).nodeId === source.nodeId), contexts = this.floatingTableContexts.get(job.id) ?? [];
                this.floatingTableContexts.set(job.id, [...contexts.filter(item => item.node.nodeId !== source.nodeId), { ownerChunkId: job.id, node: { ...source, children: [] }, ...(record ? { record } : {}), leftPx: box.left - origin.left, topPx: basePage * pitch + box.top - origin.top - progress.initialInset, widthPx: box.width, heightPx: box.height, bottomDistancePx: Math.max(0, parseFloat(dom.document.defaultView!.getComputedStyle(child).paddingBottom) || 0), remainingChunks: 8 }]);
              }
            }
            // Absolute carriers own page coordinates and may lie in margins.
            // Their anchor selects the page; clipping by body bounds loses them.
            const anchor = child.previousElementSibling;
            const anchorTop = anchor?.getBoundingClientRect().top ?? rect.top;
            const anchorPage = Math.max(0, Math.floor((anchorTop - origin.top + 0.1) / pitch));
            const front = child.style.position === "absolute" || rect.left < origin.left - 0.1 || rect.right > origin.left + width + 0.1 || rect.top < origin.top + anchorPage * pitch - 0.1;
            const targetPage = rect.top >= origin.top + (anchorPage + 1) * pitch - 0.1
              ? Math.min(measuredPageCount - 1, Math.floor((rect.top - origin.top + 0.1) / pitch)) : anchorPage;
            if (front && page !== targetPage) continue;
            const data = front ? wordDomData(child) : fragmentData(child, pageTop, pageTop + area, dom.document, columns > 1, geometry);
            if (data) progress.fragments.push({ page: basePage + page, blockId: floatingTable.dataset.nodeId!, layer: front ? "front" : "body", topPx: front ? rect.top - pageTop + wordPx(setup.margins.top) : Math.max(0, rect.top - pageTop), leftPx: rect.left - origin.left + (front ? wordPx(setup.margins.left) : 0), widthPx: rect.width, data: stripFragmentOffset(data, dom.document) });
            continue;
          }
          if (projectedDirectory && child === currentElement) {
            const part = projectedDirectory.fragment(page);
            if (part) {
              const block = progress.blocks[progress.blocks.length - batch.length]!;
              appendDirectoryFragment(progress.fragments, directory, { ...part, page: basePage + page, blockId: node.nodeId,
                ...(section.lineNumbers ? { lineBands: lineNumberBands(child, pageTop, pageTop + area) } : {}) },
                block.startPage, rowEnd === rows && page === projectedDirectory.last, directoryStyle, true);
            }
            continue;
          }
          const rect = child.getBoundingClientRect();
          if (rect.height > 0 && (rect.bottom <= pageTop + .1 || rect.top >= pageTop + area - .1)) continue;
          const data = originalBlocks.has(child) && rect.height > 0 && rect.top >= pageTop - .1 && rect.bottom <= pageTop + area + .1 &&
              !child.getElementsByClassName("sdk-page-gap").length
            ? originalBlocks.get(child) : fragmentData(child, pageTop, pageTop + area, dom.document, columns > 1, geometry);
          if (data) {
            // The continuation already begins at the wrap chosen by the
            // paginator. Applying a second first-line indent can add a line
            // and paint over the following paragraph.
            const style = columns > 1 ? ";left:0;top:0" :
              rect.top < pageTop - 0.1 && child.matches("p,h1,h2,h3,h4,h5,h6") ? ";text-indent:0" : "";
            const normalized = style ? { ...data, attrs: { ...data.attrs, style: (data.attrs.style ?? "") + style } } : data;
            const fragment: WordPageFragment = { page: basePage + page, blockId: child.parentElement === flow ? child.dataset.nodeId ?? "doffi-word-endnotes-" + descriptor.sectionIndex : node.nodeId, topPx: Math.max(0, rect.top - pageTop), leftPx: rect.left - origin.left, widthPx: rect.width, heightPx: Math.min(area, Math.max(0, rect.bottom - pageTop)) - Math.max(0, rect.top - pageTop), ...(section.lineNumbers ? { lineBands: lineNumberBands(child, pageTop, pageTop + area) } : {}), data: normalized, ...(rows && !directory ? { tableOffsetPx: progress.advance, tableEndPx: progress.advance + consumed } : {}) };
            if (directory && child === currentElement) {
              const block = progress.blocks[progress.blocks.length - 1]!;
              appendDirectoryFragment(progress.fragments, directory, fragment, block.startPage, rowEnd === rows && fragment.page === block.endPage, columns > 1 ? directoryStyle + ";left:0;top:0" : directoryStyle);
            } else progress.fragments.push(fragment);
          }
        }
      }
      if (dom.drawings.active) for (let page = 0; page < measuredPageCount; page++) {
        for (const container of flow.querySelectorAll<HTMLElement>('.sdk-word-floating-layer > .sdk-word-floating-page[data-page-id="doffi-word-local-' + page + '"]')) {
          const layer = Number(container.style.zIndex) < 0 ? "behind" as const : "front" as const;
          for (const child of [...container.children] as HTMLElement[]) {
            const rect = child.getBoundingClientRect(), objectId = child.dataset.nodeId ?? child.querySelector<HTMLElement>("[data-node-id]")?.dataset.nodeId ?? String(progress.fragments.length);
            progress.fragments.push({ page: basePage + page, blockId: "float:" + objectId, layer, topPx: rect.top - origin.top - page * pitch + wordPx(setup.margins.top), leftPx: rect.left - origin.left + wordPx(setup.margins.left), widthPx: rect.width, data: stripFragmentOffset(wordDomData(child), dom.document) });
          }
        }
      }
      for (const id of this.options.captureTocLabels ?? []) if (flow.querySelector('.sdk-field-lines[data-node-id="' + CSS.escape(id) + '"]')) {
        const proof = directory || directoryProbe ? undefined : captureWordTocLabels(flow, id);
        if (proof) this.tocLabels.set(id, { chunkId: job.id, proof }); else this.tocLabels.delete(id);
      }
      if (rows && !directory) {
        const measuredRows = [...flow.querySelectorAll<HTMLTableRowElement>("tr")].filter(row => viewNodeRole(row) !== "remove");
        const height = measuredRows.reduce((sum, row) => sum + row.getBoundingClientRect().height, 0);
        if (height > 0 && measuredRows.length) progress.rowHeightPx = height / measuredRows.length;
      }
      progress.advance += Math.max(0, consumed); progress.rowBatchLimit = MAX_TABLE_UNIT_ROWS;
      if (rows && rowEnd < rows) progress.row = rowEnd;
      else {
        if (progress.context && !rows && !finalEndnotes.length) {
          const at = progress.cursor, end = at + batch.length, versions = progress.context.versions;
          progress.units.set(node.nodeId, {
            nodeIds: batch.map(block => block.nodeId), versions: versions.slice(at, end),
            start: startAdvance, end: progress.advance, marginIn, marginOut: progress.previousMargin,
            numbering: progress.numbering.get(node.nodeId)!, before: boundaryStyle(previous), after: followingStyle(next),
            probe: !probed ? undefined : next ? { nodeId: next.nodeId, version: versions[end]! } : null,
            blocks: progress.blocks.slice(blockStartIndex), fragments: progress.fragments.slice(fragmentStartIndex),
            fonts: dom.fonts, hasHiddenText: dom.hasHiddenText,
          });
        }
        progress.cursor += batch.length; progress.row = 0;
      }
      this.reuseUnits(progress, currentStyles);
      if (job.priority === "viewport" && progress.cursor < progress.nodes.length) {
        const partial: WordMeasuredChunk = { chunkId: job.id, metrics: { ...this.index.getChunk(job.id), estimated: true, blocks: [...progress.blocks], startInsetPx: progress.initialInset }, fragments: [...progress.fragments], fonts: [...progress.fonts.values()], hasHiddenText: progress.hasHiddenText };
        this.results.set(job.id, partial); this.options.onProgress?.(partial);
      }
      if (progress.cursor >= progress.nodes.length) return this.completed(job.id, progress);
      return undefined;
    } finally { dom?.dispose(); this.element.replaceChildren(); this.options.onSlice?.(performance.now() - start); }
  }
  // A subpixel prefix change can move the origin of the continuation.
  private currentMeasurement(chunkId: string): WordMeasuredChunk | undefined {
    const cached = this.results.get(chunkId);
    return cached && !cached.metrics.estimated &&
      (cached.metrics.precedingMarginPx ?? 0) === this.index.precedingMargin(chunkId) &&
      Math.abs((cached.metrics.startInsetPx ?? 0) - this.index.chunkStartInset(chunkId)) < 0.000001 ? cached : undefined;
  }
  /** Ordered measurement is the authoritative full-document pagination boundary. */
  async measureAll(): Promise<void> {
    return this.measureThrough(this.index.chunkIds.at(-1));
  }
  async measureThrough(last: string | undefined): Promise<void> {
    for (const id of this.index.chunkIds) {
      if (this.currentMeasurement(id)) {
        if (id === last) break;
        continue;
      }
      this.sweepLeases.set(id, (this.sweepLeases.get(id) ?? 0) + 1);
      try { await this.request(id, "background"); }
      finally { const count = (this.sweepLeases.get(id) ?? 1) - 1; if (count) this.sweepLeases.set(id, count); else this.sweepLeases.delete(id); }
      if (id === last) break;
    }
  }
  private reuseContext(view: WordChunkView): ReuseContext | undefined {
    if (!this.options.reuseUnchangedSuffix || this.options.captureTocLabels || view.blocks.length > 64 || hasWordSequenceFields(view)) return undefined;
    for (const record of view.records) {
      if (record.field === "drawings") {
        const drawing = record.value as unknown as NonNullable<WordMetadata["drawings"]>[number];
        // Only images are independent of external text stories.
        if (drawing.kind !== "image") return undefined;
      } else if (["noteReferences", "nativeFragments", "section-review"].includes(record.field)) return undefined;
    }
    const styles = this.session.getStyles(), descriptor = this.currentDescriptor(view.chunkId), section = styles.word.metadata.sections[descriptor.sectionIndex ?? 0];
    if ((section?.columns?.count ?? 1) !== 1) return undefined;
    if (view.blocks.some(node => floatingTableSource(node, styles)) || styles.themeCss.includes("--word-table-floating") && view.blocks.some(node => node.tagName === "table")) return undefined;
    const stack = [...view.blocks]; let cost = 0, units = 0;
    while (stack.length) { const node = stack.pop()!; cost += 1 + (node.runs?.length ?? 0); units += node.text?.length ?? 0; if (cost > 4000 || units > 100000 || node.properties.continuationOf || node.properties.continuationNext) return undefined; stack.push(...node.children); }
    return { metadata: styles.word.metadata, themeCss: styles.themeCss, descriptor,
      versions: this.session.layoutBlockVersions(view) };
  }
  /** The DOM and wrap exclusions live for one complete batch. Replay all of
   * its output (including float:* siblings) only at an identical flow inset. */
  private reuseUnits(progress: Progress, styles: WordStyles): void {
    const old = progress.previous, context = progress.context;
    if (!old || !context || progress.row) return;
    const pitch = this.index.pitchForChunk(context.descriptor.chunkId);
    while (progress.cursor < progress.nodes.length) {
      const at = progress.cursor, first = progress.nodes[at]!;
      const unit: MeasuredUnit | undefined = old.units.get(first.nodeId);
      if (!unit || unit.marginIn !== progress.previousMargin ||
          unit.nodeIds.some((id, i) => progress.nodes[at + i]?.nodeId !== id || context.versions[at + i] !== unit.versions[i])) return;
      const end = at + unit.nodeIds.length;
      if (unit.before !== boundaryStyle(progress.nodes[at - 1]) || unit.after !== followingStyle(progress.nodes[end]) ||
          unit.probe !== undefined && (unit.probe?.nodeId !== progress.nodes[end]?.nodeId || unit.probe?.version !== context.versions[end]) ||
          !sameCounters(unit.numbering, progress.numbering.get(first.nodeId)!)) return;
      // A formerly interior batch can now own the document's endnotes.
      if (end === progress.nodes.length && (noteDirectory(styles)?.endnotes ?? this.endnoteReferences).size) return;
      // An insertion can extend an old short batch or move a keep chain.
      const batch = [first];
      extendBatch(batch, progress, styles);
      if (batch.length !== unit.nodeIds.length) return;
      const delta = progress.advance - unit.start, absolute = progress.initialInset + delta - old.initialInset;
      const pages = Math.round(absolute / pitch);
      if (Math.abs(absolute - pages * pitch) >= 0.000001) return;
      const shifted = !delta && !pages ? unit : {
        ...unit, start: progress.advance, end: unit.end + delta,
        blocks: unit.blocks.map(block => ({ ...block, startPage: block.startPage + pages, endPage: block.endPage + pages, relTopPx: block.relTopPx + delta })),
        fragments: unit.fragments.map(fragment => ({ ...fragment, page: fragment.page + pages })),
      };
      progress.units.set(first.nodeId, shifted);
      progress.blocks.push(...shifted.blocks);
      progress.fragments.push(...shifted.fragments);
      addFonts(progress, unit.fonts);
      progress.hasHiddenText ||= unit.hasHiddenText;
      progress.previousMargin = unit.marginOut;
      progress.advance = shifted.end;
      progress.cursor = end;
    }
  }
  private completed(chunkId: string, progress: Progress): WordMeasuredChunk {
    return { chunkId, metrics: { estimated: false, heightPx: progress.advance, pageCount: Math.max(1, Math.ceil((progress.initialInset + progress.advance - 0.001) / this.index.pitchForChunk(chunkId))), blocks: progress.blocks, startInsetPx: progress.initialInset,
      precedingMarginPx: progress.precedingMargin, trailingMarginPx: progress.previousMargin }, fragments: progress.fragments, fonts: [...progress.fonts.values()], hasHiddenText: progress.hasHiddenText };
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true;
    this.scheduler.dispose(); this.scheduled = false;
    for (const id of [...this.jobs.keys()]) this.cancel(id);
    if (this.active) this.active.cancelled = true;
    this.clearStyleCaches(); this.results.clear(); this.tocLabels.clear(); this.sweepLeases.clear(); this.dependents.clear(); this.floatingTableContexts.clear(); this.fontState.loadedFontFamilies.clear(); this.fontState.requests.clear(); releaseWordChunkScope(this.element); this.element.replaceChildren(); this.element.remove(); if (this.ownsTheme) this.theme.remove();
  }
}
