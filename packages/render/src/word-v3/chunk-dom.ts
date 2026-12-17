import { includeMacWordFaces } from "../word-mac-fonts.js";
import { noteDirectory } from "./note-directory.js";
import { wordMarkCssEntries, wordDecorationRun, wordHasDecorationOverride } from "@doffi/core";
import { DocumentError, encodeThemeCss, wordChunkAssetReferences, WordMetadataSchema } from "@doffi/core";
import type { ContentDocumentModel, DeepReadonly, WordChunkDescriptor, WordChunkView, WordInlineRun, WordMetadata, WordNodeView, WordSourceElement, WordSourceNode, WordStyles, WordRecord } from "@doffi/core";
import { composeWordV3ChunkFields } from "./field-eval.js";
import { wordV3FieldsFromRecords } from "./field-records.js";
import { abortableWordRead } from "./cancel.js";
import { decorate } from "../decorate.js";
import { PreviewSource } from "../source-index.js";
import { composeWordTypography } from "../word-typography.js";
import { composeWordNumbering } from "../word-numbering.js";
import { composeWordTableLayout } from "../word-table-layout.js";
import { composeWordRowExceptions } from "../word-row-exceptions.js";
import { composeWordContextualSpacing } from "../word-contextual-spacing.js";
import { wordPunctuationLayout } from "../word-punctuation.js";
import { wordRunWidthLayout } from "../word-run-width.js";
import { wordTabLayout } from "../word-tabs.js";
import { applyWordGrid } from "../word-grid.js";
import { composeWordDrawings } from "../word-drawings.js";
import { composeWordMath } from "../word-math.js";
import { composeWordNative } from "../word-native.js";
import { composeWordControls } from "../word-controls.js";
import { composeWordNotes } from "../word-notes.js";
import { composeWordTableProperties } from "../word-table-properties.js";
import { composeWordTableSpacing } from "../word-table-spacing.js";
import { composeWordTableBidi } from "../word-table-bidi.js";
import { composeWordTableIndent } from "../word-table-indent.js";
import { composeWordFloatingTables } from "../word-floating-tables.js";
import { composeWordContinuationCells } from "../word-continuation-cells.js";
import { wordCenterWrap } from "../word-center-wrap.js";
import { composeWordRowSpacing } from "../word-row-spacing.js";
import { composeWordRowHeights } from "../word-row-heights.js";
import { composeWordTextRuns } from "../word-text-runs.js";
import { composeWordRunDecorations } from "../word-run-decorations.js";
import { markViewNode, viewNodeRole, ownViewAttribute, ownedViewAttribute, ownViewStyle, ownedViewStyle, viewStyleSource, hideFromViewSelection, hiddenFromViewSelection, measureViewContent, isMeasuredViewContent } from "../view-nodes.js";
import { composeWordParagraphMarks } from "../word-paragraph-marks.js";
import { composeWordLanguages } from "../word-languages.js";
import { loadWordFontProbe, releaseWordFontProbe } from "../word-font-probe.js";
import { FontProbeCache } from "../font-probe-cache.js";
import { collectDocumentFontNames, hasUnloadedWordWebFonts, previewFontAvailable, loadWordWebFonts, resolvePreviewFontsInScope } from "../fonts.js";
import type { HostedWordFonts, WordWebFont } from "../fonts.js";
import type { RenderLimits } from "../contracts.js";

const scopeFontProbes = new WeakMap<HTMLElement, FontProbeCache>();
export function releaseWordChunkScope(scope: HTMLElement): void { scopeFontProbes.get(scope)?.clear(); scopeFontProbes.delete(scope); const document = scopedDocuments.get(scope); if (document) releaseWordFontProbe(document); scopedDocuments.delete(scope); scopedRoots.delete(scope); scopedThemes.delete(scope); }
const admittedThemes = new WeakMap<WordStyles, string>();
const appliedThemes = new WeakMap<HTMLStyleElement, string>();
/** Candidate, measure pool and visible pages can all own the same sheet. */
export function applyWordTheme(sheet: HTMLStyleElement | undefined, styles: WordStyles): void {
  if (admittedThemes.get(styles) !== styles.themeCss) { encodeThemeCss(styles.themeCss); admittedThemes.set(styles, styles.themeCss); }
  if (sheet && appliedThemes.get(sheet) !== styles.themeCss) {
    sheet.textContent = styles.themeCss;
    appliedThemes.set(sheet, styles.themeCss);
  }
}
const htmlTags = new Set("div article section p h1 h2 h3 h4 h5 h6 span a b strong i em u s sub sup ins del br wbr img table thead tbody tfoot tr td th colgroup col ul ol li blockquote pre ruby rt rp label".split(" "));
const checkedStyles = new WeakMap<ReadonlyMap<string, string>, Set<string>>();
const styleAssets = new WeakMap<WordStyles, ReadonlyMap<string, string>>();
function wordAssets(styles: WordStyles, view?: WordChunkView): ReadonlyMap<string, string> {
  let base = styleAssets.get(styles);
  if (!base) { base = new Map(Object.values(styles.word.assets).map(a => [a.path, a.sha256])); styleAssets.set(styles, base); }
  const extra = view ? wordChunkAssetReferences(view).filter(a => base!.get(a.path) !== a.sha256) : [];
  return extra.length ? new Map([...base, ...extra.map(a => [a.path, a.sha256] as const)]) : base;
}
function checkStyle(value: string, assets: ReadonlyMap<string, string>): void {
  let cache = checkedStyles.get(assets); if (!cache) { cache = new Set(); checkedStyles.set(assets, cache); }
  if (cache.has(value)) return;
  encodeThemeCss("p{" + value + "}");
  if (cache.size >= 4096) cache.clear(); cache.add(value);
}
function attributes(element: Element, attrs: Readonly<Record<string, string>>, assets: ReadonlyMap<string, string>): void {
  for (const [name, value] of Object.entries(attrs)) {
    const key = name.toLowerCase();
    if (key.startsWith("on") || ["srcdoc", "formaction", "action", "is", "http-equiv", "xmlns"].includes(key)) throw new DocumentError("InvalidDocument", "Executable chunk attributes are forbidden.");
    if (key === "src") {
      const sha = assets.get(value);
      if (!sha) throw new DocumentError("InvalidDocument", "Chunk media must reference an authorized CAS asset.");
      element.setAttribute("data-word-asset-sha256", sha); continue;
    }
    if (["href", "xlink:href", "poster", "srcset", "background"].includes(key)) {
      if (key === "href" && value.startsWith("#")) element.setAttribute(key, value);
      else if (key === "href" && element.localName === "a") element.setAttribute("data-word-link", value);
      else throw new DocumentError("InvalidDocument", "External chunk URLs are forbidden.");
      continue;
    }
    if (key === "style") checkStyle(value, assets);
    element.setAttribute(name, value);
  }
}
export interface WordDomData { readonly tag: string; readonly namespace?: string; readonly attrs: Readonly<Record<string, string>>; readonly children: readonly (WordDomData | string)[] }
export interface WordChunkFontState {
  readonly loadedFontFamilies: Set<string>;
  readonly requests: Map<string, ReadonlySet<string>>;
  probeReady?: Promise<void>;
  probeLoaded?: boolean;
  hosted?: HostedWordFonts;
  themeCss?: string;
}
interface ProjectionOwner { readonly index: number; readonly role?: "unwrap" | "remove"; readonly attrs: readonly string[]; readonly styles: readonly string[]; readonly source?: Readonly<Record<string, string>>; readonly hidden: boolean; readonly measured: boolean }
interface LanguageProjection { readonly data: WordDomData; readonly owners: readonly ProjectionOwner[]; readonly bytes: number; readonly nodes: number; readonly context: string; readonly requestedFonts: ReadonlySet<string> }
// These fixed preprocessing stages use authored CSS strings, never glyph
// metrics or FontFaceSet state. Every pool adds a private metric-probe face;
// counting that face would invalidate otherwise identical language inputs.
const fontIdentityAttributes = new Set(["data-node-id", "data-word-source-node", "data-word-from", "data-word-to"]);
const languageInputs = ["--word-kinsoku", "--word-word-wrap", "--word-font-hint", "--word-font-ascii", "--word-font-hAnsi", "--word-font-eastAsia", "--word-font-cs", "--word-language-val", "--word-language-eastAsia", "--word-language-bidi", "--word-font-size-cs", "--word-bold-cs", "--word-italic-cs"];
/** Immutable projection values are ordered plain data. Preserve property order:
 * CSS shorthand/longhand application may depend on it. Identity short-circuits
 * shared subtrees; text stays a string instead of becoming escaped JSON. */
function sameLanguageValue(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (!left || !right || typeof left !== "object" || typeof right !== "object" || Array.isArray(left) !== Array.isArray(right)) return false;
  if (Array.isArray(left) && left.length !== (right as unknown[]).length) return false;
  const a = left as Record<string, unknown>, b = right as Record<string, unknown>, keys = Object.keys(a), other = Object.keys(b);
  if (keys.length !== other.length) return false;
  for (let i = 0; i < keys.length; i++) { const key = keys[i]!; if (key !== other[i] || !sameLanguageValue(a[key], b[key])) return false; }
  return true;
}
/** Bounded inert preprocessing data, never a retained or detached DOM tree. */
export class WordLanguageProjectionCache {
  private readonly values = new Map<string, { node: WordNodeView; projection: LanguageProjection }>();
  private readonly contexts = new Map<string, { readonly key: string; refs: number }>();
  private bytes = 0;
  private nodes = 0;
  private hits = 0;
  private misses = 0;
  private restoredBlocks = 0;
  private captureMs = 0;
  private equivalenceMs = 0;
  get stats(): Readonly<Record<string, number>> { return { entries: this.values.size, bytes: this.bytes, nodes: this.nodes, maxBytes: 64 * 1024 * 1024, maxNodes: 500000, hits: this.hits, misses: this.misses, restoredBlocks: this.restoredBlocks, captureMs: this.captureMs, equivalenceMs: this.equivalenceMs }; }
  get(node: WordNodeView, context?: string, count = true): LanguageProjection | undefined {
    const old = this.values.get(node.nodeId);
    let same = !!old && (context === undefined || old.projection.context === context);
    if (same && old!.node !== node) {
      const start = performance.now();
      // Global chunk text offsets change when a preceding paragraph is edited.
      // Every input used by preprocessing, including permanent origins/marks,
      // must remain byte-for-byte equal; no digest or lossy hash is involved.
      const before = old!.node;
      same = before.nodeId === node.nodeId && before.kind === node.kind && before.tagName === node.tagName && before.text === node.text
        && sameLanguageValue(before.properties, node.properties) && sameLanguageValue(before.attributes, node.attributes)
        && sameLanguageValue(before.runs, node.runs) && sameLanguageValue(before.children, node.children);
      this.equivalenceMs += performance.now() - start;
    }
    if (!same) { if (count) this.misses++; return undefined; }
    if (count) this.hits++;
    this.values.delete(node.nodeId); this.values.set(node.nodeId, { node, projection: old!.projection }); return old!.projection;
  }
  private remove(id: string): void {
    const old = this.values.get(id)!.projection, context = this.contexts.get(old.context)!;
    this.bytes -= old.bytes; this.nodes -= old.nodes; this.values.delete(id);
    if (!--context.refs) { this.bytes -= context.key.length * 2 + 128; this.contexts.delete(context.key); }
  }
  clearBlocks(blocks: readonly WordNodeView[]): void {
    for (const block of blocks) if (this.values.has(block.nodeId)) this.remove(block.nodeId);
  }
  set(node: WordNodeView, value: LanguageProjection): void {
    if (this.values.has(node.nodeId)) this.remove(node.nodeId);
    if (value.bytes > 64 * 1024 * 1024 || value.nodes > 500000) return;
    let context = this.contexts.get(value.context);
    if (!context) { context = { key: value.context, refs: 0 }; this.contexts.set(context.key, context); this.bytes += context.key.length * 2 + 128; }
    context.refs++; this.values.set(node.nodeId, { node, projection: { ...value, context: context.key } }); this.bytes += value.bytes; this.nodes += value.nodes;
    while (this.bytes > 64 * 1024 * 1024 || this.nodes > 500000) this.remove(this.values.keys().next().value!);
  }
  capture(node: WordNodeView, element: HTMLElement, context: string, requestedFonts: ReadonlySet<string>): void { const start = performance.now(); const value = captureLanguageProjection(element, context, requestedFonts); this.captureMs += performance.now() - start; this.set(node, value); }
  restored(count: number): void { this.restoredBlocks += count; }
  clear(): void { this.values.clear(); this.contexts.clear(); this.bytes = this.nodes = 0; }
}
function captureLanguageProjection(element: HTMLElement, context: string, requestedFonts: ReadonlySet<string>): LanguageProjection {
  const owners: ProjectionOwner[] = []; let bytes = 0, nodes = 0;
  const visit = (node: Node): void => {
    const index = nodes; nodes++; bytes += 64 + (node.nodeType === 3 ? (node as Text).length * 2 : 0);
    const role = viewNodeRole(node), hidden = hiddenFromViewSelection(node), measured = isMeasuredViewContent(node);
    let attrs: string[] = [], styles: string[] = [], source: Record<string, string> | undefined;
    if (node.nodeType === 1) {
      const item = node as HTMLElement, original = viewStyleSource(item);
      attrs = [...new Set([...item.getAttributeNames(), "lang", "data-sdk-word-review-block"])].filter(name => ownedViewAttribute(item, name));
      const originalStyle = (original as HTMLElement | undefined)?.style;
      styles = [...new Set([...item.style, ...(originalStyle ? [...originalStyle] : [])])].filter(name => ownedViewStyle(item, name));
      if (original) source = Object.fromEntries([...original.attributes].map(a => [a.name, a.value]));
      for (const a of item.attributes) bytes += (a.name.length + a.value.length) * 2;
    }
    if (role || hidden || measured || attrs.length || styles.length) owners.push({ index, ...(role ? { role } : {}), attrs, styles, ...(source ? { source } : {}), hidden, measured });
    [...node.childNodes].forEach(visit);
  };
  visit(element); for (const name of requestedFonts) bytes += name.length * 2 + 32;
  return { data: wordDomData(element), owners, bytes, nodes, context, requestedFonts };
}
function restoreLanguageProjection(document: Document, projection: LanguageProjection): HTMLElement {
  let index = 0, cursor = 0;
  return instantiateWordDomData(document, projection.data, (node, data) => {
    const owner = projection.owners[cursor];
    if (!owner || owner.index !== index++) return;
    cursor++;
    if (owner.role) markViewNode(node, owner.role); if (owner.hidden) hideFromViewSelection(node); if (owner.measured) measureViewContent(node);
    if (node.nodeType !== 1 || typeof data === "string") return;
    const item = node as Element;
    if (owner.styles.length) {
      for (const [name, value] of Object.entries(owner.source ?? {})) item.setAttribute(name, value);
      ownViewStyle(item, ...owner.styles);
      for (const a of [...item.attributes]) if (data.attrs[a.name] === undefined) item.removeAttribute(a.name);
    }
    for (const name of owner.attrs) ownViewAttribute(item, name);
  }) as HTMLElement;
}
/** An isolated field refresh can change the starting height of an otherwise
 * identical measurement unit. Retain inert typeset data only. The candidate
 * still creates its own DOM and runs the full paginator at the new inset. */
export interface WordReflowUnit {
  readonly viewport: { readonly width: number; readonly height: number; readonly dpr: number };
  readonly blocks: readonly WordDomData[];
  readonly data: WordDomData;
  readonly nodes: number;
  readonly bytes: number;
  readonly fonts: WordChunkDom["fonts"];
  readonly removed: readonly number[];
  readonly unwrapped: readonly number[];
}
function captureReflowUnit(scope: HTMLElement, flow: HTMLElement, fonts: WordChunkDom["fonts"], remainingBytes: number): WordReflowUnit | undefined {
  let nodes = 0, bytes = 0;
  const removed: number[] = [], unwrapped: number[] = [], blocks: WordDomData[] = [];
  const visit = (node: Node): WordDomData | string | undefined => {
    const role = viewNodeRole(node);
    if (role === "remove" && !isMeasuredViewContent(node)) removed.push(nodes);
    if (role === "unwrap") unwrapped.push(nodes);
    nodes++;
    bytes += 64;
    if (node.nodeType === 3) bytes += (node as Text).length * 2;
    const roleBytes = (removed.length + unwrapped.length) * 8;
    if (bytes + roleBytes > remainingBytes) return;
    if (node.nodeType === 3) return (node as Text).data;
    const element = node as Element, tag = element.localName;
    if (tag === "img" || tag === "svg" || tag === "math" || tag === "style" || tag === "table") return;
    const attrs: Record<string, string> = {}, children: (WordDomData | string)[] = [];
    for (const { name, value } of element.attributes) {
      if (name === "src" || name === "data-word-tab" || name === "data-word-field" || name === "data-word-native-object" ||
          name === "class" && (element.classList.contains("sdk-field-display") || element.classList.contains("sdk-story-label"))) return;
      bytes += (name.length + value.length) * 2;
      if (bytes + roleBytes > remainingBytes) return;
      if (name === "__proto__") Object.defineProperty(attrs, name, { value, enumerable: true, configurable: true, writable: true });
      else attrs[name] = value;
    }
    for (let child = node.firstChild; child; child = child.nextSibling) {
      if (child.nodeType !== 1 && child.nodeType !== 3) continue;
      const value = visit(child);
      if (value === undefined) return;
      if (element === flow && typeof value !== "string") blocks.push(value);
      children.push(value);
    }
    return { tag, attrs, children };
  };
  const data = visit(scope);
  if (!data || typeof data === "string") return;
  const view = scope.ownerDocument.defaultView!;
  const viewport = { width: view.innerWidth, height: view.innerHeight, dpr: view.devicePixelRatio };
  return { viewport, data, blocks, nodes, bytes: bytes + (removed.length + unwrapped.length) * 8, fonts, removed, unwrapped };
}

export interface WordChunkDomOptions {
  readonly captureReflow?: { readonly remainingBytes: number; save(unit: WordReflowUnit): void };
  readonly rowOffset?: number; readonly totalRows?: number; readonly blocks?: readonly WordNodeView[]; readonly lookahead?: () => WordNodeView | undefined; readonly fonts?: readonly WordWebFont[]; readonly limits: Readonly<RenderLimits>; readonly scope?: HTMLDivElement; readonly sharedThemeStyle?: HTMLStyleElement; readonly fontState?: WordChunkFontState; readonly checkpoint?: () => Promise<void>; readonly storyViews?: readonly WordChunkView[]; readonly flowWidthPx?: number; readonly signal?: AbortSignal; readonly languageCache?: WordLanguageProjectionCache; readonly cacheLanguageBlock?: (node: WordNodeView) => boolean }
export interface WordChunkDom {
  readonly hasHiddenText: boolean;
  readonly scope: HTMLElement;
  readonly article: HTMLElement;
  readonly flow: HTMLElement;
  readonly document: Document;
  readonly source: PreviewSource;
  readonly metadata: WordStyles["word"]["metadata"];
  readonly fonts: ReturnType<typeof resolvePreviewFontsInScope>;
  readonly notes: ReturnType<typeof composeWordNotes>;
  readonly drawings: ReturnType<typeof composeWordDrawings>;
  readonly floatingTables: ReturnType<typeof composeWordFloatingTables>;
  readonly centeredWrap: ReturnType<typeof wordCenterWrap>;
  readonly continuationCells: () => void;
  readonly punctuation: ReturnType<typeof wordPunctuationLayout>;
  readonly widths: ReturnType<typeof wordRunWidthLayout>;
  readonly tabs: ReturnType<typeof wordTabLayout>;
  measureDrawingText(): void;
  dispose(): void;
}
/** A deliberately restricted legacy-layout capability. All selector, element
 * inventory and insertion roots are the current chunk. Native DOM factories
 * and geometry still use the host realm. No V1 full-document paginator runs. */
const scopedDocuments = new WeakMap<HTMLElement, Document>();
const scopedRoots = new WeakMap<HTMLElement, HTMLElement>();
const scopedThemes = new WeakMap<HTMLElement, HTMLStyleElement | undefined>();
export function scopedWordDocument(document: Document, scope: HTMLElement, sharedThemeStyle?: HTMLStyleElement, queryScope: HTMLElement = scope): Document {
  scopedRoots.set(scope, queryScope);
  scopedThemes.set(scope, sharedThemeStyle);
  const known = scopedDocuments.get(scope); if (known) return known;
  const root = (): HTMLElement => scopedRoots.get(scope) ?? scope;
  const query = (value: string) => {
    const theme = scopedThemes.get(scope);
    return theme?.matches(value) ? theme : root().querySelector(value);
  };
  const queryAll = (value: string) => {
    const theme = scopedThemes.get(scope), matches = root().querySelectorAll(value);
    return theme?.matches(value) ? [...matches, theme] : matches;
  };
  const head = new Proxy(scope, { get(_target, key) {
    if (key === "querySelectorAll") return queryAll;
    if (key === "querySelector") return query;
    const value: unknown = Reflect.get(root(), key, root()); return typeof value === "function" ? value.bind(root()) : value;
  } });
  const selector = (value: string): string => value.replace(/body\s*>\s*/g, ":scope > ");
  const proxy = new Proxy(document, { get(target, key) {
    if (key === "head") return head;
    if (key === "body" || key === "documentElement") return root();
    if (key === "querySelector") return (value: string) => query(selector(value));
    if (key === "querySelectorAll") return (value: string) => queryAll(selector(value));
    if (key === "getElementsByTagName") return (value: string) => root().getElementsByTagName(value);
    if (key === "getElementsByClassName") return (value: string) => root().getElementsByClassName(value);
    if (key === "getElementById") return (value: string) => root().querySelector('[id="' + CSS.escape(value) + '"]');
    const value: unknown = Reflect.get(target, key, target);
    return typeof value === "function" ? value.bind(target) : value;
  } });
  scopedDocuments.set(scope, proxy); return proxy;
}
function sourceNode(document: Document, source: WordSourceNode, assets: ReadonlyMap<string, string>): Node {
  if (source.kind === "text") return document.createTextNode(source.text);
  if (source.kind === "chunks") throw new DocumentError("InvalidDocument", "Unresolved chunk source.");
  const node = createElement(document, source.tagName, source.attributes, assets);
  for (const child of source.children) node.appendChild(sourceNode(document, child, assets));
  return node;
}
function createElement(document: Document, tag: string, attrs: Readonly<Record<string, string>>, assets: ReadonlyMap<string, string>): HTMLElement {
  if (!htmlTags.has(tag)) throw new DocumentError("InvalidDocument", "Unsupported or executable chunk element: " + tag);
  const node = document.createElement(tag); attributes(node, attrs, assets); return node;
}
function runMarks(element: HTMLElement, run: WordInlineRun): void {
  for (const [key, value] of wordMarkCssEntries(run.marks, run.sourceMarks, run.text, run.path)) element.style.setProperty(key, value);
}

export function instantiateWordNode(document: Document, node: WordNodeView, assets: ReadonlyMap<string, string>): HTMLElement {
  if (node.properties.opaque) return sourceNode(document, node.properties.opaque as unknown as WordSourceElement, assets) as HTMLElement;
  const element = createElement(document, node.tagName, node.attributes, assets);
  if (node.runs) {
    const resetDecoration=wordHasDecorationOverride(node.runs);if(resetDecoration){element.style.textDecoration="none";element.style.textDecorationLine="none";}
    let path: readonly WordSourceElement[] = [], parents: HTMLElement[] = [element];
    for (const originalRun of node.runs) {
      const run=wordDecorationRun(originalRun,resetDecoration);
      let shared = 0;
      while (shared < path.length && shared < run.path.length && path[shared]!.tagName === run.path[shared]!.tagName && sameLanguageValue(path[shared]!.attributes, run.path[shared]!.attributes)) shared++;
      parents.length = shared + 1;
      for (let i = shared; i < run.path.length; i++) {
        const item = run.path[i]!, child = createElement(document, item.tagName, item.attributes, assets);
        parents[parents.length - 1]!.append(child); parents.push(child);
      }
      const span = document.createElement("span");
      const projections = node.properties["v3:continuations"] as unknown as { nodeId: string; from: number; to: number }[] | undefined;
      const projection = projections?.find(p => run.from >= p.from && run.from < p.to);
      span.dataset.wordSourceNode = projection?.nodeId ?? node.nodeId;
      span.dataset.wordFrom = String(run.from - (projection?.from ?? 0)); span.dataset.wordTo = String(run.to - (projection?.from ?? 0));
      if (projection && projection.nodeId !== node.nodeId && run.from === projection.from) span.dataset.nodeId = projection.nodeId;
      runMarks(span, run);
      if (run.embed?.kind === "paragraph-mark") {
        // A formatted empty paragraph has only a noneditable native mark.
        // Its caret still needs a zero-width source before the mark so a
        // click in an empty cell cannot target the previous selection.
        if (run.from === 0) {
          span.dataset.wordTo = span.dataset.wordFrom;
          span.append(document.createTextNode(""));
          element.append(span);
        }
        const marker = sourceNode(document, run.embed.source, assets) as HTMLElement;
        for (const [key, value] of wordMarkCssEntries(run.marks, run.sourceMarks, run.text, run.path)) marker.style.setProperty(key, value);
        element.append(marker); path = run.path; continue;
      }
      span.appendChild(run.embed ? sourceNode(document, run.embed.source, assets) : document.createTextNode(run.text));
      parents[parents.length - 1]!.append(span); path = run.path;
    }
  } else for (const child of node.children) element.append(instantiateWordNode(document, child, assets));
  if (node.text === "" && !element.querySelector("[data-word-source-node]")) {
    const endpoint = document.createElement("span"); endpoint.dataset.wordSourceNode = node.nodeId; endpoint.dataset.wordFrom = "0"; endpoint.dataset.wordTo = "0";
    endpoint.append(document.createTextNode("")); element.append(endpoint, markViewNode(document.createElement("br")));
  }
  if (node.properties.continuationOf) { element.dataset.wordContinuation = "true"; element.style.marginTop = "0"; element.style.textIndent = "0"; }
  if (node.properties.continuationNext) { element.dataset.wordContinuationNext = "true"; element.style.marginBottom = "0"; }
  return element;
}
/** A row interval is selected in the data tree before any TR is instantiated. */
export function wordTableRowSlice(table: WordNodeView, from: number, to: number, repeatHeader = true): WordNodeView {
  let ordinal = 0;
  const headers: WordNodeView[] = [];
  const header = (row: WordNodeView): boolean => ["data-word-tbl-header", "data-word-repeat-header"].some(key => row.attributes[key] === "true" || row.attributes[key] === "1");
  const collect = (node: WordNodeView, thead = false): void => {
    if (node.tagName === "tr") { if (thead || header(node)) headers.push(node); return; }
    for (const child of node.children) collect(child, thead || node.tagName === "thead");
  }; collect(table);
  const select = (node: WordNodeView): WordNodeView | undefined => {
    if (node.tagName === "tr") {
      const row = ordinal++, keep = row >= from && row < to;
      if (!keep) return undefined;
      return { ...node, children: node.children.map(cell => {
        const span = Number(cell.attributes.rowspan ?? 1);
        return span > to - row ? { ...cell, attributes: { ...cell.attributes, rowspan: String(Math.max(1, to - row)) } } : cell;
      }) };
    }
    const children = node.children.map(select).filter((child): child is WordNodeView => child !== undefined);
    return { ...node, children };
  };
  const selected = select(table)!;
  if (!repeatHeader || from === 0 || !headers.length) return selected;
  const head: WordNodeView = { nodeId: table.nodeId + "-repeat", kind: "thead", tagName: "thead", properties: {}, attributes: { "data-word-repeated-header": "true" }, children: headers };
  return { ...selected, children: [head, ...selected.children.filter(n => n.tagName !== "thead" || n.children.length)] };
}
/** Legacy modules receive only the current read-only view; this adapter has no
 * package capture, serializer or asset hashing path. */
const recordFields = new Set(["conditionalFormats", "comments", "moves", "controls", "equations", "notes", "noteReferences", "drawings", "hyperlinks", "bookmarks", "fields", "tabs", "revisions", "tables"]);
interface RecordValidator { readonly element?: RecordValidator; unwrap?(): RecordValidator; safeParse(value: unknown): { readonly success: boolean } }
const validatedRecords = new WeakMap<object, Set<string>>();
/** KernelValue admits plain data, not arbitrary Word semantics. Admit typed
 * records before a legacy compositor can turn their values into CSS/SVG. */
export function validateWordChunkRecord(record: WordRecord): void {
  const value = record.value;
  if (value && typeof value === "object" && validatedRecords.get(value)?.has(record.field)) return;
  let schema: RecordValidator | undefined;
  if (recordFields.has(record.field)) {
    schema = (WordMetadataSchema.shape as unknown as Record<string, RecordValidator>)[record.field];
    while (schema && !schema.element && schema.unwrap) schema = schema.unwrap();
    if (!schema?.element) throw new DocumentError("InvalidDocument", "Unknown Word record admission schema.");
    schema = schema.element;
  } else if (record.field === "nativeFragments") schema = WordMetadataSchema.shape.nativeContent.unwrap().shape.fragments.element;
  else if (record.field === "styleDefinitions") {
    const definition = value as unknown as { styleId?: string; deleted?: boolean; style?: unknown; css?: unknown };
    if (definition?.deleted === true && typeof definition.styleId === "string") return;
    if (!definition || typeof definition.css !== "string" || !WordMetadataSchema.shape.styles.element.safeParse(definition.style).success) throw new DocumentError("InvalidDocument", "Invalid Word style definition record.");
    encodeThemeCss(definition.css);
  } else if (record.field === "numberingDefinitions") {
    const definition = value as Record<string, unknown>, { css, assets: _assets, ...native } = definition; if (!WordMetadataSchema.shape.numbering.element.safeParse(native).success) throw new DocumentError("InvalidDocument", "Invalid Word numbering definition."); if (typeof css === "string") encodeThemeCss(css);
  } else return; // Review/history records are not rendering metadata.
  if (schema && !schema.safeParse(value).success) throw new DocumentError("InvalidDocument", "Invalid Word metadata record: " + record.field);
  if (value && typeof value === "object") { const fields = validatedRecords.get(value) ?? new Set<string>(); fields.add(record.field); validatedRecords.set(value, fields); }
}
const modelSheets = new WeakMap<WordStyles, { path: string; css: string }[]>();
function layoutModel(styles: WordStyles, view: WordChunkView, descriptor: WordChunkDescriptor, storyViews: readonly WordChunkView[] = [], blocks: readonly WordNodeView[] = view.blocks): { model: ContentDocumentModel; metadata: WordStyles["word"]["metadata"]; setHtml(html: () => string): void } {
  const metadata = styles.word.metadata, section = metadata.sections[descriptor.sectionIndex ?? 0]!;
  const records = [...view.records, ...storyViews.flatMap(v => v.records)];
  const fields: Record<string, unknown> = Object.create(null) as Record<string, unknown>;
  for (const record of records) {
    validateWordChunkRecord(record);
    if (!recordFields.has(record.field) || record.field === "fields" || record.field === "tabs") continue;
    const values = fields[record.field] as unknown[] | undefined;
    if (values) values.push(record.value); else fields[record.field] = [...((metadata.word as unknown as Record<string, unknown[]> | undefined)?.[record.field] ?? []), record.value];
  }
  if (metadata.word) {
    // Grid and table-format edits live in the current Kernel tree. Preserve
    // imported native properties while deriving these current values and the
    // minimal record for a newly created table, just as native assembly does.
    const current = new Map([view, ...storyViews].flatMap(part => [...part.nodes.values()].filter(node => node.kind === "table").map(node => [node.nodeId, node] as const)));
    // A neighboring floating-table obstacle is a rowless source projection
    // supplied in this unit's roots, never a new node in the owning chunk.
    for (const node of blocks) if (node.kind === "table") current.set(node.nodeId, node);
    if (current.size) {
      const properties = (node: WordNodeView): Record<string, unknown> => Object.fromEntries(["grid", "lookMask", "rowBandSize", "columnBandSize"].flatMap(key => node.properties[key] === undefined ? [] : [[key, node.properties[key]]]));
      const tables = [...(fields.tables ?? metadata.word.tables) as readonly DeepReadonly<WordMetadata["tables"][number]>[]].map(table => {
        const node = current.get(table.nodeId); if (!node) return table; current.delete(table.nodeId);
        return { ...table, ...properties(node) };
      });
      for (const node of current.values()) tables.push({ nodeId: node.nodeId, grid: [], ...properties(node) });
      fields.tables = tables;
    }
  }
  if (metadata.word) fields.fields = wordV3FieldsFromRecords(metadata.word.fields, records);
  const availableStories = new Set([view, ...storyViews].flatMap(part => [...part.nodes.keys()]));
  const word = metadata.word ? { ...metadata.word, ...fields, stories: metadata.word.stories.filter(story => story.kind === "main" || availableStories.has(story.rootNodeId)),
    ...(metadata.word.nativeContent ? { nativeContent: { ...metadata.word.nativeContent, fragments: [...metadata.word.nativeContent.fragments, ...records.filter(r => r.field === "nativeFragments").map(r => r.value)] } } : {}),
  } as DeepReadonly<WordMetadata> : undefined;
  const scoped = { ...metadata, sections: [section], ...(word ? { word } : {}) };
  let sheets = modelSheets.get(styles); if (!sheets) { sheets = [{ path: "theme.css", css: styles.themeCss }]; modelSheets.set(styles, sheets); }
  let html: (() => string) | undefined, serialized: string | undefined;
  const snapshot = { metadata: scoped, get html() { return serialized ??= html?.() ?? ""; }, styles: sheets };
  type LayoutNode = { readonly nodeId: string; readonly tagName: string; readonly attributes: Readonly<Record<string, string>>; readonly text: string; readonly parentNodeId?: string };
  const allNodes = new Map<string, LayoutNode>(); let anonymous = 0;
  const sourceText = (source: WordSourceNode): string => source.kind === "text" ? source.text : source.kind === "chunks" ? "" : source.tagName === "img" ? "\ufffc" : source.tagName === "br" ? "\n" : source.children.map(sourceText).join("");
  const sourceNode = (source: WordSourceNode, parentNodeId?: string): string | undefined => {
    if (source.kind !== "element") return undefined;
    const id = source.attributes["data-node-id"] ?? "word-v3-context-" + anonymous++;
    allNodes.set(id, { nodeId: id, tagName: source.tagName, attributes: source.attributes, text: sourceText(source), ...(parentNodeId ? { parentNodeId } : {}) });
    for (const child of source.children) sourceNode(child, id);
    return id;
  };
  const structuralNode = (node: WordNodeView, parentNodeId?: string): void => {
    const text = node.runs ? node.runs.map(run => run.embed ? sourceText(run.embed.source) : run.text).join("") : node.text ?? "";
    allNodes.set(node.nodeId, { ...node, text, ...(parentNodeId ? { parentNodeId } : {}) });
    for (const run of node.runs ?? []) {
      let parent = node.nodeId;
      for (const path of run.path) parent = sourceNode(path, parent) ?? parent;
      if (run.embed) sourceNode(run.embed.source, parent);
    }
    for (const child of node.children) structuralNode(child, node.nodeId);
  };
  const addView = (part: WordChunkView, roots: readonly WordNodeView[], definition: WordChunkDescriptor): void => {
    let parent: string | undefined;
    const ancestry = part.nodes.get(definition.rootNodeId)?.properties.styleAncestry as unknown as readonly WordSourceElement[] | undefined;
    for (const element of ancestry ?? []) parent = sourceNode(element, parent);
    for (const root of roots) structuralNode(root, parent);
  };
  addView(view, blocks, descriptor);
  for (const story of metadata.word?.stories ?? []) {
    if (story.kind === "main") continue;
    const root = view.nodes.get(story.rootNodeId); if (root && !allNodes.has(root.nodeId)) structuralNode(root);
  }
  for (const part of storyViews) { const definition = styles.word.chunks.find(d => d.chunkId === part.chunkId); if (definition) addView(part, part.blocks, definition); }

  const model = { snapshot: () => snapshot, getNode: (id: string) => allNodes.get(id) } as unknown as ContentDocumentModel;
  return { model, metadata: scoped, setHtml(value) { html = value; serialized = undefined; } };
}
export async function createWordChunkDom(document: Document, parent: HTMLElement, view: WordChunkView, styles: WordStyles, descriptor: WordChunkDescriptor, options: WordChunkDomOptions): Promise<WordChunkDom> {
  applyWordTheme(options.sharedThemeStyle, styles);
  if (options.fontState && options.fontState.themeCss !== styles.themeCss) { options.fontState.requests.clear(); options.fontState.themeCss = styles.themeCss; }
  // Inherited source styles belong to this unit, never to the reusable pool.
  const scope = document.createElement("div"), article = document.createElement("article"), main = document.createElement("div"), flow = document.createElement("section");
  scope.dataset.wordChunkId = view.chunkId; scope.style.display = "flow-root";
  article.dataset.officeKind = "document"; article.dataset.nodeId = "word-v3-article";
  let bridge = layoutModel(styles, view, descriptor, options.storyViews, options.blocks);
  const word = bridge.metadata.word;
  main.dataset.officeStory = "main"; main.dataset.nodeId = word?.stories.find(s => s.kind === "main")?.rootNodeId ?? "word-v3-main";
  flow.dataset.nodeId = bridge.metadata.sections[0]!.rootNodeId; flow.className = "sdk-section sdk-page-flow";
  flow.style.cssText = "display:flow-root;position:relative";
  if (options.flowWidthPx !== undefined) flow.style.width = options.flowWidthPx + "px";
  const assets = wordAssets(styles, view);
  applyWordChunkAncestry(scope, article, main, flow, view, descriptor, styles);
  const owner = options.scope ?? scope;
  try {
    main.append(flow); article.append(main); scope.append(article);
    if (!options.sharedThemeStyle) { const sheet = document.createElement("style"); sheet.dataset.sdkSourceStyles = ""; sheet.textContent = styles.themeCss; scope.append(sheet); }
    parent.append(scope);
  // Counter transforms are applied after language projection. Keep ancestry,
  // section and computed CSS in the key even when a counter seed changes.
  const languageBase = JSON.stringify([descriptor.sectionIndex, descriptor.rootNodeId, descriptor.ownerNodeId, view.nodes.get(descriptor.rootNodeId)?.attributes, view.nodes.get(descriptor.rootNodeId)?.properties.styleAncestry, options.flowWidthPx, document.defaultView!.innerWidth, document.defaultView!.innerHeight, document.defaultView!.devicePixelRatio]);
  const languageContext = (): string => { const css = document.defaultView!.getComputedStyle(flow); return languageBase + JSON.stringify(languageInputs.map(name => css.getPropertyValue(name))); }, originalLanguageContext = languageContext();
  const blocks = options.blocks ?? view.blocks, projected = blocks.map(block => options.languageCache?.get(block, originalLanguageContext));
  let languageReady = !options.storyViews?.length && projected.length > 0 && projected.every(value => value !== undefined);
  let mixedLanguage = !options.storyViews?.length && !languageReady && projected.some(Boolean) && blocks.every(block => options.cacheLanguageBlock?.(block));
  const restoredRoots = new Set<HTMLElement>();
  if ((languageReady || mixedLanguage) && projected.reduce((count, value) => count + (value?.nodes ?? 0), 4) > options.limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Cached language projection exceeds the measurement node budget.");
  for (let i = 0; i < blocks.length; i++) {
    const projection = (languageReady || mixedLanguage) && projected[i], root = projection ? restoreLanguageProjection(document, projection) : instantiateWordNode(document, blocks[i]!, assets);
    if (projection) restoredRoots.add(root);
    flow.append(root);
  }
  const localStories = (word?.stories ?? []).filter(story => story.kind !== "main").flatMap(story => {
    const root = view.nodes.get(story.rootNodeId); return root && !view.blocks.some(block => block.nodeId === root.nodeId) ? [root] : [];
  });
  if (options.storyViews?.length || localStories.length) {
    const templates = document.createElement("div"); templates.style.display = "none";
    for (const root of localStories) templates.append(instantiateWordNode(document, root, assets));
    for (const story of options.storyViews ?? []) for (const block of story.blocks) {
      const template = instantiateWordNode(document, block, assets);
      // Repeated notes are cloned into a body fragment. Keep the original
      // story owner so a caret there targets the note, not its reference.
      if (template.dataset.officeStory === "footnote" || template.dataset.officeStory === "endnote") template.dataset.wordChunkId = story.chunkId;
      templates.append(template);
    }
    article.append(templates);
  }
    let captureReflow = options.captureReflow;
    const last = flow.lastElementChild;
    if (last && options.lookahead) {
      const css = document.defaultView!.getComputedStyle(last);
      if (css.breakAfter.startsWith("avoid") || css.pageBreakAfter === "avoid") {
        const probe = options.lookahead();
        if (probe) {
          if (captureReflow && !options.cacheLanguageBlock?.(probe)) captureReflow = undefined;
          flow.append(instantiateWordNode(document, probe, assets)); bridge = layoutModel(styles, view, descriptor, options.storyViews, [...blocks, probe]);
          if (languageReady || mixedLanguage) {
            languageReady = false;
            mixedLanguage = blocks.every(block => options.cacheLanguageBlock?.(block)) && !!options.cacheLanguageBlock?.(probe);
            if (!mixedLanguage) { flow.replaceChildren(...[...blocks, probe].map(block => instantiateWordNode(document, block, assets))); restoredRoots.clear(); }
          }
        }
      }
    }
    bridge.setHtml(() => article.outerHTML);
    const scoped = scopedWordDocument(document, owner, options.sharedThemeStyle, scope), limits = options.limits;
    const presentIds = new Set([...scope.querySelectorAll<HTMLElement>("[data-node-id]")].map(e => e.dataset.nodeId));
    const present = (items: readonly { readonly nodeId?: string | undefined }[] | undefined): boolean => Boolean(items?.some(item => item.nodeId && presentIds.has(item.nodeId)));
    if (present(word?.fields) || scope.querySelector("[data-word-field]")) composeWordV3ChunkFields(scoped, scope, view, styles, descriptor, options.limits.maxNodes);
    let probes = scopeFontProbes.get(owner); if (!probes) { probes = new FontProbeCache(); scopeFontProbes.set(owner, probes); }
    await options.checkpoint?.();
    // Request the current unit's effective faces. Unused theme definitions do
    // not turn a first-page measurement into a whole-document font preload.
    const fontState = options.fontState;
    let requested: ReadonlySet<string> | undefined;
    if (languageReady) {
      // Captured projections already proved the same source and authored CSS.
      // Reuse names, then run the normal current-font loading/retry path below.
      const names = new Set<string>();
      for (const projection of projected) for (const name of projection!.requestedFonts) names.add(name);
      requested = names;
    }
    if (!requested) {
      const fontElements = [...article.querySelectorAll<HTMLElement>("*")];
      // Cache effective requests by source styling and script roles, not text or
      // node identity. A new inline style/ancestor/class still takes the full path.
      const styledIdentityAttributes = new Set([...fontIdentityAttributes].filter(name => styles.themeCss.includes(name)));
      const fontKey = scope.style.cssText + "\u0000" + [article, ...fontElements].map(e => {
        const text = e.textContent ?? "";
        return e.localName + ":" + [...e.attributes].filter(a => !fontIdentityAttributes.has(a.name) || styledIdentityAttributes.has(a.name)).map(a => a.name + "=" + a.value).join(";") + ":" + Number(/[\u2e80-\uffef]|\p{Script_Extensions=Han}/u.test(text)) + Number(/[\u0590-\u08ff]/.test(text)) + ":" + e.children.length;
      }).join("\u0000");
      requested = fontState?.requests.get(fontKey);
      if (!requested) {
        const requestedCss: string[] = [];
        let bold = false;
        for (const element of fontElements.filter(e => e.matches("p,h1,h2,h3,h4,h5,h6,td,th,[data-word-run],[data-word-source-node]"))) {
          const css = document.defaultView!.getComputedStyle(element), text = element.textContent ?? "";
          bold ||= Number(css.fontWeight) >= 600 || css.getPropertyValue("--word-bold-cs").trim() === "1";
          requestedCss.push("font-family:" + css.fontFamily);
          for (const role of ["ascii", "hAnsi", "eastAsia", "cs"]) {
            if (role === "eastAsia" && !/[\u2e80-\uffef]|\p{Script_Extensions=Han}/u.test(text) || role === "cs" && !/[\u0590-\u08ff]/.test(text)) continue;
            const value = css.getPropertyValue("--word-font-" + role).trim();
            if (value) requestedCss.push("--word-font-" + role + ":" + value);
          }
        }
        const names = collectDocumentFontNames({ html: "", styles: [{ css: requestedCss.join(";") }], metadata: bridge.metadata });
        if (bold) includeMacWordFaces(names, options.fonts, document.defaultView!, family =>
          previewFontAvailable(family, () => probes!.canvas(() => document.createElement("canvas").getContext("2d")!), probes));
        requested = names;
        if (fontState) { if (fontState.requests.size >= 512) fontState.requests.clear(); fontState.requests.set(fontKey, requested); }
      }
    }
    if (!fontState?.probeLoaded) {
      const ready = fontState?.probeReady ?? loadWordFontProbe(scoped); if (fontState) fontState.probeReady = ready;
      await abortableWordRead(ready, options.signal);
      if (fontState) fontState.probeLoaded = true;
    }
    let hosted = fontState?.hosted;
    if (!fontState || [...requested].some(f => !fontState.loadedFontFamilies.has(f))) {
      hosted = await abortableWordRead(loadWordWebFonts(document, requested.size ? options.fonts ?? [] : [], requested), options.signal);
      if (fontState) {
        fontState.hosted = hosted;
        if (!hasUnloadedWordWebFonts(document, options.fonts ?? [], requested)) for (const f of requested) fontState.loadedFontFamilies.add(f);
      }
    }
    const checkpoint = options.checkpoint ?? (() => Promise.resolve());
    if ((languageReady || mixedLanguage) && languageContext() !== originalLanguageContext) {
      for (const [i, block] of blocks.entries()) flow.children[i]!.replaceWith(instantiateWordNode(document, block, assets));
      languageReady = mixedLanguage = false; restoredRoots.clear(); bridge.setHtml(() => article.outerHTML);
    }
    if (languageReady) options.languageCache?.restored(blocks.length);
    if (mixedLanguage) {
      // Only changed plain paragraphs need new script wrappers. Cached siblings
      // remain in their real flow, preserving CSS inheritance and adjacency.
      let count = scope.querySelectorAll("*").length;
      for (const root of [...flow.children] as HTMLElement[]) {
        if (restoredRoots.has(root)) continue;
        const compose = (work: (remaining: Readonly<RenderLimits>) => void): void => {
          const before = root.querySelectorAll("*").length;
          if (count > limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Language projection exceeds the measurement node budget.");
          work({ ...limits, maxNodes: limits.maxNodes - count }); count += root.querySelectorAll("*").length - before;
        };
        compose(remaining => composeWordTextRuns(scoped, bridge.model, remaining, root)); await checkpoint();
        composeWordParagraphMarks(scoped, bridge.model, root);
        compose(remaining => composeWordLanguages(scoped, bridge.model, remaining, root)); await checkpoint();
      }
      if (count > limits.maxNodes) throw new DocumentError("ResourceLimitExceeded", "Language projection exceeds the measurement node budget.");
      options.languageCache?.restored(restoredRoots.size);
    } else if (!languageReady) {
      composeWordTextRuns(scoped, bridge.model, limits, flow); await checkpoint();
      composeWordParagraphMarks(scoped, bridge.model);
      composeWordLanguages(scoped, bridge.model, limits, flow); await checkpoint();
    }
    if (!languageReady) {
      if (options.languageCache && !options.storyViews?.length) for (const block of blocks) {
        if (!options.cacheLanguageBlock?.(block)) continue;
        const item = flow.querySelector<HTMLElement>('[data-node-id="' + CSS.escape(block.nodeId) + '"]');
        if (item && !restoredRoots.has(item)) options.languageCache.capture(block, item, languageContext(), requested);
      }
    }
    const hasHiddenText = composeWordRunDecorations(scoped, bridge.model, limits); await checkpoint();
    composeWordContextualSpacing(scoped, bridge.model); await checkpoint();
    const textFonts = resolvePreviewFontsInScope(scoped, scope, "[data-node-id],[data-sdk-word-script-view]", probes, hosted, limits.maxNodes); await checkpoint();
    // Long paragraphs can contain a million characters in a few spans.
    // Raise the text work allowance without increasing the mounted node cap.
    composeWordTypography(scoped, bridge.model, limits, flow, limits.maxNodes * 160); await checkpoint();
    const source = new PreviewSource(scoped, bridge.model);
    for (const paragraph of scope.querySelectorAll<HTMLElement>("p,h1,h2,h3,h4,h5,h6")) {
      if (paragraph.textContent || paragraph.querySelector("br,img,[data-word-tab]")) continue;
      const cell = paragraph.parentElement;
      if (cell?.matches("td,th") && cell.lastElementChild === paragraph && cell.style.getPropertyValue("--word-cell-hide-mark").trim() === "1") {
        paragraph.style.minHeight = "0"; paragraph.style.lineHeight = "0";
      } else paragraph.append(markViewNode(document.createElement("br")));
    }
    const linkedStyles = new Set(word?.numbering.flatMap(d => d.levels.map(l => l.pStyle).filter(Boolean)) ?? []);
    const hasNumbering = Boolean(scope.querySelector("[data-word-numbering]")) || [...scope.querySelectorAll<HTMLElement>("[data-word-style]")].some(e => linkedStyles.has(e.dataset.wordStyle));
    const numberingFonts = hasNumbering ? composeWordNumbering(scoped, word, hosted, probes, undefined, descriptor.numberingStart, assets) : []; await checkpoint();
    const fonts = [...textFonts, ...numberingFonts];
    decorate(scoped, word, scope); await checkpoint();
    const hasTable = Boolean(scope.querySelector("table"));
    let rowSpacing: ReturnType<typeof composeWordRowSpacing> = new Map();
    if (hasTable) {
      composeWordTableProperties(scoped, bridge.model); composeWordTableSpacing(scoped, bridge.model); composeWordTableBidi(scoped, bridge.model); await checkpoint();
      composeWordTableIndent(scoped, bridge.model); rowSpacing = composeWordRowSpacing(scoped, bridge.model, limits);
      const rowHeights = composeWordRowHeights(scoped, bridge.model); await checkpoint();
      for (const table of flow.querySelectorAll<HTMLTableElement>("table")) { composeWordTableLayout(scoped, limits, bridge.model, table, rowHeights); composeWordRowExceptions(scoped, bridge.model, limits, table); await checkpoint(); }
    }
    if (present(word?.nativeContent?.fragments) || scope.querySelector("[data-word-native-object]")) composeWordNative(scoped, bridge.model, new Map(), limits);
    if (present(word?.controls)) composeWordControls(scoped, bridge.model);
    if (present(word?.equations) || scope.querySelector("math,[data-word-equation]")) composeWordMath(scoped, bridge.model, limits, stack => stack); await checkpoint();
    const drawings = present(word?.drawings) ? composeWordDrawings(scoped, bridge.model, limits, source) : emptyDrawings;
    // Only authored floating/table-continuation features activate these view
    // passes. Ordinary text and ordinary tables keep the existing pipeline.
    const floatingTables = hasTable && (styles.themeCss.includes("--word-table-floating") || flow.querySelector('table[style*="--word-table-floating"]'))
      ? composeWordFloatingTables(scoped, bridge.model, limits) : emptyFloatingTables;
    const continuation = hasTable && (rowSpacing.size > 0 || word?.tables.some(info => presentIds.has(info.nodeId) && info.continuationFormats?.length)
      || ((styles.themeCss.includes("--word-row-") || flow.querySelector('[style*="--word-row-"]')) && flow.querySelector('td[rowspan],th[rowspan]')));
    const continuationCells = continuation ? composeWordContinuationCells(scoped, bridge.model, limits, rowSpacing, options.rowOffset ?? 0, options.totalRows) : emptyNoop;
    const centeredWrap = drawings.active || floatingTables.active ? wordCenterWrap(scoped, bridge.model, limits) : emptyCenteredWrap;
    const punctuation = wordPunctuationLayout(scoped, word, new Set(), limits, true), widths = wordRunWidthLayout(scoped, limits), tabs = scope.querySelector("[data-word-tab]") ? wordTabLayout(scoped, word ?? { tabs: [] } as unknown as WordMetadata) : emptyTabs;
    const grid = applyWordGrid(scoped, flow, bridge.metadata.sections[0]!, limits, word);
    widths.measure(flow); tabs.measure(flow); punctuation.measure(flow); grid?.measure();
    const notes = (present(word?.noteReferences) || word?.noteReferences?.some(reference => word.notes?.some(note => note.kind === "endnote" && note.noteId === reference.noteId))) ? composeWordNotes(scoped, bridge.model, source, limits, undefined, noteDirectory(styles)?.ordinals) : emptyNotes;
    if (captureReflow && !hasHiddenText && !continuation && !drawings.active && !floatingTables.active &&
        notes === emptyNotes && document.fonts.status === "loaded" && !options.signal?.aborted) {
      const unit = captureReflowUnit(scope, flow, fonts, captureReflow.remainingBytes);
      if (unit) captureReflow.save(unit);
    }
    return { hasHiddenText, scope, article, flow, document: scoped, source, metadata: bridge.metadata, fonts, notes, drawings, floatingTables, centeredWrap, continuationCells, punctuation, widths, tabs, measureDrawingText() {
      for (const text of flow.querySelectorAll<HTMLElement>(".sdk-word-drawing-text")) {
        const localGrid = applyWordGrid(scoped, text, bridge.metadata.sections[0]!, limits, word, undefined, false);
        localGrid?.measure(); localGrid?.dispose(); widths.measure(text);
      }
    }, dispose() { notes.dispose(); drawings.reset(); floatingTables.reset(); centeredWrap.reset(); punctuation.reset(); widths.reset(); grid?.dispose(); scope.remove(); scopedRoots.delete(owner); scopedThemes.delete(owner); if (!options.scope) releaseWordChunkScope(scope); } };
  } catch (error) { scope.remove(); scopedRoots.delete(owner); scopedThemes.delete(owner); if (!options.scope) releaseWordChunkScope(scope); throw error; }
}
const emptyNoop = (): void => {};
const emptyFloatingTables: ReturnType<typeof composeWordFloatingTables> = { active: false, changed: false, diagnostics: [], reset() {}, measure() {} };
const emptyCenteredWrap: ReturnType<typeof wordCenterWrap> = { active: false, changed: false, storiesChanged: false, reset() {}, measure() {} };
const emptyTabs: ReturnType<typeof wordTabLayout> = { measure() {} };
const emptyDrawings: ReturnType<typeof composeWordDrawings> = { active: false, changed: false, diagnostics: [], reset() {}, measure() { return undefined; } };
const emptyNotes: ReturnType<typeof composeWordNotes> = { changed: false, requiredPages: 0, attachSections() {}, reserved() { return 0; }, minimumPage() { return undefined; }, measure(pages) { return pages; }, dispose() {} };
/** This path is restricted to a seeded single-column unit. It has no
 * dynamic stories, drawing passes, note layout or source projection. */
export function restoreWordReflowUnit(host: HTMLElement, unit: WordReflowUnit, maxNodes: number, section: WordChunkDom["metadata"]["sections"][number], sharedThemeStyle?: HTMLStyleElement):
  (Omit<WordChunkDom, "article" | "source" | "punctuation" | "widths" | "tabs" | "metadata"> &
    { readonly source?: undefined; readonly metadata: Pick<WordChunkDom["metadata"], "sections"> }) | undefined {
  const document = host.ownerDocument, view = document.defaultView!;
  if (unit.nodes > maxNodes || document.fonts.status !== "loaded" ||
      view.innerWidth !== unit.viewport.width || view.innerHeight !== unit.viewport.height || view.devicePixelRatio !== unit.viewport.dpr) return;
  let index = 0, cursor = 0, unwrap = 0;
  const scope = instantiateWordDomData(document, unit.data, node => {
    if (index === unit.removed[cursor]) { markViewNode(node); cursor++; }
    else if (index === unit.unwrapped[unwrap]) { markViewNode(node, "unwrap"); unwrap++; }
    index++;
  }) as HTMLElement;
  const flow = scope.querySelector<HTMLElement>(".sdk-page-flow")!;
  host.append(scope);
  return {
    scope, flow, document: scopedWordDocument(document, host, sharedThemeStyle, scope),
    hasHiddenText: false, metadata: { sections: [section] }, fonts: unit.fonts, notes: emptyNotes,
    drawings: emptyDrawings, floatingTables: emptyFloatingTables, centeredWrap: emptyCenteredWrap,
    continuationCells: emptyNoop, measureDrawingText: emptyNoop,
    dispose() { scope.remove(); scopedRoots.delete(host); scopedThemes.delete(host); },
  };
}

/** Snapshots contain inert data, not retained offscreen or detached DOM trees. */
export function wordDomData(node: Element): WordDomData {
  const attrs = Object.fromEntries([...node.attributes].filter(a => a.name !== "src").map(a => [a.name, a.value]));
  return { tag: node.localName, ...(node.namespaceURI && node.namespaceURI !== "http://www.w3.org/1999/xhtml" ? { namespace: node.namespaceURI } : {}), attrs, children: [...node.childNodes].flatMap(child => child.nodeType === 3 ? [child.nodeValue ?? ""] as (WordDomData | string)[] : child.nodeType === 1 ? [wordDomData(child as Element)] : []) };
}
export function instantiateWordDomData(document: Document, data: WordDomData, initialize?: (node: Node, data: WordDomData | string) => void): Element {
  const node = data.namespace ? document.createElementNS(data.namespace, data.tag) : document.createElement(data.tag);
  initialize?.(node, data);
  for (const [name, value] of Object.entries(data.attrs)) node.setAttribute(name, value);
  for (const child of data.children) {
    if (typeof child === "string") { const text = document.createTextNode(child); initialize?.(text, child); node.appendChild(text); }
    else node.appendChild(instantiateWordDomData(document, child, initialize));
  }
  return node;
}

/** Counter snapshots are derived once from chunk-local data, starting from the
 * persisted preceding counters. Cold skips never traverse earlier chunks. */
export function wordChunkNumberingStarts(view: WordChunkView, styles: WordStyles, descriptor: WordChunkDescriptor): ReadonlyMap<string, Readonly<Record<string, readonly number[]>>> {
  const counters = new Map(Object.entries(descriptor.numberingStart).map(([id, values]) => [id, [...values]]));
  const definitions = new Map(styles.word.metadata.word?.numbering.map(def => [def.numberingId, def]) ?? []);
  const styleLinks = new Map<string, { id: string; level: number }>();
  for (const def of definitions.values()) for (const rule of def.levels) if (rule.pStyle && !styleLinks.has(rule.pStyle)) styleLinks.set(rule.pStyle, { id: def.numberingId, level: rule.level });
  const snapshots = new Map<string, Readonly<Record<string, readonly number[]>>>();
  const walk = (node: WordNodeView): void => {
    snapshots.set(node.nodeId, Object.fromEntries([...counters].map(([id, values]) => [id, [...values]])));
    if (node.attributes["data-word-numbering-off"] !== "true") {
      const linked = styleLinks.get(node.attributes["data-word-style"] ?? ""), id = node.attributes["data-word-numbering"] ?? linked?.id, level = Number(node.attributes["data-word-level"] ?? linked?.level ?? 0), def = id ? definitions.get(id) : undefined, rule = def?.levels.find(l => l.level === level);
      if (def && rule) {
        const values = counters.get(def.numberingId) ?? []; values[level] = (values[level] ?? rule.start - 1) + 1;
        for (const deeper of def.levels) if (deeper.level > level && deeper.restart !== 0 && (deeper.restart === undefined || deeper.restart - 1 >= level)) values[deeper.level] = deeper.start - 1;
        counters.set(def.numberingId, values);
      }
    }
    for (const child of node.children) walk(child);
  };
  for (const node of view.blocks) walk(node);
  return snapshots;
}

/** Restore source ancestry for selectors and inherited theme variables without
 * retaining the package shell or giving it access to the host document. */
export function applyWordChunkAncestry(scope: HTMLElement, article: HTMLElement, main: HTMLElement, flow: HTMLElement, view: WordChunkView, descriptor: WordChunkDescriptor, styles: WordStyles): void {
  const ancestry = view.nodes.get(descriptor.rootNodeId)?.properties.styleAncestry as unknown as readonly WordSourceElement[] | undefined;
  const assets = wordAssets(styles);
  for (const source of ancestry ?? []) {
    if (source.tagName === "html" || source.tagName === "body") {
      if (source.attributes.style) {
        checkStyle(source.attributes.style, assets);
        const inherited = scope.ownerDocument.createElement("div"); inherited.style.cssText = source.attributes.style;
        for (const name of inherited.style) scope.style.setProperty(name, inherited.style.getPropertyValue(name), inherited.style.getPropertyPriority(name));
      }
    } else if (source.attributes["data-office-kind"] === "document") attributes(article, source.attributes, assets);
    else if (source.attributes["data-office-story"] === "main") attributes(main, source.attributes, assets);
    else if (source.attributes["data-node-id"] === descriptor.ownerNodeId) attributes(flow, source.attributes, assets);
  }
  for (const node of [article, main, flow]) { node.style.margin = "0"; node.style.padding = "0"; }
}
