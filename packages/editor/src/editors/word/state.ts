import { DEFAULT_DOCUMENT_READ_LIMITS, SourceStyleResolver, wordScriptRole, wordCssMarks, wordStage3MarkKeys } from "@doffi/core";
import type { WordFormat, WordTabStops, KernelValue, SourceStyleNode, WordChunkView, WordKernelSession, WordNodeView, WordSourceElement } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import type { WordV3EditorMode } from "./editor.js";
import { wordV3Paragraphs } from "./selection.js";
import type { WordV3Point, WordV3Range } from "./selection.js";

export interface WordV3TableCellContext {
  readonly chunkId: string; readonly tableId: string; readonly cellNodeId: string;
  readonly row: number; readonly col: number; readonly rowSpan: number; readonly colSpan: number;
}
export type WordV3MixedFormatKey = Exclude<keyof WordFormat,"revision"> | "characterProperties" | "paragraphProperties" | "tabs" | "outlineLevel" | "bold" | "italic" | "underline" | "strike" | "fontFamily" | "fontSize" | "color" | "background" | "hyperlink" | "align" | "styleId" | "numberingId";
export interface WordV3SelectionFormat extends Omit<WordFormat,"revision"|"bold"|"italic"|"underline"|"strike"|"background"|"color"|"fontSize"|"hyperlink"> {
  readonly paragraphBackground: string | null;
  readonly mixedParagraphProperties?: Readonly<Partial<Record<string, boolean>>>;
  readonly characterProperties: Readonly<Record<string,string>>;
  readonly paragraphProperties: Readonly<Record<string,string>>;
  readonly tabs: WordTabStops;
  readonly outlineLevel: number | null;
  readonly themeColors: readonly string[];
  readonly mixed: Readonly<Partial<Record<WordV3MixedFormatKey, boolean>>>;
  readonly range: WordV3Range; readonly collapsed: boolean;
  readonly paragraphId: string; readonly chunkId: string;
  readonly align: "left" | "right" | "center" | "justify" | "distributed";
  readonly styleId: string; readonly numberingId: string | null; readonly listLevel: number;
  readonly bold: boolean; readonly italic: boolean; readonly underline: boolean; readonly strike: boolean;
  readonly color: string | null; readonly background: string | null;
  readonly fontFamily: string | null; readonly fontSize: string | number | null; readonly hyperlink: string | null;
}
export interface WordV3OutlineItem { readonly chunkId: string; readonly nodeId: string; readonly level: number; readonly title: string; readonly loaded: boolean }
export interface WordV3NumberingOption { readonly numberingId: string; readonly kind: "bullet" | "decimal" | "other"; readonly levels: number; readonly builtin: boolean }
export interface WordV3EditorState {
  readonly zoom: number;
  readonly composing: boolean;
  readonly mode: WordV3EditorMode; readonly canUndo: boolean; readonly canRedo: boolean;
  readonly selection: WordV3SelectionFormat | null; readonly inTable: WordV3TableCellContext | null;
  readonly availableNumbering: readonly WordV3NumberingOption[];
  readonly pageIndex: number; readonly pageCount: number; readonly outline: readonly WordV3OutlineItem[];
  readonly counts: { readonly revisions: number; readonly annotations: number };
}

/** Loaded tree ancestry only. Selection state must never warm a cold chunk. */
export function wordV3NodePath(view: WordChunkView, nodeId: string): readonly WordNodeView[] {
  const visit = (node: WordNodeView, path: readonly WordNodeView[]): readonly WordNodeView[] | undefined => {
    const next = [...path, node]; if (node.nodeId === nodeId) return next;
    for (const child of node.children) { const found = visit(child, next); if (found) return found; }
    return undefined;
  };
  for (const node of view.blocks) { const found = visit(node, []); if (found) return found; }
  for (const node of view.nodes.values()) if (node.kind === "story") { const found = visit(node, []); if (found) return found; }
  return [];
}
export function wordV3TableCells(table: WordNodeView): { readonly rows: readonly WordNodeView[]; readonly cells: readonly { readonly node: WordNodeView; readonly row: number; readonly col: number; readonly rowSpan: number; readonly colSpan: number }[]; readonly columns: number } {
  const rows = table.children.flatMap(child => child.kind === "row" ? [child] : child.children.filter(node => node.kind === "row")), occupied = new Map<number, Set<number>>();
  const cells: { node: WordNodeView; row: number; col: number; rowSpan: number; colSpan: number }[] = []; let columns = 0;
  for (const [row, source] of rows.entries()) {
    let col = 0;
    for (const node of source.children.filter(child => child.kind === "cell")) {
      while (occupied.get(row)?.has(col)) col++;
      const rowSpan = Number(node.attributes.rowspan ?? 1), colSpan = Number(node.attributes.colspan ?? 1);
      cells.push({ node, row, col, rowSpan, colSpan });
      for (let r = row; r < row + rowSpan; r++) { const used = occupied.get(r) ?? new Set<number>(); for (let c = col; c < col + colSpan; c++) used.add(c); occupied.set(r, used); }
      col += colSpan; columns = Math.max(columns, col);
    }
  }
  return { rows, cells, columns };
}
export function wordV3TableContext(session: WordKernelSession, point: WordV3Point | undefined): WordV3TableCellContext | null {
  const view = point && session.getChunk(point.chunkId); if (!view || !point) return null;
  const path = wordV3NodePath(view, point.nodeId), table = [...path].reverse().find(node => node.kind === "table"), cell = [...path].reverse().find(node => node.kind === "cell");
  if (!table || !cell) return null;
  const location = wordV3TableCells(table).cells.find(value => value.node.nodeId === cell.nodeId);
  return location ? { chunkId: point.chunkId, tableId: table.nodeId, cellNodeId: cell.nodeId, row: location.row, col: location.col, rowSpan: location.rowSpan, colSpan: location.colSpan } : null;
}
export function wordV3ListState(session: WordKernelSession, node: WordNodeView): { readonly numberingId: string | null; readonly level: number } {
  if (node.attributes["data-word-numbering-off"] === "true") return { numberingId: null, level: 0 };
  const styleId = node.attributes["data-word-style"], definitions = session.getStyles().word.metadata.word?.numbering ?? [];
  const linked = styleId ? definitions.flatMap(definition => definition.levels.filter(level => level.pStyle === styleId).map(level => ({ numberingId: definition.numberingId, level: level.level })))[0] : undefined;
  return { numberingId: node.attributes["data-word-numbering"] ?? linked?.numberingId ?? null, level: Number(node.attributes["data-word-level"] ?? linked?.level ?? 0) };
}
function formattingResolver(session: WordKernelSession): SourceStyleResolver {
  const styles = session.getStyles(), defaults = new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS);
  const base = defaults.get({ tag: "span", attrs: { class: styles.word.metadata.word?.defaultRunCssClass ?? "" }, parent: undefined }), initial: Record<string, string> = {};
  for (const [key, value] of Object.entries(base)) if (key.startsWith("--word-font-") || ["color", "background-color", "font-family", "font-size", "font-weight", "font-style", "text-decoration-line"].includes(key)) initial[key] = value;
  return new SourceStyleResolver([styles.themeCss], DEFAULT_DOCUMENT_READ_LIMITS, new Set(), { initial });
}
function paragraphCss(session: WordKernelSession, chunkId: string, node: WordNodeView, resolver: SourceStyleResolver): { pCss: Readonly<Record<string,string>>; rCss: Readonly<Record<string,string>> } {
  const view = session.getChunk(chunkId)!, styles = session.getStyles(), root = styles.word.chunks.find(value => value.chunkId === chunkId)!.rootNodeId;
  const ancestry = session.loadedChunk(chunkId).projection.properties[root]?.styleAncestry as unknown as readonly WordSourceElement[] | undefined;
  let parent: SourceStyleNode | undefined;
  for (const source of ancestry ?? []) parent = { tag: source.tagName, attrs: source.attributes, parent };
  for (const source of wordV3NodePath(view, node.nodeId)) parent = { tag: source.tagName, attrs: source.attributes, parent };
  const style = styles.word.metadata.word?.styles.find(value => value.styleId === node.attributes["data-word-style"]);
  return { pCss: resolver.get(parent!), rCss: resolver.get({ tag: "span", attrs: { class: [style?.runCssClass, style?.components?.r].filter(Boolean).join(" ") }, parent }) };
}
const collectParagraphs = wordV3Paragraphs;
function paragraphHead(session: WordKernelSession, node: WordNodeView, chunkId: string): { node: WordNodeView; chunkId: string } {
  const visited = new Map<string, Set<string>>();
  while (node.properties.continuationOf) {
    const ref = node.properties.continuationOf as unknown as { chunkId: string; nodeId: string };
    let ids = visited.get(ref.chunkId); if (!ids) visited.set(ref.chunkId, ids = new Set()); if (ids.has(ref.nodeId)) break; ids.add(ref.nodeId);
    const previous = session.getChunk(ref.chunkId)?.nodes.get(ref.nodeId); if (!previous) break;
    node = previous; chunkId = ref.chunkId;
  }
  return { node, chunkId };
}
interface ParagraphFormat { readonly resolver: SourceStyleResolver; readonly format: WordV3SelectionFormat; readonly marks: Readonly<Record<string, KernelValue>> }
type ParagraphFormats = Map<string, Map<string, ParagraphFormat>>;
function paragraphFormat(session: WordKernelSession, range: WordV3Range, node: WordNodeView, chunkId: string, resolver: SourceStyleResolver): ParagraphFormat {
  const head = paragraphHead(session, node, chunkId), paragraph = head.node, { pCss, rCss: css } = paragraphCss(session, head.chunkId, paragraph, resolver), list = wordV3ListState(session, paragraph);
  const align = pCss["text-align"], family = (role: string): string | null => css["--word-font-" + role] ?? css["font-family"] ?? null;
  const marks: Readonly<Record<string, KernelValue>> = {
    ...wordCssMarks(css),
    bold: /bold|^[6-9]00$/.test(css["font-weight"] ?? ""), italic: css["font-style"] === "italic", underline: (css["text-decoration-line"] ?? "").includes("underline"), strike: css["--word-dstrike"] !== "1" && (css["text-decoration-line"] ?? "").includes("line-through"), color: css.color ?? null, background: css["background-color"] ?? null, fontSize: css["font-size"] ?? null,
    ...Object.fromEntries(["ascii", "hAnsi", "eastAsia", "cs"].map(role => [role, family(role)])),
  };
  const theme=session.getStyles().word.metadata.word?.theme?.colors;
  const themeColors=theme?["lt1","dk1","lt2","dk2","accent1","accent2","accent3","accent4","accent5","accent6"].map((key,index)=>"#"+((theme as Readonly<Record<string,string>>)[key]??["ffffff","000000","e7e6e6","44546a","4472c4","ed7d31","a5a5a5","ffc000","5b9bd5","70ad47"][index])):[];
  return { resolver, marks, format: { ...marks as WordFormat, characterProperties:css, paragraphProperties:pCss, paragraphBackground:pCss["background-color"] ?? null, outlineLevel:paragraph.attributes["data-word-outline-level"]!==undefined?(Number(paragraph.attributes["data-word-outline-level"])<9?Number(paragraph.attributes["data-word-outline-level"]):null):/^h[1-6]$/.test(paragraph.tagName)?Number(paragraph.tagName[1])-1:null,tabs:session.getStyles().word.metadata.word?.tabs.find(t=>t.paragraphNodeId===paragraph.nodeId)??{defaultInterval:36,stops:[]},themeColors,range, collapsed: range.anchor.chunkId === range.focus.chunkId && range.anchor.nodeId === range.focus.nodeId && range.anchor.offset === range.focus.offset, mixed: {},
    paragraphId: paragraph.nodeId, chunkId: head.chunkId, align: pCss["--word-distributed"] === "1" ? "distributed" : align === "center" || align === "right" || align === "justify" ? align : "left", styleId: paragraph.attributes["data-word-style"] ?? session.getStyles().word.metadata.word?.styles.find(style => style.kind === "paragraph" && style.default)?.styleId ?? "Normal", numberingId: list.numberingId, listLevel: list.level,
    bold: /bold|^[6-9]00$/.test(css["font-weight"] ?? ""), italic: css["font-style"] === "italic", underline: (css["text-decoration-line"] ?? "").includes("underline"), strike: css["--word-dstrike"] !== "1" && (css["text-decoration-line"] ?? "").includes("line-through"),
    color: css.color ?? null, background: css["background-color"] ?? null, fontSize: css["font-size"] ?? null, fontFamily: family("eastAsia") ?? family("ascii") ?? family("hAnsi"), hyperlink: null } };
}
function readParagraphFormat(cache: ParagraphFormats, session: WordKernelSession, range: WordV3Range, node: WordNodeView, chunkId: string, resolver: SourceStyleResolver): ParagraphFormat {
  const head = paragraphHead(session, node, chunkId); let formats = cache.get(head.chunkId); if (!formats) cache.set(head.chunkId, formats = new Map());
  let format = formats.get(head.node.nodeId); if (!format) { format = paragraphFormat(session, range, head.node, head.chunkId, resolver); formats.set(head.node.nodeId, format); } return format;
}
// A single OOXML run can carry four fonts. Use the character at the
// insertion point, keeping combining marks and surrogate pairs attached.
function scriptAt(text: string, offset: number) {
  let i = Math.min(offset, text.length - 1);
  while (i >= 0) {
    if (i && /[\udc00-\udfff]/.test(text[i]!)) i--;
    const ch = String.fromCodePoint(text.codePointAt(i)!);
    if (ch === "\ufffc") return undefined;
    if (!/[\p{Mark}\u200c\u200d]/u.test(ch)) return wordScriptRole(ch);
    i--;
  }
  return undefined;
}
function runFormat(base: ParagraphFormat, run: NonNullable<WordNodeView["runs"]>[number] | undefined, role?: ReturnType<typeof wordScriptRole>): WordV3SelectionFormat {
  const pathCss:Record<string,string>={}; for(const path of run?.path??[]) {for(const name of (path.attributes.class??"").split(/\s+/))Object.assign(pathCss,base.resolver.specifiedClass(name));}
  const marks: Record<string,KernelValue> = { ...base.marks, ...run?.sourceMarks, ...wordCssMarks(pathCss),...(pathCss["font-weight"]!==undefined?{bold:/bold|^[6-9]00$/.test(pathCss["font-weight"])}:{}),...(pathCss["font-style"]!==undefined?{italic:pathCss["font-style"]==="italic"}:{}), ...run?.marks }, string = (key: string): string | null => typeof marks[key] === "string" ? marks[key] as string : null;
  return { ...base.format, ...Object.fromEntries(wordStage3MarkKeys.map(key=>[key,marks[key]])), characterProperties:{...base.format.characterProperties,...pathCss}, bold: marks.bold === true, italic: marks.italic === true, underline: marks.underline === true, strike: marks.dstrike !== true && marks.strike === true,
    color: string("color"), background: string("background"), fontSize: typeof marks.fontSize === "string" || typeof marks.fontSize === "number" ? marks.fontSize : null, fontFamily: (role && string(role)) ?? string("eastAsia") ?? string("ascii") ?? string("hAnsi"), hyperlink: string("hyperlink") };
}
function wordV3PointFormat(session: WordKernelSession, range: WordV3Range | undefined, resolver?: SourceStyleResolver, includeMarks = true, cache: ParagraphFormats = new Map()): WordV3SelectionFormat | null {
  if (!range) return null;
  const point = range.focus, view = session.getChunk(point.chunkId), node = view?.nodes.get(point.nodeId); if (!node || !view) return null;
  const base = readParagraphFormat(cache, session, range, node, point.chunkId, resolver ?? formattingResolver(session)); if (!includeMarks) return base.format;
  const chunks = session.getStyles().word.chunks, anchorChunk = chunks.findIndex(value => value.chunkId === range.anchor.chunkId), focusChunk = chunks.findIndex(value => value.chunkId === point.chunkId);
  const nodes = anchorChunk === focusChunk ? collectParagraphs(view, point.nodeId) : [];
  const forward = anchorChunk < focusChunk || anchorChunk === focusChunk && (range.anchor.nodeId === point.nodeId ? range.anchor.offset < point.offset : nodes.findIndex(node => node.nodeId === range.anchor.nodeId) < nodes.findIndex(node => node.nodeId === point.nodeId));
  const offset = !base.format.collapsed && forward && point.offset > 0 ? point.offset - 1 : point.offset;
  return runFormat(base, node.runs?.find(value => value.from <= offset && value.to > offset) ?? node.runs?.[node.runs.length - 1], scriptAt(node.text ?? "", offset));
}

const mixedKeys: readonly WordV3MixedFormatKey[] = [...wordStage3MarkKeys, "outlineLevel","bold", "italic", "underline", "strike", "fontFamily", "fontSize", "color", "background", "hyperlink", "align", "styleId", "numberingId"];
/** Read only loaded projections. A cold interval in the selected story is conservatively mixed. */
export function wordV3SelectionFormat(session: WordKernelSession, range: WordV3Range | undefined, resolver?: SourceStyleResolver, includeMarks = true): WordV3SelectionFormat | null {
  if (!range) return null;
  const sharedResolver = resolver ?? formattingResolver(session), paragraphs: ParagraphFormats = new Map(), base = wordV3PointFormat(session, range, sharedResolver, includeMarks, paragraphs);
  if (!base || base.collapsed || !includeMarks) return base;
  const descriptors = session.getStyles().word.chunks, index = (point: WordV3Point): number => descriptors.findIndex(chunk => chunk.chunkId === point.chunkId);
  const order = (point: WordV3Point): number => { const view = session.getChunk(point.chunkId); return view ? collectParagraphs(view, point.nodeId).findIndex(node => node.nodeId === point.nodeId) : -1; };
  let from = range.anchor, to = range.focus;
  if (index(from) > index(to) || index(from) === index(to) && (order(from) > order(to) || from.nodeId === to.nodeId && from.offset > to.offset)) [from, to] = [to, from];
  const mixedParagraphProperties: Partial<Record<string,boolean>> = {}, mixed: Partial<Record<WordV3MixedFormatKey, boolean>> = {}, first = index(from), last = index(to);
  if (first < 0 || last < 0) return base;
  const body = descriptors[first]!.sectionIndex !== undefined && descriptors[last]!.sectionIndex !== undefined;
  for (let i = first; i <= last; i++) {
    const descriptor = descriptors[i]!; if (body && descriptor.sectionIndex === undefined) continue;
    const view = session.getChunk(descriptor.chunkId); if (!view) { for (const key of mixedKeys) mixed[key] = true; for (const key of [...Object.keys(base.paragraphProperties), "background-color", "margin-left", "margin-right", "margin-top", "margin-bottom", "text-indent", "line-height", "--word-line-rule", "text-align", "break-before", "break-after", "break-inside", "widows", "orphans", "--word-paragraph-snap-to-grid", "--word-contextual-spacing", "--word-kinsoku", "--word-word-wrap", "--word-overflow-punctuation", "--word-top-line-punctuation", "--word-auto-space-de", "--word-auto-space-dn"]) mixedParagraphProperties[key] = true; break; }
    const nodes = collectParagraphs(view, i === first ? from.nodeId : undefined), a = i === first ? nodes.findIndex(node => node.nodeId === from.nodeId) : 0, b = i === last ? nodes.findIndex(node => node.nodeId === to.nodeId) : nodes.length - 1;
    if (a < 0 || b < 0) continue;
    for (let at = a; at <= b; at++) {
      const node = nodes[at]!, start = i === first && node.nodeId === from.nodeId ? from.offset : 0, end = i === last && node.nodeId === to.nodeId ? to.offset : node.text!.length;
      if (end <= start && node.text!.length !== 0) continue;
      const format = readParagraphFormat(paragraphs, session, range, node, view.chunkId, sharedResolver);
      const props = format.format.paragraphProperties;
      for (const key in base.paragraphProperties) if (base.paragraphProperties[key] !== props[key]) mixedParagraphProperties[key] = true;
      for (const key in props) if (base.paragraphProperties[key] !== props[key]) mixedParagraphProperties[key] = true;
      for (const key of ["outlineLevel", "align", "styleId", "numberingId"] as const) if (format.format[key] !== base[key]) mixed[key] = true;
      if (!mixedKeys.every(key => mixed[key])) {
        const compare = (value: WordV3SelectionFormat): void => { for (const key of mixedKeys) if (value[key] !== base[key]) mixed[key] = true; };
        const runs = node.runs?.filter(run => run.from < end && run.to > start) ?? [];
        if (!runs.length) compare(format.format); else for (const run of runs) {
          const text = node.text ?? "", lo = Math.max(start, run.from), hi = Math.min(end, run.to);
          const firstRole = scriptAt(text, lo);
          const current = runFormat(format, run, firstRole);
          compare(current);
          if (mixed.fontFamily || (current.ascii === current.hAnsi && current.ascii === current.eastAsia && current.ascii === current.cs)) continue;
          // Check script changes inside this run without allocating a format per glyph.
          let role = firstRole;
          for (let j = lo; j < hi;) {
            const ch = String.fromCodePoint(text.codePointAt(j)!);
            j += ch.length;
            if (ch === "\ufffc") continue;
            role = wordScriptRole(ch, role);
            if (role !== firstRole && current[role] && current[role] !== base.fontFamily) {
              mixed.fontFamily = true;
              break;
            }
          }
        }
      }
    }
  }
  return { ...base, mixed, mixedParagraphProperties, bold: base.bold && !mixed.bold, italic: base.italic && !mixed.italic, underline: base.underline && !mixed.underline, strike: base.strike && !mixed.strike };
}

interface ReviewIds { readonly revisions: Set<string>; readonly annotations: Set<string> }
function liveReviewIds(view: WordChunkView): ReviewIds {
  const revisions = new Set<string>(), annotations = new Set<string>();
  for (const record of view.records) if (record.field === "revisions") {
    const value = record.value as Record<string, KernelValue>;
    revisions.add(String(value.revisionId ?? value.nodeId));
  }
  for (const annotation of view.annotations) annotations.add(annotation.annotationId);
  return { revisions, annotations };
}
/** Derived summaries are retained per editor and invalidated by projection identity. */
export class WordV3StateReader {
  private views: readonly WordChunkView[] = [];
  private resolver: SourceStyleResolver | undefined;
  private resolverTheme: string | undefined;
  private styles: ReturnType<WordKernelSession["getStyles"]> | undefined;
  private loadedIds = new Set<string>();
  private lastRawOutline: ReturnType<WordKernelSession["readOutline"]> | undefined;
  private cold: ReviewIds = { revisions: new Set(), annotations: new Set() };
  private readonly live = new WeakMap<WordChunkView, ReviewIds>();
  private counts = { revisions: 0, annotations: 0 };
  private outline: readonly WordV3OutlineItem[] = [];
  private numbering: readonly WordV3NumberingOption[] = [];
  private lastRange: WordV3Range | undefined;
  private selection: WordV3SelectionFormat | null = null;
  private inTable: WordV3TableCellContext | null = null;
  read(session: WordKernelSession, canvas: VirtualizedWordCanvas, mode: WordV3EditorMode, range: WordV3Range | undefined): WordV3EditorState {
    const styles = session.getStyles(), views = session.loadedChunkIds.map(id => session.getChunk(id)!);
    if (!this.resolver || this.resolverTheme !== styles.themeCss) { this.resolver = formattingResolver(session); this.resolverTheme = styles.themeCss; }
    const projectionChanged = styles !== this.styles || views.length !== this.views.length || views.some((view, index) => view !== this.views[index]);
    const loadedIdsChanged = projectionChanged && (views.length !== this.loadedIds.size || views.some(view => !this.loadedIds.has(view.chunkId)));
    if (loadedIdsChanged) this.loadedIds = new Set(views.map(view => view.chunkId));
    const rawOutline = session.readOutline();
    if (rawOutline !== this.lastRawOutline || loadedIdsChanged) {
      this.lastRawOutline = rawOutline;
      this.outline = rawOutline.map(value => ({ chunkId: value.chunkId, nodeId: value.nodeId!, level: value.level ?? 1, title: value.title, loaded: this.loadedIds.has(value.chunkId) }));
    }
    if (projectionChanged) {
      const previous = this.styles?.word, { revisionChunks, annotationChunks, annotationFragments } = styles.word;
      if (loadedIdsChanged || previous?.revisionChunks !== revisionChunks || previous.annotationChunks !== annotationChunks || previous.annotationFragments !== annotationFragments) {
        const revisions = new Set<string>(), annotations = new Set<string>();
        const cold = (chunkId: string): boolean => !this.loadedIds.has(chunkId);
        for (const [id, chunks] of Object.entries(revisionChunks)) if (chunks.some(cold)) revisions.add(id);
        for (const [id, chunk] of Object.entries(annotationChunks)) if (cold(chunk)) annotations.add(id);
        for (const [id, chunks] of Object.entries(annotationFragments ?? {})) if (chunks.some(cold)) annotations.add(id);
        this.cold = { revisions, annotations };
      }
      this.styles = styles; this.views = views;
      // A single review can span multiple cold and live chunks simultaneously.
      const revisions = new Set(this.cold.revisions), annotations = new Set(this.cold.annotations);
      for (const view of views) {
        let ids = this.live.get(view);
        if (!ids) this.live.set(view, ids = liveReviewIds(view));
        for (const id of ids.revisions) revisions.add(id);
        for (const id of ids.annotations) annotations.add(id);
      }
      this.counts = { revisions: revisions.size, annotations: annotations.size };
      this.numbering = (styles.word.metadata.word?.numbering ?? []).map(value => ({ numberingId: value.numberingId, kind: value.levels[0]?.format === "bullet" ? "bullet" as const : value.levels[0]?.format === "decimal" ? "decimal" as const : "other" as const, levels: value.levels.length, builtin: value.numberingId === "doffi-bullet" || value.numberingId === "doffi-decimal" }));
      for (const kind of ["bullet", "decimal"] as const) if (!this.numbering.some(value => value.numberingId === "doffi-" + kind)) this.numbering = [...this.numbering, { numberingId: "doffi-" + kind, kind, levels: 9, builtin: true }];
    }
    const samePoint = (a: WordV3Point, b: WordV3Point): boolean => a.chunkId === b.chunkId && a.nodeId === b.nodeId && a.offset === b.offset;
    const sameRange = range === undefined ? this.lastRange === undefined : this.lastRange !== undefined && samePoint(range.anchor, this.lastRange.anchor) && samePoint(range.focus, this.lastRange.focus);
    if (projectionChanged || !sameRange) {
      this.lastRange = range ? { anchor: { ...range.anchor }, focus: { ...range.focus } } : undefined;
      this.selection = wordV3SelectionFormat(session, range, this.resolver);
      this.inTable = wordV3TableContext(session, range?.focus);
    }
    const logicalHeight = canvas.layout.totalHeightPx(), physicalHeight = Number.parseFloat(canvas.stage.style.height) || logicalHeight;
    const scrollY = physicalHeight > 0 ? canvas.element.scrollTop * (logicalHeight / physicalHeight) : canvas.element.scrollTop;
    return { zoom: canvas.zoom ?? 1, composing: false, mode, canUndo: session.canUndo, canRedo: session.canRedo, selection: this.selection, inTable: this.inTable, availableNumbering: this.numbering, pageIndex: canvas.clampedPageIndex ?? canvas.layout.pageAtScrollY(scrollY), pageCount: canvas.layout.pageCount(), outline: this.outline, counts: this.counts };
  }
}
