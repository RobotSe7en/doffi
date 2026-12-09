import { DEFAULT_DOCUMENT_READ_LIMITS, SourceStyleResolver } from "@doffi/core";
import type { KernelValue, SourceStyleNode, WordChunkView, WordKernelSession, WordNodeView, WordSourceElement } from "@doffi/core";
import type { VirtualizedWordCanvas } from "@doffi/render";
import type { WordV3EditorMode } from "./editor.js";
import type { WordV3Point, WordV3Range } from "./selection.js";

export interface WordV3TableCellContext {
  readonly chunkId: string; readonly tableId: string; readonly cellNodeId: string;
  readonly row: number; readonly col: number; readonly rowSpan: number; readonly colSpan: number;
}
export type WordV3MixedFormatKey = "bold" | "italic" | "underline" | "strike" | "fontFamily" | "fontSize" | "color" | "background" | "hyperlink" | "align" | "styleId" | "numberingId";
export interface WordV3SelectionFormat {
  readonly mixed: Readonly<Partial<Record<WordV3MixedFormatKey, boolean>>>;
  readonly range: WordV3Range; readonly collapsed: boolean;
  readonly paragraphId: string; readonly chunkId: string;
  readonly align: "left" | "right" | "center" | "justify";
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
function paragraphCss(session: WordKernelSession, chunkId: string, node: WordNodeView, resolver: SourceStyleResolver): Readonly<Record<string, string>> {
  const view = session.getChunk(chunkId)!, styles = session.getStyles(), root = styles.word.chunks.find(value => value.chunkId === chunkId)!.rootNodeId;
  const ancestry = session.loadedChunk(chunkId).projection.properties[root]?.styleAncestry as unknown as readonly WordSourceElement[] | undefined;
  let parent: SourceStyleNode | undefined;
  for (const source of ancestry ?? []) parent = { tag: source.tagName, attrs: source.attributes, parent };
  for (const source of wordV3NodePath(view, node.nodeId)) parent = { tag: source.tagName, attrs: source.attributes, parent };
  const style = styles.word.metadata.word?.styles.find(value => value.styleId === node.attributes["data-word-style"]);
  return resolver.get({ tag: "span", attrs: { class: [style?.runCssClass, style?.components?.r].filter(Boolean).join(" ") }, parent });
}
function wordV3PointFormat(session: WordKernelSession, range: WordV3Range | undefined, resolver?: SourceStyleResolver, includeMarks = true): WordV3SelectionFormat | null {
  if (!range) return null;
  const point = range.focus, node = session.getChunk(point.chunkId)?.nodes.get(point.nodeId); if (!node) return null;
  let paragraph = node, chunkId = point.chunkId;
  const visited = new Set<string>();
  while (paragraph.properties.continuationOf) {
    const ref = paragraph.properties.continuationOf as unknown as { chunkId: string; nodeId: string }, key = JSON.stringify(ref);
    if (visited.has(key)) break; visited.add(key);
    const previous = session.getChunk(ref.chunkId)?.nodes.get(ref.nodeId); if (!previous) break;
    paragraph = previous; chunkId = ref.chunkId;
  }
  const collapsed = range.anchor.chunkId === point.chunkId && range.anchor.nodeId === point.nodeId && range.anchor.offset === point.offset;
  const chunks = session.getStyles().word.chunks, anchorChunk = chunks.findIndex(value => value.chunkId === range.anchor.chunkId), focusChunk = chunks.findIndex(value => value.chunkId === point.chunkId);
  const ids = anchorChunk === focusChunk ? [...session.getChunk(point.chunkId)!.nodes.keys()] : [];
  const forward = anchorChunk < focusChunk || anchorChunk === focusChunk && (range.anchor.nodeId === point.nodeId ? range.anchor.offset < point.offset : ids.indexOf(range.anchor.nodeId) < ids.indexOf(point.nodeId));
  const offset = !collapsed && forward && point.offset > 0 ? point.offset - 1 : point.offset;
  const run = node.runs?.find(value => value.from <= offset && value.to > offset) ?? node.runs?.[node.runs.length - 1];
  const css = paragraphCss(session, chunkId, paragraph, resolver ?? formattingResolver(session));
  const marks: Readonly<Record<string, KernelValue>> = {
    bold: /bold|^[6-9]00$/.test(css["font-weight"] ?? ""), italic: css["font-style"] === "italic", underline: (css["text-decoration-line"] ?? "").includes("underline"), strike: (css["text-decoration-line"] ?? "").includes("line-through"),
    color: css.color ?? null, background: css["background-color"] ?? null, fontSize: css["font-size"] ?? null,
    ...Object.fromEntries(["ascii", "hAnsi", "eastAsia", "cs"].map(role => [role, css["--word-font-" + role] ?? css["font-family"] ?? null])), ...(includeMarks ? run?.sourceMarks : {}), ...(includeMarks ? run?.marks : {}),
  };
  const string = (key: string): string | null => typeof marks[key] === "string" ? marks[key] as string : null;
  const align = css["text-align"], list = wordV3ListState(session, paragraph);
  return { range, collapsed, mixed: {},
    paragraphId: paragraph.nodeId, chunkId, align: align === "center" || align === "right" || align === "justify" ? align : "left", styleId: paragraph.attributes["data-word-style"] ?? session.getStyles().word.metadata.word?.styles.find(style => style.kind === "paragraph" && style.default)?.styleId ?? "Normal", numberingId: list.numberingId, listLevel: list.level,
    bold: marks.bold === true, italic: marks.italic === true, underline: marks.underline === true, strike: marks.strike === true,
    color: string("color"), background: string("background"), fontFamily: string("eastAsia") ?? string("ascii") ?? string("hAnsi"), fontSize: typeof marks.fontSize === "string" || typeof marks.fontSize === "number" ? marks.fontSize : null, hyperlink: string("hyperlink") };
}

const mixedKeys: readonly WordV3MixedFormatKey[] = ["bold", "italic", "underline", "strike", "fontFamily", "fontSize", "color", "background", "hyperlink", "align", "styleId", "numberingId"];
/** Read only loaded projections. A cold interval is conservatively mixed. */
export function wordV3SelectionFormat(session: WordKernelSession, range: WordV3Range | undefined, resolver?: SourceStyleResolver, includeMarks = true): WordV3SelectionFormat | null {
  if (!range) return null;
  const sharedResolver = resolver ?? formattingResolver(session), base = wordV3PointFormat(session, range, sharedResolver, includeMarks);
  if (!base || base.collapsed || !includeMarks) return base;
  const descriptors = session.getStyles().word.chunks, index = (point: WordV3Point): number => descriptors.findIndex(chunk => chunk.chunkId === point.chunkId);
  const order = (point: WordV3Point): number => Array.from(session.getChunk(point.chunkId)?.nodes.keys() ?? []).indexOf(point.nodeId);
  let from = range.anchor, to = range.focus;
  if (index(from) > index(to) || index(from) === index(to) && (order(from) > order(to) || from.nodeId === to.nodeId && from.offset > to.offset)) [from, to] = [to, from];
  const mixed: Partial<Record<WordV3MixedFormatKey, boolean>> = {};
  const first = index(from), last = index(to);
  for (let i = first; i <= last; i++) {
    const descriptor = descriptors[i]; if (!descriptor) continue;
    if (!session.getChunk(descriptor.chunkId)) { for (const key of mixedKeys) mixed[key] = true; break; }
  }
  if (!Object.keys(mixed).length) {
    outer: for (let i = first; i <= last; i++) {
      const view = session.getChunk(descriptors[i]!.chunkId)!;
      const nodes: WordNodeView[] = [];
      const collect = (node: WordNodeView): void => { if (node.text !== undefined) nodes.push(node); else node.children.forEach(collect); }; view.blocks.forEach(collect);
      for (const [at, node] of nodes.entries()) {
        const a = i === first ? nodes.findIndex(value => value.nodeId === from.nodeId) : 0, b = i === last ? nodes.findIndex(value => value.nodeId === to.nodeId) : nodes.length - 1;
        if (at < a || at > b) continue;
        const start = i === first && node.nodeId === from.nodeId ? from.offset : 0, end = i === last && node.nodeId === to.nodeId ? to.offset : node.text!.length;
        if (end <= start) continue;
        const points = new Set([start, ...(node.runs ?? []).filter(run => run.from < end && run.to > start).map(run => Math.max(start, run.from))]);
        for (const offset of points) {
          const point = { chunkId: view.chunkId, nodeId: node.nodeId, offset }, format = wordV3PointFormat(session, { anchor: point, focus: point }, sharedResolver);
          if (format) for (const key of mixedKeys) if (format[key] !== base[key]) mixed[key] = true;
          if (mixedKeys.every(key => mixed[key])) break outer;
        }
      }
    }
  }
  return { ...base, mixed, bold: base.bold && !mixed.bold, italic: base.italic && !mixed.italic, underline: base.underline && !mixed.underline, strike: base.strike && !mixed.strike };
}

/** Derived summaries are retained per editor and invalidated by projection identity. */
export class WordV3StateReader {
  private views: readonly WordChunkView[] = [];
  private resolver: SourceStyleResolver | undefined;
  private resolverTheme: string | undefined;
  private styles: ReturnType<WordKernelSession["getStyles"]> | undefined;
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
    if (projectionChanged) {
      this.styles = styles; this.views = views;
      const loaded = new Set(views.map(view => view.chunkId)), revisions = new Set(Object.entries(styles.word.revisionChunks).filter(([, chunks]) => chunks.some(id => !loaded.has(id))).map(([id]) => id));
      const annotations = new Set(Object.entries(styles.word.annotationChunks).filter(([, id]) => !loaded.has(id)).map(([id]) => id));
      for (const [id, chunks] of Object.entries(styles.word.annotationFragments ?? {})) if (chunks.some(chunk => !loaded.has(chunk))) annotations.add(id);
      for (const view of views) {
        for (const record of view.records) if (record.field === "revisions") { const value = record.value as Record<string, KernelValue>; revisions.add(String(value.revisionId ?? value.nodeId)); }
        for (const annotation of view.annotations) annotations.add(annotation.annotationId);
      }
      this.counts = { revisions: revisions.size, annotations: annotations.size };
      this.outline = session.readOutline().map(value => ({ chunkId: value.chunkId, nodeId: value.nodeId!, level: value.level ?? 1, title: value.title, loaded: loaded.has(value.chunkId) }));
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
    return { zoom: canvas.zoom ?? 1, composing: false, mode, canUndo: session.canUndo, canRedo: session.canRedo, selection: this.selection, inTable: this.inTable, availableNumbering: this.numbering, pageIndex: canvas.layout.pageAtScrollY(scrollY), pageCount: canvas.layout.pageCount(), outline: this.outline, counts: this.counts };
  }
}
