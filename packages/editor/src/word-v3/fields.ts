import { DocumentError } from "@doffi/core";
import type { WordChunkView, WordKernelSession, WordNodeView, WordSourceElement, WordSourceNode } from "@doffi/core";
import { OffscreenMeasurePool, WordLayoutIndex, wordV3NodePage, wordV3PageLabel } from "@doffi/render";
import type { VirtualizedWordCanvas } from "@doffi/render";
export interface WordV3TocEntry { readonly targetNodeId: string; readonly text: string; readonly level: number; readonly pageLabel: string }
interface WordTocSession extends WordKernelSession { refreshTocField(fieldNodeId: string, entries: readonly WordV3TocEntry[]): Promise<void> }
/** Same inert source projection as the session's atomic TOC result. No ItemId
 * allocation, binary encoding, digest or live-source mutation occurs here. */
function tocSource(field: WordSourceElement, entries: readonly WordV3TocEntry[]): WordSourceElement {
  const span = (className: string, style: string, text: string, attrs: Record<string, string> = {}): WordSourceElement => ({ kind: "element", tagName: "span", attributes: { class: className, style, ...attrs }, children: [{ kind: "text", text }] });
  return { ...field, attributes: { ...field.attributes, style: (field.attributes.style ?? "") + ";display:block;width:100%" }, children: entries.map(entry => ({ kind: "element", tagName: "div", attributes: { class: "sdk-field-line", "data-word-toc-target": entry.targetNodeId, style: `display:flex;align-items:baseline;width:100%;min-height:1em;box-sizing:border-box;padding-left:${(entry.level - 1) * 12}pt` }, children: [span("sdk-field-line-label", "min-width:0", entry.text), span("sdk-field-line-leader", "flex:1;min-width:12pt;border-bottom:1pt dotted currentColor;margin:0 4pt;opacity:0.75;font-size:0;line-height:0;overflow:hidden", "\t", { "aria-hidden": "true" }), span("sdk-field-line-page", "white-space:nowrap", entry.pageLabel)] })) };
}
export function projectWordV3TocCandidate(view: WordChunkView, fieldNodeId: string, entries: readonly WordV3TocEntry[]): WordChunkView {
  let changed = false;
  const source = (value: WordSourceNode): WordSourceNode => {
    if (value.kind !== "element") return value;
    if (value.attributes["data-node-id"] === fieldNodeId) { changed = true; return tocSource(value, entries); }
    const children = value.children.map(source); return children.some((child, index) => child !== value.children[index]) ? { ...value, children } : value;
  };
  const nodes = new Map(view.nodes);
  const visit = (node: WordNodeView): WordNodeView => {
    const children = node.children.map(visit), runs = node.runs?.map(run => {
      if (!run.embed) return run;
      const next = source(run.embed.source) as WordSourceElement;
      return next === run.embed.source ? run : { ...run, embed: { ...run.embed, source: next } };
    });
    const opaque = node.properties.opaque as unknown as WordSourceElement | undefined, nextOpaque = opaque ? source(opaque) : undefined;
    const next = children.some((child, index) => child !== node.children[index]) || runs?.some((run, index) => run !== node.runs![index]) || nextOpaque !== opaque
      ? { ...node, children, ...(runs ? { runs } : {}), ...(nextOpaque !== opaque ? { properties: { ...node.properties, opaque: nextOpaque as unknown as import("@doffi/core").KernelValue } } : {}) } : node;
    nodes.set(node.nodeId, next); return next;
  };
  const blocks = view.blocks.map(visit);
  return changed ? { ...view, blocks, nodes } : view;
}
/** Refresh derives the final page cache in an isolated layout candidate, then
 * commits exactly one session transaction and one undo step. */
export class WordV3Fields {
  constructor(readonly session: WordKernelSession, readonly canvas: VirtualizedWordCanvas, private readonly run: <T>(work: () => Promise<T>) => Promise<T>) {}
  async refreshToc(fieldNodeId: string): Promise<readonly WordV3TocEntry[]> {
    if (!(this.session as Partial<WordTocSession>).refreshTocField) throw new DocumentError("UnsupportedFeature", "The session needs its atomic TOC command.");
    await this.canvas.measureAll();
    const headings = this.session.readOutline();
    const entries = (layout: WordLayoutIndex): WordV3TocEntry[] => headings.map(entry => ({ targetNodeId: entry.nodeId, text: entry.title, level: entry.level ?? 1,
      pageLabel: wordV3PageLabel(this.session, layout, wordV3NodePage(layout, entry.chunkId, entry.nodeId)) }));
    let proposed = entries(this.canvas.layout);
    const layout = new WordLayoutIndex(this.session.getStyles().word), patched = new Map<string, WordChunkView>();
    for (const id of layout.chunkIds) { const view = this.session.getChunk(id)!; const candidate = projectWordV3TocCandidate(view, fieldNodeId, proposed); if (candidate !== view) patched.set(id, candidate); layout.updateChunkMetrics(id, this.canvas.layout.getChunk(id)); }
    if (!patched.size) throw new DocumentError("UnsupportedFeature", "The TOC field has no editable source result.");
    const actual = this.session, candidate = new Proxy(actual, { get(target, key) {
      if (key === "getChunk") return (id: string) => patched.get(id) ?? target.getChunk(id);
      if (key === "ensureChunksLoaded") return async (ids: readonly string[]) => (await target.ensureChunksLoaded(ids)).map(view => patched.get(view.chunkId) ?? view);
      const value: unknown = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value;
    } });
    const host = this.canvas.element.ownerDocument.createElement("div"); this.canvas.element.shadowRoot!.append(host);
    const pool = new OffscreenMeasurePool(host, candidate, layout, { ...(this.canvas.options.fonts ? { fonts: this.canvas.options.fonts } : {}), onMeasured: result => { layout.updateChunkMetrics(result.chunkId, result.metrics); } });
    try {
      for (const id of layout.chunkIds) { const measured = this.canvas.measurePool.get(id); if (measured && !patched.has(id)) pool.seedMeasuredChunk(measured); }
      for (let pass = 0; pass < 6; pass++) {
        await pool.measureAll();
        const final = entries(layout);
        if (final.every((entry, index) => entry.pageLabel === proposed[index]!.pageLabel)) {
          await this.run(() => (this.session as WordTocSession).refreshTocField(fieldNodeId, final));
          return final;
        }
        proposed = final;
        for (const id of patched.keys()) patched.set(id, projectWordV3TocCandidate(actual.getChunk(id)!, fieldNodeId, proposed));
        pool.invalidate([...patched.keys()]);
      }
      throw new DocumentError("ResourceLimitExceeded", "TOC page caches did not converge without modifying the document.");
    } finally { pool.dispose(); host.remove(); }
  }
}
