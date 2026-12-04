import { DocumentError, wordChunkHtml } from "@doffi/core";
import type { WordChunkView, WordKernelSession, WordNodeView, WordSourceElement, WordSourceNode, WordStyles } from "@doffi/core";
import { OffscreenMeasurePool, WordLayoutIndex, wordV3NodePage, wordV3PageLabel } from "@doffi/render";
import type { VirtualizedWordCanvas } from "@doffi/render";
import { createWordV3TocResult, planWordV3TocRefresh } from "./toc-plan.js";
import type { WordV3TocEntry, WordV3TocField, WordV3TocPlan } from "./toc-plan.js";
export type { WordV3TocEntry } from "./toc-plan.js";
interface WordTocSession extends WordKernelSession { refreshTocField(fieldNodeId: string, entries: readonly WordV3TocEntry[]): Promise<void> }
export function projectWordV3TocCandidate(view: WordChunkView, fieldNodeId: string, entries: readonly WordV3TocEntry[]): WordChunkView {
  let changed = false;
  const source = (value: WordSourceNode): WordSourceNode => {
    if (value.kind !== "element") return value;
    if (value.attributes["data-node-id"] === fieldNodeId) { changed = true; return createWordV3TocResult(value, entries); }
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
    const styles = this.session.getStyles(), views = this.canvas.layout.chunkIds.map(id => this.session.getChunk(id)!), originals = new Map(views.map(view => [view.chunkId, view]));
    const definitions = new Map<string, WordV3TocField>([...(styles.word.metadata.word?.fields ?? []), ...views.flatMap(view => view.records.filter(record => record.field === "fields").map(record => record.value as unknown as WordV3TocField))].map(field => [field.nodeId, field]));
    const field = definitions.get(fieldNodeId);
    if (!field || !/^\s*TOC(?:\s|$)/i.test(field.instruction)) throw new DocumentError("InvalidOperation", "The target is not a TOC field.");
    const outlineRange = /\\o\s+(?:"(\d+)-(\d+)"|(\d+)-(\d+))/i.exec(field.instruction), firstLevel = Number(outlineRange?.[1] ?? outlineRange?.[3] ?? 1), lastLevel = Number(outlineRange?.[2] ?? outlineRange?.[4] ?? 9);
    const headings = this.session.readOutline().filter(entry => entry.level >= firstLevel && entry.level <= lastLevel);
    const entries = (layout: WordLayoutIndex): WordV3TocEntry[] => headings.map(entry => ({ targetNodeId: entry.nodeId, text: entry.title, level: entry.level,
      pageLabel: wordV3PageLabel(this.session, layout, wordV3NodePage(layout, entry.chunkId, entry.nodeId)) }));
    let proposed = entries(this.canvas.layout), plan = planWordV3TocRefresh(views, field, proposed);
    const layout = new WordLayoutIndex(styles.word), patched = new Map(plan.candidates);
    for (const id of layout.chunkIds) layout.updateChunkMetrics(id, this.canvas.layout.getChunk(id));
    const candidateStyles = (current: WordV3TocPlan): WordStyles => ({ ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word!, fields: [...definitions.values()].filter(value => value.nodeId !== fieldNodeId && !current.removedFieldIds.includes(value.nodeId)).concat(current.field) } } } });
    let projectedStyles = candidateStyles(plan), concurrentChange = false;
    let reservation: ReturnType<VirtualizedWordCanvas["reserveMeasurementSpace"]> | undefined, host: HTMLElement | undefined, pool: OffscreenMeasurePool | undefined, committing = false;
    const offChange = this.session.subscribe(() => { concurrentChange = true; if (!committing) { pool?.dispose(); host?.remove(); reservation?.release(); } });
    const actual = this.session, candidate = new Proxy(actual, { get(target, key) {
      if (key === "getStyles") return () => projectedStyles;
      if (key === "getChunk") return (id: string) => patched.get(id) ?? target.getChunk(id);
      if (key === "ensureChunksLoaded") return async (ids: readonly string[]) => (await target.ensureChunksLoaded(ids)).map(view => patched.get(view.chunkId) ?? view);
      const value: unknown = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value;
    } });
    try {
      reservation = this.canvas.reserveMeasurementSpace(); host = this.canvas.element.ownerDocument.createElement("div"); this.canvas.element.shadowRoot!.append(host);
      const measuredPool = new OffscreenMeasurePool(host, candidate, layout, { reuseUnchangedSuffix: true, captureTocLabels: [fieldNodeId], limits: { maxNodes: reservation.maxNodes }, ...(this.canvas.options.fonts ? { fonts: this.canvas.options.fonts } : {}), onMeasured: result => { layout.updateChunkMetrics(result.chunkId, result.metrics); } }); pool = measuredPool;
      for (const id of layout.chunkIds) { const measured = this.canvas.measurePool.get(id); if (measured && !patched.has(id)) measuredPool.seedMeasuredChunk(measured, this.canvas.measurePool); }
      for (let pass = 0; pass < 6; pass++) {
        await measuredPool.measureAll();
        const final = entries(layout);
        if (final.every((entry, index) => entry.pageLabel === proposed[index]!.pageLabel)) {
          // The candidate has no live measurement DOM after its final unit.
          // Release the reservation before dirty pages can grow at commit.
          reservation.release(); committing = true;
          const expected = new Map([...patched].map(([id, view]) => [id, wordChunkHtml(view)]));
          await this.run(async () => {
            if (concurrentChange) throw new DocumentError("RevisionConflict", "The document changed while the TOC candidate was measured.");
            await (this.session as WordTocSession).refreshTocField(fieldNodeId, final);
            if (this.session.getStyles() !== styles) throw new DocumentError("RevisionConflict", "The document styles changed while the TOC candidate was committed.");
            // Only changed chunks need serialization. An untouched immutable
            // view must retain its exact identity, guarding unrelated edits.
            for (const id of layout.chunkIds) {
              const current = this.session.getChunk(id)!;
              if (patched.has(id) ? wordChunkHtml(current) !== expected.get(id) : current !== originals.get(id)) throw new DocumentError("RevisionConflict", "The committed source differs from its measured TOC candidate.");
            }
            this.canvas.adoptMeasurements(layout.chunkIds.map(id => measuredPool.get(id)!), [...patched.keys()], measuredPool);
          });
          return final;
        }
        proposed = final;
        plan = planWordV3TocRefresh(views, field, proposed); projectedStyles = candidateStyles(plan);
        patched.clear(); for (const [id, view] of plan.candidates) patched.set(id, view);
        if (!measuredPool.tryPatchTocLabels(fieldNodeId, new Map(final.map(entry => [entry.targetNodeId, entry.pageLabel])))) measuredPool.invalidate([...patched.keys()]);
      }
      throw new DocumentError("ResourceLimitExceeded", "TOC page caches did not converge without modifying the document.");
    } catch (error) {
      if (concurrentChange && !committing) throw new DocumentError("RevisionConflict", "The document changed while the TOC candidate was measured.");
      throw error;
    } finally { offChange(); pool?.dispose(); host?.remove(); reservation?.release(); }
  }
}
