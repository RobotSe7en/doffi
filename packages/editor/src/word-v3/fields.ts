import { DocumentError, planWordFieldRefresh, tocOptions } from "@doffi/core";
import type { WordChunkView, WordDirectoryLine, WordKernelSession, WordNodeView, WordSourceElement, WordSourceNode, WordStyles } from "@doffi/core";
import { OffscreenMeasurePool, WordLayoutIndex, wordV3NodePage, wordV3PageLabel, parseXeInstruction, formatIndexField, parseTaInstruction, formatToaField, evaluateBibliographyField, tokenizeWordFieldArgs } from "@doffi/render";
import type { VirtualizedWordCanvas, WordDomData } from "@doffi/render";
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
  /** Explicit full-document command. The candidate owns its layout and never
   * changes source until directory text and page labels have converged. */
  async refreshDirectoryField(fieldNodeId: string): Promise<readonly WordDirectoryLine[]> {
    await this.canvas.measureAll();
    const styles = this.session.getStyles(), views = this.canvas.layout.chunkIds.map(id => this.session.getChunk(id)!);
    const records = this.session.loadedChunkIds.flatMap(id => this.session.getChunk(id)!.records), removed = new Set(records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[]));
    const definitions = new Map<string, WordV3TocField>([...(styles.word.metadata.word?.fields ?? []), ...records.filter(record => record.field === "fields").map(record => record.value as unknown as WordV3TocField)].filter(field => !removed.has(field.nodeId)).map(field => [field.nodeId, field]));
    const field = definitions.get(fieldNodeId), tokens = tokenizeWordFieldArgs(field?.instruction ?? ""), kind = tokens[0]?.toUpperCase(), captionAt = tokens.findIndex(token => token.toLowerCase() === "\\c"), caption = kind === "TOC" && captionAt >= 0 ? tokens[captionAt + 1] : undefined;
    if (!field || !caption && !["INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "")) throw new DocumentError("InvalidOperation", "The target is not a figure, index, authorities or bibliography directory field.");
    const display=tocOptions(field.instruction);
    const locations = new Map<string, { chunkId: string; blockId: string; node: WordNodeView; order: number }>();
    let order = 0;
    for (const view of views) for (const block of view.blocks) {
      const walk = (node: WordNodeView): void => {
        const location = { chunkId: view.chunkId, blockId: block.nodeId, node, order: order++ };
        locations.set(node.nodeId, location);
        const source = (value: WordSourceNode): void => { if (value.kind !== "element") return; if (value.attributes["data-node-id"]) locations.set(value.attributes["data-node-id"], location); value.children.forEach(source); };
        for (const run of node.runs ?? []) { for (const path of run.path) source(path); if (run.embed) source(run.embed.source); }
        node.children.forEach(walk);
      };
      walk(block);
    }
    const sourceText = (source: WordSourceNode): string => source.kind === "text" ? source.text : source.kind === "element" ? source.children.map(sourceText).join("") : "";
    const nodeText = (node: WordNodeView): string => node.runs ? node.runs.map(run => run.embed ? sourceText(run.embed.source) : run.text).join("") : node.text ?? node.children.map(nodeText).join("");
    const paintedText = (pool: OffscreenMeasurePool, chunkId: string, nodeId: string): string | undefined => {
      const text = (data: WordDomData): string => data.attrs["aria-hidden"] === "true" ? "" : data.children.map(child => typeof child === "string" ? child : text(child)).join("");
      const find = (data: WordDomData): string | undefined => { if (data.attrs["data-node-id"] === nodeId) return text(data); for (const child of data.children) if (typeof child !== "string") { const found = find(child); if (found !== undefined) return found; } return undefined; };
      for (const fragment of pool.get(chunkId)?.fragments ?? []) { const found = find(fragment.data); if (found !== undefined) return found; }
      return undefined;
    };
    const entries = (layout: WordLayoutIndex, pool: OffscreenMeasurePool): WordDirectoryLine[] => {
      const fields = [...definitions.values()].sort((a, b) => (locations.get(a.nodeId)?.order ?? Infinity) - (locations.get(b.nodeId)?.order ?? Infinity));
      const page = (id: string): { pageNumber: number; pageLabel: string } => { const target = locations.get(id), index = target ? wordV3NodePage(layout, target.chunkId, target.node.nodeId, target.blockId) : 0; return { pageNumber: index + 1, pageLabel: wordV3PageLabel(this.session, layout, index) }; };
      if (caption) {
        const seen = new Set<string>(), lines: WordDirectoryLine[] = [];
        for (const value of fields) {
          const args = tokenizeWordFieldArgs(value.instruction), target = locations.get(value.nodeId);
          if (args[0]?.toUpperCase() !== "SEQ" || args[1]?.toLowerCase() !== caption.toLowerCase() || !target?.node.runs || seen.has(target.node.nodeId)) continue;
          seen.add(target.node.nodeId);
          lines.push({ targetNodeId: target.node.nodeId, text: (paintedText(pool, target.chunkId, target.node.nodeId) ?? nodeText(target.node)).replace(/\ufffc/g, "").trim(), level: 1, leader:display.leader, ...(display.showPageNumbers?{pageLabel:page(value.nodeId).pageLabel}:{}) });
        }
        return lines;
      }
      const lines = kind === "INDEX" ? formatIndexField(fields.flatMap(value => { const entry = /^\s*XE\b/i.test(value.instruction) ? parseXeInstruction(value.instruction) : undefined; return entry ? [{ ...entry, ...page(value.nodeId) }] : []; }), field.instruction)
        : kind === "TOA" ? formatToaField(fields.flatMap(value => { const entry = /^\s*TA\b/i.test(value.instruction) ? parseTaInstruction(value.instruction) : undefined; return entry ? [{ ...entry, ...page(value.nodeId) }] : []; }), field.instruction)
        : evaluateBibliographyField(styles.word.metadata.word, fields.flatMap(value => { const args = tokenizeWordFieldArgs(value.instruction); return args[0]?.toUpperCase() === "CITATION" && args[1] ? [args[1]] : []; }));
      if (!lines) return [];
      return lines.split("\n").map(line => { const at = line.lastIndexOf("\t"); return at < 0 ? { text: line } : { text: line.slice(0, at), pageLabel: line.slice(at + 1) }; });
    };
    let proposed = entries(this.canvas.layout, this.canvas.measurePool), plan = planWordFieldRefresh(views, field, proposed);
    if (plan.removedFieldIds.length) {
      for (const id of plan.removedFieldIds) definitions.delete(id);
      proposed = entries(this.canvas.layout, this.canvas.measurePool); plan = planWordFieldRefresh(views, field, proposed);
    }
    return this.runIsolatedRefresh({ styles, views, proposed, plan,
      entries, createPlan: lines => planWordFieldRefresh(views, field, lines),
      candidateStyles: current => ({ ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word!, fields: [...definitions.values()].filter(value => value.nodeId !== fieldNodeId && !current.removedFieldIds.includes(value.nodeId)).concat(current.field) } } } }),
      converged: (final, previous) => final.length === previous.length && final.every((line,i)=>line.text===previous[i]!.text&&line.pageLabel===previous[i]!.pageLabel),
      commit: lines => this.session.refreshDirectoryField(fieldNodeId, lines), name: "Directory",
    });
  }
  async refreshToc(fieldNodeId: string): Promise<readonly WordV3TocEntry[]> {
    if (!(this.session as Partial<WordTocSession>).refreshTocField) throw new DocumentError("UnsupportedFeature", "The session needs its atomic TOC command.");
    await this.canvas.measureAll();
    const styles = this.session.getStyles(), views = this.canvas.layout.chunkIds.map(id => this.session.getChunk(id)!);
    const removed = new Set(views.flatMap(view => view.records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[])));
    const definitions = new Map<string, WordV3TocField>([...(styles.word.metadata.word?.fields ?? []), ...views.flatMap(view => view.records.filter(record => record.field === "fields").map(record => record.value as unknown as WordV3TocField))].filter(field => !removed.has(field.nodeId)).map(field => [field.nodeId, field]));
    const field = definitions.get(fieldNodeId);
    if (!field || !/^\s*TOC(?:\s|$)/i.test(field.instruction)) throw new DocumentError("InvalidOperation", "The target is not a TOC field.");
    const outlineRange = /\\o\s+(?:"(\d+)-(\d+)"|(\d+)-(\d+))/i.exec(field.instruction), firstLevel = Number(outlineRange?.[1] ?? outlineRange?.[3] ?? 1), lastLevel = Number(outlineRange?.[2] ?? outlineRange?.[4] ?? 9);
    const display=tocOptions(field.instruction);
    const headings = this.session.readOutline().filter(entry => entry.level >= firstLevel && entry.level <= lastLevel);
    const entries = (layout: WordLayoutIndex): WordV3TocEntry[] => headings.map(entry => ({ targetNodeId: entry.nodeId, text: entry.title, level: entry.level,
      leader:display.leader, pageLabel: display.showPageNumbers ? wordV3PageLabel(this.session, layout, wordV3NodePage(layout, entry.chunkId, entry.nodeId)) : "" }));
    let proposed = entries(this.canvas.layout), plan = planWordV3TocRefresh(views, field, proposed);
    return this.runIsolatedRefresh({ styles, views, proposed, plan,
      entries: layout => entries(layout), createPlan: lines => planWordV3TocRefresh(views, field, lines),
      candidateStyles: current => ({ ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word!, fields: [...definitions.values()].filter(value => value.nodeId !== fieldNodeId && !current.removedFieldIds.includes(value.nodeId)).concat(current.field) } } } }),
      converged: (final, previous) => final.length === previous.length && final.every((entry, index) => entry.pageLabel === previous[index]!.pageLabel),
      commit: lines => (this.session as WordTocSession).refreshTocField(fieldNodeId, lines), name: "TOC", fieldNodeId,
      patchLabels: (pool, lines) => pool.tryPatchTocLabels(fieldNodeId, new Map(lines.map(entry => [entry.targetNodeId, entry.pageLabel]))),
    });
  }
  private async runIsolatedRefresh<T>(options: {
    readonly styles: WordStyles; readonly views: readonly WordChunkView[]; readonly proposed: readonly T[]; readonly plan: WordV3TocPlan;
    readonly entries: (layout: WordLayoutIndex, pool: OffscreenMeasurePool) => readonly T[];
    readonly createPlan: (lines: readonly T[]) => WordV3TocPlan;
    readonly candidateStyles: (plan: WordV3TocPlan) => WordStyles;
    readonly converged: (final: readonly T[], previous: readonly T[]) => boolean;
    readonly commit: (lines: readonly T[]) => Promise<void>;
    readonly name: "Directory" | "TOC"; readonly fieldNodeId?: string;
    readonly patchLabels?: (pool: OffscreenMeasurePool, lines: readonly T[]) => boolean;
  }): Promise<readonly T[]> {
    const { styles, views } = options, originals = new Map(views.map(view => [view.chunkId, view])), layout = new WordLayoutIndex(styles.word), patched = new Map(options.plan.candidates);
    for (const id of layout.chunkIds) layout.updateChunkMetrics(id, this.canvas.layout.getChunk(id));
    let proposed = options.proposed, projectedStyles = options.candidateStyles(options.plan), concurrentChange = false, committing = false;
    let reservation: ReturnType<VirtualizedWordCanvas["reserveMeasurementSpace"]> | undefined, host: HTMLElement | undefined, pool: OffscreenMeasurePool | undefined;
    const conflict = (): DocumentError => new DocumentError("RevisionConflict", `The document changed while the ${options.name === "TOC" ? "TOC" : "directory"} candidate was measured.`);
    let committed=0;
    const offChange = this.session.subscribe(changed => { if (committing) {
      // The candidate and command both consume the same immutable source plan.
      // Only one matching notification may hand its measured pages to the canvas.
      committed++; if(changed.some(id=>!patched.has(id)))concurrentChange=true;
      return;
    }
    concurrentChange = true; if (!committing) { pool?.dispose(); host?.remove(); reservation?.release(); } });
    const candidate = new Proxy(this.session, { get(target, key) {
      if (key === "getStyles") return () => projectedStyles;
      if (key === "getChunk") return (id: string) => patched.get(id) ?? target.getChunk(id);
      if (key === "ensureChunksLoaded") return async (ids: readonly string[]) => (await target.ensureChunksLoaded(ids)).map(view => patched.get(view.chunkId) ?? view);
      const value: unknown = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value;
    } });
    try {
      reservation = this.canvas.reserveMeasurementSpace(); host = this.canvas.element.ownerDocument.createElement("div"); this.canvas.element.shadowRoot!.append(host);
      const measuredPool = new OffscreenMeasurePool(host, candidate, layout, {
        reuseUnchangedSuffix: true, interactiveSweep: true, reuseReflowUnits: true,
        ...(options.fieldNodeId ? { captureTocLabels: [options.fieldNodeId] } : {}),
        limits: { maxNodes: reservation.maxNodes },
        ...(this.canvas.options.fonts ? { fonts: this.canvas.options.fonts } : {}),
        onMeasured: result => layout.updateChunkMetrics(result.chunkId, result.metrics),
      });
      pool = measuredPool;
      for (const id of layout.chunkIds) { const measured = this.canvas.measurePool.get(id); if (measured && !patched.has(id)) measuredPool.seedMeasuredChunk(measured, this.canvas.measurePool); }
      for (let pass = 0; pass < 6; pass++) {
        await measuredPool.measureAll();
        const final = options.entries(layout, measuredPool);
        if (options.converged(final, proposed)) {
          // Release the candidate reservation before committed pages can grow.
          reservation.release(); committing = true;
          await this.run(async () => {
            if (concurrentChange) throw conflict();
            await options.commit(final);
            if (!concurrentChange && committed===1 && this.session.getStyles() === styles && layout.chunkIds.every(id => { const view = this.session.getChunk(id); return !!view && (patched.has(id) ? view!==originals.get(id) : view === originals.get(id)); }))
              this.canvas.adoptMeasurements(layout.chunkIds.map(id => measuredPool.get(id)!), [...patched.keys()], measuredPool);
          });
          return final;
        }
        proposed = final;
        const plan = options.createPlan(final), changed = new Set([...patched.keys(), ...plan.candidates.keys()]);
        projectedStyles = options.candidateStyles(plan);
        patched.clear(); for (const [id, view] of plan.candidates) patched.set(id, view);
        if (!options.patchLabels?.(measuredPool, final)) measuredPool.invalidate([...changed]);
      }
      throw new DocumentError("ResourceLimitExceeded", `${options.name} page caches did not converge without modifying the document.`);
    } catch (error) { if (concurrentChange && !committing) throw conflict(); throw error; }
    finally { offChange(); pool?.dispose(); host?.remove(); reservation?.release(); }
  }
}
