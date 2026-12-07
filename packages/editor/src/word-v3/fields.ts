import { DocumentError, planWordFieldRefresh, wordChunkHtml } from "@doffi/core";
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
    await this.session.ensureChunksLoaded(this.session.getStyles().word.chunks.map(chunk => chunk.chunkId));
    const styles = this.session.getStyles(), views = this.canvas.layout.chunkIds.map(id => this.session.getChunk(id)!), originals = new Map(views.map(view => [view.chunkId, view]));
    const records = this.session.loadedChunkIds.flatMap(id => this.session.getChunk(id)!.records), removed = new Set(records.filter(record => record.field === "fieldRemovals").flatMap(record => record.value as readonly string[]));
    const definitions = new Map<string, WordV3TocField>([...(styles.word.metadata.word?.fields ?? []), ...records.filter(record => record.field === "fields").map(record => record.value as unknown as WordV3TocField)].filter(field => !removed.has(field.nodeId)).map(field => [field.nodeId, field]));
    const field = definitions.get(fieldNodeId), tokens = tokenizeWordFieldArgs(field?.instruction ?? ""), kind = tokens[0]?.toUpperCase(), captionAt = tokens.findIndex(token => token.toLowerCase() === "\\c"), caption = kind === "TOC" && captionAt >= 0 ? tokens[captionAt + 1] : undefined;
    if (!field || !caption && !["INDEX", "TOA", "BIBLIOGRAPHY"].includes(kind ?? "")) throw new DocumentError("InvalidOperation", "The target is not a figure, index, authorities or bibliography directory field.");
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
          lines.push({ targetNodeId: target.node.nodeId, text: (paintedText(pool, target.chunkId, target.node.nodeId) ?? nodeText(target.node)).replace(/\ufffc/g, "").trim(), level: 1, pageLabel: page(value.nodeId).pageLabel });
        }
        return lines;
      }
      const lines = kind === "INDEX" ? formatIndexField(fields.flatMap(value => { const entry = /^\s*XE\b/i.test(value.instruction) ? parseXeInstruction(value.instruction) : undefined; return entry ? [{ ...entry, ...page(value.nodeId) }] : []; }), field.instruction)
        : kind === "TOA" ? formatToaField(fields.flatMap(value => { const entry = /^\s*TA\b/i.test(value.instruction) ? parseTaInstruction(value.instruction) : undefined; return entry ? [{ ...entry, ...page(value.nodeId) }] : []; }), field.instruction)
        : evaluateBibliographyField(styles.word.metadata.word, fields.flatMap(value => { const args = tokenizeWordFieldArgs(value.instruction); return args[0]?.toUpperCase() === "CITATION" && args[1] ? [args[1]] : []; }));
      return lines.split("\n").map(line => { const at = line.lastIndexOf("\t"); return at < 0 ? { text: line } : { text: line.slice(0, at), pageLabel: line.slice(at + 1) }; });
    };
    let proposed = entries(this.canvas.layout, this.canvas.measurePool), plan = planWordFieldRefresh(views, field, proposed);
    if (plan.removedFieldIds.length) {
      for (const id of plan.removedFieldIds) definitions.delete(id);
      proposed = entries(this.canvas.layout, this.canvas.measurePool); plan = planWordFieldRefresh(views, field, proposed);
    }
    const layout = new WordLayoutIndex(styles.word), patched = new Map(plan.candidates);
    for (const id of layout.chunkIds) layout.updateChunkMetrics(id, this.canvas.layout.getChunk(id));
    const candidateStyles = (): WordStyles => ({ ...styles, word: { ...styles.word, metadata: { ...styles.word.metadata, word: { ...styles.word.metadata.word!, fields: [...definitions.values()].filter(value => value.nodeId !== fieldNodeId && !plan.removedFieldIds.includes(value.nodeId)).concat(plan.field) } } } });
    let projectedStyles = candidateStyles(), concurrentChange = false, committing = false;
    let reservation: ReturnType<VirtualizedWordCanvas["reserveMeasurementSpace"]> | undefined, host: HTMLElement | undefined, pool: OffscreenMeasurePool | undefined;
    const offChange = this.session.subscribe(() => { concurrentChange = true; if (!committing) { pool?.dispose(); host?.remove(); reservation?.release(); } });
    const candidate = new Proxy(this.session, { get(target, key) {
      if (key === "getStyles") return () => projectedStyles;
      if (key === "getChunk") return (id: string) => patched.get(id) ?? target.getChunk(id);
      if (key === "ensureChunksLoaded") return async (ids: readonly string[]) => (await target.ensureChunksLoaded(ids)).map(view => patched.get(view.chunkId) ?? view);
      const value: unknown = Reflect.get(target, key, target); return typeof value === "function" ? value.bind(target) : value;
    } });
    try {
      reservation = this.canvas.reserveMeasurementSpace(); host = this.canvas.element.ownerDocument.createElement("div"); this.canvas.element.shadowRoot!.append(host);
      pool = new OffscreenMeasurePool(host, candidate, layout, { reuseUnchangedSuffix: true, limits: { maxNodes: reservation.maxNodes }, ...(this.canvas.options.fonts ? { fonts: this.canvas.options.fonts } : {}), onMeasured: result => layout.updateChunkMetrics(result.chunkId, result.metrics) });
      for (const id of layout.chunkIds) { const measured = this.canvas.measurePool.get(id); if (measured && !patched.has(id)) pool.seedMeasuredChunk(measured, this.canvas.measurePool); }
      for (let pass = 0; pass < 6; pass++) {
        await pool.measureAll();
        const final = entries(layout, pool);
        if (JSON.stringify(final) === JSON.stringify(proposed)) {
          reservation.release(); committing = true;
          const expected = new Map([...patched].map(([id, view]) => [id, wordChunkHtml(view)]));
          await this.run(async () => {
            if (concurrentChange) throw new DocumentError("RevisionConflict", "The document changed while the directory candidate was measured.");
            await this.session.refreshDirectoryField(fieldNodeId, final);
            if (this.session.getStyles() === styles && layout.chunkIds.every(id => { const view = this.session.getChunk(id); return !!view && (patched.has(id) ? wordChunkHtml(view) === expected.get(id) : view === originals.get(id)); })) this.canvas.adoptMeasurements(layout.chunkIds.map(id => pool!.get(id)!), [...patched.keys()], pool!);
          });
          return final;
        }
        proposed = final; plan = planWordFieldRefresh(views, field, proposed); projectedStyles = candidateStyles();
        const changed = new Set([...patched.keys(), ...plan.candidates.keys()]); patched.clear(); for (const [id, view] of plan.candidates) patched.set(id, view); pool.invalidate([...changed]);
      }
      throw new DocumentError("ResourceLimitExceeded", "Directory page caches did not converge without modifying the document.");
    } catch (error) { if (concurrentChange && !committing) throw new DocumentError("RevisionConflict", "The document changed while the directory candidate was measured."); throw error; }
    finally { offChange(); pool?.dispose(); host?.remove(); reservation?.release(); }
  }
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
            // Only changed chunks need serialization. An untouched immutable
            // view must retain its exact identity, guarding unrelated edits.
            const canAdopt =
              this.session.getStyles() === styles &&
              layout.chunkIds.every(id => {
                const current = this.session.getChunk(id);
                if (!current) return false;
                return patched.has(id) ? wordChunkHtml(current) === expected.get(id) : current === originals.get(id);
              });
            if (canAdopt) {
              this.canvas.adoptMeasurements(layout.chunkIds.map(id => measuredPool.get(id)!), [...patched.keys()], measuredPool);
            }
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
