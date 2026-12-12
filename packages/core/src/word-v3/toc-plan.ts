import { itemKey } from "../kernel/fugue-text.js";
import { DocumentError } from "../errors.js";
import type { DeepReadonly } from "../runtime.js";
import type { WordMetadata } from "../contracts/word.js";
import type { WordChunkView, WordEmbed, WordNodeView, WordSourceElement, WordSourceNode } from "./types.js";
export type WordTocField = DeepReadonly<WordMetadata["fields"][number]>;
export interface WordTocNodeChange {
  readonly chunkId: string;
  readonly nodeId: string;
  readonly deleteRanges: readonly { readonly from: number; readonly to: number }[];
  readonly deleteNode: boolean;
  readonly embeds?: readonly WordEmbed[];
}
export interface WordTocPlan {
  readonly field: WordTocField;
  readonly changes: readonly WordTocNodeChange[];
  readonly removedFieldIds: readonly string[];
  readonly candidates: ReadonlyMap<string, WordChunkView>;
}
import { createWordFieldLinesResult, createWordTocResult } from "./toc.js";
import type { WordDirectoryLine, WordTocEntry } from "./toc.js";
const sourceHas = (source: WordSourceNode, attribute: string, value: string): boolean => source.kind === "element" && (source.attributes[attribute] === value || source.children.some(child => sourceHas(child, attribute, value)));
/** Search each embedded source once; a large native TOC can retire hundreds
 * of cached result IDs while preserving many unrelated permanent embeds. */
const sourceHasResult = (source: WordSourceNode, ids: ReadonlySet<string>): boolean => ids.size > 0 && source.kind === "element" && ((source.attributes["data-node-id"] !== undefined && ids.has(source.attributes["data-node-id"]!)) || source.children.some(child => sourceHasResult(child, ids)));
const sourceText = (source: WordSourceNode): string => source.kind === "text" ? source.text : source.kind === "chunks" ? "" : source.children.map(sourceText).join("");
const key = (embed: WordEmbed): string => itemKey(embed.itemId);
/** A plan contains only source-coordinate deletions and inert projections. The
 * caller supplies body views in document order; no store, mutation or hashing. */
export function planWordTocRefresh(views: readonly WordChunkView[], field: WordTocField, entries: readonly WordTocEntry[]): WordTocPlan {
  return planWordResultRefresh(views, field, source => createWordTocResult(source, entries));
}
export function planWordFieldRefresh(views: readonly WordChunkView[], field: WordTocField, lines: readonly WordDirectoryLine[]): WordTocPlan {
  return planWordResultRefresh(views, field, source => createWordFieldLinesResult(source, lines));
}
function planWordResultRefresh(views: readonly WordChunkView[], field: WordTocField, result: (source: WordSourceElement) => WordSourceElement): WordTocPlan {
  const changes: WordTocNodeChange[] = [], candidates = new Map<string, WordChunkView>(), removedFields = new Set<string>(), results = new Set(field.resultNodeIds ?? []);
  let active = false, begun = false, ended = false;
  const complex = field.endNodeId !== undefined;
  for (const view of views) {
    const local = new Map<string, WordTocNodeChange>();
    const visit = (node: WordNodeView): void => {
      if (node.runs) {
        const before = active, ranges: { from: number; to: number }[] = [], removedEmbeds = new Set<string>(), replacements = new Map<string, WordSourceElement>();
        let containsBegin = false, containsEnd = false;
        for (const run of node.runs) {
          const begin = run.embed && sourceHas(run.embed.source, "data-node-id", field.nodeId), end = run.embed && complex && (sourceHas(run.embed.source, "data-node-id", field.endNodeId!) || sourceHas(run.embed.source, "data-word-field-end", field.nodeId));
          if (begin) {
            if (begun) throw new DocumentError("InvalidDocument", "A TOC has duplicate begin identities.");
            begun = true; containsBegin = true; active = complex;
            const replace = (value: WordSourceNode): WordSourceNode => value.kind !== "element" ? value : value.attributes["data-node-id"] === field.nodeId ? result(value) : { ...value, children: value.children.map(replace) };
            replacements.set(key(run.embed!), replace(run.embed!.source) as WordSourceElement); continue;
          }
          const owned = run.path.some(path => path.attributes["data-word-field-result"] === field.nodeId || results.has(path.attributes["data-node-id"] ?? "")) || !!run.embed && sourceHasResult(run.embed!.source, results);
          const emptyInstruction = run.embed?.kind === "native-inline" && run.embed.source.kind === "element" && run.embed.source.attributes["data-word-run"] === "true" && !run.embed.source.children.length;
          if (end || owned || active && !emptyInstruction) {
            const last = ranges[ranges.length - 1]; if (last?.to === run.from) last.to = run.to; else ranges.push({ from: run.from, to: run.to });
            if (run.embed) {
              removedEmbeds.add(key(run.embed));
              const nested = (source: WordSourceNode): void => { if (source.kind !== "element") return; if (source.attributes["data-word-field"] && source.attributes["data-node-id"] !== field.nodeId) removedFields.add(source.attributes["data-node-id"]!); if (source.attributes["data-word-field-end"] && source.attributes["data-word-field-end"] !== field.nodeId) removedFields.add(source.attributes["data-word-field-end"]!); source.children.forEach(nested); }; nested(run.embed.source);
            }
          }
          if (end) { containsEnd = true; ended = true; active = false; }
        }
        // A cached-only paragraph can retire as a tree node. Prefix/suffix and
        // begin/end paragraphs retain their permanent paragraph identities.
        const kept = node.runs.filter(run => !ranges.some(range => range.from <= run.from && range.to >= run.to));
        const deleteNode = complex && before && active && !containsBegin && !containsEnd && kept.every(run => !sourceText(run.embed?.source ?? { kind: "text", text: run.text }).trim());
        if (ranges.length || replacements.size || deleteNode) {
          const originalEmbeds = node.properties.embeds as unknown as readonly WordEmbed[] | undefined;
          const embeds = replacements.size || removedEmbeds.size ? (originalEmbeds ?? node.runs.flatMap(run => run.embed ? [run.embed] : [])).filter(embed => !removedEmbeds.has(key(embed))).map(embed => replacements.has(key(embed)) ? { ...embed, source: replacements.get(key(embed))! } : embed) : undefined;
          const change: WordTocNodeChange = { chunkId: view.chunkId, nodeId: node.nodeId, deleteRanges: ranges, deleteNode, ...(embeds ? { embeds } : {}) }; local.set(node.nodeId, change); changes.push(change);
        }
      }
      node.children.forEach(visit);
    };
    view.blocks.forEach(visit);
    if (!local.size) continue;
    const nodes = new Map(view.nodes), cache = new Map<WordNodeView, WordNodeView | undefined>();
    const rewrite = (node: WordNodeView): WordNodeView | undefined => {
      if (cache.has(node)) return cache.get(node);
      const change = local.get(node.nodeId); if (change?.deleteNode) { nodes.delete(node.nodeId); cache.set(node, undefined); return undefined; }
      const children = node.children.map(rewrite).filter((child): child is WordNodeView => !!child);
      let offset = 0;
      const runs = node.runs?.filter(run => !change?.deleteRanges.some(range => range.from <= run.from && range.to >= run.to)).map(run => {
        const from = offset; offset += run.text.length;
        const embed = run.embed && change?.embeds ? change.embeds.find(value => key(value) === key(run.embed!)) : run.embed;
        return { ...run, from, to: offset, ...(embed ? { embed } : {}) };
      });
      const next = change || children.some((child, index) => child !== node.children[index]) || children.length !== node.children.length ? { ...node, children, ...(runs ? { text: runs.map(run => run.text).join(""), runs, ...(node.from === undefined ? {} : { to: node.from + offset }) } : {}), ...(change?.embeds ? { properties: { ...node.properties, embeds: change.embeds as unknown as import("../kernel/types.js").KernelValue } } : {}) } : node;
      cache.set(node, next); nodes.set(node.nodeId, next); return next;
    };
    const blocks = view.blocks.map(rewrite).filter((node): node is WordNodeView => !!node);
    for (const node of view.nodes.values()) rewrite(node);
    candidates.set(view.chunkId, { ...view, blocks, nodes });
  }
  if (!begun || complex && !ended) throw new DocumentError("InvalidDocument", "The complete TOC control range must be loaded before refreshing.");
  const { endNodeId: _end, resultNodeIds: _results, instructionFields: _instruction, ...rest } = field;
  const normalized: WordTocField = { ...rest, resultState: "cached", dirty: false };
  for (const view of views) {
    const records = view.records.filter(record => record.field !== "fields" || !removedFields.has(String((record.value as { nodeId?: string }).nodeId))).map(record => record.field === "fields" && (record.value as { nodeId?: string }).nodeId === field.nodeId ? { ...record, value: normalized as unknown as import("../kernel/types.js").KernelValue } : record);
    if (records.length !== view.records.length || records.some((record, index) => record !== view.records[index])) candidates.set(view.chunkId, { ...(candidates.get(view.chunkId) ?? view), records });
  }
  return { field: normalized, changes, removedFieldIds: [...removedFields].filter(id => id && id !== field.nodeId), candidates };
}
