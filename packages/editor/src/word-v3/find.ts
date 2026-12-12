import { DocumentError } from "@doffi/core";
import type { WordKernelSession, WordNodeView } from "@doffi/core";
import { compileWordV3FindPattern } from "./find-pattern.js";

export interface WordV3FindOptions {
  readonly caseSensitive?: boolean; readonly wholeWord?: boolean; readonly loadColdChunks?: boolean;
  readonly wildcards?: boolean; readonly specialChars?: boolean;
  readonly maxMatches?: number; readonly signal?: AbortSignal;
}
export interface WordV3FindMatch { readonly chunkId: string; readonly nodeId: string; readonly from: number; readonly to: number; readonly text: string }
export interface WordV3FindResult { readonly matches: readonly WordV3FindMatch[]; readonly truncated: boolean; readonly scannedChunks: number; readonly skippedIncompleteParagraphs: number }
const cancelled = (signal?: AbortSignal): void => { if (signal?.aborted) throw new DocumentError("OperationCancelled", "Word find was cancelled."); };
const boundary = (text: string, offset: number): boolean => !(offset > 0 && offset < text.length && /[\ud800-\udbff]/.test(text[offset - 1]!) && /[\udc00-\udfff]/.test(text[offset]!));
const word = (text: string): boolean => /[\p{L}\p{N}_]/u.test(text);
const previousCharacter = (text: string, from: number): string => text.slice(Math.max(0, from - (/[\udc00-\udfff]/.test(text[from - 1] ?? "") ? 2 : 1)), from);

/** Search reports logical paragraph coordinates, never continuation-local offsets. */
export class WordV3Find {
  constructor(readonly session: Pick<WordKernelSession, "getStyles" | "getChunk" | "ensureChunksLoaded"> & Partial<Pick<WordKernelSession, "releaseReadChunks">>) {}
  async find(query: string, options: WordV3FindOptions = {}): Promise<WordV3FindResult> {
    const max = options.maxMatches ?? 2000;
    if (!Number.isSafeInteger(max) || max < 1 || max > 100000) throw new DocumentError("InvalidOperation", "Find maxMatches must be between 1 and 100000.");
    cancelled(options.signal);
    if (!query || query.includes("\ufffc")) return { matches: [], truncated: false, scannedChunks: 0, skippedIncompleteParagraphs: 0 };
    const pattern = compileWordV3FindPattern(query, options), matches: WordV3FindMatch[] = [], scanned = new Set<string>();
    let skippedIncompleteParagraphs = 0;
    const transient = new Set<string>(), firstHit = new Set<string>();
    // Keep the first selectable result (including paragraph continuations)
    // immediately addressable, with an upper bound on pathological splits.
    const release = async (): Promise<void> => {
      if (transient.size) await this.session.releaseReadChunks?.([...transient].filter(id => !firstHit.has(id)));
      transient.clear();
    };
    const load = async (chunkId: string): Promise<void> => {
      if (!options.loadColdChunks || this.session.getChunk(chunkId)) return;
      if (transient.size >= 16) await release();
      transient.add(chunkId);
      await this.session.ensureChunksLoaded([chunkId]);
    };
    const keyFor = (chunk: string, node: string): string => chunk.length + ":" + chunk + node;
    try {
      for (const descriptor of this.session.getStyles().word.chunks) {
        cancelled(options.signal);
        await load(descriptor.chunkId);
        cancelled(options.signal);
        const view = this.session.getChunk(descriptor.chunkId); if (!view) continue;
        scanned.add(descriptor.chunkId);
        for (const node of view.nodes.values()) {
          cancelled(options.signal);
          if (node.text === undefined || node.properties.continuationOf || Object.prototype.hasOwnProperty.call(node.attributes, "data-word-native-object")) continue;
          const hitChunks = [view.chunkId];
          const fragments: WordNodeView[] = [node], visited = new Set([keyFor(view.chunkId, node.nodeId)]); let current = node, complete = true;
          while (current.properties.continuationNext) {
            const ref = current.properties.continuationNext as unknown as { chunkId: string; nodeId: string }, key = keyFor(ref.chunkId, ref.nodeId);
            if (visited.has(key)) throw new DocumentError("InvalidOperation", "A Word continuation has a cycle."); visited.add(key);
            await load(ref.chunkId);
            cancelled(options.signal);
            const next = this.session.getChunk(ref.chunkId)?.nodes.get(ref.nodeId);
            if (!next || Object.prototype.hasOwnProperty.call(next.attributes, "data-word-native-object")) { complete = false; break; }
            current = next; fragments.push(next);
            if (hitChunks.length < 8) hitChunks.push(ref.chunkId);
          }
          if (!complete) { skippedIncompleteParagraphs++; continue; }
          const text = fragments.map(fragment => fragment.text ?? "").join("");
          for await (const { from, to } of pattern.matches(text, options.signal)) {
            if (!boundary(text, from) || !boundary(text, to) || text.slice(from, to).includes("\ufffc")) continue;
            if (options.wholeWord && (from > 0 && word(previousCharacter(text, from)) || to < text.length && word(String.fromCodePoint(text.codePointAt(to)!)))) continue;
            if (!matches.length) for (const id of hitChunks) firstHit.add(id);
            matches.push({ chunkId: view.chunkId, nodeId: node.nodeId, from, to, text: text.slice(from, to) });
            if (matches.length === max) return { matches, truncated: true, scannedChunks: scanned.size, skippedIncompleteParagraphs };
          }
        }
        // Yield between chunks so an AbortController can interrupt a long loaded scan.
        await new Promise<void>(resolve => setTimeout(resolve, 0));
      }
    } finally { await release(); }
    cancelled(options.signal);
    return { matches, truncated: false, scannedChunks: scanned.size, skippedIncompleteParagraphs };
  }
}
