import * as core from "@doffi/core";
import { DocumentError } from "@doffi/core";
import type { DeepReadonly, WordChunkView, WordEmbed, WordMetadata, WordSourceElement } from "@doffi/core";
export interface WordV3TocEntry { readonly targetNodeId: string; readonly text: string; readonly level: number; readonly pageLabel: string }
export type WordV3TocField = DeepReadonly<WordMetadata["fields"][number]>;
export interface WordV3TocNodeChange {
  readonly chunkId: string;
  readonly nodeId: string;
  readonly deleteRanges: readonly { readonly from: number; readonly to: number }[];
  readonly deleteNode: boolean;
  readonly embeds?: readonly WordEmbed[];
}
export interface WordV3TocPlan {
  readonly field: WordV3TocField;
  readonly changes: readonly WordV3TocNodeChange[];
  readonly removedFieldIds: readonly string[];
  readonly candidates: ReadonlyMap<string, WordChunkView>;
}
/** The runtime factory and plan are Core capabilities. The narrow structural
 * type keeps this isolated track buildable until the shared commit is merged. */
interface WordTocCore {
  createWordTocResult(field: WordSourceElement, entries: readonly WordV3TocEntry[]): WordSourceElement;
  planWordTocRefresh(views: readonly WordChunkView[], field: WordV3TocField, entries: readonly WordV3TocEntry[]): WordV3TocPlan;
}
const runtime = core as unknown as Partial<WordTocCore>;
export function createWordV3TocResult(field: WordSourceElement, entries: readonly WordV3TocEntry[]): WordSourceElement {
  if (!runtime.createWordTocResult) throw new DocumentError("UnsupportedFeature", "The shared Core TOC factory is required.");
  return runtime.createWordTocResult(field, entries);
}
export function planWordV3TocRefresh(views: readonly WordChunkView[], field: WordV3TocField, entries: readonly WordV3TocEntry[]): WordV3TocPlan {
  if (!runtime.planWordTocRefresh) throw new DocumentError("UnsupportedFeature", "The shared Core TOC plan is required.");
  return runtime.planWordTocRefresh(views, field, entries);
}
