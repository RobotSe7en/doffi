import type { WordKernelSession } from "@doffi/core";
import { pageLabel } from "../page-label.js";
import type { WordLayoutIndex } from "./layout-index.js";

/** Physical page lookup uses measured block indexes, never mounted DOM. */
export function wordV3NodePage(layout: WordLayoutIndex, chunkId: string, nodeId: string, blockId?: string): number {
  const chunk = layout.getChunk(chunkId), outer = blockId ?? layout.blockIdForNode(chunkId, nodeId) ?? nodeId, block = chunk.blocks.find(value => value.blockId === outer);
  return layout.firstPageForChunk(chunkId) + (block?.startPage ?? 0);
}
export function wordV3PageLabel(session: WordKernelSession, layout: WordLayoutIndex, index: number): string {
  const band = layout.page(index), section = session.getStyles().word.metadata.sections[band.sectionIndex]!;
  return pageLabel((section.pageNumberStart ?? index - band.sectionPageIndex + 1) + band.sectionPageIndex, section.pageNumberFormat ?? "decimal");
}
export interface WordV3PageBoundary {
  readonly pageIndex: number;
  readonly width: number;
  readonly height: number;
  readonly fragments: readonly { readonly chunkId: string; readonly blockId: string; readonly top: number; readonly left: number; readonly width: number; readonly height: number; readonly from?: string; readonly to?: string }[];
}

/** Read the physical painted fragments without consulting another layout model. */
export function readWordV3PageBoundary(page: HTMLElement): WordV3PageBoundary {
  const rect = page.getBoundingClientRect(), round = (value: number): number => Math.round(value * 64) / 64;
  return { pageIndex: Number(page.dataset.wordPageIndex), width: round(rect.width), height: round(rect.height), fragments: [...page.querySelectorAll<HTMLElement>(".word-v3-fragment")].map(fragment => {
    const bounds = fragment.getBoundingClientRect(), first = fragment.querySelector<HTMLElement>("[data-word-from]"), last = [...fragment.querySelectorAll<HTMLElement>("[data-word-to]")].pop();
    return { chunkId: fragment.closest<HTMLElement>("[data-word-chunk-id]")!.dataset.wordChunkId!, blockId: fragment.dataset.wordBlockId!, top: round(bounds.top - rect.top), left: round(bounds.left - rect.left), width: round(bounds.width), height: round(bounds.height), ...(first?.dataset.wordFrom === undefined ? {} : { from: first.dataset.wordFrom }), ...(last?.dataset.wordTo === undefined ? {} : { to: last.dataset.wordTo }) };
  }) };
}
