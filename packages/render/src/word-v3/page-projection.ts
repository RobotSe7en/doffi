import type { WordKernelSession } from "@doffi/core";
import { pageLabel } from "../page-label.js";
import type { WordLayoutIndex } from "./layout-index.js";

/** Physical page lookup uses measured block indexes, never mounted DOM. */
export function wordV3NodePage(layout: WordLayoutIndex, chunkId: string, nodeId: string): number {
  const chunk = layout.getChunk(chunkId), block = chunk.blocks.find(value => value.blockId === nodeId);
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
  readonly fragments: readonly { readonly chunkId: string; readonly blockId: string; readonly top: number; readonly left: number; readonly width: number; readonly from?: string; readonly to?: string }[];
}
