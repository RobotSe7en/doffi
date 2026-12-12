import { DocumentError } from "../errors.js";
import type { ItemRangeAnchor } from "./types.js";
import { FugueText } from "./fugue-text.js";

export type KernelTextBlock = FugueText | { readonly chunkId: string; readonly text: FugueText };
export type ItemAnchorProjection = { readonly status: "ok"; readonly from: number; readonly to: number } | { readonly status: "needs_reanchor"; readonly quoteFallback: string };
function sequence(block: KernelTextBlock): FugueText { return block instanceof FugueText ? block : block.text; }
export function utf16RangeToItemAnchor(block: KernelTextBlock, from: number, to: number): ItemRangeAnchor {
  const text = sequence(block);
  if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from < 0 || to <= from || to > text.length) throw new DocumentError("InvalidOperation", "Permanent range anchors require a nonempty UTF-16 range.");
  return { kind: "item-range", chunkId: block instanceof FugueText ? "" : block.chunkId, start: text.itemAt(from), end: text.itemAt(to - 1), bias: "after", quoteFallback: text.text().slice(from, to), originalSpans: text.deletePayload(from, to).spans };
}
export function itemAnchorToUtf16Range(block: KernelTextBlock, anchor: ItemRangeAnchor): ItemAnchorProjection {
  const found = !(block instanceof FugueText) && block.chunkId !== anchor.chunkId ? undefined : sequence(block).positions(anchor.start, anchor.end);
  if (!found) return { status: "needs_reanchor", quoteFallback: anchor.quoteFallback };
  if (anchor.collapsed) {
    const text = sequence(block), left = text.positions(anchor.start, anchor.start), right = text.positions(anchor.end, anchor.end);
    if (!left || !right || left.to > right.from) return { status: "needs_reanchor", quoteFallback: anchor.quoteFallback };
    const offset = anchor.bias === "after" ? right.from : left.to;
    return { status: "ok", from: offset, to: offset };
  }
  const originalAlive = !anchor.originalSpans || anchor.originalSpans.some(span => sequence(block).isSpanVisible(span));
  return found.live > 0 && originalAlive ? { status: "ok", from: found.from, to: found.to } : { status: "needs_reanchor", quoteFallback: anchor.quoteFallback };
}
