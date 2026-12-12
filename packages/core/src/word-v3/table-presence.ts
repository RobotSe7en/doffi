import type { WordNodeView } from "./types.js";

/** Inspect only the source-bearing parts of embeds and opaque records. */
export function wordSourceHasTable(value: unknown): boolean {
  if (!value || typeof value !== "object") return false;
  if (Array.isArray(value)) return value.some(wordSourceHasTable);
  const node = value as { tagName?: string; children?: unknown; source?: unknown };
  return node.tagName?.toLowerCase() === "table" || wordSourceHasTable(node.children ?? node.source);
}

/** A structural hint, independent of positioning and wrapping. */
export function wordTablePresence(node: WordNodeView): boolean {
  return node.kind === "table" || node.tagName.toLowerCase() === "table" || node.children.some(wordTablePresence)
    || !!node.runs?.some(run => run.embed && wordSourceHasTable(run.embed.source))
    || wordSourceHasTable(node.properties.opaque);
}
