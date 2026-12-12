/** A structural source hint, never a floating/layout decision. False excludes
 * tables; a conservative true may survive until the next durable snapshot. */
export function wordTablePresence(value: unknown): boolean {
  if (!value || typeof value !== "object") return false;
  if (Array.isArray(value)) return value.some(wordTablePresence);
  const node = value as { readonly tagName?: unknown; readonly kind?: unknown; readonly children?: unknown; readonly childNodes?: unknown; readonly runs?: unknown; readonly embed?: unknown; readonly source?: unknown; readonly properties?: { readonly opaque?: unknown } };
  return typeof node.tagName === "string" && node.tagName.toLowerCase() === "table" || node.kind === "table"
    || wordTablePresence(node.children) || wordTablePresence(node.childNodes) || wordTablePresence(node.runs)
    || wordTablePresence(node.embed) || wordTablePresence(node.source) || wordTablePresence(node.properties?.opaque);
}
