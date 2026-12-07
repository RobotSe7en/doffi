import { DocumentError } from "../errors.js";

export interface ChunkCodecBudgets { readonly maxBytes?: number; readonly maxDepth?: number; readonly maxValues?: number }
interface Budgets { readonly maxBytes: number; readonly maxDepth: number; readonly maxValues: number }
export function budgets(input: ChunkCodecBudgets = {}): Budgets {
  const result = { maxBytes: 32 * 1024 * 1024, maxDepth: 64, maxValues: 2_000_000, ...input };
  if (!Object.values(result).every(value => Number.isSafeInteger(value) && value > 0)) invalid("Invalid codec budgets.");
  return result;
}
export function invalid(message: string): never { throw new DocumentError("InvalidDocument", message); }
export function limit(): never { throw new DocumentError("ResourceLimitExceeded", "Chunk frame exceeds its decoding budget."); }
/** Allocation-light preflight bounds schema recursion without serializing a frame twice. */
export function validateKernelValue(value: unknown, options?: ChunkCodecBudgets): void {
  const config = budgets(options), stack: { value: unknown; depth: number; leave?: boolean }[] = [{ value, depth: 0 }], active = new Set<object>();
  let count = 0, size = 0;
  while (stack.length) {
    const entry = stack.pop()!, item = entry.value;
    if (entry.leave) { active.delete(item as object); continue; }
    if (++count > config.maxValues || entry.depth > config.maxDepth) limit();
    size += typeof item === "string" ? item.length + 1 : 1; if (size > config.maxBytes) limit();
    if (item === null || typeof item === "string" || typeof item === "boolean" || typeof item === "number" && Number.isFinite(item)) continue;
    if (!item || typeof item !== "object" || !Array.isArray(item) && Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null) invalid("Binary frames require plain finite data.");
    if (Array.isArray(item) && (item.length > config.maxValues - count || item.length > config.maxBytes - size)) limit();
    if (active.has(item)) invalid("Binary frames must be acyclic."); active.add(item); stack.push({ value: item, depth: entry.depth, leave: true });
    const keys = Object.keys(item); if (keys.length + count > config.maxValues) limit();
    if (Array.isArray(item) && (keys.length !== item.length || keys.some((key, index) => key !== String(index)))) invalid("Binary arrays must be dense and have no extra fields.");
    for (let i = keys.length - 1; i >= 0; i--) { const key = keys[i]!; size += key.length; stack.push({ value: (item as Record<string, unknown>)[key], depth: entry.depth + 1 }); }
  }
}

/** JSON.parse already guarantees acyclic plain objects and dense arrays with
 * no executable values. Retain finite-number and allocation budgets without
 * rechecking those proven properties or allocating traversal/leave records. */
export function validateParsedJson(value: unknown, options?: ChunkCodecBudgets): void {
  const config = budgets(options), values: unknown[] = [value], depths = [0]; let count = 0, size = 0;
  while (values.length) {
    const item = values.pop(), depth = depths.pop()!;
    if (++count > config.maxValues || depth > config.maxDepth) limit();
    size += typeof item === "string" ? item.length + 1 : 1; if (size > config.maxBytes) limit();
    if (typeof item === "number" && !Number.isFinite(item)) invalid("Binary frames require plain finite data.");
    if (item === null || typeof item !== "object") continue;
    if (Array.isArray(item)) {
      if (item.length > config.maxValues - count || item.length > config.maxBytes - size) limit();
      for (let index = item.length - 1; index >= 0; index--) { size += String(index).length; values.push(item[index]); depths.push(depth + 1); }
    } else {
      const record = item as Record<string, unknown>, keys = Object.keys(record);
      if (keys.length + count > config.maxValues) limit();
      for (let index = keys.length - 1; index >= 0; index--) { const key = keys[index]!; size += key.length; values.push(record[key]); depths.push(depth + 1); }
    }
  }
}
