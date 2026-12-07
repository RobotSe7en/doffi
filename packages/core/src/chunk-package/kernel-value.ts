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
/** Iterative preflight; trusted JSON needs no cycle set or traversal records. */
export function validateKernelValue(value: unknown, options?: ChunkCodecBudgets, trustedJson = false): void {
  const config = budgets(options), values: unknown[] = [value], depths = [0];
  const active = trustedJson ? undefined : new Set<object>();
  let count = 0, size = 0;
  while (values.length) {
    const item = values.pop(), depth = depths.pop()!;
    if (depth < 0) { active!.delete(item as object); continue; }
    if (++count > config.maxValues || depth > config.maxDepth) limit();
    size += typeof item === "string" ? item.length + 1 : 1; if (size > config.maxBytes) limit();
    if (item === null || typeof item === "string" || typeof item === "boolean" || typeof item === "number" && Number.isFinite(item)) continue;
    if (!item || typeof item !== "object" || !trustedJson && !Array.isArray(item) && Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null) invalid("Binary frames require plain finite data.");
    if (Array.isArray(item) && (item.length > config.maxValues - count || item.length > config.maxBytes - size)) limit();
    if (active) {
      if (active.has(item)) invalid("Binary frames must be acyclic.");
      active.add(item); values.push(item); depths.push(-1);
    }
    const keys = Array.isArray(item) && trustedJson ? undefined : Object.keys(item);
    const length = keys?.length ?? (item as unknown[]).length;
    if (length + count > config.maxValues) limit();
    if (!trustedJson && Array.isArray(item) && (length !== item.length || keys!.some((key, index) => key !== String(index)))) invalid("Binary arrays must be dense and have no extra fields.");
    for (let index = length - 1; index >= 0; index--) {
      const key = keys ? keys[index]! : String(index);
      size += key.length; values.push((item as Record<string, unknown>)[key]); depths.push(depth + 1);
    }
  }
}
