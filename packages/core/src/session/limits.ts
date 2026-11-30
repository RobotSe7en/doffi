import type { DocumentSessionLimits } from "../runtime.js";
import { DocumentError } from "../errors.js";
import { checkLimit } from "../document/validation.js";

export const DEFAULT_DOCUMENT_SESSION_LIMITS: DocumentSessionLimits = Object.freeze({
  maxOperations: 1024,
  maxTransactionBytes: 8 * 1024 * 1024,
  maxCandidates: 8,
  maxCandidateBytes: 64 * 1024 * 1024,
  maxHistorySteps: 100,
  maxHistoryBytes: 64 * 1024 * 1024,
});

export function sessionLimits(input: Partial<DocumentSessionLimits> = {}): DocumentSessionLimits {
  for (const [key, value] of Object.entries(input)) {
    if (!Object.hasOwn(DEFAULT_DOCUMENT_SESSION_LIMITS, key) || !Number.isSafeInteger(value) || value <= 0) {
      throw new DocumentError("InvalidOperation", "Session limits must be positive safe integers with supported names.");
    }
  }
  return Object.freeze({ ...DEFAULT_DOCUMENT_SESSION_LIMITS, ...input });
}

/** Bound allocation before structural parsing or JSON.stringify. */
export function checkTransactionSize(value: unknown, maximum: number, maxDepth: number): void {
  const active = new Set<object>();
  let total = 0;
  const addString = (text: string, overhead: number): void => {
    // Reject obvious overflows in O(1): every code unit needs at least 1 byte.
    checkLimit(total + text.length + overhead, maximum);
    // Fast path: when even worst-case \uXXXX escaping fits, avoid scanning.
    const worst = text.length * 6 + overhead;
    if (total + worst <= maximum) {
      total += worst;
      return;
    }
    let bytes = overhead;
    for (let i = 0; i < text.length; i++) {
      const code = text.charCodeAt(i);
      if (code === 0x22 || code === 0x5c) bytes += 2;
      else if (code < 0x20) bytes += 6;
      else if (code < 0x80) bytes += 1;
      else if (code < 0x800) bytes += 2;
      else if (
        code >= 0xd800 &&
        code <= 0xdbff &&
        i + 1 < text.length &&
        text.charCodeAt(i + 1) >= 0xdc00 &&
        text.charCodeAt(i + 1) <= 0xdfff
      ) {
        bytes += 4;
        i++;
      } else if (code >= 0xd800 && code <= 0xdfff) bytes += 6;
      else bytes += 3;
      if (total + bytes > maximum) checkLimit(total + bytes, maximum);
    }
    total += bytes;
    checkLimit(total, maximum);
  };
  const visit = (item: unknown, depth: number): void => {
    checkLimit(depth, maxDepth);
    if (typeof item === "string") {
      addString(item, 2);
      return;
    }
    total += 32;
    checkLimit(total, maximum);
    if (item === null || typeof item !== "object") return;
    if (active.has(item)) throw new DocumentError("InvalidOperation", "Transaction data must be acyclic.");
    active.add(item);
    if (Array.isArray(item)) {
      checkLimit(item.length, maximum);
      for (const child of item) visit(child, depth + 1);
    } else for (const key of Object.keys(item)) {
      addString(key, 3);
      visit((item as Record<string, unknown>)[key], depth + 1);
    }
    active.delete(item);
  };
  visit(value, 0);
}
