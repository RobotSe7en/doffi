/** Shared pure plain-value equality, cloning, byte comparison and readonly map helpers. */

export function samePlainValue(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (left === null || right === null || typeof left !== "object" || typeof right !== "object")
    return false;
  if (Array.isArray(left) || Array.isArray(right)) {
    if (!Array.isArray(left) || !Array.isArray(right) || left.length !== right.length)
      return false;
    for (let i = 0; i < left.length; i++) {
      if (!samePlainValue(left[i], right[i])) return false;
    }
    return true;
  }
  const a = left as Record<string, unknown>;
  const b = right as Record<string, unknown>;
  for (const key of Object.keys(a)) {
    if (a[key] === undefined) continue;
    if (!Object.hasOwn(b, key) || b[key] === undefined || !samePlainValue(a[key], b[key]))
      return false;
  }
  for (const key of Object.keys(b)) {
    if (b[key] !== undefined && (!Object.hasOwn(a, key) || a[key] === undefined))
      return false;
  }
  return true;
}

export function clonePlain<T>(value: T): T {
  if (value === null || typeof value !== "object") return value;
  if (Array.isArray(value)) return value.map((item) => clonePlain(item)) as unknown as T;
  const copy: Record<string, unknown> = {};
  for (const key of Object.keys(value)) {
    const item = (value as Record<string, unknown>)[key];
    if (item !== undefined) {
      const cloned = clonePlain(item);
      if (key === "__proto__") {
        Object.defineProperty(copy, key, {
          value: cloned,
          enumerable: true,
          writable: true,
          configurable: true,
        });
      } else {
        copy[key] = cloned;
      }
    }
  }
  return copy as T;
}

export function sameBytes(left: Uint8Array | undefined, right: Uint8Array | undefined): boolean {
  if (left === right) return true;
  if (!left || !right || left.byteLength !== right.byteLength) return false;
  for (let i = 0; i < left.byteLength; i++) {
    if (left[i] !== right[i]) return false;
  }
  return true;
}

/** ReadonlyMap is a runtime boundary too: Object.freeze(new Map()) still exposes set(). */
export function readonlyMap<Key, Value>(input: Map<Key, Value>): ReadonlyMap<Key, Value> {
  const result: ReadonlyMap<Key, Value> = Object.freeze({
    get size() {
      return input.size;
    },
    has: (key: Key) => input.has(key),
    get: (key: Key) => input.get(key),
    keys: () => input.keys(),
    values: () => input.values(),
    entries: () => input.entries(),
    [Symbol.iterator]: () => input[Symbol.iterator](),
    forEach: (
      callback: (value: Value, key: Key, map: ReadonlyMap<Key, Value>) => void,
      thisArg?: unknown,
    ) => {
      input.forEach((value, key) => callback.call(thisArg, value, key, result));
    },
  });
  return result;
}
