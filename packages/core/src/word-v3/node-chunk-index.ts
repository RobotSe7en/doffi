import { DocumentError } from "../errors.js";

export interface WordChunkNodeBucket {
  readonly ranges?: Readonly<Record<string, readonly (readonly [number, number])[]>>;
  readonly singles?: readonly string[];
}
export type WordNodeChunkIndex = Readonly<Record<string, WordChunkNodeBucket>>;
type Range = readonly [from: number, to: number, chunkId: string];
interface CompiledLookup {
  readonly ranges: Map<string, Range[]>;
  readonly singles: Map<string, string>;
}
const MAX_NODES = 5_000_000;
const compiled = new WeakMap<WordNodeChunkIndex, CompiledLookup>();
const materialized = new WeakMap<WordNodeChunkIndex, Readonly<Record<string, string>>>();
const safe = (s: string) => s !== "__proto__" && s !== "constructor" && s !== "prototype";
const validId = (s: unknown): s is string => typeof s === "string" && s.length > 0 && s.length <= 1024 && safe(s);
const plain = (value: unknown): value is Record<string, unknown> => !!value && typeof value === "object" && !Array.isArray(value)
  && (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);

function suffix(id: string): [string, number] | undefined {
  const m = /^(.*?)([0-9]+)$/.exec(id);
  if (!m || !safe(m[1]!) || m[2]!.length > 1 && m[2]![0] === "0") return;
  const n = Number(m[2]);
  return Number.isSafeInteger(n) ? [m[1]!, n] : undefined;
}

export function wordChunkNodeBucket(ids: Iterable<string>): WordChunkNodeBucket {
  const groups = new Map<string, number[]>(), singles = new Set<string>();
  for (const id of ids) {
    const parts = suffix(id);
    if (!parts) { singles.add(id); continue; }
    const [prefix, n] = parts;
    let group = groups.get(prefix);
    if (!group) groups.set(prefix, group = []);
    group.push(n);
  }
  const ranges: Record<string, [number, number][]> = Object.create(null);
  for (const [prefix, numbers] of groups) {
    const intervals: [number, number][] = [];
    for (const n of numbers.sort((a, b) => a - b)) {
      const last = intervals[intervals.length - 1];
      if (last && n <= last[1]) continue;
      if (last && n === last[1] + 1) last[1] = n;
      else intervals.push([n, n]);
    }
    ranges[prefix] = intervals;
  }
  return { ...(groups.size ? { ranges } : {}), ...(singles.size ? { singles: [...singles].sort() } : {}) };
}

export function createWordNodeChunkIndex(owners: Readonly<Record<string, string>> | ReadonlyMap<string, string>): WordNodeChunkIndex {
  const groups = new Map<string, string[]>();
  const entries = typeof owners.entries === "function" ? owners.entries() : Object.entries(owners);
  for (const [id, owner] of entries) {
    let group = groups.get(owner);
    if (!group) groups.set(owner, group = []);
    group.push(id);
  }
  return Object.fromEntries(Array.from(groups, ([chunk, ids]) => [chunk, wordChunkNodeBucket(ids)]));
}

function rangeOwner(lookup: CompiledLookup, id: string): string | undefined {
  const parts = suffix(id);
  if (!parts) return;
  const [prefix, n] = parts, ranges = lookup.ranges.get(prefix);
  if (!ranges) return;
  let lo = 0, hi = ranges.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (ranges[mid]![1] < n) lo = mid + 1;
    else hi = mid;
  }
  return lo < ranges.length && ranges[lo]![0] <= n ? ranges[lo]![2] : undefined;
}

/** Check segment lengths before any expansion. The same compiled lists detect
 * conflicts between distinct buckets, including numeric IDs stored as singles. */
function compile(index: unknown, chunks?: ReadonlySet<string>): CompiledLookup | undefined {
  if (!plain(index)) return;
  const result: CompiledLookup = { ranges: new Map(), singles: new Map() };
  let count = 0;
  for (const [chunk, bucket] of Object.entries(index)) {
    if (!validId(chunk) || chunks && !chunks.has(chunk) || !plain(bucket) ||
        Object.keys(bucket).some(k => k !== "ranges" && k !== "singles")) return;
    if ("singles" in bucket) {
      if (!Array.isArray(bucket.singles) || (count += bucket.singles.length) > MAX_NODES) return;
      for (const id of bucket.singles) {
        if (!validId(id) || result.singles.has(id)) return;
        result.singles.set(id, chunk);
      }
    }
    if (!("ranges" in bucket)) continue;
    if (!plain(bucket.ranges)) return;
    for (const [prefix, pairs] of Object.entries(bucket.ranges)) {
      if (!safe(prefix) || /[0-9]$|[\n\r\u2028\u2029]/.test(prefix) || !Array.isArray(pairs)) return;
      let ranges = result.ranges.get(prefix);
      if (!ranges) result.ranges.set(prefix, ranges = []);
      let last = -1;
      for (const pair of pairs) {
        if (!Array.isArray(pair) || pair.length !== 2) return;
        const [from, to] = pair;
        if (!Number.isSafeInteger(from) || !Number.isSafeInteger(to) || from <= last || to < from ||
            prefix.length + String(to).length > 1024 || (count += to - from + 1) > MAX_NODES) return;
        ranges.push([from, to, chunk]);
        last = to;
      }
    }
  }
  for (const ranges of result.ranges.values()) {
    ranges.sort((a, b) => a[0] - b[0]);
    for (let i = 1; i < ranges.length; i++) if (ranges[i]![0] <= ranges[i - 1]![1]) return;
  }
  for (const id of result.singles.keys()) if (rangeOwner(result, id)) return;
  return result;
}

export function validateWordNodeChunkIndex(index: unknown, declaredChunks: ReadonlySet<string>): index is WordNodeChunkIndex {
  const lookup = compile(index, declaredChunks);
  if (!lookup) return false;
  compiled.set(index as WordNodeChunkIndex, lookup);
  return true;
}

function lookupFor(index: WordNodeChunkIndex): CompiledLookup {
  let lookup = compiled.get(index);
  if (!lookup) {
    lookup = compile(index);
    if (!lookup) throw new DocumentError("InvalidDocument", "Invalid Word node chunk index.");
    compiled.set(index, lookup);
  }
  return lookup;
}
export function wordNodeChunk(word: { readonly nodeChunkIndex: WordNodeChunkIndex }, nodeId: string): string | undefined {
  const lookup = lookupFor(word.nodeChunkIndex);
  return lookup.singles.get(nodeId) ?? rangeOwner(lookup, nodeId);
}

/** Compatibility facade for callers that explicitly request all owners. */
export function materializeWordNodeChunks(index: WordNodeChunkIndex): Readonly<Record<string, string>> {
  const cached = materialized.get(index);
  if (cached) return cached;
  const lookup = lookupFor(index), owners: Record<string, string> = Object.create(null);
  for (const [id, chunk] of lookup.singles) owners[id] = chunk;
  for (const [prefix, ranges] of lookup.ranges) for (const [from, to, chunk] of ranges)
    for (let n = from; n <= to; n++) owners[prefix + n] = chunk;
  materialized.set(index, owners);
  return owners;
}
