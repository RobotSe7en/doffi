import type { z } from "zod";
import { parse as parseCss, walk, ident } from "css-tree";
import type { CssNode } from "css-tree";
import { PERSISTED_DATA_LIMITS } from "./limits.js";
import { budgets, invalid, limit, validateKernelValue } from "./kernel-value.js";
import type { ChunkCodecBudgets } from "./kernel-value.js";
export { validateKernelValue } from "./kernel-value.js";
export type { ChunkCodecBudgets } from "./kernel-value.js";
import { encode, decodeText } from "../document/package.js";
import type { KernelChunkSnapshot, OpEnvelope } from "../kernel/types.js";
import { ChunkManifestSchema, KernelChunkSnapshotShapeSchema, OpEnvelopeShapeSchema, StyleTokensShapeSchema, SuggestionOverlaySchema } from "./schema.js";
import type { ChunkManifest, ChunkStyleTokens } from "./schema.js";

function parse<T>(schema: z.ZodType<T>, value: unknown): T {
  const result = schema.safeParse(value);
  if (!result.success) invalid("Chunk data violates its strict contract.");
  return result.data;
}

const POOL_LIMIT = 65_536;
const poolable = (length: number) => length >= 2 && length <= 256;

/** Compact tagged values with variable-width UTF-16 code units, preserving even split surrogate edits. */
export function encodeKernelValue(value: unknown, options?: ChunkCodecBudgets): Uint8Array {
  const config = budgets(options), active = new Set<object>();
  let output = new Uint8Array(Math.min(1024, config.maxBytes)), offset = 0, count = 0;
  function reserve(length: number): void {
    if (length > config.maxBytes - offset) limit();
    if (offset + length > output.length) { const grown = new Uint8Array(Math.min(config.maxBytes, Math.max(offset + length, output.length * 2))); grown.set(output); output = grown; }
  }
  function byte(value: number): void {
    if (offset >= config.maxBytes) limit();
    if (offset === output.length) { const grown = new Uint8Array(Math.min(config.maxBytes, Math.max(1, output.length * 2))); grown.set(output); output = grown; }
    output[offset++] = value;
  }
  function uint(value: number): void { do { const low = value % 128; value = Math.floor(value / 128); byte(low | (value ? 128 : 0)); } while (value); }
  const pool = new Map<string, number>();
  let expandedUnits = 0;
  function string(value: string, key: boolean): void {
    if ((expandedUnits += value.length) > config.maxBytes) limit();
    if (poolable(value.length)) {
      const id = pool.get(value);
      if (id !== undefined) {
        if (key) uint(id + 1);
        else { byte(8); uint(id); }
        return;
      }
      if (pool.size < POOL_LIMIT) pool.set(value, pool.size);
    }
    byte(key ? 0 : 5);
    uint(value.length); reserve(value.length);
    for (let i = 0; i < value.length; i++) {
      const unit = value.charCodeAt(i);
      if (unit < 128) { if (offset >= output.length) reserve(1); output[offset++] = unit; }
      else uint(unit);
    }
  }
  function write(item: unknown, depth: number): void {
    if (++count > config.maxValues || depth > config.maxDepth) limit();
    if (item === null) { byte(0); return; }
    if (item === false) { byte(1); return; }
    if (item === true) { byte(2); return; }
    if (typeof item === "number") {
      if (!Number.isFinite(item)) invalid("Binary numbers must be finite.");
      if (Number.isSafeInteger(item) && item >= 0) { byte(3); uint(item); return; }
      byte(4); const data = new Uint8Array(8); new DataView(data.buffer).setFloat64(0, item, true); for (const b of data) byte(b); return;
    }
    if (typeof item === "string") { string(item, false); return; }
    if (!item || typeof item !== "object" || !Array.isArray(item) && Object.getPrototypeOf(item) !== Object.prototype && Object.getPrototypeOf(item) !== null) invalid("Binary frames require plain finite data.");
    if (active.has(item)) invalid("Binary frames must be acyclic.");
    active.add(item);
    if (Array.isArray(item)) { if (item.length > config.maxValues - count || item.length > config.maxBytes - offset) limit(); const keys = Object.keys(item); if (keys.length !== item.length || keys.some((key, index) => key !== String(index))) invalid("Binary arrays must be dense and have no extra fields."); byte(6); uint(item.length); for (const child of item) write(child, depth + 1); }
    else {
      const keys = Object.keys(item).sort(); byte(9); uint(keys.length);
      for (const key of keys) { string(key, true); write((item as Record<string, unknown>)[key], depth + 1); }
    }
    active.delete(item);
  }
  write(value, 0); return output.slice(0, offset);
}
export function decodeKernelValue(bytes: Uint8Array, options?: ChunkCodecBudgets): unknown {
  return decodeValue(bytes, budgets(options), { values: 0, expandedUnits: 0 });
}
interface DecodeUsage { values: number; expandedUnits: number }
function decodeValue(bytes: Uint8Array, config: Required<ChunkCodecBudgets>, usage: DecodeUsage): unknown {
  if (!(bytes instanceof Uint8Array)) invalid("Expected binary frame."); if (bytes.byteLength > config.maxBytes) limit();
  let offset = 0;
  // Appended frames have independent dictionaries but consume one decode budget.
  const table: string[] = [], admitted = new Set<string>();
  function byte(): number { if (offset >= bytes.length) invalid("Truncated binary frame."); return bytes[offset++]!; }
  function uint(): number {
    let result = 0, scale = 1;
    for (let index = 0; index < 8; index++) { const b = byte(); result += (b & 127) * scale; if (!Number.isSafeInteger(result)) invalid("Oversized binary integer."); if (!(b & 128)) return result; scale *= 128; }
    return invalid("Oversized binary integer.");
  }
  function literal(length: number): string {
    if (length > bytes.length - offset) invalid("Truncated binary string.");
    if (length <= 64) {
      let result = "";
      for (let i = 0; i < length; i++) { const unit = bytes[offset]! < 128 ? bytes[offset++]! : uint(); if (unit > 65535) invalid("Invalid UTF-16 unit."); result += String.fromCharCode(unit); }
      return result;
    }
    const parts: string[] = []; let chars: number[] = [];
    for (let i = 0; i < length; i++) { const unit = bytes[offset]! < 128 ? bytes[offset++]! : uint(); if (unit > 65535) invalid("Invalid UTF-16 unit."); chars.push(unit); if (chars.length === 4096) { parts.push(String.fromCharCode(...chars)); chars = []; } }
    if (chars.length) parts.push(String.fromCharCode(...chars)); return parts.join("");
  }
  function string(shared: boolean): string {
    const length = uint();
    if ((usage.expandedUnits += length) > config.maxBytes) limit();
    const value = literal(length);
    // Repeated literal spellings (including old frames) cannot shift later IDs.
    if (shared && poolable(length) && table.length < POOL_LIMIT && !admitted.has(value)) {
      admitted.add(value);
      table.push(value);
    }
    return value;
  }
  function reference(id: number): string {
    if (id >= table.length) invalid("Unknown binary string reference.");
    const value = table[id]!;
    if ((usage.expandedUnits += value.length) > config.maxBytes) limit();
    return value;
  }
  function read(depth: number): unknown {
    if (++usage.values > config.maxValues || depth > config.maxDepth) limit();
    const tag = byte();
    if (tag === 0) return null; if (tag === 1) return false; if (tag === 2) return true; if (tag === 3) return uint();
    if (tag === 4) { if (offset + 8 > bytes.length) invalid("Truncated binary number."); const n = new DataView(bytes.buffer, bytes.byteOffset + offset, 8).getFloat64(0, true); offset += 8; if (!Number.isFinite(n)) invalid("Nonfinite binary number."); return n; }
    if (tag === 5) return string(true);
    if (tag === 6) { const length = uint(); if (length > config.maxValues - usage.values || length > bytes.length - offset) limit(); const result: unknown[] = []; for (let i = 0; i < length; i++) result.push(read(depth + 1)); return result; }
    if (tag === 8) return reference(uint());
    if (tag === 7 || tag === 9) {
      const length = uint(); if (length > config.maxValues - usage.values || length > bytes.length - offset) limit();
      const result: Record<string, unknown> = Object.create(null) as Record<string, unknown>;
      for (let i = 0; i < length; i++) {
        const ref = tag === 9 ? uint() : 0;
        const key = ref ? reference(ref - 1) : string(tag === 9);
        if (Object.prototype.hasOwnProperty.call(result, key)) invalid("Duplicate binary object key.");
        result[key] = read(depth + 1);
      }
      return result;
    }
    return invalid("Unknown binary value tag.");
  }
  const result = read(0); if (offset !== bytes.length) invalid("Trailing binary frame bytes."); return result;
}

const magic = [68, 79, 70, 50];
function frame(kind: number, value: unknown, options?: ChunkCodecBudgets): Uint8Array {
  const body = encodeKernelValue(value, options); if (body.length + 9 > budgets(options).maxBytes) limit(); const result = new Uint8Array(body.length + 9); result.set(magic); result[4] = kind; new DataView(result.buffer).setUint32(5, body.length, true); result.set(body, 9); return result;
}
function unframe(kind: number, bytes: Uint8Array, config: Required<ChunkCodecBudgets>, usage = { values: 0, expandedUnits: 0 }): unknown {
  if (bytes.length > config.maxBytes) limit();
  if (bytes.length < 9 || magic.some((b, i) => bytes[i] !== b) || bytes[4] !== kind || new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(5, true) !== bytes.length - 9) invalid("Invalid binary frame header.");
  return decodeValue(bytes.subarray(9), config, usage);
}
function persistedBudgets(options?: ChunkCodecBudgets): ChunkCodecBudgets {
  return options ? { ...PERSISTED_DATA_LIMITS, ...options } : PERSISTED_DATA_LIMITS;
}
/** Boundary validation is performed before persistence/transfer, never by the editing kernel. */
export function encodeChunkSnapshot(snapshot: KernelChunkSnapshot, options?: ChunkCodecBudgets): Uint8Array { const bytes = frame(1, snapshot, persistedBudgets(options)); parse(KernelChunkSnapshotShapeSchema, snapshot); return bytes; }
export function decodeChunkSnapshot(bytes: Uint8Array, options?: ChunkCodecBudgets): KernelChunkSnapshot { return parse(KernelChunkSnapshotShapeSchema, unframe(1, bytes, budgets(persistedBudgets(options)))); }
export function encodeOpLogFrame(operations: readonly OpEnvelope[], options?: ChunkCodecBudgets): Uint8Array { const bytes = frame(2, operations, options); parse(OpEnvelopeShapeSchema.array().max(1_000_000), operations); return bytes; }
/** Appended self-delimiting frames are decoded together without rewriting earlier deltas. */
export function decodeOpLogFrame(bytes: Uint8Array, options?: ChunkCodecBudgets): readonly OpEnvelope[] {
  const config = budgets(options), usage = { values: 0, expandedUnits: 0 };
  if (bytes.byteLength > config.maxBytes) limit();
  const result: OpEnvelope[] = [], schema = OpEnvelopeShapeSchema.array().max(config.maxValues);
  let offset = 0;
  while (offset < bytes.length) {
    if (offset + 9 > bytes.length) invalid("Truncated operation frame.");
    const length = new DataView(bytes.buffer, bytes.byteOffset + offset, 9).getUint32(5, true) + 9;
    if (offset + length > bytes.length) invalid("Truncated operation frame.");
    for (const op of parse(schema, unframe(2, bytes.subarray(offset, offset + length), config, usage))) result.push(op);
    offset += length;
  }
  return result;
}
function readJson<T>(schema: z.ZodType<T>, bytes: Uint8Array, options?: ChunkCodecBudgets): T {
  if (bytes.length > budgets(options).maxBytes) limit(); let value: unknown; try { value = JSON.parse(decodeText(bytes)); } catch { return invalid("Invalid package JSON."); }
  validateKernelValue(value, options, true); return parse(schema, value);
}
function writeJson<T>(schema: z.ZodType<T>, value: T, options?: ChunkCodecBudgets): Uint8Array { validateKernelValue(value, options); const result = encode(JSON.stringify(parse(schema, value))); if (result.length > budgets(options).maxBytes) limit(); return result; }
export function encodeChunkManifest(manifest: ChunkManifest, options?: ChunkCodecBudgets): Uint8Array { return writeJson(ChunkManifestSchema, manifest, options); }
export function decodeChunkManifest(bytes: Uint8Array, options?: ChunkCodecBudgets): ChunkManifest { return readJson(ChunkManifestSchema, bytes, options); }
export function encodeStyleTokens(tokens: ChunkStyleTokens, options?: ChunkCodecBudgets): Uint8Array { return writeJson(StyleTokensShapeSchema, tokens, persistedBudgets(options)); }
export function decodeStyleTokens(bytes: Uint8Array, options?: ChunkCodecBudgets): ChunkStyleTokens { return readJson(StyleTokensShapeSchema, bytes, persistedBudgets(options)); }
export function encodeSuggestionOverlay(overlay: z.infer<typeof SuggestionOverlaySchema>, options?: ChunkCodecBudgets): Uint8Array { return writeJson(SuggestionOverlaySchema, overlay, options); }
export function decodeSuggestionOverlay(bytes: Uint8Array, options?: ChunkCodecBudgets): z.infer<typeof SuggestionOverlaySchema> { return readJson(SuggestionOverlaySchema, bytes, options); }
/** Theme CSS remains inert data; media are CAS pointers on content, never arbitrary CSS URLs. */
export function encodeThemeCss(text: string, options?: ChunkCodecBudgets): Uint8Array {
  const bytes = encode(text), config = budgets(options); if (bytes.length > config.maxBytes) limit();
  let ast: ReturnType<typeof parseCss>; try { ast = parseCss(text, { positions: false, parseCustomProperty: true, onParseError: () => invalid("Invalid theme CSS.") }); } catch { return invalid("Invalid theme CSS."); }
  let depth = 0, count = 0;
  walk(ast, {
    enter(node: CssNode) {
      if (++depth > config.maxDepth || ++count > config.maxValues) limit();
      if (node.type === "Raw" || node.type === "Url" || node.type === "Atrule" && !["media", "supports", "layer"].includes(ident.decode(node.name).toLowerCase()) || node.type === "Function" && ["expression", "url", "image-set", "-webkit-image-set", "src"].includes(ident.decode(node.name).toLowerCase()) || node.type === "Declaration" && ["behavior", "-moz-binding"].includes(ident.decode(node.property).toLowerCase())) invalid("Theme CSS contains executable or external resource content.");
    }, leave() { depth--; },
  }); return bytes;
}
export function decodeThemeCss(bytes: Uint8Array, options?: ChunkCodecBudgets): string { if (bytes.length > budgets(options).maxBytes) limit(); const text = decodeText(bytes); encodeThemeCss(text, options); return text; }

const MAX_MANIFEST_BYTES = budgets().maxBytes;
/** Private store state was validated at construction/write and changed only by
 * typed store operations. Serialization retains the byte boundary, not another
 * full schema walk over the same index. */
export function serializeOwnedManifest(manifest: ChunkManifest): Uint8Array {
  const json = JSON.stringify(manifest);
  if (json.length > MAX_MANIFEST_BYTES) limit();
  const bytes = encode(json);
  if (bytes.length > MAX_MANIFEST_BYTES) limit();
  return bytes;
}
