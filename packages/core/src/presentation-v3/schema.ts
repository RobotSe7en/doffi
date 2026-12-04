import { z } from "zod";
import { DocumentError } from "../errors.js";
import { validateKernelValue } from "../chunk-package/kernel-value.js";
import { ChunkIdSchema } from "../chunk-package/schema.js";
import type { PresentationSharedData, PresentationSourceNode } from "./types.js";
const own = (value: object, key: string): boolean => Object.prototype.hasOwnProperty.call(value, key);
const plain = (value: unknown): value is Record<string, unknown> => !!value && typeof value === "object" && !Array.isArray(value) && (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null);
const id = (value: unknown): value is string => typeof value === "string" && value.length > 0 && value.length <= 1024;
/** Single traversal; z.custom retains the already bounded opaque data identity. */
export function validatePresentationSharedData(value: unknown): asserts value is PresentationSharedData {
  validateKernelValue(value);
  if (!plain(value) || Object.keys(value).some(k => !["metadata", "shell", "slides", "stylePaths", "assets", "collaboration", "catalogOperations", "nativeResiduals"].includes(k)) || !plain(value.metadata) || !plain(value.metadata.presentation) || !Array.isArray(value.slides) || !value.slides.length || !Array.isArray(value.stylePaths) || !value.stylePaths.every(id) || !plain(value.assets)) throw new DocumentError("InvalidDocument", "Invalid presentation shared semantics.");
  const chunks = new Set<string>(), slides = new Set<string>();
  for (const entry of value.slides) {
    if (!plain(entry) || Object.keys(entry).some(k => !["chunkId", "slideId", "rootNodeId", "position", "slide", "deleted"].includes(k)) || !ChunkIdSchema.safeParse(entry.chunkId).success || !id(entry.slideId) || !id(entry.rootNodeId) || !presentationPositionValid(entry.position) || !plain(entry.slide) || entry.slide.slideId !== entry.slideId || entry.slide.rootNodeId !== entry.rootNodeId || entry.deleted !== undefined && typeof entry.deleted !== "boolean" || chunks.has(String(entry.chunkId)) || slides.has(entry.slideId)) throw new DocumentError("InvalidDocument", "Invalid slide index.");
    chunks.add(String(entry.chunkId)); slides.add(entry.slideId);
  }
  for (const [path, ref] of Object.entries(value.assets)) if (!plain(ref) || ref.path !== path || !/^[a-f0-9]{64}$/.test(String(ref.sha256)) || !id(ref.mimeType) || !Number.isSafeInteger(ref.byteLength) || Number(ref.byteLength) < 0 || !path || path.includes("..") || path.startsWith("/") || ref.posterSha256 !== undefined && !/^[a-f0-9]{64}$/.test(String(ref.posterSha256))) throw new DocumentError("InvalidDocument", "Invalid presentation CAS pointer.");
  const source = (node: unknown): void => {
    if (!plain(node)) throw new DocumentError("InvalidDocument", "Invalid presentation source node.");
    if (node.kind === "text" && typeof node.text === "string" && Object.keys(node).every(k => k === "kind" || k === "text")) return;
    if (node.kind === "slide-slot" && chunks.has(String(node.chunkId)) && Object.keys(node).every(k => k === "kind" || k === "chunkId")) return;
    if (node.kind !== "element" || !/^[a-z][a-z0-9:-]*$/.test(String(node.tagName)) || !plain(node.attributes) || !Object.values(node.attributes).every(v => typeof v === "string") || !Array.isArray(node.children) || Object.keys(node).some(k => !["kind", "tagName", "attributes", "children"].includes(k))) throw new DocumentError("InvalidDocument", "Invalid presentation source element.");
    for (const child of node.children) source(child);
  };
  source(value.shell);
  if (value.collaboration !== undefined) {
    if (!plain(value.collaboration)) throw new DocumentError("InvalidDocument", "Invalid collaboration index.");
    for (const key of ["branchChunks", "agentRunChunks"]) {
      const map = value.collaboration[key];
      if (!plain(map) || Object.values(map).some(ids => !Array.isArray(ids) || !ids.every(chunk => typeof chunk === "string" && chunks.has(chunk)))) throw new DocumentError("InvalidDocument", "Invalid collaboration chunk index.");
    }
    if (Object.keys(value.collaboration).some(k => !own({ branchChunks: true, agentRunChunks: true }, k))) throw new DocumentError("InvalidDocument", "Unknown collaboration field.");
  }
}
export const PresentationSharedDataSchema = z.custom<PresentationSharedData>(value => { try { validatePresentationSharedData(value); return true; } catch { return false; } });
export function presentationPositionValid(value: unknown): value is string { return typeof value === "string" && value.length > 0 && value.length <= 4096 && /^[!-~]+$/.test(value) && !value.endsWith("!"); }
/** Dense ASCII 33..126 lexicographic keys. The minimal digit is never terminal. */
export function presentationPositionBetween(lower?: string, upper?: string): string {
  if (lower !== undefined && !presentationPositionValid(lower) || upper !== undefined && !presentationPositionValid(upper) || lower !== undefined && upper !== undefined && lower >= upper) throw new DocumentError("InvalidOperation", "Invalid fractional-order bounds.");
  let prefix = "", a = lower ?? "", b = upper;
  for (let i = 0; i < 4096; i++) {
    const lo = a.length ? a.charCodeAt(0) : 33, hi = b === undefined ? 127 : b.length ? b.charCodeAt(0) : 33;
    if (lo === hi) { prefix += String.fromCharCode(lo); a = a.slice(1); b = b?.slice(1); continue; }
    if (hi - lo > 1) return prefix + String.fromCharCode(Math.floor((lo + hi) / 2));
    prefix += String.fromCharCode(lo); a = a.slice(1); b = undefined;
  }
  throw new DocumentError("ResourceLimitExceeded", "Fractional-order key exceeds its bound.");
}
export function presentationSourceValue(value: unknown): PresentationSourceNode { return value as PresentationSourceNode; }
