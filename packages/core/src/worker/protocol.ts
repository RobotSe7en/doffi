import { DocumentError } from "../errors.js";
import type { KernelEngine, SemanticSliceResult } from "../kernel/types.js";

export const DOFFI_KERNEL_PROTOCOL = "doffi/kernel/2";
export type KernelMethod = Exclude<keyof KernelEngine, "codecKind">;
export type KernelRpcMethod = KernelMethod | "initialize";
export const KERNEL_METHODS: readonly KernelRpcMethod[] = ["initialize", "openPackage", "loadChunk", "readOutline", "querySemanticSlice", "applyLocalOps", "applyRemoteFrame", "manageSuggestionBranch", "revertAgentRun", "projectViewport", "exportChunkSnapshot", "compact", "dispose"];
export interface KernelMessageEndpoint {
  postMessage(message: unknown, transferables?: readonly ArrayBuffer[]): void;
  addEventListener(type: "message", listener: (event: { readonly data: unknown }) => void): void;
  removeEventListener(type: "message", listener: (event: { readonly data: unknown }) => void): void;
  terminate?(): void;
}
export interface KernelAbortSignal {
  readonly aborted: boolean;
  addEventListener(type: "abort", listener: () => void, options?: { readonly once?: boolean }): void;
  removeEventListener(type: "abort", listener: () => void): void;
}
export interface KernelExecution { readonly signal?: KernelAbortSignal; readonly timeoutMs?: number }
export interface KernelTransportOptions { readonly maxMessageBytes?: number; readonly maxMessageDepth?: number; readonly maxPendingRequests?: number; readonly requestTimeoutMs?: number }
export interface KernelTransportConfig { readonly maxMessageBytes: number; readonly maxMessageDepth: number; readonly maxPendingRequests: number; readonly requestTimeoutMs: number }
export interface KernelRpcRequest { readonly protocol: typeof DOFFI_KERNEL_PROTOCOL; readonly kind: "request"; readonly requestId: number; readonly method: KernelRpcMethod; readonly args: readonly unknown[] }
export interface KernelRpcCancel { readonly protocol: typeof DOFFI_KERNEL_PROTOCOL; readonly kind: "cancel"; readonly requestId: number }
export interface KernelRpcResponse { readonly protocol: typeof DOFFI_KERNEL_PROTOCOL; readonly kind: "response"; readonly requestId: number; readonly value?: unknown; readonly error?: { readonly code: string; readonly message: string } }
export function kernelTransportConfig(input: KernelTransportOptions = {}): KernelTransportConfig {
  if (!plain(input) || !only(input, ["maxMessageBytes", "maxMessageDepth", "maxPendingRequests", "requestTimeoutMs"])) invalidKernelMessage("Invalid kernel transport options.");
  const config = { maxMessageBytes: 32 * 1024 * 1024, maxMessageDepth: 64, maxPendingRequests: 32, requestTimeoutMs: 60_000, ...input };
  if (!Object.values(config).every(value => Number.isSafeInteger(value) && value > 0) || config.requestTimeoutMs > 2_147_483_647) invalidKernelMessage("Kernel budgets must be positive safe integers.");
  return config;
}
export function plain(value: unknown): value is Record<string, unknown> { return value !== null && typeof value === "object" && !Array.isArray(value) && (Object.getPrototypeOf(value) === Object.prototype || Object.getPrototypeOf(value) === null); }
function only(value: object, keys: readonly string[]): boolean { return Object.keys(value).every(key => keys.includes(key)); }
export function invalidKernelMessage(message: string): never { throw new DocumentError("InvalidOperation", message); }
/** Iterative budget check precedes schema parsing. Binary buffers transfer without cloning. */
export function checkKernelMessage(value: unknown, config: KernelTransportConfig): void {
  const values: unknown[] = [value], depths = [0], active = new Set<object>(); let bytes = 0;
  while (values.length) {
    const item = values.pop(), depth = depths.pop()!;
    if (depth < 0) { active.delete(item as object); continue; }
    bytes += typeof item === "string" ? item.length * 6 + 2 : 16;
    if (depth > config.maxMessageDepth || bytes > config.maxMessageBytes) throw new DocumentError("ResourceLimitExceeded", "Kernel message exceeds its budget.");
    if (item === undefined || item === null || typeof item === "string" || typeof item === "boolean" || typeof item === "number" && Number.isFinite(item)) continue;
    if (item instanceof Uint8Array || item instanceof ArrayBuffer) {
      if (!(item instanceof ArrayBuffer) && !(item.buffer instanceof ArrayBuffer)) invalidKernelMessage("Binary frames require an owned ArrayBuffer.");
      bytes += item.byteLength;
      if (bytes > config.maxMessageBytes) throw new DocumentError("ResourceLimitExceeded", "Kernel binary frame exceeds its budget.");
      continue;
    }
    if (!Array.isArray(item) && !plain(item)) invalidKernelMessage("Kernel messages require finite plain data.");
    if (Array.isArray(item) && item.length > (config.maxMessageBytes - bytes) / 16) throw new DocumentError("ResourceLimitExceeded", "Kernel array exceeds its message budget.");
    if (active.has(item as object)) invalidKernelMessage("Kernel messages must be acyclic.");
    active.add(item as object); values.push(item); depths.push(-1);
    const keys = Object.keys(item as object);
    if (Array.isArray(item) && (keys.length !== item.length || keys.some((key, index) => key !== String(index)))) invalidKernelMessage("Kernel arrays must be dense and have no extra fields.");
    for (const key of keys) {
      bytes += key.length * 6 + 3;
      if (bytes > config.maxMessageBytes) throw new DocumentError("ResourceLimitExceeded", "Kernel message exceeds its budget.");
      values.push((item as Record<string, unknown>)[key]); depths.push(depth + 1);
    }
  }
}
// One-use ownership tag: only the immediate receiving boundary may transfer its
// completed budget check. It is consumed before any engine work or async yield.
const checkedInputs = new WeakSet<object>();
export function markKernelInputBudget(value: unknown): void { if (value && typeof value === "object") checkedInputs.add(value); }
export function consumeKernelInputBudget(value: unknown): boolean { return !!value && typeof value === "object" && checkedInputs.delete(value); }
// Only the built-in inline engine uses this copier. Its source is a projection
// of already validated kernel data, with no async yield or host access before
// copying. Count the same transport bytes/depth while detaching every object.
const checkedOutputs = new WeakMap<object, KernelTransportConfig>();
export function copyKernelSemanticSlice(source: SemanticSliceResult, config: KernelTransportConfig): SemanticSliceResult {
  let bytes = 0;
  const check = (depth: number): void => { if (depth > config.maxMessageDepth || bytes > config.maxMessageBytes) throw new DocumentError("ResourceLimitExceeded", "Kernel message exceeds its budget."); };
  const copy = (item: unknown, depth: number): unknown => {
    bytes += typeof item === "string" ? item.length * 6 + 2 : 16; check(depth);
    if (item === undefined || item === null || typeof item === "string" || typeof item === "boolean" || typeof item === "number" && Number.isFinite(item)) return item;
    if (!item || typeof item !== "object") invalidKernelMessage("Kernel messages require finite plain data.");
    const array = Array.isArray(item);
    if (array && item.length > (config.maxMessageBytes - bytes) / 16) throw new DocumentError("ResourceLimitExceeded", "Kernel array exceeds its message budget.");
    const keys = Object.keys(item), result: Record<string, unknown> | unknown[] = array ? new Array(item.length) : Object.create(null) as Record<string, unknown>;
    if (array && (keys.length !== item.length || keys.some((key, index) => key !== String(index)))) invalidKernelMessage("Kernel arrays must be dense and have no extra fields.");
    for (const key of keys) { bytes += key.length * 6 + 3; check(depth); if (!array) (result as Record<string, unknown>)[key] = undefined; }
    // Match the validator's reverse DFS budget order, preserving source key
    // insertion order in the owned result (including CSS register order).
    for (let index = keys.length - 1; index >= 0; index--) { const key = keys[index]!; (result as Record<string, unknown>)[key] = copy((item as Record<string, unknown>)[key], depth + 1); }
    return result;
  };
  const result = copy(source, 0) as SemanticSliceResult;
  if (result && typeof result === "object") checkedOutputs.set(result, config);
  return result;
}
export function consumeKernelOutputBudget(value: unknown, config: KernelTransportConfig): boolean {
  if (!value || typeof value !== "object") return false;
  const checked = checkedOutputs.get(value); checkedOutputs.delete(value); return checked === config;
}
export function parseKernelRequest(value: unknown, config: KernelTransportConfig): KernelRpcRequest | KernelRpcCancel {
  checkKernelMessage(value, config);
  if (!plain(value) || value.protocol !== DOFFI_KERNEL_PROTOCOL || !Number.isSafeInteger(value.requestId) || (value.requestId as number) < 1) invalidKernelMessage("Invalid kernel request identity.");
  if (value.kind === "cancel" && only(value, ["protocol", "kind", "requestId"])) return value as unknown as KernelRpcCancel;
  if (value.kind !== "request" || !only(value, ["protocol", "kind", "requestId", "method", "args"]) || !KERNEL_METHODS.includes(value.method as KernelRpcMethod) || !Array.isArray(value.args)) invalidKernelMessage("Invalid kernel request.");
  return value as unknown as KernelRpcRequest;
}
export function parseKernelResponse(value: unknown, config: KernelTransportConfig): KernelRpcResponse {
  checkKernelMessage(value, config);
  if (!plain(value) || value.protocol !== DOFFI_KERNEL_PROTOCOL || value.kind !== "response" || !Number.isSafeInteger(value.requestId) || (value.requestId as number) < 1 || !only(value, ["protocol", "kind", "requestId", "value", "error"])) invalidKernelMessage("Invalid kernel response.");
  if (value.error !== undefined && (!plain(value.error) || !only(value.error, ["code", "message"]) || typeof value.error.code !== "string" || typeof value.error.message !== "string" || value.error.message.length > 256 || "value" in value)) invalidKernelMessage("Invalid kernel response error.");
  return value as unknown as KernelRpcResponse;
}
export function kernelTransferables(value: unknown): ArrayBuffer[] {
  const result = new Set<ArrayBuffer>(), stack = [value], seen = new Set<object>();
  while (stack.length) {
    const item = stack.pop();
    if (item instanceof ArrayBuffer) { result.add(item); continue; }
    if (item instanceof Uint8Array) { if (!(item.buffer instanceof ArrayBuffer)) invalidKernelMessage("Binary frames require an owned ArrayBuffer."); result.add(item.buffer); continue; }
    if (item && typeof item === "object" && !seen.has(item)) { seen.add(item); for (const child of Object.values(item)) stack.push(child); }
  }
  return [...result];
}
/** Full owned frames transfer as-is; partial views get an exact private buffer,
 * preventing detached unrelated bytes from crossing the host boundary. */
export function prepareKernelMessage(value: unknown, config: KernelTransportConfig): { readonly message: unknown; readonly transferables: ArrayBuffer[] } {
  checkKernelMessage(value, config);
  const transferables = new Set<ArrayBuffer>();
  function normalize(item: unknown): unknown {
    if (item instanceof Uint8Array) { const owned = item.byteOffset === 0 && item.byteLength === item.buffer.byteLength ? item : new Uint8Array(item); transferables.add(owned.buffer as ArrayBuffer); return owned; }
    if (item instanceof ArrayBuffer) { transferables.add(item); return item; }
    if (!item || typeof item !== "object" || item instanceof ArrayBuffer) return item;
    let result = item;
    for (const key of Object.keys(item)) {
      const original = (item as Record<string, unknown>)[key], child = normalize(original);
      if (child === original) continue;
      if (result === item) result = Array.isArray(item) ? [...item] : { ...item };
      (result as Record<string, unknown>)[key] = child;
    }
    return result;
  }
  const message = normalize(value);
  return { message, transferables: [...transferables] };
}
