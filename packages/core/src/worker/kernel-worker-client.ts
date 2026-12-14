import { DocumentError } from "../errors.js";
import { DocumentErrorCodeSchema } from "../contracts/events.js";
import type { KernelEngine, KernelCodecKind } from "../kernel/types.js";
import { createKernelEngine } from "./kernel-engine-ts.js";
import type { KernelEngineOptions } from "./kernel-engine-ts.js";
import { DOFFI_KERNEL_PROTOCOL, consumeKernelInputBudget, markKernelInputBudget, checkKernelMessage, kernelTransportConfig, prepareKernelMessage, parseKernelResponse } from "./protocol.js";
import type { KernelExecution, KernelMessageEndpoint, KernelMethod, KernelRpcMethod, KernelTransportOptions } from "./protocol.js";

const runtime = globalThis as unknown as {
  Worker?: new (url: string | { toString(): string }) => KernelMessageEndpoint;
  setTimeout(callback: () => void, delay: number): unknown;
  clearTimeout(timer: unknown): void;
};
// URL is an isomorphic standard primitive. This private declaration needs no DOM lib.
declare const URL: new (url: string, base: string) => { readonly href: string };
declare global { interface ImportMeta { url: string } }
export interface KernelClientOptions extends Partial<KernelEngineOptions>, KernelTransportOptions {
  readonly workerUrl?: string;
  readonly createWorker?: () => KernelMessageEndpoint;
  readonly inlineFallback?: boolean;
}
export interface KernelClient extends KernelEngine {
  /** Execution controls are local capabilities and never enter the RPC payload. */
  request<Method extends KernelMethod>(method: Method, args: Parameters<KernelEngine[Method]>, execution?: KernelExecution): ReturnType<KernelEngine[Method]>;
}
/** Classic worker default is a static public package URL; hosts may override it. */
export const DEFAULT_KERNEL_WORKER_URL = "./kernel-worker.js";
/** The query keeps Vite library builds from embedding a data: Worker blocked
 * by a host's worker-src 'self' policy. Native static servers may ignore it. */
export function resolveDefaultKernelWorkerUrl(): string { return new URL("./kernel-worker.js?no-inline", import.meta.url).href; }
export function createKernelClient(options: KernelClientOptions = {}): KernelClient {
  const config = kernelTransportConfig({ ...(options.maxMessageBytes === undefined ? {} : { maxMessageBytes: options.maxMessageBytes }), ...(options.maxMessageDepth === undefined ? {} : { maxMessageDepth: options.maxMessageDepth }), ...(options.maxPendingRequests === undefined ? {} : { maxPendingRequests: options.maxPendingRequests }), ...(options.requestTimeoutMs === undefined ? {} : { requestTimeoutMs: options.requestTimeoutMs }) });
  const actor = { actorId: options.actorId ?? "kernel", ...(options.actorKind === undefined ? {} : { actorKind: options.actorKind }), ...(options.allowDirectCommit === undefined ? {} : { allowDirectCommit: options.allowDirectCommit }), ...(options.codecKind === undefined ? {} : { codecKind: options.codecKind }), ...(options.initialSequence === undefined ? {} : { initialSequence: options.initialSequence }), ...(options.initialClock === undefined ? {} : { initialClock: options.initialClock }) };
  const codecKind: KernelCodecKind = options.codecKind ?? "ts-pure";
  if (options.inlineFallback) {
    const engine = createKernelEngine({ ...actor, ...(options.wasmFactory ? { wasmFactory: options.wasmFactory } : {}) });
    const request = async (method: KernelMethod, args: readonly unknown[], execution: KernelExecution = {}): Promise<unknown> => {
      if (execution.signal?.aborted) throw new DocumentError("OperationCancelled", "Kernel request was cancelled.");
      checkKernelMessage(args, config);
      const timeout = execution.timeoutMs ?? config.requestTimeoutMs;
      if (!Number.isSafeInteger(timeout) || timeout < 1 || timeout > 2_147_483_647) throw new DocumentError("InvalidOperation", "Invalid kernel request timeout.");
      return new Promise((resolve, reject) => {
        let finished = false;
        const cleanup = (): void => { runtime.clearTimeout(timer); execution.signal?.removeEventListener("abort", cancel); };
        const cancel = (): void => { if (finished) return; finished = true; cleanup(); reject(new DocumentError("OperationCancelled", "Kernel request was cancelled or timed out.")); };
        const timer = runtime.setTimeout(cancel, timeout); execution.signal?.addEventListener("abort", cancel, { once: true });
        void Promise.resolve().then(async () => {
          if (finished) return;
          try {
            const callable = engine[method] as (...args: readonly unknown[]) => Promise<unknown>;
            if (method === "applyLocalOps" && engine.codecKind === "ts-pure") markKernelInputBudget(args[0]);
            let work: Promise<unknown>;
            try { work = callable.call(engine, ...args); }
            finally { if (method === "applyLocalOps") consumeKernelInputBudget(args[0]); }
            const value = await work;
            if (!finished) { checkKernelMessage(value, config); finished = true; cleanup(); resolve(value); }
          } catch (error) { if (!finished) { finished = true; cleanup(); reject(error); } }
        });
      });
    };
    return wrap(codecKind, request) as KernelClient;
  }
  if (options.wasmFactory) throw new DocumentError("InvalidOperation", "Worker kernels cannot receive a factory closure; inject the implementation in the worker host.");
  const endpoint = options.createWorker?.() ?? (runtime.Worker ? new runtime.Worker(options.workerUrl ?? resolveDefaultKernelWorkerUrl()) : undefined);
  if (!endpoint) throw new DocumentError("UnsupportedFeature", "No Worker is available; provide createWorker or inlineFallback.");
  let nextId = 0, disposed = false;
  const pending = new Map<number, { resolve(value: unknown): void; reject(error: unknown): void; cleanup(): void }>();
  const onMessage = (event: { readonly data: unknown }): void => {
    let response;
    try { response = parseKernelResponse(event.data, config); } catch { return; }
    const task = pending.get(response.requestId); if (!task) return;
    pending.delete(response.requestId); task.cleanup();
    if (response.error) { const parsed = DocumentErrorCodeSchema.safeParse(response.error.code); task.reject(new DocumentError(parsed.success ? parsed.data : "InvalidOperation", response.error.message)); }
    else task.resolve(response.value);
  };
  endpoint.addEventListener("message", onMessage);
  const send = (method: KernelRpcMethod, args: readonly unknown[], execution: KernelExecution = {}): Promise<unknown> => {
    if (disposed) return Promise.reject(new DocumentError("InvalidOperation", "Kernel client is disposed."));
    if (execution.signal?.aborted) return Promise.reject(new DocumentError("OperationCancelled", "Kernel request was cancelled."));
    if (pending.size >= config.maxPendingRequests) return Promise.reject(new DocumentError("ResourceLimitExceeded", "Kernel pending request limit exceeded."));
    const timeout = execution.timeoutMs ?? config.requestTimeoutMs;
    if (!Number.isSafeInteger(timeout) || timeout < 1 || timeout > 2_147_483_647) return Promise.reject(new DocumentError("InvalidOperation", "Invalid kernel request timeout."));
    const requestId = ++nextId, message = { protocol: DOFFI_KERNEL_PROTOCOL, kind: "request", requestId, method, args };
    let prepared;
    try { prepared = prepareKernelMessage(message, config); } catch (error) { return Promise.reject(error); }
    return new Promise((resolve, reject) => {
      const cancel = (): void => {
        const task = pending.get(requestId); if (!task) return;
        pending.delete(requestId); task.cleanup();
        endpoint.postMessage({ protocol: DOFFI_KERNEL_PROTOCOL, kind: "cancel", requestId });
        reject(new DocumentError("OperationCancelled", "Kernel request was cancelled or timed out."));
      };
      const timer = runtime.setTimeout(cancel, timeout);
      const cleanup = (): void => { runtime.clearTimeout(timer); execution.signal?.removeEventListener("abort", cancel); };
      pending.set(requestId, { resolve, reject, cleanup }); execution.signal?.addEventListener("abort", cancel, { once: true });
      try { endpoint.postMessage(prepared.message, prepared.transferables); } catch (error) { pending.delete(requestId); cleanup(); reject(error); }
    });
  };
  let initializationComplete = false;
  const initialized = send("initialize", [actor]).then(value => { initializationComplete = true; return value; });
  // Preserve a rejection for the first public request without an unhandled promise.
  void initialized.catch(() => undefined);
  const request = async (method: KernelMethod, args: readonly unknown[], execution: KernelExecution = {}): Promise<unknown> => {
    if (method === "dispose") {
      try { return initializationComplete ? await send(method, args, execution) : undefined; }
      finally {
        disposed = true; endpoint.removeEventListener("message", onMessage); endpoint.terminate?.();
        for (const task of pending.values()) { task.cleanup(); task.reject(new DocumentError("OperationCancelled", "Kernel client was disposed.")); } pending.clear();
      }
    }
    const timeout = execution.timeoutMs ?? config.requestTimeoutMs;
    if (!Number.isSafeInteger(timeout) || timeout < 1 || timeout > 2_147_483_647) throw new DocumentError("InvalidOperation", "Invalid kernel request timeout.");
    if (execution.signal?.aborted) throw new DocumentError("OperationCancelled", "Kernel request was cancelled.");
    const started = Date.now();
    await new Promise<void>((resolve, reject) => {
      let finished = false;
      const cleanup = (): void => { runtime.clearTimeout(timer); execution.signal?.removeEventListener("abort", cancel); };
      const cancel = (): void => { if (finished) return; finished = true; cleanup(); reject(new DocumentError("OperationCancelled", "Kernel request was cancelled or timed out during initialization.")); };
      const timer = runtime.setTimeout(cancel, timeout); execution.signal?.addEventListener("abort", cancel, { once: true });
      void initialized.then(() => { if (!finished) { finished = true; cleanup(); resolve(); } }, error => { if (!finished) { finished = true; cleanup(); reject(error); } });
    });
    const remaining = timeout - (Date.now() - started);
    if (remaining < 1) throw new DocumentError("OperationCancelled", "Kernel request timed out during initialization.");
    return send(method, args, { ...execution, timeoutMs: remaining });
  };
  return wrap(codecKind, request) as KernelClient;
}
function wrap(codecKind: KernelCodecKind, request: (method: KernelMethod, args: readonly unknown[], execution?: KernelExecution) => Promise<unknown>): unknown {
  return { codecKind, request,
    releaseChunk: (id: string) => request("releaseChunk", [id]),
    registerChunk: (id: string) => request("registerChunk", [id]),
    openPackage: (bytes: Uint8Array) => request("openPackage", [bytes]), loadChunk: (id: string, bytes: Uint8Array) => request("loadChunk", [id, bytes]),
    readOutline: () => request("readOutline", []), querySemanticSlice: (query: unknown) => request("querySemanticSlice", [query]),
    applyLocalOps: (ops: unknown) => request("applyLocalOps", [ops]), applyRemoteFrame: (bytes: Uint8Array) => request("applyRemoteFrame", [bytes]),
    manageSuggestionBranch: (command: unknown) => request("manageSuggestionBranch", [command]), revertAgentRun: (id: string) => request("revertAgentRun", [id]),
    projectViewport: (query: unknown) => request("projectViewport", [query]), exportChunkSnapshot: (id: string) => request("exportChunkSnapshot", [id]),
    compact: (options?: unknown) => request("compact", options === undefined ? [] : [options]), dispose: () => request("dispose", []),
  };
}
