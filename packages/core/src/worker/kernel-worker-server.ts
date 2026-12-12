import { DocumentError } from "../errors.js";
import type { KernelEngine } from "../kernel/types.js";
import { createKernelEngine } from "./kernel-engine-ts.js";
import { DOFFI_KERNEL_PROTOCOL, consumeKernelInputBudget, markKernelInputBudget, invalidKernelMessage, kernelTransportConfig, prepareKernelMessage, parseKernelRequest, plain } from "./protocol.js";
import type { KernelMessageEndpoint, KernelRpcRequest, KernelTransportOptions } from "./protocol.js";

export interface KernelWorkerServer { readonly disposed: boolean; dispose(): void }
export function createKernelWorkerServer(endpoint: KernelMessageEndpoint, suppliedEngine?: KernelEngine, options: KernelTransportOptions = {}): KernelWorkerServer {
  const config = kernelTransportConfig(options), active = new Map<number, { cancelled: boolean }>();
  let engine = suppliedEngine, disposed = false, configured = false;
  function respond(requestId: number, body: { value: unknown } | { error: { code: string; message: string } }): void {
    const message = { protocol: DOFFI_KERNEL_PROTOCOL, kind: "response", requestId, ...body };
    const prepared = prepareKernelMessage(message, config); endpoint.postMessage(prepared.message, prepared.transferables);
  }
  async function execute(request: KernelRpcRequest): Promise<unknown> {
    if (request.method === "initialize") {
      if (configured || request.args.length !== 1 || !plain(request.args[0]) || Object.keys(request.args[0]).some(key => !["actorId", "actorKind", "allowDirectCommit", "codecKind", "initialSequence", "initialClock"].includes(key))) invalidKernelMessage("Kernel can only be initialized once with actor options.");
      const input = request.args[0];
      if (typeof input.actorId !== "string" || !input.actorId || input.actorId.length > 1024 || input.actorKind !== undefined && !["human", "agent", "system"].includes(input.actorKind as string) || input.allowDirectCommit !== undefined && typeof input.allowDirectCommit !== "boolean") invalidKernelMessage("Invalid kernel actor options.");
      for (const key of ["initialSequence", "initialClock"]) if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || (input[key] as number) < 0)) invalidKernelMessage("Kernel actor high-water marks must be nonnegative safe integers.");
      if (engine && engine.codecKind !== (input.codecKind ?? "ts-pure")) throw new DocumentError("UnsupportedFeature", "The injected Worker engine uses a different codec kind.");
      if (!engine) engine = createKernelEngine(input as unknown as Parameters<typeof createKernelEngine>[0]);
      configured = true; return undefined;
    }
    if (!engine) engine = createKernelEngine();
    configured = true;
    const counts: Record<string, readonly number[]> = { openPackage: [1], registerChunk: [1], releaseChunk: [1], loadChunk: [2], readOutline: [0], querySemanticSlice: [1], applyLocalOps: [1], applyRemoteFrame: [1], manageSuggestionBranch: [1], revertAgentRun: [1], projectViewport: [1], exportChunkSnapshot: [1], compact: [0, 1], dispose: [0] };
    if (!counts[request.method]!.includes(request.args.length)) invalidKernelMessage("Invalid kernel method argument count.");
    const binaryAt = request.method === "loadChunk" ? 1 : request.method === "openPackage" || request.method === "applyRemoteFrame" ? 0 : -1;
    if (binaryAt >= 0 && !(request.args[binaryAt] instanceof Uint8Array)) invalidKernelMessage("Kernel binary method requires Uint8Array.");
    if ((request.method === "registerChunk" || request.method === "releaseChunk" || request.method === "loadChunk" || request.method === "exportChunkSnapshot" || request.method === "revertAgentRun") && typeof request.args[0] !== "string") invalidKernelMessage("Kernel identity must be a string.");
    const callable = engine[request.method] as (...args: readonly unknown[]) => Promise<unknown>;
    if (request.method === "applyLocalOps" && engine.codecKind === "ts-pure") markKernelInputBudget(request.args[0]);
    try { return callable.call(engine, ...request.args); }
    finally { if (request.method === "applyLocalOps") consumeKernelInputBudget(request.args[0]); }
  }
  const onMessage = (event: { readonly data: unknown }): void => {
    if (disposed) return;
    let request;
    try { request = parseKernelRequest(event.data, config); }
    catch { return; } // Untrusted/foreign envelopes have no authenticated correlation id.
    if (request.kind === "cancel") { const pending = active.get(request.requestId); if (pending) pending.cancelled = true; return; }
    if (active.has(request.requestId) || active.size >= config.maxPendingRequests) { respond(request.requestId, { error: { code: "ResourceLimitExceeded", message: "Kernel request limit exceeded." } }); return; }
    const token = { cancelled: false }; active.set(request.requestId, token);
    const work = request;
    void Promise.resolve().then(async () => {
      if (token.cancelled || disposed) { active.delete(work.requestId); return; }
      try { const value = await execute(work); if (!token.cancelled && !disposed) respond(work.requestId, { value }); }
      catch (error) {
        if (!token.cancelled && !disposed) respond(work.requestId, { error: { code: error instanceof DocumentError ? error.code : "InvalidOperation", message: error instanceof DocumentError ? error.message : "Kernel request failed validation." } });
      } finally { active.delete(work.requestId); }
    });
  };
  endpoint.addEventListener("message", onMessage);
  return { get disposed() { return disposed; }, dispose() { if (disposed) return; disposed = true; endpoint.removeEventListener("message", onMessage); active.clear(); void engine?.dispose(); } };
}
