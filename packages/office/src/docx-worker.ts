import type { OfficeImportProgress, OfficeImportControl } from "./import-control.js";
import { DocumentError } from "@doffi/core";
import type { ChunkPackageStore, KernelAbortSignal, KernelMessageEndpoint } from "@doffi/core";
import { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "./docx-chunk-codec.js";
import type { DocxChunkImportOptions, DocxChunkExportOptions, DocxChunkImportResult } from "./docx-chunk-codec.js";
import type { DocxExportResult } from "./native-contracts.js";

const protocol = "doffi/docx/1";
type Protocol = typeof protocol | "doffi/pptx/1";
type Request = { kind: "import"; bytes: Uint8Array; options: object; reportProgress?: boolean } | { kind: "export"; options: object; reportProgress?: boolean };
type Message = { protocol: Protocol } & (Request
  | { kind: "store"; id: number; method: keyof ChunkPackageStore; args: unknown[] }
  | { kind: "reply"; id: number; value: unknown }
  | { kind: "progress"; value: OfficeImportProgress }
  | { kind: "complete"; value: unknown }
  | { kind: "failure"; error: ReturnType<DocumentError["toJSON"]> });

const reads = ["readManifest", "readStyles", "readChunk", "readRange"];
const writes = ["readManifest", "writeManifest", "writeStyles", "putAsset", "commitChunkSnapshot"];
function transfer(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
  return bytes.buffer instanceof ArrayBuffer && bytes.byteLength === bytes.buffer.byteLength
    ? bytes as Uint8Array<ArrayBuffer> : new Uint8Array(bytes);
}

/** DOCX and PPTX each use one dedicated endpoint per operation. The host
 * supplies a private import target and publishes it only after completion. */
export function runNativeCodec<T>(endpoint: KernelMessageEndpoint, protocol: Protocol, store: ChunkPackageStore, request: Request, signal?: KernelAbortSignal, onProgress?: OfficeImportControl["onProgress"]): Promise<T> {
  return new Promise((resolve, reject) => {
    let closed = false;
    const errors = "onerror" in endpoint ? endpoint as unknown as {
      addEventListener(type: "error" | "messageerror", listener: () => void): void;
      removeEventListener(type: "error" | "messageerror", listener: () => void): void;
    } : undefined;
    function close(): void {
      closed = true;
      signal?.removeEventListener("abort", abort);
      endpoint.removeEventListener("message", receive);
      errors?.removeEventListener("error", failed);
      errors?.removeEventListener("messageerror", failed);
      endpoint.terminate?.();
    }
    function stop(cause: unknown): void {
      if (closed) return;
      close();
      reject(cause);
    }
    function abort(): void { stop(new DocumentError("OperationCancelled", "Native Office operation cancelled.")); }
    function failed(): void { stop(new DocumentError("HostSubmissionFailed", "Cannot communicate with the native Office codec Worker.")); }
    async function handle(message: Extract<Message, { kind: "store" }>): Promise<void> {
      const { id, method, args } = message;
      if (!Number.isSafeInteger(id) || id < 1 || !Array.isArray(args) ||
          !(request.kind === "import" ? writes : reads).includes(method))
        throw new DocumentError("InvalidOperation", "Unauthorized native Office storage request.");
      const call = store[method] as (...args: unknown[]) => Promise<unknown>;
      const value = await call.apply(store, args);
      // A durable host may return its own views. Never detach host storage.
      if (!closed) endpoint.postMessage({ protocol, kind: "reply", id, value });
    }
    function receive({ data }: { data: unknown }): void {
      const message = data as Message;
      if (closed || message?.protocol !== protocol) return;
      try {
        if (message.kind === "store") void handle(message).catch(stop);
        else if (message.kind === "progress" && protocol === "doffi/docx/1") {
          try { onProgress?.(Object.freeze(message.value)); }
          catch { stop(new DocumentError("HostSubmissionFailed", "The host import progress callback failed.")); }
        }
        else if (message.kind === "complete") { close(); resolve(message.value as T); }
        else if (message.kind === "failure") stop(new DocumentError(message.error.code, message.error.message, message.error.details));
        else failed();
      } catch (error) { stop(error); }
    }
    endpoint.addEventListener("message", receive);
    errors?.addEventListener("error", failed);
    errors?.addEventListener("messageerror", failed);
    if (signal?.aborted) { abort(); return; }
    signal?.addEventListener("abort", abort, { once: true });
    try {
      if (request.kind === "import") {
        const bytes = transfer(request.bytes);
        endpoint.postMessage({ protocol, ...request, bytes }, [bytes.buffer]);
      } else endpoint.postMessage({ protocol, ...request });
    } catch (error) { stop(error); }
  });
}

/** @internal Worker side of the two native document codecs. */
export function startNativeCodec(endpoint: KernelMessageEndpoint, protocol: Protocol, execute: (store: ChunkPackageStore, request: Request) => Promise<object>): void {
  let started = false, sequence = 0;
  const pending = new Map<number, (value: unknown) => void>();
  const store = new Proxy({} as ChunkPackageStore, { get(_, method) {
    if (typeof method !== "string" || !reads.includes(method) && !writes.includes(method)) return undefined;
    return (...args: unknown[]) => new Promise<unknown>(resolve => {
      const id = ++sequence;
      pending.set(id, resolve);
      const index = method === "commitChunkSnapshot" ? 1 : 0;
      const transfers: ArrayBuffer[] = [];
      if (args[index] instanceof Uint8Array) {
        const bytes = transfer(args[index]);
        args[index] = bytes;
        transfers.push(bytes.buffer);
      }
      endpoint.postMessage({ protocol, kind: "store", id, method, args }, transfers);
    });
  } });
  function receive({ data }: { data: unknown }): void {
    const message = data as Message;
    if (message?.protocol !== protocol) return;
    if (message.kind === "reply") {
      const resolve = pending.get(message.id);
      pending.delete(message.id);
      resolve?.(message.value);
      return;
    }
    if (started || message.kind !== "import" && message.kind !== "export") return;
    started = true;
    void execute(store, message).then(value => {
      if ("bytes" in value && value.bytes instanceof Uint8Array) {
        const bytes = transfer(value.bytes);
        endpoint.postMessage({ protocol, kind: "complete", value: { ...value, bytes } }, [bytes.buffer]);
      } else endpoint.postMessage({ protocol, kind: "complete", value });
    }).catch(error => {
      const failure = error instanceof DocumentError ? error : new DocumentError("InvalidDocument", error instanceof Error ? error.message : "Native Office codec failed.");
      endpoint.postMessage({ protocol, kind: "failure", error: failure.toJSON() });
    }).finally(() => {
      pending.clear();
      endpoint.removeEventListener("message", receive);
    });
  }
  endpoint.addEventListener("message", receive);
}

/** Transfers an owned buffer. Partial views are copied to isolate the file. */
export function importDocxInWorker(endpoint: KernelMessageEndpoint, bytes: Uint8Array, store: ChunkPackageStore, { signal, onProgress, ...options }: DocxChunkImportOptions & { signal?: KernelAbortSignal }): Promise<DocxChunkImportResult> {
  return runNativeCodec(endpoint, protocol, store, {
    kind: "import", bytes, options, ...(onProgress ? { reportProgress: true } : {}),
  }, signal, onProgress);
}
export function exportDocxInWorker(endpoint: KernelMessageEndpoint, store: ChunkPackageStore, { signal, onProgress, ...options }: DocxChunkExportOptions & { signal?: KernelAbortSignal } = {}): Promise<DocxExportResult> {
  return runNativeCodec(endpoint, protocol, store, { kind: "export", options, ...(onProgress ? { reportProgress: true } : {}) }, signal, onProgress);
}
export function startDocxCodecWorker(endpoint: KernelMessageEndpoint): void {
  startNativeCodec(endpoint, protocol, (store, message) => message.kind === "import"
    ? importDocxToChunkedPackage(message.bytes, store, { ...message.options as DocxChunkImportOptions,
      ...(message.reportProgress ? {
        onProgress: value => endpoint.postMessage({ protocol, kind: "progress", value }),
      } : {}) })
    : exportChunkedPackageToDocx(store, { ...message.options,
      ...(message.reportProgress ? { onProgress: value => endpoint.postMessage({ protocol, kind: "progress", value }) } : {}) }));
}
