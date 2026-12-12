import { DocumentError } from "@doffi/core";
import type { WorkbookV3PackageStore, KernelAbortSignal, KernelMessageEndpoint } from "@doffi/core";
import type { OfficeImportProgress } from "../import-control.js";
import type { XlsxReadOptions } from "../xlsx/options.js";
import { exportChunkedPackageToXlsx, importWithScratch, type XlsxChunkImportResult, type XlsxChunkImportOptions } from "./codec.js";

const protocol = "doffi/xlsx/1";
type Output = Awaited<ReturnType<typeof exportChunkedPackageToXlsx>>;
type Options = Omit<XlsxReadOptions, "signal"> & {signal?: KernelAbortSignal};
type Request = {kind:"import"; bytes:Uint8Array; options:XlsxChunkImportOptions} | {kind:"export"; options:XlsxReadOptions};
type Failure = ReturnType<DocumentError["toJSON"]>;
type Reply = {kind:"complete"; value:XlsxChunkImportResult | Output} | {kind:"failure"; error:Failure}
  | {kind:"progress"; progress: OfficeImportProgress} | {kind:"store"; id:number; method:string; args:unknown[]};
type Message = {protocol:string} & (Reply | Request | {kind:"reply"; id:number; value?:unknown; error?:Failure});

function failure(error: unknown): Failure {
  return (error instanceof DocumentError ? error : new DocumentError("InvalidDocument", error instanceof Error ? error.message : "XLSX operation failed.")).toJSON();
}
function readError(error: Failure): DocumentError { return new DocumentError(error.code, error.message, error.details); }
function buffers(value: unknown): ArrayBuffer[] {
  return value instanceof Uint8Array && value.buffer instanceof ArrayBuffer && value.buffer.byteLength === value.byteLength ? [value.buffer] : [];
}
const reads = ["readChunk","readStyles","readRange","readManifest","changedChunkIds"];
const writes = ["writeStyles","writeManifest","putAsset"];

/** One dedicated Worker and one private staging area per native file. The
 * endpoint is terminated on completion, host cancellation or failed storage. */
function run(endpoint: KernelMessageEndpoint, store: WorkbookV3PackageStore, request: Request, options: Options): Promise<XlsxChunkImportResult | Output> {
  return new Promise((resolve, reject) => {
    const staging = new Map<string, Uint8Array>();
    let done = false;
    const errors = "onerror" in endpoint ? endpoint as unknown as {
      addEventListener(type:"error"|"messageerror",listener:()=>void):void;
      removeEventListener(type:"error"|"messageerror",listener:()=>void):void;
    } : undefined;
    const close = (): void => {
      done = true;
      staging.clear();
      options.signal?.removeEventListener("abort", abort);
      endpoint.removeEventListener("message", receive);
      errors?.removeEventListener("error", failed);
      errors?.removeEventListener("messageerror", failed);
      endpoint.terminate?.();
    };
    const failed = (): void => { close(); reject(new DocumentError("HostSubmissionFailed","Cannot communicate with the XLSX codec Worker.")); };
    const abort = (): void => { close(); reject(new DocumentError("OperationCancelled", "XLSX operation cancelled.")); };
    async function handle(method: string, args: unknown[]): Promise<unknown> {
      if (request.kind === "import") {
        const id = args[0] as string;
        if (method === "stage") { staging.set(id, args[1] as Uint8Array); return; }
        if (method === "take" || method === "commit") {
          const frame = staging.get(id);
          if (!frame) throw new Error("Missing provisional worksheet tile.");
          staging.delete(id);
          if (method === "take") return frame;
          return store.commitChunkSnapshot(id, frame, 0);
        }
      }
      const allowed = request.kind === "export" ? reads.includes(method) : method === "readManifest" || writes.includes(method);
      if (!allowed) throw new Error("Unauthorized XLSX storage request.");
      const call = store[method as keyof WorkbookV3PackageStore] as ((...args: unknown[]) => Promise<unknown>) | undefined;
      return call?.apply(store,args);
    }
    const receive = ({data}: {data:unknown}): void => {
      const message = data as Message;
      if (done || message?.protocol !== protocol) return;
      try {
        if (message.kind === "progress") options.onProgress?.(message.progress);
        if (message.kind === "failure") { close(); reject(readError(message.error)); }
        if (message.kind === "complete") { close(); resolve(message.value); }
        if (message.kind === "store") {
          const {id,method,args} = message;
          void handle(method,args).then(value => {
            if (done) return;
            // readRange and readChunk may be views owned by a durable store.
            // Transfer only private frames whose ownership has ended.
            endpoint.postMessage({protocol,kind:"reply",id,value}, method === "take" ? buffers(value) : []);
          }).catch(error => {
            if (!done) { close(); reject(error); }
          });
        }
      } catch (error) { close(); reject(error); }
    };
    errors?.addEventListener("error",failed);
    errors?.addEventListener("messageerror",failed);
    endpoint.addEventListener("message",receive);
    if (options.signal?.aborted) { abort(); return; }
    options.signal?.addEventListener("abort",abort,{ once:true });
    try {
      const {signal: _signal, onProgress: _progress, ...plain} = request.options;
      endpoint.postMessage({protocol,...request,options:plain,progress:!!options.onProgress}, request.kind === "import" ? buffers(request.bytes) : []);
    } catch (error) { close(); reject(error); }
  });
}

/** Transfers a whole, owned ArrayBuffer. Slices are copied to isolate the file. */
export function importXlsxInWorker(worker: KernelMessageEndpoint, bytes: Uint8Array, store: WorkbookV3PackageStore, options: Options & {documentId: string}): Promise<XlsxChunkImportResult> {
  return run(worker, store, {kind:"import",bytes:buffers(bytes).length ? bytes : new Uint8Array(bytes),options}, options) as Promise<XlsxChunkImportResult>;
}
export function exportXlsxInWorker(worker: KernelMessageEndpoint, store: WorkbookV3PackageStore, options: Options & {repairThreadPlaceholders?: boolean} = {}): Promise<Output> {
  return run(worker, store, {kind:"export",options}, options) as Promise<Output>;
}

export function startXlsxCodecWorker(endpoint: KernelMessageEndpoint): void {
  let sequence = 0, started = false;
  const pending = new Map<number, {resolve:(value:unknown)=>void; reject:(error:unknown)=>void}>();
  const call = (method:string, ...args:unknown[]) => new Promise<unknown>((resolve,reject) => {
    const id = ++sequence;
    pending.set(id,{resolve,reject});
    // Structured clone of a view would copy the entire source archive.
    if (method === "putAsset" && args[0] instanceof Uint8Array) args[0] = new Uint8Array(args[0]);
    endpoint.postMessage({protocol,kind:"store",id,method,args}, method === "stage" ? buffers(args[1]) : method === "putAsset" ? buffers(args[0]) : []);
  });
  const store = new Proxy({} as WorkbookV3PackageStore, {get(_,method) {
    if (typeof method === "string" && (reads.includes(method) || writes.includes(method))) return (...args:unknown[]) => call(method,...args);
    return undefined;
  }});
  endpoint.addEventListener("message", ({data}) => {
    const message = data as Message & {progress?:boolean};
    if (message?.protocol !== protocol) return;
    if (message.kind === "reply") {
      const task = pending.get(message.id);
      pending.delete(message.id);
      if (message.error) task?.reject(readError(message.error));
      else task?.resolve(message.value);
      return;
    }
    if (started || (message.kind !== "import" && message.kind !== "export")) return;
    started = true;
    const progress = message.progress ? {onProgress: (progress: OfficeImportProgress) => endpoint.postMessage({protocol,kind:"progress",progress})} : {};
    const result = message.kind === "import" ? importWithScratch(message.bytes,store,{...message.options,...progress},{
      put: async (id,bytes) => { await call("stage",id,bytes); },
      take: (id) => call("take",id) as Promise<Uint8Array>,
      commit: async (id) => { await call("commit",id); },
    }, true) : exportChunkedPackageToXlsx(store,{...message.options,...progress});
    void result.then(value => endpoint.postMessage({protocol,kind:"complete",value},"bytes" in value ? buffers(value.bytes) : []))
      .catch(error => endpoint.postMessage({protocol,kind:"failure",error:failure(error)}));
  });
}
