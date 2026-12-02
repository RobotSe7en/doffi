import { DocumentError, parseContract } from "@doffi/core";
import type { DocumentErrorData, DocumentPackage } from "@doffi/core";
import { toOwnedTransferBytes } from "./byte-transfer.js";

export interface OfficeOpenProgress {
  readonly label: string;
  readonly percent?: number;
}

export interface OfficeOpenRequest {
  readonly taskId: string;
  readonly kind: "docx" | "pptx";
  readonly documentId: string;
  readonly bytes: Uint8Array;
}

export type OfficeOpenResponse =
  | (OfficeOpenProgress & { readonly taskId: string; readonly kind: "progress" })
  | { readonly taskId: string; readonly ok: true; readonly files: [string, Uint8Array][] }
  | { readonly taskId: string; readonly ok: false; readonly error: DocumentErrorData };

let sharedWorker: Worker | undefined;
let activeJob: { readonly worker: Worker; cancel: () => void } | undefined;

function resetWorker(worker: Worker, terminate: boolean): void {
  worker.onmessage = null;
  worker.onerror = null;
  worker.onmessageerror = null;
  if (terminate) {
    worker.terminate();
    if (sharedWorker === worker) sharedWorker = undefined;
  }
}

export function disposeOfficeOpenWorker(): void {
  if (activeJob) {
    activeJob.cancel();
    return;
  }
  if (sharedWorker) resetWorker(sharedWorker, true);
}

/** Run bounded DOCX/PPTX ZIP extraction and OOXML conversion off the UI thread so large files never freeze the browser. */
export function importOfficeInWorker(
  bytes: Uint8Array,
  kind: "docx" | "pptx",
  taskId: string,
  documentId: string,
  signal: AbortSignal,
  options?: {
    readonly onProgress?: (progress: OfficeOpenProgress) => void;
    readonly transfer?: boolean;
  },
): Promise<DocumentPackage> {
  if (signal.aborted) return Promise.reject(new DocumentError("OperationCancelled", "已取消读取。"));
  activeJob?.cancel();
  return new Promise((resolve, reject) => {
    const worker = (sharedWorker ??= new Worker(new URL("./docx-open-worker.ts", import.meta.url), { type: "module" }));
    let settled = false;
    const finish = (terminateWorker: boolean): void => {
      if (settled) return;
      settled = true;
      if (activeJob?.worker === worker) activeJob = undefined;
      clearTimeout(timer);
      signal.removeEventListener("abort", cancel);
      resetWorker(worker, terminateWorker);
    };
    const cancel = (): void => {
      finish(true);
      reject(new DocumentError("OperationCancelled", "已取消读取。"));
    };
    activeJob = { worker, cancel };
    const timer = setTimeout(() => {
      finish(true);
      reject(new DocumentError("InvalidDocument", "文档解析超时，请重试。"));
    }, 120_000);
    worker.onerror = () => {
      finish(true);
      reject(new DocumentError("InvalidDocument", "无法读取文件。"));
    };
    worker.onmessageerror = () => {
      finish(true);
      reject(new DocumentError("InvalidDocument", "文档解析结果无法读取。"));
    };
    worker.onmessage = (event: MessageEvent<OfficeOpenResponse>) => {
      const output = event.data;
      if (settled || output.taskId !== taskId) return;
      try {
        if ("kind" in output) {
          options?.onProgress?.({
            label: output.label,
            ...(output.percent !== undefined ? { percent: output.percent } : {}),
          });
          return;
        }
        finish(false);
        if (!output.ok) {
          const error = parseContract("document-error", output.error);
          throw new DocumentError(error.code, error.message, error.details);
        }
        resolve(new Map(output.files));
      } catch (reason) {
        finish(true);
        reject(reason);
      }
    };
    signal.addEventListener("abort", cancel, { once: true });
    if (signal.aborted) {
      cancel();
      return;
    }
    try {
      const payload = options?.transfer ? toOwnedTransferBytes(bytes) : new Uint8Array(bytes);
      worker.postMessage(
        { taskId, kind, documentId, bytes: payload } satisfies OfficeOpenRequest,
        [payload.buffer],
      );
    } catch (reason) {
      finish(true);
      reject(reason);
    }
  });
}
