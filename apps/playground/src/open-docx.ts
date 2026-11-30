import { DocumentError, parseContract } from "@doffi/core";
import type { DocumentErrorData, DocumentPackage } from "@doffi/core";

export interface OfficeOpenRequest {
  readonly taskId: string;
  readonly kind: "docx" | "pptx";
  readonly documentId: string;
  readonly bytes: Uint8Array;
}

export type OfficeOpenResponse =
  | { readonly taskId: string; readonly ok: true; readonly files: [string, Uint8Array][] }
  | { readonly taskId: string; readonly ok: false; readonly error: DocumentErrorData };

/** Run bounded DOCX/PPTX ZIP extraction and OOXML conversion off the UI thread so large files never freeze the browser. */
export function importOfficeInWorker(
  bytes: Uint8Array,
  kind: "docx" | "pptx",
  taskId: string,
  documentId: string,
  signal: AbortSignal,
): Promise<DocumentPackage> {
  if (signal.aborted) return Promise.reject(new DocumentError("OperationCancelled", "已取消读取。"));
  return new Promise((resolve, reject) => {
    const worker = new Worker(new URL("./docx-open-worker.ts", import.meta.url), { type: "module" });
    const finish = (): void => {
      clearTimeout(timer);
      signal.removeEventListener("abort", cancel);
      worker.terminate();
    };
    const cancel = (): void => {
      finish();
      reject(new DocumentError("OperationCancelled", "已取消读取。"));
    };
    const timer = setTimeout(() => {
      finish();
      reject(new DocumentError("InvalidDocument", "文档解析超时，请重试。"));
    }, 120_000);
    worker.onerror = () => {
      finish();
      reject(new DocumentError("InvalidDocument", "无法读取文件。"));
    };
    worker.onmessageerror = () => {
      finish();
      reject(new DocumentError("InvalidDocument", "文档解析结果无法读取。"));
    };
    worker.onmessage = (event: MessageEvent<OfficeOpenResponse>) => {
      finish();
      try {
        const output = event.data;
        if (output.taskId !== taskId) throw new DocumentError("InvalidDocument", "文档解析结果与当前请求不匹配。");
        if (!output.ok) {
          const error = parseContract("document-error", output.error);
          throw new DocumentError(error.code, error.message, error.details);
        }
        resolve(new Map(output.files));
      } catch (reason) {
        reject(reason);
      }
    };
    signal.addEventListener("abort", cancel, { once: true });
    if (signal.aborted) {
      cancel();
      return;
    }
    try {
      const payload = new Uint8Array(bytes);
      worker.postMessage(
        { taskId, kind, documentId, bytes: payload } satisfies OfficeOpenRequest,
        [payload.buffer],
      );
    } catch (reason) {
      finish();
      reject(reason);
    }
  });
}
