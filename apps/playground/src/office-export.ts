import { DocumentError, parseContract } from "@doffi/core";
import type { DocumentErrorData, DocumentPackage } from "@doffi/core";
import type {
  DocxExportReport,
  DocxExportResult,
  PptxExportReport,
  PptxExportResult,
} from "@doffi/office";

export type OfficeExportKind = "docx" | "pptx" | "zip";

export interface OfficeExportWorkerRequest {
  readonly taskId: string;
  readonly kind: OfficeExportKind;
  readonly files: [string, Uint8Array][];
}

export type OfficeExportWorkerResponse =
  | {
      readonly taskId: string;
      readonly ok: true;
      readonly kind: "docx";
      readonly bytes: Uint8Array;
      readonly report: DocxExportReport;
    }
  | {
      readonly taskId: string;
      readonly ok: true;
      readonly kind: "pptx";
      readonly bytes: Uint8Array;
      readonly report: PptxExportReport;
    }
  | {
      readonly taskId: string;
      readonly ok: true;
      readonly kind: "zip";
      readonly bytes: Uint8Array;
    }
  | { readonly taskId: string; readonly ok: false; readonly error: DocumentErrorData };

let sharedWorker: Worker | undefined;
let busyTaskId: string | undefined;

function resetWorker(terminate: boolean): void {
  const worker = sharedWorker;
  if (!worker) return;
  worker.onmessage = null;
  worker.onerror = null;
  worker.onmessageerror = null;
  if (terminate) {
    worker.terminate();
    sharedWorker = undefined;
  }
}

export function disposeOfficeExportWorker(): void {
  busyTaskId = undefined;
  resetWorker(true);
}

function getOrCreateWorker(): Worker {
  return (sharedWorker ??= new Worker(
    new URL("./office-export-worker.ts", import.meta.url),
    { type: "module" },
  ));
}

function exportLabels(kind: OfficeExportKind): {
  readonly title: string;
  readonly cancelFallback: string;
} {
  if (kind === "docx") return { title: "DOCX", cancelFallback: "已取消 DOCX 导出。" };
  if (kind === "pptx") return { title: "PPTX", cancelFallback: "已取消 PPTX 导出。" };
  return { title: "文档包", cancelFallback: "已取消文档包导出。" };
}

function runOfficeExport(
  kind: OfficeExportKind,
  files: DocumentPackage,
  taskId: string,
  signal: AbortSignal,
): Promise<OfficeExportWorkerResponse & { readonly ok: true }> {
  const labels = exportLabels(kind);
  if (signal.aborted) {
    return Promise.reject(
      signal.reason instanceof Error ? signal.reason : new Error(labels.cancelFallback),
    );
  }
  if (busyTaskId !== undefined) {
    return Promise.reject(new DocumentError("InvalidOperation", "已有导出任务正在进行。"));
  }
  busyTaskId = taskId;
  return new Promise((resolve, reject) => {
    const worker = getOrCreateWorker();
    let settled = false;
    const finish = (terminateWorker: boolean): void => {
      if (settled) return;
      settled = true;
      if (busyTaskId === taskId) busyTaskId = undefined;
      clearTimeout(timer);
      signal.removeEventListener("abort", cancel);
      resetWorker(terminateWorker);
    };
    const cancel = (): void => {
      finish(true);
      reject(signal.reason instanceof Error ? signal.reason : new Error(labels.cancelFallback));
    };
    const timer = setTimeout(() => {
      finish(true);
      reject(new Error(`${labels.title} 导出超时，请重试。`));
    }, 30_000);
    worker.onerror = () => {
      finish(true);
      reject(new Error(`无法生成 ${labels.title}，请重试。`));
    };
    worker.onmessageerror = () => {
      finish(true);
      reject(new Error(`${labels.title} 导出结果无法读取。`));
    };
    worker.onmessage = (event: MessageEvent<OfficeExportWorkerResponse>) => {
      finish(false);
      try {
        const output = event.data;
        if (output.taskId !== taskId) throw new Error(`${labels.title} 导出结果与请求不匹配。`);
        if (!output.ok) {
          const error = parseContract("document-error", output.error);
          throw new DocumentError(error.code, error.message, error.details);
        }
        if (output.kind !== kind) throw new Error(`${labels.title} 导出结果与请求不匹配。`);
        if (
          !(output.bytes instanceof Uint8Array) ||
          !output.bytes.length ||
          (output.kind !== "zip" && !output.report)
        ) {
          throw new Error(`${labels.title} 导出结果无法读取。`);
        }
        resolve(output);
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
      // Copy entries before transferring so the caller's live DocumentSession assets remain intact.
      const entries = [...files].map(
        ([path, bytes]) => [path, new Uint8Array(bytes)] as [string, Uint8Array<ArrayBuffer>],
      );
      worker.postMessage(
        { taskId, kind, files: entries } satisfies OfficeExportWorkerRequest,
        entries.map(([, bytes]) => bytes.buffer),
      );
    } catch (reason) {
      finish(true);
      reject(reason);
    }
  });
}

/** Reuse one idle worker across sequential DOCX, PPTX, and ZIP exports off the UI thread. */
export async function exportCurrentDocx(
  files: DocumentPackage,
  taskId: string,
  signal: AbortSignal,
): Promise<DocxExportResult> {
  const result = await runOfficeExport("docx", files, taskId, signal);
  if (result.kind !== "docx") throw new Error("DOCX 导出结果与请求不匹配。");
  return { bytes: result.bytes, report: result.report };
}

export async function exportCurrentPptx(
  files: DocumentPackage,
  taskId: string,
  signal: AbortSignal,
): Promise<PptxExportResult> {
  const result = await runOfficeExport("pptx", files, taskId, signal);
  if (result.kind !== "pptx") throw new Error("PPTX 导出结果与请求不匹配。");
  return { bytes: result.bytes, report: result.report };
}

export async function exportCurrentZip(
  files: DocumentPackage,
  taskId: string,
  signal: AbortSignal,
): Promise<Uint8Array> {
  const result = await runOfficeExport("zip", files, taskId, signal);
  if (result.kind !== "zip") throw new Error("文档包导出结果与请求不匹配。");
  return result.bytes;
}
