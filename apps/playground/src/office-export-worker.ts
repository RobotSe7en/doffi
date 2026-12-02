import { DocumentError, openDocument } from "@doffi/core";
import { exportDocx, exportPptx, writeDocumentZipAsync } from "@doffi/office";
import { toOwnedTransferBytes } from "./byte-transfer.js";
import type {
  OfficeExportWorkerRequest,
  OfficeExportWorkerResponse,
} from "./office-export.js";

const scope = globalThis as unknown as {
  onmessage: ((event: MessageEvent<OfficeExportWorkerRequest>) => void) | null;
  postMessage(message: OfficeExportWorkerResponse, transfer?: Transferable[]): void;
};

scope.onmessage = (event) => {
  const { taskId, kind, files } = event.data;
  void (async () => {
    try {
      scope.postMessage({
        taskId, kind: "progress", percent: 5,
        label: kind === "zip" ? "正在生成文档包…" : "正在建立文档模型…",
      });
      const pkg = new Map(files);
      if (kind === "docx") {
        const model = openDocument(pkg, { kind: "document" });
        scope.postMessage({ taskId, kind: "progress", label: "正在生成 DOCX…", percent: 20 });
        const output = exportDocx(model);
        scope.postMessage({ taskId, kind: "progress", label: "正在准备导出数据…", percent: 95 });
        const bytes = toOwnedTransferBytes(output.bytes);
        scope.postMessage(
          { taskId, ok: true, kind: "docx", bytes, report: output.report },
          [bytes.buffer],
        );
        return;
      }
      if (kind === "pptx") {
        const model = openDocument(pkg, { kind: "presentation" });
        scope.postMessage({ taskId, kind: "progress", label: "正在生成 PPTX…", percent: 20 });
        const output = exportPptx(model);
        scope.postMessage({ taskId, kind: "progress", label: "正在准备导出数据…", percent: 95 });
        const bytes = toOwnedTransferBytes(output.bytes);
        scope.postMessage(
          { taskId, ok: true, kind: "pptx", bytes, report: output.report },
          [bytes.buffer],
        );
        return;
      }
      const output = await writeDocumentZipAsync(pkg);
      scope.postMessage({ taskId, kind: "progress", label: "正在准备导出数据…", percent: 95 });
      const bytes = toOwnedTransferBytes(output);
      scope.postMessage({ taskId, ok: true, kind: "zip", bytes }, [bytes.buffer]);
    } catch (reason) {
      const label = kind === "zip" ? "文档包" : kind.toUpperCase();
      const error =
        reason instanceof DocumentError
          ? reason
          : new DocumentError("ExportFailed", `无法生成 ${label}，请重试。`);
      scope.postMessage({ taskId, ok: false, error: error.toJSON() });
    }
  })();
};
