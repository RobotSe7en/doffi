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
      const pkg = new Map(files);
      if (kind === "docx") {
        const output = exportDocx(openDocument(pkg, { kind: "document" }));
        const bytes = toOwnedTransferBytes(output.bytes);
        scope.postMessage(
          { taskId, ok: true, kind: "docx", bytes, report: output.report },
          [bytes.buffer],
        );
        return;
      }
      if (kind === "pptx") {
        const output = exportPptx(openDocument(pkg, { kind: "presentation" }));
        const bytes = toOwnedTransferBytes(output.bytes);
        scope.postMessage(
          { taskId, ok: true, kind: "pptx", bytes, report: output.report },
          [bytes.buffer],
        );
        return;
      }
      const bytes = toOwnedTransferBytes(await writeDocumentZipAsync(pkg));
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
