import { DocumentError } from "@doffi/core";
import { importDocx, importPptx } from "@doffi/office";
import type { OfficeOpenRequest, OfficeOpenResponse } from "./open-docx.js";

const scope = globalThis as unknown as {
  onmessage: ((event: MessageEvent<OfficeOpenRequest>) => void) | null;
  postMessage(message: OfficeOpenResponse, transfer?: Transferable[]): void;
};

scope.onmessage = (event) => {
  const { taskId, kind, documentId, bytes } = event.data;
  try {
    const files =
      kind === "docx"
        ? importDocx(bytes, { documentId })
        : importPptx(bytes, { documentId, mode: "compatible" });
    const entries = [...files].map(
      ([path, value]) => [path, new Uint8Array(value)] as [string, Uint8Array<ArrayBuffer>],
    );
    scope.postMessage(
      { taskId, ok: true, files: entries },
      entries.map(([, value]) => value.buffer),
    );
  } catch (reason) {
    const error =
      reason instanceof DocumentError
        ? reason
        : new DocumentError(
            "InvalidDocument",
            kind === "docx" ? "无法读取 DOCX 文档。" : "无法读取 PPTX 演示文稿。",
          );
    scope.postMessage({ taskId, ok: false, error: error.toJSON() });
  }
};
