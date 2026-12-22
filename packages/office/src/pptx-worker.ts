import type { ChunkPackageStore, KernelAbortSignal, KernelMessageEndpoint } from "@doffi/core";
import { importPptxToChunkedPackage, exportChunkedPackageToPptx } from "./pptx-chunk-codec.js";
import type { PptxChunkImportResult } from "./pptx-chunk-codec.js";
import type { PptxImportOptions } from "./native-contracts.js";
import type { PptxExportOptions, PptxExportResult } from "./pptx-export/types.js";
import { runNativeCodec, startNativeCodec } from "./docx-worker.js";

const protocol = "doffi/pptx/1";
/** Transfers an owned buffer. Partial views are copied to isolate the file. */
export function importPptxInWorker(endpoint: KernelMessageEndpoint, bytes: Uint8Array, store: ChunkPackageStore, { signal, ...options }: PptxImportOptions & { signal?: KernelAbortSignal }): Promise<PptxChunkImportResult> {
  return runNativeCodec(endpoint, protocol, store, { kind: "import", bytes, options }, signal);
}
export function exportPptxInWorker(endpoint: KernelMessageEndpoint, store: ChunkPackageStore, { signal, ...options }: PptxExportOptions & { verifyReopen?: boolean; signal?: KernelAbortSignal } = {}): Promise<PptxExportResult> {
  return runNativeCodec(endpoint, protocol, store, { kind: "export", options }, signal);
}
export function startPptxCodecWorker(endpoint: KernelMessageEndpoint): void {
  startNativeCodec(endpoint, protocol, (store, message) => message.kind === "import"
    ? importPptxToChunkedPackage(message.bytes, store, message.options as PptxImportOptions)
    : exportChunkedPackageToPptx(store, message.options));
}
