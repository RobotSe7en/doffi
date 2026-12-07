export { DEFAULT_MAX_ZIP_BYTES, readDocumentZip, writeDocumentZip, writeDocumentZipAsync } from "./document-zip.js";
export type { DocumentZipOptions } from "./document-zip.js";
export type { DocxImportOptions, DocxImportReport, DocxImportResult } from "./docx-import.js";
export type { PptxImportOptions } from "./pptx-import.js";
export { DEFAULT_XLSX_NATIVE_LIMITS } from "./xlsx/options.js";
export type { XlsxNativeLimits } from "./xlsx/options.js";
export type { OfficeImportControl, OfficeImportProgress } from "./import-control.js";
export type { DocxExportOptions, DocxExportReport, DocxExportResult } from "./docx-export.js";
export type { UnexportedAnnotation } from "./export/annotations.js";

export type {
  PptxExportOptions,
  PptxExportReport,
  PptxExportResult,
  PptxAnnotationLoss,
  UnexportedPptxAnnotation,
} from "./pptx-export.js";

export { importDocxToChunkedPackage, exportChunkedPackageToDocx } from "./docx-chunk-codec.js";
export type { DocxChunkImportOptions, DocxChunkImportResult, DocxChunkExportOptions } from "./docx-chunk-codec.js";

export * from "./xlsx-v3/index.js";
export * from "./pptx-chunk-codec.js";
