import type { DocumentZipOptions } from "./document-zip.js";

export interface DocxImportOptions extends DocumentZipOptions {
  readonly unsupportedContent?: "preserve" | "reject";
  readonly documentId: string;
}

export interface DocxImportReport {
  readonly documentId: string;
  readonly preserved: readonly {
    readonly nativeId: string;
    readonly nodeId?: string;
    readonly kind: "inline" | "block" | "property";
    readonly label: string;
  }[];
}

export interface DocxExportOptions extends DocumentZipOptions {}

export interface DocxExportReport {
  readonly documentId: string;
  readonly revision: number;
  readonly exportedAnnotationIds: readonly string[];
  readonly preservedNativeIds?: readonly string[];
  readonly unexportedAnnotations: readonly UnexportedAnnotation[];
  /** Opaque blocks whose complete insertion cannot be represented with native
   * paragraph/run/row marks retain their content and report that revision. */
  readonly unexportedNativeRevisionIds?: readonly string[];
}

export interface DocxExportResult {
  readonly bytes: Uint8Array;
  readonly report: DocxExportReport;
}

export interface PptxImportOptions extends DocumentZipOptions { readonly documentId: string; readonly mode?: "strict" | "compatible" }

export interface UnexportedAnnotation {
  readonly annotationId: string;
  readonly reason: "region" | "needs_reanchor" | "disjoint" | "cross_story" | "unrepresentable";
}
