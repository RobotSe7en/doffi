import type { LegacyWorkbookModel, DocumentReadLimits, WorkbookReadLimits, DocumentPackage } from "../runtime.js";
import type { ChunkIndex } from "./chunk-index.js";
import type { ParsedHtml } from "../document/html.js";

export interface WorkbookSource {
  readonly files: DocumentPackage;
  readonly chunks: ReadonlyMap<string, ChunkIndex>;
  readonly classes: ReadonlySet<string>;
  readonly bindingKey: string;
  /** Defined only when the validated input already equals canonical CSS. */
  readonly stylesheetNodes?: number;
  readonly contentCssNodes?: number;
  readonly limits: DocumentReadLimits;
  readonly workbookLimits: WorkbookReadLimits;
  readonly content?: ParsedHtml;
  releaseReads(): void;
}
/** Private ownership registry; public serialization always copies bytes. */
const sources = new WeakMap<LegacyWorkbookModel, WorkbookSource>();
const serialized = new WeakMap<DocumentPackage, LegacyWorkbookModel>();
/** A serialized package owns a one-open provenance hint. Public buffers still
 * copy and hash before borrowing any private immutable chunk. */
export function registerSerializedWorkbook(files: DocumentPackage, model: LegacyWorkbookModel): void { serialized.set(files, model); }
export function takeSerializedWorkbook(files: DocumentPackage): LegacyWorkbookModel | undefined { const model = serialized.get(files); serialized.delete(files); return model; }
export function registerWorkbookSource(model: LegacyWorkbookModel, source: WorkbookSource): void { sources.set(model, source); }
export function workbookSource(model: LegacyWorkbookModel): WorkbookSource | undefined { return sources.get(model); }
export function currentWorkbookModel(model: LegacyWorkbookModel): LegacyWorkbookModel { return model; }
/** Capture a built-in editing session's immutable current revision without
 * serializing its package. Host-provided models must already be immutable. */
export function captureWorkbookModel(model: LegacyWorkbookModel): LegacyWorkbookModel { return currentWorkbookModel(model); }
