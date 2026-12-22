import type { Annotation } from "./contracts/annotations.js";
import type {
  AssetDescriptor,
  ContentDocumentManifest,
  ContentDocumentMetadata,
  WorkbookManifest,
} from "./contracts/document.js";
import type {
  WorkbookDocumentMetadata,
  WorkbookValue,
  WorkbookFormulaSource,
  WorkbookCoordinate,
} from "./contracts/workbook.js";
import type { ContextStyle } from "./contracts/document.js";
import type { WorkbookReferenceLocation, WorkbookReferenceResult } from "./workbook/reference.js";

export type DeepReadonly<Value> = Value extends readonly (infer Item)[]
  ? readonly DeepReadonly<Item>[]
  : Value extends object
    ? { readonly [Key in keyof Value]: DeepReadonly<Value[Key]> }
    : Value;

/** Virtual package files; manifest.json is contained here, never duplicated as authority. */
export type DocumentPackage = ReadonlyMap<string, Uint8Array>;

/** Bind each provider to the host's principal/session; package paths never authorize reads. */
export interface AssetProvider {
  readAsset(asset: DeepReadonly<AssetDescriptor>): Promise<Uint8Array | undefined>;
}

/** A derived, read-only view, not a second persistence format. */
export interface ContentDocumentSnapshot {
  readonly manifest: DeepReadonly<ContentDocumentManifest>;
  readonly html: string;
  readonly styles: readonly DeepReadonly<ContextStyle>[];
  readonly metadata: DeepReadonly<ContentDocumentMetadata>;
  readonly annotations: readonly DeepReadonly<Annotation>[];
}
export interface LegacyWorkbookSnapshot {
  readonly manifest: DeepReadonly<WorkbookManifest>;
  readonly styles: readonly DeepReadonly<ContextStyle>[];
  readonly metadata: DeepReadonly<WorkbookDocumentMetadata>;
  readonly annotations: readonly DeepReadonly<Annotation>[];
  readonly content?: { readonly path: string; readonly html: string };
}
export type DocumentSnapshot = ContentDocumentSnapshot | LegacyWorkbookSnapshot;
export interface LegacyWorkbookCell extends WorkbookCoordinate {
  readonly sheetId: string;
  readonly value: DeepReadonly<WorkbookValue>;
  readonly formula?: DeepReadonly<WorkbookFormulaSource>;
  readonly html: string;
  readonly text: string;
  readonly cssClass?: string;
  readonly formatId?: string;
}
export interface LegacyWorkbookWindow extends WorkbookCoordinate {
  readonly sheetId: string;
  readonly rows: number;
  readonly columns: number;
}
export interface WorkbookReadLimits {
  readonly maxCells: number;
  readonly maxFormulas: number;
  readonly maxWindowCells: number;
  readonly maxFormulaTemplates: number;
  readonly maxFormulaKeyCodeUnits: number;
}

export interface DocumentReadLimits {
  readonly maxFiles: number;
  readonly maxPackageBytes: number;
  readonly maxFileBytes: number;
  readonly maxNodes: number;
  readonly maxDepth: number;
  readonly maxCssNodes: number;
}

export interface OpenDocumentOptions {
  readonly limits?: Partial<DocumentReadLimits>;
  readonly workbookLimits?: Partial<WorkbookReadLimits>;
  /** Optional expected format; a mismatch fails without converting content. */
  readonly kind?: "document" | "presentation" | "workbook";
}

/** A derived node view. Text offsets use UTF-16; br is \n and img is U+FFFC. */
export interface DocumentNode {
  readonly nodeId: string;
  readonly tagName: string;
  readonly attributes: Readonly<Record<string, string>>;
  readonly parentNodeId: string | null;
  readonly childNodeIds: readonly string[];
  readonly text: string;
  readonly html: string;
}

/** Read-only document loading and serialization; editing belongs to the v3 kernel sessions. */
export interface ContentDocumentModel {
  readonly kind: "document" | "presentation";
  snapshot(): ContentDocumentSnapshot;
  getNode(nodeId: string): DocumentNode | undefined;
  /** Copy a declared asset without serializing the complete package.
   * Optional for compatibility with host-owned model implementations. */
  getAsset?(path: string, maxBytes?: number): Uint8Array | undefined;
  serialize(): DocumentPackage;
}
export interface LegacyWorkbookModel {
  readonly kind: "workbook";
  snapshot(): LegacyWorkbookSnapshot;
  getNode(nodeId: string): DocumentNode | undefined;
  getCell(sheetId: string, row: number, column: number): LegacyWorkbookCell | undefined;
  readWindow(window: LegacyWorkbookWindow): readonly LegacyWorkbookCell[];
  /** Copy one manifest-declared asset without serializing cell chunks. The
   * optional byte budget is checked before allocating the returned copy. */
  getAsset(path: string, maxBytes?: number): Uint8Array | undefined;
  /** Resolve source ranges without evaluating formulas or expanding cells. */
  resolveReference(expression: string, origin: WorkbookReferenceLocation): WorkbookReferenceResult;
  serialize(): DocumentPackage;
}
export type DocumentModel = ContentDocumentModel | LegacyWorkbookModel;

export interface DocumentNodeChange {
  readonly nodeId: string;
  readonly kind: "added" | "removed" | "modified";
}

export interface TextOffsetMapping {
  readonly nodeId: string;
  readonly from: number;
  readonly to: number;
  readonly insertedLength: number;
}

export interface ChangeMapping {
  readonly nodes: ReadonlyMap<string, string | null>;
  readonly textEdits: readonly TextOffsetMapping[];
  /** Exact source fragments moved after `at` preceding text splices. */
  readonly textTransfers?: readonly TextRangeTransfer[];
  /** Ordered structural steps; each step maps the preceding source state. */
  readonly workbook?: readonly WorkbookStructureMapping[];
}

export interface TextRangeTransfer {
  readonly nodeId: string;
  readonly from: number;
  readonly to: number;
  readonly targetNodeId: string;
  readonly targetOffset: number;
  readonly at: number;
}

export interface WorkbookRangeChange {
  readonly sheetId: string;
  readonly range: DeepReadonly<import("./contracts/workbook.js").WorkbookRange>;
}
export type WorkbookStructureMapping =
  | {
      readonly kind: "axis";
      readonly sheetId: string;
      readonly axis: "row" | "column";
      readonly action: "insert" | "delete";
      readonly index: number;
      readonly count: number;
    }
  | {
      readonly kind: "move";
      readonly source: WorkbookRangeChange;
      readonly target: WorkbookRangeChange;
    }
  | {
      readonly kind: "sort";
      readonly sheetId: string;
      readonly range: DeepReadonly<import("./contracts/workbook.js").WorkbookRange>;
      readonly rows: readonly number[];
    }
  | { readonly kind: "deleteSheet"; readonly sheetId: string }
  | { readonly kind: "restoreSheet"; readonly sheetId: string };
