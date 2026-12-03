import type { Annotation } from "../contracts/annotations.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DeepReadonly } from "../runtime.js";
import type { ChunkManifest, ChunkStyleTokens } from "../chunk-package/schema.js";
import type { AssetStreamProvider, ChunkStore, ItemId, ItemRangeAnchor, KernelValue, MovableContainerAnchor, SuggestionHunk } from "../kernel/types.js";
export const WORD_V3_SEPARATOR = "\u001e";
export const WORD_V3_OBJECT = "\ufffc";
export const DEFAULT_WORD_BLOCKS_PER_CHUNK = 64;
export interface WordCasReference {
  readonly sha256: string;
  readonly mimeType: string;
  readonly byteLength: number;
  readonly path: string;
}
export interface WordSourceElement {
  readonly kind: "element";
  readonly tagName: string;
  readonly attributes: Readonly<Record<string, string>>;
  readonly children: readonly WordSourceNode[];
}
export type WordSourceNode = WordSourceElement | {
  readonly kind: "text";
  readonly text: string;
} | {
  readonly kind: "chunks";
  readonly chunkIds: readonly string[];
  readonly nodeId?: string;
};
export interface WordInlineOrigin {
  readonly start: ItemId;
  readonly end: ItemId;
  readonly path: readonly WordSourceElement[];
  readonly markProfile?: string;
}
export interface WordEmbed {
  readonly itemId: ItemId;
  readonly kind: "img" | "br" | "tab" | "field" | "note-ref" | "equation" | "drawing" | "paragraph-mark" | "native-inline";
  readonly source: WordSourceElement;
  readonly sha256?: string;
  readonly mimeType?: string;
  readonly byteLength?: number;
  readonly path: readonly WordSourceElement[];
}
export interface WordParagraphItemRange {
  readonly start: ItemId;
  readonly end: ItemId;
}
export interface WordChunkDescriptor {
  readonly chunkId: string;
  readonly rootNodeId: string;
  readonly ownerNodeId: string;
  readonly sectionIndex?: number;
  readonly storyIds: readonly string[];
  readonly topNodeIds: readonly string[];
  readonly tableRows?: {
    readonly tableId: string;
    readonly from: number;
    readonly to: number;
    readonly total: number;
  };
  readonly numberingStart: Readonly<Record<string, readonly number[]>>;
}
export interface WordRecord {
  readonly field: string;
  readonly index: number;
  readonly value: KernelValue;
}
export interface WordSharedData {
  readonly metadata: DeepReadonly<WordDocumentMetadata>;
  readonly shell: WordSourceNode;
  readonly chunks: readonly WordChunkDescriptor[];
  readonly nodeChunks: Readonly<Record<string, string>>;
  readonly assets: Readonly<Record<string, WordCasReference>>;
  readonly stylePaths: readonly string[];
  readonly revisionChunks: Readonly<Record<string, readonly string[]>>;
  readonly annotationChunks: Readonly<Record<string, string>>;
  readonly annotationFragments?: Readonly<Record<string, readonly string[]>>;
  readonly collaboration?: {
    readonly agentRunChunks: Readonly<Record<string, readonly string[]>>;
    readonly branchChunks: Readonly<Record<string, readonly string[]>>;
  };
  readonly blocksPerChunk: number;
}
export interface WordStyles {
  readonly tokens: ChunkStyleTokens;
  readonly themeCss: string;
  readonly word: WordSharedData;
}
/** Extra storage capabilities are additive; Phase 1's CRDT/ChunkStore contracts stay unchanged. */
export interface WordPackageStore extends ChunkStore, AssetStreamProvider {
  /** putAsset atomically maintains manifest.assetIndex when true. */
  readonly managesAssetIndex?: boolean;
  writeManifest(bytes: Uint8Array): Promise<void>;
  readStyles(): Promise<{
    readonly tokens: ChunkStyleTokens;
    readonly themeCss: string;
  }>;
  writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void>;
}
export interface WordAnnotation {
  readonly annotationId: string;
  readonly chunkId: string;
  readonly anchor: ItemRangeAnchor | MovableContainerAnchor;
  readonly body: string;
  readonly status: "open" | "resolved" | "closed" | "needs_reanchor";
  readonly original?: DeepReadonly<Annotation>;
}
export interface WordAnnotationView extends WordAnnotation {
  readonly range?: {
    readonly nodeId: string;
    readonly from: number;
    readonly to: number;
  };
  readonly ranges?: readonly {
    readonly nodeId: string;
    readonly from: number;
    readonly to: number;
  }[];
  readonly quoteFallback?: string;
}
export interface WordInlineRun {
  readonly from: number;
  readonly to: number;
  readonly text: string;
  readonly marks: Readonly<Record<string, KernelValue>>;
  readonly sourceMarks?: Readonly<Record<string, KernelValue>>;
  readonly path: readonly WordSourceElement[];
  readonly embed?: WordEmbed;
}
export interface WordNodeView {
  readonly nodeId: string;
  readonly kind: string;
  readonly tagName: string;
  readonly attributes: Readonly<Record<string, string>>;
  readonly properties: Readonly<Record<string, KernelValue>>;
  readonly children: readonly WordNodeView[];
  readonly text?: string;
  readonly textRange?: WordParagraphItemRange;
  readonly from?: number;
  readonly to?: number;
  readonly runs?: readonly WordInlineRun[];
}
export interface WordChunkView {
  readonly chunkId: string;
  readonly blocks: readonly WordNodeView[];
  readonly nodes: ReadonlyMap<string, WordNodeView>;
  readonly annotations: readonly WordAnnotationView[];
  readonly records: readonly WordRecord[];
  readonly suggestions: readonly SuggestionHunk[];
  readonly headings: readonly {
    readonly nodeId: string;
    readonly chunkId: string;
    readonly level: number;
    readonly title: string;
  }[];
}
export interface WordChunkPlan {
  readonly manifest: ChunkManifest;
  readonly styles: WordStyles;
  readonly snapshots: readonly import("../kernel/types.js").KernelChunkSnapshot[];
}
export interface WordChunkModelOptions {
  readonly blocksPerChunk?: number;
  readonly tableRowsPerChunk?: number;
  readonly assets?: Readonly<Record<string, WordCasReference>>;
}
