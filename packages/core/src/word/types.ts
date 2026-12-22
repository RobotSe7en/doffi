import type { ChunkPackageStore } from "../chunk-package/store.js";
import type { WordDrawing } from "../contracts/word-drawing.js";
import type { Annotation } from "../contracts/annotations.js";
import type { WordMetadata, WordNativeContent } from "../contracts/word.js";
import type { WordDocumentMetadata } from "../contracts/document.js";
import type { DeepReadonly } from "../runtime.js";
import type { ChunkManifest, ChunkStyleTokens } from "../chunk-package/schema.js";
import type { ItemId, ItemRangeAnchor, KernelValue, MovableContainerAnchor, SuggestionHunk } from "../kernel/types.js";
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
  readonly hyperlinkNodeId?: string;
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
  /** False is a proven table-free source. Missing is unknown for older packages. */
  readonly mayHaveTables?: boolean;
  /** Unknown on older packages. New packages can read just XE/TA owners for directories. */
  readonly hasDirectoryEntries?: boolean;
  /** Directory field owners are separate from the XE/TA entry owners. */
  readonly hasDirectoryFields?: boolean;
  readonly tableRows?: {
    readonly tableId: string;
    readonly from: number;
    readonly to: number;
    readonly total: number;
  };
  readonly numberingStart: Readonly<Record<string, readonly number[]>>;
  readonly numberingEffects?: Readonly<Record<string, readonly {readonly increment:number;readonly reset?:number}[]>>;
  readonly seqStart?: Readonly<Record<string, number>>;
  /** Derived counter transforms, so preceding edits propagate through cold chunks without loading them. */
  readonly seqEffects?: Readonly<Record<string, { readonly reset?: number; readonly increment: number }>>;
}
export interface WordRecord {
  readonly versionClock?: number;
  readonly versionActor?: string;
  readonly field: string;
  readonly index: number;
  readonly value: KernelValue;
}
export interface WordSharedData {
  readonly metadata: DeepReadonly<WordDocumentMetadata>;
  /** Sparse source replaced by the materialized theme. A peer can remove the
   * theme register after this package was saved and reopened. */
  readonly themeSource?: DeepReadonly<{
    theme?: WordMetadata["theme"];
    relationships: { index: number; relation: WordNativeContent["relationships"][number] }[];
    styles: WordMetadata["styles"];
    created: string[];
    rules: { offset: number; css: string }[];
    overlayRules?: string;
  }>;
  readonly shell: WordSourceNode;
  readonly chunks: readonly WordChunkDescriptor[];
  readonly sectionStarts?: readonly import("./section-runs.js").SectionStart[];
  readonly drawingDirectory?: readonly import("./drawing-directory.js").DrawingEntry[];
  readonly drawingDeltaChunks?: readonly string[];
  readonly nodeChunkIndex: import("./node-chunk-index.js").WordNodeChunkIndex;
  /** Lazily materialized compatibility view. Persist only nodeChunkIndex. */
  readonly nodeChunks: Readonly<Record<string, string>>;
  /** Sparse reference order, including the owner of references in cold chunks. */
  readonly noteTargets?: readonly {readonly chunkId:string; readonly nodeId:string; readonly noteId:string; readonly customMark?:string|undefined}[];
  readonly bookmarkTargets?: Readonly<Record<string, { readonly startNodeId: string; readonly blockNodeId: string; readonly chunkId: string }>>;
  readonly assets: Readonly<Record<string, WordCasReference>>;
  readonly stylePaths: readonly string[];
  readonly revisionChunks: Readonly<Record<string, readonly string[]>>;
  readonly annotationChunks: Readonly<Record<string, string>>;
  readonly annotationFragments?: Readonly<Record<string, readonly string[]>>;
  readonly collaboration?: {
    readonly pendingHunks?: import("../kernel/review-index.js").ReviewDirectory;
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
export interface WordPackageStore extends ChunkPackageStore {}

export interface WordAnnotation {
  readonly annotationId: string;
  readonly chunkId: string;
  readonly anchor: ItemRangeAnchor | MovableContainerAnchor;
  readonly body: string;
  readonly status: "open" | "resolved" | "closed" | "needs_reanchor";
  readonly replyTo?: string;
  readonly region?: DeepReadonly<Extract<Annotation["anchor"],{kind:"region"}>>;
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
  /** Native source owner used only to rebuild inert hyperlink metadata. */
  readonly sourceHyperlinkNodeId?: string;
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

/** Portable clipboard data. Asset references are reusable only in their owning session. */
export interface WordClipboardImage {
  readonly bytes?: Uint8Array;
  readonly sha256?: string;
  readonly path?: string;
  readonly mimeType: string;
  readonly width: number;
  readonly height: number;
  readonly alt?: string;
}
export interface WordClipboardRun {
  readonly styleId?: string;
  readonly text?: string;
  readonly marks?: Readonly<Omit<import("./word-session.js").WordFormat,"revision">>;
  readonly image?: WordClipboardImage;
  readonly imagePlacement?:Pick<Extract<WordDrawing,{kind:"image"}>,"layout"|"geometry"|"crop">;
  readonly field?:{readonly instruction:string;readonly result:string};
  readonly note?:{readonly kind:"footnote"|"endnote";readonly text:string;readonly customMark?:string};
  readonly drawing?:{
    readonly geometry:WordDrawing["geometry"];
    readonly layout:WordDrawing["layout"];
    readonly object:{readonly kind:"textBox";readonly text:string}|{readonly kind:"shape";readonly preset:Extract<WordDrawing,{kind:"shape"}>["preset"];readonly text?:string};
    readonly properties?:Readonly<Record<string,string>>;
  };
}
export interface WordClipboardComment {
  readonly body:string;
  readonly from:number;
  readonly to:number;
  readonly resolved?:boolean;
  readonly replies?:readonly string[];
}
/** A clipboard payload cannot authorize external resources, DDE or macros. */
export function portableWordField(instruction:string):boolean{
  return /^\s*(?:PAGE|NUMPAGES|SECTION|SECTIONPAGES|TITLE|AUTHOR|SUBJECT|KEYWORDS|COMMENTS|TEMPLATE|LASTSAVEDBY|REVNUM|QUOTE|COMPARE|SET|DATE|TIME|CREATEDATE|SAVEDATE|PRINTDATE|DOCPROPERTY|FILENAME|FILESIZE|NUMWORDS|NUMCHARS|REF|PAGEREF|NOTEREF|SEQ|SYMBOL|CITATION|BIBLIOGRAPHY|XE|INDEX|TA|TOA|TOC|STYLEREF|=)(?:\s|$)/i.test(instruction)&&!/[\u0013-\u0015]/.test(instruction);
}
export function wordClipboardRunText(run:WordClipboardRun):string{
  return run.text??run.image?.alt??run.field?.result??run.note?.text??run.drawing?.object.text??"";
}
export interface WordClipboardParagraph {
  readonly comments?:readonly WordClipboardComment[];
  readonly tabs?: import("./word-session.js").WordTabStops;
  readonly paragraphMark?: Readonly<Record<string,string>>;
  readonly kind: "paragraph";
  readonly runs: readonly WordClipboardRun[];
  readonly styleId?: string;
  readonly properties?: Readonly<Record<string, string>>;
  readonly numberingId?: string;
  readonly level?: number;
}
export interface WordClipboardTable {
  readonly kind: "table";
  readonly styleId?: string;
  readonly properties?: Readonly<Record<string,string>>;
  readonly widths?: readonly number[];
  readonly rows: readonly (readonly { readonly paragraphs: readonly WordClipboardParagraph[]; readonly colspan?: number; readonly rowspan?: number; readonly properties?:Readonly<Record<string,string>> }[])[];
}
export interface WordClipboardContent { readonly version: 1 | 2; readonly blocks: readonly (WordClipboardParagraph | WordClipboardTable)[]; readonly styles?: readonly import("./word-session.js").WordStyleInput[]; readonly numbering?: readonly import("../contracts/word.js").WordMetadata["numbering"][number][] }
export type WordPasteMode = "keepSource" | "mergeFormat" | "plainText";
export interface WordClipboardPoint { readonly chunkId: string; readonly nodeId: string; readonly offset: number }
export interface WordClipboardRange { readonly anchor: WordClipboardPoint; readonly focus: WordClipboardPoint }
/** Keep valid UTF-16 pairs while removing Office separators and isolated surrogates. */
export function cleanWordClipboardText(value: string): string {
  return value.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffc]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/g, "");
}
/** The native paragraph-mark embed has no user text width. */
export function wordParagraphContentEnd(node:WordNodeView):number{const last=node.runs?.[node.runs.length-1];return last?.embed?.kind==="paragraph-mark"?last.from:node.text?.length??0;}
