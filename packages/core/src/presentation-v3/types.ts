import type { Annotation } from "../contracts/annotations.js";
import type { PresentationDocumentMetadata, PresentationMetadata, PresentationObject } from "../contracts/presentation.js";
import type { ChunkManifest, ChunkStyleTokens } from "../chunk-package/schema.js";
import type { ChunkPackageStore } from "../chunk-package/store.js";
import type { ChunkProjectionSnapshot, ItemId, ItemRangeAnchor, KernelChunkSnapshot, KernelValue, OpEnvelope, SuggestionHunk } from "../kernel/types.js";
import type { DeepReadonly } from "../runtime.js";
export type PresentationPackageStore = ChunkPackageStore;
export interface PresentationCasReference {
    readonly sha256: string;
    readonly mimeType: string;
    readonly byteLength: number;
    readonly path: string;
    readonly posterSha256?: string;
    readonly naturalWidth?: number;
    readonly naturalHeight?: number;
}
export type PresentationSourceNode = {
    readonly kind: "text";
    readonly text: string;
} | {
    readonly kind: "element";
    readonly tagName: string;
    readonly attributes: Readonly<Record<string, string>>;
    readonly children: readonly PresentationSourceNode[];
} | {
    readonly kind: "slide-slot";
    readonly chunkId: string;
};
export interface SlideChunkDescriptor {
    readonly commentCount?: number;
    readonly notesMasterId?: string;
    readonly chunkId: string;
    readonly slideId: string;
    readonly rootNodeId: string;
    readonly position: string;
    readonly slide: DeepReadonly<PresentationMetadata["slides"][number]>;
    readonly deleted?: boolean;
}
export interface PresentationNativeResidual {
    readonly feature: string;
    readonly ownerId: string;
    readonly part: string;
    readonly sha256: string;
    readonly mimeType: string;
    readonly byteLength: number;
}
export interface PresentationSharedData {
    readonly nativeResiduals?: readonly PresentationNativeResidual[];
    readonly catalogOperations?: Readonly<Record<string, OpEnvelope>>;
    readonly metadata: DeepReadonly<PresentationDocumentMetadata>;
    readonly shell: PresentationSourceNode;
    readonly slides: readonly SlideChunkDescriptor[];
    readonly stylePaths: readonly string[];
    readonly assets: Readonly<Record<string, PresentationCasReference>>;
    readonly collaboration?: {
        readonly pendingHunks?: import("../kernel/review-index.js").ReviewDirectory;
        readonly branchChunks: Readonly<Record<string, readonly string[]>>;
        readonly agentRunChunks: Readonly<Record<string, readonly string[]>>;
    };
}
export interface PresentationStyles {
    readonly backgrounds?: ReadonlyMap<string, import("./definitions.js").PresentationBackground>;
    readonly tokens: ChunkStyleTokens;
    readonly themeCss: string;
    readonly presentation: PresentationSharedData;
}
export interface SlideNodeView {
    readonly nodeId: string;
    readonly sourceIdentity: boolean;
    readonly tagName: string;
    readonly attributes: Readonly<Record<string, string>>;
    readonly properties: Readonly<Record<string, KernelValue>>;
    readonly parentId: string | null;
    readonly children: readonly SlideNodeView[];
    readonly text?: string;
    readonly from?: number;
    readonly to?: number;
}
export interface SlideAnnotation {
    readonly replies?: readonly DeepReadonly<import("../contracts/annotations.js").AnnotationReply>[];
    readonly annotationId: string;
    readonly anchor: ItemRangeAnchor | {
        readonly kind: "node-item";
        readonly nodeId: string;
    };
    readonly body: string;
    readonly status: "open" | "resolved" | "closed" | "needs_reanchor";
    readonly format: "classic" | "modern";
    readonly original?: DeepReadonly<Annotation>;
    readonly reanchored?: boolean;
    readonly anchors?: readonly ItemRangeAnchor[];
    readonly ranges?: readonly {
        readonly nodeId: string;
        readonly from: number;
        readonly to: number;
    }[];
    readonly range?: {
        readonly nodeId: string;
        readonly from: number;
        readonly to: number;
    };
}
export interface SlideChunkView {
    readonly chartCss?: string;
    readonly chartDataVersions?: ReadonlyMap<string, string>;
    readonly chunkId: string;
    readonly descriptor: SlideChunkDescriptor;
    readonly roots: readonly SlideNodeView[];
    readonly nodes: ReadonlyMap<string, SlideNodeView>;
    readonly objects: readonly DeepReadonly<PresentationObject>[];
    readonly records: Readonly<Record<string, KernelValue>>;
    readonly annotations: readonly SlideAnnotation[];
    readonly suggestions: readonly SuggestionHunk[];
    readonly projection: ChunkProjectionSnapshot;
}
export interface PresentationChunkPlan {
    readonly manifest: ChunkManifest;
    readonly styles: PresentationStyles;
    readonly snapshots: readonly KernelChunkSnapshot[];
}
export interface PresentationV3ObjectInput {
    readonly object: DeepReadonly<PresentationObject>;
    readonly tagName?: string;
    readonly attributes?: Readonly<Record<string, string>>;
    readonly text?: string;
    readonly geometry?: {
        readonly x: number;
        readonly y: number;
        readonly width: number;
        readonly height: number;
        readonly rotation?: number;
        readonly flipH?: boolean;
        readonly flipV?: boolean;
    };
}
export const PRESENTATION_TEXT_START = "\u001e";
export const PRESENTATION_TEXT_END = "\u001f";
export const presentationValue = (value: unknown): KernelValue => value as KernelValue;
export const presentationItem = (start: ItemId, offset: number): ItemId => ({ actor: start.actor, seq: start.seq + offset });
