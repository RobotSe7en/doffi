/** Phase 1 contracts are additive. V1 document/session contracts remain independent. */
export type ActorKind = "human" | "agent" | "system";
export type BranchId = "main" | `sug:${string}`;
export interface ItemId { readonly actor: string; readonly seq: number }
export type VersionVector = Readonly<Record<string, number>>;
export type KernelValue = null | boolean | number | string | readonly KernelValue[] | { readonly [key: string]: KernelValue };
export interface ItemSpan { readonly start: ItemId; readonly length: number }
export interface ItemRangeAnchor {
  readonly kind: "item-range"; readonly chunkId: string;
  /** Inclusive range endpoints; collapsed anchors instead retain the two
   * surrounding gap items. Bias chooses the side of text inserted at the gap. */
  readonly start: ItemId; readonly end: ItemId;
  readonly bias: "after" | "before"; readonly quoteFallback: string;
  readonly collapsed?: true;
  /** Original membership distinguishes deleted targets from later replacement text. */
  readonly originalSpans?: readonly ItemSpan[];
}
export interface MovableContainerAnchor { readonly kind: "node-item"; readonly nodeId: string }
export interface CellCoordinateAnchor { readonly kind: "cell-coord"; readonly sheetId: string; readonly row: number; readonly col: number }
export type KernelAnchor = ItemRangeAnchor | MovableContainerAnchor | CellCoordinateAnchor;
export type KernelMarkKey = "bold" | "italic" | "underline" | "strike" | "background" | "color" | "fontSize" | "ascii" | "hAnsi" | "eastAsia" | "cs" | "hyperlink" | "revision"
  | "dstrike" | "underlineStyle" | "underlineColor" | "verticalAlign" | "fontVariant" | "textTransform" | "letterSpacing" | "charScale" | "charPosition" | "vanish" | "emphasis" | "charBorder" | "runShading" | "kerning" | "snapToGrid" | "openTypeLigatures" | "openTypeNumSpacing" | "openTypeNumForm" | "openTypeStylisticSet" | "openTypeContextualAlternates" | "csFontSize" | "csBold" | "csItalic" | "langVal" | "langEastAsia" | "langBidi" | "textOutline" | "textShadow" | "textGlow" | "textReflection" | "textFillGradient" | "textBevel" | "text3d" | "eastAsianCombine" | "eastAsianVertical" | "fitText" | "textOutlineEffect" | "textShadowEffect" | "textEmboss" | "textImprint" ;
export type KernelOpPayload =
  | { readonly kind: "text-insert"; readonly left: ItemId | null; readonly right: ItemId | null; readonly text: string }
  | { readonly kind: "text-delete"; readonly spans: readonly ItemSpan[] }
  | { readonly kind: "text-restore"; readonly spans: readonly ItemSpan[]; readonly deletion: ItemId }
  | { readonly kind: "mark"; readonly start: ItemId; readonly end: ItemId; readonly key: KernelMarkKey; readonly value: KernelValue; readonly expand: "none" | "before" | "after" | "both"; readonly context?: readonly ItemSpan[] }
  | { readonly kind: "tree-create"; readonly nodeId: string; readonly parentId: string | null; readonly position: string; readonly nodeKind: string }
  | { readonly kind: "tree-move"; readonly nodeId: string; readonly parentId: string | null; readonly position: string }
  | { readonly kind: "tree-delete"; readonly nodeId: string; readonly deleted: boolean }
  | { readonly kind: "map-set"; readonly nodeId: string; readonly key: string; readonly value: KernelValue }
  | { readonly kind: "map-delete"; readonly nodeId: string; readonly key: string }
  | { readonly kind: "suggestion-status"; readonly branchId: `sug:${string}`; readonly hunkIds: readonly string[]; readonly status: "accepted" | "rejected";
      readonly acceptedOps?: readonly { readonly hunkId: string; readonly opId: ItemId }[] };
export interface OpEnvelope {
  readonly opId: ItemId; readonly clock: number; readonly chunkId: string;
  readonly branchId: BranchId; readonly actorKind: ActorKind;
  readonly agentRunId?: string; readonly payload: KernelOpPayload;
  /** Optimistic preconditions checked at the host commit and review boundaries,
   * never during replica replay. null means an unwritten register. */
  readonly condition?: { readonly previous?: ItemId | null; readonly nodeId?: string; readonly spans?: readonly ItemSpan[]; readonly marks?: readonly ItemId[] };
}
export interface ActorPresence {
  readonly actorId: string; readonly actorKind: ActorKind; readonly displayName?: string;
  readonly chunkId?: string; readonly anchor?: KernelAnchor; readonly agentRunId?: string;
  readonly status?: "idle" | "typing" | "thinking";
}
export interface SyncTransport {
  connect(documentId: string): Promise<void>;
  sendSyncFrame(frame: Uint8Array): void;
  sendPresence(presence: ActorPresence): void;
  onSyncFrame(listener: (frame: Uint8Array) => void): () => void;
  onPresence(listener: (presence: ActorPresence) => void): () => void;
  disconnect(): void;
}
export interface ChunkStore {
  readManifest(): Promise<Uint8Array>;
  readChunk(chunkId: string): Promise<{ snapshot?: Uint8Array; opLog?: Uint8Array }>;
  writeChunkDelta(chunkId: string, opLogAppend: Uint8Array): Promise<void>;
  commitChunkSnapshot(chunkId: string, snapshot: Uint8Array, compactedClock: number): Promise<void>;
  listOverlays?(): Promise<readonly string[]>;
  readOverlay?(branchId: string): Promise<Uint8Array | undefined>;
  writeOverlay?(branchId: string, bytes: Uint8Array): Promise<void>;
}
export interface AssetStreamProvider {
  readRange(sha256: string, offset: number, length: number): Promise<Uint8Array>;
  resolvePlayableUrl?(sha256: string, mimeType: string): Promise<string | undefined>;
  putAsset(bytes: Uint8Array, mimeType: string): Promise<{ readonly sha256: string; readonly byteLength: number }>;
}
export interface KernelOutlineEntry { readonly nodeId: string; readonly chunkId: string; readonly title: string; readonly level: number }
export type DocumentOutline = readonly KernelOutlineEntry[];
export const KERNEL_SNAPSHOT_FORMAT_VERSION = 3 as const;
export type CheckpointId = readonly [actor: number, seq: number];
export type CheckpointSpan = readonly [actor: number, startSeq: number, length: number];
export type CheckpointStamp = readonly [actor: number, seq: number, clock: number];
export interface KernelTextCheckpointV3 {
  readonly runs: readonly {
    readonly start: CheckpointId; readonly text: string; readonly length?: number;
    readonly parent: CheckpointId | null; readonly side: "left" | "right";
    readonly rightOrigin: CheckpointId | null; readonly leftOrigin: CheckpointId | null;
    readonly deletions: readonly CheckpointId[]; readonly compacted?: boolean;
  }[];
  readonly restoredDeletions: readonly CheckpointId[];
  readonly restoredRanges?: readonly { readonly deletion: CheckpointId; readonly spans: readonly CheckpointSpan[] }[];
}
export type KernelTreeCheckpointNode = readonly [
  nodeId: string, parentId: string | null, position: string, nodeKind: string,
  deleted: 0 | 1, actor: number, seq: number, clock: number,
  ...tail: [] | [CheckpointStamp | null] | [CheckpointStamp | null, CheckpointStamp]
];
export type KernelLwwRegisterTuple = readonly [
  key: string, actor: number, seq: number, clock: number, ...entry: [0] | [1, KernelValue]
];
export type KernelPeritextMarkTuple = readonly [
  actor: number, seq: number, clock: number, startActor: number, startSeq: number, endActor: number, endSeq: number,
  key: KernelMarkKey, value: KernelValue, ...extension: [] | [0 | 1 | 2 | 3] | [0 | 1 | 2 | 3, readonly CheckpointSpan[]]
];
export interface KernelChunkStateCheckpoint {
  readonly actors: readonly string[];
  readonly clock?: number;
  readonly seen: readonly CheckpointSpan[];
  readonly text?: KernelTextCheckpointV3;
  readonly tree?: readonly KernelTreeCheckpointNode[];
  readonly map?: readonly (readonly [nodeId: string, registers: readonly KernelLwwRegisterTuple[]])[];
  readonly marks?: readonly KernelPeritextMarkTuple[];
}
export interface KernelChunkSnapshot {
  readonly formatVersion: typeof KERNEL_SNAPSHOT_FORMAT_VERSION; readonly chunkId: string;
  readonly operations: readonly OpEnvelope[]; readonly versionVector: VersionVector;
  readonly stateCheckpoint?: KernelChunkStateCheckpoint;
}
export interface KernelTextRun { readonly start: ItemId; readonly text: string; readonly deleted: boolean; readonly length?: number }
export interface KernelTreeNode { readonly nodeId: string; readonly parentId: string | null; readonly position: string; readonly nodeKind: string; readonly deleted: boolean }
export interface KernelMarkProjection { readonly from: number; readonly to: number; readonly key: KernelMarkKey; readonly value: KernelValue }
export interface SuggestionHunk {
  readonly hunkId: string; readonly branchId: `sug:${string}`; readonly chunkId: string;
  readonly operation: OpEnvelope; readonly status: "pending" | "accepted" | "rejected";
}
export interface ChunkProjectionSnapshot {
  readonly chunkId: string; readonly text: string; readonly runs: readonly KernelTextRun[];
  readonly marks: readonly KernelMarkProjection[]; readonly nodes: readonly KernelTreeNode[];
  readonly properties: Readonly<Record<string, Readonly<Record<string, KernelValue>>>>;
  readonly suggestions: readonly SuggestionHunk[];
}
export interface KernelApplyResult { readonly applied: number; readonly changedChunkIds: readonly string[]; readonly versionVector: VersionVector; readonly operations: readonly OpEnvelope[] }
export interface KernelSyncDelta extends KernelApplyResult { readonly presence?: ActorPresence; readonly resyncChunkIds?: readonly string[]; readonly requestedChunkIds?: readonly string[] }
export interface OpenKernelSummary { readonly documentId: string; readonly kind: "document" | "presentation" | "workbook"; readonly chunkIds: readonly string[]; readonly outline: DocumentOutline }
export type SemanticDefinitionKind = "style" | "name" | "table" | "rule" | "master";
export type SemanticTarget =
  | { readonly kind: "paragraph" | "object"; readonly chunkId: string; readonly nodeId: string }
  | { readonly kind: "definition"; readonly chunkId: string; readonly definition: SemanticDefinitionKind; readonly id: string; readonly sheetId?: string | undefined }
  | { readonly kind: "cells"; readonly chunkId: string; readonly sheetId: string; readonly row: number; readonly column: number; readonly rows: number; readonly columns: number };
export type SemanticSliceQuery = ViewportProjectionRequest | {
  readonly targets: readonly SemanticTarget[];
  readonly branchId?: BranchId;
};
export interface SemanticSliceResult { readonly chunks: readonly ChunkProjectionSnapshot[] }
export interface ViewportProjectionRequest { readonly chunkIds: readonly string[]; readonly branchId?: BranchId }
/** Binary frame buffer ownership moves to the receiver when sent over Worker RPC. */
export interface ViewportProjectionTransfer { readonly frame: Uint8Array; readonly chunkIds: readonly string[] }
export type SuggestionBranchCommand = {
  /** Formats with persistent ItemId references in opaque map values. */
  readonly itemAliases?: { readonly prefix: "word" | "presentation"; readonly roots: Readonly<Record<string, string>> };
} & (
  | { readonly kind: "acceptBranch" | "rejectBranch"; readonly branchId: `sug:${string}` }
  | { readonly kind: "acceptHunk" | "rejectHunk"; readonly branchId: `sug:${string}`; readonly hunkId: string }
  | { readonly kind: "acceptHunk" | "rejectHunk"; readonly branchId: `sug:${string}`; readonly hunkIds: readonly string[] });
export interface CompactionStats { readonly runsBefore: number; readonly runsAfter: number; readonly tombstonesRemoved: number }
export interface KernelActorOptions {
  readonly actorId: string; readonly actorKind?: ActorKind; readonly allowDirectCommit?: boolean;
  /** Host-persisted high-water marks reserve IDs without pretending unloaded operations were received. */
  readonly initialSequence?: number; readonly initialClock?: number;
}
export interface KernelOpOptions { readonly branchId?: BranchId; readonly agentRunId?: string }
export interface KernelCompactionOptions { readonly confirmedVector: VersionVector; readonly protectedSpans?: readonly ItemSpan[]; readonly activeAnchors?: readonly ItemRangeAnchor[] }
/** Synchronous pure document state; no transport, storage, agent loop or global room state. */
export interface DocumentKernel {
  registerChunk(chunkId: string): void;
  releaseChunk(chunkId: string): boolean;
  createLocalOp(chunkId: string, payload: KernelOpPayload, options?: KernelOpOptions): OpEnvelope;
  applyLocalOps(operations: readonly OpEnvelope[]): KernelApplyResult;
  applyRemoteOps(operations: readonly OpEnvelope[]): KernelApplyResult;
  projectChunk(chunkId: string, branchId?: BranchId): ChunkProjectionSnapshot;
  exportChunk(chunkId: string): KernelChunkSnapshot;
  loadChunk(snapshot: KernelChunkSnapshot): void;
  rehydrateCompactedChunk(snapshot: KernelChunkSnapshot): KernelApplyResult;
  manageSuggestionBranch(command: SuggestionBranchCommand): KernelApplyResult;
  revertAgentRun(agentRunId: string): KernelApplyResult;
  compact(options: KernelCompactionOptions): CompactionStats;
  versionVector(): VersionVector;
  chunkIds(): readonly string[];
}
export type KernelCodecKind = "ts-pure" | "wasm-single-thread";
/** Pure request/response data boundary. No DOM, closures or shared-memory frames. */
export interface KernelEngine {
  readonly codecKind: KernelCodecKind;
  openPackage(manifestBytes: Uint8Array): Promise<OpenKernelSummary>;
  registerChunk(chunkId: string): Promise<void>;
  /** Evict an unmodified, replayable base and retain its registered identity. */
  releaseChunk(chunkId: string): Promise<boolean>;
  loadChunk(chunkId: string, bytes: Uint8Array): Promise<ChunkProjectionSnapshot>;
  readOutline(): Promise<DocumentOutline>;
  querySemanticSlice(query: SemanticSliceQuery): Promise<SemanticSliceResult>;
  applyLocalOps(ops: readonly OpEnvelope[]): Promise<KernelApplyResult>;
  applyRemoteFrame(frameBytes: Uint8Array): Promise<KernelSyncDelta>;
  manageSuggestionBranch(command: SuggestionBranchCommand): Promise<KernelApplyResult>;
  revertAgentRun(agentRunId: string): Promise<KernelApplyResult>;
  projectViewport(request: ViewportProjectionRequest): Promise<ViewportProjectionTransfer>;
  exportChunkSnapshot(chunkId: string): Promise<Uint8Array>;
  compact(options?: KernelCompactionOptions): Promise<CompactionStats>;
  dispose(): Promise<void>;
}
