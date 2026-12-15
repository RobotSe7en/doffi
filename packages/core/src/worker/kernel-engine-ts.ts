import { semanticSelection, selectSemanticTargets } from "../kernel/semantic-slice.js";
import { DocumentError } from "../errors.js";
import { z } from "zod";
import { createDocumentKernel } from "../kernel/document-kernel.js";
import type { ChunkProjectionSnapshot, KernelActorOptions, KernelCodecKind, KernelCompactionOptions, KernelEngine, KernelApplyResult, OpEnvelope, SemanticSliceQuery, SuggestionBranchCommand, ViewportProjectionRequest } from "../kernel/types.js";
import { decodeChunkManifest, decodeChunkSnapshot, encodeChunkSnapshot, encodeKernelValue, validateKernelValue } from "../chunk-package/codec.js";
import { decodeSyncFrame } from "../chunk-package/sync-codec.js";
import { ChunkIdSchema, SuggestionBranchIdSchema, VersionVectorSchema, ItemSpanSchema, ItemRangeAnchorSchema } from "../chunk-package/schema.js";
import { plain, consumeKernelInputBudget, checkKernelMessage, kernelTransportConfig } from "./protocol.js";

export interface KernelEngineOptions extends KernelActorOptions { readonly codecKind?: KernelCodecKind; readonly wasmFactory?: () => KernelEngine }
const itemAliases = z.strictObject({ prefix: z.enum(["word", "presentation"]), roots: z.record(ChunkIdSchema, z.string().min(1).max(1024)) }).optional();
const suggestionCommand = z.union([
  z.strictObject({ kind: z.enum(["acceptBranch", "rejectBranch"]), branchId: SuggestionBranchIdSchema, itemAliases }),
  z.strictObject({ kind: z.enum(["acceptHunk", "rejectHunk"]), branchId: SuggestionBranchIdSchema, hunkId: z.string().min(1), itemAliases }),
  z.strictObject({ kind: z.enum(["acceptHunk", "rejectHunk"]), branchId: SuggestionBranchIdSchema, hunkIds: z.array(z.string().min(1)).min(1).max(100_000), itemAliases }),
]);
const compactionOptions = z.strictObject({ confirmedVector: VersionVectorSchema, protectedSpans: z.array(ItemSpanSchema).optional(), activeAnchors: z.array(ItemRangeAnchorSchema).optional() });
export function createKernelEngine(options: KernelEngineOptions = { actorId: "kernel" }): KernelEngine {
  if (options.codecKind === "wasm-single-thread") {
    if (!options.wasmFactory) throw new DocumentError("UnsupportedFeature", "The single-thread WASM kernel has not been loaded.");
    const engine = options.wasmFactory();
    if (engine.codecKind !== "wasm-single-thread") throw new DocumentError("InvalidOperation", "WASM factory returned a different codec kind.");
    return engine;
  }
  if (options.codecKind !== undefined && options.codecKind !== "ts-pure") throw new DocumentError("UnsupportedFeature", "Unknown kernel codec kind.");
  return new TypeScriptKernelEngine(options);
}
class TypeScriptKernelEngine implements KernelEngine {
  readonly codecKind = "ts-pure" as const;
  private kernel;
  private summary: Awaited<ReturnType<KernelEngine["openPackage"]>> | undefined;
  private disposed = false;
  private registered = new Set<string>();
  private readonly loaded = new Set<string>();
  constructor(private readonly options: KernelActorOptions) { this.kernel = createDocumentKernel(options); }
  private ready(): void { if (this.disposed) throw new DocumentError("InvalidOperation", "Kernel engine is disposed."); }
  async openPackage(bytes: Uint8Array): ReturnType<KernelEngine["openPackage"]> {
    this.ready(); const manifest = decodeChunkManifest(bytes);
    let initialClock = Math.max(this.options.initialClock ?? 0, manifest.allocationHighWater?.clock ?? 0);
    for (const entry of Object.values(manifest.chunkIndex)) initialClock = Math.max(initialClock, entry.compactedClock ?? 0);
    const persistedSequence = Object.prototype.hasOwnProperty.call(manifest.versionVector, this.options.actorId) ? manifest.versionVector[this.options.actorId]! : 0;
    this.kernel = createDocumentKernel({ ...this.options, initialSequence: Math.max(this.options.initialSequence ?? 0, persistedSequence, manifest.allocationHighWater?.actors[this.options.actorId] ?? 0), initialClock }); this.loaded.clear();
    this.summary = { documentId: manifest.documentId, kind: manifest.kind, chunkIds: Object.keys(manifest.chunkIndex), outline: manifest.outline };
    this.registered = new Set(this.summary.chunkIds);
    return this.summary;
  }
  async registerChunk(chunkId: string): Promise<void> {
    this.ready(); ChunkIdSchema.parse(chunkId);
    if (!this.summary || this.registered.has(chunkId)) throw new DocumentError("InvalidOperation", "Open a package and register a new chunk identity.");
    this.registered.add(chunkId);
  }
  async releaseChunk(chunkId: string): Promise<boolean> {
    this.ready();
    if (!this.loaded.has(chunkId) || !this.kernel.releaseChunk(chunkId)) return false;
    this.loaded.delete(chunkId);
    return true;
  }
  async loadChunk(chunkId: string, bytes: Uint8Array): Promise<ChunkProjectionSnapshot> {
    this.ready(); const snapshot = decodeChunkSnapshot(bytes);
    if (snapshot.chunkId !== chunkId || this.summary && !this.registered.has(chunkId)) throw new DocumentError("InvalidDocument", "Chunk does not match the requested package entry.");
    this.kernel.loadDecodedChunk(snapshot); this.loaded.add(chunkId); return this.kernel.projectChunk(chunkId);
  }
  async readOutline(): ReturnType<KernelEngine["readOutline"]> { this.ready(); return this.summary?.outline ?? []; }
  private query(query: ViewportProjectionRequest): readonly ChunkProjectionSnapshot[] {
    if (!plain(query) || Object.keys(query).some(key => key !== "chunkIds" && key !== "branchId") || !Array.isArray(query.chunkIds) || !query.chunkIds.every(id => typeof id === "string" && id.length > 0) || query.branchId !== undefined && query.branchId !== "main" && (typeof query.branchId !== "string" || !query.branchId.startsWith("sug:"))) throw new DocumentError("InvalidOperation", "Invalid semantic slice query.");
    if (query.chunkIds.some(id => !this.loaded.has(id))) throw new DocumentError("InvalidOperation", "A requested chunk has not been loaded.");
    return query.chunkIds.map(id => this.kernel.projectChunk(id, query.branchId));
  }
  async querySemanticSlice(query: SemanticSliceQuery): ReturnType<KernelEngine["querySemanticSlice"]> {
    this.ready();
    if (plain(query) && "targets" in query) {
      const selection = semanticSelection.parse(query);
      for (const target of selection.targets) if (!this.loaded.has(target.chunkId))
        throw new DocumentError("InvalidOperation", "A semantic target has not been loaded.");
      return { chunks: selectSemanticTargets(this.kernel, selection.targets, selection.branchId) };
    }
    return { chunks: this.query(query as ViewportProjectionRequest) };
  }
  async applyLocalOps(ops: readonly OpEnvelope[]): Promise<KernelApplyResult> { this.ready(); if (!consumeKernelInputBudget(ops)) checkKernelMessage(ops, kernelTransportConfig()); return this.kernel.applyLocalOps(ops); }
  async applyRemoteFrame(bytes: Uint8Array): ReturnType<KernelEngine["applyRemoteFrame"]> {
    this.ready(); const frame = decodeSyncFrame(bytes);
    if (frame.kind === "opBatch") return this.kernel.applyDecodedRemoteOps(frame.operations);
    const empty = { applied: 0, changedChunkIds: [], versionVector: this.kernel.versionVector(), operations: [] };
    if (frame.kind === "chunkSnapshot") {
      const id = frame.snapshot.chunkId;
      if (!this.registered.has(id) || !this.loaded.has(id)) throw new DocumentError("InvalidOperation", "Resynchronization requires a registered, loaded chunk.");
      return this.kernel.rehydrateDecodedCompactedChunk(frame.snapshot);
    }
    if (frame.kind === "resyncRequired") return { ...empty, resyncChunkIds: frame.chunkIds };
    if (frame.kind === "presence") return { ...empty, presence: frame.presence };
    if (frame.kind === "chunkRequest") return { ...empty, requestedChunkIds: frame.chunkIds };
    return empty;
  }
  async manageSuggestionBranch(command: SuggestionBranchCommand): Promise<KernelApplyResult> { this.ready(); suggestionCommand.parse(command); return this.kernel.manageSuggestionBranch(command); }
  async revertAgentRun(runId: string): Promise<KernelApplyResult> { this.ready(); if (typeof runId !== "string" || !runId) throw new DocumentError("InvalidOperation", "Agent run identity is required."); return this.kernel.revertAgentRun(runId); }
  async projectViewport(request: ViewportProjectionRequest): ReturnType<KernelEngine["projectViewport"]> {
    this.ready(); return { frame: encodeKernelValue({ chunks: this.query(request) }), chunkIds: request.chunkIds };
  }
  async exportChunkSnapshot(chunkId: string): Promise<Uint8Array> { this.ready(); return encodeChunkSnapshot(this.kernel.exportChunkForCodec(chunkId)); }
  async compact(options?: KernelCompactionOptions): ReturnType<KernelEngine["compact"]> { this.ready(); if (options !== undefined) { validateKernelValue(options); compactionOptions.parse(options); } return this.kernel.compact(options ?? { confirmedVector: {} }); }
  async dispose(): Promise<void> { this.disposed = true; this.kernel = createDocumentKernel(this.options); this.summary = undefined; this.registered.clear(); this.loaded.clear(); }
}
