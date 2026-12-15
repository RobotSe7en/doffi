import { checkpointVector, filterSnapshotTail, mergeVector } from "./snapshot-history.js";
import { decodeText } from "../document/package.js";
import { assetDigest } from "../document/assets.js";
import { DocumentError } from "../errors.js";
import type { ActorPresence, AssetStreamProvider, ChunkStore, KernelChunkSnapshot, OpEnvelope, SyncTransport } from "../kernel/types.js";
import { ChunkIdSchema, SuggestionBranchIdSchema } from "./schema.js";
import type { ChunkManifest, ChunkStyleTokens } from "./schema.js";
import { serializeOwnedManifest, decodeChunkManifest, decodeChunkSnapshot, decodeOpLogFrame, decodeSuggestionOverlay, encodeChunkManifest, encodeOpLogFrame, encodeStyleTokens, encodeThemeCss } from "./codec.js";
import { decodeSyncFrame, encodeSyncFrame } from "./sync-codec.js";

/** Offline/test adapter. Hosts replace this with their authorized durable byte store. */
export class InMemoryChunkStore implements ChunkStore, AssetStreamProvider {
  readonly managesAssetIndex = true;
  private manifestBytes: Uint8Array;
  private manifestDirty = false;
  private lastAllocation?: { readonly actors: Record<string, number>; readonly clock: number };
  private manifest: ChunkManifest;
  private readonly snapshots = new Map<string, Uint8Array>();
  private readonly deltas = new Map<string, Uint8Array[]>();
  private readonly overlays = new Map<string, Uint8Array>();
  private readonly assets = new Map<string, { readonly bytes: Uint8Array; readonly mimeType: string }>();
  private tokens = '{"colors":{},"fonts":{},"styles":{},"numbering":{}}';
  private theme = "";
  constructor(manifest: ChunkManifest | Uint8Array) {
    this.manifestBytes = manifest instanceof Uint8Array ? manifest.slice() : encodeChunkManifest(manifest); this.manifest = decodeChunkManifest(this.manifestBytes);
  }
  async readManifest(): Promise<Uint8Array> {
    if (this.manifestDirty) { const bytes = serializeOwnedManifest(this.manifest); this.manifestBytes = bytes; this.manifestDirty = false; }
    return this.manifestBytes.slice();
  }
  async writeManifest(bytes: Uint8Array): Promise<void> {
    const next = decodeChunkManifest(bytes);
    if (next.documentId !== this.manifest.documentId || next.kind !== this.manifest.kind) throw new DocumentError("RevisionConflict", "A store cannot change document identity or kind.");
    const chunkIndex = { ...next.chunkIndex };
    for (const [id, entry] of Object.entries(this.manifest.chunkIndex)) if (chunkIndex[id]) {
      const update = chunkIndex[id]!;
      chunkIndex[id] = { ...update, ...entry, ...(entry.compactedVector || update.compactedVector
        ? { compactedVector: mergeVector(entry.compactedVector, update.compactedVector) } : {}) };
    }
    const versionVector = { ...this.manifest.versionVector }, highWater = this.allocationHighWater([]);
    for (const [actor, seq] of Object.entries(next.versionVector)) versionVector[actor] = Math.max(versionVector[actor] ?? 0, seq);
    for (const [actor, seq] of Object.entries(next.allocationHighWater?.actors ?? {})) highWater.actors[actor] = Math.max(highWater.actors[actor] ?? 0, seq);
    this.manifest = { ...next, chunkIndex, assetIndex: { ...next.assetIndex, ...this.manifest.assetIndex }, allocationHighWater: { actors: highWater.actors, clock: Math.max(highWater.clock, next.allocationHighWater?.clock ?? 0) }, versionVector };
    this.manifestDirty = true;
  }
  async writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void> { const nextTokens = encodeStyleTokens(tokens), nextTheme = encodeThemeCss(themeCss); this.tokens = decodeText(nextTokens); this.theme = decodeText(nextTheme); }
  // Only writeStyles accepts untrusted data. Reads copy its already validated
  // canonical JSON without repeating recursive schemas or CSS parsing.
  async readStyles(): Promise<{ readonly tokens: ChunkStyleTokens; readonly themeCss: string }> { return { tokens: JSON.parse(this.tokens) as ChunkStyleTokens, themeCss: this.theme }; }
  async readChunk(chunkId: string): Promise<{ snapshot?: Uint8Array; opLog?: Uint8Array }> {
    this.chunk(chunkId); const snapshot = this.snapshots.get(chunkId), frames = this.deltas.get(chunkId);
    let opLog: Uint8Array | undefined;
    if (frames?.length) { opLog = new Uint8Array(frames.reduce((sum, frame) => sum + frame.length, 0)); let offset = 0; for (const frame of frames) { opLog.set(frame, offset); offset += frame.length; } }
    return { ...(snapshot === undefined ? {} : { snapshot: snapshot.slice() }), ...(opLog === undefined ? {} : { opLog }) };
  }
  async writeChunkDelta(chunkId: string, opLogAppend: Uint8Array): Promise<void> {
    this.chunk(chunkId); const operations = decodeOpLogFrame(opLogAppend);
    if (operations.some(op => op.chunkId !== chunkId)) throw new DocumentError("InvalidDocument", "Delta operations belong to another chunk.");
    const next = { ...this.manifest, allocationHighWater: this.allocationHighWater(operations) };
    const frames = this.deltas.get(chunkId) ?? []; frames.push(opLogAppend.slice()); this.deltas.set(chunkId, frames); this.manifest = next; this.manifestDirty = true;
  }
  async commitChunkSnapshot(chunkId: string, snapshot: Uint8Array, compactedClock: number): Promise<void> {
    this.chunk(chunkId); const decoded = decodeChunkSnapshot(snapshot);
    if (decoded.chunkId !== chunkId || !Number.isSafeInteger(compactedClock) || compactedClock < 0) throw new DocumentError("InvalidDocument", "Snapshot identity or compaction clock is invalid.");
    const old = this.manifest.chunkIndex[chunkId]!;
    if (compactedClock < (old.compactedClock ?? 0)) throw new DocumentError("RevisionConflict", "Snapshot would move the compaction clock backwards.");
    // Exactly one digest at the durable snapshot boundary, never on reads or edits.
    const tail = filterSnapshotTail(decoded, (this.deltas.get(chunkId) ?? []).flatMap(frame => decodeOpLogFrame(frame)));
    const frames = tail.length ? [encodeOpLogFrame(tail)] : [];
    const sha256 = assetDigest(snapshot), compactedVector = checkpointVector(decoded.stateCheckpoint, old.compactedVector);
    const versionVector: Record<string, number> = Object.assign(Object.create(null) as Record<string, number>, this.manifest.versionVector);
    for (const [actor, seq] of Object.entries(decoded.versionVector)) versionVector[actor] = Math.max(versionVector[actor] ?? 0, seq);
    const next: ChunkManifest = { ...this.manifest, chunkIndex: { ...this.manifest.chunkIndex, [chunkId]: { ...old, sha256, byteLength: snapshot.length, compactedClock, ...(Object.keys(compactedVector).length ? { compactedVector } : {}) } }, versionVector, allocationHighWater: this.allocationHighWater(decoded.operations, decoded) };
    this.snapshots.set(chunkId, snapshot.slice()); this.deltas.set(chunkId, frames); this.manifest = next; this.manifestDirty = true;
  }
  async listOverlays(): Promise<readonly string[]> { return [...this.overlays.keys()].sort(); }
  async readOverlay(branchId: string): Promise<Uint8Array | undefined> { if (!SuggestionBranchIdSchema.safeParse(branchId).success) throw new DocumentError("InvalidOperation", "Invalid overlay identity."); return this.overlays.get(branchId)?.slice(); }
  async writeOverlay(branchId: string, bytes: Uint8Array): Promise<void> { const overlay = decodeSuggestionOverlay(bytes); if (overlay.branchId !== branchId) throw new DocumentError("InvalidDocument", "Overlay identity mismatch."); this.overlays.set(branchId, bytes.slice()); }
  async putAsset(bytes: Uint8Array, mimeType: string): Promise<{ readonly sha256: string; readonly byteLength: number }> {
    if (!(bytes instanceof Uint8Array) || !mimeType || mimeType.length > 1024) throw new DocumentError("InvalidOperation", "Invalid asset upload.");
    const sha256 = assetDigest(bytes), next = { ...this.manifest, assetIndex: { ...this.manifest.assetIndex, [sha256]: { mimeType, byteLength: bytes.length } } }, manifestBytes = encodeChunkManifest(next);
    if (!this.assets.has(sha256)) this.assets.set(sha256, { bytes: bytes.slice(), mimeType }); this.manifest = next; this.manifestBytes = manifestBytes; this.manifestDirty = false;
    return { sha256, byteLength: bytes.length };
  }
  async readRange(sha256: string, offset: number, length: number): Promise<Uint8Array> {
    const asset = this.assets.get(sha256); if (!asset) throw new DocumentError("AssetUnavailable", "Unknown CAS asset.");
    if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > asset.bytes.length) throw new DocumentError("InvalidOperation", "Asset range is outside its authorized bytes."); return asset.bytes.slice(offset, offset + length);
  }
  private chunk(chunkId: string): void { if (!ChunkIdSchema.safeParse(chunkId).success || !Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, chunkId)) throw new DocumentError("InvalidOperation", "Chunk is not indexed by this package."); }
  private allocationHighWater(operations: readonly OpEnvelope[], snapshot?: KernelChunkSnapshot): { readonly actors: Record<string, number>; readonly clock: number } {
    const cached = this.lastAllocation && this.manifest.allocationHighWater === this.lastAllocation;
    const actors: Record<string, number> = Object.assign(Object.create(null) as Record<string, number>, cached ? this.lastAllocation!.actors : this.manifest.versionVector);
    let clock = this.manifest.allocationHighWater?.clock ?? 0;
    const add = (actor: string, seq: number): void => { actors[actor] = Math.max(actors[actor] ?? 0, seq); };
    if (!cached) for (const [actor, seq] of Object.entries(this.manifest.allocationHighWater?.actors ?? {})) add(actor, seq);
    for (const op of operations) { add(op.opId.actor, op.opId.seq + (op.payload.kind === "text-insert" ? op.payload.text.length - 1 : 0)); clock = Math.max(clock, op.clock); }
    if (snapshot) {
      for (const [actor, seq] of Object.entries(snapshot.versionVector)) add(actor, seq);
      const base = snapshot.stateCheckpoint;
      if (base) {
        for (const [i, seq, length] of base.seen) add(base.actors[i]!, seq + length - 1);
        for (const r of base.text?.runs ?? []) add(base.actors[r.start[0]]!, r.start[1] + (r.length ?? r.text.length) - 1);
        clock = Math.max(clock, base.clock ?? 0);
      }
    }
    return this.lastAllocation = { actors, clock };
  }
}
/** Lazy open: only manifest and explicitly requested chunks are read. No media prefetch. */
export async function readChunkPackage(store: ChunkStore, chunkIds: readonly string[] = []): Promise<{ readonly manifest: ChunkManifest; readonly chunks: readonly KernelChunkSnapshot[] }> {
  const manifest = decodeChunkManifest(await store.readManifest()), chunks: KernelChunkSnapshot[] = [];
  for (const chunkId of chunkIds) chunks.push(await readIndexedChunk(store, manifest, chunkId));
  return { manifest, chunks };
}

/** Reuse an already validated manifest while streaming chunks, without reparsing
 * its full index per chunk. The host store still authorizes each read. */
export async function readIndexedChunk(store: Pick<ChunkStore, "readChunk">, manifest: Pick<ChunkManifest, "chunkIndex">, chunkId: string): Promise<KernelChunkSnapshot> {
    if (!Object.prototype.hasOwnProperty.call(manifest.chunkIndex, chunkId)) throw new DocumentError("InvalidOperation", "Requested chunk is not indexed.");
    const bytes = await store.readChunk(chunkId), snapshot = bytes.snapshot === undefined ? { formatVersion: 3 as const, chunkId, operations: [], versionVector: {} } : decodeChunkSnapshot(bytes.snapshot);
    if (snapshot.chunkId !== chunkId) throw new DocumentError("InvalidDocument", "Loaded snapshot identity mismatch.");
    const deltas = bytes.opLog ? decodeOpLogFrame(bytes.opLog) : [];
    if (deltas.some(op => op.chunkId !== chunkId)) throw new DocumentError("InvalidDocument", "Loaded delta identity mismatch.");
    const operations = filterSnapshotTail(snapshot, deltas);
    const versionVector: Record<string, number> = Object.assign(Object.create(null) as Record<string, number>, snapshot.versionVector), intervals = new Map<string, [number, number][]>();
    const interval = (actor: string, from: number, length: number): void => { const ranges = intervals.get(actor) ?? []; ranges.push([from, from + length - 1]); intervals.set(actor, ranges); };
    for (const op of [...snapshot.operations, ...operations]) interval(op.opId.actor, op.opId.seq, op.payload.kind === "text-insert" ? op.payload.text.length : 1);
    const base = snapshot.stateCheckpoint;
    if (base) for (const [i, seq, length] of base.seen) interval(base.actors[i]!, seq, length);
    for (const [actor, ranges] of intervals) { let confirmed = versionVector[actor] ?? 0; for (const [from, to] of ranges.sort(([a], [b]) => a - b)) { if (from > confirmed + 1) break; confirmed = Math.max(confirmed, to); } if (confirmed > 0) versionVector[actor] = confirmed; }
    return { ...snapshot, operations: [...snapshot.operations, ...operations], versionVector };

}

interface Endpoint { documentId?: string; readonly frames: Set<(frame: Uint8Array) => void>; readonly presences: Set<(presence: ActorPresence) => void> }
/** Deterministic memory relay for offline consumers and integration tests; no sockets or task runtime. */
export class InMemorySyncRelay {
  private readonly endpoints = new Set<Endpoint>();
  createTransport(): SyncTransport {
    const endpoint: Endpoint = { frames: new Set(), presences: new Set() }; this.endpoints.add(endpoint);
    const connected = (): string => { if (!endpoint.documentId) throw new DocumentError("InvalidOperation", "Transport is disconnected."); return endpoint.documentId; };
    return {
      connect: async documentId => { if (!documentId) throw new DocumentError("InvalidOperation", "Document identity is required."); endpoint.documentId = documentId; },
      sendSyncFrame: frame => { const documentId = connected(); for (const peer of this.endpoints) if (peer !== endpoint && peer.documentId === documentId) for (const listener of peer.frames) listener(frame.slice()); },
      sendPresence: presence => { const documentId = connected(), frame = encodeSyncFrame({ kind: "presence", presence }); for (const peer of this.endpoints) if (peer !== endpoint && peer.documentId === documentId) for (const listener of peer.presences) { const decoded = decodeSyncFrame(frame); if (decoded.kind === "presence") listener(decoded.presence); } },
      onSyncFrame: listener => { endpoint.frames.add(listener); return () => { endpoint.frames.delete(listener); }; },
      onPresence: listener => { endpoint.presences.add(listener); return () => { endpoint.presences.delete(listener); }; },
      disconnect: () => { delete endpoint.documentId; },
    };
  }
}
