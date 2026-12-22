import { decodeText } from "../../document/package.js";
import { assetDigest, validateAssetFormat } from "../../document/assets.js";
import { serializeOwnedManifest, decodeChunkManifest, encodeChunkManifest, decodeOpLogFrame, encodeOpLogFrame, encodeStyleTokens, encodeThemeCss, encodeSuggestionOverlay, decodeSuggestionOverlay } from "../../chunk-package/codec.js";
import { decodeWorkbookTile } from "./codec.js";
import type { WorkbookPackageStore } from "./types.js";
import type { ChunkManifest, ChunkStyleTokens } from "../../chunk-package/schema.js";
/** Host/test adapter for binary tile snapshots; Phase 1's generic snapshot store stays unchanged. */
export class InMemoryWorkbookChunkStore implements WorkbookPackageStore {
    readonly managesAssetIndex = true;
    private manifest: ChunkManifest;
    private manifestDirty = true;
    private manifestBytes!: Uint8Array;
    private readonly chunks = new Map<string, {
        snapshot: Uint8Array;
        deltas: Uint8Array[];
    }>();
    private readonly changed = new Set<string>();
    /** Includes compacted stamps and pending deltas, independent of snapshot hashes. */
    async changedChunkIds(): Promise<readonly string[]> { return [...this.changed]; }
    private readonly assets = new Map<string, Uint8Array>();
    private readonly overlays = new Map<string, Uint8Array>();
    private tokens = encodeStyleTokens({ colors: {}, fonts: {}, styles: {}, numbering: {} });
    private themeCss = "";
    constructor(manifest: ChunkManifest = { formatVersion: 2, documentId: "workbook-v3", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }) { this.manifest = decodeChunkManifest(encodeChunkManifest(manifest)); }
    async readManifest(): Promise<Uint8Array> { if (this.manifestDirty) { this.manifestBytes = serializeOwnedManifest(this.manifest); this.manifestDirty = false; } return this.manifestBytes.slice(); }
    async writeManifest(bytes: Uint8Array): Promise<void> {
        const next = decodeChunkManifest(bytes);
        if (next.kind !== "workbook" || next.documentId !== this.manifest.documentId)
            throw new Error("Workbook identity mismatch.");
        this.manifestDirty = true;
        this.manifest = { ...next, chunkIndex: Object.fromEntries(Object.entries(next.chunkIndex).map(([id, entry]) => [id, { ...entry, ...this.manifest.chunkIndex[id] }])), assetIndex: { ...this.manifest.assetIndex, ...next.assetIndex } };
    }
    async readStyles() { return { tokens: JSON.parse(decodeText(this.tokens)) as ChunkStyleTokens, themeCss: this.themeCss }; }
    async writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void> { this.tokens = encodeStyleTokens(tokens); this.themeCss = decodeText(encodeThemeCss(themeCss)); }
    async readChunk(id: string): Promise<{
        snapshot?: Uint8Array;
        opLog?: Uint8Array;
    }> { this.indexed(id); const value = this.chunks.get(id); return value ? { snapshot: value.snapshot.slice(), ...(value.deltas.length ? { opLog: concatenateDeltas(value.deltas) } : {}) } : {}; }
    async writeChunkDelta(id: string, bytes: Uint8Array): Promise<void> {
        this.indexed(id);
        const ops = decodeOpLogFrame(bytes);
        if (ops.some(op => op.chunkId !== id))
            throw new Error("Delta identity mismatch.");
        const value = this.chunks.get(id);
        if (!value)
            throw new Error("Missing base tile.");
        value.deltas.push(bytes.slice());
        this.changed.add(id);
    }
    async commitChunkSnapshot(id: string, bytes: Uint8Array, clock: number): Promise<void> {
        this.indexed(id);
        const tile = decodeWorkbookTile(bytes);
        if (!Number.isSafeInteger(clock) || clock < 0 || clock < (this.manifest.chunkIndex[id]!.compactedClock ?? 0))
            throw new Error("Invalid compaction clock.");
        const sha256 = assetDigest(bytes);
        // A tile stores only the winning main-cell stamps. Metadata, overlays,
        // concurrent tail and identities not represented by this exact snapshot
        // remain durable deltas, including appends made since the caller read.
        const deltas: Uint8Array[] = [];
        for (const frame of this.chunks.get(id)?.deltas ?? []) {
            const operations = decodeOpLogFrame(frame), tail = operations.filter(op => {
                if (op.clock > clock || op.branchId !== "main" || op.payload.kind !== "map-set" || op.payload.key !== "cell") return true;
                const value = op.payload.value as unknown as { row?: number; column?: number };
                if (!value || !Number.isSafeInteger(value.row) || !Number.isSafeInteger(value.column) || (value.row! >>> 8) !== tile.tileRow || (value.column! >>> 5) !== tile.tileCol) return true;
                const stamp = tile.clocks.get(value.row! % 256 + value.column! % 32 * 256);
                return !stamp || stamp.actor !== op.opId.actor || stamp.seq !== op.opId.seq;
            });
            if (tail.length) deltas.push(tail.length === operations.length ? frame : encodeOpLogFrame(tail));
        }
        this.chunks.set(id, { snapshot: bytes.slice(), deltas });
        if (tile.clocks.size || deltas.length || clock) this.changed.add(id);
        else this.changed.delete(id);
        this.manifestDirty = true;
        this.manifest = { ...this.manifest, chunkIndex: { ...this.manifest.chunkIndex, [id]: { ...this.manifest.chunkIndex[id]!, sha256, byteLength: bytes.length, compactedClock: clock } } };
    }
    async putAsset(bytes: Uint8Array, mimeType: string) {
        if (!(bytes instanceof Uint8Array) || !mimeType)
            throw new Error("Invalid asset.");
        validateAssetFormat({ path: "assets/upload", mimeType, sha256: "0".repeat(64) }, bytes);
        const sha256 = assetDigest(bytes);
        if (!this.assets.has(sha256))
            this.assets.set(sha256, bytes.slice());
        this.manifestDirty = true;
        this.manifest = { ...this.manifest, assetIndex: { ...this.manifest.assetIndex, [sha256]: { mimeType, byteLength: bytes.length } } };
        return { sha256, byteLength: bytes.length };
    }
    async readRange(sha256: string, offset: number, length: number): Promise<Uint8Array> {
        const bytes = this.assets.get(sha256);
        if (!bytes)
            throw new Error("Unknown asset.");
        if (!Number.isSafeInteger(offset) || !Number.isSafeInteger(length) || offset < 0 || length < 0 || offset + length > bytes.length)
            throw new Error("Invalid asset range.");
        return bytes.slice(offset, offset + length);
    }
    async listOverlays(): Promise<readonly string[]> { return [...this.overlays.keys()]; }
    async readOverlay(branchId: string): Promise<Uint8Array | undefined> { return this.overlays.get(branchId)?.slice(); }
    async writeOverlay(branchId: string, bytes: Uint8Array): Promise<void> {
        const overlay = decodeSuggestionOverlay(bytes);
        if (overlay.branchId !== branchId)
            throw new Error("Overlay mismatch.");
        this.overlays.set(branchId, encodeSuggestionOverlay(overlay));
    }
    private indexed(id: string): void {
        if (!Object.prototype.hasOwnProperty.call(this.manifest.chunkIndex, id))
            throw new Error("Unindexed tile.");
    }
}

/** OpLog frames are self-delimiting; preserve their validated bytes verbatim. */
function concatenateDeltas(deltas: readonly Uint8Array[]): Uint8Array {
    const bytes = new Uint8Array(deltas.reduce((size, delta) => size + delta.length, 0));
    let offset = 0;
    for (const delta of deltas) { bytes.set(delta, offset); offset += delta.length; }
    return bytes;
}
