import { decodeText } from "../document/package.js";
import { assetDigest, validateAssetFormat } from "../document/assets.js";
import { decodeChunkManifest, encodeChunkManifest, decodeOpLogFrame, encodeOpLogFrame, encodeStyleTokens, encodeThemeCss, encodeSuggestionOverlay, decodeSuggestionOverlay } from "../chunk-package/codec.js";
import { decodeWorkbookTile } from "./codec.js";
import type { WorkbookV3PackageStore } from "./types.js";
import type { ChunkManifest, ChunkStyleTokens } from "../chunk-package/schema.js";
/** Host/test adapter for binary tile snapshots; Phase 1's generic snapshot store stays unchanged. */
export class InMemoryWorkbookChunkStore implements WorkbookV3PackageStore {
    readonly managesAssetIndex = true;
    private manifest: ChunkManifest;
    private readonly chunks = new Map<string, {
        snapshot: Uint8Array;
        deltas: Uint8Array[];
    }>();
    private readonly assets = new Map<string, Uint8Array>();
    private readonly overlays = new Map<string, Uint8Array>();
    private tokens = encodeStyleTokens({ colors: {}, fonts: {}, styles: {}, numbering: {} });
    private themeCss = "";
    constructor(manifest: ChunkManifest = { formatVersion: 2, documentId: "workbook-v3", kind: "workbook", outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} }) { this.manifest = decodeChunkManifest(encodeChunkManifest(manifest)); }
    async readManifest(): Promise<Uint8Array> { return encodeChunkManifest(this.manifest); }
    async writeManifest(bytes: Uint8Array): Promise<void> {
        const next = decodeChunkManifest(bytes);
        if (next.kind !== "workbook" || next.documentId !== this.manifest.documentId)
            throw new Error("Workbook identity mismatch.");
        this.manifest = { ...next, chunkIndex: Object.fromEntries(Object.entries(next.chunkIndex).map(([id, entry]) => [id, { ...entry, ...this.manifest.chunkIndex[id] }])), assetIndex: { ...this.manifest.assetIndex, ...next.assetIndex } };
    }
    async readStyles() { return { tokens: JSON.parse(decodeText(this.tokens)) as ChunkStyleTokens, themeCss: this.themeCss }; }
    async writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void> { this.tokens = encodeStyleTokens(tokens); this.themeCss = decodeText(encodeThemeCss(themeCss)); }
    async readChunk(id: string): Promise<{
        snapshot?: Uint8Array;
        opLog?: Uint8Array;
    }> { this.indexed(id); const value = this.chunks.get(id); return value ? { snapshot: value.snapshot.slice(), ...(value.deltas.length ? { opLog: encodeOpLogFrame(value.deltas.flatMap(bytes => decodeOpLogFrame(bytes))) } : {}) } : {}; }
    async writeChunkDelta(id: string, bytes: Uint8Array): Promise<void> {
        this.indexed(id);
        const ops = decodeOpLogFrame(bytes);
        if (ops.some(op => op.chunkId !== id))
            throw new Error("Delta identity mismatch.");
        const value = this.chunks.get(id);
        if (!value)
            throw new Error("Missing base tile.");
        value.deltas.push(bytes.slice());
    }
    async commitChunkSnapshot(id: string, bytes: Uint8Array, clock: number): Promise<void> {
        this.indexed(id);
        decodeWorkbookTile(bytes);
        if (!Number.isSafeInteger(clock) || clock < 0 || clock < (this.manifest.chunkIndex[id]!.compactedClock ?? 0))
            throw new Error("Invalid compaction clock.");
        const sha256 = assetDigest(bytes);
        this.chunks.set(id, { snapshot: bytes.slice(), deltas: [] });
        this.manifest = { ...this.manifest, chunkIndex: { ...this.manifest.chunkIndex, [id]: { ...this.manifest.chunkIndex[id]!, sha256, byteLength: bytes.length, compactedClock: clock } } };
    }
    async putAsset(bytes: Uint8Array, mimeType: string) {
        if (!(bytes instanceof Uint8Array) || !mimeType)
            throw new Error("Invalid asset.");
        validateAssetFormat({ path: "assets/upload", mimeType, sha256: "0".repeat(64) }, bytes);
        const sha256 = assetDigest(bytes);
        if (!this.assets.has(sha256))
            this.assets.set(sha256, bytes.slice());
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
