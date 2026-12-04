import { decodeChunkManifest, decodeOpLogFrame, encodeStyleTokens, encodeThemeCss, DocumentError } from "@doffi/core";
import type { ChunkPackageStore, ChunkStyleTokens, OpEnvelope } from "@doffi/core";
/** Candidate writes are isolated from the host's authoritative package. No
 * digest or durable snapshot is produced while validating an Agent patch. */
export class DetachedChunkStore implements ChunkPackageStore {
    readonly managesAssetIndex = false;
    readonly operations: OpEnvelope[] = [];
    private manifest?: Uint8Array;
    private styles?: {
        tokens: ChunkStyleTokens;
        themeCss: string;
    };
    private readonly chunks = new Map<string, {
        snapshot?: Uint8Array;
        opLog?: Uint8Array;
    }>();
    private readonly overlays = new Map<string, Uint8Array>();
    constructor(readonly source: ChunkPackageStore) { }
    async readManifest(): Promise<Uint8Array> { return (this.manifest ?? await this.source.readManifest()).slice(); }
    async writeManifest(bytes: Uint8Array): Promise<void> { decodeChunkManifest(bytes); this.manifest = bytes.slice(); }
    async readStyles(): Promise<{
        tokens: ChunkStyleTokens;
        themeCss: string;
    }> { const data = this.styles ?? await this.source.readStyles(); return { tokens: JSON.parse(JSON.stringify(data.tokens)) as ChunkStyleTokens, themeCss: data.themeCss }; }
    async writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void> { const encodedTokens = encodeStyleTokens(tokens), encodedTheme = encodeThemeCss(themeCss); this.styles = { tokens: JSON.parse(new TextDecoder().decode(encodedTokens)) as ChunkStyleTokens, themeCss: new TextDecoder().decode(encodedTheme) }; }
    async readChunk(id: string): Promise<{
        snapshot?: Uint8Array;
        opLog?: Uint8Array;
    }> {
        const item = this.chunks.get(id) ?? await this.source.readChunk(id);
        return { ...(item.snapshot ? { snapshot: new Uint8Array(item.snapshot) } : {}), ...(item.opLog ? { opLog: new Uint8Array(item.opLog) } : {}) };
    }
    async writeChunkDelta(id: string, bytes: Uint8Array): Promise<void> {
        const ops = decodeOpLogFrame(bytes);
        if (ops.some(op => op.chunkId !== id))
            throw new DocumentError("InvalidDocument", "Candidate delta belongs to another chunk.");
        const data = await this.readChunk(id), next = new Uint8Array((data.opLog?.length ?? 0) + bytes.length);
        if (data.opLog)
            next.set(data.opLog);
        next.set(bytes, data.opLog?.length ?? 0);
        this.chunks.set(id, { ...(data.snapshot ? { snapshot: data.snapshot } : {}), opLog: next });
        this.operations.push(...ops);
    }
    async commitChunkSnapshot(id: string, bytes: Uint8Array, _clock: number): Promise<void> { this.chunks.set(id, { snapshot: bytes.slice() }); }
    async readRange(sha: string, offset: number, length: number): Promise<Uint8Array> { return this.source.readRange(sha, offset, length); }
    async resolvePlayableUrl(sha: string, mime: string): Promise<string | undefined> { return this.source.resolvePlayableUrl?.(sha, mime); }
    async putAsset(): Promise<never> { throw new DocumentError("UnsupportedFeature", "Agent patches cannot upload media bytes."); }
    async listOverlays(): Promise<readonly string[]> { return [...new Set([...await this.source.listOverlays?.() ?? [], ...this.overlays.keys()])]; }
    async readOverlay(id: string): Promise<Uint8Array | undefined> { return this.overlays.get(id)?.slice() ?? this.source.readOverlay?.(id); }
    async writeOverlay(id: string, bytes: Uint8Array): Promise<void> { this.overlays.set(id, bytes.slice()); }
}
export function sameVector(a: Readonly<Record<string, number>>, b: Readonly<Record<string, number>>): boolean {
    const keys = new Set([...Object.keys(a), ...Object.keys(b)]);
    return [...keys].every(key => (a[key] ?? 0) === (b[key] ?? 0));
}
export async function assertPackageVersion(store: Pick<ChunkPackageStore, "readManifest">, documentId: string, vector: Readonly<Record<string, number>>): Promise<void> {
    const manifest = decodeChunkManifest(await store.readManifest());
    if (manifest.documentId !== documentId || !sameVector(manifest.versionVector, vector))
        throw new DocumentError("RevisionConflict", "The document changed while preparing an Agent patch.");
}
