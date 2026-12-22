import { DEFAULT_OFFICE_FILE_BYTES } from "@doffi/office";
import { DocumentError, InMemoryChunkStore, InMemoryWorkbookChunkStore, decodeChunkManifest } from "@doffi/core";
import type { ChunkPackageStore, ChunkStyleTokens, ChunkManifest } from "@doffi/core";
export interface ChunkedPackageEnvelope {
    readonly format: "doffi-chunked-envelope";
    readonly version: 1;
    readonly manifestBase64: string;
    readonly tokens: ChunkStyleTokens;
    readonly themeCss: string;
    readonly chunks: readonly {
        readonly chunkId: string;
        readonly snapshotBase64?: string;
        readonly opLogBase64?: string;
    }[];
    readonly assets: readonly {
        readonly sha256: string;
        readonly mimeType: string;
        readonly bytesBase64: string;
    }[];
    readonly overlays?: readonly {
        readonly branchId: string;
        readonly bytesBase64: string;
    }[];
}
export function emptyChunkPackage(kind: ChunkManifest["kind"], documentId: string): ChunkPackageStore {
    const manifest: ChunkManifest = { formatVersion: 2, documentId, kind, outline: [], chunkIndex: {}, assetIndex: {}, versionVector: {} };
    return kind === "workbook" ? new InMemoryWorkbookChunkStore(manifest) : new InMemoryChunkStore(manifest);
}
function decode(value: string, quota: number): Uint8Array {
    // A repeated four-character group can overflow the regexp stack on large assets.
    if (typeof value !== "string" || value.length % 4 !== 0 || value.length > Math.ceil(quota / 3) * 4 ||
        !/^[A-Za-z0-9+/]*={0,2}$/.test(value) || Buffer.byteLength(value, "base64") > quota)
        throw new DocumentError("InvalidDocument", "Envelope binary is invalid or exceeds its byte budget.");
    return new Uint8Array(Buffer.from(value, "base64"));
}
/** A bounded explicit interchange envelope for stdin/stdout and file consumers.
 * Normal library APIs continue to accept lazy host stores directly. */
export async function readChunkedPackageEnvelope(input: ChunkedPackageEnvelope, maxBytes: number = DEFAULT_OFFICE_FILE_BYTES): Promise<ChunkPackageStore> {
    if (!input || input.format !== "doffi-chunked-envelope" || input.version !== 1 || !Array.isArray(input.chunks) || !Array.isArray(input.assets) || !Number.isSafeInteger(maxBytes) || maxBytes < 1)
        throw new DocumentError("InvalidDocument", "Invalid chunked package envelope.");
    let used = 0;
    const binary = (value: string): Uint8Array => { const data = decode(value, maxBytes - used); used += data.length; return data; }, manifestBytes = binary(input.manifestBase64), manifest = decodeChunkManifest(manifestBytes), store = manifest.kind === "workbook" ? new InMemoryWorkbookChunkStore(manifest) : new InMemoryChunkStore(manifest);
    await store.writeStyles(input.tokens, input.themeCss);
    used += Buffer.byteLength(JSON.stringify(input.tokens) + input.themeCss);
    if (used > maxBytes)
        throw new DocumentError("ResourceLimitExceeded", "Envelope styles exceed their byte budget.");
    const seen = new Set<string>();
    for (const chunk of input.chunks) {
        if (seen.has(chunk.chunkId) || !manifest.chunkIndex[chunk.chunkId])
            throw new DocumentError("InvalidDocument", "Duplicate or unindexed envelope chunk.");
        seen.add(chunk.chunkId);
        if (chunk.snapshotBase64 !== undefined)
            await store.commitChunkSnapshot(chunk.chunkId, binary(chunk.snapshotBase64), manifest.chunkIndex[chunk.chunkId]!.compactedClock ?? 0);
        if (chunk.opLogBase64 !== undefined)
            await store.writeChunkDelta(chunk.chunkId, binary(chunk.opLogBase64));
    }
    for (const id of Object.keys(manifest.chunkIndex))
        if (!seen.has(id))
            throw new DocumentError("InvalidDocument", "Envelope is missing a declared chunk.");
    const assets = new Set<string>();
    for (const asset of input.assets) {
        const ref = manifest.assetIndex[asset.sha256];
        if (!ref || assets.has(asset.sha256) || ref.mimeType !== asset.mimeType)
            throw new DocumentError("InvalidDocument", "Invalid envelope asset identity.");
        assets.add(asset.sha256);
        const data = binary(asset.bytesBase64);
        if (data.length !== ref.byteLength)
            throw new DocumentError("InvalidDocument", "Envelope asset length mismatch.");
        const uploaded = await store.putAsset(data, asset.mimeType);
        if (uploaded.sha256 !== asset.sha256)
            throw new DocumentError("InvalidDocument", "Envelope asset digest mismatch.");
    }
    for (const sha of Object.keys(manifest.assetIndex))
        if (!assets.has(sha))
            throw new DocumentError("AssetUnavailable", "Envelope is missing an authorized asset.");
    for (const overlay of input.overlays ?? [])
        await store.writeOverlay?.(overlay.branchId, binary(overlay.bytesBase64));
    return store;
}
export async function writeChunkedPackageEnvelope(store: ChunkPackageStore, maxBytes: number = DEFAULT_OFFICE_FILE_BYTES): Promise<ChunkedPackageEnvelope> {
    if (!Number.isSafeInteger(maxBytes) || maxBytes < 1)
        throw new DocumentError("InvalidOperation", "Invalid envelope output byte budget.");
    const manifestBytes = await store.readManifest(), manifest = decodeChunkManifest(manifestBytes), styles = await store.readStyles();
    let used = manifestBytes.length + Buffer.byteLength(JSON.stringify(styles.tokens) + styles.themeCss);
    if (used > maxBytes)
        throw new DocumentError("ResourceLimitExceeded", "Envelope metadata exceeds its byte budget.");
    const encode = (data: Uint8Array): string => {
        used += data.length;
        if (used > maxBytes)
            throw new DocumentError("ResourceLimitExceeded", "Envelope output exceeds its byte budget.");
        return Buffer.from(data.buffer, data.byteOffset, data.byteLength).toString("base64");
    }, chunks: ChunkedPackageEnvelope["chunks"][number][] = [], assets: ChunkedPackageEnvelope["assets"][number][] = [], overlays: {
        branchId: string;
        bytesBase64: string;
    }[] = [];
    for (const chunkId of Object.keys(manifest.chunkIndex)) {
        const item = await store.readChunk(chunkId);
        chunks.push({ chunkId, ...item.snapshot ? { snapshotBase64: encode(item.snapshot) } : {}, ...item.opLog ? { opLogBase64: encode(item.opLog) } : {} });
    }
    for (const [sha256, ref] of Object.entries(manifest.assetIndex))
        assets.push({ sha256, mimeType: ref.mimeType, bytesBase64: encode(await store.readRange(sha256, 0, ref.byteLength)) });
    for (const branchId of await store.listOverlays?.() ?? []) {
        const data = await store.readOverlay?.(branchId);
        if (data)
            overlays.push({ branchId, bytesBase64: encode(data) });
    }
    return { format: "doffi-chunked-envelope", version: 1, manifestBase64: Buffer.from(manifestBytes).toString("base64"), ...styles, chunks, assets, ...overlays.length ? { overlays } : {} };
}
