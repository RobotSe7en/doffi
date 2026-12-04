import { attachPptxMedia, detachPptxMedia, mediaOwner } from "./pptx-v3/media-codec.js";
import { encodeUtf8, decodeUtf8 } from "./ooxml/codecs.js";
import { replayPptxNativeResiduals } from "./pptx-v3/native-residual.js";
import { assemblePresentationPackage, createDocumentKernel, createPresentationChunkPlan, decodeChunkManifest, encodeChunkManifest, encodeChunkSnapshot, openDocument, presentationStore, projectSlideChunk, readChunkPackage, readIndexedChunk, readPresentationStyles, setPresentationStyles, slideChunkAssetReferences, DocumentError } from "@doffi/core";
import type { AssetStreamProvider, ChunkManifest, ChunkStore, PresentationCasReference, PresentationNativeResidual, SlideChunkView } from "@doffi/core";
import { importPptx } from "./pptx-import.js";
import type { PptxImportOptions } from "./pptx-import.js";
import { exportPptx } from "./pptx-export.js";
import type { PptxExportOptions, PptxExportResult } from "./pptx-export.js";
export interface PptxChunkImportResult {
    readonly manifest: ChunkManifest;
    readonly chunkIds: readonly string[];
}
/** Native OOXML mapping remains first-party and single-sourced. */
export async function importPptxToChunkedPackage(bytes: Uint8Array, store: ChunkStore & AssetStreamProvider, options: PptxImportOptions): Promise<PptxChunkImportResult> {
    const target = presentationStore(store), detached = detachPptxMedia(bytes, options), files = importPptx(detached.bytes, options), model = openDocument(files, { kind: "presentation", ...(options.limits ? { limits: options.limits } : {}) }), assets: Record<string, PresentationCasReference> = {}, dedup = new Map<string, {
        readonly sha256: string;
        readonly byteLength: number;
    }>();
    // importPptx/openDocument have validated every container before this CAS boundary.
    for (const descriptor of model.snapshot().manifest.assets) {
        let asset = dedup.get(descriptor.sha256);
        if (!asset) {
            const source = files.get(descriptor.path);
            if (!source)
                throw new DocumentError("AssetUnavailable", "Imported presentation media is absent.");
            asset = await target.putAsset(source, descriptor.mimeType);
            if (asset.sha256 !== descriptor.sha256)
                throw new DocumentError("InvalidDocument", "CAS returned an inconsistent presentation media digest.");
            dedup.set(descriptor.sha256, asset);
        }
        assets[descriptor.path] = { ...asset, path: descriptor.path, mimeType: descriptor.mimeType };
    }
    const media = new Map<string, PresentationCasReference>();
    for (const item of detached.media) {
        const ownerId = mediaOwner(model, item), asset = await target.putAsset(item.bytes, item.mimeType), ref = { ...asset, mimeType: item.mimeType, path: `assets/${asset.sha256}.${item.mimeType.split("/")[1]}` };
        media.set(ownerId, ref);
        assets[ref.path] = ref;
    }
    const nativeResiduals: PresentationNativeResidual[] = [];
    for (const fragment of model.snapshot().metadata.presentation!.nativePreview ?? [])
        if (fragment.feature !== "emf-image") {
            const data = encodeUtf8(fragment.xml), asset = await target.putAsset(data, "application/vnd.doffi.pptx-fragment+xml");
            nativeResiduals.push({ feature: fragment.feature, ownerId: fragment.ownerId, part: fragment.part, ...asset, mimeType: "application/vnd.doffi.pptx-fragment+xml" });
        }
    const plan = createPresentationChunkPlan(model, { assets, nativeResiduals });
    for (const ref of nativeResiduals)
        plan.manifest.assetIndex[ref.sha256] = { mimeType: ref.mimeType, byteLength: ref.byteLength };
    await target.writeManifest(encodeChunkManifest(plan.manifest));
    await target.writeStyles(plan.styles.tokens, plan.styles.themeCss);
    for (const original of plan.snapshots) {
        if (!media.size) { await target.commitChunkSnapshot(original.chunkId, encodeChunkSnapshot(original), Math.max(0, ...original.operations.map(op => op.clock), original.textCheckpoint?.clock ?? 0)); continue; }
        const kernel = createDocumentKernel({ actorId: `presentation-import:${original.chunkId}`, actorKind: "system" });
        kernel.loadChunk(original);
        const nodes = new Set(kernel.projectChunk(original.chunkId).nodes.map(n => n.nodeId));
        for (const [owner, ref] of media)
            if (nodes.has(owner))
                kernel.applyLocalOps([
                    kernel.createLocalOp(original.chunkId, { kind: "map-set", nodeId: owner, key: "asset", value: ref as never }),
                    kernel.createLocalOp(original.chunkId, { kind: "map-set", nodeId: owner, key: "media", value: ref as never }),
                    kernel.createLocalOp(original.chunkId, { kind: "map-set", nodeId: owner, key: "attr:data-office-media-src", value: ref.path }),
                ]);
        const snapshot = kernel.exportChunk(original.chunkId);
        await target.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock), snapshot.textCheckpoint?.clock ?? 0));
    }
    return { manifest: decodeChunkManifest(await target.readManifest()), chunkIds: plan.styles.presentation.slides.map(slide => slide.chunkId) };
}
/** Sequential current-source projection; only actually referenced media is fetched. */
export async function exportChunkedPackageToPptx(store: ChunkStore & AssetStreamProvider, options: PptxExportOptions & { readonly verifyReopen?: boolean } = {}): Promise<PptxExportResult> {
    const target = presentationStore(store), { manifest } = await readChunkPackage(target), stored = await target.readStyles(), sourceStyles = readPresentationStyles(stored.tokens, stored.themeCss), views: SlideChunkView[] = [];
    for (const descriptor of sourceStyles.presentation.slides) {
        const snapshot = await readIndexedChunk(store, manifest, descriptor.chunkId), kernel = createDocumentKernel({ actorId: "presentation-native-export", allowDirectCommit: true });
        kernel.loadChunk(snapshot);
        views.push(projectSlideChunk(kernel.projectChunk(descriptor.chunkId), sourceStyles));
    }
    const styles = setPresentationStyles(sourceStyles.tokens, sourceStyles.themeCss, { ...sourceStyles.presentation, assets: { ...sourceStyles.presentation.assets, ...Object.fromEntries(views.flatMap(slideChunkAssetReferences).map(ref => [ref.path, ref])) } }), files = new Map(assemblePresentationPackage(manifest.documentId, styles, views)), declared = JSON.parse(decodeUtf8(files.get("manifest.json")!)) as {
        assets: {
            path: string;
        }[];
    }, cache = new Map<string, Uint8Array>();
    for (const { path } of declared.assets) {
        const ref = styles.presentation.assets[path]!;
        let bytes = cache.get(ref.sha256);
        if (!bytes) {
            bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
            if (bytes.length !== ref.byteLength)
                throw new DocumentError("AssetUnavailable", "Presentation CAS media range is incomplete.");
            cache.set(ref.sha256, bytes);
        }
        files.set(path, bytes);
    }
    const metadata = JSON.parse(decodeUtf8(files.get("metadata.json")!)), fragments = [...metadata.presentation.nativePreview ?? []];
    const residuals = [...sourceStyles.presentation.nativeResiduals ?? [], ...views.filter(v => !v.descriptor.deleted).flatMap(v => (v.records.nativeResiduals ?? []) as unknown as PresentationNativeResidual[])];
    for (const ref of residuals) {
        const data = await store.readRange(ref.sha256, 0, ref.byteLength);
        if (data.length !== ref.byteLength)
            throw new DocumentError("AssetUnavailable", "A native presentation fragment range is incomplete.");
        fragments.push({ feature: ref.feature, ownerId: ref.ownerId, part: ref.part, xml: decodeUtf8(data) });
    }
    metadata.presentation.nativePreview = [];
    files.set("metadata.json", encodeUtf8(JSON.stringify(metadata)));
    const original = openDocument(files, { kind: "presentation", ...(options.limits ? { limits: options.limits } : {}) });
    const output = exportPptx(original, options);
    const bytes = attachPptxMedia(replayPptxNativeResiduals(output.bytes, original, fragments, options), original, options);
    if (options.verifyReopen) {
        const verificationOptions = { ...options, documentId: manifest.documentId, mode: "compatible" as const }, checked = detachPptxMedia(bytes, verificationOptions), reopened = openDocument(importPptx(checked.bytes, verificationOptions), { kind: "presentation", ...(options.limits ? { limits: options.limits } : {}) });
        if (reopened.snapshot().metadata.presentation!.slides.length !== original.snapshot().metadata.presentation!.slides.length || checked.media.length !== original.snapshot().metadata.presentation!.objects.filter(object => original.getNode(object.nodeId)?.attributes["data-office-media-src"]).length)
            throw new DocumentError("InvalidDocument", "The native presentation failed its current-source reopen check.");
    }
    return { ...output, bytes };
}
