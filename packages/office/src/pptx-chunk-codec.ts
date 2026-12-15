import { withNativeLimits } from "./native-limits.js";
import { attachPptxMedia, detachPptxMedia, mediaOwner } from "./pptx-v3/media-codec.js";
import { encodeUtf8, decodeUtf8 } from "./ooxml/codecs.js";
import { replayPptxNativeResiduals } from "./pptx-v3/native-residual.js";
import { assemblePresentationPackage, createDocumentKernel, createPresentationChunkPlan, decodeChunkManifest, encodeChunkManifest, encodeChunkSnapshot, openDocument, presentationStore, projectSlideChunk, readChunkPackage, readIndexedChunk, readPresentationStyles, slideChunkAssetReferences, DocumentError } from "@doffi/core";
import type { AssetStreamProvider, ChunkManifest, ChunkStore, PresentationCasReference, PresentationNativeResidual, SlideChunkView } from "@doffi/core";
import { importPptx, importPptxModel } from "./pptx-import.js";
import type { PptxImportOptions } from "./pptx-import.js";
import { exportPptx } from "./pptx-export.js";
import type { PptxExportOptions, PptxExportResult } from "./pptx-export.js";
export interface PptxChunkImportResult {
    readonly manifest: ChunkManifest;
    readonly chunkIds: readonly string[];
}
/** Native OOXML mapping remains first-party and single-sourced. */
export async function importPptxToChunkedPackage(bytes: Uint8Array, store: ChunkStore & AssetStreamProvider, options: PptxImportOptions): Promise<PptxChunkImportResult> {
    options = withNativeLimits("pptx", options);
    const target = presentationStore(store), detached = detachPptxMedia(bytes, options), model = importPptxModel(detached.bytes, options), assets: Record<string, PresentationCasReference> = {}, dedup = new Map<string, {
        readonly sha256: string;
        readonly byteLength: number;
    }>();
    // importPptx/openDocument have validated every container before this CAS boundary.
    for (const descriptor of model.snapshot().manifest.assets) {
        let asset = dedup.get(descriptor.sha256);
        if (!asset) {
            const source = model.getAsset?.(descriptor.path);
            if (!source)
                throw new DocumentError("AssetUnavailable", "Imported presentation media is absent.");
            asset = await target.putAsset(source, descriptor.mimeType);
            if (asset.sha256 !== descriptor.sha256)
                throw new DocumentError("InvalidDocument", "CAS returned an inconsistent presentation media digest.");
            dedup.set(descriptor.sha256, asset);
        }
        assets[descriptor.path] = { ...asset, path: descriptor.path, mimeType: descriptor.mimeType };
    }
    const media = new Map<string, PresentationCasReference>(), uploaded = new WeakMap<Uint8Array, PresentationCasReference>();
    for (const item of detached.media) {
        // Multiple slides may share the same OPC part. Transfer its buffer once.
        const owner = mediaOwner(model, item);
        let ref = uploaded.get(item.bytes);
        if (!ref) {
            const asset = await target.putAsset(item.bytes, item.mimeType);
            ref = { ...asset, mimeType: item.mimeType, path: `assets/${asset.sha256}.${item.mimeType.split("/")[1]}` };
            uploaded.set(item.bytes, ref);
        }
        media.set(owner, ref);
        assets[ref.path] = ref;
    }
    const nativeResiduals: PresentationNativeResidual[] = [];
    for (const fragment of model.snapshot().metadata.presentation!.nativePreview ?? [])
        if (fragment.feature !== "emf-image") {
            const data = encodeUtf8(fragment.xml), asset = await target.putAsset(data, "application/vnd.doffi.pptx-fragment+xml");
            nativeResiduals.push({ feature: fragment.feature, ownerId: fragment.ownerId, part: fragment.part, ...asset, mimeType: "application/vnd.doffi.pptx-fragment+xml" });
        }
    const plan = createPresentationChunkPlan(model, { assets, nativeResiduals, media }, true);
    for (const ref of nativeResiduals)
        plan.manifest.assetIndex[ref.sha256] = { mimeType: ref.mimeType, byteLength: ref.byteLength };
    await target.writeManifest(encodeChunkManifest(plan.manifest));
    for (const snapshot of plan.snapshots) {
        let clock = snapshot.stateCheckpoint?.clock ?? 0;
        for (const op of snapshot.operations) clock = Math.max(clock, op.clock);
        await target.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), clock);
    }
    await target.writeStyles(plan.styles.tokens, plan.styles.themeCss);
    // Some stores persist bytes only. Snapshot commits in indexing stores have
    // already advanced the vector, possibly including detached media operations.
    const manifest = decodeChunkManifest(await target.readManifest());
    let changed = false;
    for (const [actor, seq] of Object.entries(plan.manifest.versionVector)) {
        if ((manifest.versionVector[actor] ?? 0) >= seq) continue;
        manifest.versionVector[actor] = seq;
        changed = true;
    }
    if (changed) await target.writeManifest(encodeChunkManifest(manifest));
    return { manifest, chunkIds: plan.styles.presentation.slides.map(slide => slide.chunkId) };
}
/** Sequential current-source projection; only actually referenced media is fetched. */
export async function exportChunkedPackageToPptx(store: ChunkStore & AssetStreamProvider, options: PptxExportOptions & { readonly verifyReopen?: boolean } = {}): Promise<PptxExportResult> {
    options = withNativeLimits("pptx", options);
    const target = presentationStore(store), { manifest } = await readChunkPackage(target), stored = await target.readStyles(), sourceStyles = readPresentationStyles(stored.tokens, stored.themeCss);
    const assets = { ...sourceStyles.presentation.assets }, residuals = [...sourceStyles.presentation.nativeResiduals ?? []];
    async function* slides(): AsyncGenerator<SlideChunkView> {
        for (const descriptor of sourceStyles.presentation.slides) {
            const snapshot = await readIndexedChunk(store, manifest, descriptor.chunkId), kernel = createDocumentKernel({ actorId: "presentation-native-export", allowDirectCommit: true });
            kernel.loadDecodedChunk(snapshot);
            const view = projectSlideChunk(kernel.projectChunk(descriptor.chunkId), sourceStyles);
            if (view.descriptor.deleted) continue;
            for (const ref of slideChunkAssetReferences(view)) assets[ref.path] = ref;
            for (const ref of (view.records.nativeResiduals ?? []) as unknown as PresentationNativeResidual[]) residuals.push(ref);
            yield view;
        }
    }
    type Fragment = Parameters<typeof replayPptxNativeResiduals>[2][number];
    const fragments: Fragment[] = [];
    const files = new Map(await assemblePresentationPackage(manifest.documentId, sourceStyles, slides(), undefined, fragments)), declared = JSON.parse(decodeUtf8(files.get("manifest.json")!)) as {
        assets: {
            path: string;
        }[];
    }, cache = new Map<string, Uint8Array>();
    for (const { path } of declared.assets) {
        const ref = assets[path]!;
        let bytes = cache.get(ref.sha256);
        if (!bytes) {
            bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
            if (bytes.length !== ref.byteLength)
                throw new DocumentError("AssetUnavailable", "Presentation CAS media range is incomplete.");
            cache.set(ref.sha256, bytes);
        }
        files.set(path, bytes);
    }
    for (const ref of residuals) {
        const data = await store.readRange(ref.sha256, 0, ref.byteLength);
        if (data.length !== ref.byteLength)
            throw new DocumentError("AssetUnavailable", "A native presentation fragment range is incomplete.");
        fragments.push({ feature: ref.feature as Exclude<Fragment["feature"], "emf-image">, ownerId: ref.ownerId, part: ref.part, xml: decodeUtf8(data) });
    }
    const original = openDocument(files, { kind: "presentation", ...(options.limits ? { limits: options.limits } : {}) });
    files.clear(); cache.clear();
    const output = exportPptx(original, options);
    const bytes = attachPptxMedia(replayPptxNativeResiduals(output.bytes, original, fragments, options), original, options);
    if (options.verifyReopen) {
        const verificationOptions = { ...options, documentId: manifest.documentId, mode: "compatible" as const }, checked = detachPptxMedia(bytes, verificationOptions), reopened = openDocument(importPptx(checked.bytes, verificationOptions), { kind: "presentation", ...(options.limits ? { limits: options.limits } : {}) });
        if (reopened.snapshot().metadata.presentation!.slides.length !== original.snapshot().metadata.presentation!.slides.length || checked.media.length !== original.snapshot().metadata.presentation!.objects.filter(object => original.getNode(object.nodeId)?.attributes["data-office-media-src"]).length)
            throw new DocumentError("InvalidDocument", "The native presentation failed its current-source reopen check.");
    }
    return { ...output, bytes };
}
