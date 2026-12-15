import { withNativeLimits } from "./native-limits.js";
import { assembleWordPackage, createDocumentKernel, createWordChunkPlan, decodeChunkManifest, encodeChunkManifest, encodeChunkSnapshot, openContentModelFromCas, projectWordChunk, readChunkPackage, readIndexedChunk, readWordStyles, setWordStyles, wordChunkAssetReferences, DocumentError } from "@doffi/core";
import type { AssetStreamProvider, ChunkManifest, ChunkStore, WordCasReference, WordChunkModelOptions, WordChunkView, WordPackageStore } from "@doffi/core";
import { importDocxModel } from "./docx-import.js";
import type { DocxImportOptions, DocxImportReport } from "./docx-import.js";
import { exportDocx } from "./docx-export.js";
import type { DocxExportOptions, DocxExportResult } from "./docx-export.js";
export interface DocxChunkImportOptions extends DocxImportOptions, Omit<WordChunkModelOptions, "assets"> {
}
export interface DocxChunkImportResult {
  readonly manifest: ChunkManifest;
  readonly report: DocxImportReport;
  readonly chunkIds: readonly string[];
}
export interface DocxChunkExportOptions extends DocxExportOptions {
}
function writable(store: ChunkStore & AssetStreamProvider): WordPackageStore {
  const value = store as Partial<WordPackageStore>;
  if (!value.writeManifest || !value.writeStyles || !value.readStyles)
    throw new DocumentError("UnsupportedFeature", "The Word storage adapter must read/write shared styles and manifest bytes.");
  return store as WordPackageStore;
}
/** Reuse the native importer once; partition its result, with no second OOXML mapper. */
export async function importDocxToChunkedPackage(bytes: Uint8Array, store: ChunkStore & AssetStreamProvider, options: DocxChunkImportOptions): Promise<DocxChunkImportResult> {
  options = withNativeLimits("docx", options);
  const target = writable(store), { blocksPerChunk, tableRowsPerChunk, ...nativeOptions } = options, { model, report } = importDocxModel(bytes, nativeOptions, true), assets: Record<string, WordCasReference> = {}, dedup = new Map<string, {
    sha256: string;
    byteLength: number;
  }>();
  for (const descriptor of model.snapshot().manifest.assets) {
    let asset = dedup.get(descriptor.sha256);
    if (!asset) {
      const source = model.getAsset?.(descriptor.path);
      if (!source)
        throw new DocumentError("AssetUnavailable", "An imported Word resource is missing.");
      asset = await target.putAsset(source, descriptor.mimeType);
      if (asset.sha256 !== descriptor.sha256)
        throw new DocumentError("InvalidDocument", "CAS provider returned an inconsistent Word resource digest.");
      dedup.set(descriptor.sha256, asset);
    }
    assets[descriptor.path] = { ...asset, mimeType: descriptor.mimeType, path: descriptor.path };
  }
  const plan = createWordChunkPlan(model, { assets, ...(blocksPerChunk === undefined ? {} : { blocksPerChunk }), ...(tableRowsPerChunk === undefined ? {} : { tableRowsPerChunk }) }, true);
  await target.writeManifest(encodeChunkManifest(plan.manifest));
  await target.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) {
    let clock = snapshot.stateCheckpoint?.clock ?? 0;
    for (const op of snapshot.operations) clock = Math.max(clock, op.clock);
    await target.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), clock);
  }
  return { manifest: decodeChunkManifest(await target.readManifest()), report, chunkIds: plan.styles.word.chunks.map(chunk => chunk.chunkId) };
}
/** Sequential chunk assembly is confined to the native export boundary. */
export async function exportChunkedPackageToDocx(store: ChunkStore & AssetStreamProvider, options: DocxChunkExportOptions = {}): Promise<DocxExportResult> {
  options = withNativeLimits("docx", options);
  const target = writable(store), { manifest } = await readChunkPackage(target), storedStyles = await target.readStyles(), sourceStyles = readWordStyles(storedStyles.tokens, storedStyles.themeCss);
  const assets = { ...sourceStyles.word.assets };
  const styles = setWordStyles(sourceStyles.tokens, sourceStyles.themeCss, { ...sourceStyles.word, assets });
  async function* chunks(): AsyncGenerator<WordChunkView> {
    for (const descriptor of sourceStyles.word.chunks) {
      const snapshot = await readIndexedChunk(store, manifest, descriptor.chunkId), kernel = createDocumentKernel({ actorId: "word-native-export", allowDirectCommit: true });
      kernel.loadDecodedChunk(snapshot);
      const view = projectWordChunk(kernel.projectChunk(descriptor.chunkId), sourceStyles);
      for (const ref of wordChunkAssetReferences(view)) assets[ref.path] = ref;
      yield view;
    }
  }
  const files = await assembleWordPackage(manifest.documentId, styles, chunks(), new Map());
  const model = await openContentModelFromCas(files, store, styles.word.assets, { kind: "document", limits: options.limits! });
  return exportDocx(model, options);
}
