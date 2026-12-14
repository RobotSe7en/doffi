import { strFromU8 } from "fflate";
import { assembleWordPackage, createDocumentKernel, createWordChunkPlan, decodeChunkManifest, encodeChunkManifest, encodeChunkSnapshot, openDocument, projectWordChunk, readChunkPackage, readIndexedChunk, readWordStyles, setWordStyles, wordChunkAssetReferences, DocumentError } from "@doffi/core";
import type { AssetStreamProvider, ChunkManifest, ChunkStore, WordCasReference, WordChunkModelOptions, WordChunkView, WordPackageStore } from "@doffi/core";
import { importDocxWithReport } from "./docx-import.js";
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
  const target = writable(store), { blocksPerChunk, tableRowsPerChunk, ...nativeOptions } = options, result = importDocxWithReport(bytes, nativeOptions), model = openDocument(result.files, { kind: "document", ...(nativeOptions.limits ? { limits: nativeOptions.limits } : {}) }), assets: Record<string, WordCasReference> = {}, dedup = new Map<string, {
    sha256: string;
    byteLength: number;
  }>();
  for (const descriptor of model.snapshot().manifest.assets) {
    let asset = dedup.get(descriptor.sha256);
    if (!asset) {
      const source = result.files.get(descriptor.path);
      if (!source)
        throw new DocumentError("AssetUnavailable", "An imported Word resource is missing.");
      asset = await target.putAsset(source, descriptor.mimeType);
      if (asset.sha256 !== descriptor.sha256)
        throw new DocumentError("InvalidDocument", "CAS provider returned an inconsistent Word resource digest.");
      dedup.set(descriptor.sha256, asset);
    }
    assets[descriptor.path] = { ...asset, mimeType: descriptor.mimeType, path: descriptor.path };
  }
  const plan = createWordChunkPlan(model, { assets, ...(blocksPerChunk === undefined ? {} : { blocksPerChunk }), ...(tableRowsPerChunk === undefined ? {} : { tableRowsPerChunk }) });
  await target.writeManifest(encodeChunkManifest(plan.manifest));
  await target.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots)
    await target.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), Math.max(0, ...snapshot.operations.map(op => op.clock), snapshot.textCheckpoint?.clock ?? 0));
  return { manifest: decodeChunkManifest(await target.readManifest()), report: result.report, chunkIds: plan.styles.word.chunks.map(chunk => chunk.chunkId) };
}
/** Sequential chunk assembly is confined to the native export boundary. */
export async function exportChunkedPackageToDocx(store: ChunkStore & AssetStreamProvider, options: DocxChunkExportOptions = {}): Promise<DocxExportResult> {
  const target = writable(store), { manifest } = await readChunkPackage(target), storedStyles = await target.readStyles(), sourceStyles = readWordStyles(storedStyles.tokens, storedStyles.themeCss), views: WordChunkView[] = [];
  for (const descriptor of sourceStyles.word.chunks) {
    const snapshot = await readIndexedChunk(store, manifest, descriptor.chunkId), kernel = createDocumentKernel({ actorId: "word-native-export", allowDirectCommit: true });
    kernel.loadDecodedChunk(snapshot);
    views.push(projectWordChunk(kernel.projectChunk(descriptor.chunkId), sourceStyles));
  }
  const styles = setWordStyles(sourceStyles.tokens, sourceStyles.themeCss, { ...sourceStyles.word, assets: { ...sourceStyles.word.assets, ...Object.fromEntries(views.flatMap(wordChunkAssetReferences).map(ref => [ref.path, ref])) } });
  const files = new Map(assembleWordPackage(manifest.documentId, styles, views, new Map())), descriptors = JSON.parse(strFromU8(files.get("manifest.json")!)) as {
    assets: {
      path: string;
    }[];
  }, dedup = new Map<string, Uint8Array>();
  for (const { path } of descriptors.assets) {
    const ref = styles.word.assets[path]!;
    let bytes = dedup.get(ref.sha256);
    if (!bytes) {
      bytes = await store.readRange(ref.sha256, 0, ref.byteLength);
      if (bytes.length !== ref.byteLength)
        throw new DocumentError("AssetUnavailable", "A Word resource range is incomplete.");
      dedup.set(ref.sha256, bytes);
    }
    files.set(ref.path, bytes);
  }
  return exportDocx(openDocument(files, { kind: "document", ...(options.limits ? { limits: options.limits } : {}) }), options);
}
