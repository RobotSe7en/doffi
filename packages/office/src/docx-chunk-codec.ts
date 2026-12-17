import { withNativeLimits } from "./native-limits.js";
import { assembleWordPackage, createDocumentKernel, createWordChunkPlan, decodeChunkManifest, encodeChunkManifest, encodeStyleTokens, encodeThemeCss, openContentModelFromCas, projectWordChunk, readChunkPackage, readIndexedChunk, readWordStyles, setWordStyles, wordChunkAssetReferences, DocumentError } from "@doffi/core";
import type { AssetStreamProvider, ChunkManifest, ChunkStore, WordChunkModelOptions, WordChunkView, WordPackageStore } from "@doffi/core";
import { ImportControl, type OfficeImportControl } from "./import-control.js";
import { inflatePart, readDocumentZipAsync, type DeferredZipPart } from "./document-zip.js";
import { openOpcFiles, type OpcPackage } from "./ooxml/package.js";
import { RestartWordImport } from "./docx-native-import.js";
import { WordImportScratch } from "./docx-stream.js";
import { documentMain, importDocxStream, importDocxModel } from "./docx-import.js";
import type { DocxImportOptions, DocxImportReport } from "./docx-import.js";
import { streamWordExport } from "./docx-stream-export.js";
import { RestartWordExport } from "./docx-stream-properties.js";
import { exportDocx } from "./docx-export.js";
import type { DocxExportOptions, DocxExportResult } from "./docx-export.js";
export interface DocxChunkImportOptions extends DocxImportOptions, OfficeImportControl, Omit<WordChunkModelOptions, "assets"> {
  /** @internal Override the uncompressed XML threshold in equivalence tests. */
  readonly streamThresholdBytes?: number;
}
export interface DocxChunkImportResult {
  readonly manifest: ChunkManifest;
  readonly report: DocxImportReport;
  readonly chunkIds: readonly string[];
}
export interface DocxChunkExportOptions extends DocxExportOptions, OfficeImportControl {
  /** @internal Whole-package reference implementation for equivalence tests. */
  readonly forceAssemble?: boolean;
}
function writable(store: ChunkStore & AssetStreamProvider): WordPackageStore {
  const value = store as Partial<WordPackageStore>;
  if (!value.writeManifest || !value.writeStyles || !value.readStyles)
    throw new DocumentError("UnsupportedFeature", "The Word storage adapter must read/write shared styles and manifest bytes.");
  return store as WordPackageStore;
}
async function stageTree(bytes: Uint8Array, opc: OpcPackage, options: DocxChunkImportOptions, control: ImportControl, compress: boolean) {
  const { model, report } = importDocxModel(bytes, options, true, opc);
  const scratch = new WordImportScratch(compress), files = new Map<string, Uint8Array>();
  for (const asset of model.snapshot().manifest.assets) {
    const source = model.getAsset?.(asset.path);
    // The tree model already validated each asset before returning it.
    scratch.register(asset, source, true);
    files.set(asset.path, source!);
  }
  const { manifest, styles, snapshots } = createWordChunkPlan(model, { ...options, assets: scratch.assets }, true);
  let completed = 0;
  for (const snapshot of snapshots) {
    scratch.stage(snapshot);
    if (compress) await scratch.drain();
    await control.checkpoint({ phase: "content", completed: ++completed, total: styles.word.chunks.length });
  }
  return { report, manifest, styles, scratch, files };
}

async function prepare(bytes: Uint8Array, options: DocxChunkImportOptions, control: ImportControl) {
  const threshold = options.streamThresholdBytes ?? 4 * 1024 * 1024;
  if (!Number.isSafeInteger(threshold) || threshold < 0)
    throw new DocumentError("InvalidOperation", "Invalid DOCX streaming threshold.");
  const deferred = new Map<string, DeferredZipPart>();
  const files = await readDocumentZipAsync(bytes, options, control, part => {
    const { path, size } = part.entry;
    if (path === "[Content_Types].xml" || !/\.xml$/i.test(path) || size < threshold) return false;
    deferred.set(path, part);
    return true;
  });
  const opc = openOpcFiles(files, options), main = documentMain(opc, options, true);
  const restore = async (part: DeferredZipPart) => {
    const result = new Uint8Array(part.entry.size);
    let written = 0;
    for (const chunk of inflatePart(part, opc.limits)) {
      result.set(chunk, written);
      written += chunk.length;
      await control.checkpoint({ phase: "zip", completed: written, total: result.length });
    }
    (files as Map<string, Uint8Array>).set(part.entry.path, result);
  };
  for (const [path, part] of deferred) if (path !== main) await restore(part);
  const part = deferred.get(main);
  if (!part) return stageTree(bytes, opc, options, control, false);
  try {
    return await importDocxStream(opc, main, part, options, control);
  } catch (error) {
    if (!(error instanceof RestartWordImport)) throw error;
    await restore(part);
    return stageTree(bytes, openOpcFiles(files, options), options, control, true);
  }
}

/** Complete all input work and encoding privately before the first host write. */
export async function importDocxToChunkedPackage(bytes: Uint8Array, store: ChunkStore & AssetStreamProvider, options: DocxChunkImportOptions): Promise<DocxChunkImportResult> {
  options = withNativeLimits("docx", options);
  const target = writable(store), control = new ImportControl(options);
  const { scratch, files, manifest, styles, report } = await prepare(bytes, options, control).catch(error => {
    if (error instanceof DocumentError) throw error;
    throw new DocumentError("InvalidDocument", "The DOCX input could not be mapped.");
  });
  const encoded = encodeChunkManifest(manifest), chunkIds = styles.word.chunks.map(chunk => chunk.chunkId);
  encodeStyleTokens(styles.tokens);
  encodeThemeCss(styles.themeCss);
  await control.checkpoint({ phase: "validate", completed: 1, total: 1 }, true);
  const uploaded = new Set<string>();
  for (const asset of Object.values(scratch.assets)) {
    if (uploaded.has(asset.sha256)) continue;
    const source = files.get(asset.path) ?? scratch.takeShard(asset.path);
    const stored = await target.putAsset(source, asset.mimeType);
    if (stored.sha256 !== asset.sha256 || stored.byteLength !== asset.byteLength)
      throw new DocumentError("InvalidDocument", "CAS provider returned an inconsistent Word resource.");
    uploaded.add(asset.sha256);
  }
  await target.writeManifest(encoded);
  await target.writeStyles(styles.tokens, styles.themeCss);
  for (const id of chunkIds) {
    const chunk = scratch.takeChunk(id);
    await target.commitChunkSnapshot(id, chunk.bytes, chunk.clock);
  }
  return { manifest: decodeChunkManifest(await target.readManifest()), report, chunkIds };
}
/** Stream the main story unless preservation requires a global native graph rewrite. */
export async function exportChunkedPackageToDocx(store: ChunkStore & AssetStreamProvider, options: DocxChunkExportOptions = {}): Promise<DocxExportResult> {
  options = withNativeLimits("docx", options);
  const control = new ImportControl(options);
  control.check();
  const target = writable(store), { manifest } = await readChunkPackage(target);
  if (manifest.kind !== "document") throw new DocumentError("UnsupportedFormat", "Expected a Word package.");
  const storedStyles = await target.readStyles(), sourceStyles = readWordStyles(storedStyles.tokens, storedStyles.themeCss);
  if (!options.forceAssemble) {
    try { return await streamWordExport(target, manifest, sourceStyles, options, control); }
    catch (error) {
      if (error instanceof DocumentError) throw error;
      if (!(error instanceof RestartWordExport))
        throw new DocumentError("InvalidDocument", "Invalid Word export source.");
    }
  }
  const assets = { ...sourceStyles.word.assets };
  const styles = setWordStyles(sourceStyles.tokens, sourceStyles.themeCss, { ...sourceStyles.word, assets });
  async function* chunks(): AsyncGenerator<WordChunkView> {
    let completed = 0;
    for (const descriptor of sourceStyles.word.chunks) {
      const snapshot = await readIndexedChunk(store, manifest, descriptor.chunkId), kernel = createDocumentKernel({ actorId: "word-native-export", allowDirectCommit: true });
      kernel.loadDecodedChunk(snapshot);
      const view = projectWordChunk(kernel.projectChunk(descriptor.chunkId), sourceStyles);
      for (const ref of wordChunkAssetReferences(view)) assets[ref.path] = ref;
      yield view;
      await control.checkpoint({phase:"content",completed:++completed,total:sourceStyles.word.chunks.length});
    }
  }
  const files = await assembleWordPackage(manifest.documentId, styles, chunks(), new Map());
  const model = await openContentModelFromCas(files, store, styles.word.assets, { kind: "document", limits: options.limits! });
  await control.checkpoint({ phase: "zip", completed: 0, total: 1 });
  const result = exportDocx(model, options);
  await control.checkpoint({ phase: "zip", completed: 1, total: 1 });
  return result;
}
