import { WordSharedDataSchema } from "./schema.js";
import { DocumentError } from "../errors.js";
import type { AssetStreamProvider, ChunkStore, KernelValue } from "../kernel/types.js";
import type { ChunkStyleTokens } from "../chunk-package/schema.js";
import type { WordPackageStore, WordSharedData, WordStyles } from "./types.js";
export const wordValue = (value: unknown): KernelValue => value as KernelValue;
export function wordStore(store: ChunkStore & AssetStreamProvider): WordPackageStore {
  const candidate = store as Partial<WordPackageStore>;
  if (typeof candidate.writeManifest !== "function" || typeof candidate.readStyles !== "function" || typeof candidate.writeStyles !== "function")
    throw new DocumentError("UnsupportedFeature", "Word packages need manifest and style read/write capabilities.");
  return store as WordPackageStore;
}
export function readWordStyles(tokens: ChunkStyleTokens, themeCss: string): WordStyles {
  const extension = tokens.word;
  if (!extension || extension.format !== "doffi-word-chunks" || extension.version !== 1)
    throw new DocumentError("UnsupportedFormat", "Missing Word v3 shared semantics.");
  const parsed = WordSharedDataSchema.safeParse(extension.data, { jitless: true });
  if (!parsed.success)
    throw new DocumentError("InvalidDocument", "Invalid or unknown Word v3 semantic fields.");
  const word = parsed.data;
  if (!word || !Array.isArray(word.chunks) || !word.metadata || !word.shell || !word.nodeChunks || !word.assets || !word.revisionChunks || !word.annotationChunks)
    throw new DocumentError("InvalidDocument", "Invalid Word v3 shared semantics.");
  return { tokens, themeCss, word };
}
export function setWordStyles(tokens: ChunkStyleTokens, themeCss: string, word: WordSharedData): WordStyles {
  const next: ChunkStyleTokens = { ...tokens, word: { format: "doffi-word-chunks", version: 1, data: wordValue(word) } };
  return { tokens: next, themeCss, word };
}
