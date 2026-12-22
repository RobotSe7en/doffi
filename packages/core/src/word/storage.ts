import { materializeWordNodeChunks } from "./node-chunk-index.js";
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
  if (!extension || extension.format !== "doffi-word-chunks" || extension.version !== 2)
    throw new DocumentError("UnsupportedFormat", "Missing Word v3 shared semantics.");
  const parsed = WordSharedDataSchema.safeParse(extension.data, { jitless: true });
  if (!parsed.success)
    throw new DocumentError("InvalidDocument", "Invalid or unknown Word v3 semantic fields.");
  // Native export registers assets while it sequentially assembles the chunks.
  const { assets } = extension.data as unknown as Pick<WordSharedData, "assets">;
  return { tokens, themeCss, word: runtimeWord(parsed.data, assets) };
}

function runtimeWord(data: Omit<WordSharedData, "nodeChunks">, assets = data.assets): WordSharedData {
  return Object.defineProperty({ ...data, assets }, "nodeChunks", {
    enumerable: false,
    get: () => materializeWordNodeChunks(data.nodeChunkIndex),
  }) as WordSharedData;
}
export function setWordStyles(tokens: ChunkStyleTokens, themeCss: string, word: Omit<WordSharedData, "nodeChunks">): WordStyles {
  const data = { ...word } as Omit<WordSharedData, "nodeChunks"> & { nodeChunks?: unknown };
  delete data.nodeChunks;
  const next: ChunkStyleTokens = { ...tokens, word: { format: "doffi-word-chunks", version: 2, data: wordValue(data) } };
  return { tokens: next, themeCss, word: runtimeWord(data) };
}
