import type { AssetStreamProvider, ChunkStore } from "../kernel/types.js";
import type { ChunkStyleTokens } from "./schema.js";

/** Additive host-owned package persistence shared by the three v3 formats. */
export interface ChunkPackageStore extends ChunkStore, AssetStreamProvider {
  /** putAsset atomically maintains manifest.assetIndex when true. */
  readonly managesAssetIndex?: boolean;
  writeManifest(bytes: Uint8Array): Promise<void>;
  readStyles(): Promise<{ readonly tokens: ChunkStyleTokens; readonly themeCss: string }>;
  writeStyles(tokens: ChunkStyleTokens, themeCss: string): Promise<void>;
}
