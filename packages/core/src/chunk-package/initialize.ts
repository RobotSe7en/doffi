import type { ChunkPackageStore } from "./store.js";
import type { ChunkManifest, ChunkStyleTokens } from "./schema.js";
import type { KernelChunkSnapshot } from "../kernel/types.js";
import { decodeChunkManifest, encodeChunkManifest, encodeChunkSnapshot } from "./codec.js";

interface InitialPackage {
  readonly manifest: ChunkManifest;
  readonly styles: { readonly tokens: ChunkStyleTokens; readonly themeCss: string };
  readonly snapshots: readonly KernelChunkSnapshot[];
}

export async function initializeChunkPackage(store: ChunkPackageStore, plan: InitialPackage): Promise<ChunkManifest> {
  await store.writeManifest(encodeChunkManifest(plan.manifest));
  await store.writeStyles(plan.styles.tokens, plan.styles.themeCss);
  for (const snapshot of plan.snapshots) {
    let clock = snapshot.stateCheckpoint?.clock ?? 0;
    for (const op of snapshot.operations) clock = Math.max(clock, op.clock);
    await store.commitChunkSnapshot(snapshot.chunkId, encodeChunkSnapshot(snapshot), clock);
  }
  // Committing snapshots updates the store-owned clocks, vectors and chunk index.
  return decodeChunkManifest(await store.readManifest());
}
