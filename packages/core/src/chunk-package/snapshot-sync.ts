import { DocumentError } from "../errors.js";
import { itemKey } from "../kernel/fugue-text.js";
import type { ChunkStore, KernelChunkSnapshot, OpEnvelope, VersionVector } from "../kernel/types.js";
import { decodeChunkManifest, decodeChunkSnapshot } from "./codec.js";
import { readIndexedChunk } from "./memory-store.js";
import { checkpointVector } from "./snapshot-history.js";
import { encodeSyncFrame } from "./sync-codec.js";
import { type BoundedSyncHistory, opEnd, vectorSeq } from "./sync-history.js";

export function observeSnapshot(history: BoundedSyncHistory, snapshot: KernelChunkSnapshot): void {
  const base = snapshot.stateCheckpoint;
  if (base) for (const [i, seq, length] of base.seen) history.observeSpan(base.actors[i]!, seq, length);
  for (const op of snapshot.operations) history.observe(op);
}

/** The store may have been compacted by Node after open. Only read a cold
 * snapshot when the peer lags or the bounded resend window has a gap. */
export async function respondToStateVector(options: {
  store: ChunkStore; history: BoundedSyncHistory; peer: VersionVector; importPrefix: string;
  unflushed: ReadonlySet<string>;
  loadedSnapshot: (id: string) => Promise<Uint8Array> | undefined;
  send: (bytes: Uint8Array) => void;
  /** Presentation must send the page descriptor before its dependent object batches. */
  sendDelta?: (operations: readonly OpEnvelope[]) => void;
}): Promise<void> {
  const { store, history, peer, importPrefix, send } = options;
  const latest = decodeChunkManifest(await store.readManifest());
  const scan = history.needsStore(peer, latest.allocationHighWater?.actors ?? latest.versionVector);
  const recent = history.missing(peer), missing = new Map<string, OpEnvelope>(), sent = new Set<string>();
  const behind = (v?: VersionVector) => Object.entries(v ?? {}).some(([actor, seq]) =>
    !actor.startsWith(importPrefix) && vectorSeq(peer, actor) < seq);
  for (const [id, entry] of Object.entries(latest.chunkIndex)) {
    let snapshot: KernelChunkSnapshot | undefined, high = entry.compactedVector;
    if (options.unflushed.has(id) || behind(high)) {
      const bytes = await options.loadedSnapshot(id);
      snapshot = bytes ? decodeChunkSnapshot(bytes) : await readIndexedChunk(store, latest, id);
      high = checkpointVector(snapshot.stateCheckpoint, high);
      if (behind(high)) {
        let frame: Uint8Array;
        try { frame = encodeSyncFrame({ kind: "chunkSnapshot", snapshot }); }
        catch (error) {
          if (!(error instanceof DocumentError) || error.code !== "ResourceLimitExceeded") throw error;
          frame = encodeSyncFrame({ kind: "resyncRequired", chunkIds: [id], compactedVector: high });
        }
        send(frame);
        sent.add(id);
        observeSnapshot(history, snapshot);
        continue;
      }
    }
    if (!scan) continue;
    snapshot ??= await readIndexedChunk(store, latest, id);
    observeSnapshot(history, snapshot);
    for (const op of snapshot.operations) if (!op.opId.actor.startsWith(importPrefix) && opEnd(op) > vectorSeq(peer, op.opId.actor))
      missing.set(itemKey(op.opId), op);
  }
  for (const op of recent) if (!sent.has(op.chunkId)) missing.set(itemKey(op.opId), op);
  const delta = [...missing.values()];
  if (options.sendDelta) options.sendDelta(delta);
  else for (let i = 0; i < delta.length; i += 256) send(encodeSyncFrame({ kind: "opBatch", operations: delta.slice(i, i + 256) }));
  const local = history.vector();
  if (Object.entries(peer).some(([actor, seq]) => seq > vectorSeq(local, actor))) send(encodeSyncFrame({ kind: "stateVector", versionVector: local }));
}
