import { z } from "zod";
import type { ActorPresence, KernelChunkSnapshot, OpEnvelope, VersionVector } from "../kernel/types.js";
import { DocumentError } from "../errors.js";
import { ActorPresenceSchema, ChunkIdSchema, KernelChunkSnapshotShapeSchema, OpEnvelopeSchema, OpEnvelopeShapeSchema, VersionVectorSchema } from "./schema.js";
import { decodeKernelValue, encodeKernelValue } from "./codec.js";
import type { ChunkCodecBudgets } from "./codec.js";

export type KernelSyncFrame =
  | { readonly kind: "chunkSnapshot"; readonly snapshot: KernelChunkSnapshot }
  | { readonly kind: "resyncRequired"; readonly chunkIds: readonly string[]; readonly compactedVector: VersionVector }
  | { readonly kind: "opBatch"; readonly operations: readonly OpEnvelope[] }
  | { readonly kind: "stateVector"; readonly versionVector: VersionVector }
  | { readonly kind: "chunkRequest"; readonly chunkIds: readonly string[] }
  | { readonly kind: "presence"; readonly presence: ActorPresence };
function syncFrameSchema(envelope: z.ZodType<OpEnvelope>): z.ZodType<KernelSyncFrame> {
  return z.discriminatedUnion("kind", [
    z.strictObject({ kind: z.literal("chunkSnapshot"), snapshot: KernelChunkSnapshotShapeSchema }),
    z.strictObject({ kind: z.literal("resyncRequired"), chunkIds: z.array(ChunkIdSchema).min(1).max(100_000), compactedVector: VersionVectorSchema }),
    z.strictObject({ kind: z.literal("opBatch"), operations: z.array(envelope).max(100_000) }),
    z.strictObject({ kind: z.literal("stateVector"), versionVector: VersionVectorSchema }),
    z.strictObject({ kind: z.literal("chunkRequest"), chunkIds: z.array(ChunkIdSchema).max(100_000) }),
    z.strictObject({ kind: z.literal("presence"), presence: ActorPresenceSchema }),
  ]);
}
export const KernelSyncFrameSchema = syncFrameSchema(OpEnvelopeSchema);
const KernelSyncFrameShapeSchema = syncFrameSchema(OpEnvelopeShapeSchema);
export function encodeSyncFrame(frame: KernelSyncFrame, budgets?: ChunkCodecBudgets): Uint8Array {
  const body = encodeKernelValue(frame, budgets);
  const result = KernelSyncFrameShapeSchema.safeParse(frame);
  if (!result.success) throw new DocumentError("InvalidOperation", "Invalid kernel synchronization frame.");
  if (body.length + 5 > (budgets?.maxBytes ?? 32 * 1024 * 1024)) throw new DocumentError("ResourceLimitExceeded", "Synchronization frame exceeds its byte budget.");
  const bytes = new Uint8Array(body.length + 5); bytes.set([68, 83, 89, 50, 1]); bytes.set(body, 5); return bytes;
}
export function decodeSyncFrame(bytes: Uint8Array, budgets?: ChunkCodecBudgets): KernelSyncFrame {
  if (!(bytes instanceof Uint8Array) || bytes.length < 5 || [68, 83, 89, 50, 1].some((value, index) => bytes[index] !== value))
    throw new DocumentError("InvalidOperation", "Invalid kernel synchronization header.");
  if (bytes.length > (budgets?.maxBytes ?? 32 * 1024 * 1024)) throw new DocumentError("ResourceLimitExceeded", "Synchronization frame exceeds its byte budget.");
  const result = KernelSyncFrameShapeSchema.safeParse(decodeKernelValue(bytes.subarray(5), budgets));
  if (!result.success) throw new DocumentError("InvalidOperation", "Invalid kernel synchronization frame."); return result.data;
}
