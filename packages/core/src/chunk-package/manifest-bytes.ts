import { encode } from "../document/package.js";
import { budgets, limit } from "./kernel-value.js";
import type { ChunkManifest } from "./schema.js";

const MAX_MANIFEST_BYTES = budgets().maxBytes;
/** Private store state was validated at construction/write and changed only by
 * typed store operations. Serialization retains the byte boundary, not another
 * full schema walk over the same index. */
export function serializeOwnedManifest(manifest: ChunkManifest): Uint8Array {
  const json = JSON.stringify(manifest);
  if (json.length > MAX_MANIFEST_BYTES) limit();
  const bytes = encode(json);
  if (bytes.length > MAX_MANIFEST_BYTES) limit();
  return bytes;
}
