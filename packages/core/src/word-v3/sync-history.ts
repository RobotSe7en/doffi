import type { OpEnvelope } from "../kernel/types.js";
import { BoundedSyncHistory } from "../chunk-package/sync-history.js";
export { vectorSeq as wordVectorSeq, opEnd as wordOpEnd } from "../chunk-package/sync-history.js";
export const wordImportOp = (op: OpEnvelope): boolean => op.actorKind === "system" && op.opId.actor.startsWith("word-import:");
/** Backward-compatible Word specialization of the bounded shared resend window. */
export class WordSyncHistory extends BoundedSyncHistory {
  constructor() { super(wordImportOp); }
}
