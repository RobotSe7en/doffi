import type { BranchId, OpEnvelope, SuggestionHunk } from "./types.js";
import { compareOperations, itemKey } from "./fugue-text.js";

export function suggestionHunkId(op: OpEnvelope): string { return itemKey(op.opId); }
export class KernelSuggestionOverlay {
  private readonly operations = new Map<string, OpEnvelope>();
  private readonly statuses = new Map<string, OpEnvelope>();
  private readonly byChunk = new Map<string, Map<string, OpEnvelope>>();
  apply(op: OpEnvelope): void {
    if (op.branchId !== "main") {
      const key = itemKey(op.opId), previous = this.operations.get(key);
      if (previous && previous.chunkId !== op.chunkId) this.byChunk.get(previous.chunkId)!.delete(key);
      this.operations.set(key, op);
      let chunk = this.byChunk.get(op.chunkId); if (!chunk) { chunk = new Map(); this.byChunk.set(op.chunkId, chunk); }
      chunk.set(key, op);
    }
    if (op.payload.kind === "suggestion-status") for (const hunk of op.payload.hunkIds) {
      const current = this.statuses.get(hunk); if (!current || compareOperations(current, op) < 0) this.statuses.set(hunk, op);
    }
  }
  hunks(chunkId?: string, branchId?: BranchId): readonly SuggestionHunk[] {
    const source = chunkId ? this.byChunk.get(chunkId)?.values() ?? [] : this.operations.values();
    return [...source].filter(op => !branchId || op.branchId === branchId).sort(compareOperations).map(op => {
      const hunkId = itemKey(op.opId), p = this.statuses.get(hunkId)?.payload;
      return { hunkId, branchId: op.branchId as `sug:${string}`, chunkId: op.chunkId, operation: op, status: p?.kind === "suggestion-status" ? p.status : "pending" };
    });
  }
  pending(branchId: `sug:${string}`): readonly OpEnvelope[] { return this.hunks(undefined, branchId).filter(h => h.status === "pending").map(h => h.operation); }
  statusOperation(hunkId: string): OpEnvelope | undefined { return this.statuses.get(hunkId); }
}
