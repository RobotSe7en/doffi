import { z } from "zod";
import { ChunkIdSchema, SuggestionBranchIdSchema } from "../chunk-package/schema.js";
import { DocumentError } from "../errors.js";
import { itemKey } from "./fugue-text.js";
import type { OpEnvelope } from "./types.js";

const identity = z.string().min(1).max(1100);
export const ReviewDirectorySchema = z.array(z.tuple([SuggestionBranchIdSchema, identity, ChunkIdSchema, z.array(identity).max(100_000)]));
export type ReviewDirectory = z.infer<typeof ReviewDirectorySchema>;

/** Routing metadata only. Never use it to authorize a decision. Each command
 * stores its members once, including when their chunks are currently cold. */
export class ReviewIndex {
  private readonly owners = new Map<string, ReviewDirectory[number]>();
  private readonly groups = new Map<string, readonly string[]>();
  private readonly counts = new Map<string, Map<string, number>>();
  private readonly closed = new Set<string>();
  constructor(private readonly prefix: string) {}
  seed(entries: ReviewDirectory = []): void { for (const entry of entries) this.add(entry); }
  private add(entry: ReviewDirectory[number]): void {
    const [, id, , members] = entry;
    if (this.owners.has(id) || this.closed.has(id)) return;
    this.owners.set(id, entry);
    let counts = this.counts.get(entry[0]);
    if (!counts) this.counts.set(entry[0], counts = new Map());
    counts.set(entry[2], (counts.get(entry[2]) ?? 0) + 1);
    if (members.length) {
      const ids = [...new Set([...members, id])];
      for (const key of ids) this.groups.set(key, ids);
    }
  }
  observe(op: OpEnvelope): void {
    const p = op.payload;
    if (p.kind === "suggestion-status") {
      for (const id of p.hunkIds) {
        const entry = this.owners.get(id);
        if (entry) {
          const counts = this.counts.get(entry[0])!, left = counts.get(entry[2])! - 1;
          if (left) counts.set(entry[2], left);
          else counts.delete(entry[2]);
        }
        this.closed.add(id);
        this.owners.delete(id);
        this.groups.delete(id);
      }
    } else if (op.branchId !== "main") {
      const group = p.kind === "map-set" && p.key.startsWith(this.prefix) && Array.isArray(p.value)
        && p.value.every(value => typeof value === "string") ? p.value as string[] : [];
      this.add([op.branchId, itemKey(op.opId), op.chunkId, group]);
    }
  }
  has(id: string): boolean { return this.owners.has(id) || this.closed.has(id); }
  chunks(branch: string, fallback?: ReadonlySet<string>): string[] {
    return [...this.counts.get(branch)?.keys() ?? fallback ?? []];
  }
  directory(): ReviewDirectory { return [...this.owners.values()]; }
  select(branch: string, ids: readonly string[]): { chunkIds: string[]; hunkIds: string[] } {
    const selected = new Set<string>(), chunks = new Set<string>();
    for (const id of ids) {
      if (selected.has(id)) continue;
      if (this.closed.has(id) && ids.length === 1) continue;
      for (const member of this.groups.get(id) ?? [id]) {
        const entry = this.owners.get(member);
        if (!entry || entry[0] !== branch) throw new DocumentError("InvalidOperation", "Unknown or incomplete review group. Load the original suggestion first.");
        chunks.add(entry[2]); selected.add(member);
      }
    }
    return { chunkIds: [...chunks], hunkIds: [...selected] };
  }
  clear(): void { this.owners.clear(); this.counts.clear(); this.groups.clear(); this.closed.clear(); }
}
