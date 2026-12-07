import { DocumentError } from "../errors.js";
import { OpEnvelopeSchema, KernelChunkSnapshotSchema, ChunkIdSchema, SuggestionBranchIdSchema } from "../chunk-package/schema.js";
import type { BranchId, ChunkProjectionSnapshot, CompactionStats, DocumentKernel, ItemId, ItemSpan, KernelActorOptions, KernelApplyResult, KernelChunkSnapshot, KernelCompactionOptions, KernelOpOptions, KernelOpPayload, KernelTextCheckpoint, OpEnvelope, SuggestionBranchCommand, VersionVector } from "./types.js";
import { compareOperations, FugueText, itemKey, operationWidth, sameItem } from "./fugue-text.js";
import { KernelLwwMap } from "./lww-map.js";
import { KernelMovableTree } from "./movable-tree.js";
import { KernelPeritext } from "./peritext.js";
import { KernelSuggestionOverlay } from "./suggestion-overlay.js";
import { protectedKernelItems } from "./compaction.js";

class SeenIntervals {
  private readonly actors = new Map<string, [number, number][]>();
  contains(id: ItemId): boolean {
    const ranges = this.actors.get(id.actor); if (!ranges) return false;
    let lo = 0, hi = ranges.length;
    while (lo < hi) { const mid = lo + (hi - lo >> 1); if (ranges[mid]![0] <= id.seq) lo = mid + 1; else hi = mid; }
    return lo > 0 && ranges[lo - 1]![1] >= id.seq;
  }
  add(id: ItemId, length: number): void {
    let ranges = this.actors.get(id.actor); if (!ranges) { ranges = []; this.actors.set(id.actor, ranges); }
    let from = id.seq, to = from + length - 1, at = 0, hi = ranges.length;
    while (at < hi) { const mid = at + (hi - at >> 1); if (ranges[mid]![1] < from - 1) at = mid + 1; else hi = mid; }
    const start = at;
    while (at < ranges.length && ranges[at]![0] <= to + 1) { from = Math.min(from, ranges[at]![0]); to = Math.max(to, ranges[at]![1]); at++; }
    if (at === start) ranges.splice(start, 0, [from, to]);
    else {
      ranges[start]![0] = from; ranges[start]![1] = to;
      if (at > start + 1) ranges.splice(start + 1, at - start - 1);
    }
  }
  get spanCount(): number { let count = 0; for (const ranges of this.actors.values()) count += ranges.length; return count; }
  spans(): readonly ItemSpan[] { return [...this.actors.keys()].sort().flatMap(actor => this.actors.get(actor)!.map(([from, to]) => ({ start: { actor, seq: from }, length: to - from + 1 }))); }
  vector(): VersionVector { const result: Record<string, number> = Object.create(null) as Record<string, number>; for (const actor of [...this.actors.keys()].sort()) { const first = this.actors.get(actor)![0]; if (first?.[0] === 1) result[actor] = first[1]; } return result; }
}
interface ChunkState {
  text: FugueText; marks: KernelPeritext; tree: KernelMovableTree; map: KernelLwwMap;
  seen: SeenIntervals; textSeen: SeenIntervals; operations: Map<string, OpEnvelope>; compactedSeen: SeenIntervals; checkpoint: KernelTextCheckpoint | undefined;
}
function invalid(message: string): never { throw new DocumentError("InvalidOperation", message); }
function mainText(op: OpEnvelope): boolean { return op.branchId === "main" && op.payload.kind.startsWith("text-"); }
function agentBranch(runId: string): `sug:${string}` {
  let suffix = runId.replace(/[%/\\\u0000-\u001f\u007f?#]/g, char => `%${char.charCodeAt(0).toString(16).toUpperCase().padStart(2, "0")}`);
  if (suffix === "." || suffix === "..") suffix = suffix.replace(/\./g, "%2E");
  return `sug:${suffix}`;
}
function cloneValue<T>(value: T): T {
  if (value === null || typeof value !== "object") return value;
  if (Array.isArray(value)) return value.map(cloneValue) as T;
  const result: Record<string, unknown> = Object.create(null) as Record<string, unknown>;
  for (const key of Object.keys(value)) result[key] = cloneValue((value as Record<string, unknown>)[key]);
  return result as T;
}

/** Schemas validate opaque values without cloning them. Detach only externally
 * supplied object values here; minted local ops and decoded frames are SDK-owned. */
function ownEnvelope(op: OpEnvelope): OpEnvelope {
  const payload = op.payload;
  return (payload.kind === "map-set" || payload.kind === "mark") && payload.value !== null && typeof payload.value === "object" ? { ...op, payload: { ...payload, value: cloneValue(payload.value) } } : op;
}
// Package-private access for the synchronous transport copier. Public kernel
// projections always detach their data; hosts cannot select this source path.
const projectionSources = new WeakMap<DocumentKernelState, (chunkId: string, branchId?: BranchId) => ChunkProjectionSnapshot>();
export function kernelProjectionSource(kernel: DocumentKernelState, chunkId: string, branchId?: BranchId): ChunkProjectionSnapshot {
  return projectionSources.get(kernel)!(chunkId, branchId);
}

export class DocumentKernelState implements DocumentKernel {
  private readonly chunks = new Map<string, ChunkState>();
  private readonly received = new SeenIntervals();
  private readonly overlay = new KernelSuggestionOverlay();
  private readonly statusOperations = new Map<string, OpEnvelope>();
  private readonly localOperations = new WeakSet<OpEnvelope>();
  private readonly suppressedChunks = new Set<string>();
  private readonly decisionsByHunk = new Map<string, Set<OpEnvelope>>();
  private sequence = 0;
  private clock = 0;
  constructor(private readonly actor: KernelActorOptions) {
    if (typeof actor.actorId !== "string" || !actor.actorId || actor.actorId.length > 1024 || actor.actorKind !== undefined && !["human", "agent", "system"].includes(actor.actorKind)) invalid("A bounded actor identity is required.");
    if (actor.allowDirectCommit !== undefined && typeof actor.allowDirectCommit !== "boolean") invalid("Direct commit authorization must be an explicit Boolean.");
    for (const value of [actor.initialSequence, actor.initialClock]) if (value !== undefined && (!Number.isSafeInteger(value) || value < 0)) invalid("Initial identity/clock high-water marks must be safe nonnegative integers.");
    this.sequence = actor.initialSequence ?? 0; this.clock = actor.initialClock ?? 0;
    projectionSources.set(this, (chunkId, branchId) => this.projectSource(chunkId, branchId));
  }
  private chunk(id: string): ChunkState {
    let chunk = this.chunks.get(id);
    if (!chunk) { chunk = { text: new FugueText(), marks: new KernelPeritext(), tree: new KernelMovableTree(), map: new KernelLwwMap(), seen: new SeenIntervals(), textSeen: new SeenIntervals(), operations: new Map(), compactedSeen: new SeenIntervals(), checkpoint: undefined }; this.chunks.set(id, chunk); }
    return chunk;
  }
  private markContext(chunkId: string): readonly ItemSpan[] {
    const state = this.chunk(chunkId);
    // Both sets describe exactly the same known text IDs. Non-text op IDs may
    // bridge adjacent intervals, so use whichever representation is smaller.
    return (state.textSeen.spanCount < state.seen.spanCount ? state.textSeen : state.seen).spans();
  }
  createLocalOp(chunkId: string, payload: KernelOpPayload, options: KernelOpOptions = {}): OpEnvelope {
    const actorKind = this.actor.actorKind ?? "human", branchId = options.branchId ?? (actorKind === "agent" ? agentBranch(options.agentRunId ?? this.actor.actorId) : "main");
    ChunkIdSchema.parse(chunkId); if (branchId !== "main") SuggestionBranchIdSchema.parse(branchId);
    const width = payload.kind === "text-insert" ? payload.text.length : 1;
    if (!Number.isSafeInteger(width) || width < 1 || width - 1 > Number.MAX_SAFE_INTEGER - this.sequence - 1 || !Number.isSafeInteger(this.clock + 1)) invalid("Operation identity or clock is exhausted.");
    const op: OpEnvelope = { opId: { actor: this.actor.actorId, seq: this.sequence + 1 }, clock: this.clock + 1, chunkId, branchId, actorKind, ...(options.agentRunId === undefined ? {} : { agentRunId: options.agentRunId }), payload: payload.kind === "mark" && payload.context === undefined ? { ...payload, context: this.markContext(chunkId) } : { ...payload } };
    this.localOperations.add(op);
    this.authorize(op); this.sequence += operationWidth(op); this.clock = op.clock; return op;
  }
  private authorize(op: OpEnvelope): void {
    if (op.actorKind === "agent" && op.branchId === "main" && (this.actor.allowDirectCommit !== true || !op.agentRunId)) invalid("Agent main-branch writes require host authorization and agentRunId.");
    if (op.payload.kind === "suggestion-status" && (op.branchId !== "main" || op.actorKind === "agent")) invalid("Suggestion decisions require the human/system main branch.");
  }
  applyLocalOps(operations: readonly OpEnvelope[]): KernelApplyResult { return this.apply(operations, true); }
  applyRemoteOps(operations: readonly OpEnvelope[]): KernelApplyResult { return this.apply(operations.map(op => ownEnvelope(OpEnvelopeSchema.parse(op))), false); }
  /** Internal boundary: the binary codec already checked these envelopes once. */
  applyDecodedRemoteOps(operations: readonly OpEnvelope[]): KernelApplyResult { return this.apply(operations, false); }
  private apply(input: readonly OpEnvelope[], local: boolean): KernelApplyResult {
    // Minted local operations are already typed SDK-owned values. External local
    // batches are parsed once; remote/decoded batches arrive validated above.
    const operations = local ? input.map(op => this.localOperations.has(op) ? op : ownEnvelope(OpEnvelopeSchema.parse(op))) : input;
    for (const op of operations) { this.authorize(op); if (local && op.opId.actor !== this.actor.actorId) invalid("Local operations must belong to this kernel actor."); }
    const changed = new Set<string>(), applied: OpEnvelope[] = [];
    for (const op of operations) {
      const state = this.chunk(op.chunkId), key = itemKey(op.opId);
      if (this.received.contains(op.opId)) continue;
      state.operations.set(key, op); state.seen.add(op.opId, operationWidth(op));
      // Peritext expansion tests only text identities. Mark/map/delete op IDs
      // cannot become adjacent characters and do not belong in its context.
      if (op.payload.kind === "text-insert") state.textSeen.add(op.opId, operationWidth(op));
      this.received.add(op.opId, operationWidth(op));
      this.clock = Math.max(this.clock, op.clock); if (op.opId.actor === this.actor.actorId) this.sequence = Math.max(this.sequence, op.opId.seq + operationWidth(op) - 1);
      this.overlay.apply(op);
      if (op.payload.kind === "suggestion-status") {
        this.statusOperations.set(key, op);
        for (const hunk of op.payload.hunkIds) {
          let decisions = this.decisionsByHunk.get(hunk); if (!decisions) { decisions = new Set(); this.decisionsByHunk.set(hunk, decisions); }
          decisions.add(op);
          if (decisions.size > 1) for (const decision of decisions) if (decision.payload.kind === "suggestion-status" && decision.payload.acceptedOps?.length) this.suppressedChunks.add(decision.chunkId);
        }
      }
      if (op.branchId === "main") { state.text.apply(op); state.marks.apply(op); state.tree.apply(op); state.map.apply(op); }
      changed.add(op.chunkId); applied.push(op);
    }
    return { applied: applied.length, changedChunkIds: [...changed].sort(), versionVector: this.versionVector(), operations: applied };
  }
  private suppressed(): Map<string, OpEnvelope> {
    const result = new Map<string, OpEnvelope>();
    for (const status of this.statusOperations.values()) {
      const p = status.payload; if (p.kind !== "suggestion-status") continue;
      for (const accepted of p.acceptedOps ?? []) if (this.overlay.statusOperation(accepted.hunkId) !== status) result.set(itemKey(accepted.opId), status);
    }
    return result;
  }
  private mainTextView(state: ChunkState, suppressed: ReadonlyMap<string, OpEnvelope>): FugueText {
    if (![...suppressed.keys()].some(key => state.operations.has(key))) return state.text;
    const aliases = this.decisionAliases(), source = state.text.checkpoint(), text = new FugueText();
    const mapSpans = (spans: readonly ItemSpan[]): readonly ItemSpan[] => { const mapped = this.remap({ kind: "text-delete", spans }, aliases); return mapped.kind === "text-delete" ? mapped.spans : spans; };
    const mapItem = (id: ItemId | null): ItemId | null => { const mapped = this.remap({ kind: "text-insert", left: id, right: null, text: "x" }, aliases); return mapped.kind === "text-insert" ? mapped.left : id; };
    // Conflicting review decisions are infrequent. Rebuild their affected view
    // from compressed run origins, rebasing human descendants/deletions to the
    // winning materialization. The ordinary edit path retains its run tree.
    for (const run of source.runs) {
      let offset = 0;
      while (offset < (run.length ?? run.text.length)) {
        const seq = run.start.seq + offset, alias = aliases.find(item => item.source.actor === run.start.actor && seq >= item.source.seq && seq < item.source.seq + item.length);
        const next = aliases.filter(item => item.source.actor === run.start.actor && item.source.seq > seq).reduce((minimum, item) => Math.min(minimum, item.source.seq), run.start.seq + (run.length ?? run.text.length));
        const length = alias ? Math.min((run.length ?? run.text.length) - offset, alias.source.seq + alias.length - seq) : next - seq;
        if (!alias) {
          const op: OpEnvelope = { opId: { actor: run.start.actor, seq }, clock: 1, chunkId: "projection", branchId: "main", actorKind: "system", payload: { kind: "text-insert", left: mapItem(offset ? { actor: run.start.actor, seq: seq - 1 } : run.leftOrigin), right: mapItem(run.rightOrigin), text: run.text.slice(offset, offset + length) } };
          if (run.text === "") text.applySkeleton(op, length, run.deletions); else text.apply(op);
        }
        offset += length;
      }
    }
    for (const range of source.restoredRanges ?? []) text.apply({ opId: range.deletion, clock: 1, chunkId: "projection", branchId: "main", actorKind: "system", payload: { kind: "text-restore", deletion: range.deletion, spans: mapSpans(range.spans) } });
    for (const run of source.runs) for (const deletion of run.deletions) text.apply({ opId: deletion, clock: 1, chunkId: "projection", branchId: "main", actorKind: "system", payload: { kind: "text-delete", spans: mapSpans([{ start: run.start, length: run.length ?? run.text.length }]) } });
    for (const [key, status] of suppressed) {
      const op = state.operations.get(key); if (!op) continue;
      const p = op.payload;
      if (p.kind === "text-insert" && !aliases.some(alias => sameItem(alias.source, op.opId))) text.maskDeletion(status.opId, [{ start: op.opId, length: p.text.length }], true);
      else if (p.kind === "text-delete") text.maskDeletion(op.opId, mapSpans(p.spans), false);
      else if (p.kind === "text-restore" && this.received.contains(p.deletion)) {
        const active = [...state.operations.values()].filter(item => item.payload.kind === "text-restore" && sameItem(item.payload.deletion, p.deletion) && !suppressed.has(itemKey(item.opId)));
        const remaining: ItemSpan[] = [];
        for (const span of mapSpans(p.spans)) {
          let pieces: [number, number][] = [[span.start.seq, span.start.seq + span.length]];
          for (const item of active) if (item.payload.kind === "text-restore") for (const other of mapSpans(item.payload.spans)) {
            if (other.start.actor !== span.start.actor) continue;
            pieces = pieces.flatMap(([from, to]): [number, number][] => other.start.seq >= to || other.start.seq + other.length <= from ? [[from, to]] : [[from, Math.min(to, other.start.seq)], [Math.max(from, other.start.seq + other.length), to]].filter(([a, b]) => a! < b!) as [number, number][]);
          }
          for (const [from, to] of pieces) remaining.push({ start: { actor: span.start.actor, seq: from }, length: to - from });
        }
        text.maskDeletion(p.deletion, remaining, true);
      }
    }
    text.setIdentityAliases(aliases); return text;
  }
  text(chunkId: string): FugueText { const state = this.chunk(chunkId); return this.suppressedChunks.has(chunkId) ? this.mainTextView(state, this.suppressed()) : state.text; }
  insertText(chunkId: string, index: number, text: string, options?: KernelOpOptions): OpEnvelope {
    const branch = options?.branchId ?? (this.actor.actorKind === "agent" ? agentBranch(options?.agentRunId ?? this.actor.actorId) : "main");
    const block = branch === "main" ? this.text(chunkId) : this.branchText(chunkId, branch);
    const op = this.createLocalOp(chunkId, block.insertPayload(index, text), options); this.applyLocalOps([op]); return op;
  }
  deleteText(chunkId: string, from: number, to: number, options?: KernelOpOptions): OpEnvelope {
    const branch = options?.branchId ?? (this.actor.actorKind === "agent" ? agentBranch(options?.agentRunId ?? this.actor.actorId) : "main");
    const block = branch === "main" ? this.text(chunkId) : this.branchText(chunkId, branch);
    const op = this.createLocalOp(chunkId, block.deletePayload(from, to), options); this.applyLocalOps([op]); return op;
  }
  private aliases(): readonly { source: ItemId; target: ItemId; length: number }[] {
    const result: { source: ItemId; target: ItemId; length: number }[] = [];
    for (const hunk of this.overlay.hunks()) {
      const p = this.overlay.statusOperation(hunk.hunkId)?.payload;
      if (p?.kind !== "suggestion-status" || p.status !== "accepted") continue;
      const accepted = p.acceptedOps?.find(item => item.hunkId === hunk.hunkId);
      if (accepted) result.push({ source: hunk.operation.opId, target: accepted.opId, length: operationWidth(hunk.operation) });
    }
    return result;
  }
  private decisionAliases(): readonly { source: ItemId; target: ItemId; length: number }[] {
    const result: { source: ItemId; target: ItemId; length: number }[] = [];
    const hunks = new Map(this.overlay.hunks().map(hunk => [hunk.hunkId, hunk]));
    for (const status of this.statusOperations.values()) {
      const p = status.payload; if (p.kind !== "suggestion-status") continue;
      for (const accepted of p.acceptedOps ?? []) {
        const winner = this.overlay.statusOperation(accepted.hunkId)?.payload;
        if (winner?.kind !== "suggestion-status" || winner.status !== "accepted") continue;
        const target = winner.acceptedOps?.find(item => item.hunkId === accepted.hunkId), hunk = hunks.get(accepted.hunkId);
        if (target && hunk && hunk.operation.payload.kind === "text-insert" && !sameItem(accepted.opId, target.opId)) result.push({ source: accepted.opId, target: target.opId, length: operationWidth(hunk.operation) });
      }
    }
    return result;
  }
  private remap(payload: KernelOpPayload, aliases = this.aliases()): KernelOpPayload {
    const id = (item: ItemId | null): ItemId | null => { if (item === null) return null; for (const alias of aliases) if (alias.source.actor === item.actor && item.seq >= alias.source.seq && item.seq < alias.source.seq + alias.length) return { actor: alias.target.actor, seq: alias.target.seq + item.seq - alias.source.seq }; return item; };
    const mapSpans = (input: readonly ItemSpan[]): ItemSpan[] => {
      const spans: ItemSpan[] = [];
      for (const span of input) {
        let seq = span.start.seq, remaining = span.length;
        while (remaining) {
          const alias = aliases.find(item => item.source.actor === span.start.actor && seq >= item.source.seq && seq < item.source.seq + item.length);
          const nextBoundary = aliases.filter(item => item.source.actor === span.start.actor && item.source.seq > seq).reduce((minimum, item) => Math.min(minimum, item.source.seq), seq + remaining);
          const length = alias ? Math.min(remaining, alias.source.seq + alias.length - seq) : Math.min(remaining, nextBoundary - seq);
          spans.push({ start: alias ? { actor: alias.target.actor, seq: alias.target.seq + seq - alias.source.seq } : { actor: span.start.actor, seq }, length }); seq += length; remaining -= length;
        }
      }
      return spans;
    };
    if (payload.kind === "text-insert") return { ...payload, left: id(payload.left), right: id(payload.right) };
    if (payload.kind === "mark") return { ...payload, start: id(payload.start)!, end: id(payload.end)!, ...(payload.context ? { context: mapSpans(payload.context) } : {}) };
    if (payload.kind === "text-delete" || payload.kind === "text-restore") return { ...payload, spans: mapSpans(payload.spans) };
    return payload;
  }
  private branchText(chunkId: string, branchId: BranchId): FugueText {
    const text = new FugueText(); text.loadCheckpoint(this.text(chunkId).checkpoint());
    if (branchId !== "main") for (const op of this.overlay.pending(branchId)) if (op.chunkId === chunkId) text.apply({ ...op, payload: this.remap(op.payload) });
    text.setIdentityAliases(this.decisionAliases()); return text;
  }
  private projectSource(chunkId: string, branchId: BranchId = "main"): ChunkProjectionSnapshot {
    const state = this.chunk(chunkId), suppressed = this.suppressedChunks.has(chunkId) ? this.suppressed() : undefined, text = branchId === "main" ? suppressed ? this.mainTextView(state, suppressed) : state.text : this.branchText(chunkId, branchId);
    let marks = state.marks, tree = state.tree, map = state.map;
    if (branchId !== "main" || suppressed) {
      marks = new KernelPeritext(); tree = new KernelMovableTree(); map = new KernelLwwMap();
      const decisions = this.decisionAliases(), ops = [...state.operations.values()].filter(op => op.branchId === "main" && !suppressed?.has(itemKey(op.opId))).map(op => ({ ...op, payload: this.remap(op.payload, decisions) }));
      if (branchId !== "main") for (const op of this.overlay.pending(branchId)) if (op.chunkId === chunkId) ops.push({ ...op, payload: this.remap(op.payload) });
      for (const op of ops) { marks.apply(op); tree.apply(op); map.apply(op); }
    }
    return { chunkId, text: text.text(), runs: text.runs(), marks: marks.project(text), nodes: tree.project(), properties: map.project(), suggestions: this.overlay.hunks(chunkId) };
  }
  projectChunk(chunkId: string, branchId: BranchId = "main"): ChunkProjectionSnapshot {
    const source = this.projectSource(chunkId, branchId);
    return { ...source, marks: cloneValue(source.marks), nodes: source.nodes.map(node => ({ ...node })), properties: cloneValue(source.properties), suggestions: cloneValue(source.suggestions) };
  }
  exportChunk(chunkId: string): KernelChunkSnapshot {
    const state = this.chunk(chunkId);
    return cloneValue({ formatVersion: 2, chunkId, operations: [...state.operations.values()].sort(compareOperations), versionVector: this.versionVector(), ...(state.checkpoint ? { textCheckpoint: state.checkpoint } : {}) });
  }
  loadChunk(input: KernelChunkSnapshot): void {
    const snapshot = KernelChunkSnapshotSchema.parse(input);
    this.loadDecodedChunk({ ...snapshot, operations: snapshot.operations.map(ownEnvelope) });
  }
  /** Internal codec boundary; callers of loadChunk still get strict validation. */
  loadDecodedChunk(snapshot: KernelChunkSnapshot): void {
    if (this.chunks.has(snapshot.chunkId)) invalid("Loading a snapshot over an existing chunk is not allowed.");
    for (const op of snapshot.operations) this.authorize(op);
    const preparedText = new FugueText();
    if (snapshot.textCheckpoint) preparedText.loadCheckpoint(snapshot.textCheckpoint);
    const state = this.chunk(snapshot.chunkId); state.text = preparedText;
    this.sequence = Math.max(this.sequence, snapshot.versionVector[this.actor.actorId] ?? 0);
    if (snapshot.textCheckpoint) {
      state.checkpoint = snapshot.textCheckpoint;
      this.clock = Math.max(this.clock, snapshot.textCheckpoint.clock ?? 0);
      for (const run of snapshot.textCheckpoint.runs) { const length = run.length ?? run.text.length; state.textSeen.add(run.start, length); state.seen.add(run.start, length); }
      for (const span of snapshot.textCheckpoint.seen) { state.compactedSeen.add(span.start, span.length); state.seen.add(span.start, span.length); this.received.add(span.start, span.length); if (span.start.actor === this.actor.actorId) this.sequence = Math.max(this.sequence, span.start.seq + span.length - 1); }
    }
    this.applyDecodedRemoteOps(snapshot.operations);
  }
  manageSuggestionBranch(command: SuggestionBranchCommand): KernelApplyResult {
    if (this.actor.actorKind === "agent") invalid("Only a human/system actor can decide suggestions.");
    const accept = command.kind === "acceptHunk" || command.kind === "acceptBranch", hunkId = "hunkId" in command ? command.hunkId : undefined;
    const selected = this.overlay.hunks(undefined, command.branchId).filter(h => h.status === "pending" && (hunkId === undefined || h.hunkId === hunkId));
    if (hunkId && !selected.length) return { applied: 0, changedChunkIds: [], versionVector: this.versionVector(), operations: [] };
    const generated: OpEnvelope[] = [], aliases = [...this.aliases()];
    const chunks = [...new Set(selected.map(h => h.chunkId))].sort();
    for (const chunkId of chunks) {
      const hunks = selected.filter(h => h.chunkId === chunkId), acceptedOps: { hunkId: string; opId: ItemId }[] = [];
      if (accept) for (const hunk of hunks) {
        const payload = this.remap(hunk.operation.payload, aliases);
        // A dependent hunk cannot be accepted while one of its origin hunks remains pending.
        if (payload.kind === "text-insert" && [payload.left, payload.right].some(id => id !== null && !this.chunk(chunkId).text.has(id) && !aliases.some(alias => alias.target.actor === id.actor && id.seq >= alias.target.seq && id.seq < alias.target.seq + alias.length))) invalid("Accept the prerequisite insertion hunk first.");
        const op = this.createLocalOp(chunkId, payload, hunk.operation.agentRunId === undefined ? {} : { agentRunId: hunk.operation.agentRunId });
        generated.push(op); acceptedOps.push({ hunkId: hunk.hunkId, opId: op.opId }); aliases.push({ source: hunk.operation.opId, target: op.opId, length: operationWidth(hunk.operation) });
      }
      generated.push(this.createLocalOp(chunkId, { kind: "suggestion-status", branchId: command.branchId, hunkIds: hunks.map(h => h.hunkId), status: accept ? "accepted" : "rejected", ...(accept ? { acceptedOps } : {}) }));
    }
    return this.applyLocalOps(generated);
  }
  acceptHunk(branchId: `sug:${string}`, hunkId: string): KernelApplyResult { return this.manageSuggestionBranch({ kind: "acceptHunk", branchId, hunkId }); }
  acceptBranch(branchId: `sug:${string}`): KernelApplyResult { return this.manageSuggestionBranch({ kind: "acceptBranch", branchId }); }
  rejectHunk(branchId: `sug:${string}`, hunkId: string): KernelApplyResult { return this.manageSuggestionBranch({ kind: "rejectHunk", branchId, hunkId }); }
  rejectBranch(branchId: `sug:${string}`): KernelApplyResult { return this.manageSuggestionBranch({ kind: "rejectBranch", branchId }); }
  revertAgentRun(agentRunId: string): KernelApplyResult {
    if (!agentRunId || this.actor.actorKind === "agent") invalid("Agent run reversion requires a human/system actor and a run identity.");
    const generated: OpEnvelope[] = [];
    for (const [chunkId, state] of this.chunks) {
      const ordered = [...state.operations.values()].filter(op => op.branchId === "main").sort(compareOperations);
      const revertedMarks = new Set<string>();
      for (let index = ordered.length - 1; index >= 0; index--) {
        const op = ordered[index]!; if (op.actorKind !== "agent" || op.agentRunId !== agentRunId) continue;
        const p = op.payload; let inverse: KernelOpPayload | undefined;
        if (p.kind === "text-insert") inverse = { kind: "text-delete", spans: [{ start: op.opId, length: p.text.length }] };
        else if (p.kind === "text-delete") inverse = { kind: "text-restore", spans: p.spans, deletion: op.opId };
        else if (p.kind === "map-set" || p.kind === "map-delete") {
          const winner = state.map.get(p.nodeId, p.key);
          if (winner?.agentRunId === agentRunId && winner.actorKind === "agent" && sameItem(winner.opId, op.opId)) {
            const previous = ordered.slice(0, index).reverse().find(item => (item.payload.kind === "map-set" || item.payload.kind === "map-delete") && item.payload.nodeId === p.nodeId && item.payload.key === p.key && (item.actorKind !== "agent" || item.agentRunId !== agentRunId));
            inverse = previous?.payload.kind === "map-set" ? previous.payload : { kind: "map-delete", nodeId: p.nodeId, key: p.key };
          }
        } else if (p.kind === "tree-create") {
          const humanLater = ordered.slice(index + 1).some(item => item.actorKind === "human" && "nodeId" in item.payload && (item.payload.nodeId === p.nodeId || "parentId" in item.payload && item.payload.parentId === p.nodeId));
          if (!humanLater) inverse = { kind: "tree-delete", nodeId: p.nodeId, deleted: true };
        } else if (p.kind === "tree-move" || p.kind === "tree-delete") {
          const later = ordered.slice(index + 1).some(item => "nodeId" in item.payload && item.payload.nodeId === p.nodeId && item.payload.kind === p.kind && (item.actorKind !== "agent" || item.agentRunId !== agentRunId));
          if (!later) {
            const previous = ordered.slice(0, index).reverse().find(item => "nodeId" in item.payload && item.payload.nodeId === p.nodeId && (item.payload.kind === "tree-create" || item.payload.kind === p.kind) && (item.actorKind !== "agent" || item.agentRunId !== agentRunId));
            if (p.kind === "tree-delete") inverse = { ...p, deleted: previous?.payload.kind === "tree-delete" ? previous.payload.deleted : false };
            else if (previous?.payload.kind === "tree-create" || previous?.payload.kind === "tree-move") inverse = { ...p, parentId: previous.payload.parentId, position: previous.payload.position };
          }
        } else if (p.kind === "mark") {
          if (revertedMarks.has(p.key)) continue;
          revertedMarks.add(p.key);
          const previous = new KernelPeritext();
          for (const item of ordered) if (item.actorKind !== "agent" || item.agentRunId !== agentRunId) previous.apply(item);
          const current = state.marks.segments(state.text).filter(segment => segment.operation.payload.kind === "mark" && segment.operation.payload.key === p.key && segment.operation.actorKind === "agent" && segment.operation.agentRunId === agentRunId), prior = previous.project(state.text).filter(segment => segment.key === p.key);
          for (const segment of current) {
            const boundaries = [...new Set([segment.from, segment.to, ...prior.flatMap(mark => [Math.max(segment.from, Math.min(segment.to, mark.from)), Math.max(segment.from, Math.min(segment.to, mark.to))])])].sort((a, b) => a - b);
            for (let at = 0; at + 1 < boundaries.length; at++) {
              const from = boundaries[at]!, to = boundaries[at + 1]!; if (from === to) continue;
              const value = prior.find(mark => mark.from <= from && mark.to >= to)?.value ?? null;
              generated.push(this.createLocalOp(chunkId, { kind: "mark", start: state.text.itemAt(from), end: state.text.itemAt(to - 1), key: p.key, value, expand: "none" }));
            }
          }
        }
        if (inverse) generated.push(this.createLocalOp(chunkId, inverse));
      }
    }
    return this.applyLocalOps(generated);
  }
  compact(options: KernelCompactionOptions): CompactionStats {
    const stats = { runsBefore: 0, runsAfter: 0, tombstonesRemoved: 0 };
    for (const [chunkId, state] of this.chunks) {
      const protectedOps = [...this.overlay.hunks(chunkId).filter(h => h.status === "pending").map(h => h.operation), ...[...state.operations.values()].filter(op => op.actorKind === "agent" && op.agentRunId !== undefined)], protectedItems = protectedKernelItems(options.activeAnchors?.filter(anchor => anchor.chunkId === chunkId) ?? [], protectedOps);
      const result = state.text.compact(options.confirmedVector, protectedItems); stats.runsBefore += result.before; stats.runsAfter += result.after; stats.tombstonesRemoved += result.tombstones;
      if (state.text.pendingCount) continue;
      // Checkpoints retain attribution and causal identity skeletons. Direct Agent ops
      // remain in the tail for exact per-run compensation; ordinary text envelopes
      // collapse to a few runs and actor intervals rather than surviving forever.
      const acceptedIds = new Set<string>();
      for (const status of this.statusOperations.values()) if (status.payload.kind === "suggestion-status") for (const item of status.payload.acceptedOps ?? []) acceptedIds.add(itemKey(item.opId));
      for (const [key, op] of state.operations) if (mainText(op) && op.payload.kind !== "text-restore" && op.actorKind !== "agent" && !acceptedIds.has(key) && (options.confirmedVector[op.opId.actor] ?? 0) >= op.opId.seq + operationWidth(op) - 1) { state.compactedSeen.add(op.opId, operationWidth(op)); state.operations.delete(key); }
      state.checkpoint = { ...state.text.checkpoint(), seen: state.compactedSeen.spans(), clock: this.clock };
    }
    return stats;
  }
  versionVector(): VersionVector { return this.received.vector(); }
  chunkIds(): readonly string[] { return [...this.chunks.keys()].sort(); }
}
export function createDocumentKernel(options: KernelActorOptions): DocumentKernelState { return new DocumentKernelState(options); }
