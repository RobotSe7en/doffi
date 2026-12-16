import { projectSelection } from "./semantic-slice.js";
import type { SemanticSelection } from "./semantic-slice.js";
import { DocumentError } from "../errors.js";
import { OpEnvelopeSchema, KernelChunkSnapshotSchema, ChunkIdSchema, SuggestionBranchIdSchema } from "../chunk-package/schema.js";
import type { BranchId, ChunkProjectionSnapshot, CompactionStats, DocumentKernel, ItemId, ItemSpan, KernelActorOptions, KernelApplyResult, KernelChunkSnapshot, KernelCompactionOptions, KernelOpOptions, KernelOpPayload, KernelChunkStateCheckpoint, OpEnvelope, SuggestionBranchCommand, VersionVector } from "./types.js";
import { compareOperations, FugueText, itemKey, operationWidth, sameItem } from "./fugue-text.js";
import { KernelLwwMap } from "./lww-map.js";
import { KernelMovableTree } from "./movable-tree.js";
import { KernelPeritext } from "./peritext.js";
import { AgentHistory } from "./agent-history.js";
import { ItemAliases, KernelSuggestionOverlay } from "./suggestion-overlay.js";
import { compactionProtection } from "./compaction.js";

import { vectorSeq } from "../chunk-package/sync-history.js";
import { CheckpointWriter, readSpan, readText } from "./checkpoint.js";
import { SeenIntervals } from "./seen-intervals.js";
interface ChunkState {
  baseSize?: number;
  history: AgentHistory; text: FugueText; marks: KernelPeritext; tree: KernelMovableTree; map: KernelLwwMap;
  seen: SeenIntervals; textSeen: SeenIntervals; operations: Map<string, OpEnvelope>; compactedSeen: SeenIntervals; baseCheckpoint: KernelChunkStateCheckpoint | undefined;
}
type MarkSegment = ReturnType<KernelPeritext["segments"]>[number];
function indexMarks(state: ChunkState): Map<string, MarkSegment[]> {
  const index = new Map<string, MarkSegment[]>();
  for (const segment of state.marks.segments(state.text)) {
    const p = segment.operation.payload;
    if (p.kind !== "mark") continue;
    let list = index.get(p.key);
    if (!list) index.set(p.key, list = []);
    list.push(segment);
  }
  return index;
}
/** A proposed format can start or end inside a pending insertion. Only its
 * original spans have live marks to compare before the batch is published. */
function matchesMarks(text: FugueText, segments: readonly MarkSegment[], p: Extract<KernelOpPayload, { kind: "mark" }>,
  spans: readonly ItemSpan[] | undefined, expected: readonly ItemId[]): boolean {
  let seen = 0, previous: MarkSegment | undefined;
  function compare(start: ItemId, end: ItemId): boolean {
    const range = text.positions(start, end);
    if (!range) return true;
    let lo = 0, hi = segments.length;
    while (lo < hi) {
      const mid = (lo + hi) >>> 1;
      if (segments[mid]!.to <= range.from) lo = mid + 1;
      else hi = mid;
    }
    for (let i = lo; i < segments.length && segments[i]!.from < range.to; i++) {
      const segment = segments[i]!;
      if (previous === segment) continue;
      if (seen >= expected.length || !sameItem(expected[seen++]!, segment.operation.opId)) return false;
      previous = segment;
    }
    return true;
  }
  const matches = spans?.length
    ? spans.every(({ start, length }) => compare(start, { actor: start.actor, seq: start.seq + length - 1 }))
    : compare(p.start, p.end);
  return matches && seen === expected.length;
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
function ownSnapshot(input: KernelChunkSnapshot): KernelChunkSnapshot {
  const s = KernelChunkSnapshotSchema.parse(input);
  return { ...s, operations: s.operations.map(ownEnvelope), ...(s.stateCheckpoint ? { stateCheckpoint: cloneValue(s.stateCheckpoint) } : {}) };
}
function emptyChunk(baseCheckpoint?: KernelChunkStateCheckpoint): ChunkState {
  return { history: new AgentHistory(), text: new FugueText(), marks: new KernelPeritext(), tree: new KernelMovableTree(), map: new KernelLwwMap(), seen: new SeenIntervals(), textSeen: new SeenIntervals(), operations: new Map(), compactedSeen: new SeenIntervals(), baseCheckpoint };
}
function applyToChunk(state: ChunkState, key: string, op: OpEnvelope): void {
  state.operations.set(key, op); state.seen.add(op.opId, operationWidth(op));
  // Peritext expansion tests only text identities. Mark/map/delete op IDs
  // cannot become adjacent characters and do not belong in its context.
  if (op.payload.kind === "text-insert") state.textSeen.add(op.opId, operationWidth(op));
  if (op.branchId === "main") {
    const p = op.payload;
    state.history.observe(op, p.kind === "map-set" || p.kind === "map-delete" ? state.map.get(p.nodeId, p.key) : undefined, state.tree);
    state.text.apply(op); state.marks.apply(op); state.tree.apply(op); state.map.apply(op);
  }
}
export class DocumentKernelState implements DocumentKernel {
  private readonly chunks = new Map<string, ChunkState>();
  // Only compressed identity intervals survive eviction. Received/vector
  // membership is global and must remain monotonic across a second load.
  private readonly released = new Map<string, SeenIntervals>();
  private readonly received = new SeenIntervals();
  private readonly overlay = new KernelSuggestionOverlay();
  private readonly statusOperations = new Map<string, OpEnvelope>();
  private readonly localOperations = new WeakSet<OpEnvelope>();
  private readonly agentRunChunks = new Map<string, Map<string, OpEnvelope[]>>();
  private sequence = 0;
  private clock = 0;
  constructor(private readonly actor: KernelActorOptions) {
    if (typeof actor.actorId !== "string" || !actor.actorId || actor.actorId.length > 1024 || actor.actorKind !== undefined && !["human", "agent", "system"].includes(actor.actorKind)) invalid("A bounded actor identity is required.");
    if (actor.allowDirectCommit !== undefined && typeof actor.allowDirectCommit !== "boolean") invalid("Direct commit authorization must be an explicit Boolean.");
    for (const value of [actor.initialSequence, actor.initialClock]) if (value !== undefined && (!Number.isSafeInteger(value) || value < 0)) invalid("Initial identity/clock high-water marks must be safe nonnegative integers.");
    this.sequence = actor.initialSequence ?? 0; this.clock = actor.initialClock ?? 0;
  }
  private chunk(id: string): ChunkState {
    let chunk = this.chunks.get(id);
    if (!chunk && this.released.has(id)) invalid("Load the released chunk before accessing its contents.");
    if (!chunk) { chunk = emptyChunk(); this.chunks.set(id, chunk); }
    return chunk;
  }
  registerChunk(chunkId: string): void {
    ChunkIdSchema.parse(chunkId);
    if (this.chunks.has(chunkId) || this.released.has(chunkId)) invalid("Chunk already registered.");
    this.chunk(chunkId);
  }
  releaseChunk(chunkId: string): boolean {
    const state = this.chunks.get(chunkId);
    if (!state || state.baseSize !== state.operations.size || state.text.pendingCount) return false;
    this.released.set(chunkId, state.seen);
    this.chunks.delete(chunkId);
    return true;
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
    for (const op of operations) {
      if (this.released.has(op.chunkId)) invalid("Load the released chunk before applying operations.");
      this.authorize(op); if (local && op.opId.actor !== this.actor.actorId) invalid("Local operations must belong to this kernel actor."); }
    const changed = new Set<string>(), applied: OpEnvelope[] = [];
    for (const op of operations) {
      const state = this.chunk(op.chunkId), key = itemKey(op.opId);
      if (this.received.contains(op.opId)) continue;
      if (state.baseSize !== undefined) delete state.baseSize;
      applyToChunk(state, key, op);
      this.received.add(op.opId, operationWidth(op));
      this.clock = Math.max(this.clock, op.clock); if (op.opId.actor === this.actor.actorId) this.sequence = Math.max(this.sequence, op.opId.seq + operationWidth(op) - 1);
      this.indexOperation(op, key);
      changed.add(op.chunkId); applied.push(op);
    }
    return { applied: applied.length, changedChunkIds: [...changed].sort(), versionVector: this.versionVector(), operations: applied };
  }
  private indexOperation(op: OpEnvelope, key: string): void {
    this.overlay.apply(op);
    if (op.payload.kind === "suggestion-status") this.statusOperations.set(key, op);
    if (op.branchId === "main" && op.actorKind === "agent" && op.agentRunId) {
      let chunks = this.agentRunChunks.get(op.agentRunId);
      if (!chunks) this.agentRunChunks.set(op.agentRunId, chunks = new Map());
      let list = chunks.get(op.chunkId);
      if (!list) chunks.set(op.chunkId, list = []);
      list.push(op);
    }
  }
  private mainTextView(chunkId: string, state: ChunkState, suppressed: ReadonlyMap<string, OpEnvelope>): FugueText {
    const decisions = this.overlay.decisionAliases(chunkId) ?? new ItemAliases();
    const aliases = decisions.values(), source = state.text.checkpoint(), text = new FugueText();
    const mapSpans = (spans: readonly ItemSpan[]): readonly ItemSpan[] => { const mapped = this.remap({ kind: "text-delete", spans }, decisions); return mapped.kind === "text-delete" ? mapped.spans : spans; };
    const mapItem = (id: ItemId | null): ItemId | null => { const mapped = this.remap({ kind: "text-insert", left: id, right: null, text: "x" }, decisions); return mapped.kind === "text-insert" ? mapped.left : id; };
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
  text(chunkId: string): FugueText { const state = this.chunk(chunkId); const hidden = this.overlay.suppressed(chunkId); return hidden ? this.mainTextView(chunkId, state, hidden) : state.text; }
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
  private remap(payload: KernelOpPayload, aliases = this.overlay.aliases): KernelOpPayload {
    const id = (item: ItemId | null): ItemId | null => {
      if (!item) return null;
      const alias = aliases.at(item.actor, item.seq);
      return alias ? { actor: alias.target.actor, seq: alias.target.seq + item.seq - alias.source.seq } : item;
    };
    const mapSpans = (input: readonly ItemSpan[]): ItemSpan[] => {
      const spans: ItemSpan[] = [];
      for (const span of input) {
        let seq = span.start.seq, remaining = span.length;
        while (remaining) {
          const alias = aliases.at(span.start.actor, seq);
          const nextBoundary = aliases.next(span.start.actor, seq, seq + remaining);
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
    if (branchId !== "main") for (const op of this.overlay.pending(branchId, undefined, chunkId)) text.apply({ ...op, payload: this.remap(op.payload) });
    text.setIdentityAliases(this.overlay.decisionAliases(chunkId)?.values() ?? []); return text;
  }
  projectChunk(chunkId: string, branchId: BranchId = "main", selection?: SemanticSelection): ChunkProjectionSnapshot {
    return this.projectView(chunkId, branchId, selection, false);
  }
  private projectView(chunkId: string, branchId: BranchId, selection: SemanticSelection | undefined, borrowed: boolean): ChunkProjectionSnapshot {
    if (branchId !== "main" && !this.overlay.hasPending(branchId, chunkId)) branchId = "main";
    const state = this.chunk(chunkId), suppressed = this.overlay.suppressed(chunkId), text = branchId === "main" ? suppressed ? this.mainTextView(chunkId, state, suppressed) : state.text : this.branchText(chunkId, branchId);
    let marks = state.marks, tree = state.tree, map = state.map;
    if (branchId !== "main" || suppressed) {
      marks = new KernelPeritext(); tree = new KernelMovableTree(); map = new KernelLwwMap();
      if (state.baseCheckpoint) {
        marks.loadCheckpoint(state.baseCheckpoint, chunkId); tree.loadCheckpoint(state.baseCheckpoint); map.loadCheckpoint(state.baseCheckpoint, chunkId);
      }
      const decisions = this.overlay.decisionAliases(chunkId) ?? new ItemAliases(), ops = [...state.operations.values()].filter(op => op.branchId === "main" && !suppressed?.has(itemKey(op.opId))).map(op => ({ ...op, payload: this.remap(op.payload, decisions) }));
      if (branchId !== "main") for (const op of this.overlay.pending(branchId, undefined, chunkId)) ops.push({ ...op, payload: this.remap(op.payload) });
      for (const op of ops) { marks.apply(op); tree.apply(op); map.apply(op); }
    }
    if (selection) return cloneValue(projectSelection(chunkId, selection, tree, map, text, marks));
    if (borrowed) return { chunkId, text: text.text(), runs: text.runs(), marks: marks.project(text), nodes: tree.project(), properties: map.project(), suggestions: this.overlay.hunks(chunkId) };
    return { chunkId, text: text.text(), runs: text.runs(), marks: cloneValue(marks.project(text)), nodes: tree.project().map(node => ({ ...node })), properties: cloneValue(map.project()), suggestions: cloneValue(this.overlay.hunks(chunkId)) };
  }
  registerVersions(chunkId: string, nodeId: string): Readonly<Record<string, ItemId>> {
    return this.chunk(chunkId).map.versions(nodeId);
  }
  markVersions(chunkId: string, start: ItemId, end: ItemId): readonly { key: string; from: number; to: number; opId: ItemId }[] {
    const state = this.chunk(chunkId), range = state.text.positions(start, end);
    if (!range) return [];
    return state.marks.segments(state.text).flatMap(({ operation, from, to }) =>
      operation.payload.kind === "mark" && from < range.to && to > range.from
        ? [{ key: operation.payload.key, from: Math.max(0, from - range.from), to: Math.min(range.to, to) - range.from, opId: { ...operation.opId } }] : []);
  }
  exportChunk(chunkId: string): KernelChunkSnapshot {
    return cloneValue(this.exportChunkForCodec(chunkId));
  }
  /** Internal borrowed view for immediate synchronous encoding only. */
  exportChunkForCodec(chunkId: string): KernelChunkSnapshot {
    const state = this.chunk(chunkId);
    return { formatVersion: 3, chunkId, operations: [...state.operations.values()].sort(compareOperations),
      versionVector: this.versionVector(), ...(state.baseCheckpoint ? { stateCheckpoint: state.baseCheckpoint } : {}) };
  }
  /** @internal Read-only main projection for a disposable codec kernel. May alias kernel state. */
  projectChunkBorrowed(chunkId: string): ChunkProjectionSnapshot {
    return this.projectView(chunkId, "main", undefined, true);
  }
  loadChunk(input: KernelChunkSnapshot): void {
    this.loadDecodedChunk(ownSnapshot(input));
  }
  /** Construct the entire candidate without touching global receipt, review or agent indexes. */
  private prepare(snapshot: KernelChunkSnapshot, old?: ChunkState): ChunkState {
    const state = emptyChunk(snapshot.stateCheckpoint);
    for (const op of snapshot.operations) {
      this.authorize(op);
      if (op.chunkId !== snapshot.chunkId) invalid("Chunk contains operations from another source.");
    }
    const base = snapshot.stateCheckpoint;
    if (base) {
      if (base.text) {
        state.text.loadCheckpoint(readText(base));
        for (const r of base.text.runs) state.textSeen.add({ actor: base.actors[r.start[0]]!, seq: r.start[1] }, r.length ?? r.text.length);
      }
      state.tree.loadCheckpoint(base); state.map.loadCheckpoint(base, snapshot.chunkId); state.marks.loadCheckpoint(base, snapshot.chunkId);
      for (const span of base.seen) {
        const { start, length } = readSpan(base.actors, span);
        state.compactedSeen.add(start, length); state.seen.add(start, length);
      }
    }
    let clean = true;
    const replay = (op: OpEnvelope): void => {
      const key = itemKey(op.opId), length = operationWidth(op);
      if (state.seen.contains(op.opId, length)) return;
      if (state.seen.overlaps(op.opId, length)) invalid("Partially covered operation identity.");
      if (op.actorKind === "agent" || op.branchId !== "main" || op.payload.kind === "suggestion-status") clean = false;
      applyToChunk(state, key, op);
    };
    // Preserve local envelope identity for AgentHistory's predecessor keys.
    for (const op of snapshot.operations) replay(old?.operations.get(itemKey(op.opId)) ?? op);
    if (old) {
      for (const span of old.compactedSeen.spans()) if (!state.seen.contains(span.start, span.length))
        invalid("A stale snapshot cannot replace compacted identities.");
      for (const op of old.operations.values()) replay(op);
    }
    if (clean) state.baseSize = state.operations.size;
    return state;
  }
  private install(snapshot: KernelChunkSnapshot, candidate: ChunkState, known?: SeenIntervals): KernelApplyResult {
    const id = snapshot.chunkId;
    this.chunks.set(id, candidate); this.released.delete(id);
    this.sequence = Math.max(this.sequence, vectorSeq(snapshot.versionVector, this.actor.actorId));
    this.clock = Math.max(this.clock, snapshot.stateCheckpoint?.clock ?? 0);
    for (const { start, length } of candidate.seen.spans()) {
      this.received.add(start, length);
      if (start.actor === this.actor.actorId) this.sequence = Math.max(this.sequence, start.seq + length - 1);
    }
    const operations: OpEnvelope[] = [];
    for (const op of candidate.operations.values()) {
      if (known?.contains(op.opId, operationWidth(op))) continue;
      this.clock = Math.max(this.clock, op.clock);
      this.indexOperation(op, itemKey(op.opId));
      operations.push(op);
    }
    return { applied: operations.length, changedChunkIds: [id], operations, versionVector: this.versionVector() };
  }
  /** Internal codec boundary; callers of loadChunk still get strict validation. */
  loadDecodedChunk(snapshot: KernelChunkSnapshot): void {
    if (this.chunks.has(snapshot.chunkId)) invalid("Loading a snapshot over an existing chunk is not allowed.");
    const replay = this.released.get(snapshot.chunkId), candidate = this.prepare(snapshot);
    if (replay?.spans().some(s => !candidate.seen.contains(s.start, s.length))) invalid("A stale snapshot cannot restore a released chunk.");
    this.install(snapshot, candidate, replay);
  }
  rehydrateCompactedChunk(input: KernelChunkSnapshot): KernelApplyResult {
    if (!this.chunks.has(input.chunkId)) invalid("Compacted resynchronization requires a loaded chunk.");
    return this.rehydrateDecodedCompactedChunk(ownSnapshot(input));
  }
  /** Internal boundary for a freshly decoded frame targeting a loaded chunk. */
  rehydrateDecodedCompactedChunk(snapshot: KernelChunkSnapshot): KernelApplyResult {
    const old = this.chunks.get(snapshot.chunkId)!;
    return this.install(snapshot, this.prepare(snapshot, old), old.seen);
  }
  manageSuggestionBranch(command: SuggestionBranchCommand): KernelApplyResult {
    if (this.actor.actorKind === "agent") invalid("Only a human/system actor can decide suggestions.");
    const accept = command.kind === "acceptHunk" || command.kind === "acceptBranch";
    const ids = "hunkIds" in command ? command.hunkIds : "hunkId" in command ? [command.hunkId] : undefined;
    if (ids && (!ids.length || new Set(ids).size !== ids.length)) invalid("A review needs distinct hunk identities.");
    const selected = this.overlay.pending(command.branchId, ids);
    if (ids && selected.length !== ids.length) {
      if (ids.length > 1) invalid("The command is incomplete or has already been reviewed.");
      return this.applyLocalOps([]);
    }
    const groups = new Map<string, OpEnvelope[]>();
    const marks = new Map<ChunkState, ReturnType<typeof indexMarks>>();
    if (accept) for (const op of selected) {
      const check = op.condition;
      if (!check) continue;
      const state = this.chunk(op.chunkId), p = op.payload;
      if (check.nodeId && !state.tree.hasLive(check.nodeId))
        throw new DocumentError("RevisionConflict", "The suggested target no longer exists.");
      if (check.previous !== undefined && (p.kind === "map-set" || p.kind === "map-delete")
          && !sameItem(check.previous, state.map.get(p.nodeId, p.key)?.opId ?? null))
        throw new DocumentError("RevisionConflict", "The suggested property was edited.");
      if (check.marks && p.kind === "mark") {
        let index = marks.get(state);
        if (!index) marks.set(state, index = indexMarks(state));
        if (!matchesMarks(state.text, index.get(p.key) ?? [], p, check.spans, check.marks))
          throw new DocumentError("RevisionConflict", "The suggested formatting was edited.");
      }
      if (check.spans?.some(span => !state.text.matchesInterval(span)))
        throw new DocumentError("RevisionConflict", "The suggested text was edited.");
    }
    for (const op of selected) {
      let list = groups.get(op.chunkId);
      if (!list) groups.set(op.chunkId, list = []);
      list.push(op);
    }
    const generated: OpEnvelope[] = [], aliases = new ItemAliases(this.overlay.aliases);
    const sequence = this.sequence, clock = this.clock;
    try {
      for (const [chunkId, hunks] of groups) {
        const acceptedOps: { hunkId: string; opId: ItemId }[] = [];
        const inserted = new ItemAliases();
        if (accept) for (const hunk of hunks) {
          const payload = this.remap(hunk.payload, aliases);
          if (payload.kind === "text-insert" && [payload.left, payload.right].some(id =>
            id !== null && !this.chunk(chunkId).text.has(id) && !inserted.at(id.actor, id.seq)))
            invalid("Accept the prerequisite insertion hunk first.");
          const op = this.createLocalOp(chunkId, payload, hunk.agentRunId === undefined ? {} : { agentRunId: hunk.agentRunId });
          generated.push(op);
          acceptedOps.push({ hunkId: itemKey(hunk.opId), opId: op.opId });
          aliases.set(hunk.opId, operationWidth(hunk), op.opId);
          if (payload.kind === "text-insert") inserted.set(op.opId, payload.text.length, op.opId);
        }
        const status = this.createLocalOp(chunkId, { kind: "suggestion-status", branchId: command.branchId,
          hunkIds: hunks.map(h => itemKey(h.opId)), status: accept ? "accepted" : "rejected", ...(accept ? { acceptedOps } : {}) });
        generated.push(status);
        if (accept && command.itemAliases) {
          const entries = hunks.flatMap((hunk, i) => hunk.payload.kind === "text-insert" ? [{
            hunkId: itemKey(hunk.opId), source: hunk.opId, target: acceptedOps[i]!.opId,
            length: hunk.payload.text.length, clock: status.clock, decision: status.opId,
          }] : []);
          if (entries.length) {
            const root = command.itemAliases.roots[chunkId];
            if (!root) invalid("Missing review root.");
            generated.push(this.createLocalOp(chunkId, { kind: "map-set", nodeId: root,
              key: `${command.itemAliases.prefix}-item-alias:${itemKey(status.opId)}`, value: entries as unknown as import("./types.js").KernelValue }));
          }
        }
      }
    } catch (error) {
      this.sequence = sequence; this.clock = clock;
      throw error;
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
    for (const [chunkId, operations] of this.agentRunChunks.get(agentRunId) ?? []) {
      const state = this.chunks.get(chunkId)!;
      const revertedMarks = new Set<string>();
      for (const op of [...operations].sort((a, b) => compareOperations(b, a))) {
        const p = op.payload; let inverse: KernelOpPayload | undefined;
        if (p.kind === "text-insert") inverse = { kind: "text-delete", spans: [{ start: op.opId, length: p.text.length }] };
        else if (p.kind === "text-delete") inverse = { kind: "text-restore", spans: p.spans, deletion: op.opId };
        else if (p.kind === "map-set" || p.kind === "map-delete") {
          const winner = state.map.get(p.nodeId, p.key);
          if (winner?.agentRunId === agentRunId && winner.actorKind === "agent" && sameItem(winner.opId, op.opId)) {
            const previous = state.history.previous(op);
            inverse = previous?.payload.kind === "map-set" ? previous.payload : { kind: "map-delete", nodeId: p.nodeId, key: p.key };
          }
        } else if (p.kind === "tree-create") {
          if (!state.history.humanAfter(p.nodeId, op)) inverse = { kind: "tree-delete", nodeId: p.nodeId, deleted: true };
        } else if (p.kind === "tree-move" || p.kind === "tree-delete") {
          const register = state.history.tree(p.nodeId, p.kind);
          if (register?.winner === op) {
            const previous = register.prior;
            if (p.kind === "tree-delete") inverse = { ...p, deleted: previous?.payload.kind === "tree-delete" ? previous.payload.deleted : false };
            else if (previous?.payload.kind === "tree-create" || previous?.payload.kind === "tree-move") inverse = { ...p, parentId: previous.payload.parentId, position: previous.payload.position };
          }
        } else if (p.kind === "mark") {
          if (revertedMarks.has(p.key)) continue;
          revertedMarks.add(p.key);
          const previous = new KernelPeritext(), active = new KernelPeritext();
          for (const item of state.marks.baseMarksByKey(p.key)) { previous.apply(item); active.apply(item); }
          for (const item of state.history.formatting(p.key)) {
            active.apply(item);
            if (item.actorKind !== "agent" || item.agentRunId !== agentRunId) previous.apply(item);
          }
          const prior = previous.project(state.text);
          let at = 0;
          for (const segment of active.segments(state.text)) {
            if (segment.operation.actorKind !== "agent" || segment.operation.agentRunId !== agentRunId) continue;
            for (let from = segment.from; from < segment.to;) {
              while (prior[at] && prior[at]!.to <= from) at++;
              const mark = prior[at], covered = mark && mark.from <= from;
              const to = Math.min(segment.to, covered ? mark.to : mark?.from ?? segment.to);
              generated.push(this.createLocalOp(chunkId, { kind: "mark", start: state.text.itemAt(from), end: state.text.itemAt(to - 1), key: p.key, value: covered ? mark.value : null, expand: "none" }));
              from = to;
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
      stats.runsBefore += state.text.runCount;
      if (state.text.pendingCount) { stats.runsAfter += state.text.runCount; continue; }
      const ordered = [...state.operations.values()].sort(compareOperations);
      const pending = this.overlay.hunks(chunkId).filter(h => h.status === "pending").map(h => h.operation);
      const { protectedIds, items } = compactionProtection(chunkId, ordered, pending, options);
      // A fresh projection contains *only* the prior base and this fold. In
      // particular a retained restore cannot affect the persisted deletion set.
      const base = this.prepare({ formatVersion: 3, chunkId, versionVector: {}, operations: [],
        ...(state.baseCheckpoint ? { stateCheckpoint: state.baseCheckpoint } : {}) });
      const tail: OpEnvelope[] = [];
      let clock = state.baseCheckpoint?.clock ?? 0, treeBlocked = false;
      const created = new Set<string>();
      const available = (id: string) => created.has(id) || !!base.tree.baseState(id);
      for (const op of ordered) {
        const p = op.payload, width = operationWidth(op);
        let keep = protectedIds.has(itemKey(op.opId)) || op.branchId !== "main" ||
          vectorSeq(options.confirmedVector, op.opId.actor) < op.opId.seq + width - 1;
        if (op.branchId === "main" && (p.kind === "tree-create" || p.kind === "tree-delete" || p.kind === "tree-move")) {
          // The host confirms global causal stability. Never cross a retained
          // move or discard a link waiting for its parent's creation.
          treeBlocked ||= keep || p.kind !== "tree-create" && !available(p.nodeId) ||
            p.kind !== "tree-delete" && p.parentId !== null && !available(p.parentId);
          keep = treeBlocked;
          if (!keep && p.kind === "tree-create") created.add(p.nodeId);
        }
        if (!keep && mainText(op)) keep = !base.text.canApply(op);
        if (!keep && p.kind === "mark") keep = !base.text.has(p.start) || !base.text.has(p.end);
        if (keep) { tail.push(op); continue; }
        base.text.apply(op); base.map.apply(op); base.marks.apply(op); base.tree.apply(op);
        base.compactedSeen.add(op.opId, width);
        clock = Math.max(clock, op.clock);
      }
      if (!base.compactedSeen.spanCount) { stats.runsAfter += state.text.runCount; continue; }
      const result = base.text.compact(options.confirmedVector, items);
      stats.tombstonesRemoved += result.tombstones;
      const writer = new CheckpointWriter(), seen = base.compactedSeen.spans().map(writer.span);
      const text = base.text.runCount ? writer.text(base.text.checkpoint()) : undefined;
      const tree = base.tree.checkpoint(writer), map = base.map.fold(writer);
      base.marks.compact(base.text, options.confirmedVector, protectedIds, writer);
      const marks = base.marks.checkpoint();
      const stateCheckpoint: KernelChunkStateCheckpoint = { actors: writer.actors, clock, seen,
        ...(text ? { text } : {}), ...(tree.length ? { tree } : {}), ...(map.length ? { map } : {}), ...(marks.length ? { marks } : {}) };
      const compacted = this.prepare({ formatVersion: 3, chunkId, versionVector: {}, stateCheckpoint, operations: tail });
      if (state.baseSize === undefined) delete compacted.baseSize;
      this.chunks.set(chunkId, compacted);
      stats.runsAfter += compacted.text.runCount;
    }
    return stats;
  }
  versionVector(): VersionVector { return this.received.vector(); }
  chunkIds(): readonly string[] { return [...this.chunks.keys()].sort(); }
}
export function createDocumentKernel(options: KernelActorOptions): DocumentKernelState { return new DocumentKernelState(options); }
