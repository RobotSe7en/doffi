import { SeenIntervals } from "../kernel/seen-intervals.js";
import { operationWidth } from "../kernel/fugue-text.js";
import { z } from "zod";
import { PERSISTED_DATA_LIMITS } from "./limits.js";
import { validateKernelValue } from "./kernel-value.js";
import type { ActorPresence, KernelChunkStateCheckpoint, KernelChunkSnapshot, KernelOpPayload, KernelValue, OpEnvelope } from "../kernel/types.js";

const id = z.string().min(1).max(1024);
const natural = z.number().int().min(0).max(Number.MAX_SAFE_INTEGER);
const positive = natural.min(1);
const digestPattern = /^[a-f0-9]{64}$/;
const digest = z.string().regex(digestPattern);
export const ChunkIdSchema = z.string().regex(/^[A-Za-z0-9][A-Za-z0-9._-]{0,255}$/);
export const SuggestionBranchIdSchema = z.templateLiteral(["sug:", z.string()]).refine(value => {
  const suffix = value.slice(4); return suffix.length > 0 && suffix.length <= 12_288 && suffix !== "." && suffix !== ".." && !/[/\\\u0000-\u001f\u007f?#]/.test(suffix);
});
export const ItemIdSchema = z.strictObject({ actor: id, seq: positive });
export const VersionVectorSchema = z.record(id, natural);
/** Finite, bounded plain data; retain opaque values instead of recursively cloning them. */
export const KernelValueSchema = z.custom<KernelValue>(value => {
  try { validateKernelValue(value); return true; } catch { return false; }
});
const span = z.strictObject({ start: ItemIdSchema, length: positive }).refine(value => value.length - 1 <= Number.MAX_SAFE_INTEGER - value.start.seq, "Item interval exceeds the identity domain.");
export const ItemSpanSchema = span;
const advancedMarkKeys = new Set<string>(["dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"]);
const markNames = ["bold", "italic", "underline", "strike", "background", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink", "revision", "dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"] as const;
const markKeys = new Set<string>(markNames);
function payloadSchema(valueSchema: z.ZodType<KernelValue>): z.ZodType<KernelOpPayload> { return z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("text-insert"), left: ItemIdSchema.nullable(), right: ItemIdSchema.nullable(), text: z.string().min(1).max(1_000_000) }),
  z.strictObject({ kind: z.literal("text-delete"), spans: z.array(span).max(100_000) }),
  z.strictObject({ kind: z.literal("text-restore"), spans: z.array(span).max(100_000), deletion: ItemIdSchema }),
  z.strictObject({ kind: z.literal("mark"), start: ItemIdSchema, end: ItemIdSchema, key: z.enum(markNames), value: valueSchema, expand: z.enum(["none", "before", "after", "both"]), context: z.array(span).optional() }).refine(mark => !advancedMarkKeys.has(mark.key) || mark.value === null || ["boolean", "string", "number"].includes(typeof mark.value), "Advanced marks require primitive values."),
  z.strictObject({ kind: z.literal("tree-create"), nodeId: id, parentId: id.nullable(), position: z.string().max(4096), nodeKind: id }),
  z.strictObject({ kind: z.literal("tree-move"), nodeId: id, parentId: id.nullable(), position: z.string().max(4096) }),
  z.strictObject({ kind: z.literal("tree-delete"), nodeId: id, deleted: z.boolean() }),
  z.strictObject({ kind: z.literal("map-set"), nodeId: id, key: id, value: valueSchema }),
  z.strictObject({ kind: z.literal("map-delete"), nodeId: id, key: id }),
  z.strictObject({ kind: z.literal("suggestion-status"), branchId: SuggestionBranchIdSchema, hunkIds: z.array(id).max(100_000), status: z.enum(["accepted", "rejected"]), acceptedOps: z.array(z.strictObject({ hunkId: id, opId: ItemIdSchema })).max(100_000).optional() }),
]) as z.ZodType<KernelOpPayload>; }
export const KernelOpPayloadSchema = payloadSchema(KernelValueSchema);
function envelopeSchema(payload: z.ZodType<KernelOpPayload>): z.ZodType<OpEnvelope> { return z.strictObject({
  opId: ItemIdSchema, clock: positive, chunkId: ChunkIdSchema,
  branchId: z.union([z.literal("main"), SuggestionBranchIdSchema]), actorKind: z.enum(["human", "agent", "system"]),
  agentRunId: id.optional(), payload,
  condition: z.strictObject({ previous: ItemIdSchema.nullable().optional(), nodeId: id.optional(), spans: z.array(span).max(100_000).optional(), marks: z.array(ItemIdSchema).max(100_000).optional() }).optional(),
}).superRefine((op, ctx) => {
  if (op.payload.kind === "text-insert" && op.payload.text.length - 1 > Number.MAX_SAFE_INTEGER - op.opId.seq)
    ctx.addIssue({ code: "custom", message: "Text identity exceeds the sequence domain." });
}) as z.ZodType<OpEnvelope>; }
export const OpEnvelopeSchema = envelopeSchema(KernelOpPayloadSchema);
// Only the binary encoder/decoder may use these shapes: it has already checked
// every nested value, prototype, cycle and budget while writing/reading bytes.
export const OpEnvelopeShapeSchema = envelopeSchema(payloadSchema(z.custom<KernelValue>(value => value !== undefined)));
// The codec has already visited all opaque values. Check tuple fields directly,
// avoiding a Zod object and a second data copy for every imported register.
function validCheckpoint(value: unknown, trusted: boolean): value is KernelChunkStateCheckpoint {
  if (!trusted) {
    try { validateKernelValue(value, PERSISTED_DATA_LIMITS); } catch { return false; }
  }
  const base = value as KernelChunkStateCheckpoint;
  const fields = (o: unknown, names: string[]) => !!o && typeof o === "object" && !Array.isArray(o) && Object.keys(o).every(k => names.includes(k));
  const name = (s: string) => typeof s === "string" && s.length > 0 && s.length <= 1024;
  const positive = (n: number) => Number.isSafeInteger(n) && n >= 1;
  if (!fields(base, ["actors", "seen", "clock", "tree", "map", "marks", "text"]) ||
      !Array.isArray(base.actors) || !base.actors.length || !base.actors.every(name) ||
      new Set(base.actors).size !== base.actors.length || !Array.isArray(base.seen) ||
      base.clock !== undefined && (!Number.isSafeInteger(base.clock) || base.clock < 0)) return false;
  const actor = (n: number) => Number.isSafeInteger(n) && n >= 0 && n < base.actors.length;
  const pair = (p: readonly number[]) => Array.isArray(p) && p.length === 2 && actor(p[0]) && positive(p[1]);
  const span = (p: readonly number[]) => Array.isArray(p) && p.length === 3 && actor(p[0]) && positive(p[1]) &&
    positive(p[2]) && p[2] - 1 <= Number.MAX_SAFE_INTEGER - p[1];
  const stamp = (p: readonly number[]) => Array.isArray(p) && p.length === 3 && actor(p[0]) && positive(p[1]) && positive(p[2]);
  const seen = new SeenIntervals();
  for (const item of base.seen) {
    if (!span(item)) return false;
    const start = { actor: base.actors[item[0]]!, seq: item[1] };
    if (seen.overlaps(start, item[2])) return false;
    seen.add(start, item[2]);
  }
  const covered = (i: number, seq: number, length = 1) => actor(i) && positive(seq) && seen.contains({ actor: base.actors[i]!, seq }, length);
  const text = base.text;
  if (text !== undefined) {
    if (!fields(text, ["runs", "restoredDeletions", "restoredRanges"]) || !Array.isArray(text.runs) ||
        !Array.isArray(text.restoredDeletions) || !text.restoredDeletions.every(pair)) return false;
    for (const run of text.runs) {
      if (!fields(run, ["start", "text", "length", "parent", "side", "rightOrigin", "leftOrigin", "deletions", "compacted"]) ||
          !pair(run.start) || typeof run.text !== "string" || run.parent !== null && !pair(run.parent) ||
          run.side !== "left" && run.side !== "right" || run.leftOrigin !== null && !pair(run.leftOrigin) ||
          run.rightOrigin !== null && !pair(run.rightOrigin) || !Array.isArray(run.deletions) || !run.deletions.every(pair) ||
          run.compacted !== undefined && typeof run.compacted !== "boolean") return false;
      const length = run.length === undefined ? run.text.length : run.length;
      if (!positive(length) || length - 1 > Number.MAX_SAFE_INTEGER - run.start[1] || !covered(run.start[0], run.start[1], length) ||
          length !== run.text.length && !(run.text === "" && run.compacted && run.deletions.length)) return false;
    }
    if (text.restoredRanges !== undefined && (!Array.isArray(text.restoredRanges) ||
      !text.restoredRanges.every(r => fields(r, ["deletion", "spans"]) && pair(r.deletion) && Array.isArray(r.spans) && r.spans.every(span)))) return false;
  }
  if (base.tree !== undefined) {
    if (!Array.isArray(base.tree)) return false;
    for (const n of base.tree) if (!Array.isArray(n) || n.length < 8 || n.length > 10 || !name(n[0]) || n[1] !== null && !name(n[1]) ||
      typeof n[2] !== "string" || n[2].length > 4096 || !name(n[3]) || n[4] !== 0 && n[4] !== 1 ||
      !covered(n[5], n[6]) || !positive(n[7]) || n.length > 8 && n[8] !== null && (!stamp(n[8]) || !covered(n[8][0], n[8][1])) ||
      n.length === 10 && (!stamp(n[9]) || !covered(n[9][0], n[9][1]))) return false;
  }
  if (base.map !== undefined) {
    if (!Array.isArray(base.map)) return false;
    let lastNode = "";
    for (const group of base.map) {
      if (!Array.isArray(group) || group.length !== 2 || !name(group[0]) || group[0] <= lastNode || !Array.isArray(group[1]) || !group[1].length) return false;
      lastNode = group[0];
      let last = "";
      for (const r of group[1]) {
        if (!Array.isArray(r) || !name(r[0]) || r[0] <= last || !covered(r[1], r[2]) || !positive(r[3]) ||
            !(r.length === 5 && r[4] === 0 || r.length === 6 && r[4] === 1 && r[5] !== undefined)) return false;
        last = r[0];
      }
    }
  }
  if (base.marks !== undefined) {
    if (!Array.isArray(base.marks)) return false;
    for (const m of base.marks) if (!Array.isArray(m) || m.length < 9 || m.length > 11 || !covered(m[0], m[1]) || !positive(m[2]) ||
      !actor(m[3]) || !positive(m[4]) || !actor(m[5]) || !positive(m[6]) || !markKeys.has(m[7]) || m[8] === undefined ||
      advancedMarkKeys.has(m[7]) && m[8] !== null && !["boolean", "number", "string"].includes(typeof m[8]) ||
      m.length > 9 && ![0, 1, 2, 3].includes(m[9]) || m.length === 11 && (!Array.isArray(m[10]) || !m[10].every(span))) return false;
  }
  return base.seen.length > 0;
}
function snapshotSchema(envelope: z.ZodType<OpEnvelope>): z.ZodType<KernelChunkSnapshot> { return z.strictObject({
  formatVersion: z.literal(3), chunkId: ChunkIdSchema, operations: z.array(envelope).max(1_000_000), versionVector: VersionVectorSchema,
  stateCheckpoint: z.custom<KernelChunkStateCheckpoint>(value => validCheckpoint(value, envelope === OpEnvelopeShapeSchema)).optional(),
}).superRefine((snapshot, ctx) => {
  if (snapshot.operations.some(op => op.chunkId !== snapshot.chunkId)) ctx.addIssue({ code: "custom", message: "Snapshot operations must belong to its chunk." });
  const base = snapshot.stateCheckpoint;
  if (!base || !snapshot.operations.length) return;
  const seen = new SeenIntervals();
  for (const [i, seq, length] of base.seen) seen.add({ actor: base.actors[i]!, seq }, length);
  if (snapshot.operations.some(op => seen.overlaps(op.opId, operationWidth(op))))
    ctx.addIssue({ code: "custom", message: "Snapshot tail overlaps its checkpoint." });
}) as z.ZodType<KernelChunkSnapshot>; }
export const KernelChunkSnapshotSchema = snapshotSchema(OpEnvelopeSchema);
export const KernelChunkSnapshotShapeSchema = snapshotSchema(OpEnvelopeShapeSchema);
export const KernelOutlineEntrySchema = z.strictObject({ nodeId: id, chunkId: ChunkIdSchema, title: z.string().max(16384), level: natural.max(128) });
export const ChunkIndexEntrySchema = z.strictObject({
  snapshotPath: z.string(), opLogPath: z.string().optional(), sha256: digest.optional(), byteLength: natural.optional(), compactedClock: natural.optional(), compactedVector: VersionVectorSchema.optional(),
});
export const ChunkManifestSchema = z.strictObject({
  formatVersion: z.literal(2), documentId: id, kind: z.enum(["document", "presentation", "workbook"]),
  outline: z.array(KernelOutlineEntrySchema).max(1_000_000), chunkIndex: z.record(ChunkIdSchema, ChunkIndexEntrySchema),
  assetIndex: z.record(digest, z.strictObject({ mimeType: id, byteLength: natural })), versionVector: VersionVectorSchema,
  /** Allocation metadata is not a synchronization acknowledgement of loaded operations. */
  allocationHighWater: z.strictObject({ actors: VersionVectorSchema, clock: natural }).optional(),
}).superRefine((manifest, ctx) => {
  for (const [chunkId, entry] of Object.entries(manifest.chunkIndex)) {
    if (entry.snapshotPath !== `chunks/${chunkId}.snap.bin` || entry.opLogPath !== undefined && entry.opLogPath !== `chunks/${chunkId}.oplog.bin`)
      ctx.addIssue({ code: "custom", message: "Chunk paths must match their chunk identity." });
  }
  if (manifest.outline.some(entry => !Object.prototype.hasOwnProperty.call(manifest.chunkIndex, entry.chunkId)))
    ctx.addIssue({ code: "custom", message: "Outline references an unindexed chunk." });
});
export type ChunkManifest = z.infer<typeof ChunkManifestSchema>;
// The shared dictionary can be larger than a single operation payload.
function styleTokensSchema(sharedDataSchema: z.ZodType<KernelValue>) { return z.strictObject({
  workbook: z.strictObject({ format: z.literal("doffi-workbook-chunks"), version: z.literal(1), data: sharedDataSchema }).optional(),
  presentation: z.strictObject({ format: z.literal("doffi-presentation-chunks"), version: z.literal(1), data: sharedDataSchema }).optional(),
  word: z.strictObject({ format: z.literal("doffi-word-chunks"), version: z.literal(2), data: sharedDataSchema }).optional(),
  colors: z.record(id, z.string().max(1024)),
  fonts: z.record(id, z.strictObject({ ascii: id.optional(), hAnsi: id.optional(), eastAsia: id.optional(), cs: id.optional() })),
  styles: z.record(id, z.strictObject({ basedOn: id.optional(), properties: z.record(id, KernelValueSchema) })),
  numbering: z.record(id, KernelValueSchema),
}); }
export const StyleTokensSchema = styleTokensSchema(z.custom<KernelValue>(value => {
  try { validateKernelValue(value, PERSISTED_DATA_LIMITS); return true; } catch { return false; }
}));
// JSON codecs have already checked all nested values against the caller's budget.
export const StyleTokensShapeSchema = styleTokensSchema(z.custom<KernelValue>(value => value !== undefined));
export type ChunkStyleTokens = z.infer<typeof StyleTokensSchema>;
export const SuggestionOverlaySchema = z.strictObject({ branchId: SuggestionBranchIdSchema, operations: z.array(OpEnvelopeSchema).max(1_000_000) }).superRefine((overlay, ctx) => {
  if (overlay.operations.some(op => op.branchId !== overlay.branchId)) ctx.addIssue({ code: "custom", message: "Overlay operation branch mismatch." });
});
export const ItemRangeAnchorSchema = z.strictObject({ kind: z.literal("item-range"), chunkId: ChunkIdSchema, start: ItemIdSchema, end: ItemIdSchema, bias: z.enum(["after", "before"]), quoteFallback: z.string().max(16384), originalSpans: z.array(span).optional(), collapsed:z.literal(true).optional() }).refine(anchor=>!anchor.collapsed||anchor.quoteFallback===""&&!(anchor.originalSpans?.length),"A collapsed item anchor represents a gap without text membership.");
const anchor = z.discriminatedUnion("kind", [
  ItemRangeAnchorSchema,
  z.strictObject({ kind: z.literal("node-item"), nodeId: id }),
  z.strictObject({ kind: z.literal("cell-coord"), sheetId: id, row: natural, col: natural }),
]);
export const ActorPresenceSchema: z.ZodType<ActorPresence> = z.strictObject({
  actorId: id, actorKind: z.enum(["human", "agent", "system"]), displayName: id.optional(), chunkId: ChunkIdSchema.optional(),
  anchor: anchor.optional(), agentRunId: id.optional(), status: z.enum(["idle", "typing", "thinking"]).optional(),
}) as z.ZodType<ActorPresence>;
