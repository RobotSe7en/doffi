import { z } from "zod";
import { PERSISTED_DATA_LIMITS } from "./limits.js";
import { validateKernelValue } from "./kernel-value.js";
import type { ActorPresence, KernelChunkSnapshot, KernelOpPayload, KernelValue, OpEnvelope } from "../kernel/types.js";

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
const advancedMarkKeys = new Set<string>(["dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"]);
function payloadSchema(valueSchema: z.ZodType<KernelValue>): z.ZodType<KernelOpPayload> { return z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("text-insert"), left: ItemIdSchema.nullable(), right: ItemIdSchema.nullable(), text: z.string().min(1).max(1_000_000) }),
  z.strictObject({ kind: z.literal("text-delete"), spans: z.array(span).max(100_000) }),
  z.strictObject({ kind: z.literal("text-restore"), spans: z.array(span).max(100_000), deletion: ItemIdSchema }),
  z.strictObject({ kind: z.literal("mark"), start: ItemIdSchema, end: ItemIdSchema, key: z.enum(["bold", "italic", "underline", "strike", "background", "color", "fontSize", "ascii", "hAnsi", "eastAsia", "cs", "hyperlink", "revision", "dstrike", "underlineStyle", "underlineColor", "verticalAlign", "fontVariant", "textTransform", "letterSpacing", "charScale", "charPosition", "vanish", "emphasis", "charBorder", "runShading", "kerning", "snapToGrid", "openTypeLigatures", "openTypeNumSpacing", "openTypeNumForm", "openTypeStylisticSet", "openTypeContextualAlternates", "csFontSize", "csBold", "csItalic", "langVal", "langEastAsia", "langBidi", "textOutline", "textShadow", "textGlow", "textReflection", "textFillGradient", "textBevel", "text3d", "eastAsianCombine", "eastAsianVertical", "fitText", "textOutlineEffect", "textShadowEffect", "textEmboss", "textImprint"]), value: valueSchema, expand: z.enum(["none", "before", "after", "both"]), context: z.array(span).optional() }).refine(mark => !advancedMarkKeys.has(mark.key) || mark.value === null || ["boolean", "string", "number"].includes(typeof mark.value), "Advanced marks require primitive values."),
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
function snapshotSchema(envelope: z.ZodType<OpEnvelope>): z.ZodType<KernelChunkSnapshot> { return z.strictObject({
  formatVersion: z.literal(2), chunkId: ChunkIdSchema, operations: z.array(envelope).max(1_000_000), versionVector: VersionVectorSchema,
  textCheckpoint: z.strictObject({
    clock: natural.optional(),
    runs: z.array(z.strictObject({ start: ItemIdSchema, text: z.string(), length: positive.optional(), parent: ItemIdSchema.nullable(), side: z.enum(["left", "right"]),
      rightOrigin: ItemIdSchema.nullable(), leftOrigin: ItemIdSchema.nullable(), deletions: z.array(ItemIdSchema), compacted: z.boolean().optional() }).refine(run => (run.length === undefined || run.length - 1 <= Number.MAX_SAFE_INTEGER - run.start.seq) && (run.text.length > 0 ? run.length === undefined || run.length === run.text.length : run.length !== undefined && run.deletions.length > 0 && run.compacted === true), "A retired run needs an explicit deleted identity length.")),
    restoredDeletions: z.array(ItemIdSchema), seen: z.array(span),
    restoredRanges: z.array(z.strictObject({ deletion: ItemIdSchema, spans: z.array(span) })).optional(),
  }).optional(),
}).superRefine((snapshot, ctx) => {
  if (snapshot.operations.some(op => op.chunkId !== snapshot.chunkId)) ctx.addIssue({ code: "custom", message: "Snapshot operations must belong to its chunk." });
}) as z.ZodType<KernelChunkSnapshot>; }
export const KernelChunkSnapshotSchema = snapshotSchema(OpEnvelopeSchema);
export const KernelChunkSnapshotShapeSchema = snapshotSchema(OpEnvelopeShapeSchema);
export const KernelOutlineEntrySchema = z.strictObject({ nodeId: id, chunkId: ChunkIdSchema, title: z.string().max(16384), level: natural.max(128) });
export const ChunkIndexEntrySchema = z.strictObject({
  snapshotPath: z.string(), opLogPath: z.string().optional(), sha256: digest.optional(), byteLength: natural.optional(), compactedClock: natural.optional(),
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
  word: z.strictObject({ format: z.literal("doffi-word-chunks"), version: z.literal(1), data: sharedDataSchema }).optional(),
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
