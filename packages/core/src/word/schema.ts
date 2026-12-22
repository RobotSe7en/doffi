import { validateWordNodeChunkIndex } from "./node-chunk-index.js";
import { ReviewDirectorySchema } from "../kernel/review-index.js";
import { z } from "zod";
import { SuggestionBranchIdSchema } from "../chunk-package/schema.js";
import { WordNativeContentSchema, WordStyleSchema, WordThemeSchema } from "../contracts/word.js";
import { WordDocumentMetadataSchema } from "../contracts/document.js";
import { PackagePathSchema } from "../contracts/primitives.js";
import type { WordSharedData, WordSourceNode } from "./types.js";
const id = z.string().min(1).max(1024), chunk = z.string().regex(/^[A-Za-z0-9][A-Za-z0-9._-]{0,255}$/), natural = z.number().int().nonnegative().safe();
const source: z.ZodType<WordSourceNode> = z.lazy(() => z.discriminatedUnion("kind", [
  z.strictObject({ kind: z.literal("text"), text: z.string() }),
  z.strictObject({ kind: z.literal("chunks"), chunkIds: z.array(chunk), nodeId: id.optional() }),
  z.strictObject({ kind: z.literal("element"), tagName: id, attributes: z.record(id, z.string()), children: z.array(source) }),
])) as z.ZodType<WordSourceNode>;
/** Storage boundary contract; unknown extension fields do not silently become authority. */
export const WordSharedDataSchema: z.ZodType<Omit<WordSharedData, "nodeChunks">> = z.strictObject({
  metadata: WordDocumentMetadataSchema, shell: source,
  themeSource: z.strictObject({
    theme: WordThemeSchema.optional(),
    relationships: z.array(z.strictObject({ index: natural, relation: WordNativeContentSchema.shape.relationships.element })),
    styles: z.array(WordStyleSchema), created: z.array(id),
    rules: z.array(z.strictObject({ offset: natural, css: z.string() })),
    overlayRules: z.string().optional(),
  }).optional(),
  chunks: z.array(z.strictObject({ chunkId: chunk, rootNodeId: id, ownerNodeId: id, sectionIndex: natural.optional(), storyIds: z.array(id), topNodeIds: z.array(id), mayHaveTables: z.boolean().optional(), hasDirectoryEntries: z.boolean().optional(), hasDirectoryFields: z.boolean().optional(), tableRows: z.strictObject({ tableId: id, from: natural, to: natural, total: natural }).optional(), numberingStart: z.record(id, z.array(z.number().int().safe())), numberingEffects:z.record(id,z.array(z.strictObject({increment:natural,reset:z.number().int().safe().optional()})).max(9)).optional(), seqStart: z.record(id, z.number().int().safe()).optional(), seqEffects: z.record(id, z.strictObject({ reset: z.number().int().safe().optional(), increment: natural })).optional() })),
  collaboration: z.strictObject({ pendingHunks: ReviewDirectorySchema.optional(), agentRunChunks: z.record(id, z.array(chunk)), branchChunks: z.record(SuggestionBranchIdSchema, z.array(chunk)) }).optional(),
  noteTargets: z.array(z.strictObject({chunkId:chunk,nodeId:id,noteId:id,customMark:z.string().optional()})).optional(),
  bookmarkTargets: z.custom<WordSharedData["bookmarkTargets"]>().optional(),
  sectionStarts: z.array(z.strictObject({chunkId:chunk,nodeId:id.optional(),position:z.string().min(1).optional()})).optional(),
  drawingDirectory: z.array(z.strictObject({
    nodeId: id, chunkId: chunk, kind: z.enum(["shape","textBox","image","connector","group","chart"]),
    name: z.string().optional(), parentId: id.optional(), storyRootId: id.optional(),
    layout: z.strictObject({ hidden: z.boolean().optional(), zOrder: z.number().optional() }),
  })).optional(),
  drawingDeltaChunks: z.array(chunk).optional(),
  nodeChunkIndex: z.custom<WordSharedData["nodeChunkIndex"]>(), assets: z.record(PackagePathSchema, z.strictObject({ path: PackagePathSchema, sha256: z.string().regex(/^[a-f0-9]{64}$/), mimeType: id, byteLength: natural })), stylePaths: z.array(PackagePathSchema), revisionChunks: z.custom<WordSharedData["revisionChunks"]>(), annotationChunks: z.custom<WordSharedData["annotationChunks"]>(), annotationFragments: z.custom<WordSharedData["annotationFragments"]>().optional(), blocksPerChunk: natural.min(1),
}).superRefine((data, ctx) => {
  const chunks = new Set(data.chunks.map(descriptor => descriptor.chunkId));
  if (data.sectionStarts && (data.sectionStarts.length !== data.metadata.sections.length || data.sectionStarts.some(start => !chunks.has(start.chunkId))))
    ctx.addIssue({code:"custom",message:"Invalid Word section index."});
  if (data.drawingDirectory?.some(entry => !chunks.has(entry.chunkId)) || data.drawingDeltaChunks?.some(id => !chunks.has(id)))
    ctx.addIssue({ code: "custom", message: "Unknown drawing chunk." });
  const record = (value: unknown, multiple: boolean): boolean => {
    if (!value || typeof value !== "object" || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))) return false;
    const keys = Object.keys(value);
    for (let i = 0; i < keys.length; i++) {
      const key = keys[i]!;
      if (!key.length || key.length > 1024 || key === "__proto__" || key === "constructor" || key === "prototype") return false;
      const ids = (value as Record<string, unknown>)[key];
      if (multiple) {
        if (!Array.isArray(ids)) return false;
        for (let i = 0; i < ids.length; i++) if (typeof ids[i] !== "string" || !chunks.has(ids[i])) return false;
      } else if (typeof ids !== "string" || !chunks.has(ids)) return false;
    }
    return true;
  };
  if (data.noteTargets?.some(ref=>!chunks.has(ref.chunkId))) ctx.addIssue({code:"custom",message:"Unknown Word note owner."});
  if (data.bookmarkTargets !== undefined) {
    const targets = data.bookmarkTargets, keys = ["startNodeId", "blockNodeId", "chunkId"] as const;
    const valid = targets && typeof targets === "object" && !Array.isArray(targets) && [Object.prototype, null].includes(Object.getPrototypeOf(targets))
      && Object.entries(targets).every(([name, target]) => name.length > 0 && name.length <= 1024 && target && typeof target === "object" && !Array.isArray(target)
        && [Object.prototype, null].includes(Object.getPrototypeOf(target)) && Object.keys(target).length === keys.length
        && keys.every(key => Object.prototype.hasOwnProperty.call(target, key) && typeof target[key] === "string" && target[key].length > 0 && target[key].length <= 1024) && chunks.has(target.chunkId));
    if (!valid) ctx.addIssue({ code: "custom", message: "Bookmark targets must reference declared chunks." });
  }
  if (data.collaboration?.pendingHunks?.some(entry => !chunks.has(entry[2])) || !validateWordNodeChunkIndex(data.nodeChunkIndex, chunks) || !record(data.revisionChunks, true) || !record(data.annotationChunks, false) || data.annotationFragments !== undefined && !record(data.annotationFragments, true))
    ctx.addIssue({ code: "custom", message: "Word indices must contain safe keys and reference declared chunks." });
}) as z.ZodType<Omit<WordSharedData, "nodeChunks">>;
