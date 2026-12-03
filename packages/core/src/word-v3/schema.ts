import { z } from "zod";
import { SuggestionBranchIdSchema } from "../chunk-package/schema.js";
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
export const WordSharedDataSchema: z.ZodType<WordSharedData> = z.strictObject({
  metadata: WordDocumentMetadataSchema, shell: source,
  chunks: z.array(z.strictObject({ chunkId: chunk, rootNodeId: id, ownerNodeId: id, sectionIndex: natural.optional(), storyIds: z.array(id), topNodeIds: z.array(id), tableRows: z.strictObject({ tableId: id, from: natural, to: natural, total: natural }).optional(), numberingStart: z.record(id, z.array(z.number().int().safe())) })),
  collaboration: z.strictObject({ agentRunChunks: z.record(id, z.array(chunk)), branchChunks: z.record(SuggestionBranchIdSchema, z.array(chunk)) }).optional(),
  nodeChunks: z.record(id, chunk), assets: z.record(PackagePathSchema, z.strictObject({ path: PackagePathSchema, sha256: z.string().regex(/^[a-f0-9]{64}$/), mimeType: id, byteLength: natural })), stylePaths: z.array(PackagePathSchema), revisionChunks: z.record(id, z.array(chunk)), annotationChunks: z.record(id, chunk), annotationFragments: z.record(id, z.array(chunk)).optional(), blocksPerChunk: natural.min(1),
}) as z.ZodType<WordSharedData>;
