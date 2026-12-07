import { z } from "zod";
import { RevisionSchema } from "./primitives.js";

export const DocumentErrorCodeSchema = z.enum([
  "UnsupportedFormat", "UnsupportedVersion", "UnsupportedFeature", "InvalidDocument",
  "InvalidOperation", "InvalidProposal", "AnchorNotFound", "RevisionConflict",
  "AssetUnavailable", "ResourceLimitExceeded", "HostSubmissionFailed", "ExportFailed", "HostCommitFailed", "OperationCancelled",
]);
export type DocumentErrorCode = z.infer<typeof DocumentErrorCodeSchema>;

// Unicode regex bounds count code points in both Zod and exported JSON Schemas.
export const ValidationIssueSchema = z.strictObject({
  code: z.string().min(1).regex(/^[\s\S]{0,64}(?![\s\S])/u),
  path: z.array(z.union([z.string().regex(/^[\s\S]{0,128}(?![\s\S])/u), RevisionSchema])).max(16),
  message: z.string().min(1).regex(/^[\s\S]{0,256}(?![\s\S])/u),
});
export type ValidationIssue = z.infer<typeof ValidationIssueSchema>;

export const DocumentErrorDataSchema = z.strictObject({
  code: DocumentErrorCodeSchema,
  message: z.string().min(1).regex(/^[\s\S]{0,256}(?![\s\S])/u),
  details: z.array(ValidationIssueSchema).max(16),
});
export type DocumentErrorData = z.infer<typeof DocumentErrorDataSchema>;
