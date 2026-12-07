import { z } from "zod";
import { AnchorSchema, AnnotationSchema, AnnotationsSchema } from "./contracts/annotations.js";
import {
  AssetDescriptorSchema,
  DocumentManifestSchema,
  DocumentMetadataSchema,
} from "./contracts/document.js";
import { DocumentErrorDataSchema } from "./contracts/events.js";
import { FORMAT_VERSION, PROTOCOL_VERSION } from "./contracts/primitives.js";
import { DocumentError, summarizeIssues } from "./errors.js";

export interface ContractSchemas {
  readonly "asset-descriptor": typeof AssetDescriptorSchema;
  readonly "document-manifest": typeof DocumentManifestSchema;
  readonly "document-metadata": typeof DocumentMetadataSchema;
  readonly anchor: typeof AnchorSchema;
  readonly annotation: typeof AnnotationSchema;
  readonly annotations: typeof AnnotationsSchema;
  readonly "document-error": typeof DocumentErrorDataSchema;
}
export const contractSchemas: Readonly<ContractSchemas> = Object.freeze({
  "asset-descriptor": AssetDescriptorSchema,
  "document-manifest": DocumentManifestSchema,
  "document-metadata": DocumentMetadataSchema,
  anchor: AnchorSchema,
  annotation: AnnotationSchema,
  annotations: AnnotationsSchema,
  "document-error": DocumentErrorDataSchema,
});
export type ContractName = keyof typeof contractSchemas;
export type ContractValue<Name extends ContractName> = z.infer<(typeof contractSchemas)[Name]>;
export const CONTRACT_NAMES: readonly ContractName[] = Object.freeze(
  Object.keys(contractSchemas) as ContractName[],
);
const formatContracts: ReadonlySet<ContractName> = new Set([
  "asset-descriptor",
  "document-manifest",
  "document-metadata",
  "anchor",
  "annotation",
  "annotations",
]);

export interface ContractJsonSchema {
  readonly $schema: string;
  readonly $id: string;
  readonly [key: string]: unknown;
}

function schemaFor<Name extends ContractName>(name: Name): (typeof contractSchemas)[Name] {
  if (!Object.hasOwn(contractSchemas, name)) {
    throw new DocumentError("UnsupportedFeature", "Unknown structural contract.");
  }
  return contractSchemas[name];
}

function object(value: unknown): Record<string, unknown> | undefined {
  return value !== null && typeof value === "object" && !Array.isArray(value)
    ? (value as Record<string, unknown>)
    : undefined;
}

function checkVersion(value: unknown, supported: number): void {
  if (typeof value === "number" && Number.isSafeInteger(value) && value !== supported) {
    throw new DocumentError("UnsupportedVersion", "The declared version is not supported.");
  }
}

function checkEnvelope(name: ContractName, input: unknown): void {
  const data = object(input);
  if (!data) return;
  if (name === "document-manifest") {
    if (typeof data.format === "string" && data.format !== "doffi") {
      throw new DocumentError("UnsupportedFormat", "The document format is not supported.");
    }
    checkVersion(data.formatVersion, FORMAT_VERSION);
  }
}

// Zod collects all array issues. Check one item at a time before the full
// parse so a large invalid array cannot exhaust the host's memory.
function hasArrayPath(schema: z.core.$ZodType): boolean {
  return schema instanceof z.ZodArray ||
    (schema instanceof z.ZodOptional && hasArrayPath(schema.unwrap())) ||
    ((schema instanceof z.ZodDiscriminatedUnion || schema instanceof z.ZodUnion) &&
      schema.options.some(option => hasArrayPath(option))) ||
    (schema instanceof z.ZodObject &&
      Object.values(schema.shape).some(child => hasArrayPath(child as z.core.$ZodType)));
}
function checkArrayItems(
  schema: z.core.$ZodType, input: unknown, path: PropertyKey[],
  fail: (issues: z.ZodIssue[]) => never,
): void {
  if (!hasArrayPath(schema)) return;
  if (schema instanceof z.ZodOptional) {
    if (input !== undefined) checkArrayItems(schema.unwrap(), input, path, fail);
  } else if (schema instanceof z.ZodDiscriminatedUnion) {
    const data = object(input), key = schema.def.discriminator;
    if (!data || !Object.hasOwn(data, key)) return;
    for (const option of schema.options) {
      if (option instanceof z.ZodObject && option.shape[key].safeParse(data[key]).success) {
        checkArrayItems(option, input, path, fail); break;
      }
    }
  } else if (schema instanceof z.ZodUnion) {
    for (const option of schema.options) checkArrayItems(option, input, path, fail);
  } else if (schema instanceof z.ZodObject) {
    const data = object(input);
    if (!data) return;
    for (const [key, child] of Object.entries(schema.shape)) {
      if (Object.hasOwn(data, key)) checkArrayItems(child as z.core.$ZodType, data[key], [...path, key], fail);
    }
  } else if (schema instanceof z.ZodArray && Array.isArray(input)) {
    for (let index = 0; index < input.length; index++) {
      const itemPath = [...path, index];
      checkArrayItems(schema.element, input[index], itemPath, fail);
      const result = z.safeParse(schema.element, input[index]);
      if (!result.success) fail(result.error.issues.map(issue => ({ ...issue, path: [...itemPath, ...issue.path] })));
    }
  }
}

/** Structural validation only; it does not open a package or execute an operation. */
export function parseContract<Name extends ContractName>(name: Name, input: unknown): ContractValue<Name> {
  const schema = schemaFor(name);
  checkEnvelope(name, input);
  const fail = (issues: z.ZodIssue[]): never => {
    throw new DocumentError("InvalidDocument", "Invalid " + name + " data.", summarizeIssues(issues));
  };
  checkArrayItems(schema, input, [], fail);
  const result = schema.safeParse(input);
  if (result.success) return result.data as ContractValue<Name>;
  return fail(result.error.issues);
}

/** Each call produces a self-contained schema with no network references or relaxed checks. */
export function getContractJsonSchema(name: ContractName): ContractJsonSchema {
  const schema = z.toJSONSchema(schemaFor(name), {
    target: "draft-2020-12",
    io: "input",
    unrepresentable: "throw",
    cycles: "throw",
    reused: "inline",
  });
  return {
    ...schema,
    $schema: "https://json-schema.org/draft/2020-12/schema",
    $id:
      "urn:doffi:contract:" +
      name +
      ":" +
      (formatContracts.has(name) ? FORMAT_VERSION : PROTOCOL_VERSION),
  };
}
