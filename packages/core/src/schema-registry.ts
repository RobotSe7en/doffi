import { z } from "zod";
import { AnchorSchema, AnnotationSchema, AnnotationsSchema } from "./contracts/annotations.js";
import {
  AssetDescriptorSchema,
  DocumentManifestSchema,
  DocumentMetadataSchema,
} from "./contracts/document.js";
import { DocumentErrorDataSchema, DocumentEventSchema } from "./contracts/events.js";
import type { DocumentErrorCode } from "./contracts/events.js";
import { DocumentInteractionRequestSchema, EditProposalSchema } from "./contracts/interaction.js";
import {
  PresentationInteractionRequestSchema,
  PresentationEditProposalSchema,
} from "./contracts/presentation-interaction.js";
import {
  WorkbookInteractionRequestSchema,
  WorkbookEditProposalSchema,
} from "./contracts/workbook-interaction.js";
import {
  DocumentContentOperationSchema,
  DocumentOperationSchema,
  DocumentTransactionSchema,
} from "./contracts/operations.js";
import { FORMAT_VERSION, PROTOCOL_VERSION } from "./contracts/primitives.js";
import { DocumentError, summarizeIssues } from "./errors.js";

export interface ContractSchemas {
  readonly "asset-descriptor": typeof AssetDescriptorSchema;
  readonly "document-manifest": typeof DocumentManifestSchema;
  readonly "document-metadata": typeof DocumentMetadataSchema;
  readonly anchor: typeof AnchorSchema;
  readonly annotation: typeof AnnotationSchema;
  readonly annotations: typeof AnnotationsSchema;
  readonly "content-operation": typeof DocumentContentOperationSchema;
  readonly "document-operation": typeof DocumentOperationSchema;
  readonly "document-transaction": typeof DocumentTransactionSchema;
  readonly "interaction-request": typeof DocumentInteractionRequestSchema;
  readonly "edit-proposal": typeof EditProposalSchema;
  readonly "presentation-interaction-request": typeof PresentationInteractionRequestSchema;
  readonly "presentation-edit-proposal": typeof PresentationEditProposalSchema;
  readonly "workbook-interaction-request": typeof WorkbookInteractionRequestSchema;
  readonly "workbook-edit-proposal": typeof WorkbookEditProposalSchema;
  readonly "document-error": typeof DocumentErrorDataSchema;
  readonly "document-event": typeof DocumentEventSchema;
}
export const contractSchemas: Readonly<ContractSchemas> = Object.freeze({
  "asset-descriptor": AssetDescriptorSchema,
  "document-manifest": DocumentManifestSchema,
  "document-metadata": DocumentMetadataSchema,
  anchor: AnchorSchema,
  annotation: AnnotationSchema,
  annotations: AnnotationsSchema,
  "content-operation": DocumentContentOperationSchema,
  "document-operation": DocumentOperationSchema,
  "document-transaction": DocumentTransactionSchema,
  "interaction-request": DocumentInteractionRequestSchema,
  "edit-proposal": EditProposalSchema,
  "presentation-interaction-request": PresentationInteractionRequestSchema,
  "presentation-edit-proposal": PresentationEditProposalSchema,
  "workbook-interaction-request": WorkbookInteractionRequestSchema,
  "workbook-edit-proposal": WorkbookEditProposalSchema,
  "document-error": DocumentErrorDataSchema,
  "document-event": DocumentEventSchema,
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
  if (
    [
      "document-transaction",
      "interaction-request",
      "edit-proposal",
      "presentation-interaction-request",
      "presentation-edit-proposal",
      "workbook-interaction-request",
      "workbook-edit-proposal",
      "document-event",
    ].includes(name)
  ) {
    checkVersion(data.protocolVersion, PROTOCOL_VERSION);
  }
  if (name === "interaction-request") {
    const context = object(data.context);
    if (context) {
      checkVersion(context.formatVersion, FORMAT_VERSION);
      if (context.kind === "presentation" || context.kind === "workbook") {
        throw new DocumentError(
          "UnsupportedFeature",
          "This interaction context is not implemented yet.",
        );
      }
    }
  }
  if (name === "presentation-interaction-request" || name === "workbook-interaction-request") {
    const context = object(data.context);
    if (context) checkVersion(context.formatVersion, FORMAT_VERSION);
  }
}

// Zod collects every array item's issues before returning. Validate arrays one
// item at a time in a single pass, including arrays nested in objects and
// contract variants, so invalid input cannot build an issue list proportional
// to the array's length or read past the first invalid item.
// Cache schema structure only; leaf subtrees without arrays delegate once to Zod.
const arrayPaths = new WeakMap<z.core.$ZodType, boolean>();
function hasArrayPath(schema: z.core.$ZodType): boolean {
  const known = arrayPaths.get(schema);
  if (known !== undefined) return known;
  const found =
    schema instanceof z.ZodArray ||
    ((schema instanceof z.ZodOptional || schema instanceof z.ZodNullable) &&
      hasArrayPath(schema.unwrap())) ||
    ((schema instanceof z.ZodDiscriminatedUnion || schema instanceof z.ZodUnion) &&
      schema.options.some((option) => hasArrayPath(option))) ||
    (schema instanceof z.ZodObject &&
      Object.values(schema.shape).some((child) => hasArrayPath(child as z.core.$ZodType))) ||
    (schema instanceof z.ZodRecord && hasArrayPath(schema.valueType as z.core.$ZodType));
  arrayPaths.set(schema, found);
  return found;
}

interface DiscriminatedDispatch {
  readonly discriminator: string;
  readonly map: ReadonlyMap<unknown, z.core.$ZodType>;
  readonly fallback: readonly z.core.$ZodType[];
}
const discriminatedDispatchCache = new WeakMap<z.ZodDiscriminatedUnion, DiscriminatedDispatch>();
function getDiscriminatedDispatch(schema: z.ZodDiscriminatedUnion): DiscriminatedDispatch {
  const known = discriminatedDispatchCache.get(schema);
  if (known) return known;
  const discriminator = schema.def.discriminator;
  const map = new Map<unknown, z.core.$ZodType>();
  const fallback: z.core.$ZodType[] = [];
  for (const option of schema.options) {
    if (option instanceof z.ZodObject) {
      const field = option.shape[discriminator];
      const def = (field as unknown as { _zod?: { def?: { type?: string; values?: readonly unknown[]; entries?: Record<string, unknown> } } })?._zod?.def;
      if (def?.type === "literal" && Array.isArray(def.values)) {
        for (const value of def.values) if (!map.has(value)) map.set(value, option);
        continue;
      }
      if (def?.type === "enum" && def.entries) {
        for (const value of Object.values(def.entries)) if (!map.has(value)) map.set(value, option);
        continue;
      }
    }
    fallback.push(option);
  }
  const dispatch: DiscriminatedDispatch = { discriminator, map, fallback };
  discriminatedDispatchCache.set(schema, dispatch);
  return dispatch;
}

interface ObjectShapeMeta {
  readonly entries: readonly (readonly [string, z.core.$ZodType, boolean, boolean])[];
  readonly scalarIndices: readonly number[];
  readonly arrayIndices: readonly number[];
  readonly knownKeys: ReadonlySet<string>;
  readonly strict: boolean;
  readonly hasChecks: boolean;
}
const objectMetaCache = new WeakMap<z.ZodObject, ObjectShapeMeta>();
function getObjectMeta(schema: z.ZodObject): ObjectShapeMeta {
  const known = objectMetaCache.get(schema);
  if (known) return known;
  const rawEntries = Object.entries(schema.shape) as [string, z.core.$ZodType][];
  const entries: (readonly [string, z.core.$ZodType, boolean, boolean])[] = [];
  const scalarIndices: number[] = [];
  const arrayIndices: number[] = [];
  const knownKeys = new Set<string>();
  for (let i = 0; i < rawEntries.length; i++) {
    const [key, child] = rawEntries[i]!;
    const optional = child instanceof z.ZodOptional;
    const arr = hasArrayPath(child);
    entries.push([key, child, optional, arr]);
    knownKeys.add(key);
    if (arr) arrayIndices.push(i);
    else scalarIndices.push(i);
  }
  const zodDef = (schema as unknown as {
    _zod?: { def?: { catchall?: { _zod?: { def?: { type?: string } } }; checks?: readonly unknown[] } };
  })._zod?.def;
  const strict = zodDef?.catchall?._zod?.def?.type === "never";
  const hasChecks = Boolean(zodDef?.checks?.length);
  const meta: ObjectShapeMeta = { entries, scalarIndices, arrayIndices, knownKeys, strict, hasChecks };
  objectMetaCache.set(schema, meta);
  return meta;
}

interface ArrayBoundsMeta {
  readonly min: number | undefined;
  readonly max: number | undefined;
  readonly exact: number | undefined;
  readonly hasOtherChecks: boolean;
}
const arrayBoundsCache = new WeakMap<z.ZodArray, ArrayBoundsMeta>();
function getArrayBounds(schema: z.ZodArray): ArrayBoundsMeta {
  const known = arrayBoundsCache.get(schema);
  if (known) return known;
  let min: number | undefined;
  let max: number | undefined;
  let exact: number | undefined;
  let hasOtherChecks = false;
  const checks = (
    schema as unknown as {
      _zod?: {
        def?: {
          checks?: readonly {
            _zod?: { def?: { check?: string; minimum?: number; maximum?: number; length?: number } };
          }[];
        };
      };
    }
  )._zod?.def?.checks;
  if (checks) {
    for (let i = 0; i < checks.length; i++) {
      const def = checks[i]?._zod?.def;
      if (def?.check === "min_length" && typeof def.minimum === "number")
        min = min === undefined ? def.minimum : Math.max(min, def.minimum);
      else if (def?.check === "max_length" && typeof def.maximum === "number")
        max = max === undefined ? def.maximum : Math.min(max, def.maximum);
      else if (def?.check === "length_equals" && typeof def.length === "number")
        exact = def.length;
      else hasOtherChecks = true;
    }
  }
  const meta: ArrayBoundsMeta = { min, max, exact, hasOtherChecks };
  arrayBoundsCache.set(schema, meta);
  return meta;
}

type ParseOutcome =
  | { readonly ok: true; readonly value: unknown }
  | { readonly ok: false; readonly issues: z.ZodIssue[]; readonly insideArray: boolean };

function prefixIssues(path: readonly PropertyKey[], issues: readonly z.ZodIssue[]): z.ZodIssue[] {
  if (!path.length) return [...issues];
  return issues.map((issue) => ({ ...issue, path: [...path, ...issue.path] }));
}

function validateSinglePass(
  schema: z.core.$ZodType,
  input: unknown,
  path: PropertyKey[],
  inArray: boolean,
): ParseOutcome {
  if (!hasArrayPath(schema)) {
    const result = z.safeParse(schema, input);
    if (result.success) return { ok: true, value: result.data };
    return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
  }
  if (schema instanceof z.ZodOptional) {
    if (input === undefined) return { ok: true, value: undefined };
    return validateSinglePass(schema.unwrap(), input, path, inArray);
  }
  if (schema instanceof z.ZodNullable) {
    if (input === null) return { ok: true, value: null };
    return validateSinglePass(schema.unwrap(), input, path, inArray);
  }
  if (schema instanceof z.ZodDiscriminatedUnion) {
    const data = object(input);
    if (!data) {
      return {
        ok: false,
        issues: [{ code: "invalid_type", expected: "object", path: [...path], message: "Invalid input" } as z.ZodIssue],
        insideArray: inArray,
      };
    }
    const dispatch = getDiscriminatedDispatch(schema);
    const discValue = data[dispatch.discriminator];
    let matched = dispatch.map.get(discValue);
    if (!matched && dispatch.fallback.length) {
      for (let i = 0; i < dispatch.fallback.length; i++) {
        const option = dispatch.fallback[i]!;
        if (
          option instanceof z.ZodObject &&
          option.shape[dispatch.discriminator].safeParse(discValue).success
        ) {
          matched = option;
          break;
        }
      }
    }
    if (!matched) {
      return {
        ok: false,
        issues: [{ code: "invalid_union", path: [...path], message: "Invalid union", errors: [] } as unknown as z.ZodIssue],
        insideArray: inArray,
      };
    }
    return validateSinglePass(matched, input, path, inArray);
  }
  if (schema instanceof z.ZodUnion) {
    let firstArrayFailure: ParseOutcome | undefined;
    let firstFailure: ParseOutcome | undefined;
    for (let i = 0; i < schema.options.length; i++) {
      const outcome = validateSinglePass(schema.options[i]!, input, path, inArray);
      if (outcome.ok) return outcome;
      if (!firstFailure) firstFailure = outcome;
      if (!firstArrayFailure && outcome.insideArray) firstArrayFailure = outcome;
    }
    if (firstArrayFailure) return firstArrayFailure;
    return (
      firstFailure ?? {
        ok: false,
        issues: [{ code: "invalid_union", path: [...path], message: "Invalid union", errors: [] } as unknown as z.ZodIssue],
        insideArray: inArray,
      }
    );
  }
  if (schema instanceof z.ZodObject) {
    const meta = getObjectMeta(schema);
    if (meta.hasChecks) {
      const result = z.safeParse(schema, input);
      if (result.success) return { ok: true, value: result.data };
      return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
    }
    const data = object(input);
    if (!data) {
      return {
        ok: false,
        issues: [{ code: "invalid_type", expected: "object", path: [...path], message: "Invalid input" } as z.ZodIssue],
        insideArray: inArray,
      };
    }
    if (meta.strict) {
      let unknownKeys: string[] | undefined;
      for (const key in data) {
        if (Object.hasOwn(data, key) && !meta.knownKeys.has(key)) {
          (unknownKeys ??= []).push(key);
        }
      }
      if (unknownKeys) {
        return {
          ok: false,
          issues: [
            {
              code: "unrecognized_keys",
              keys: unknownKeys,
              path: [...path],
              message: "Unrecognized keys",
            } as z.ZodIssue,
          ],
          insideArray: inArray,
        };
      }
    }
    const entries = meta.entries;
    const values = new Array<unknown>(entries.length);
    const present = new Uint8Array(entries.length);
    // Validate non-array fields first so non-matching union variants reject before touching arrays.
    for (let i = 0; i < meta.scalarIndices.length; i++) {
      const idx = meta.scalarIndices[i]!;
      const [key, child, optional] = entries[idx]!;
      const val = data[key];
      if (val === undefined && optional) continue;
      path.push(key);
      const outcome = validateSinglePass(child, val, path, inArray);
      path.pop();
      if (!outcome.ok) return outcome;
      values[idx] = outcome.value;
      present[idx] = 1;
    }
    for (let i = 0; i < meta.arrayIndices.length; i++) {
      const idx = meta.arrayIndices[i]!;
      const [key, child, optional] = entries[idx]!;
      const val = data[key];
      if (val === undefined && optional) continue;
      path.push(key);
      const outcome = validateSinglePass(child, val, path, inArray);
      path.pop();
      if (!outcome.ok) return outcome;
      values[idx] = outcome.value;
      present[idx] = 1;
    }
    const out: Record<string, unknown> = {};
    for (let i = 0; i < entries.length; i++) {
      if (present[i]) out[entries[i]![0]] = values[i];
    }
    return { ok: true, value: out };
  }
  if (schema instanceof z.ZodArray) {
    if (!Array.isArray(input)) {
      return {
        ok: false,
        issues: [{ code: "invalid_type", expected: "array", path: [...path], message: "Expected array" } as z.ZodIssue],
        insideArray: inArray,
      };
    }
    const bounds = getArrayBounds(schema);
    if (bounds.exact !== undefined && input.length !== bounds.exact) {
      return {
        ok: false,
        issues: [
          {
            code: input.length < bounds.exact ? "too_small" : "too_big",
            origin: "array",
            path: [...path],
            message: "Invalid array length",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    if (bounds.min !== undefined && input.length < bounds.min) {
      return {
        ok: false,
        issues: [
          {
            code: "too_small",
            origin: "array",
            minimum: bounds.min,
            path: [...path],
            message: "Too small",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    if (bounds.max !== undefined && input.length > bounds.max) {
      return {
        ok: false,
        issues: [
          {
            code: "too_big",
            origin: "array",
            maximum: bounds.max,
            path: [...path],
            message: "Too big",
          } as unknown as z.ZodIssue,
        ],
        insideArray: inArray,
      };
    }
    const out = new Array<unknown>(input.length);
    for (let index = 0; index < input.length; index++) {
      path.push(index);
      const outcome = validateSinglePass(schema.element, input[index], path, true);
      path.pop();
      if (!outcome.ok) return outcome;
      out[index] = outcome.value;
    }
    if (bounds.hasOtherChecks) {
      const checked = z.safeParse(schema, out);
      if (!checked.success)
        return { ok: false, issues: prefixIssues(path, checked.error.issues), insideArray: true };
      return { ok: true, value: checked.data };
    }
    return { ok: true, value: out };
  }
  if (schema instanceof z.ZodRecord) {
    const data = object(input);
    if (!data) {
      return {
        ok: false,
        issues: [{ code: "invalid_type", expected: "record", path: [...path], message: "Expected record" } as z.ZodIssue],
        insideArray: inArray,
      };
    }
    const out: Record<string, unknown> = {};
    for (const [key, val] of Object.entries(data)) {
      const keyResult = z.safeParse(schema.keyType as z.core.$ZodType, key);
      if (!keyResult.success) {
        path.push(key);
        const issues = prefixIssues(path, keyResult.error.issues);
        path.pop();
        return { ok: false, issues, insideArray: inArray };
      }
      path.push(key);
      const outcome = validateSinglePass(schema.valueType as z.core.$ZodType, val, path, inArray);
      path.pop();
      if (!outcome.ok) return outcome;
      out[keyResult.data as string] = outcome.value;
    }
    return { ok: true, value: out };
  }
  const result = z.safeParse(schema, input);
  if (result.success) return { ok: true, value: result.data };
  return { ok: false, issues: prefixIssues(path, result.error.issues), insideArray: inArray };
}

/** Structural validation only; it does not open a package or execute an operation. */
export function parseContract<Name extends ContractName>(
  name: Name,
  input: unknown,
): ContractValue<Name> {
  const schema = schemaFor(name);
  checkEnvelope(name, input);
  const code: DocumentErrorCode = [
    "edit-proposal",
    "presentation-edit-proposal",
    "workbook-edit-proposal",
  ].includes(name)
    ? "InvalidProposal"
    : ["content-operation", "document-operation", "document-transaction"].includes(name)
      ? "InvalidOperation"
      : "InvalidDocument";
  const path: PropertyKey[] = [];
  const outcome = validateSinglePass(schema, input, path, false);
  if (outcome.ok) {
    // The selected registry entry determines the corresponding generic output.
    return outcome.value as ContractValue<Name>;
  }
  throw new DocumentError(code, "Invalid " + name + " data.", summarizeIssues(outcome.issues));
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
